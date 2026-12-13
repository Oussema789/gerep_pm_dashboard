import type {
  AuthUser,
  PbixReport,
  PortfolioSummary,
  PowerBiConfigStatus,
  Project,
  ProjectBundle,
  ProjectInputPayload,
  ProjectOverviewMeta,
} from '../types/project.ts';

let authToken: string | null = null;

export function setAuthToken(token: string | null): void {
  authToken = token;
}

export function getAuthToken(): string | null {
  return authToken;
}

async function apiFetch<T>(url: string, options: RequestInit = {}): Promise<T> {
  const headers = new Headers(options.headers || {});
  if (authToken) {
    headers.set('Authorization', `Bearer ${authToken}`);
  }
  if (!(options.body instanceof FormData) && options.body && !headers.has('Content-Type')) {
    headers.set('Content-Type', 'application/json');
  }

  const res = await fetch(url, { ...options, headers });
  if (!res.ok) {
    let errMsg = `Erreur serveur (${res.status})`;
    try {
      const data = (await res.json()) as { error?: string };
      if (data.error) errMsg = data.error;
    } catch {
      // ignore non-json error
    }
    throw new Error(errMsg);
  }
  return (await res.json()) as T;
}

export async function login(username: string, password: string): Promise<{ token: string; user: AuthUser }> {
  const result = await apiFetch<{ token: string; user: AuthUser }>('/api/auth/login', {
    method: 'POST',
    body: JSON.stringify({ username, password }),
  });
  setAuthToken(result.token);
  return result;
}

export async function changePassword(currentPassword: string, newPassword: string): Promise<{ ok: boolean }> {
  return apiFetch('/api/auth/change-password', {
    method: 'POST',
    body: JSON.stringify({ currentPassword, newPassword }),
  });
}

export async function fetchPortfolioSummary(): Promise<PortfolioSummary> {
  return apiFetch<PortfolioSummary>('/api/portfolio/summary');
}

export async function fetchPortfolioMeta(): Promise<ProjectOverviewMeta[]> {
  const data = await apiFetch<{ meta: ProjectOverviewMeta[] }>('/api/portfolio/meta');
  return data.meta;
}

export async function fetchProjects(): Promise<Project[]> {
  const data = await apiFetch<{ projects: Project[] }>('/api/projects');
  return data.projects;
}

export async function fetchProjectBundle(id: number): Promise<ProjectBundle> {
  return apiFetch<ProjectBundle>(`/api/projects/${id}`);
}

export async function createProject(payload: ProjectInputPayload): Promise<ProjectBundle> {
  return apiFetch<ProjectBundle>('/api/projects', {
    method: 'POST',
    body: JSON.stringify(payload),
  });
}

export async function updateProject(id: number, payload: ProjectInputPayload): Promise<ProjectBundle> {
  return apiFetch<ProjectBundle>(`/api/projects/${id}`, {
    method: 'PUT',
    body: JSON.stringify(payload),
  });
}

export async function deleteProject(id: number): Promise<void> {
  await apiFetch(`/api/projects/${id}`, { method: 'DELETE' });
}

export interface ExcelParseResponse {
  valid: boolean;
  errors: string[];
  warnings: string[];
  detectedSheets: string[];
  payload?: ProjectInputPayload;
}

export async function parseExcelFile(file: File): Promise<ExcelParseResponse> {
  const form = new FormData();
  form.append('file', file);
  return apiFetch<ExcelParseResponse>('/api/excel/parse', {
    method: 'POST',
    body: form,
  });
}

export async function importExcelFile(
  file: File,
  overwrite: boolean
): Promise<{ bundle: ProjectBundle; warnings: string[]; detectedSheets: string[] }> {
  const form = new FormData();
  form.append('file', file);
  form.append('overwrite', overwrite ? 'true' : 'false');
  return apiFetch('/api/excel/import', {
    method: 'POST',
    body: form,
  });
}

async function downloadWithAuth(url: string, fallbackName: string): Promise<void> {
  const headers = new Headers();
  if (authToken) headers.set('Authorization', `Bearer ${authToken}`);
  const res = await fetch(url, { headers });
  if (!res.ok) {
    throw new Error('Échec du téléchargement du fichier.');
  }
  const blob = await res.blob();
  const objUrl = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = objUrl;
  a.download = fallbackName;
  document.body.appendChild(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(objUrl);
}

export async function downloadExcelTemplate(): Promise<void> {
  await downloadWithAuth('/api/excel/template', 'Modele_GEREP_7_Feuilles.xlsx');
}

export async function exportProjectExcel(projectId: number, projectCode: string): Promise<void> {
  await downloadWithAuth(`/api/excel/export/${projectId}`, `${projectCode}_GEREP.xlsx`);
}

export async function fetchAllPbixReports(): Promise<PbixReport[]> {
  const data = await apiFetch<{ reports: PbixReport[] }>('/api/pbix');
  return data.reports;
}

export async function uploadPbixFile(
  projectId: number,
  file: File,
  meta?: { workspaceId?: string; reportId?: string; datasetId?: string; embedUrl?: string }
): Promise<PbixReport> {
  const form = new FormData();
  form.append('file', file);
  if (meta?.workspaceId) form.append('workspaceId', meta.workspaceId);
  if (meta?.reportId) form.append('reportId', meta.reportId);
  if (meta?.datasetId) form.append('datasetId', meta.datasetId);
  if (meta?.embedUrl) form.append('embedUrl', meta.embedUrl);
  const res = await apiFetch<{ report: PbixReport }>(`/api/pbix/upload/${projectId}`, {
    method: 'POST',
    body: form,
  });
  return res.report;
}

export async function updatePbixConfig(
  projectId: number,
  config: {
    embedMode: 'native_bi' | 'powerbi_service';
    workspaceId?: string;
    reportId?: string;
    datasetId?: string;
    embedUrl?: string;
    notes?: string;
  }
): Promise<PbixReport> {
  const res = await apiFetch<{ report: PbixReport }>(`/api/pbix/config/${projectId}`, {
    method: 'PUT',
    body: JSON.stringify(config),
  });
  return res.report;
}

export async function downloadPbixFile(projectId: number, fileName: string): Promise<void> {
  await downloadWithAuth(`/api/pbix/download/${projectId}`, fileName);
}

export async function fetchPowerBiStatus(): Promise<PowerBiConfigStatus & { defaultCapacityType: string }> {
  return apiFetch('/api/powerbi/status');
}

export async function updatePowerBiSettings(defaultWorkspaceId: string, defaultCapacityType: string): Promise<void> {
  await apiFetch('/api/powerbi/settings', {
    method: 'PUT',
    body: JSON.stringify({ defaultWorkspaceId, defaultCapacityType }),
  });
}

export async function requestPowerBiEmbedToken(projectId: number): Promise<{
  embedToken: string;
  embedUrl: string;
  expiration: string;
}> {
  return apiFetch(`/api/powerbi/embed-token/${projectId}`, { method: 'POST' });
}
