import { auth } from '../firebase.ts';
import {
  buildPortfolioMetaFromProjects,
  computePortfolioSummary,
  deleteProjectFirestore,
  getPowerBiSettingsFirestore,
  getProjectBundleFirestore,
  listAllPbixReportsFirestore,
  listWorkspaceProjects,
  savePowerBiSettingsFirestore,
  saveProjectBundleFirestore,
  upsertPbixReportFirestore,
} from './firestoreProjects.ts';
import type {
  PbixPageMeta,
  PbixReport,
  PortfolioSummary,
  PowerBiConfigStatus,
  Project,
  ProjectBundle,
  ProjectInputPayload,
  ProjectOverviewMeta,
} from '../types/project.ts';

async function apiFetch<T>(url: string, options: RequestInit = {}): Promise<T> {
  const headers = new Headers(options.headers || {});
  const currentUser = auth.currentUser;
  if (currentUser) {
    try {
      const token = await currentUser.getIdToken();
      headers.set('Authorization', `Bearer ${token}`);
    } catch {
      // Proceed without token on stateless transform endpoints
    }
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

export async function fetchPortfolioSnapshot(): Promise<{
  projects: Project[];
  meta: ProjectOverviewMeta[];
  summary: PortfolioSummary;
}> {
  const projects = await listWorkspaceProjects();
  return {
    projects,
    meta: buildPortfolioMetaFromProjects(projects),
    summary: computePortfolioSummary(projects),
  };
}

export async function fetchPortfolioSummary(): Promise<PortfolioSummary> {
  const projects = await listWorkspaceProjects();
  return computePortfolioSummary(projects);
}

export async function fetchPortfolioMeta(): Promise<ProjectOverviewMeta[]> {
  const projects = await listWorkspaceProjects();
  return buildPortfolioMetaFromProjects(projects);
}

export async function fetchProjects(): Promise<Project[]> {
  return listWorkspaceProjects();
}

export async function fetchProjectBundle(id: string): Promise<ProjectBundle> {
  return getProjectBundleFirestore(id);
}

export async function createProject(payload: ProjectInputPayload): Promise<ProjectBundle> {
  return saveProjectBundleFirestore(payload);
}

export async function updateProject(id: string, payload: ProjectInputPayload): Promise<ProjectBundle> {
  return saveProjectBundleFirestore(payload, { existingProjectId: id, overwrite: true });
}

export async function deleteProject(id: string): Promise<void> {
  await deleteProjectFirestore(id);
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
  const parsed = await parseExcelFile(file);
  if (!parsed.valid || !parsed.payload) {
    throw new Error(parsed.errors.join(' ') || 'Le fichier Excel contient des erreurs.');
  }

  const bundle = await saveProjectBundleFirestore(parsed.payload, { overwrite });
  return {
    bundle,
    warnings: parsed.warnings,
    detectedSheets: parsed.detectedSheets,
  };
}

function triggerBlobDownload(blob: Blob, filename: string): void {
  const objUrl = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = objUrl;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(objUrl);
}

export async function downloadExcelTemplate(): Promise<void> {
  const res = await fetch('/api/excel/template');
  if (!res.ok) {
    throw new Error('Échec du téléchargement du modèle Excel.');
  }
  const blob = await res.blob();
  triggerBlobDownload(blob, 'Modele_GEREP_7_Feuilles.xlsx');
}

export async function exportProjectExcel(projectId: string, projectCode: string): Promise<void> {
  const bundle = await getProjectBundleFirestore(projectId);
  const res = await fetch('/api/excel/export-bundle', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ bundle }),
  });
  if (!res.ok) {
    throw new Error("Échec de l'export Excel du projet.");
  }
  const blob = await res.blob();
  triggerBlobDownload(blob, `${projectCode}_GEREP.xlsx`);
}

export async function fetchAllPbixReports(): Promise<PbixReport[]> {
  return listAllPbixReportsFirestore();
}

export async function uploadPbixFile(
  projectId: string,
  file: File,
  meta?: { workspaceId?: string; reportId?: string; datasetId?: string; embedUrl?: string }
): Promise<PbixReport> {
  const bundle = await getProjectBundleFirestore(projectId);
  const form = new FormData();
  form.append('file', file);
  form.append('projectCode', bundle.project.projectCode);

  const inspected = await apiFetch<{
    fileName: string;
    fileSizeBytes: number;
    pages: PbixPageMeta[];
    tables: string[];
    notes: string;
  }>('/api/pbix/inspect', {
    method: 'POST',
    body: form,
  });

  const workspaceId = meta?.workspaceId?.trim() || '';
  const reportId = meta?.reportId?.trim() || '';
  const embedMode = workspaceId && reportId ? 'powerbi_service' : 'native_bi';

  return upsertPbixReportFirestore(projectId, {
    fileName: inspected.fileName,
    fileSizeBytes: inspected.fileSizeBytes,
    embedMode,
    workspaceId,
    reportId,
    datasetId: meta?.datasetId?.trim() || '',
    embedUrl: meta?.embedUrl?.trim() || '',
    pages: inspected.pages,
    tables: inspected.tables,
    notes: inspected.notes,
  });
}

export async function updatePbixConfig(
  projectId: string,
  config: {
    embedMode: 'native_bi' | 'powerbi_service';
    workspaceId?: string;
    reportId?: string;
    datasetId?: string;
    embedUrl?: string;
    notes?: string;
  }
): Promise<PbixReport> {
  if (config.embedUrl && !/^https:\/\/app\.powerbi\.com\//i.test(config.embedUrl.trim())) {
    throw new Error("L'URL d'intégration doit commencer par https://app.powerbi.com/");
  }

  const bundle = await getProjectBundleFirestore(projectId);
  const current = bundle.pbixReport;

  return upsertPbixReportFirestore(projectId, {
    fileName: current?.fileName || `Dashboard_${bundle.project.projectCode}.pbix`,
    fileSizeBytes: current?.fileSizeBytes || 0,
    embedMode: config.embedMode === 'powerbi_service' ? 'powerbi_service' : 'native_bi',
    workspaceId: config.workspaceId?.trim() || '',
    reportId: config.reportId?.trim() || '',
    datasetId: config.datasetId?.trim() || '',
    embedUrl: config.embedUrl?.trim() || '',
    pages: current?.pages || [],
    tables: current?.tables || ['Projet', 'Phases', 'Planning', 'Experts', 'Affectations', 'RH', 'Contrôle RH'],
    notes: config.notes?.trim() ?? current?.notes ?? '',
  });
}

export async function fetchPowerBiStatus(): Promise<PowerBiConfigStatus & { defaultCapacityType: string }> {
  const [serverStatus, settings] = await Promise.all([
    apiFetch<PowerBiConfigStatus>('/api/powerbi/status'),
    getPowerBiSettingsFirestore().catch(() => ({
      defaultWorkspaceId: '',
      defaultCapacityType: 'Prototype Natif (sans licence Embedded)',
    })),
  ]);
  return {
    ...serverStatus,
    defaultWorkspaceId: settings.defaultWorkspaceId || serverStatus.defaultWorkspaceId,
    defaultCapacityType: settings.defaultCapacityType,
  };
}

export async function updatePowerBiSettings(defaultWorkspaceId: string, defaultCapacityType: string): Promise<void> {
  await savePowerBiSettingsFirestore(defaultWorkspaceId, defaultCapacityType);
}
