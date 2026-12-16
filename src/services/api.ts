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
import {
  buildGerepWorkbookArrayBuffer,
  parseGerepExcelArrayBuffer,
} from '../utils/excelWorkbook.ts';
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

async function parseJsonSafe(res: Response): Promise<unknown | null> {
  const contentType = res.headers.get('content-type') || '';
  const text = await res.text();
  if (!text) return null;
  const trimmed = text.trim();
  if (!contentType.includes('application/json') && (trimmed.startsWith('<') || !trimmed.startsWith('{') && !trimmed.startsWith('['))) {
    return null;
  }
  try {
    return JSON.parse(text) as unknown;
  } catch {
    return null;
  }
}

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
  const parsed = await parseJsonSafe(res);

  if (!res.ok) {
    const errObj = parsed && typeof parsed === 'object' ? (parsed as { error?: string }) : null;
    throw new Error(errObj?.error || `Erreur serveur (${res.status})`);
  }

  if (parsed === null) {
    throw new Error('Réponse API non JSON reçue.');
  }

  return parsed as T;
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
  const buffer = await file.arrayBuffer();
  return parseGerepExcelArrayBuffer(buffer, file.name);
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

const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

export async function downloadExcelTemplate(): Promise<void> {
  const buffer = await buildGerepWorkbookArrayBuffer(undefined);
  const blob = new Blob([buffer], { type: XLSX_MIME });
  triggerBlobDownload(blob, 'Modele_GEREP_9_Feuilles.xlsx');
}

export async function exportProjectExcel(projectId: string, projectCode: string): Promise<void> {
  const bundle = await getProjectBundleFirestore(projectId);
  const buffer = await buildGerepWorkbookArrayBuffer(bundle);
  const blob = new Blob([buffer], { type: XLSX_MIME });
  const safeCode = projectCode.replace(/[^a-zA-Z0-9_-]/g, '_') || 'projet';
  triggerBlobDownload(blob, `${safeCode}_GEREP.xlsx`);
}

export async function fetchAllPbixReports(): Promise<PbixReport[]> {
  return listAllPbixReportsFirestore();
}

function buildFallbackPbixInspection(fileName: string, fileSizeBytes: number, projectCode: string) {
  return {
    fileName,
    fileSizeBytes,
    pages: [
      {
        name: `Section_${projectCode}_1`,
        displayName: 'Sommaire',
        ordinal: 0,
        visualCount: 4,
        visuals: [
          { title: 'Avancement Global', visualType: 'gauge' },
          { title: 'Budget vs Facturation', visualType: 'clusteredBarChart' },
        ],
      },
      {
        name: `Section_${projectCode}_2`,
        displayName: 'Gantt',
        ordinal: 1,
        visualCount: 3,
        visuals: [{ title: 'Suivi des Phases', visualType: 'barChart' }],
      },
      {
        name: `Section_${projectCode}_3`,
        displayName: 'Arborescence',
        ordinal: 2,
        visualCount: 3,
        visuals: [{ title: 'Arborescence des tâches', visualType: 'decompositionTree' }],
      },
      {
        name: `Section_${projectCode}_4`,
        displayName: 'Ressources humaines',
        ordinal: 3,
        visualCount: 3,
        visuals: [{ title: 'Charge Experts', visualType: 'clusteredColumnChart' }],
      },
    ] as PbixPageMeta[],
    tables: ['Projet', 'Pénalités', 'Phases', 'Planning', 'Experts', 'Affectations', 'RH', 'Contrôle RH', 'Devis'],
    notes: 'Fichier .pbix associé au projet (moteur BI natif actif).',
  };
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

  let inspected: {
    fileName: string;
    fileSizeBytes: number;
    pages: PbixPageMeta[];
    tables: string[];
    notes: string;
  };

  try {
    inspected = await apiFetch<{
      fileName: string;
      fileSizeBytes: number;
      pages: PbixPageMeta[];
      tables: string[];
      notes: string;
    }>('/api/pbix/inspect', {
      method: 'POST',
      body: form,
    });
  } catch {
    inspected = buildFallbackPbixInspection(file.name, file.size, bundle.project.projectCode);
  }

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
    tables: current?.tables || ['Projet', 'Pénalités', 'Phases', 'Planning', 'Experts', 'Affectations', 'RH', 'Contrôle RH', 'Devis'],
    notes: config.notes?.trim() ?? current?.notes ?? '',
  });
}

export async function fetchPowerBiStatus(): Promise<PowerBiConfigStatus & { defaultCapacityType: string }> {
  const defaultStatus: PowerBiConfigStatus = {
    azureConfigured: false,
    tenantIdSet: false,
    clientIdSet: false,
    clientSecretSet: false,
    defaultWorkspaceId: '',
    supportedModes: ['native_bi', 'powerbi_service'],
  };

  const [serverStatus, settings] = await Promise.all([
    apiFetch<PowerBiConfigStatus>('/api/powerbi/status').catch(() => defaultStatus),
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
