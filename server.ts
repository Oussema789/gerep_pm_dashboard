import 'dotenv/config';
import fs from 'node:fs';
import path from 'node:path';
import express from 'express';
import multer from 'multer';
import {
  createProjectBundle,
  deleteProjectById,
  getAppSetting,
  getPbixStoredPath,
  getPortfolioProjectMeta,
  getPortfolioSummary,
  getProjectBundle,
  getProjectByCode,
  getProjectById,
  initDatabase,
  listAllPbixReports,
  listProjects,
  setAppSetting,
  updateProjectBundle,
  upsertPbixReport,
} from './src/server/db.ts';
import {
  authenticateCredentials,
  requireAuth,
  signAuthToken,
  updateUserPassword,
  type AuthenticatedRequest,
} from './src/server/auth.ts';
import { buildGerepWorkbookBuffer, parseGerepExcelBuffer } from './src/server/excelService.ts';
import {
  generatePowerBiEmbedToken,
  getPowerBiConfigStatus,
  inspectPbixBuffer,
  PBIX_UPLOAD_DIR,
  resolveSafePbixPath,
} from './src/server/pbixService.ts';
import type { ProjectInputPayload } from './src/types/project.ts';

initDatabase();

const app = express();
const PORT = 3000;

app.set('trust proxy', 1);
app.use(express.json({ limit: '10mb' }));

const uploadExcel = multer({
  storage: multer.memoryStorage(),
  limits: { fileSize: 25 * 1024 * 1024 },
});

const uploadPbix = multer({
  storage: multer.memoryStorage(),
  limits: { fileSize: 100 * 1024 * 1024 },
});

app.get('/api/health', (_req, res) => {
  res.json({ status: 'ok' });
});

// Authentication routes
app.post('/api/auth/login', (req, res) => {
  const { username, password } = req.body as { username?: unknown; password?: unknown };
  if (typeof username !== 'string' || typeof password !== 'string' || !username.trim() || !password) {
    res.status(400).json({ error: 'Veuillez renseigner un identifiant et un mot de passe.' });
    return;
  }

  const user = authenticateCredentials(username, password);
  if (!user) {
    res.status(401).json({ error: 'Identifiant ou mot de passe incorrect.' });
    return;
  }

  const token = signAuthToken(user);
  res.json({ token, user });
});

app.get('/api/auth/me', requireAuth, (req: AuthenticatedRequest, res) => {
  res.json({ user: req.authUser });
});

app.post('/api/auth/change-password', requireAuth, (req: AuthenticatedRequest, res) => {
  const { currentPassword, newPassword } = req.body as { currentPassword?: unknown; newPassword?: unknown };
  if (typeof currentPassword !== 'string' || typeof newPassword !== 'string') {
    res.status(400).json({ error: 'Paramètres invalides.' });
    return;
  }
  const result = updateUserPassword(req.authUser!.id, currentPassword, newPassword);
  if (!result.ok) {
    res.status(400).json({ error: result.error });
    return;
  }
  res.json({ ok: true });
});

// Portfolio & Projects routes
app.get('/api/portfolio/summary', requireAuth, (_req, res) => {
  try {
    res.json(getPortfolioSummary());
  } catch {
    res.status(500).json({ error: 'Erreur lors du calcul des indicateurs du portefeuille.' });
  }
});

app.get('/api/portfolio/meta', requireAuth, (_req, res) => {
  try {
    res.json({ meta: getPortfolioProjectMeta() });
  } catch {
    res.status(500).json({ error: 'Erreur lors de la récupération des métadonnées projets.' });
  }
});

app.get('/api/projects', requireAuth, (_req, res) => {
  try {
    res.json({ projects: listProjects() });
  } catch {
    res.status(500).json({ error: 'Erreur lors de la récupération des projets.' });
  }
});

app.get('/api/projects/:id', requireAuth, (req, res) => {
  const id = Number(req.params.id);
  if (!Number.isInteger(id) || id <= 0) {
    res.status(400).json({ error: 'Identifiant de projet invalide.' });
    return;
  }
  try {
    const bundle = getProjectBundle(id);
    if (!bundle) {
      res.status(404).json({ error: 'Projet introuvable.' });
      return;
    }
    res.json(bundle);
  } catch {
    res.status(500).json({ error: 'Erreur lors du chargement du projet.' });
  }
});

function validateProjectPayload(body: unknown): { valid: boolean; error?: string; payload?: ProjectInputPayload } {
  if (!body || typeof body !== 'object') {
    return { valid: false, error: 'Corps de requête invalide.' };
  }
  const data = body as Partial<ProjectInputPayload>;
  if (!data.project || typeof data.project !== 'object') {
    return { valid: false, error: 'Informations générales du projet manquantes.' };
  }
  const p = data.project;
  if (!p.projectCode?.trim() || !p.title?.trim() || !p.client?.trim() || !p.projectManager?.trim()) {
    return { valid: false, error: 'Les champs Project ID, Intitulé, Client et Chef de projet sont obligatoires.' };
  }
  if (!p.startDate || !p.endDate) {
    return { valid: false, error: 'Les dates de début et de fin sont obligatoires.' };
  }
  return {
    valid: true,
    payload: {
      project: {
        projectCode: p.projectCode.trim(),
        title: p.title.trim(),
        client: p.client.trim(),
        projectManager: p.projectManager.trim(),
        year: Number(p.year) || Number(p.startDate.slice(0, 4)) || 2026,
        signatureDate: p.signatureDate || p.startDate,
        startDate: p.startDate,
        endDate: p.endDate,
        contractDurationDays: Number(p.contractDurationDays) || 0,
        durationMonths: Number(p.durationMonths) || Math.max(1, Math.round((Number(p.contractDurationDays) || 365) / 30)),
        contractAmount: Number(p.contractAmount) || 0,
        billedAmount: Number(p.billedAmount) || 0,
        progress: Math.min(100, Math.max(0, Number(p.progress) || 0)),
        status: p.status || 'En cours',
        sector: p.sector?.trim() || 'Environnement & Ingénierie',
        currency: p.currency?.trim() || 'TND',
        currentPhaseNumber: Number(p.currentPhaseNumber ?? 1),
        currentPhaseStatus: p.currentPhaseStatus?.trim() || p.status || 'En cours',
        sourceType: p.sourceType || 'manual',
      },
      phases: Array.isArray(data.phases) ? data.phases : [],
      tasks: Array.isArray(data.tasks) ? data.tasks : [],
      experts: Array.isArray(data.experts) ? data.experts : [],
      assignments: Array.isArray(data.assignments) ? data.assignments : [],
      hrEntries: Array.isArray(data.hrEntries) ? data.hrEntries : [],
      hrControls: Array.isArray(data.hrControls) ? data.hrControls : [],
    },
  };
}

app.post('/api/projects', requireAuth, (req, res) => {
  const check = validateProjectPayload(req.body);
  if (!check.valid || !check.payload) {
    res.status(400).json({ error: check.error });
    return;
  }

  const existing = getProjectByCode(check.payload.project.projectCode);
  if (existing) {
    res.status(409).json({ error: `Un projet avec l'identifiant "${check.payload.project.projectCode}" existe déjà.` });
    return;
  }

  try {
    const bundle = createProjectBundle(check.payload);
    res.status(201).json(bundle);
  } catch {
    res.status(500).json({ error: 'Erreur lors de la création du projet.' });
  }
});

app.put('/api/projects/:id', requireAuth, (req, res) => {
  const id = Number(req.params.id);
  if (!Number.isInteger(id) || id <= 0) {
    res.status(400).json({ error: 'Identifiant de projet invalide.' });
    return;
  }

  const check = validateProjectPayload(req.body);
  if (!check.valid || !check.payload) {
    res.status(400).json({ error: check.error });
    return;
  }

  const conflict = getProjectByCode(check.payload.project.projectCode);
  if (conflict && conflict.id !== id) {
    res.status(409).json({ error: `Un autre projet utilise déjà l'identifiant "${check.payload.project.projectCode}".` });
    return;
  }

  try {
    const updated = updateProjectBundle(id, check.payload);
    if (!updated) {
      res.status(404).json({ error: 'Projet introuvable.' });
      return;
    }
    res.json(updated);
  } catch {
    res.status(500).json({ error: 'Erreur lors de la mise à jour du projet.' });
  }
});

app.delete('/api/projects/:id', requireAuth, (req, res) => {
  const id = Number(req.params.id);
  if (!Number.isInteger(id) || id <= 0) {
    res.status(400).json({ error: 'Identifiant de projet invalide.' });
    return;
  }
  try {
    const deleted = deleteProjectById(id);
    if (!deleted) {
      res.status(404).json({ error: 'Projet introuvable.' });
      return;
    }
    res.json({ ok: true });
  } catch {
    res.status(500).json({ error: 'Erreur lors de la suppression du projet.' });
  }
});

// Excel import / export routes
app.post('/api/excel/parse', requireAuth, uploadExcel.single('file'), async (req, res) => {
  if (!req.file) {
    res.status(400).json({ error: 'Aucun fichier Excel fourni.' });
    return;
  }
  if (!/\.xlsx$/i.test(req.file.originalname)) {
    res.status(400).json({ error: 'Format non supporté. Veuillez importer un fichier .xlsx.' });
    return;
  }
  const result = await parseGerepExcelBuffer(req.file.buffer, req.file.originalname);
  res.json(result);
});

app.post('/api/excel/import', requireAuth, uploadExcel.single('file'), async (req, res) => {
  if (!req.file) {
    res.status(400).json({ error: 'Aucun fichier Excel fourni.' });
    return;
  }
  if (!/\.xlsx$/i.test(req.file.originalname)) {
    res.status(400).json({ error: 'Format non supporté. Veuillez importer un fichier .xlsx.' });
    return;
  }

  const parsed = await parseGerepExcelBuffer(req.file.buffer, req.file.originalname);
  if (!parsed.valid || !parsed.payload) {
    res.status(400).json({ error: parsed.errors.join(' '), details: parsed });
    return;
  }

  try {
    const overwrite = req.body?.overwrite === 'true' || req.body?.overwrite === true;
    const existing = getProjectByCode(parsed.payload.project.projectCode);
    let bundle;
    if (existing) {
      if (!overwrite) {
        res.status(409).json({
          error: `Le projet ${parsed.payload.project.projectCode} existe déjà. Activez l'option de mise à jour pour écraser ses données.`,
          existingId: existing.id,
        });
        return;
      }
      bundle = updateProjectBundle(existing.id, parsed.payload);
    } else {
      bundle = createProjectBundle(parsed.payload);
    }
    res.status(201).json({ bundle, warnings: parsed.warnings, detectedSheets: parsed.detectedSheets });
  } catch {
    res.status(500).json({ error: "Erreur lors de l'enregistrement des données Excel." });
  }
});

app.get('/api/excel/template', requireAuth, async (_req, res) => {
  const refProject = getProjectByCode('405-26') ?? listProjects()[0];
  const refBundle = refProject ? getProjectBundle(refProject.id) ?? undefined : undefined;
  const buf = await buildGerepWorkbookBuffer(refBundle);
  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.setHeader('Content-Disposition', 'attachment; filename="Modele_GEREP_7_Feuilles.xlsx"');
  res.send(buf);
});

app.get('/api/excel/export/:id', requireAuth, async (req, res) => {
  const id = Number(req.params.id);
  if (!Number.isInteger(id) || id <= 0) {
    res.status(400).json({ error: 'Identifiant invalide.' });
    return;
  }
  const bundle = getProjectBundle(id);
  if (!bundle) {
    res.status(404).json({ error: 'Projet introuvable.' });
    return;
  }
  const safeCode = bundle.project.projectCode.replace(/[^a-zA-Z0-9_-]/g, '_');
  const buf = await buildGerepWorkbookBuffer(bundle);
  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.setHeader('Content-Disposition', `attachment; filename="${safeCode}_GEREP.xlsx"`);
  res.send(buf);
});

// Power BI / PBIX routes
app.get('/api/pbix', requireAuth, (_req, res) => {
  try {
    res.json({ reports: listAllPbixReports() });
  } catch {
    res.status(500).json({ error: 'Erreur lors de la récupération des rapports Power BI.' });
  }
});

app.post('/api/pbix/upload/:projectId', requireAuth, uploadPbix.single('file'), (req, res) => {
  const projectId = Number(req.params.projectId);
  if (!Number.isInteger(projectId) || projectId <= 0) {
    res.status(400).json({ error: 'Identifiant de projet invalide.' });
    return;
  }
  const project = getProjectById(projectId);
  if (!project) {
    res.status(404).json({ error: 'Projet introuvable.' });
    return;
  }
  if (!req.file) {
    res.status(400).json({ error: 'Aucun fichier .pbix fourni.' });
    return;
  }
  if (!/\.pbix$/i.test(req.file.originalname)) {
    res.status(400).json({ error: 'Seuls les fichiers Power BI (.pbix) sont acceptés.' });
    return;
  }

  try {
    const safeFileName = `${project.projectCode.replace(/[^a-zA-Z0-9_-]/g, '_')}_${Date.now()}_${path.basename(req.file.originalname)}`;
    const destPath = resolveSafePbixPath(safeFileName);
    fs.writeFileSync(destPath, req.file.buffer);

    const inspected = inspectPbixBuffer(req.file.buffer, project.projectCode);
    const workspaceId = typeof req.body?.workspaceId === 'string' ? req.body.workspaceId.trim() : '';
    const reportId = typeof req.body?.reportId === 'string' ? req.body.reportId.trim() : '';
    const datasetId = typeof req.body?.datasetId === 'string' ? req.body.datasetId.trim() : '';
    const embedUrl = typeof req.body?.embedUrl === 'string' ? req.body.embedUrl.trim() : '';
    const embedMode = workspaceId && reportId ? 'powerbi_service' : 'native_bi';

    const saved = upsertPbixReport({
      projectId,
      fileName: path.basename(req.file.originalname),
      storedPath: destPath,
      fileSizeBytes: req.file.size,
      embedMode,
      workspaceId,
      reportId,
      datasetId,
      embedUrl,
      pages: inspected.pages,
      tables: inspected.tables,
      notes: inspected.notes,
    });

    res.status(201).json({ report: saved });
  } catch {
    res.status(500).json({ error: "Erreur lors de l'enregistrement du fichier .pbix." });
  }
});

app.put('/api/pbix/config/:projectId', requireAuth, (req, res) => {
  const projectId = Number(req.params.projectId);
  if (!Number.isInteger(projectId) || projectId <= 0) {
    res.status(400).json({ error: 'Identifiant de projet invalide.' });
    return;
  }
  const bundle = getProjectBundle(projectId);
  if (!bundle) {
    res.status(404).json({ error: 'Projet introuvable.' });
    return;
  }

  const body = req.body as {
    embedMode?: 'native_bi' | 'powerbi_service';
    workspaceId?: string;
    reportId?: string;
    datasetId?: string;
    embedUrl?: string;
    notes?: string;
  };

  if (body.embedUrl && !/^https:\/\/app\.powerbi\.com\//i.test(body.embedUrl.trim())) {
    res.status(400).json({ error: "L'URL d'intégration doit commencer par https://app.powerbi.com/" });
    return;
  }

  const current = bundle.pbixReport;
  const saved = upsertPbixReport({
    projectId,
    fileName: current?.fileName || `Dashboard_${bundle.project.projectCode}.pbix`,
    storedPath: '',
    fileSizeBytes: current?.fileSizeBytes || 0,
    embedMode: body.embedMode === 'powerbi_service' ? 'powerbi_service' : 'native_bi',
    workspaceId: body.workspaceId?.trim() || '',
    reportId: body.reportId?.trim() || '',
    datasetId: body.datasetId?.trim() || '',
    embedUrl: body.embedUrl?.trim() || '',
    pages: current?.pages || [],
    tables: current?.tables || ['Projet', 'Phases', 'Planning', 'Experts', 'Affectations', 'RH', 'Contrôle RH'],
    notes: body.notes?.trim() ?? current?.notes ?? '',
  });

  res.json({ report: saved });
});

app.get('/api/pbix/download/:projectId', requireAuth, (req, res) => {
  const projectId = Number(req.params.projectId);
  if (!Number.isInteger(projectId) || projectId <= 0) {
    res.status(400).json({ error: 'Identifiant invalide.' });
    return;
  }
  const info = getPbixStoredPath(projectId);
  if (!info) {
    res.status(404).json({ error: 'Aucun fichier .pbix stocké sur le serveur pour ce projet.' });
    return;
  }
  const resolved = path.resolve(info.storedPath);
  if (!resolved.startsWith(PBIX_UPLOAD_DIR + path.sep) || !fs.existsSync(resolved)) {
    res.status(404).json({ error: 'Fichier introuvable sur le disque.' });
    return;
  }
  res.download(resolved, info.fileName);
});

app.get('/api/powerbi/status', requireAuth, (_req, res) => {
  res.json({
    ...getPowerBiConfigStatus(),
    defaultWorkspaceId: getAppSetting('default_powerbi_workspace_id') || process.env.POWERBI_WORKSPACE_ID || '',
    defaultCapacityType: getAppSetting('default_powerbi_capacity') || 'Prototype Natif (sans licence Embedded)',
  });
});

app.put('/api/powerbi/settings', requireAuth, (req, res) => {
  const { defaultWorkspaceId, defaultCapacityType } = req.body as {
    defaultWorkspaceId?: string;
    defaultCapacityType?: string;
  };
  if (typeof defaultWorkspaceId === 'string') {
    setAppSetting('default_powerbi_workspace_id', defaultWorkspaceId.trim());
  }
  if (typeof defaultCapacityType === 'string') {
    setAppSetting('default_powerbi_capacity', defaultCapacityType.trim());
  }
  res.json({ ok: true });
});

app.post('/api/powerbi/embed-token/:projectId', requireAuth, async (req, res) => {
  const projectId = Number(req.params.projectId);
  if (!Number.isInteger(projectId) || projectId <= 0) {
    res.status(400).json({ error: 'Identifiant invalide.' });
    return;
  }
  const bundle = getProjectBundle(projectId);
  if (!bundle?.pbixReport) {
    res.status(404).json({ error: 'Aucune configuration Power BI trouvée pour ce projet.' });
    return;
  }
  const workspaceId = bundle.pbixReport.workspaceId || getAppSetting('default_powerbi_workspace_id');
  const reportId = bundle.pbixReport.reportId;

  const result = await generatePowerBiEmbedToken(workspaceId, reportId);
  if (!result.ok) {
    res.status(422).json({ error: result.error, fallbackMode: 'native_bi' });
    return;
  }
  res.json(result);
});

async function startServer(): Promise<void> {
  if (process.env.NODE_ENV !== 'production') {
    const { createServer: createViteServer } = await import('vite');
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    const distDir = path.resolve(process.cwd(), 'dist');
    app.use(express.static(distDir));
    app.get('*', (_req, res) => {
      res.sendFile(path.join(distDir, 'index.html'));
    });
  }

  app.listen(PORT, '0.0.0.0', () => {
    console.log(`GEREP Project Management server running on http://localhost:${PORT}`);
  });
}

startServer().catch((err) => {
  console.error('Server failed to start:', err);
  process.exit(1);
});
