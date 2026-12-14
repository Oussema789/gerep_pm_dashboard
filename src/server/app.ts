import 'dotenv/config';
import path from 'node:path';
import express from 'express';
import multer from 'multer';
import { buildGerepWorkbookBuffer, parseGerepExcelBuffer } from './excelService.ts';
import {
  generatePowerBiEmbedToken,
  getPowerBiConfigStatus,
  inspectPbixBuffer,
} from './pbixService.ts';
import type { ProjectBundle } from '../types/project.ts';

export const app = express();

app.set('trust proxy', 1);
app.use(express.json({ limit: '15mb' }));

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

// Stateless Excel parsing, template generation, and export routes
app.post('/api/excel/parse', uploadExcel.single('file'), async (req, res) => {
  if (!req.file) {
    res.status(400).json({ error: 'Aucun fichier Excel fourni.' });
    return;
  }
  if (!/\.xlsx$/i.test(req.file.originalname)) {
    res.status(400).json({ error: 'Format non supporté. Veuillez importer un fichier .xlsx.' });
    return;
  }
  try {
    const result = await parseGerepExcelBuffer(req.file.buffer, req.file.originalname);
    res.json(result);
  } catch {
    res.status(500).json({ error: 'Erreur lors de l’analyse du fichier Excel.' });
  }
});

app.get('/api/excel/template', async (_req, res) => {
  try {
    const buf = await buildGerepWorkbookBuffer(undefined);
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', 'attachment; filename="Modele_GEREP_7_Feuilles.xlsx"');
    res.send(buf);
  } catch {
    res.status(500).json({ error: 'Erreur lors de la génération du modèle Excel.' });
  }
});

app.post('/api/excel/export-bundle', async (req, res) => {
  const { bundle } = (req.body || {}) as { bundle?: ProjectBundle };
  if (!bundle || !bundle.project || !bundle.project.projectCode) {
    res.status(400).json({ error: 'Données du projet manquantes pour l’export Excel.' });
    return;
  }
  try {
    const safeCode = bundle.project.projectCode.replace(/[^a-zA-Z0-9_-]/g, '_');
    const buf = await buildGerepWorkbookBuffer(bundle);
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', `attachment; filename="${safeCode}_GEREP.xlsx"`);
    res.send(buf);
  } catch {
    res.status(500).json({ error: 'Erreur lors de la génération du fichier Excel.' });
  }
});

// Stateless Power BI (.pbix) inspection & status routes
app.post('/api/pbix/inspect', uploadPbix.single('file'), (req, res) => {
  if (!req.file) {
    res.status(400).json({ error: 'Aucun fichier .pbix fourni.' });
    return;
  }
  if (!/\.pbix$/i.test(req.file.originalname)) {
    res.status(400).json({ error: 'Seuls les fichiers Power BI (.pbix) sont acceptés.' });
    return;
  }

  try {
    const projectCode = typeof req.body?.projectCode === 'string' && req.body.projectCode.trim()
      ? req.body.projectCode.trim()
      : 'PROJET';
    const inspected = inspectPbixBuffer(req.file.buffer, projectCode);
    res.json({
      fileName: path.basename(req.file.originalname),
      fileSizeBytes: req.file.size,
      pages: inspected.pages,
      tables: inspected.tables,
      notes: inspected.notes,
    });
  } catch {
    res.status(500).json({ error: 'Erreur lors de l’analyse du fichier .pbix.' });
  }
});

app.get('/api/powerbi/status', (_req, res) => {
  res.json(getPowerBiConfigStatus());
});

app.post('/api/powerbi/embed-token', async (req, res) => {
  const { workspaceId, reportId } = (req.body || {}) as { workspaceId?: string; reportId?: string };
  const result = await generatePowerBiEmbedToken(workspaceId || '', reportId || '');
  if (!result.ok) {
    res.status(422).json({ error: result.error, fallbackMode: 'native_bi' });
    return;
  }
  res.json(result);
});

app.use('/api', (_req, res) => {
  res.status(404).json({ error: 'Route API introuvable.' });
});

export default app;
