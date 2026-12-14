import ExcelJS from 'exceljs';
import type {
  ActivityType,
  Assignment,
  Expert,
  HrControl,
  HrEntry,
  Phase,
  ProjectBundle,
  ProjectInputPayload,
  ProjectStatus,
  Task,
  TaskStatus,
} from '../types/project.ts';

function normalizeKey(input: string): string {
  return input
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    .replace(/[^a-z0-9]/g, '');
}

function findWorksheet(workbook: ExcelJS.Workbook, candidates: string[]): ExcelJS.Worksheet | null {
  const normalizedCandidates = candidates.map(normalizeKey);
  for (const ws of workbook.worksheets) {
    if (normalizedCandidates.includes(normalizeKey(ws.name))) {
      return ws;
    }
  }
  return null;
}

function unwrapCellValue(val: ExcelJS.CellValue): unknown {
  if (val === null || val === undefined) return '';
  if (typeof val === 'object') {
    if (val instanceof Date) return val;
    if ('result' in val && val.result !== undefined) return val.result;
    if ('richText' in val && Array.isArray(val.richText)) {
      return val.richText.map((r) => r.text).join('');
    }
    if ('text' in val && typeof val.text === 'string') return val.text;
  }
  return val;
}

function worksheetToObjects(ws: ExcelJS.Worksheet): Array<Record<string, unknown>> {
  const rows: Array<Record<string, unknown>> = [];
  let headers: string[] = [];

  ws.eachRow({ includeEmpty: false }, (row, rowNumber) => {
    const values: unknown[] = [];
    row.eachCell({ includeEmpty: true }, (cell, colNumber) => {
      values[colNumber - 1] = unwrapCellValue(cell.value);
    });

    if (rowNumber === 1 || headers.length === 0) {
      headers = values.map((v, idx) => String(v ?? '').trim() || `Col${idx + 1}`);
      return;
    }

    const obj: Record<string, unknown> = {};
    let hasNonEmpty = false;
    for (let i = 0; i < headers.length; i++) {
      const val = values[i] ?? '';
      if (String(val).trim() !== '') hasNonEmpty = true;
      obj[headers[i]] = val;
    }
    if (hasNonEmpty) rows.push(obj);
  });

  return rows;
}

function parseProjectSheet(ws: ExcelJS.Worksheet): Record<string, unknown> {
  const objRows = worksheetToObjects(ws);
  if (objRows.length === 1) {
    return objRows[0];
  }

  const kvObj: Record<string, unknown> = {};
  let kvHits = 0;
  ws.eachRow({ includeEmpty: false }, (row) => {
    const k = String(unwrapCellValue(row.getCell(1).value) ?? '').trim();
    const v = unwrapCellValue(row.getCell(2).value);
    if (k) {
      kvObj[k] = v;
      kvHits += 1;
    }
  });

  if (objRows.length > 0 && kvHits >= 4) {
    const firstKeys = Object.keys(objRows[0]).map(normalizeKey);
    const looksHorizontal = firstKeys.some(
      (k) => k === 'projectid' || k === 'intitule' || k === 'objet' || k === 'client'
    );
    return looksHorizontal ? objRows[0] : kvObj;
  }

  return objRows[0] ?? kvObj;
}

function parseNumber(val: unknown, fallback = 0): number {
  if (typeof val === 'number' && Number.isFinite(val)) return val;
  if (typeof val === 'string') {
    const cleaned = val.replace(/\s+/g, '').replace(/%/g, '').replace(/,/g, '.').replace(/[^\d.-]/g, '');
    const n = Number(cleaned);
    return Number.isFinite(n) ? n : fallback;
  }
  return fallback;
}

function parseDateValue(val: unknown, fallback = ''): string {
  if (val instanceof Date && !Number.isNaN(val.getTime())) {
    return val.toISOString().slice(0, 10);
  }
  if (typeof val === 'number' && val > 20000 && val < 80000) {
    const epoch = new Date(Date.UTC(1899, 11, 30));
    const ms = epoch.getTime() + val * 86400 * 1000;
    return new Date(ms).toISOString().slice(0, 10);
  }
  if (typeof val === 'string') {
    const trimmed = val.trim();
    if (!trimmed) return fallback;
    if (/^\d{4}-\d{2}-\d{2}/.test(trimmed)) return trimmed.slice(0, 10);
    const frMatch = trimmed.match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{4})$/);
    if (frMatch) {
      const p1 = Number(frMatch[1]);
      const p2 = Number(frMatch[2]);
      const d = p1 > 12 ? String(p1).padStart(2, '0') : p2 > 12 ? String(p2).padStart(2, '0') : frMatch[1].padStart(2, '0');
      const m = p1 > 12 ? String(p2).padStart(2, '0') : p2 > 12 ? String(p1).padStart(2, '0') : frMatch[2].padStart(2, '0');
      return `${frMatch[3]}-${m}-${d}`;
    }
    const ms = Date.parse(trimmed);
    if (!Number.isNaN(ms)) return new Date(ms).toISOString().slice(0, 10);
  }
  return fallback;
}

function normalizeProjectStatus(val: unknown): ProjectStatus {
  const s = normalizeKey(String(val || ''));
  if (s.includes('retard') || s.includes('bloq') || s.includes('delay')) return 'En retard';
  if (s.includes('achev') || s.includes('termin') || s.includes('clotur') || s.includes('done')) return 'Achevé';
  if (s.includes('nondemarr') || s.includes('planif') || s.includes('attente') || s.includes('todo')) return 'Non démarré';
  return 'En cours';
}

function normalizeTaskStatus(val: unknown): TaskStatus {
  const s = normalizeKey(String(val || ''));
  if (s.includes('retard') || s.includes('delay')) return 'En retard';
  if (s.includes('bloq')) return 'Bloqué';
  if (s.includes('termin') || s.includes('achev') || s.includes('done')) return 'Terminé';
  if (s.includes('nondemarr')) return 'Non démarré';
  if (s.includes('afaire') || s.includes('todo')) return 'À faire';
  return 'En cours';
}

function normalizeActivityType(val: unknown): ActivityType {
  const s = normalizeKey(String(val || ''));
  if (s.includes('phase')) return 'Phase';
  if (s.includes('jalon') || s.includes('milestone')) return 'Jalon';
  if (s.includes('valid')) return 'Validation';
  if (s.includes('livrab') || s.includes('deliver')) return 'Livrable';
  return 'Tâche';
}

function getField(row: Record<string, unknown>, aliases: string[]): unknown {
  const map = new Map<string, unknown>();
  for (const [k, v] of Object.entries(row)) {
    map.set(normalizeKey(k), v);
  }
  for (const alias of aliases) {
    const norm = normalizeKey(alias);
    if (map.has(norm)) return map.get(norm);
  }
  return undefined;
}

const PHASE_FIELD_ALIASES = [
  'Phase associée',
  'Phase associee',
  'Code de la phase',
  'Code phase',
  'Phase',
  'ID Phase',
  'Phase concernée',
  'Phase concernee',
  'Phase liée',
  'Phase liee',
  'Nom de la phase',
  'Intitulé de la phase',
  'Intitulé phase',
];

function extractShortPhaseKey(val: string): string {
  const cleaned = val
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    .split(/[:\-–—]/)[0]
    .trim()
    .replace(/^phase\s*/i, '')
    .replace(/[^a-z0-9]/g, '');
  return cleaned;
}

function resolveRowPhaseCode(rawPhaseVal: unknown, taskCode: string, phases: Phase[]): string {
  const raw = String(rawPhaseVal ?? '').trim();
  if (raw) {
    const rawNorm = normalizeKey(raw);
    const rawShort = extractShortPhaseKey(raw);
    const matched = phases.find((ph) => {
      const codeNorm = normalizeKey(ph.code);
      const titleNorm = normalizeKey(ph.title || '');
      const phShort = extractShortPhaseKey(ph.code);
      return (
        codeNorm === rawNorm ||
        (titleNorm !== '' && titleNorm === rawNorm) ||
        (rawShort !== '' && phShort === rawShort)
      );
    });
    return matched ? matched.code : raw;
  }

  const taskNorm = taskCode
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    .replace(/^phase\s*/i, '')
    .trim();
  if (taskNorm && phases.length > 0) {
    const candidates = new Set<string>();
    const delimited = taskNorm.match(/^([a-z0-9]+)(?:[.\-\s_:]|$)/);
    if (delimited?.[1]) candidates.add(delimited[1]);
    const alphaNum = taskNorm.match(/^([a-z]+)\d+/);
    if (alphaNum?.[1]) candidates.add(alphaNum[1]);
    const phNum = taskNorm.match(/^ph?(\d+)(?:[.\-\s_:]|$)/);
    if (phNum?.[1]) candidates.add(phNum[1]);

    const matchedByCode = phases.find((ph) => {
      const phShort = extractShortPhaseKey(ph.code);
      return phShort !== '' && candidates.has(phShort);
    });
    if (matchedByCode) return matchedByCode.code;
  }

  return phases[0]?.code ?? 'Phase A';
}

export interface ExcelParseResult {
  valid: boolean;
  errors: string[];
  warnings: string[];
  detectedSheets: string[];
  payload?: ProjectInputPayload;
}

export async function parseGerepExcelArrayBuffer(
  buffer: ArrayBuffer,
  originalFilename: string
): Promise<ExcelParseResult> {
  const errors: string[] = [];
  const warnings: string[] = [];

  const workbook = new ExcelJS.Workbook();
  try {
    await workbook.xlsx.load(buffer);
  } catch {
    return {
      valid: false,
      errors: ['Impossible de lire le fichier Excel (.xlsx). Vérifiez que le fichier est bien un classeur .xlsx valide.'],
      warnings: [],
      detectedSheets: [],
    };
  }

  const detectedSheets = workbook.worksheets.map((ws) => ws.name);
  let projectSheet = findWorksheet(workbook, ['Projet', 'Project', 'Informations générales', 'Infos Projet', 'Sommaire']);
  if (!projectSheet) {
    projectSheet = findWorksheet(workbook, ['Feuil1', 'Sheet1', 'Synthèse', 'Synthese', 'Données', 'Donnees', 'General']);
  }
  if (!projectSheet && workbook.worksheets.length === 1) {
    projectSheet = workbook.worksheets[0];
  }
  if (!projectSheet) {
    errors.push('Feuille "Projet" introuvable dans le classeur Excel.');
    return { valid: false, errors, warnings, detectedSheets };
  }

  const projRow = parseProjectSheet(projectSheet);
  const projectCodeRaw = getField(projRow, ['Project ID', 'ID Projet', 'Code Projet', 'Code', 'Reference']);
  const titleRaw = getField(projRow, ['Intitulé', 'Intitule du projet', 'Intitulé du projet', 'Objet', 'Titre', 'Libelle']);
  const clientRaw = getField(projRow, ['Client', 'Maître d’ouvrage', 'Maitre d ouvrage', 'Organisme']);
  const pmRaw = getField(projRow, ['Chef de projet', 'Responsable étude', 'Responsable etude', 'Project Manager', 'Responsable']);

  const projectCode = String(projectCodeRaw ?? '').trim() || originalFilename.replace(/\.xlsx?$/i, '').trim();
  const title = String(titleRaw ?? '').trim();
  const client = String(clientRaw ?? '').trim();
  const projectManager = String(pmRaw ?? '').trim() || 'Non assigné';

  if (!projectCode) errors.push('Le champ "Project ID" est obligatoire dans la feuille Projet.');
  if (!title) errors.push('Le champ "Intitulé" (ou "Objet") est obligatoire dans la feuille Projet.');
  if (!client) errors.push('Le champ "Client" est obligatoire dans la feuille Projet.');

  const today = new Date().toISOString().slice(0, 10);
  const signatureDate = parseDateValue(getField(projRow, ['Date de signature', 'Date signature', 'Signature']), today);
  const startDate = parseDateValue(getField(projRow, ['Date début', 'Date de début', 'Date debut', 'Début', 'Debut']), today);
  const endDate = parseDateValue(getField(projRow, ['Date fin', 'Date de fin', 'Fin']), today);
  const contractDurationDays = Math.round(
    parseNumber(getField(projRow, ['Durée contractuelle', 'Duree contractuelle', 'Durée (j)', 'Durée']), 365)
  );
  const durationMonths = Math.round(
    parseNumber(getField(projRow, ['Durée (mois)', 'Duree (mois)', 'Durée mois', 'Mois']), Math.max(1, Math.round(contractDurationDays / 30)))
  );
  const year = Math.round(
    parseNumber(getField(projRow, ['Année', 'Annee', 'Year']), Number(startDate.slice(0, 4)) || 2026)
  );
  const contractAmount = parseNumber(
    getField(projRow, ['Montant contractuel total', 'Montant contractuel', 'Budget HT', 'Montant', 'Budget']),
    0
  );
  const billedAmount = parseNumber(
    getField(projRow, ['Montant facturé total', 'Montant facturé', 'Montant facture', 'Facturé', 'Facture']),
    0
  );
  let progress = parseNumber(getField(projRow, ['Avancement', 'Avancement global', 'Taux avancement', 'Progress']), 0);
  if (progress > 0 && progress <= 1) progress = Math.round(progress * 100);
  const statusRaw = getField(projRow, ['Statut', 'Statut du projet', 'Statut phase courante', 'Statut de la phase en cours', 'État', 'Status']);
  const status = normalizeProjectStatus(statusRaw);
  const currentPhaseNumber = Math.round(
    parseNumber(getField(projRow, ['Phase en cours', 'Numéro de la phase en cours', 'Phase courante']), 1)
  );
  const currentPhaseStatus = String(
    getField(projRow, ['Statut phase courante', 'Statut de la phase en cours']) ?? statusRaw ?? status
  ).trim();
  const sector = String(getField(projRow, ['Secteur', 'Domaine', 'Pôle']) ?? 'Environnement & Ingénierie').trim();
  const currency = String(getField(projRow, ['Devise', 'Currency', 'Monnaie']) ?? 'TND').trim() || 'TND';

  const phasesSheet = findWorksheet(workbook, ['Phases', 'Phase', 'Suivi des phases']);
  const phases: Phase[] = [];
  if (phasesSheet) {
    for (const r of worksheetToObjects(phasesSheet)) {
      const code = String(getField(r, ['Code de la phase', 'Code phase', 'Code', 'ID Phase', 'Phase']) ?? '').trim();
      const phTitle = String(getField(r, ['Intitulé de la phase', 'Intitulé', 'Désignation', 'Libelle', 'Phase']) ?? '').trim();
      if (!code && !phTitle) continue;
      let pProg = parseNumber(getField(r, ['Avancement', 'Avancement %', 'Progress']), 0);
      if (pProg > 0 && pProg <= 1) pProg = Math.round(pProg * 100);
      phases.push({
        code: code || `Phase ${phases.length + 1}`,
        title: phTitle || code,
        startDate: parseDateValue(getField(r, ['Date début', 'Date de début', 'Début', 'Debut']), startDate),
        endDate: parseDateValue(getField(r, ['Date fin', 'Date de fin', 'Fin']), endDate),
        durationDays: Math.round(parseNumber(getField(r, ['Durée', 'Duree', 'Durée (j)']), 30)),
        progress: pProg,
        delayDays: parseNumber(getField(r, ['Retard phase (j)', 'Retard phase', 'Retard (j)', 'Retard']), 0),
        status: normalizeTaskStatus(getField(r, ['Statut', 'Status'])),
      });
    }
  } else {
    warnings.push('Feuille "Phases" absente : aucune phase importée.');
  }

  const planningSheet = findWorksheet(workbook, ['Planning', 'Tâches', 'Taches', 'Planification', 'Gantt']);
  const tasks: Task[] = [];
  if (planningSheet) {
    for (const r of worksheetToObjects(planningSheet)) {
      const code = String(getField(r, ['Code de la tâche', 'Code tache', 'Code', 'Étiquette', 'Etiquette', 'ID Tâche']) ?? '').trim();
      const desc = String(getField(r, ['Description de la tâche', 'Description', 'Intitulé', 'Tâche', 'Étiquette', 'Etiquette']) ?? '').trim();
      if (!code && !desc) continue;
      let tProg = parseNumber(getField(r, ["Pourcentage d'avancement", 'Avancement', 'Avancement %', 'Progress']), 0);
      if (tProg > 0 && tProg <= 1) tProg = Math.round(tProg * 100);
      const resolvedCode = code || `T-${String(tasks.length + 1).padStart(2, '0')}`;
      tasks.push({
        phaseCode: resolveRowPhaseCode(getField(r, PHASE_FIELD_ALIASES), resolvedCode, phases),
        code: resolvedCode,
        description: desc || code,
        activityType: normalizeActivityType(getField(r, ['Type', 'Filtre type', 'Catégorie'])),
        owner: String(getField(r, ['Responsable', 'Pilote', 'Owner', 'Expert']) ?? projectManager).trim(),
        startDate: parseDateValue(getField(r, ['Date début', 'Date de début', 'Début', 'Debut']), startDate),
        endDate: parseDateValue(getField(r, ['Date fin', 'Date de fin', 'Fin']), endDate),
        durationDays: Math.round(parseNumber(getField(r, ['Durée', 'Duree', 'Durée (j)']), 15)),
        dependencies: String(getField(r, ['Dépendances', 'Dependances', 'Prédécesseurs']) ?? '').trim(),
        deliverables: String(getField(r, ['Livrables', 'Livrable', 'Sorties']) ?? '').trim(),
        status: normalizeTaskStatus(getField(r, ['Statut', 'Status'])),
        progress: tProg,
      });
    }
  } else {
    warnings.push('Feuille "Planning" absente : aucune tâche importée.');
  }

  const expertsSheet = findWorksheet(workbook, ['Experts', 'Ressources', 'Équipe']);
  const experts: Expert[] = [];
  if (expertsSheet) {
    for (const r of worksheetToObjects(expertsSheet)) {
      const name = String(getField(r, ["Nom de l'expert", 'Nom', 'Expert', 'Intervenant']) ?? '').trim();
      if (!name) continue;
      const monthlyRate = parseNumber(getField(r, ['Taux moyen (TND/mois)', 'Taux (TND / mois)', 'Taux mensuel', 'Taux']), 17550);
      const dailyRate = parseNumber(getField(r, ['Taux journalier', 'TJM', 'Coût jour']), Math.round(monthlyRate / 20));
      const expertMonths = parseNumber(getField(r, ['Mois-expert total', 'Mois-expert', 'Mois expert']), 0);
      const plannedDays = parseNumber(getField(r, ['Jours prévus', 'Durée prévue', 'Budget jours']), expertMonths * 20 || 30);
      experts.push({
        name,
        role: String(getField(r, ['Fonction', 'Rôle', 'Poste', 'Profil']) ?? 'Expert Technique').trim(),
        positionCode: String(getField(r, ['Code du poste', 'Code poste', 'Code']) ?? `EXP-${experts.length + 1}`).trim(),
        dailyRate,
        monthlyRate,
        plannedDays,
        actualDays: parseNumber(getField(r, ['Jours réalisés', 'Jours consommés', 'Réalisé']), 0),
        expertMonths: expertMonths || Math.round((plannedDays / 20) * 10) / 10,
      });
    }
  } else {
    warnings.push('Feuille "Experts" absente.');
  }

  const assignSheet = findWorksheet(workbook, ['Affectations', 'Affectation', 'Arborescence']);
  const assignments: Assignment[] = [];
  if (assignSheet) {
    for (const r of worksheetToObjects(assignSheet)) {
      const expertName = String(getField(r, ["Nom de l'expert", 'Responsable', 'Expert', 'Nom']) ?? '').trim();
      const taskCode = String(getField(r, ['Tâches affectées', 'Code tâche', 'Tâche', 'Code', 'Étiquette']) ?? '').trim();
      const taskLabel = String(getField(r, ['Étiquette', 'Libellé tâche', 'Description', 'Tâche', 'Tâches affectées']) ?? taskCode).trim();
      if (!expertName && !taskCode) continue;
      let load = parseNumber(getField(r, ['Charge de travail', 'Charge %', 'Taux affectation']), 50);
      if (load > 0 && load <= 1) load = Math.round(load * 100);
      const resolvedTaskCode = taskCode || '-';
      assignments.push({
        expertName: expertName || projectManager,
        positionCode: String(getField(r, ['Poste', 'Code du poste', 'Code poste', 'Fonction']) ?? '').trim(),
        phaseCode: resolveRowPhaseCode(getField(r, PHASE_FIELD_ALIASES), resolvedTaskCode, phases),
        taskCode: resolvedTaskCode,
        taskLabel: taskLabel || taskCode || '-',
        activityType: normalizeActivityType(getField(r, ['Type', 'Catégorie'])),
        status: normalizeTaskStatus(getField(r, ['Statut', 'Status'])),
        interventionDays: parseNumber(getField(r, ["Durée d'intervention", 'Jours', 'Durée']), 10),
        workloadPct: load,
      });
    }
  }

  const hrSheet = findWorksheet(workbook, ['RH', 'Ressources Humaines', 'Budget RH']);
  const hrEntries: HrEntry[] = [];
  if (hrSheet) {
    for (const r of worksheetToObjects(hrSheet)) {
      const expertName = String(getField(r, ["Nom de l'expert", 'Expert', 'Nom']) ?? '').trim();
      if (!expertName) continue;
      const expertMonths = parseNumber(getField(r, ['Mois-expert', 'Mois-expert total', 'Mois']), 0);
      const monthlyRate = parseNumber(getField(r, ['Taux (TND/mois)', 'Taux moyen', 'Taux mensuel', 'Taux']), 17550);
      const remunerationHt = parseNumber(
        getField(r, ['Rémunération totale HT', 'Rémunération HT', 'Rémunération', 'Coût', 'Montant']),
        expertMonths * monthlyRate
      );
      const budgetHt = parseNumber(
        getField(r, ['Budget HT par tâche', 'Budget HT', 'Budget']),
        Math.round(remunerationHt * 1.25)
      );
      const plannedHours = parseNumber(getField(r, ['Heures prévues', 'Charge prévue', 'Prévu (h)']), expertMonths * 160);
      const actualHours = parseNumber(getField(r, ['Heures réalisées', 'Heures réelles', 'Réalisé (h)']), 0);
      hrEntries.push({
        expertName,
        role: String(getField(r, ['Fonction', 'Rôle', 'Poste']) ?? 'Expert').trim(),
        month: String(getField(r, ['Mois', 'Période', 'Date']) ?? `${year}-01`).trim(),
        taskCode: String(getField(r, ['Code tâche', 'Code tache', 'Code']) ?? 'T1').trim(),
        taskTitle: String(getField(r, ['Tâche', 'Intitulé tâche', 'Libellé tâche']) ?? 'Tâche 1').trim(),
        expertMonths,
        monthlyRate,
        remunerationHt,
        budgetHt,
        plannedHours,
        actualHours,
        cost: remunerationHt,
      });
    }
  }

  const ctrlSheet = findWorksheet(workbook, ['Contrôle RH', 'Controle RH', 'Suivi RH']);
  const hrControls: HrControl[] = [];
  if (ctrlSheet) {
    for (const r of worksheetToObjects(ctrlSheet)) {
      const expertName = String(getField(r, ["Nom de l'expert", 'Expert', 'Nom']) ?? '').trim();
      if (!expertName) continue;
      const budgeted = parseNumber(getField(r, ['Jours budgétés', 'Budget (j)', 'Prévu (j)']), 0);
      const consumed = parseNumber(getField(r, ['Jours consommés', 'Consommé (j)', 'Réalisé (j)']), 0);
      const remaining = parseNumber(getField(r, ['Reste à faire', 'Solde (j)', 'Disponible (j)']), budgeted - consumed);
      const variance = parseNumber(
        getField(r, ['Écart %', 'Variance %', 'Écart']),
        budgeted > 0 ? Math.round(((consumed - budgeted) / budgeted) * 100) : 0
      );
      const rawAlert = normalizeKey(String(getField(r, ['Alerte', 'Statut', 'Niveau']) ?? ''));
      const alertLevel: HrControl['alertLevel'] =
        rawAlert.includes('depass') || variance > 5
          ? 'Dépassement'
          : rawAlert.includes('vigil') || variance > 0
            ? 'Vigilance'
            : 'Normal';
      hrControls.push({
        period: String(getField(r, ['Période', 'Mois', 'Trimestre']) ?? String(year)).trim(),
        expertName,
        role: String(getField(r, ['Fonction', 'Rôle', 'Poste']) ?? 'Expert').trim(),
        budgetedDays: budgeted,
        consumedDays: consumed,
        remainingDays: remaining,
        variancePct: variance,
        alertLevel,
      });
    }
  }

  if (errors.length > 0) {
    return { valid: false, errors, warnings, detectedSheets };
  }

  return {
    valid: true,
    errors: [],
    warnings,
    detectedSheets,
    payload: {
      project: {
        projectCode,
        title,
        client,
        projectManager,
        year,
        signatureDate,
        startDate,
        endDate,
        contractDurationDays,
        durationMonths,
        contractAmount,
        billedAmount,
        progress,
        status,
        sector,
        currency,
        currentPhaseNumber,
        currentPhaseStatus,
        sourceType: 'excel',
      },
      phases,
      tasks,
      experts,
      assignments,
      hrEntries,
      hrControls,
    },
  };
}

function addSheetWithRows(
  workbook: ExcelJS.Workbook,
  sheetName: string,
  headers: string[],
  rows: Array<Array<string | number>>
): void {
  const ws = workbook.addWorksheet(sheetName);
  ws.addRow(headers);
  const headerRow = ws.getRow(1);
  headerRow.font = { bold: true };
  for (const r of rows) {
    ws.addRow(r);
  }
}

export async function buildGerepWorkbookArrayBuffer(bundle?: ProjectBundle): Promise<ArrayBuffer> {
  const wb = new ExcelJS.Workbook();
  const p = bundle?.project;

  addSheetWithRows(
    wb,
    'Projet',
    [
      'Project ID',
      'Intitulé',
      'Client',
      'Chef de projet',
      'Année',
      'Date de signature',
      'Date début',
      'Date fin',
      'Durée contractuelle',
      'Durée (mois)',
      'Montant contractuel',
      'Montant facturé',
      'Avancement',
      'Statut',
      'Phase en cours',
      'Statut phase courante',
      'Secteur',
      'Devise',
    ],
    [
      [
        p?.projectCode ?? '405-26',
        p?.title ?? 'Mission de Consultants Techniques en Sauvegarde Environnementale et Sociale – Lot 1 Tunis Nord',
        p?.client ?? 'ONAS',
        p?.projectManager ?? 'Admin',
        p?.year ?? 2026,
        p?.signatureDate ?? '2026-12-15',
        p?.startDate ?? '2026-12-30',
        p?.endDate ?? '2032-01-03',
        p?.contractDurationDays ?? 1830,
        p?.durationMonths ?? 60,
        p?.contractAmount ?? 657300,
        p?.billedAmount ?? 0,
        p?.progress ?? 0,
        p?.status ?? 'Non démarré',
        p?.currentPhaseNumber ?? 0,
        p?.currentPhaseStatus ?? 'Non démarré',
        p?.sector ?? 'Sauvegarde Environnementale et Sociale',
        p?.currency ?? 'TND',
      ],
    ]
  );

  const phasesData = bundle?.phases.length
    ? bundle.phases
    : [
        {
          code: 'Phase A',
          title: 'Audit du contrat de concessions et ses annexes',
          startDate: '2026-12-30',
          endDate: '2027-02-02',
          durationDays: 34,
          progress: 0,
          delayDays: 0,
          status: 'Non démarré',
        },
      ];
  addSheetWithRows(
    wb,
    'Phases',
    ['Code de la phase', 'Intitulé de la phase', 'Date début', 'Date fin', 'Durée', 'Avancement', 'Retard phase (j)', 'Statut'],
    phasesData.map((ph) => [
      ph.code,
      ph.title,
      ph.startDate,
      ph.endDate,
      ph.durationDays,
      ph.progress,
      ph.delayDays,
      ph.status,
    ])
  );

  const tasksData = bundle?.tasks.length
    ? bundle.tasks
    : [
        {
          code: 'A.1',
          phaseCode: 'Phase A',
          description: 'Tâche 1 – Collecte des données et examen contractuel',
          activityType: 'Tâche',
          owner: 'Admin',
          startDate: '2026-12-30',
          endDate: '2027-01-15',
          durationDays: 16,
          dependencies: '-',
          deliverables: 'Note de cadrage',
          status: 'Non démarré',
          progress: 0,
        },
      ];
  addSheetWithRows(
    wb,
    'Planning',
    [
      'Code de la tâche',
      'Phase associée',
      'Type',
      'Description de la tâche',
      'Responsable',
      'Date début',
      'Date fin',
      'Durée',
      'Dépendances',
      'Livrables',
      'Statut',
      "Pourcentage d'avancement",
    ],
    tasksData.map((t) => [
      t.code,
      t.phaseCode,
      t.activityType,
      t.description,
      t.owner,
      t.startDate,
      t.endDate,
      t.durationDays,
      t.dependencies,
      t.deliverables,
      t.status,
      t.progress,
    ])
  );

  const expertsData = bundle?.experts.length
    ? bundle.experts
    : [
        {
          name: 'Admin',
          role: 'Chef de projet GEREP',
          positionCode: 'EXP-01',
          dailyRate: 877.5,
          monthlyRate: 17550,
          plannedDays: 260,
          actualDays: 0,
          expertMonths: 13,
        },
      ];
  addSheetWithRows(
    wb,
    'Experts',
    [
      "Nom de l'expert",
      'Fonction',
      'Code du poste',
      'Taux mensuel',
      'Taux journalier',
      'Mois-expert',
      'Jours prévus',
      'Jours réalisés',
    ],
    expertsData.map((e) => [
      e.name,
      e.role,
      e.positionCode,
      e.monthlyRate,
      e.dailyRate,
      e.expertMonths,
      e.plannedDays,
      e.actualDays,
    ])
  );

  const assignData = bundle?.assignments.length
    ? bundle.assignments
    : [
        {
          expertName: 'Admin',
          positionCode: 'Chef de projet GEREP',
          phaseCode: 'Phase A',
          taskCode: 'A.1',
          taskLabel: 'A.1 – Collecte des données',
          activityType: 'Tâche',
          status: 'Non démarré',
          interventionDays: 30,
          workloadPct: 70,
        },
      ];
  addSheetWithRows(
    wb,
    'Affectations',
    [
      "Nom de l'expert",
      'Poste',
      'Phase',
      'Tâches affectées',
      'Étiquette',
      'Type',
      'Statut',
      "Durée d'intervention",
      'Charge de travail',
    ],
    assignData.map((a) => [
      a.expertName,
      a.positionCode,
      a.phaseCode,
      a.taskCode,
      a.taskLabel,
      a.activityType,
      a.status,
      a.interventionDays,
      a.workloadPct,
    ])
  );

  const hrData = bundle?.hrEntries.length
    ? bundle.hrEntries
    : [
        {
          expertName: 'Admin',
          role: 'Chef de projet GEREP',
          month: '2027-01',
          taskCode: 'T1',
          taskTitle: 'Tâche 1 – Audit du contrat',
          expertMonths: 2,
          monthlyRate: 17550,
          remunerationHt: 35100,
          budgetHt: 43820,
          plannedHours: 320,
          actualHours: 0,
          cost: 35100,
        },
      ];
  addSheetWithRows(
    wb,
    'RH',
    [
      "Nom de l'expert",
      'Fonction',
      'Mois',
      'Code tâche',
      'Tâche',
      'Mois-expert',
      'Taux (TND/mois)',
      'Rémunération totale HT',
      'Budget HT par tâche',
      'Heures prévues',
      'Heures réalisées',
    ],
    hrData.map((h) => [
      h.expertName,
      h.role,
      h.month,
      h.taskCode,
      h.taskTitle,
      h.expertMonths,
      h.monthlyRate,
      h.remunerationHt,
      h.budgetHt,
      h.plannedHours,
      h.actualHours,
    ])
  );

  const ctrlData = bundle?.hrControls.length
    ? bundle.hrControls
    : [
        {
          period: '2026',
          expertName: 'Admin',
          role: 'Chef de projet GEREP',
          budgetedDays: 260,
          consumedDays: 0,
          remainingDays: 260,
          variancePct: 0,
          alertLevel: 'Normal',
        },
      ];
  addSheetWithRows(
    wb,
    'Contrôle RH',
    ['Période', "Nom de l'expert", 'Fonction', 'Jours budgétés', 'Jours consommés', 'Reste à faire', 'Écart %', 'Alerte'],
    ctrlData.map((c) => [
      c.period,
      c.expertName,
      c.role,
      c.budgetedDays,
      c.consumedDays,
      c.remainingDays,
      c.variancePct,
      c.alertLevel,
    ])
  );

  return wb.xlsx.writeBuffer();
}
