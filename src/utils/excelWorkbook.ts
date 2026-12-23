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
  Quote,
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

function unwrapCellValue(val: ExcelJS.CellValue, numFmt?: string): unknown {
  if (val === null || val === undefined) return '';
  let unwrapped: unknown = val;
  if (typeof val === 'object') {
    if (val instanceof Date) {
      unwrapped = val;
    } else if ('result' in val) {
      if (val.result === undefined) return '';
      if (val.result && typeof val.result === 'object' && 'error' in val.result) return '';
      unwrapped = val.result;
    } else if ('richText' in val && Array.isArray(val.richText)) {
      unwrapped = val.richText.map((r) => r.text).join('');
    } else if ('text' in val && typeof val.text === 'string') {
      unwrapped = val.text;
    } else if ('formula' in val) {
      return '';
    }
  }
  if (typeof unwrapped === 'number' && Number.isFinite(unwrapped) && numFmt && numFmt.includes('%') && Math.abs(unwrapped) <= 2) {
    return `${Math.round(unwrapped * 10000) / 100}%`;
  }
  return unwrapped;
}

function worksheetToObjects(ws: ExcelJS.Worksheet): Array<Record<string, unknown>> {
  const rows: Array<Record<string, unknown>> = [];
  let headers: string[] = [];

  ws.eachRow({ includeEmpty: false }, (row, rowNumber) => {
    const values: unknown[] = [];
    row.eachCell({ includeEmpty: true }, (cell, colNumber) => {
      values[colNumber - 1] = unwrapCellValue(cell.value, cell.numFmt);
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
  if (s.includes('attente') && s.includes('os')) return "En attente d'OS";
  if (s.includes('attente')) return "En attente d'OS";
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
  'Code ph.',
  'Code ph',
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
    .replace(/^p(?=\d+$)/i, '')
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
    getField(projRow, ['Montant contractuel total HT', 'Montant contractuel HT', 'Montant contractuel total', 'Montant contractuel', 'Budget HT', 'Montant', 'Budget']),
    0
  );
  const billedAmount = parseNumber(
    getField(projRow, ['Montant facturé total HT', 'Montant facturé total', 'Montant facturé', 'Montant facture', 'Facturé', 'Facture']),
    0
  );
  const parsePctNumber = (val: unknown, fallback = 0): number => {
    if (val === undefined || val === null || String(val).trim() === '') return fallback;
    const rawStr = String(val).trim();
    const num = parseNumber(val, fallback);
    if (!rawStr.includes('%') && typeof val === 'number' && num > 0 && num <= 1) {
      return Math.round(num * 10000) / 100;
    }
    return num;
  };

  let penaltyAmount = parseNumber(
    getField(projRow, [
      'Montant de pénalité HT',
      'Montant pénalité HT',
      'Montant penalite HT',
      'Pénalité (TND HT)',
      'Penalite (TND HT)',
      'Pénalité brute (TND HT)',
      'Penalite brute (TND HT)',
      'Pénalité HT',
      'Penalite HT',
      'Montant pénalité',
      'Pénalité nette (TND HT)',
      'Penalite nette (TND HT)',
    ]),
    0
  );
  const progress = Math.round(
    parsePctNumber(getField(projRow, ['Avancement', 'Avancement global', 'Taux avancement', 'Progress']), 0)
  );
  const statusRaw = getField(projRow, ['Statut', 'Statut du projet', 'Statut phase courante', 'Statut de la phase en cours', 'État', 'Status']);
  const status = normalizeProjectStatus(statusRaw);
  const currentPhaseNumber = Math.round(
    parseNumber(getField(projRow, ['Phase en cours', 'Numéro de la phase en cours', 'Phase courante']), 1)
  );
  const currentPhaseStatus = String(
    getField(projRow, ['Statut phase courante', 'Statut de la phase en cours']) ?? statusRaw ?? status
  ).trim();
  const phaseProgressText = String(
    getField(projRow, ['Avancement de la phase', 'Avancement phase', 'Statut de la remise', 'Suivi remise']) ?? ''
  ).trim();
  let lastDeliveryDate = parseDateValue(
    getField(projRow, ['Date de remise', 'Dernière remise', 'Date remise']),
    ''
  );
  if (!lastDeliveryDate && phaseProgressText) {
    const m = phaseProgressText.match(/remis\s+(?:le\s+)?(\d{1,2}[/-]\d{1,2}[/-]\d{4})/i);
    if (m?.[1]) {
      lastDeliveryDate = parseDateValue(m[1], '');
    }
  }
  const sector = String(getField(projRow, ['Secteur', 'Domaine', 'Pôle']) ?? 'Environnement & Ingénierie').trim();
  const currency = String(getField(projRow, ['Devise', 'Currency', 'Monnaie']) ?? 'TND').trim() || 'TND';

  const phasesSheet = findWorksheet(workbook, ['Phases', 'Phase', 'Suivi des phases']);
  const phases: Phase[] = [];
  if (phasesSheet) {
    for (const r of worksheetToObjects(phasesSheet)) {
      const code = String(getField(r, ['Code de la phase', 'Code phase', 'Code', 'ID Phase', 'Phase']) ?? '').trim();
      const phTitle = String(getField(r, ['Intitulé de la phase', 'Intitulé', 'Désignation', 'Libelle', 'Phase']) ?? '').trim();
      if (!code && !phTitle) continue;
      if (/^total$/i.test(code)) continue;
      let pProg = Math.round(parsePctNumber(getField(r, ['Avancement', 'Avancement %', 'Progress']), 0));
      pProg = Math.min(100, Math.max(0, pProg));

      const rawGrossPen = getField(r, ['Penalite brute (%)', 'Pénalité brute (%)', 'Pénalité brute', 'Penalite brute', 'Pénalité (%)', 'Penalite (%)']);
      let grossPenaltyPct: number | undefined;
      if (rawGrossPen !== undefined && String(rawGrossPen).trim() !== '') {
        const gp = parsePctNumber(rawGrossPen, 0);
        grossPenaltyPct = Math.min(100, Math.max(0, gp));
      }

      const rawCap = String(
        getField(r, [
          'Dépassement plafond pénalité (5 % par phase)',
          'Dépassement plafond pénalité',
          'Depassement plafond penalite',
          'Plafond pénalité',
          'Dépassement plafond',
        ]) ?? ''
      ).trim();
      const penaltyCapExceeded = rawCap
        ? /non/i.test(rawCap)
          ? 'Non dépassée'
          : /d[eé]pass|oui|true/i.test(rawCap)
            ? 'Dépassée'
            : rawCap
        : undefined;

      const rawPhasePenAmt = getField(r, [
        'Montant de pénalité HT',
        'Montant pénalité HT',
        'Pénalité brute (TND HT)',
        'Penalite brute (TND HT)',
        'Pénalité (TND HT)',
        'Montant pénalité',
        'Pénalité HT',
      ]);
      const phasePenaltyAmount =
        rawPhasePenAmt !== undefined && String(rawPhasePenAmt).trim() !== ''
          ? Math.max(0, parseNumber(rawPhasePenAmt, 0))
          : undefined;

      const rawPhaseContractAmt = getField(r, [
        'Montant de la phase (TND HT)',
        'Montant de la phase',
        'Montant phase HT',
        'Montant phase',
        'Montant HT',
      ]);
      const phaseContractAmount =
        rawPhaseContractAmt !== undefined && String(rawPhaseContractAmt).trim() !== ''
          ? Math.max(0, parseNumber(rawPhaseContractAmt, 0))
          : undefined;

      const rawServiceOrderDate = parseDateValue(
        getField(r, ['Date OS', "Date d'OS", 'Date Ordre de service', 'Ordre de service', 'OS']),
        ''
      );
      const rawPhaseStart = parseDateValue(
        getField(r, ['Date début', 'Date de début', 'Début', 'Debut']),
        ''
      );
      const resolvedStartDate = rawPhaseStart || rawServiceOrderDate || '';
      const resolvedEndDate = parseDateValue(
        getField(r, ['Date fin', 'Date de fin', 'Fin']),
        ''
      );
      const rawDeliveryDate = parseDateValue(
        getField(r, ['Date de remise', 'Date remise', 'Remise']),
        ''
      );
      const deliverable = String(
        getField(r, ['Livrable', 'Livrables', 'Livrable associé']) ?? ''
      ).trim();
      const rowPhaseProgressText = String(
        getField(r, ['Avancement de la phase', 'Avancement phase', 'Note avancement']) ?? ''
      ).trim();
      const rawStatusCell = String(getField(r, ['Statut', 'Status']) ?? '').trim();
      const isAwaitingOs =
        /attente/i.test(rawStatusCell) ||
        /attente.*os/i.test(rowPhaseProgressText) ||
        (!rawServiceOrderDate && !resolvedStartDate && (!rawStatusCell || /non\s*d[eé]marr/i.test(rawStatusCell)));
      const resolvedPhaseStatus: TaskStatus = isAwaitingOs
        ? "En attente d'OS"
        : normalizeTaskStatus(rawStatusCell || (pProg >= 100 ? 'Terminé' : pProg > 0 ? 'En cours' : 'Non démarré'));

      phases.push({
        code: code || `Phase ${phases.length + 1}`,
        title: phTitle || code,
        startDate: resolvedStartDate,
        endDate: resolvedEndDate,
        durationDays: Math.round(parseNumber(getField(r, ['Durée', 'Duree', 'Durée (j)']), resolvedStartDate && resolvedEndDate ? 30 : 0)),
        progress: pProg,
        delayDays: parseNumber(getField(r, ['Retard phase (j)', 'Retard (jours)', 'Retard phase', 'Retard (j)', 'Retard']), 0),
        ...(grossPenaltyPct !== undefined ? { grossPenaltyPct } : {}),
        ...(penaltyCapExceeded !== undefined ? { penaltyCapExceeded } : {}),
        ...(phasePenaltyAmount !== undefined ? { penaltyAmount: phasePenaltyAmount } : {}),
        ...(phaseContractAmount !== undefined ? { contractAmountHt: phaseContractAmount } : {}),
        ...(deliverable ? { deliverable } : {}),
        ...(rawServiceOrderDate ? { serviceOrderDate: rawServiceOrderDate } : {}),
        ...(rawDeliveryDate ? { deliveryDate: rawDeliveryDate } : {}),
        ...(rowPhaseProgressText ? { phaseProgressText: rowPhaseProgressText } : {}),
        status: resolvedPhaseStatus,
      });
    }
  } else {
    warnings.push('Feuille "Phases" absente : aucune phase importée.');
  }

  // Dedicated "Pénalités" sheet (merges delayDays, grossPenaltyPct, penaltyCapExceeded, and penaltyAmount onto Phases)
  const penaltiesSheet = findWorksheet(workbook, ['Pénalités', 'Penalites', 'Pénalité', 'Penalite']);
  if (penaltiesSheet) {
    let sheetPenaltySum = 0;
    const penRows = worksheetToObjects(penaltiesSheet);
    for (let rowIdx = 0; rowIdx < penRows.length; rowIdx++) {
      const r = penRows[rowIdx];
      const rawPhaseName = String(getField(r, ['Phase', 'Code de la phase', 'Code phase', 'Code']) ?? '').trim();
      if (!rawPhaseName || /^total$/i.test(rawPhaseName)) continue;

      const rowDelay = parseNumber(getField(r, ['Retard (jours)', 'Retard phase (j)', 'Retard (j)', 'Retard']), 0);
      const dailyPen = parseNumber(getField(r, ['Pénalité par jour (TND)', 'Penalite par jour (TND)', 'Pénalité par jour']), 0);
      const phaseAmt = parseNumber(getField(r, ['Montant de la phase (TND HT)', 'Montant de la phase', 'Montant phase']), 0);
      const rawPct = getField(r, ['Pénalité brute (%)', 'Penalite brute (%)', 'Pénalité (%)', 'Penalite (%)']);
      let grossPct = rawPct !== undefined && String(rawPct).trim() !== '' ? parsePctNumber(rawPct, 0) : 0;

      const rawBrutAmt = getField(r, [
        'Pénalité brute (TND HT)',
        'Penalite brute (TND HT)',
        'Montant de pénalité HT',
        'Pénalité (TND HT)',
        'Pénalité HT',
      ]);
      let penAmt = rawBrutAmt !== undefined && String(rawBrutAmt).trim() !== '' ? Math.max(0, parseNumber(rawBrutAmt, 0)) : 0;

      if (penAmt === 0 && rowDelay > 0 && dailyPen > 0) {
        penAmt = Math.round(rowDelay * dailyPen);
      } else if (penAmt === 0 && grossPct > 0 && phaseAmt > 0) {
        penAmt = Math.round((phaseAmt * grossPct) / 100);
      }
      if (grossPct === 0 && penAmt > 0 && phaseAmt > 0) {
        grossPct = Math.round((penAmt / phaseAmt) * 1000) / 10;
      }
      sheetPenaltySum += penAmt;

      const rawCap = String(
        getField(r, [
          'Dépassement plafond pénalité (5 % par phase)',
          'Dépassement plafond pénalité',
          'Depassement plafond penalite',
          'Plafond pénalité',
        ]) ?? ''
      ).trim();
      const capLabel = rawCap
        ? /non/i.test(rawCap)
          ? 'Non dépassée'
          : /d[eé]pass|oui|true/i.test(rawCap)
            ? 'Dépassée'
            : rawCap
        : grossPct > 5
          ? 'Dépassée'
          : 'Non dépassée';

      const rowDeliverable = String(getField(r, ['Livrable', 'Livrables']) ?? '').trim();
      const rowContractualDeliveryDate = parseDateValue(
        getField(r, ['Date contractuelle de remise', 'Date contractuelle']),
        ''
      );
      const rowDeliveryDate = parseDateValue(
        getField(r, ['Date de remise', 'Date remise']),
        ''
      );
      const rowDeliveryStatus = String(
        getField(r, ['Statut de la remise', 'Statut remise']) ?? ''
      ).trim();

      const normRowPhase = normalizeKey(rawPhaseName);
      const shortRowPhase = extractShortPhaseKey(rawPhaseName);
      let targetPhase = phases.find((ph) => {
        const nCode = normalizeKey(ph.code);
        const nTitle = normalizeKey(ph.title || '');
        const sCode = extractShortPhaseKey(ph.code);
        return (
          (nTitle && nTitle === normRowPhase) ||
          nCode === normRowPhase ||
          (shortRowPhase && sCode === shortRowPhase)
        );
      });
      if (!targetPhase && rowIdx < phases.length) {
        targetPhase = phases[rowIdx];
      }
      if (targetPhase) {
        if (!targetPhase.delayDays && rowDelay > 0) targetPhase.delayDays = rowDelay;
        if (targetPhase.grossPenaltyPct === undefined || targetPhase.grossPenaltyPct === 0) {
          targetPhase.grossPenaltyPct = Math.min(100, Math.max(0, grossPct));
        }
        if (!targetPhase.penaltyCapExceeded) targetPhase.penaltyCapExceeded = capLabel;
        if (!targetPhase.penaltyAmount && penAmt > 0) targetPhase.penaltyAmount = penAmt;
        if (!targetPhase.contractAmountHt && phaseAmt > 0) targetPhase.contractAmountHt = phaseAmt;
        if (!targetPhase.deliverable && rowDeliverable) targetPhase.deliverable = rowDeliverable;
        if (!targetPhase.contractualDeliveryDate && rowContractualDeliveryDate) {
          targetPhase.contractualDeliveryDate = rowContractualDeliveryDate;
        }
        if (!targetPhase.deliveryDate && rowDeliveryDate) {
          targetPhase.deliveryDate = rowDeliveryDate;
        }
        if (!targetPhase.deliveryStatus && rowDeliveryStatus) {
          targetPhase.deliveryStatus = rowDeliveryStatus;
        }
        if (
          /attente/i.test(rowDeliveryStatus) &&
          !targetPhase.startDate &&
          !targetPhase.serviceOrderDate
        ) {
          targetPhase.status = "En attente d'OS";
        }
      }
      if (!lastDeliveryDate && rowDeliveryDate) {
        lastDeliveryDate = rowDeliveryDate;
      }
    }

    if (penaltyAmount === 0 && sheetPenaltySum > 0) {
      penaltyAmount = Math.round(sheetPenaltySum * 100) / 100;
    }
  }

  if (!lastDeliveryDate) {
    const deliveredDates = phases.map((ph) => ph.deliveryDate || '').filter(Boolean).sort();
    if (deliveredDates.length > 0) {
      lastDeliveryDate = deliveredDates[deliveredDates.length - 1];
    }
  }

  if (penaltyAmount === 0) {
    const phasePenSum = phases.reduce((s, ph) => s + (ph.penaltyAmount ?? 0), 0);
    if (phasePenSum > 0) penaltyAmount = Math.round(phasePenSum * 100) / 100;
  }

  const planningSheet = findWorksheet(workbook, ['Planning', 'Tâches', 'Taches', 'Planification', 'Gantt']);
  const tasks: Task[] = [];
  if (planningSheet) {
    for (const r of worksheetToObjects(planningSheet)) {
      const code = String(getField(r, ['Code de la tâche', 'Code tache', 'Code', 'N°', 'No', 'Étiquette', 'Etiquette', 'ID Tâche']) ?? '').trim();
      const desc = String(getField(r, ['Description de la tâche', 'Description', 'Libellé', 'Libelle', 'Intitulé', 'Tâche', 'Étiquette', 'Etiquette']) ?? '').trim();
      if (!code && !desc) continue;
      let tProg = Math.round(parsePctNumber(getField(r, ["Pourcentage d'avancement", 'Avancement', 'Avancement %', 'Progress']), 0));
      tProg = Math.min(100, Math.max(0, tProg));
      const resolvedCode = code || `T-${String(tasks.length + 1).padStart(2, '0')}`;
      const taskStart = parseDateValue(getField(r, ['Date début', 'Date de début', 'Début', 'Debut']), '');
      const taskEnd = parseDateValue(getField(r, ['Date fin', 'Date de fin', 'Fin']), '');
      const trackingRule = String(
        getField(r, ['Règle de suivi', 'Regle de suivi', 'Règle', 'Condition', 'Suivi']) ?? ''
      ).trim();
      const rawTaskStatus = normalizeTaskStatus(getField(r, ['Statut', 'Status']));
      const isConditionalRule = /conditionn|d[ée]pend|en\s*attente|recevabilit|notification/i.test(trackingRule);
      const taskStatus: TaskStatus =
        isConditionalRule && rawTaskStatus === 'En retard' ? 'Non démarré' : rawTaskStatus;
      tasks.push({
        phaseCode: resolveRowPhaseCode(getField(r, PHASE_FIELD_ALIASES), resolvedCode, phases),
        code: resolvedCode,
        description: desc || code,
        activityType: normalizeActivityType(getField(r, ['Type', 'Filtre type', 'Catégorie'])),
        owner: String(getField(r, ['Responsable', 'Pilote', 'Owner', 'Expert']) ?? projectManager).trim(),
        startDate: isConditionalRule && taskStatus !== 'Terminé' && !taskStart ? '' : taskStart,
        endDate: isConditionalRule && taskStatus !== 'Terminé' && !taskEnd ? '' : taskEnd,
        durationDays: Math.round(parseNumber(getField(r, ['Durée', 'Duree', 'Durée (j)']), taskStart && taskEnd ? 1 : 0)),
        dependencies: String(getField(r, ['Dépendances', 'Dependances', 'Dépendance', 'Dependance', 'Prédécesseurs']) ?? '').trim(),
        deliverables: String(getField(r, ['Livrables', 'Livrable', 'Sorties']) ?? '').trim(),
        ...(trackingRule ? { trackingRule } : {}),
        status: taskStatus,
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
      const taskCode = String(getField(r, ['Tâches affectées', 'Code tâche', 'Code tache', 'N°', 'No', 'Tâche', 'Code', 'Étiquette']) ?? '').trim();
      const taskLabel = String(getField(r, ['Libellé', 'Libelle', 'Étiquette', 'Libellé tâche', 'Description', 'Tâche', 'Tâches affectées']) ?? taskCode).trim();
      if (!expertName && !taskCode) continue;
      let load = Math.round(parsePctNumber(getField(r, ['Charge de travail', 'Charge %', 'Taux affectation']), 50));
      load = Math.min(100, Math.max(0, load));
      const resolvedTaskCode = taskCode || '-';
      assignments.push({
        expertName: expertName || projectManager,
        positionCode: String(getField(r, ['Poste', 'Code du poste', 'Code poste', 'Fonction']) ?? '').trim(),
        phaseCode: resolveRowPhaseCode(getField(r, PHASE_FIELD_ALIASES), resolvedTaskCode, phases),
        taskCode: resolvedTaskCode,
        taskLabel: taskLabel || taskCode || '-',
        activityType: normalizeActivityType(getField(r, ['Type', 'Catégorie'])),
        status: normalizeTaskStatus(getField(r, ['Statut', 'Status'])),
        interventionDays: parseNumber(getField(r, ["Durée d'intervention", 'Durée (j)', 'Jours', 'Durée']), 10),
        workloadPct: load,
      });
    }
  }

  const hrSheet = findWorksheet(workbook, ['RH', 'Ressources Humaines', 'Budget RH']);
  const hrEntries: HrEntry[] = [];
  if (hrSheet) {
    const rawHrMeta: Array<{ entry: HrEntry; hasExplicitBudget: boolean }> = [];
    for (const r of worksheetToObjects(hrSheet)) {
      const expertName = String(getField(r, ["Nom de l'expert", 'Expert', 'Nom']) ?? '').trim();
      if (!expertName) continue;
      const rawDays = getField(r, [
        'Jours-expert',
        'Jour-expert',
        'Jours expert',
        'Jour expert',
        'Jours-expert total',
        'Jours expert total',
        'Jours-homme',
        'Jours homme',
        'Homme-jours',
        'Homme-jour',
        'J/H',
        'H/J',
        'Jours',
      ]);
      const rawMonths = getField(r, ['Mois-expert', 'Mois-expert total', 'Mois expert', 'Mois']);
      const rawDailyRate = getField(r, [
        'Taux (TND/jour)',
        'Taux (TND / jour)',
        'Taux (TND/Jour)',
        'Taux (MAD/jour)',
        'Taux (EUR/jour)',
        'Taux (USD/jour)',
        'Taux journalier',
        'Taux/jour',
        'Taux jour',
        'TJM',
      ]);
      const rawMonthlyRate = getField(r, [
        'Taux (TND/mois)',
        'Taux (TND / mois)',
        'Taux (MAD/mois)',
        'Taux (EUR/mois)',
        'Taux (USD/mois)',
        'Taux mensuel',
        'Taux/mois',
        'Taux mois',
      ]);
      const rawGenericRate = getField(r, ['Taux moyen', 'Taux']);
      const hasMonths =
        (rawMonths !== undefined && String(rawMonths).trim() !== '') ||
        (rawMonthlyRate !== undefined && String(rawMonthlyRate).trim() !== '');
      const hasDays =
        (rawDays !== undefined && String(rawDays).trim() !== '') ||
        (rawDailyRate !== undefined && String(rawDailyRate).trim() !== '');
      // Prefer Mois-expert / Taux (TND/mois) when both monthly and daily columns are present
      const isDaily = hasDays && !hasMonths;

      let unitQty = isDaily ? parseNumber(rawDays, 0) : parseNumber(rawMonths, 0);
      let unitRate = isDaily
        ? parseNumber(rawDailyRate ?? rawGenericRate, 0)
        : parseNumber(rawMonthlyRate ?? rawGenericRate, 0);

      const rawRem = getField(r, [
        'Rémunération HT (TND)',
        'Remuneration HT (TND)',
        'Rémunération totale HT',
        'Rémunération HT',
        'Remuneration HT',
        'Rémunération',
        'Coût',
        'Montant',
      ]);
      const hasRawRem = rawRem !== undefined && String(rawRem).trim() !== '';
      const remunerationHt = hasRawRem ? parseNumber(rawRem, 0) : unitQty * unitRate;

      if (unitRate === 0 && unitQty > 0 && remunerationHt > 0) {
        unitRate = Math.round((remunerationHt / unitQty) * 100) / 100;
      } else if (unitQty === 0 && unitRate > 0 && remunerationHt > 0) {
        unitQty = Math.round((remunerationHt / unitRate) * 100) / 100;
      } else if (unitRate === 0) {
        unitRate = isDaily ? 1300 : 17550;
      }

      const rawBudget = getField(r, ['Budget HT par tâche', 'Budget HT', 'Budget']);
      const hasExplicitBudget = rawBudget !== undefined && String(rawBudget).trim() !== '';
      const budgetHt = hasExplicitBudget ? parseNumber(rawBudget, 0) : remunerationHt;
      const plannedHours = parseNumber(
        getField(r, ['Heures prévues', 'Charge prévue', 'Prévu (h)']),
        isDaily ? unitQty * 8 : unitQty * 160
      );
      const actualHours = parseNumber(getField(r, ['Heures réalisées', 'Heures réelles', 'Réalisé (h)']), 0);
      rawHrMeta.push({
        hasExplicitBudget,
        entry: {
          expertName,
          role: String(getField(r, ['Fonction', 'Rôle', 'Poste']) ?? 'Expert').trim(),
          month: String(getField(r, ['Mois', 'Période', 'Date']) ?? `${year}-01`).trim(),
          taskCode: String(getField(r, ['Code tâche', 'Code tache', 'Code']) ?? 'T1').trim(),
          taskTitle: String(getField(r, ['Tâche', 'Intitulé tâche', 'Libellé tâche']) ?? 'Tâche 1').trim(),
          expertMonths: unitQty,
          monthlyRate: unitRate,
          rateUnit: isDaily ? 'day' : 'month',
          remunerationHt,
          budgetHt,
          plannedHours,
          actualHours,
          cost: remunerationHt,
        },
      });
    }

    const anyExplicitBudget = rawHrMeta.some((m) => m.hasExplicitBudget);
    const totalHrRem = rawHrMeta.reduce((s, m) => s + m.entry.remunerationHt, 0);
    if (!anyExplicitBudget && contractAmount > 0 && totalHrRem > 0) {
      let runningSum = 0;
      rawHrMeta.forEach((m, idx) => {
        if (idx === rawHrMeta.length - 1) {
          m.entry.budgetHt = Math.max(0, Math.round(contractAmount - runningSum));
        } else {
          const share = Math.round((m.entry.remunerationHt / totalHrRem) * contractAmount);
          m.entry.budgetHt = share;
          runningSum += share;
        }
      });
    }

    for (const m of rawHrMeta) {
      hrEntries.push(m.entry);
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

  const quotesSheet = findWorksheet(workbook, [
    'Devis',
    'Statut des devis',
    'Analyse financière',
    'Analyse financiere',
    'Devis Laboratoires',
    'Laboratoires',
    'Offres',
    'Dépenses',
    'Depenses',
  ]);
  const quotes: Quote[] = [];
  if (quotesSheet) {
    const todayDate = new Date();
    const todayMidnight = Date.UTC(todayDate.getUTCFullYear(), todayDate.getUTCMonth(), todayDate.getUTCDate());
    for (const r of worksheetToObjects(quotesSheet)) {
      const sheetPenalty = parseNumber(
        getField(r, ['Montant de pénalité HT', 'Montant pénalité HT', 'Montant penalite HT', 'Pénalité HT']),
        0
      );
      if (penaltyAmount === 0 && sheetPenalty > 0) {
        penaltyAmount = sheetPenalty;
      }

      const laboratory = String(
        getField(r, [
          'Laboratoires',
          'Laboratoire',
          'Prestataire',
          'Fournisseur',
          'Organisme',
          'Société',
          'Societe',
          'Nom',
          'Devis',
          'Libellé',
        ]) ?? ''
      ).trim();
      if (!laboratory || /^total$/i.test(laboratory)) continue;

      const amountHt = parseNumber(
        getField(r, ['Montant Global HT', 'Montant devis HT', 'Montant HT', 'Montant Global', 'Montant', 'Total HT', 'Prix HT']),
        0
      );
      const validUntilDate = parseDateValue(
        getField(r, [
          "Date limite Validité de l'offre",
          "Date limite validité de l'offre",
          'Date limite Validité',
          'Date limite validite',
          'Date limite',
          'Date de validité',
          'Date validité',
          'Validité',
          'Expiration',
        ]),
        ''
      );
      const rawDays = getField(r, ['Durée de validité (j)', 'Duree de validite (j)', 'Durée de validité', 'Jours restants', 'Validité (j)']);
      let validityDays = rawDays !== undefined && String(rawDays).trim() !== '' ? Math.round(parseNumber(rawDays, 0)) : 0;
      if (validUntilDate && /^\d{4}-\d{2}-\d{2}/.test(validUntilDate)) {
        const validMs = Date.parse(`${validUntilDate.slice(0, 10)}T00:00:00Z`);
        if (Number.isFinite(validMs)) {
          validityDays = Math.round((validMs - todayMidnight) / 86400000);
        }
      }
      const rawStatus = String(getField(r, ['Devis expirée', 'Devis expiree', 'Devis expiré', 'Statut', 'État']) ?? '').trim();
      const computedStatus =
        validUntilDate || (rawDays !== undefined && String(rawDays).trim() !== '')
          ? validityDays < 0
            ? 'Expirée'
            : 'Valide'
          : /expir/i.test(rawStatus)
            ? 'Expirée'
            : 'Valide';

      quotes.push({
        laboratory,
        amountHt,
        validUntilDate,
        validityDays,
        status: computedStatus,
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
        ...(phaseProgressText ? { phaseProgressText } : {}),
        ...(lastDeliveryDate ? { lastDeliveryDate } : {}),
        penaltyAmount,
        sourceType: 'excel',
      },
      phases,
      tasks,
      experts,
      assignments,
      hrEntries,
      hrControls,
      quotes,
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
      'Avancement de la phase',
      'Pénalité (TND HT)',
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
        p?.phaseProgressText ?? '',
        p?.penaltyAmount ?? 0,
        p?.sector ?? 'Sauvegarde Environnementale et Sociale',
        p?.currency ?? 'TND',
      ],
    ]
  );

  const phasesData: Phase[] = bundle?.phases.length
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
          grossPenaltyPct: 0,
          penaltyCapExceeded: 'Non dépassée',
          penaltyAmount: 0,
          contractAmountHt: p?.contractAmount ?? 657300,
          deliverable: 'Livrable 1 – Rapport minute, rapport provisoire et rapport définitif',
          serviceOrderDate: '2026-12-30',
          deliveryDate: '',
          contractualDeliveryDate: '2027-02-02',
          phaseProgressText: '',
          deliveryStatus: '',
          status: 'Non démarré',
        },
      ];

  addSheetWithRows(
    wb,
    'Pénalités',
    [
      'Phase',
      'Livrable',
      'Montant de la phase (TND HT)',
      'Date contractuelle de remise',
      'Date de remise',
      'Retard (jours)',
      'Pénalité brute (%)',
      'Pénalité brute (TND HT)',
      'Statut de la remise',
      'Dépassement plafond pénalité (5 % par phase)',
      'Pénalité plafonnée (%)',
    ],
    phasesData.map((ph) => {
      const grossPct =
        typeof ph.grossPenaltyPct === 'number'
          ? ph.grossPenaltyPct
          : ph.delayDays > 0
            ? Math.min(10, Math.round(ph.delayDays * 0.2 * 10) / 10)
            : 0;
      const capLabel = ph.penaltyCapExceeded || (grossPct > 5 ? 'Dépassée' : 'Non dépassée');
      const phaseTitle = ph.title || ph.code;
      return [
        phaseTitle,
        ph.deliverable ?? '',
        ph.contractAmountHt ?? 0,
        ph.contractualDeliveryDate ?? ph.endDate,
        ph.deliveryDate ?? '',
        ph.delayDays,
        grossPct,
        ph.penaltyAmount ?? 0,
        ph.deliveryStatus ?? '',
        capLabel,
        Math.min(grossPct, 5),
      ];
    })
  );
  addSheetWithRows(
    wb,
    'Phases',
    [
      'Code de la phase',
      'Intitulé de la phase',
      'Livrable',
      'Date OS',
      'Date début',
      'Date fin',
      'Date de remise',
      'Durée',
      'Avancement',
      'Avancement de la phase',
      'Retard phase (j)',
      'Dépassement plafond pénalité (5 % par phase)',
      'Pénalité brute (%)',
      'Statut',
    ],
    phasesData.map((ph) => {
      const grossPct =
        typeof ph.grossPenaltyPct === 'number'
          ? ph.grossPenaltyPct
          : ph.delayDays > 0
            ? Math.min(10, Math.round(ph.delayDays * 0.2 * 10) / 10)
            : 0;
      const capLabel = ph.penaltyCapExceeded || (grossPct > 5 ? 'Dépassée' : 'Non dépassée');
      return [
        ph.code,
        ph.title,
        ph.deliverable ?? '',
        ph.serviceOrderDate ?? '',
        ph.startDate,
        ph.endDate,
        ph.deliveryDate ?? '',
        ph.durationDays,
        ph.progress,
        ph.phaseProgressText ?? '',
        ph.delayDays,
        capLabel,
        grossPct,
        ph.status,
      ];
    })
  );

  const tasksData: Task[] = bundle?.tasks.length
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
          trackingRule: '',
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
      'Règle de suivi',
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
      t.trackingRule ?? '',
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
  const isDailyHrExport = hrData.some((h) => h.rateUnit === 'day');
  addSheetWithRows(
    wb,
    'RH',
    [
      "Nom de l'expert",
      'Fonction',
      'Mois',
      'Code tâche',
      'Tâche',
      isDailyHrExport ? 'Jours-expert' : 'Mois-expert',
      isDailyHrExport ? 'Taux (TND/jour)' : 'Taux (TND/mois)',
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

  const quotesData = bundle?.quotes?.length
    ? bundle.quotes
    : [
        {
          laboratory: 'Laboratoire Exemple',
          amountHt: 9000,
          validUntilDate: '2027-08-27',
          validityDays: 254,
          status: 'Valide',
        },
      ];
  addSheetWithRows(
    wb,
    'Devis',
    ['Laboratoires', 'Montant Global HT', "Date limite Validité de l'offre", 'Durée de validité (j)', 'Devis expirée'],
    quotesData.map((q) => [
      q.laboratory,
      q.amountHt,
      q.validUntilDate,
      q.validityDays ?? 0,
      q.status ?? 'Valide',
    ])
  );

  return wb.xlsx.writeBuffer();
}
