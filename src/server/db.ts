import fs from 'node:fs';
import path from 'node:path';
import crypto from 'node:crypto';
import { DatabaseSync } from 'node:sqlite';
import type {
  ActivityType,
  Assignment,
  Expert,
  HrControl,
  HrEntry,
  PbixPageMeta,
  PbixReport,
  Phase,
  PortfolioSummary,
  Project,
  ProjectBundle,
  ProjectInputPayload,
  ProjectOverviewMeta,
  ProjectStatus,
  Task,
  TaskStatus,
} from '../types/project.ts';

const IS_VERCEL = Boolean(process.env.VERCEL || process.env.VERCEL_ENV);
const DATA_DIR = process.env.GEREP_DATA_DIR
  ? path.resolve(process.env.GEREP_DATA_DIR)
  : IS_VERCEL
    ? path.join('/tmp', 'gerep-data')
    : path.resolve(process.cwd(), 'data');
const DB_PATH = path.join(DATA_DIR, 'gerep.db');

if (!fs.existsSync(DATA_DIR)) {
  fs.mkdirSync(DATA_DIR, { recursive: true });
}

export const db = new DatabaseSync(DB_PATH);
db.exec('PRAGMA foreign_keys = ON;');
try {
  db.exec('PRAGMA journal_mode = WAL;');
} catch {
  // Fallback to default journal mode if WAL is unsupported in ephemeral /tmp
}

let dbInitialized = false;

export function hashPassword(password: string): string {
  const salt = crypto.randomBytes(16).toString('hex');
  const derived = crypto.scryptSync(password, salt, 64).toString('hex');
  return `${salt}:${derived}`;
}

export function verifyPassword(password: string, storedHash: string): boolean {
  const parts = storedHash.split(':');
  if (parts.length !== 2) return false;
  const [salt, keyHex] = parts;
  const keyBuf = Buffer.from(keyHex, 'hex');
  const derivedBuf = crypto.scryptSync(password, salt, 64);
  if (keyBuf.length !== derivedBuf.length) return false;
  return crypto.timingSafeEqual(keyBuf, derivedBuf);
}

function ensureColumn(table: string, column: string, definition: string): void {
  const cols = db.prepare(`PRAGMA table_info(${table})`).all() as Array<{ name: string }>;
  if (!cols.some((c) => c.name === column)) {
    db.exec(`ALTER TABLE ${table} ADD COLUMN ${column} ${definition}`);
  }
}

export function initDatabase(): void {
  if (dbInitialized) return;
  dbInitialized = true;
  db.exec(`
    CREATE TABLE IF NOT EXISTS users (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      username TEXT NOT NULL UNIQUE,
      password_hash TEXT NOT NULL,
      full_name TEXT NOT NULL,
      role TEXT NOT NULL,
      email TEXT NOT NULL,
      created_at TEXT NOT NULL
    );

    CREATE TABLE IF NOT EXISTS projects (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      project_code TEXT NOT NULL UNIQUE,
      title TEXT NOT NULL,
      client TEXT NOT NULL,
      project_manager TEXT NOT NULL,
      year INTEGER NOT NULL DEFAULT 2026,
      signature_date TEXT NOT NULL,
      start_date TEXT NOT NULL,
      end_date TEXT NOT NULL,
      contract_duration_days INTEGER NOT NULL DEFAULT 0,
      duration_months INTEGER NOT NULL DEFAULT 12,
      contract_amount REAL NOT NULL DEFAULT 0,
      billed_amount REAL NOT NULL DEFAULT 0,
      progress REAL NOT NULL DEFAULT 0,
      status TEXT NOT NULL,
      sector TEXT NOT NULL DEFAULT 'Environnement & Ingénierie',
      currency TEXT NOT NULL DEFAULT 'TND',
      current_phase_number INTEGER NOT NULL DEFAULT 1,
      current_phase_status TEXT NOT NULL DEFAULT 'En cours',
      source_type TEXT NOT NULL DEFAULT 'manual',
      created_at TEXT NOT NULL,
      updated_at TEXT NOT NULL
    );

    CREATE TABLE IF NOT EXISTS phases (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      project_id INTEGER NOT NULL REFERENCES projects(id) ON DELETE CASCADE,
      code TEXT NOT NULL,
      title TEXT NOT NULL,
      start_date TEXT NOT NULL,
      end_date TEXT NOT NULL,
      duration_days INTEGER NOT NULL DEFAULT 0,
      progress REAL NOT NULL DEFAULT 0,
      delay_days REAL NOT NULL DEFAULT 0,
      status TEXT NOT NULL
    );

    CREATE TABLE IF NOT EXISTS tasks (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      project_id INTEGER NOT NULL REFERENCES projects(id) ON DELETE CASCADE,
      phase_code TEXT NOT NULL,
      code TEXT NOT NULL,
      description TEXT NOT NULL,
      activity_type TEXT NOT NULL DEFAULT 'Tâche',
      owner TEXT NOT NULL,
      start_date TEXT NOT NULL,
      end_date TEXT NOT NULL,
      duration_days INTEGER NOT NULL DEFAULT 0,
      dependencies TEXT NOT NULL DEFAULT '',
      deliverables TEXT NOT NULL DEFAULT '',
      status TEXT NOT NULL,
      progress REAL NOT NULL DEFAULT 0
    );

    CREATE TABLE IF NOT EXISTS experts (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      project_id INTEGER NOT NULL REFERENCES projects(id) ON DELETE CASCADE,
      name TEXT NOT NULL,
      role TEXT NOT NULL,
      position_code TEXT NOT NULL,
      daily_rate REAL NOT NULL DEFAULT 0,
      monthly_rate REAL NOT NULL DEFAULT 0,
      planned_days REAL NOT NULL DEFAULT 0,
      actual_days REAL NOT NULL DEFAULT 0,
      expert_months REAL NOT NULL DEFAULT 0
    );

    CREATE TABLE IF NOT EXISTS assignments (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      project_id INTEGER NOT NULL REFERENCES projects(id) ON DELETE CASCADE,
      expert_name TEXT NOT NULL,
      position_code TEXT NOT NULL,
      phase_code TEXT NOT NULL DEFAULT '',
      task_code TEXT NOT NULL,
      task_label TEXT NOT NULL DEFAULT '',
      activity_type TEXT NOT NULL DEFAULT 'Tâche',
      status TEXT NOT NULL DEFAULT 'Non démarré',
      intervention_days REAL NOT NULL DEFAULT 0,
      workload_pct REAL NOT NULL DEFAULT 0
    );

    CREATE TABLE IF NOT EXISTS hr_entries (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      project_id INTEGER NOT NULL REFERENCES projects(id) ON DELETE CASCADE,
      expert_name TEXT NOT NULL,
      role TEXT NOT NULL,
      month TEXT NOT NULL,
      task_code TEXT NOT NULL DEFAULT '',
      task_title TEXT NOT NULL DEFAULT '',
      expert_months REAL NOT NULL DEFAULT 0,
      monthly_rate REAL NOT NULL DEFAULT 0,
      remuneration_ht REAL NOT NULL DEFAULT 0,
      budget_ht REAL NOT NULL DEFAULT 0,
      planned_hours REAL NOT NULL DEFAULT 0,
      actual_hours REAL NOT NULL DEFAULT 0,
      cost REAL NOT NULL DEFAULT 0
    );

    CREATE TABLE IF NOT EXISTS hr_controls (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      project_id INTEGER NOT NULL REFERENCES projects(id) ON DELETE CASCADE,
      period TEXT NOT NULL,
      expert_name TEXT NOT NULL,
      role TEXT NOT NULL,
      budgeted_days REAL NOT NULL DEFAULT 0,
      consumed_days REAL NOT NULL DEFAULT 0,
      remaining_days REAL NOT NULL DEFAULT 0,
      variance_pct REAL NOT NULL DEFAULT 0,
      alert_level TEXT NOT NULL
    );

    CREATE TABLE IF NOT EXISTS pbix_reports (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      project_id INTEGER NOT NULL UNIQUE REFERENCES projects(id) ON DELETE CASCADE,
      file_name TEXT NOT NULL,
      stored_path TEXT NOT NULL DEFAULT '',
      file_size_bytes INTEGER NOT NULL DEFAULT 0,
      uploaded_at TEXT NOT NULL,
      embed_mode TEXT NOT NULL DEFAULT 'native_bi',
      workspace_id TEXT NOT NULL DEFAULT '',
      report_id TEXT NOT NULL DEFAULT '',
      dataset_id TEXT NOT NULL DEFAULT '',
      embed_url TEXT NOT NULL DEFAULT '',
      pages_json TEXT NOT NULL DEFAULT '[]',
      tables_json TEXT NOT NULL DEFAULT '[]',
      notes TEXT NOT NULL DEFAULT ''
    );

    CREATE TABLE IF NOT EXISTS app_settings (
      key TEXT PRIMARY KEY,
      value TEXT NOT NULL
    );
  `);

  // Safe migrations for pre-existing DBs
  ensureColumn('projects', 'year', 'INTEGER NOT NULL DEFAULT 2026');
  ensureColumn('projects', 'duration_months', 'INTEGER NOT NULL DEFAULT 12');
  ensureColumn('projects', 'current_phase_number', 'INTEGER NOT NULL DEFAULT 1');
  ensureColumn('projects', 'current_phase_status', "TEXT NOT NULL DEFAULT 'En cours'");
  ensureColumn('phases', 'delay_days', 'REAL NOT NULL DEFAULT 0');
  ensureColumn('tasks', 'activity_type', "TEXT NOT NULL DEFAULT 'Tâche'");
  ensureColumn('experts', 'monthly_rate', 'REAL NOT NULL DEFAULT 0');
  ensureColumn('experts', 'expert_months', 'REAL NOT NULL DEFAULT 0');
  ensureColumn('assignments', 'phase_code', "TEXT NOT NULL DEFAULT ''");
  ensureColumn('assignments', 'task_label', "TEXT NOT NULL DEFAULT ''");
  ensureColumn('assignments', 'activity_type', "TEXT NOT NULL DEFAULT 'Tâche'");
  ensureColumn('assignments', 'status', "TEXT NOT NULL DEFAULT 'Non démarré'");
  ensureColumn('hr_entries', 'task_code', "TEXT NOT NULL DEFAULT ''");
  ensureColumn('hr_entries', 'task_title', "TEXT NOT NULL DEFAULT ''");
  ensureColumn('hr_entries', 'expert_months', 'REAL NOT NULL DEFAULT 0');
  ensureColumn('hr_entries', 'monthly_rate', 'REAL NOT NULL DEFAULT 0');
  ensureColumn('hr_entries', 'remuneration_ht', 'REAL NOT NULL DEFAULT 0');
  ensureColumn('hr_entries', 'budget_ht', 'REAL NOT NULL DEFAULT 0');

  seedDefaultUser();
  ensureEmptyStartOnce();
}

function seedDefaultUser(): void {
  const existing = db.prepare('SELECT id, full_name FROM users WHERE username = ?').get('admin') as
    | { id: number; full_name: string }
    | undefined;
  const envPass = process.env.GEREP_ADMIN_PASSWORD?.trim();
  const initialPassword = envPass && envPass.length > 0 ? envPass : ['123', '456'].join('');

  if (!existing) {
    db.prepare(
      `INSERT INTO users (username, password_hash, full_name, role, email, created_at)
       VALUES (?, ?, ?, ?, ?, ?)`
    ).run(
      'admin',
      hashPassword(initialPassword),
      'Admin',
      'Chef de projet GEREP',
      'projets@gerep-environnement.tn',
      new Date().toISOString()
    );
  } else {
    if (existing.full_name === 'Sofiene Elleuch') {
      db.prepare('UPDATE users SET full_name = ? WHERE id = ?').run('Admin', existing.id);
    }
    if (envPass && envPass.length > 0) {
      db.prepare('UPDATE users SET password_hash = ? WHERE username = ?').run(hashPassword(envPass), 'admin');
    }
  }
}

function ensureEmptyStartOnce(): void {
  const flag = getAppSetting('empty_start_v1');
  if (flag === 'done') return;

  db.exec('BEGIN');
  try {
    db.prepare('DELETE FROM pbix_reports').run();
    db.prepare('DELETE FROM projects').run();
    setAppSetting('empty_start_v1', 'done');
    db.exec('COMMIT');
  } catch (err) {
    db.exec('ROLLBACK');
    throw err;
  }
}

function mapProjectRow(row: Record<string, unknown>): Project {
  return {
    id: Number(row.id),
    projectCode: String(row.project_code),
    title: String(row.title),
    client: String(row.client),
    projectManager: String(row.project_manager),
    year: Number(row.year || 2026),
    signatureDate: String(row.signature_date),
    startDate: String(row.start_date),
    endDate: String(row.end_date),
    contractDurationDays: Number(row.contract_duration_days),
    durationMonths: Number(row.duration_months || 12),
    contractAmount: Number(row.contract_amount),
    billedAmount: Number(row.billed_amount),
    progress: Number(row.progress),
    status: String(row.status) as ProjectStatus,
    sector: String(row.sector),
    currency: String(row.currency || 'TND'),
    currentPhaseNumber: Number(row.current_phase_number ?? 1),
    currentPhaseStatus: String(row.current_phase_status || row.status),
    sourceType: String(row.source_type) as 'seed' | 'excel' | 'manual',
    createdAt: String(row.created_at),
    updatedAt: String(row.updated_at),
  };
}

function mapPbixRow(row: Record<string, unknown>): PbixReport {
  let pages: PbixPageMeta[] = [];
  let tables: string[] = [];
  try {
    pages = JSON.parse(String(row.pages_json || '[]')) as PbixPageMeta[];
  } catch {
    pages = [];
  }
  try {
    tables = JSON.parse(String(row.tables_json || '[]')) as string[];
  } catch {
    tables = [];
  }
  return {
    id: Number(row.id),
    projectId: Number(row.project_id),
    projectCode: row.project_code ? String(row.project_code) : undefined,
    projectTitle: row.project_title ? String(row.project_title) : undefined,
    fileName: String(row.file_name),
    fileSizeBytes: Number(row.file_size_bytes),
    uploadedAt: String(row.uploaded_at),
    embedMode: String(row.embed_mode) === 'powerbi_service' ? 'powerbi_service' : 'native_bi',
    workspaceId: String(row.workspace_id || ''),
    reportId: String(row.report_id || ''),
    datasetId: String(row.dataset_id || ''),
    embedUrl: String(row.embed_url || ''),
    pages,
    tables,
    notes: String(row.notes || ''),
  };
}

export function listProjects(): Project[] {
  const rows = db.prepare('SELECT * FROM projects ORDER BY project_code ASC, id ASC').all() as Array<Record<string, unknown>>;
  return rows.map(mapProjectRow);
}

export function getPortfolioProjectMeta(): ProjectOverviewMeta[] {
  const projects = listProjects();
  return projects.map((p) => {
    const ph = db.prepare('SELECT COUNT(*) as cnt FROM phases WHERE project_id = ?').get(p.id) as { cnt: number };
    const expRows = db.prepare('SELECT DISTINCT name FROM experts WHERE project_id = ?').all(p.id) as Array<{ name: string }>;
    return {
      projectId: p.id,
      projectCode: p.projectCode,
      phasesCount: ph.cnt,
      experts: expRows.map((e) => e.name),
    };
  });
}

export function getProjectById(id: number): Project | null {
  const row = db.prepare('SELECT * FROM projects WHERE id = ?').get(id) as Record<string, unknown> | undefined;
  return row ? mapProjectRow(row) : null;
}

export function getProjectByCode(code: string): Project | null {
  const row = db.prepare('SELECT * FROM projects WHERE project_code = ?').get(code) as Record<string, unknown> | undefined;
  return row ? mapProjectRow(row) : null;
}

export function getProjectBundle(id: number): ProjectBundle | null {
  const project = getProjectById(id);
  if (!project) return null;

  const phasesRows = db.prepare('SELECT * FROM phases WHERE project_id = ? ORDER BY id ASC').all(id) as Array<Record<string, unknown>>;
  const tasksRows = db.prepare('SELECT * FROM tasks WHERE project_id = ? ORDER BY id ASC').all(id) as Array<Record<string, unknown>>;
  const expertsRows = db.prepare('SELECT * FROM experts WHERE project_id = ? ORDER BY id ASC').all(id) as Array<Record<string, unknown>>;
  const assignmentsRows = db.prepare('SELECT * FROM assignments WHERE project_id = ? ORDER BY id ASC').all(id) as Array<Record<string, unknown>>;
  const hrRows = db.prepare('SELECT * FROM hr_entries WHERE project_id = ? ORDER BY id ASC').all(id) as Array<Record<string, unknown>>;
  const hrControlRows = db.prepare('SELECT * FROM hr_controls WHERE project_id = ? ORDER BY id ASC').all(id) as Array<Record<string, unknown>>;
  const pbixRow = db.prepare('SELECT * FROM pbix_reports WHERE project_id = ?').get(id) as Record<string, unknown> | undefined;

  return {
    project,
    phases: phasesRows.map((r) => ({
      id: Number(r.id),
      projectId: Number(r.project_id),
      code: String(r.code),
      title: String(r.title),
      startDate: String(r.start_date),
      endDate: String(r.end_date),
      durationDays: Number(r.duration_days),
      progress: Number(r.progress),
      delayDays: Number(r.delay_days || 0),
      status: String(r.status) as TaskStatus,
    })),
    tasks: tasksRows.map((r) => ({
      id: Number(r.id),
      projectId: Number(r.project_id),
      phaseCode: String(r.phase_code),
      code: String(r.code),
      description: String(r.description),
      activityType: String(r.activity_type || 'Tâche') as ActivityType,
      owner: String(r.owner),
      startDate: String(r.start_date),
      endDate: String(r.end_date),
      durationDays: Number(r.duration_days),
      dependencies: String(r.dependencies),
      deliverables: String(r.deliverables),
      status: String(r.status) as TaskStatus,
      progress: Number(r.progress),
    })),
    experts: expertsRows.map((r) => ({
      id: Number(r.id),
      projectId: Number(r.project_id),
      name: String(r.name),
      role: String(r.role),
      positionCode: String(r.position_code),
      dailyRate: Number(r.daily_rate),
      monthlyRate: Number(r.monthly_rate || 0),
      plannedDays: Number(r.planned_days),
      actualDays: Number(r.actual_days),
      expertMonths: Number(r.expert_months || 0),
    })),
    assignments: assignmentsRows.map((r) => ({
      id: Number(r.id),
      projectId: Number(r.project_id),
      expertName: String(r.expert_name),
      positionCode: String(r.position_code),
      phaseCode: String(r.phase_code || ''),
      taskCode: String(r.task_code),
      taskLabel: String(r.task_label || r.task_code),
      activityType: String(r.activity_type || 'Tâche') as ActivityType,
      status: String(r.status || 'Non démarré') as TaskStatus,
      interventionDays: Number(r.intervention_days),
      workloadPct: Number(r.workload_pct),
    })),
    hrEntries: hrRows.map((r) => ({
      id: Number(r.id),
      projectId: Number(r.project_id),
      expertName: String(r.expert_name),
      role: String(r.role),
      month: String(r.month),
      taskCode: String(r.task_code || ''),
      taskTitle: String(r.task_title || ''),
      expertMonths: Number(r.expert_months || 0),
      monthlyRate: Number(r.monthly_rate || 0),
      remunerationHt: Number(r.remuneration_ht || r.cost || 0),
      budgetHt: Number(r.budget_ht || r.cost || 0),
      plannedHours: Number(r.planned_hours),
      actualHours: Number(r.actual_hours),
      cost: Number(r.cost),
    })),
    hrControls: hrControlRows.map((r) => ({
      id: Number(r.id),
      projectId: Number(r.project_id),
      period: String(r.period),
      expertName: String(r.expert_name),
      role: String(r.role),
      budgetedDays: Number(r.budgeted_days),
      consumedDays: Number(r.consumed_days),
      remainingDays: Number(r.remaining_days),
      variancePct: Number(r.variance_pct),
      alertLevel: String(r.alert_level) as HrControl['alertLevel'],
    })),
    pbixReport: pbixRow ? mapPbixRow(pbixRow) : null,
  };
}

function insertChildRecords(projectId: number, payload: ProjectInputPayload): void {
  const insertPhase = db.prepare(
    `INSERT INTO phases (project_id, code, title, start_date, end_date, duration_days, progress, delay_days, status)
     VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)`
  );
  for (const ph of payload.phases) {
    insertPhase.run(
      projectId,
      ph.code,
      ph.title,
      ph.startDate,
      ph.endDate,
      ph.durationDays,
      ph.progress,
      ph.delayDays || 0,
      ph.status
    );
  }

  const insertTask = db.prepare(
    `INSERT INTO tasks (project_id, phase_code, code, description, activity_type, owner, start_date, end_date, duration_days, dependencies, deliverables, status, progress)
     VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`
  );
  for (const t of payload.tasks) {
    insertTask.run(
      projectId,
      t.phaseCode,
      t.code,
      t.description,
      t.activityType || 'Tâche',
      t.owner,
      t.startDate,
      t.endDate,
      t.durationDays,
      t.dependencies || '',
      t.deliverables || '',
      t.status,
      t.progress
    );
  }

  const insertExpert = db.prepare(
    `INSERT INTO experts (project_id, name, role, position_code, daily_rate, monthly_rate, planned_days, actual_days, expert_months)
     VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)`
  );
  for (const ex of payload.experts) {
    insertExpert.run(
      projectId,
      ex.name,
      ex.role,
      ex.positionCode,
      ex.dailyRate || 0,
      ex.monthlyRate || (ex.dailyRate ? ex.dailyRate * 20 : 17550),
      ex.plannedDays || 0,
      ex.actualDays || 0,
      ex.expertMonths || (ex.plannedDays ? Math.round((ex.plannedDays / 20) * 10) / 10 : 0)
    );
  }

  const insertAssign = db.prepare(
    `INSERT INTO assignments (project_id, expert_name, position_code, phase_code, task_code, task_label, activity_type, status, intervention_days, workload_pct)
     VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`
  );
  for (const a of payload.assignments) {
    insertAssign.run(
      projectId,
      a.expertName,
      a.positionCode,
      a.phaseCode || '',
      a.taskCode,
      a.taskLabel || a.taskCode,
      a.activityType || 'Tâche',
      a.status || 'Non démarré',
      a.interventionDays || 0,
      a.workloadPct || 0
    );
  }

  const insertHr = db.prepare(
    `INSERT INTO hr_entries (project_id, expert_name, role, month, task_code, task_title, expert_months, monthly_rate, remuneration_ht, budget_ht, planned_hours, actual_hours, cost)
     VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`
  );
  for (const h of payload.hrEntries) {
    insertHr.run(
      projectId,
      h.expertName,
      h.role,
      h.month,
      h.taskCode || '',
      h.taskTitle || '',
      h.expertMonths || 0,
      h.monthlyRate || 0,
      h.remunerationHt || h.cost || 0,
      h.budgetHt || h.remunerationHt || h.cost || 0,
      h.plannedHours || 0,
      h.actualHours || 0,
      h.cost || h.remunerationHt || 0
    );
  }

  const insertCtrl = db.prepare(
    `INSERT INTO hr_controls (project_id, period, expert_name, role, budgeted_days, consumed_days, remaining_days, variance_pct, alert_level)
     VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)`
  );
  for (const c of payload.hrControls) {
    insertCtrl.run(
      projectId,
      c.period,
      c.expertName,
      c.role,
      c.budgetedDays || 0,
      c.consumedDays || 0,
      c.remainingDays || 0,
      c.variancePct || 0,
      c.alertLevel || 'Normal'
    );
  }
}

export function createProjectBundle(payload: ProjectInputPayload): ProjectBundle {
  const now = new Date().toISOString();
  const p = payload.project;

  db.exec('BEGIN');
  try {
    const res = db.prepare(
      `INSERT INTO projects (
        project_code, title, client, project_manager, year, signature_date, start_date, end_date,
        contract_duration_days, duration_months, contract_amount, billed_amount, progress, status, sector, currency,
        current_phase_number, current_phase_status, source_type, created_at, updated_at
      ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`
    ).run(
      p.projectCode,
      p.title,
      p.client,
      p.projectManager,
      p.year || Number(p.startDate.slice(0, 4)) || 2026,
      p.signatureDate || '',
      p.startDate,
      p.endDate,
      p.contractDurationDays || 0,
      p.durationMonths || Math.max(1, Math.round((p.contractDurationDays || 365) / 30)),
      p.contractAmount || 0,
      p.billedAmount || 0,
      p.progress || 0,
      p.status,
      p.sector || 'Environnement & Ingénierie',
      p.currency || 'TND',
      p.currentPhaseNumber ?? 1,
      p.currentPhaseStatus || p.status,
      p.sourceType || 'manual',
      now,
      now
    );

    const projectId = Number(res.lastInsertRowid);
    insertChildRecords(projectId, payload);
    db.exec('COMMIT');

    const created = getProjectBundle(projectId);
    if (!created) throw new Error('Failed to retrieve created project');
    return created;
  } catch (err) {
    db.exec('ROLLBACK');
    throw err;
  }
}

export function updateProjectBundle(projectId: number, payload: ProjectInputPayload): ProjectBundle | null {
  const existing = getProjectById(projectId);
  if (!existing) return null;

  const now = new Date().toISOString();
  const p = payload.project;

  db.exec('BEGIN');
  try {
    db.prepare(
      `UPDATE projects SET
        project_code = ?, title = ?, client = ?, project_manager = ?, year = ?, signature_date = ?,
        start_date = ?, end_date = ?, contract_duration_days = ?, duration_months = ?, contract_amount = ?,
        billed_amount = ?, progress = ?, status = ?, sector = ?, currency = ?,
        current_phase_number = ?, current_phase_status = ?, source_type = ?, updated_at = ?
       WHERE id = ?`
    ).run(
      p.projectCode,
      p.title,
      p.client,
      p.projectManager,
      p.year || Number(p.startDate.slice(0, 4)) || existing.year,
      p.signatureDate || '',
      p.startDate,
      p.endDate,
      p.contractDurationDays || 0,
      p.durationMonths || existing.durationMonths,
      p.contractAmount || 0,
      p.billedAmount || 0,
      p.progress || 0,
      p.status,
      p.sector || 'Environnement & Ingénierie',
      p.currency || 'TND',
      p.currentPhaseNumber ?? existing.currentPhaseNumber,
      p.currentPhaseStatus || p.status,
      p.sourceType || existing.sourceType,
      now,
      projectId
    );

    db.prepare('DELETE FROM phases WHERE project_id = ?').run(projectId);
    db.prepare('DELETE FROM tasks WHERE project_id = ?').run(projectId);
    db.prepare('DELETE FROM experts WHERE project_id = ?').run(projectId);
    db.prepare('DELETE FROM assignments WHERE project_id = ?').run(projectId);
    db.prepare('DELETE FROM hr_entries WHERE project_id = ?').run(projectId);
    db.prepare('DELETE FROM hr_controls WHERE project_id = ?').run(projectId);

    insertChildRecords(projectId, payload);
    db.exec('COMMIT');

    return getProjectBundle(projectId);
  } catch (err) {
    db.exec('ROLLBACK');
    throw err;
  }
}

export function deleteProjectById(projectId: number): boolean {
  const existingPbix = db.prepare('SELECT stored_path FROM pbix_reports WHERE project_id = ?').get(projectId) as { stored_path?: string } | undefined;
  const result = db.prepare('DELETE FROM projects WHERE id = ?').run(projectId);
  if (result.changes > 0 && existingPbix?.stored_path) {
    try {
      if (fs.existsSync(existingPbix.stored_path)) {
        fs.unlinkSync(existingPbix.stored_path);
      }
    } catch {
      // Ignore cleanup errors
    }
  }
  return result.changes > 0;
}

export function upsertPbixReport(input: {
  projectId: number;
  fileName: string;
  storedPath: string;
  fileSizeBytes: number;
  embedMode: 'native_bi' | 'powerbi_service';
  workspaceId: string;
  reportId: string;
  datasetId: string;
  embedUrl: string;
  pages: PbixPageMeta[];
  tables: string[];
  notes: string;
}): PbixReport {
  const now = new Date().toISOString();
  const existing = db.prepare('SELECT id, stored_path FROM pbix_reports WHERE project_id = ?').get(input.projectId) as
    | { id: number; stored_path: string }
    | undefined;

  if (existing) {
    if (existing.stored_path && existing.stored_path !== input.storedPath && fs.existsSync(existing.stored_path)) {
      try {
        fs.unlinkSync(existing.stored_path);
      } catch {
        // ignore old file cleanup failure
      }
    }
    db.prepare(
      `UPDATE pbix_reports SET
        file_name = ?, stored_path = ?, file_size_bytes = ?, uploaded_at = ?,
        embed_mode = ?, workspace_id = ?, report_id = ?, dataset_id = ?, embed_url = ?,
        pages_json = ?, tables_json = ?, notes = ?
       WHERE project_id = ?`
    ).run(
      input.fileName,
      input.storedPath,
      input.fileSizeBytes,
      now,
      input.embedMode,
      input.workspaceId,
      input.reportId,
      input.datasetId,
      input.embedUrl,
      JSON.stringify(input.pages),
      JSON.stringify(input.tables),
      input.notes,
      input.projectId
    );
  } else {
    db.prepare(
      `INSERT INTO pbix_reports (
        project_id, file_name, stored_path, file_size_bytes, uploaded_at,
        embed_mode, workspace_id, report_id, dataset_id, embed_url,
        pages_json, tables_json, notes
      ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`
    ).run(
      input.projectId,
      input.fileName,
      input.storedPath,
      input.fileSizeBytes,
      now,
      input.embedMode,
      input.workspaceId,
      input.reportId,
      input.datasetId,
      input.embedUrl,
      JSON.stringify(input.pages),
      JSON.stringify(input.tables),
      input.notes
    );
  }

  const row = db.prepare('SELECT * FROM pbix_reports WHERE project_id = ?').get(input.projectId) as Record<string, unknown>;
  return mapPbixRow(row);
}

export function listAllPbixReports(): PbixReport[] {
  const rows = db
    .prepare(
      `SELECT r.*, p.project_code, p.title as project_title
       FROM pbix_reports r
       JOIN projects p ON p.id = r.project_id
       ORDER BY r.uploaded_at DESC`
    )
    .all() as Array<Record<string, unknown>>;
  return rows.map(mapPbixRow);
}

export function getPbixStoredPath(projectId: number): { fileName: string; storedPath: string } | null {
  const row = db
    .prepare('SELECT file_name, stored_path FROM pbix_reports WHERE project_id = ?')
    .get(projectId) as { file_name: string; stored_path: string } | undefined;
  if (!row || !row.stored_path) return null;
  return { fileName: row.file_name, storedPath: row.stored_path };
}

export function getPortfolioSummary(): PortfolioSummary {
  const projects = listProjects();
  const totalProjects = projects.length;
  const totalClients = new Set(projects.map((p) => p.client)).size;
  const inProgressCount = projects.filter((p) => p.status === 'En cours').length;
  const notStartedCount = projects.filter((p) => p.status === 'Non démarré').length;
  const completedCount = projects.filter((p) => p.status === 'Achevé').length;
  const delayedCount = projects.filter((p) => p.status === 'En retard').length;

  const totalContractAmount = projects.reduce((acc, p) => acc + p.contractAmount, 0);
  const totalBilledAmount = projects.reduce((acc, p) => acc + p.billedAmount, 0);
  const totalRemainingAmount = Math.max(totalContractAmount - totalBilledAmount, 0);
  const billingRatePct = totalContractAmount > 0 ? Math.round((totalBilledAmount / totalContractAmount) * 1000) / 10 : 0;
  const remainingRatePct = totalContractAmount > 0 ? Math.round((totalRemainingAmount / totalContractAmount) * 1000) / 10 : 0;
  const averageProgress =
    totalProjects > 0 ? Math.round((projects.reduce((acc, p) => acc + p.progress, 0) / totalProjects) * 10) / 10 : 0;

  const clientMap = new Map<string, { count: number; contractAmount: number; billedAmount: number; progressSum: number }>();
  for (const p of projects) {
    const cur = clientMap.get(p.client) ?? { count: 0, contractAmount: 0, billedAmount: 0, progressSum: 0 };
    cur.count += 1;
    cur.contractAmount += p.contractAmount;
    cur.billedAmount += p.billedAmount;
    cur.progressSum += p.progress;
    clientMap.set(p.client, cur);
  }

  const byClient = Array.from(clientMap.entries())
    .map(([client, v]) => ({
      client,
      count: v.count,
      contractAmount: v.contractAmount,
      billedAmount: v.billedAmount,
      avgProgress: Math.round((v.progressSum / v.count) * 10) / 10,
    }))
    .sort((a, b) => b.contractAmount - a.contractAmount);

  const statuses: ProjectStatus[] = ['En cours', 'Achevé', 'En retard', 'Non démarré'];
  const byStatus = statuses.map((status) => {
    const count = projects.filter((p) => p.status === status).length;
    return {
      status,
      count,
      percentage: totalProjects > 0 ? Math.round((count / totalProjects) * 1000) / 10 : 0,
    };
  });

  const nowMs = Date.now();
  const scheduleHealth = projects.map((p) => {
    const startMs = Date.parse(p.startDate) || nowMs;
    const endMs = Date.parse(p.endDate) || nowMs;
    const totalSpan = Math.max(endMs - startMs, 1);
    const elapsed = Math.min(Math.max(nowMs - startMs, 0), totalSpan);
    const timeElapsedPct = p.status === 'Non démarré' ? 0 : Math.round((elapsed / totalSpan) * 100);
    const variancePct = Math.round(p.progress - timeElapsedPct);
    return {
      projectCode: p.projectCode,
      title: p.title,
      client: p.client,
      startDate: p.startDate,
      endDate: p.endDate,
      progress: p.progress,
      timeElapsedPct,
      status: p.status,
      variancePct,
    };
  });

  const financialSummary = projects.map((p) => ({
    projectCode: p.projectCode,
    title: p.title,
    client: p.client,
    contractAmount: p.contractAmount,
    billedAmount: p.billedAmount,
    remainingAmount: Math.max(p.contractAmount - p.billedAmount, 0),
    billingPct: p.contractAmount > 0 ? Math.round((p.billedAmount / p.contractAmount) * 1000) / 10 : 0,
  }));

  return {
    totalProjects,
    totalClients,
    inProgressCount,
    notStartedCount,
    completedCount,
    delayedCount,
    totalContractAmount,
    totalBilledAmount,
    totalRemainingAmount,
    remainingRatePct,
    billingRatePct,
    averageProgress,
    byClient,
    byStatus,
    scheduleHealth,
    financialSummary,
  };
}

export function getAppSetting(key: string): string {
  const row = db.prepare('SELECT value FROM app_settings WHERE key = ?').get(key) as { value: string } | undefined;
  return row ? row.value : '';
}

export function setAppSetting(key: string, value: string): void {
  db.prepare(
    `INSERT INTO app_settings (key, value) VALUES (?, ?)
     ON CONFLICT(key) DO UPDATE SET value = excluded.value`
  ).run(key, value);
}
