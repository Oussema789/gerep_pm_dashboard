import {
  collection,
  doc,
  getDoc,
  getDocs,
  limit,
  query,
  serverTimestamp,
  setDoc,
  Timestamp,
  where,
  writeBatch,
  type DocumentData,
} from 'firebase/firestore';
import type { User } from 'firebase/auth';
import { auth, db } from '../firebase.ts';
import { handleFirestoreError, OperationType } from './firestoreErrors.ts';
import type {
  ActivityType,
  Assignment,
  AuthUser,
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
  Quote,
  Task,
  TaskStatus,
} from '../types/project.ts';

const ADMIN_EMAIL = 'oussamakhlifi000@gmail.com';
const VALID_PROJECT_STATUSES: ProjectStatus[] = ['En cours', 'Non démarré', 'Achevé', 'En retard'];
const VALID_TASK_STATUSES: TaskStatus[] = ['À faire', 'Non démarré', "En attente d'OS", 'En cours', 'Terminé', 'En retard', 'Bloqué'];
const VALID_ACTIVITY_TYPES: ActivityType[] = ['Phase', 'Tâche', 'Jalon', 'Validation', 'Livrable'];
const VALID_ALERT_LEVELS: Array<'Normal' | 'Vigilance' | 'Dépassement'> = ['Normal', 'Vigilance', 'Dépassement'];

function requireVerifiedUid(): string {
  const user = auth.currentUser;
  if (!user || !user.uid) {
    throw new Error('Session expirée. Veuillez vous reconnecter.');
  }
  return user.uid;
}

function clamp(val: number, min: number, max: number): number {
  if (!Number.isFinite(val)) return min;
  return Math.min(max, Math.max(min, val));
}

function nonNeg(val: unknown): number {
  const n = Number(val);
  return Number.isFinite(n) && n >= 0 ? n : 0;
}

function str(val: unknown, maxLen: number, fallback = ''): string {
  const s = typeof val === 'string' ? val.trim() : val !== undefined && val !== null ? String(val).trim() : '';
  const chosen = s || fallback;
  return chosen.slice(0, maxLen);
}

function coerceProjectStatus(val: unknown): ProjectStatus {
  const s = str(val, 32);
  if ((VALID_PROJECT_STATUSES as string[]).includes(s)) return s as ProjectStatus;
  if (/retard/i.test(s)) return 'En retard';
  if (/achev|termin/i.test(s)) return 'Achevé';
  if (/non.*d[eé]marr/i.test(s)) return 'Non démarré';
  return 'En cours';
}

function coerceTaskStatus(val: unknown): TaskStatus {
  const s = str(val, 32);
  if ((VALID_TASK_STATUSES as string[]).includes(s)) return s as TaskStatus;
  if (/attente.*os|en\s*attente/i.test(s)) return "En attente d'OS";
  if (/retard/i.test(s)) return 'En retard';
  if (/bloqu/i.test(s)) return 'Bloqué';
  if (/termin|achev|valid/i.test(s)) return 'Terminé';
  if (/en\s*cours/i.test(s)) return 'En cours';
  if (/faire/i.test(s)) return 'À faire';
  return 'Non démarré';
}

function coerceActivityType(val: unknown): ActivityType {
  const s = str(val, 32);
  if ((VALID_ACTIVITY_TYPES as string[]).includes(s)) return s as ActivityType;
  if (/phase/i.test(s)) return 'Phase';
  if (/jalon|milestone/i.test(s)) return 'Jalon';
  if (/valid/i.test(s)) return 'Validation';
  if (/livrable/i.test(s)) return 'Livrable';
  return 'Tâche';
}

function coerceAlertLevel(val: unknown): 'Normal' | 'Vigilance' | 'Dépassement' {
  const s = str(val, 32);
  if ((VALID_ALERT_LEVELS as string[]).includes(s)) return s as 'Normal' | 'Vigilance' | 'Dépassement';
  if (/d[eé]pass/i.test(s)) return 'Dépassement';
  if (/vigil/i.test(s)) return 'Vigilance';
  return 'Normal';
}

export function toSafeProjectDocId(projectCode: string): string {
  const cleaned = projectCode
    .trim()
    .replace(/[^a-zA-Z0-9_-]+/g, '_')
    .replace(/^_+|_+$/g, '')
    .slice(0, 100);
  return `proj_${cleaned || Date.now().toString(36)}`;
}

function toIsoString(val: unknown): string {
  if (val instanceof Timestamp) return val.toDate().toISOString();
  if (val && typeof val === 'object' && 'toDate' in val && typeof (val as { toDate: () => Date }).toDate === 'function') {
    return (val as { toDate: () => Date }).toDate().toISOString();
  }
  if (typeof val === 'string' && val) return val;
  return new Date().toISOString();
}

function mapDocToProject(id: string, data: DocumentData): Project {
  return {
    id,
    projectCode: String(data.projectCode ?? ''),
    title: String(data.title ?? ''),
    client: String(data.client ?? ''),
    projectManager: String(data.projectManager ?? ''),
    year: Number(data.year ?? 2026),
    signatureDate: String(data.signatureDate ?? ''),
    startDate: String(data.startDate ?? ''),
    endDate: String(data.endDate ?? ''),
    contractDurationDays: Number(data.contractDurationDays ?? 0),
    durationMonths: Number(data.durationMonths ?? 1),
    contractAmount: Number(data.contractAmount ?? 0),
    billedAmount: Number(data.billedAmount ?? 0),
    progress: Number(data.progress ?? 0),
    status: coerceProjectStatus(data.status),
    sector: String(data.sector ?? ''),
    currency: String(data.currency ?? 'TND'),
    currentPhaseNumber: Number(data.currentPhaseNumber ?? 0),
    currentPhaseStatus: String(data.currentPhaseStatus ?? ''),
    phaseProgressText: typeof data.phaseProgressText === 'string' ? data.phaseProgressText : '',
    lastDeliveryDate: typeof data.lastDeliveryDate === 'string' ? data.lastDeliveryDate : '',
    penaltyAmount: Number(data.penaltyAmount ?? 0),
    sourceType:
      data.sourceType === 'excel' || data.sourceType === 'seed' || data.sourceType === 'manual'
        ? data.sourceType
        : 'manual',
    phasesCount: Number(data.phasesCount ?? 0),
    expertNames: Array.isArray(data.expertNames) ? data.expertNames.map(String) : [],
    ownerId: typeof data.ownerId === 'string' ? data.ownerId : undefined,
    createdAt: toIsoString(data.createdAt),
    updatedAt: toIsoString(data.updatedAt),
  };
}

function sanitizeDisplayName(rawName: string | null | undefined): string {
  const cleaned = (rawName ?? '').trim();
  if (!cleaned || /sofiene\s+elleuch/i.test(cleaned)) {
    return 'Admin';
  }
  return cleaned.slice(0, 120);
}

export async function ensureUserProfile(firebaseUser: User): Promise<AuthUser> {
  const uid = firebaseUser.uid;
  const userPath = `users/${uid}`;
  const defaultDisplay = sanitizeDisplayName(firebaseUser.displayName);
  const isBootstrappedAdmin =
    firebaseUser.email?.toLowerCase() === ADMIN_EMAIL && firebaseUser.emailVerified === true;

  try {
    const snap = await getDoc(doc(db, 'users', uid));
    if (snap.exists()) {
      const data = snap.data();
      const displayName = sanitizeDisplayName(typeof data.displayName === 'string' ? data.displayName : defaultDisplay);
      const role = typeof data.role === 'string' ? data.role : isBootstrappedAdmin ? 'Admin' : 'Chef de projet';
      return {
        id: uid,
        uid,
        username: firebaseUser.email || uid,
        fullName: displayName,
        role,
        email: firebaseUser.email || '',
      };
    }

    const role = isBootstrappedAdmin ? 'Admin' : 'Chef de projet';
    await setDoc(doc(db, 'users', uid), {
      uid,
      displayName: defaultDisplay,
      role,
      createdAt: serverTimestamp(),
      updatedAt: serverTimestamp(),
    });

    return {
      id: uid,
      uid,
      username: firebaseUser.email || uid,
      fullName: defaultDisplay,
      role,
      email: firebaseUser.email || '',
    };
  } catch (err) {
    handleFirestoreError(err, OperationType.WRITE, userPath);
  }
}

export async function listWorkspaceProjects(): Promise<Project[]> {
  requireVerifiedUid();
  const path = 'projects';
  try {
    const q = query(collection(db, 'projects'), where('visibility', '==', 'workspace'), limit(200));
    const snap = await getDocs(q);
    const list = snap.docs.map((d) => mapDocToProject(d.id, d.data()));
    list.sort((a, b) => a.projectCode.localeCompare(b.projectCode));
    return list;
  } catch (err) {
    handleFirestoreError(err, OperationType.LIST, path);
  }
}

export function buildPortfolioMetaFromProjects(projects: Project[]): ProjectOverviewMeta[] {
  return projects.map((p) => ({
    projectId: p.id,
    projectCode: p.projectCode,
    phasesCount: p.phasesCount && p.phasesCount > 0 ? p.phasesCount : 1,
    experts: p.expertNames ?? [],
  }));
}

export function computePortfolioSummary(projects: Project[]): PortfolioSummary {
  const totalProjects = projects.length;
  const totalClients = new Set(projects.map((p) => p.client)).size;
  const inProgressCount = projects.filter((p) => p.status === 'En cours').length;
  const notStartedCount = projects.filter((p) => p.status === 'Non démarré').length;
  const completedCount = projects.filter((p) => p.status === 'Achevé').length;
  const delayedCount = projects.filter((p) => p.status === 'En retard').length;

  const totalContractAmount = projects.reduce((acc, p) => acc + p.contractAmount, 0);
  const totalBilledAmount = projects.reduce((acc, p) => acc + p.billedAmount, 0);
  const totalRemainingAmount = Math.max(totalContractAmount - totalBilledAmount, 0);
  const billingRatePct = totalContractAmount > 0 ? Math.round((totalBilledAmount / totalContractAmount) * 100) : 0;
  const remainingRatePct = totalContractAmount > 0 ? Math.round((totalRemainingAmount / totalContractAmount) * 100) : 0;
  const averageProgress =
    totalProjects > 0 ? Math.round(projects.reduce((acc, p) => acc + p.progress, 0) / totalProjects) : 0;

  const clientMap = new Map<
    string,
    { client: string; count: number; contractAmount: number; billedAmount: number; progressSum: number }
  >();
  for (const p of projects) {
    const cur = clientMap.get(p.client) ?? {
      client: p.client,
      count: 0,
      contractAmount: 0,
      billedAmount: 0,
      progressSum: 0,
    };
    cur.count += 1;
    cur.contractAmount += p.contractAmount;
    cur.billedAmount += p.billedAmount;
    cur.progressSum += p.progress;
    clientMap.set(p.client, cur);
  }
  const byClient = Array.from(clientMap.values()).map((c) => ({
    client: c.client,
    count: c.count,
    contractAmount: c.contractAmount,
    billedAmount: c.billedAmount,
    avgProgress: c.count > 0 ? Math.round(c.progressSum / c.count) : 0,
  }));

  const statuses: ProjectStatus[] = ['En cours', 'Non démarré', 'Achevé', 'En retard'];
  const byStatus = statuses.map((status) => {
    const count = projects.filter((p) => p.status === status).length;
    return {
      status,
      count,
      percentage: totalProjects > 0 ? Math.round((count / totalProjects) * 100) : 0,
    };
  });

  const nowMs = Date.now();
  const scheduleHealth = projects.map((p) => {
    const startMs = Date.parse(p.startDate) || nowMs;
    const endMs = Math.max(Date.parse(p.endDate) || startMs + 86400000, startMs + 86400000);
    const timeElapsedPct = clamp(Math.round(((nowMs - startMs) / (endMs - startMs)) * 100), 0, 100);
    return {
      projectCode: p.projectCode,
      title: p.title,
      client: p.client,
      startDate: p.startDate,
      endDate: p.endDate,
      progress: p.progress,
      timeElapsedPct,
      status: p.status,
      variancePct: p.progress - timeElapsedPct,
    };
  });

  const financialSummary = projects.map((p) => {
    const remainingAmount = Math.max(p.contractAmount - p.billedAmount, 0);
    return {
      projectCode: p.projectCode,
      title: p.title,
      client: p.client,
      contractAmount: p.contractAmount,
      billedAmount: p.billedAmount,
      remainingAmount,
      billingPct: p.contractAmount > 0 ? Math.round((p.billedAmount / p.contractAmount) * 100) : 0,
    };
  });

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

function sortByOrder<T extends { orderIndex?: number }>(items: T[]): T[] {
  return [...items].sort((a, b) => (a.orderIndex ?? 0) - (b.orderIndex ?? 0));
}

export async function getProjectBundleFirestore(projectId: string): Promise<ProjectBundle> {
  requireVerifiedUid();
  if (!/^[a-zA-Z0-9_-]{1,128}$/.test(projectId)) {
    throw new Error('Identifiant de projet invalide.');
  }

  const projectPath = `projects/${projectId}`;
  let projectSnap;
  try {
    projectSnap = await getDoc(doc(db, 'projects', projectId));
  } catch (err) {
    handleFirestoreError(err, OperationType.GET, projectPath);
  }

  if (!projectSnap.exists()) {
    throw new Error('Projet introuvable.');
  }

  const project = mapDocToProject(projectSnap.id, projectSnap.data());

  const readSub = async <T>(sub: string): Promise<Array<T & { orderIndex?: number; docId: string }>> => {
    const subPath = `projects/${projectId}/${sub}`;
    try {
      const snap = await getDocs(query(collection(db, 'projects', projectId, sub), limit(500)));
      return snap.docs.map((d) => ({ ...(d.data() as T), docId: d.id }));
    } catch (err) {
      handleFirestoreError(err, OperationType.LIST, subPath);
    }
  };

  const [phasesRaw, tasksRaw, expertsRaw, assignmentsRaw, hrEntriesRaw, hrControlsRaw, quotesRaw, pbixRaw] = await Promise.all([
    readSub<Phase>('phases'),
    readSub<Task>('tasks'),
    readSub<Expert>('experts'),
    readSub<Assignment>('assignments'),
    readSub<HrEntry>('hrEntries'),
    readSub<HrControl>('hrControls'),
    readSub<Quote>('quotes'),
    readSub<PbixReport>('pbixReports'),
  ]);

  const phases: Phase[] = sortByOrder(phasesRaw).map(({ docId, ...rest }) => ({
    ...rest,
    id: docId,
    projectId,
  }));
  const tasks: Task[] = sortByOrder(tasksRaw).map(({ docId, ...rest }) => ({
    ...rest,
    id: docId,
    projectId,
  }));
  const experts: Expert[] = sortByOrder(expertsRaw).map(({ docId, ...rest }) => ({
    ...rest,
    id: docId,
    projectId,
  }));
  const assignments: Assignment[] = sortByOrder(assignmentsRaw).map(({ docId, ...rest }) => ({
    ...rest,
    id: docId,
    projectId,
  }));
  const hrEntries: HrEntry[] = sortByOrder(hrEntriesRaw).map(({ docId, ...rest }) => ({
    ...rest,
    id: docId,
    projectId,
  }));
  const hrControls: HrControl[] = sortByOrder(hrControlsRaw).map(({ docId, ...rest }) => ({
    ...rest,
    id: docId,
    projectId,
  }));
  const quotes: Quote[] = sortByOrder(quotesRaw).map(({ docId, ...rest }) => ({
    ...rest,
    id: docId,
    projectId,
  }));

  const firstPbix = pbixRaw[0];
  const pbixReport: PbixReport | null = firstPbix
    ? {
        id: firstPbix.docId,
        projectId,
        projectCode: project.projectCode,
        projectTitle: project.title,
        fileName: String(firstPbix.fileName ?? ''),
        fileSizeBytes: Number(firstPbix.fileSizeBytes ?? 0),
        uploadedAt: String(firstPbix.uploadedAt ?? ''),
        embedMode: firstPbix.embedMode === 'powerbi_service' ? 'powerbi_service' : 'native_bi',
        workspaceId: String(firstPbix.workspaceId ?? ''),
        reportId: String(firstPbix.reportId ?? ''),
        datasetId: String(firstPbix.datasetId ?? ''),
        embedUrl: String(firstPbix.embedUrl ?? ''),
        pages: Array.isArray(firstPbix.pages) ? firstPbix.pages : [],
        tables: Array.isArray(firstPbix.tables) ? firstPbix.tables.map(String) : [],
        notes: String(firstPbix.notes ?? ''),
      }
    : null;

  return {
    project,
    phases,
    tasks,
    experts,
    assignments,
    hrEntries,
    hrControls,
    quotes,
    pbixReport,
  };
}

interface BatchWriteOp {
  type: 'set' | 'delete';
  ref: ReturnType<typeof doc>;
  data?: Record<string, unknown>;
}

async function commitOperationsInChunks(ops: BatchWriteOp[], pathForErrors: string): Promise<void> {
  const CHUNK_SIZE = 420;
  for (let i = 0; i < ops.length; i += CHUNK_SIZE) {
    const slice = ops.slice(i, i + CHUNK_SIZE);
    const batch = writeBatch(db);
    for (const op of slice) {
      if (op.type === 'set' && op.data) {
        batch.set(op.ref, op.data);
      } else if (op.type === 'delete') {
        batch.delete(op.ref);
      }
    }
    try {
      await batch.commit();
    } catch (err) {
      handleFirestoreError(err, OperationType.WRITE, pathForErrors);
    }
  }
}

export async function saveProjectBundleFirestore(
  payload: ProjectInputPayload,
  options?: { existingProjectId?: string; overwrite?: boolean }
): Promise<ProjectBundle> {
  const uid = requireVerifiedUid();
  const p = payload.project;

  const projectCode = str(p.projectCode, 64);
  const title = str(p.title, 400);
  const client = str(p.client, 200);
  const projectManager = str(p.projectManager, 200);
  const startDate = str(p.startDate, 32);
  const endDate = str(p.endDate, 32);

  if (!projectCode || !title || !client || !projectManager) {
    throw new Error('Les champs Project ID, Intitulé, Client et Chef de projet sont obligatoires.');
  }
  if (!startDate || !endDate) {
    throw new Error('Les dates de début et de fin sont obligatoires.');
  }

  let targetProjectId = options?.existingProjectId || toSafeProjectDocId(projectCode);

  // Check for projectCode conflicts across workspace
  let workspaceProjects: Project[] = [];
  try {
    workspaceProjects = await listWorkspaceProjects();
  } catch (err) {
    // listWorkspaceProjects already calls handleFirestoreError
    throw err;
  }

  const sameCodeProject = workspaceProjects.find(
    (proj) => proj.projectCode.toLowerCase() === projectCode.toLowerCase()
  );

  if (options?.existingProjectId) {
    if (sameCodeProject && sameCodeProject.id !== options.existingProjectId) {
      throw new Error(`Un autre projet utilise déjà l'identifiant "${projectCode}".`);
    }
    targetProjectId = options.existingProjectId;
  } else if (sameCodeProject) {
    if (!options?.overwrite) {
      throw new Error(
        `Le projet ${projectCode} existe déjà. Activez l'option de mise à jour pour écraser ses données.`
      );
    }
    targetProjectId = sameCodeProject.id;
  }

  const projectRef = doc(db, 'projects', targetProjectId);
  const projectPath = `projects/${targetProjectId}`;

  let existingSnap;
  try {
    existingSnap = await getDoc(projectRef);
  } catch (err) {
    handleFirestoreError(err, OperationType.GET, projectPath);
  }

  const isUpdate = existingSnap.exists();
  const existingData = existingSnap.data();
  const existingOwnerId = isUpdate && typeof existingData?.ownerId === 'string' ? existingData.ownerId : uid;
  const existingCreatedAt = isUpdate && existingData?.createdAt ? existingData.createdAt : serverTimestamp();

  const sanitizedPhases = (payload.phases || []).slice(0, 200).map((ph, idx) => ({
    orderIndex: idx,
    code: str(ph.code, 64, `Phase ${idx + 1}`),
    title: str(ph.title, 400),
    startDate: str(ph.startDate, 32),
    endDate: str(ph.endDate, 32),
    durationDays: nonNeg(ph.durationDays),
    progress: clamp(nonNeg(ph.progress), 0, 100),
    delayDays: nonNeg(ph.delayDays),
    ...(typeof ph.grossPenaltyPct === 'number' && Number.isFinite(ph.grossPenaltyPct)
      ? { grossPenaltyPct: clamp(nonNeg(ph.grossPenaltyPct), 0, 100) }
      : {}),
    ...(ph.penaltyCapExceeded ? { penaltyCapExceeded: str(ph.penaltyCapExceeded, 64) } : {}),
    ...(typeof ph.penaltyAmount === 'number' && Number.isFinite(ph.penaltyAmount)
      ? { penaltyAmount: nonNeg(ph.penaltyAmount) }
      : {}),
    ...(typeof ph.contractAmountHt === 'number' && Number.isFinite(ph.contractAmountHt)
      ? { contractAmountHt: nonNeg(ph.contractAmountHt) }
      : {}),
    ...(ph.deliverable ? { deliverable: str(ph.deliverable, 400) } : {}),
    ...(ph.serviceOrderDate ? { serviceOrderDate: str(ph.serviceOrderDate, 32) } : {}),
    ...(ph.deliveryDate ? { deliveryDate: str(ph.deliveryDate, 32) } : {}),
    ...(ph.contractualDeliveryDate ? { contractualDeliveryDate: str(ph.contractualDeliveryDate, 32) } : {}),
    ...(ph.phaseProgressText ? { phaseProgressText: str(ph.phaseProgressText, 400) } : {}),
    ...(ph.deliveryStatus ? { deliveryStatus: str(ph.deliveryStatus, 120) } : {}),
    status: coerceTaskStatus(ph.status),
  }));

  const sanitizedTasks = (payload.tasks || []).slice(0, 400).map((t, idx) => ({
    orderIndex: idx,
    phaseCode: str(t.phaseCode, 64),
    code: str(t.code, 64, `T${idx + 1}`),
    description: str(t.description, 400),
    activityType: coerceActivityType(t.activityType),
    owner: str(t.owner, 200),
    startDate: str(t.startDate, 32),
    endDate: str(t.endDate, 32),
    durationDays: nonNeg(t.durationDays),
    dependencies: str(t.dependencies, 200),
    deliverables: str(t.deliverables, 400),
    ...(t.trackingRule ? { trackingRule: str(t.trackingRule, 400) } : {}),
    status: coerceTaskStatus(t.status),
    progress: clamp(nonNeg(t.progress), 0, 100),
  }));

  const sanitizedExperts = (payload.experts || []).slice(0, 150).map((ex, idx) => ({
    orderIndex: idx,
    name: str(ex.name, 200, `Expert ${idx + 1}`),
    role: str(ex.role, 200),
    positionCode: str(ex.positionCode, 64),
    dailyRate: nonNeg(ex.dailyRate),
    monthlyRate: nonNeg(ex.monthlyRate),
    plannedDays: nonNeg(ex.plannedDays),
    actualDays: nonNeg(ex.actualDays),
    expertMonths: nonNeg(ex.expertMonths),
  }));

  const sanitizedAssignments = (payload.assignments || []).slice(0, 400).map((a, idx) => ({
    orderIndex: idx,
    expertName: str(a.expertName, 200),
    positionCode: str(a.positionCode, 200),
    phaseCode: str(a.phaseCode, 64),
    taskCode: str(a.taskCode, 64),
    taskLabel: str(a.taskLabel, 400),
    activityType: coerceActivityType(a.activityType),
    status: coerceTaskStatus(a.status),
    interventionDays: nonNeg(a.interventionDays),
    workloadPct: clamp(nonNeg(a.workloadPct), 0, 100),
  }));

  const sanitizedHrEntries = (payload.hrEntries || []).slice(0, 300).map((h, idx) => ({
    orderIndex: idx,
    expertName: str(h.expertName, 200),
    role: str(h.role, 200),
    month: str(h.month, 32),
    taskCode: str(h.taskCode, 64),
    taskTitle: str(h.taskTitle, 400),
    expertMonths: nonNeg(h.expertMonths),
    monthlyRate: nonNeg(h.monthlyRate),
    ...(h.rateUnit === 'day' || h.rateUnit === 'month' ? { rateUnit: h.rateUnit } : {}),
    remunerationHt: nonNeg(h.remunerationHt),
    budgetHt: nonNeg(h.budgetHt),
    plannedHours: nonNeg(h.plannedHours),
    actualHours: nonNeg(h.actualHours),
    cost: nonNeg(h.cost),
  }));

  const sanitizedHrControls = (payload.hrControls || []).slice(0, 150).map((c, idx) => ({
    orderIndex: idx,
    period: str(c.period, 64),
    expertName: str(c.expertName, 200),
    role: str(c.role, 200),
    budgetedDays: nonNeg(c.budgetedDays),
    consumedDays: nonNeg(c.consumedDays),
    remainingDays: Number.isFinite(Number(c.remainingDays)) ? Number(c.remainingDays) : 0,
    variancePct: Number.isFinite(Number(c.variancePct)) ? Number(c.variancePct) : 0,
    alertLevel: coerceAlertLevel(c.alertLevel),
  }));

  const sanitizedQuotes = (payload.quotes || []).slice(0, 200).map((q, idx) => ({
    orderIndex: idx,
    laboratory: str(q.laboratory, 200, `Laboratoire ${idx + 1}`),
    amountHt: nonNeg(q.amountHt),
    validUntilDate: str(q.validUntilDate, 32),
    validityDays: Number.isFinite(Number(q.validityDays)) ? Math.round(Number(q.validityDays)) : 0,
    status: /expir/i.test(String(q.status || '')) ? 'Expirée' : 'Valide',
  }));

  const expertNamesSet = new Set<string>();
  for (const ex of sanitizedExperts) {
    if (ex.name) expertNamesSet.add(ex.name);
  }
  const expertNames = Array.from(expertNamesSet)
    .slice(0, 50)
    .map((n) => str(n, 200))
    .filter(Boolean);

  const parsedYear = Number(p.year) || Number(startDate.slice(0, 4)) || 2026;
  const safeYear = clamp(Math.round(parsedYear), 1990, 2100);
  const safeDurationDays = nonNeg(p.contractDurationDays);
  const safeDurationMonths = nonNeg(p.durationMonths) || Math.max(1, Math.round((safeDurationDays || 365) / 30));
  const safeStatus = coerceProjectStatus(p.status);

  const projectDocData: Record<string, unknown> = {
    projectCode,
    title,
    client,
    projectManager,
    year: safeYear,
    signatureDate: str(p.signatureDate || startDate, 32),
    startDate,
    endDate,
    contractDurationDays: safeDurationDays,
    durationMonths: safeDurationMonths,
    contractAmount: nonNeg(p.contractAmount),
    billedAmount: nonNeg(p.billedAmount),
    progress: clamp(nonNeg(p.progress), 0, 100),
    status: safeStatus,
    sector: str(p.sector, 200, 'Environnement & Ingénierie'),
    currency: str(p.currency, 16, 'TND'),
    currentPhaseNumber: nonNeg(p.currentPhaseNumber),
    currentPhaseStatus: str(p.currentPhaseStatus, 200, safeStatus),
    ...(p.phaseProgressText ? { phaseProgressText: str(p.phaseProgressText, 400) } : {}),
    ...(p.lastDeliveryDate ? { lastDeliveryDate: str(p.lastDeliveryDate, 32) } : {}),
    penaltyAmount: nonNeg(p.penaltyAmount),
    sourceType: p.sourceType === 'excel' || p.sourceType === 'seed' || p.sourceType === 'manual' ? p.sourceType : 'manual',
    phasesCount: sanitizedPhases.length,
    expertNames,
    visibility: 'workspace',
    ownerId: existingOwnerId,
    createdAt: existingCreatedAt,
    updatedAt: serverTimestamp(),
  };

  // If updating, list existing child IDs to remove stale documents
  const staleDeletes: BatchWriteOp[] = [];
  const subCollections: Array<{ name: string; items: Record<string, unknown>[] }> = [
    { name: 'phases', items: sanitizedPhases },
    { name: 'tasks', items: sanitizedTasks },
    { name: 'experts', items: sanitizedExperts },
    { name: 'assignments', items: sanitizedAssignments },
    { name: 'hrEntries', items: sanitizedHrEntries },
    { name: 'hrControls', items: sanitizedHrControls },
    { name: 'quotes', items: sanitizedQuotes },
  ];

  if (isUpdate) {
    for (const sub of subCollections) {
      const subPath = `projects/${targetProjectId}/${sub.name}`;
      try {
        const snap = await getDocs(query(collection(db, 'projects', targetProjectId, sub.name), limit(500)));
        const keepIds = new Set(sub.items.map((_, idx) => `item_${idx}`));
        for (const d of snap.docs) {
          if (!keepIds.has(d.id)) {
            staleDeletes.push({ type: 'delete', ref: doc(db, 'projects', targetProjectId, sub.name, d.id) });
          }
        }
      } catch (err) {
        handleFirestoreError(err, OperationType.LIST, subPath);
      }
    }
  }

  const allOps: BatchWriteOp[] = [{ type: 'set', ref: projectRef, data: projectDocData }, ...staleDeletes];
  for (const sub of subCollections) {
    for (let idx = 0; idx < sub.items.length; idx++) {
      allOps.push({
        type: 'set',
        ref: doc(db, 'projects', targetProjectId, sub.name, `item_${idx}`),
        data: sub.items[idx],
      });
    }
  }

  await commitOperationsInChunks(allOps, projectPath);
  return getProjectBundleFirestore(targetProjectId);
}

export async function deleteProjectFirestore(projectId: string): Promise<void> {
  requireVerifiedUid();
  if (!/^[a-zA-Z0-9_-]{1,128}$/.test(projectId)) {
    throw new Error('Identifiant de projet invalide.');
  }

  const subNames = ['phases', 'tasks', 'experts', 'assignments', 'hrEntries', 'hrControls', 'quotes', 'pbixReports'];
  const ops: BatchWriteOp[] = [];

  for (const sub of subNames) {
    const subPath = `projects/${projectId}/${sub}`;
    try {
      const snap = await getDocs(query(collection(db, 'projects', projectId, sub), limit(500)));
      for (const d of snap.docs) {
        ops.push({ type: 'delete', ref: doc(db, 'projects', projectId, sub, d.id) });
      }
    } catch (err) {
      handleFirestoreError(err, OperationType.LIST, subPath);
    }
  }

  ops.push({ type: 'delete', ref: doc(db, 'projects', projectId) });
  await commitOperationsInChunks(ops, `projects/${projectId}`);
}

export async function upsertPbixReportFirestore(
  projectId: string,
  input: {
    fileName: string;
    fileSizeBytes: number;
    embedMode: 'native_bi' | 'powerbi_service';
    workspaceId?: string;
    reportId?: string;
    datasetId?: string;
    embedUrl?: string;
    pages?: PbixPageMeta[];
    tables?: string[];
    notes?: string;
  }
): Promise<PbixReport> {
  requireVerifiedUid();
  const reportPath = `projects/${projectId}/pbixReports/default`;

  const sanitizedPages: PbixPageMeta[] = (input.pages || []).slice(0, 30).map((pg, idx) => ({
    name: str(pg.name, 120, `Page_${idx + 1}`),
    displayName: str(pg.displayName, 120, `Page ${idx + 1}`),
    ordinal: nonNeg(pg.ordinal),
    visualCount: nonNeg(pg.visualCount),
    visuals: Array.isArray(pg.visuals)
      ? pg.visuals.slice(0, 40).map((v) => ({
          title: str(v.title, 120, 'Visual'),
          visualType: str(v.visualType, 64, 'visual'),
        }))
      : [],
  }));

  const sanitizedTables: string[] = (
    input.tables && input.tables.length > 0
      ? input.tables
      : ['Projet', 'Pénalités', 'Phases', 'Planning', 'Experts', 'Affectations', 'RH', 'Contrôle RH', 'Devis']
  )
    .slice(0, 50)
    .map((t) => str(t, 120))
    .filter(Boolean);

  const embedMode: 'native_bi' | 'powerbi_service' =
    input.embedMode === 'powerbi_service' ? 'powerbi_service' : 'native_bi';

  const reportDoc = {
    fileName: str(input.fileName, 255, `Dashboard_${projectId}.pbix`),
    fileSizeBytes: nonNeg(input.fileSizeBytes),
    uploadedAt: new Date().toISOString().slice(0, 64),
    embedMode,
    workspaceId: str(input.workspaceId, 128),
    reportId: str(input.reportId, 128),
    datasetId: str(input.datasetId, 128),
    embedUrl: str(input.embedUrl, 500),
    pages: sanitizedPages,
    tables: sanitizedTables,
    notes: str(input.notes, 1000),
  };

  try {
    await setDoc(doc(db, 'projects', projectId, 'pbixReports', 'default'), reportDoc);
  } catch (err) {
    handleFirestoreError(err, OperationType.WRITE, reportPath);
  }

  return {
    id: 'default',
    projectId,
    ...reportDoc,
  };
}

export async function listAllPbixReportsFirestore(): Promise<PbixReport[]> {
  const projects = await listWorkspaceProjects();
  const reports: PbixReport[] = [];

  await Promise.all(
    projects.map(async (proj) => {
      const subPath = `projects/${proj.id}/pbixReports`;
      try {
        const snap = await getDocs(query(collection(db, 'projects', proj.id, 'pbixReports'), limit(5)));
        for (const d of snap.docs) {
          const data = d.data();
          reports.push({
            id: d.id,
            projectId: proj.id,
            projectCode: proj.projectCode,
            projectTitle: proj.title,
            fileName: String(data.fileName ?? ''),
            fileSizeBytes: Number(data.fileSizeBytes ?? 0),
            uploadedAt: String(data.uploadedAt ?? ''),
            embedMode: data.embedMode === 'powerbi_service' ? 'powerbi_service' : 'native_bi',
            workspaceId: String(data.workspaceId ?? ''),
            reportId: String(data.reportId ?? ''),
            datasetId: String(data.datasetId ?? ''),
            embedUrl: String(data.embedUrl ?? ''),
            pages: Array.isArray(data.pages) ? data.pages : [],
            tables: Array.isArray(data.tables) ? data.tables.map(String) : [],
            notes: String(data.notes ?? ''),
          });
        }
      } catch (err) {
        handleFirestoreError(err, OperationType.LIST, subPath);
      }
    })
  );

  return reports;
}

export async function getPowerBiSettingsFirestore(): Promise<{
  defaultWorkspaceId: string;
  defaultCapacityType: string;
}> {
  requireVerifiedUid();
  const path = 'settings/powerbi';
  try {
    const snap = await getDoc(doc(db, 'settings', 'powerbi'));
    if (!snap.exists()) {
      return {
        defaultWorkspaceId: '',
        defaultCapacityType: 'Prototype Natif (sans licence Embedded)',
      };
    }
    const data = snap.data();
    return {
      defaultWorkspaceId: typeof data.defaultWorkspaceId === 'string' ? data.defaultWorkspaceId : '',
      defaultCapacityType:
        typeof data.defaultCapacityType === 'string'
          ? data.defaultCapacityType
          : 'Prototype Natif (sans licence Embedded)',
    };
  } catch (err) {
    handleFirestoreError(err, OperationType.GET, path);
  }
}

export async function savePowerBiSettingsFirestore(
  defaultWorkspaceId: string,
  defaultCapacityType: string
): Promise<void> {
  const uid = requireVerifiedUid();
  const path = 'settings/powerbi';
  try {
    await setDoc(doc(db, 'settings', 'powerbi'), {
      defaultWorkspaceId: str(defaultWorkspaceId, 128),
      defaultCapacityType: str(defaultCapacityType, 128, 'Prototype Natif (sans licence Embedded)'),
      updatedBy: uid,
      updatedAt: serverTimestamp(),
    });
  } catch (err) {
    handleFirestoreError(err, OperationType.WRITE, path);
  }
}
