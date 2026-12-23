export type ProjectStatus = 'En cours' | 'Non démarré' | 'Achevé' | 'En retard';

export type TaskStatus = 'À faire' | 'Non démarré' | 'En attente d\'OS' | 'En cours' | 'Terminé' | 'En retard' | 'Bloqué';

export type ActivityType = 'Phase' | 'Tâche' | 'Jalon' | 'Validation' | 'Livrable';

export interface Project {
  id: string;
  projectCode: string;
  title: string;
  client: string;
  projectManager: string;
  year: number;
  signatureDate: string;
  startDate: string;
  endDate: string;
  contractDurationDays: number;
  durationMonths: number;
  contractAmount: number;
  billedAmount: number;
  progress: number;
  status: ProjectStatus;
  sector: string;
  currency: string;
  currentPhaseNumber: number;
  currentPhaseStatus: string;
  phaseProgressText?: string;
  lastDeliveryDate?: string;
  penaltyAmount?: number;
  sourceType: 'seed' | 'excel' | 'manual';
  phasesCount?: number;
  expertNames?: string[];
  ownerId?: string;
  createdAt: string;
  updatedAt: string;
}

export interface Phase {
  id?: string;
  projectId?: string;
  code: string;
  title: string;
  startDate: string;
  endDate: string;
  durationDays: number;
  progress: number;
  delayDays: number;
  grossPenaltyPct?: number;
  penaltyCapExceeded?: string;
  penaltyAmount?: number;
  contractAmountHt?: number;
  deliverable?: string;
  serviceOrderDate?: string;
  deliveryDate?: string;
  contractualDeliveryDate?: string;
  phaseProgressText?: string;
  deliveryStatus?: string;
  status: TaskStatus;
}

export interface Task {
  id?: string;
  projectId?: string;
  phaseCode: string;
  code: string;
  description: string;
  activityType: ActivityType;
  owner: string;
  startDate: string;
  endDate: string;
  durationDays: number;
  dependencies: string;
  deliverables: string;
  trackingRule?: string;
  status: TaskStatus;
  progress: number;
}

export interface Expert {
  id?: string;
  projectId?: string;
  name: string;
  role: string;
  positionCode: string;
  dailyRate: number;
  monthlyRate: number;
  plannedDays: number;
  actualDays: number;
  expertMonths: number;
}

export interface Assignment {
  id?: string;
  projectId?: string;
  expertName: string;
  positionCode: string;
  phaseCode: string;
  taskCode: string;
  taskLabel: string;
  activityType: ActivityType;
  status: TaskStatus;
  interventionDays: number;
  workloadPct: number;
}

export interface HrEntry {
  id?: string;
  projectId?: string;
  expertName: string;
  role: string;
  month: string;
  taskCode: string;
  taskTitle: string;
  expertMonths: number;
  monthlyRate: number;
  rateUnit?: 'month' | 'day';
  remunerationHt: number;
  budgetHt: number;
  plannedHours: number;
  actualHours: number;
  cost: number;
}

export interface HrControl {
  id?: string;
  projectId?: string;
  period: string;
  expertName: string;
  role: string;
  budgetedDays: number;
  consumedDays: number;
  remainingDays: number;
  variancePct: number;
  alertLevel: 'Normal' | 'Vigilance' | 'Dépassement';
}

export interface Quote {
  id?: string;
  projectId?: string;
  laboratory: string;
  amountHt: number;
  validUntilDate: string;
  validityDays?: number;
  status?: string;
}

export interface PbixVisualMeta {
  title: string;
  visualType: string;
}

export interface PbixPageMeta {
  name: string;
  displayName: string;
  ordinal: number;
  visualCount: number;
  visuals: PbixVisualMeta[];
}

export interface PbixReport {
  id: string;
  projectId: string;
  projectCode?: string;
  projectTitle?: string;
  fileName: string;
  fileSizeBytes: number;
  uploadedAt: string;
  embedMode: 'native_bi' | 'powerbi_service';
  workspaceId: string;
  reportId: string;
  datasetId: string;
  embedUrl: string;
  pages: PbixPageMeta[];
  tables: string[];
  notes: string;
}

export interface ProjectBundle {
  project: Project;
  phases: Phase[];
  tasks: Task[];
  experts: Expert[];
  assignments: Assignment[];
  hrEntries: HrEntry[];
  hrControls: HrControl[];
  quotes?: Quote[];
  pbixReport: PbixReport | null;
}

export interface ProjectInputPayload {
  project: Omit<Project, 'id' | 'createdAt' | 'updatedAt'>;
  phases: Phase[];
  tasks: Task[];
  experts: Expert[];
  assignments: Assignment[];
  hrEntries: HrEntry[];
  hrControls: HrControl[];
  quotes?: Quote[];
}

export interface PortfolioSummary {
  totalProjects: number;
  totalClients: number;
  inProgressCount: number;
  notStartedCount: number;
  completedCount: number;
  delayedCount: number;
  totalContractAmount: number;
  totalBilledAmount: number;
  totalRemainingAmount: number;
  remainingRatePct: number;
  billingRatePct: number;
  averageProgress: number;
  byClient: Array<{
    client: string;
    count: number;
    contractAmount: number;
    billedAmount: number;
    avgProgress: number;
  }>;
  byStatus: Array<{
    status: ProjectStatus;
    count: number;
    percentage: number;
  }>;
  scheduleHealth: Array<{
    projectCode: string;
    title: string;
    client: string;
    startDate: string;
    endDate: string;
    progress: number;
    timeElapsedPct: number;
    status: ProjectStatus;
    variancePct: number;
  }>;
  financialSummary: Array<{
    projectCode: string;
    title: string;
    client: string;
    contractAmount: number;
    billedAmount: number;
    remainingAmount: number;
    billingPct: number;
  }>;
}

export interface ProjectOverviewMeta {
  projectId: string;
  projectCode: string;
  phasesCount: number;
  experts: string[];
}

export interface AuthUser {
  id: string;
  uid: string;
  username: string;
  fullName: string;
  role: string;
  email: string;
}

export interface PowerBiConfigStatus {
  azureConfigured: boolean;
  tenantIdSet: boolean;
  clientIdSet: boolean;
  clientSecretSet: boolean;
  defaultWorkspaceId: string;
  supportedModes: string[];
}
