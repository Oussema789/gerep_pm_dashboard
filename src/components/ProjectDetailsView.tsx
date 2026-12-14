import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  ArrowLeft,
  Check,
  FileSpreadsheet,
  FolderPlus,
  Link2,
  Pencil,
  Trash2,
  Upload,
} from 'lucide-react';
import type { Project, ProjectBundle } from '../types/project.ts';
import {
  exportProjectExcel,
  fetchProjectBundle,
  uploadPbixFile,
} from '../services/api.ts';
import { formatUiError } from '../services/firestoreErrors.ts';
import {
  formatCompactK,
  formatCurrency,
  formatDateFr,
} from '../utils/formatters.ts';
import { GerepLogo } from './GerepLogo.tsx';
import { DeleteProjectModal } from './DeleteProjectModal.tsx';

interface ProjectDetailsViewProps {
  projects: Project[];
  selectedProjectId: string | null;
  onSelectProject: (projectId: string) => void;
  onBackToOverview: () => void;
  onEditProject: (projectId: string) => void;
  onDeleteProject: (projectId: string) => Promise<void>;
  onAddNewProject: () => void;
  onOpenExcelModal: () => void;
  onProjectUpdated: () => Promise<void>;
}

type ProjectDashboardPage = 'sommaire' | 'gantt' | 'arborescence' | 'rh';

const CHART_COLORS = ['#004890', '#6BB832', '#0A5C2B', '#0EA5E9', '#EA580C'];

const normalizePhaseToken = (val: string): string =>
  val
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    .replace(/\s+/g, ' ')
    .trim();

const extractShortPhaseToken = (val: string): string => {
  const head = normalizePhaseToken(val).split(/[:\-–—]/)[0]?.trim() || '';
  const stripped = head.replace(/^phase\s*/i, '').trim();
  return stripped || head;
};

const extractTaskPhaseCandidates = (taskCode: string): string[] => {
  const norm = normalizePhaseToken(taskCode).replace(/^phase\s*/i, '').trim();
  if (!norm) return [];
  const candidates = new Set<string>();
  const delimited = norm.match(/^([a-z0-9]+)(?:[.\-\s_:]|$)/);
  if (delimited?.[1]) candidates.add(delimited[1]);
  const alphaNum = norm.match(/^([a-z]+)\d+/);
  if (alphaNum?.[1]) candidates.add(alphaNum[1]);
  const phNum = norm.match(/^ph?(\d+)(?:[.\-\s_:]|$)/);
  if (phNum?.[1]) candidates.add(phNum[1]);
  return Array.from(candidates);
};

export const ProjectDetailsView: React.FC<ProjectDetailsViewProps> = ({
  projects,
  selectedProjectId,
  onSelectProject,
  onBackToOverview,
  onEditProject,
  onDeleteProject,
  onAddNewProject,
  onOpenExcelModal,
  onProjectUpdated,
}) => {
  const [bundle, setBundle] = useState<ProjectBundle | null>(null);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [page, setPage] = useState<ProjectDashboardPage>('sommaire');

  // Gantt slicers
  const [ganttPhase, setGanttPhase] = useState('ALL');
  const [ganttType, setGanttType] = useState('ALL');

  // Arborescence slicers & active tree path
  const [treePhase, setTreePhase] = useState('ALL');
  const [treeType, setTreeType] = useState('ALL');
  const [treeTask, setTreeTask] = useState('ALL');
  const [treeStatus, setTreeStatus] = useState('ALL');
  const [selectedTreeExpert, setSelectedTreeExpert] = useState<string | null>(null);
  const [selectedTreePhase, setSelectedTreePhase] = useState<string | null>(null);

  // RH slicers
  const [rhExpert, setRhExpert] = useState('ALL');
  const [rhTask, setRhTask] = useState('ALL');

  // Optional PBIX upload & share link feedback
  const pbixInputRef = useRef<HTMLInputElement>(null);
  const [uploadingPbix, setUploadingPbix] = useState(false);
  const [notice, setNotice] = useState<string | null>(null);
  const [copiedLink, setCopiedLink] = useState(false);
  const [deleteModalOpen, setDeleteModalOpen] = useState(false);

  const activeId = selectedProjectId ?? projects[0]?.id ?? null;

  const loadBundle = async (id: string) => {
    setLoading(true);
    setError(null);
    try {
      const data = await fetchProjectBundle(id);
      setBundle(data);
      setSelectedTreeExpert(data.assignments[0]?.expertName ?? data.experts[0]?.name ?? null);
      setSelectedTreePhase(data.assignments[0]?.phaseCode ?? data.phases[0]?.code ?? null);
    } catch (err) {
      setError(formatUiError(err, 'Erreur lors du chargement du projet.'));
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    if (activeId) {
      setPage('sommaire');
      setGanttPhase('ALL');
      setGanttType('ALL');
      setTreePhase('ALL');
      setTreeType('ALL');
      setTreeTask('ALL');
      setTreeStatus('ALL');
      setRhExpert('ALL');
      setRhTask('ALL');
      setNotice(null);
      setCopiedLink(false);
      void loadBundle(activeId);
    }
  }, [activeId]);

  const handleCopyShareLink = async () => {
    if (!bundle) return;
    const url = new URL(window.location.href);
    url.searchParams.set('project', bundle.project.id);
    try {
      await navigator.clipboard.writeText(url.toString());
      setCopiedLink(true);
      setNotice('Lien du projet copié. Toute personne connectée ouvrant ce lien accédera directement à ce projet.');
      window.setTimeout(() => setCopiedLink(false), 3000);
    } catch {
      setNotice(`Lien du projet : ${url.toString()}`);
    }
  };

  const handlePbixUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file || !bundle) return;
    setUploadingPbix(true);
    setNotice(null);
    setError(null);
    try {
      await uploadPbixFile(bundle.project.id, file);
      await loadBundle(bundle.project.id);
      await onProjectUpdated();
      setNotice(`Fichier Power BI "${file.name}" associé au projet.`);
    } catch (err) {
      setError(formatUiError(err, "Échec de l'import .pbix."));
    } finally {
      setUploadingPbix(false);
      if (pbixInputRef.current) pbixInputRef.current.value = '';
    }
  };

  // Gantt calculations
  const ganttTimeline = useMemo(() => {
    if (!bundle) return { minMs: Date.now(), maxMs: Date.now() + 86400000, years: [2026] };
    const dates: number[] = [];
    for (const ph of bundle.phases) {
      if (ph.startDate) dates.push(Date.parse(ph.startDate));
      if (ph.endDate) dates.push(Date.parse(ph.endDate));
    }
    for (const t of bundle.tasks) {
      if (t.startDate) dates.push(Date.parse(t.startDate));
      if (t.endDate) dates.push(Date.parse(t.endDate));
    }
    if (bundle.project.startDate) dates.push(Date.parse(bundle.project.startDate));
    if (bundle.project.endDate) dates.push(Date.parse(bundle.project.endDate));

    const validDates = dates.filter((d) => Number.isFinite(d));
    const minDate = validDates.length ? new Date(Math.min(...validDates)) : new Date('2026-01-01');
    const maxDate = validDates.length ? new Date(Math.max(...validDates)) : new Date('2027-12-31');

    const startYear = minDate.getUTCFullYear();
    const endYear = Math.max(startYear + 1, maxDate.getUTCFullYear());
    const minMs = Date.UTC(startYear, 0, 1);
    const maxMs = Date.UTC(endYear + 1, 0, 1);

    const years: number[] = [];
    for (let y = startYear; y <= endYear; y++) years.push(y);

    return { minMs, maxMs, years };
  }, [bundle]);

  const knownPhaseShortTokens = useMemo(
    () => new Set((bundle?.phases || []).map((ph) => extractShortPhaseToken(ph.code)).filter(Boolean)),
    [bundle]
  );

  const allTasksDefaultedToFirstPhase = useMemo(() => {
    if (!bundle || bundle.phases.length <= 1 || bundle.tasks.length === 0) return false;
    const firstNorm = normalizePhaseToken(bundle.phases[0].code);
    const firstShort = extractShortPhaseToken(bundle.phases[0].code);
    const allSame = bundle.tasks.every((t) => {
      const n = normalizePhaseToken(t.phaseCode || '');
      return !n || n === firstNorm;
    });
    if (!allSame) return false;
    return bundle.tasks.some((t) =>
      extractTaskPhaseCandidates(t.code).some((c) => c !== firstShort && knownPhaseShortTokens.has(c))
    );
  }, [bundle, knownPhaseShortTokens]);

  const allAssignmentsDefaultedToFirstPhase = useMemo(() => {
    if (!bundle || bundle.phases.length <= 1 || bundle.assignments.length === 0) return false;
    const firstNorm = normalizePhaseToken(bundle.phases[0].code);
    const firstShort = extractShortPhaseToken(bundle.phases[0].code);
    const allSame = bundle.assignments.every((a) => {
      const n = normalizePhaseToken(a.phaseCode || '');
      return !n || n === firstNorm;
    });
    if (!allSame) return false;
    return bundle.assignments.some((a) =>
      extractTaskPhaseCandidates(a.taskCode).some((c) => c !== firstShort && knownPhaseShortTokens.has(c))
    );
  }, [bundle, knownPhaseShortTokens]);

  const matchesPhaseSelection = (
    itemPhaseCode: string,
    itemTaskCode: string,
    selectedPhaseCode: string,
    forceCodeInference = false
  ): boolean => {
    if (selectedPhaseCode === 'ALL') return true;
    const selectedNorm = normalizePhaseToken(selectedPhaseCode);
    const selectedShort = extractShortPhaseToken(selectedPhaseCode);
    const selectedPhaseObj = bundle?.phases.find((ph) => normalizePhaseToken(ph.code) === selectedNorm);

    const taskCandidates = extractTaskPhaseCandidates(itemTaskCode);
    const matchedKnownToken = taskCandidates.find((c) => knownPhaseShortTokens.has(c));

    if (forceCodeInference && matchedKnownToken && selectedShort) {
      return matchedKnownToken === selectedShort;
    }

    const itemNorm = normalizePhaseToken(itemPhaseCode || '');
    const itemShort = extractShortPhaseToken(itemPhaseCode || '');

    if (itemNorm) {
      if (itemNorm === selectedNorm) return true;
      if (selectedPhaseObj) {
        const titleNorm = normalizePhaseToken(selectedPhaseObj.title || '');
        if (titleNorm && (itemNorm === titleNorm || itemNorm === `${selectedNorm} : ${titleNorm}`)) {
          return true;
        }
      }
      if (
        itemNorm.startsWith(`${selectedNorm} `) ||
        itemNorm.startsWith(`${selectedNorm}:`) ||
        itemNorm.startsWith(`${selectedNorm}-`) ||
        selectedNorm.startsWith(`${itemNorm} `) ||
        selectedNorm.startsWith(`${itemNorm}:`)
      ) {
        return true;
      }
      if (itemShort && selectedShort && itemShort === selectedShort) {
        return true;
      }
    }

    if (!itemNorm || !knownPhaseShortTokens.has(itemShort)) {
      if (selectedShort && taskCandidates.includes(selectedShort)) return true;
    }

    return false;
  };

  const phaseFilterOptions = useMemo(() => {
    if (!bundle) return [];
    if (bundle.phases.length > 0) {
      return bundle.phases.map((ph) => ({ value: ph.code, label: ph.code }));
    }
    const distinct = Array.from(
      new Set([
        ...bundle.tasks.map((t) => t.phaseCode).filter(Boolean),
        ...bundle.assignments.map((a) => a.phaseCode).filter(Boolean),
      ])
    );
    return distinct.map((code) => ({ value: code, label: code }));
  }, [bundle]);

  const ganttPhasesFiltered = useMemo(() => {
    if (!bundle) return [];
    return bundle.phases.filter(
      (ph) => ganttPhase === 'ALL' || normalizePhaseToken(ph.code) === normalizePhaseToken(ganttPhase)
    );
  }, [bundle, ganttPhase]);

  const ganttTasksFiltered = useMemo(() => {
    if (!bundle) return [];
    return bundle.tasks.filter((t) => {
      if (!matchesPhaseSelection(t.phaseCode, t.code, ganttPhase, allTasksDefaultedToFirstPhase)) return false;
      if (ganttType !== 'ALL' && t.activityType !== ganttType) return false;
      return true;
    });
  }, [bundle, ganttPhase, ganttType, allTasksDefaultedToFirstPhase, knownPhaseShortTokens]);

  // Arborescence (Decomposition Tree) calculations
  const treeFilteredAssignments = useMemo(() => {
    if (!bundle) return [];
    return bundle.assignments.filter((a) => {
      if (!matchesPhaseSelection(a.phaseCode, a.taskCode, treePhase, allAssignmentsDefaultedToFirstPhase)) return false;
      if (treeType !== 'ALL' && a.activityType !== treeType) return false;
      if (treeTask !== 'ALL' && a.taskCode !== treeTask) return false;
      if (treeStatus !== 'ALL' && a.status !== treeStatus) return false;
      return true;
    });
  }, [bundle, treePhase, treeType, treeTask, treeStatus, allAssignmentsDefaultedToFirstPhase, knownPhaseShortTokens]);

  const treeByExpert = useMemo(() => {
    const map = new Map<string, { expertName: string; position: string; count: number }>();
    for (const a of treeFilteredAssignments) {
      const cur = map.get(a.expertName) ?? { expertName: a.expertName, position: a.positionCode, count: 0 };
      cur.count += 1;
      map.set(a.expertName, cur);
    }
    return Array.from(map.values()).sort((a, b) => b.count - a.count);
  }, [treeFilteredAssignments]);

  const activeTreeExpert = useMemo(() => {
    if (selectedTreeExpert && treeByExpert.some((e) => e.expertName === selectedTreeExpert)) {
      return selectedTreeExpert;
    }
    return treeByExpert[0]?.expertName ?? null;
  }, [selectedTreeExpert, treeByExpert]);

  const treePhasesForExpert = useMemo(() => {
    if (!activeTreeExpert) return [];
    const map = new Map<string, number>();
    for (const a of treeFilteredAssignments) {
      if (a.expertName !== activeTreeExpert) continue;
      map.set(a.phaseCode, (map.get(a.phaseCode) ?? 0) + 1);
    }
    return Array.from(map.entries())
      .map(([phaseCode, count]) => ({ phaseCode, count }))
      .sort((a, b) => b.count - a.count);
  }, [treeFilteredAssignments, activeTreeExpert]);

  const activeTreePhase = useMemo(() => {
    if (selectedTreePhase && treePhasesForExpert.some((p) => p.phaseCode === selectedTreePhase)) {
      return selectedTreePhase;
    }
    return treePhasesForExpert[0]?.phaseCode ?? null;
  }, [selectedTreePhase, treePhasesForExpert]);

  const treeLabelsForPhase = useMemo(() => {
    if (!activeTreeExpert || !activeTreePhase) return [];
    return treeFilteredAssignments.filter(
      (a) => a.expertName === activeTreeExpert && a.phaseCode === activeTreePhase
    );
  }, [treeFilteredAssignments, activeTreeExpert, activeTreePhase]);

  // RH calculations
  const rhFiltered = useMemo(() => {
    if (!bundle) return [];
    return bundle.hrEntries.filter((h) => {
      if (rhExpert !== 'ALL' && h.expertName !== rhExpert) return false;
      if (rhTask !== 'ALL' && (h.taskCode || h.taskTitle) !== rhTask) return false;
      return true;
    });
  }, [bundle, rhExpert, rhTask]);

  const rhStats = useMemo(() => {
    const totalMonths = rhFiltered.reduce((acc, h) => acc + h.expertMonths, 0);
    const totalRemuneration = rhFiltered.reduce((acc, h) => acc + h.remunerationHt, 0);
    const totalBudget = rhFiltered.reduce((acc, h) => acc + h.budgetHt, 0);
    const avgRate = totalMonths > 0 ? Math.round(totalRemuneration / totalMonths) : 0;

    // By Expert
    const expMap = new Map<
      string,
      { expertName: string; role: string; months: number; remuneration: number; rateSum: number; count: number }
    >();
    for (const h of rhFiltered) {
      const cur = expMap.get(h.expertName) ?? {
        expertName: h.expertName,
        role: h.role,
        months: 0,
        remuneration: 0,
        rateSum: 0,
        count: 0,
      };
      cur.months += h.expertMonths;
      cur.remuneration += h.remunerationHt;
      cur.rateSum += h.monthlyRate;
      cur.count += 1;
      expMap.set(h.expertName, cur);
    }
    const byExpert = Array.from(expMap.values()).map((e) => ({
      ...e,
      avgRate: e.months > 0 ? Math.round(e.remuneration / e.months) : Math.round(e.rateSum / Math.max(e.count, 1)),
      sharePct: totalMonths > 0 ? Math.round((e.months / totalMonths) * 1000) / 10 : 0,
    }));

    // Task codes & Task summaries
    const taskCodes = Array.from(new Set(rhFiltered.map((h) => h.taskCode || 'T1'))).sort();
    const taskMap = new Map<
      string,
      { taskCode: string; taskTitle: string; months: number; remuneration: number; budget: number }
    >();
    for (const h of rhFiltered) {
      const key = h.taskCode || h.taskTitle || 'T1';
      const cur = taskMap.get(key) ?? {
        taskCode: key,
        taskTitle: h.taskTitle || key,
        months: 0,
        remuneration: 0,
        budget: 0,
      };
      cur.months += h.expertMonths;
      cur.remuneration += h.remunerationHt;
      cur.budget += h.budgetHt;
      taskMap.set(key, cur);
    }
    const byTask = Array.from(taskMap.values())
      .map((t) => ({
        ...t,
        sharePct: totalMonths > 0 ? Math.round((t.months / totalMonths) * 1000) / 10 : 0,
      }))
      .sort((a, b) => b.remuneration - a.remuneration);

    const uniqueExperts = Array.from(new Set(rhFiltered.map((h) => h.expertName)));

    // Matrix: expert -> taskCode -> months
    const matrix = uniqueExperts.map((exp) => {
      const cols: Record<string, number> = {};
      let rowTotal = 0;
      for (const tc of taskCodes) {
        const m = rhFiltered
          .filter((h) => h.expertName === exp && (h.taskCode || 'T1') === tc)
          .reduce((s, h) => s + h.expertMonths, 0);
        cols[tc] = Math.round(m * 10) / 10;
        rowTotal += m;
      }
      return { expertName: exp, cols, total: Math.round(rowTotal * 10) / 10 };
    });

    return {
      totalMonths: Math.round(totalMonths * 10) / 10,
      totalRemuneration,
      totalBudget,
      avgRate,
      byExpert,
      taskCodes,
      byTask,
      uniqueExperts,
      matrix,
    };
  }, [rhFiltered]);

  if (!activeId || projects.length === 0) {
    return (
      <div className="bg-white border border-slate-200 rounded-xl p-10 text-center max-w-xl mx-auto mt-6">
        <div className="flex justify-center">
          <GerepLogo />
        </div>
        <h2 className="font-display text-lg font-bold text-[#00346A] mt-5">Aucun projet disponible</h2>
        <p className="text-xs text-slate-600 mt-2">
          Importez un fichier Excel (.xlsx) pour afficher les 4 pages du tableau de bord détaillé d’un projet.
        </p>
        <div className="mt-6 flex flex-wrap items-center justify-center gap-3">
          <button
            type="button"
            onClick={onOpenExcelModal}
            className="inline-flex items-center gap-2 px-4 py-2 bg-[#0A5C2B] hover:bg-[#084A22] text-white text-xs font-semibold rounded-lg cursor-pointer"
          >
            <FileSpreadsheet className="w-4 h-4" />
            <span>Importer Excel (.xlsx)</span>
          </button>
          <button
            type="button"
            onClick={onAddNewProject}
            className="inline-flex items-center gap-2 px-4 py-2 bg-[#004890] hover:bg-[#00346A] text-white text-xs font-semibold rounded-lg cursor-pointer"
          >
            <FolderPlus className="w-4 h-4" />
            <span>Créer un projet</span>
          </button>
        </div>
      </div>
    );
  }

  if (loading && !bundle) {
    return (
      <div className="space-y-4">
        <div className="h-20 bg-white border border-slate-200 rounded-xl animate-pulse" />
        <div className="h-[480px] bg-white border border-slate-200 rounded-xl animate-pulse" />
      </div>
    );
  }

  if (!bundle) {
    return (
      <div className="bg-white border border-red-200 rounded-xl p-6 text-sm text-red-700">
        {error || 'Impossible de charger les données du projet.'}
      </div>
    );
  }

  const p = bundle.project;
  const remainingAmount = Math.max(p.contractAmount - p.billedAmount, 0);
  const remainingPct = p.contractAmount > 0 ? Math.round((remainingAmount / p.contractAmount) * 100) : 0;
  const delayedActivitiesCount = bundle.tasks.filter((t) => t.status === 'En retard').length;
  const milestoneCount = bundle.assignments.filter((a) => a.activityType === 'Jalon').length ||
    bundle.tasks.filter((t) => t.activityType === 'Jalon').length;
  const assignedTasksCount = new Set(bundle.assignments.map((a) => a.taskCode)).size || bundle.tasks.length;
  const phasesConcernedCount = bundle.phases.length;

  const calcBarStyle = (sDate: string, eDate: string) => {
    const startMs = Date.parse(sDate) || ganttTimeline.minMs;
    const endMs = Math.max(Date.parse(eDate) || startMs + 86400000, startMs + 86400000);
    const total = Math.max(ganttTimeline.maxMs - ganttTimeline.minMs, 1);
    const leftPct = Math.max(0, Math.min(98, ((startMs - ganttTimeline.minMs) / total) * 100));
    const widthPct = Math.max(1.2, Math.min(100 - leftPct, ((endMs - startMs) / total) * 100));
    return { left: `${leftPct}%`, width: `${widthPct}%` };
  };

  return (
    <div className="space-y-4">
      {/* Utility Toolbar (Back to Portfolio, Switch Project, Excel/PBIX Actions) */}
      <div className="flex flex-wrap items-center justify-between gap-3">
        <div className="flex flex-wrap items-center gap-2.5">
          <button
            type="button"
            onClick={onBackToOverview}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 rounded-lg cursor-pointer"
          >
            <ArrowLeft className="w-3.5 h-3.5" />
            <span>01-Sommaire</span>
          </button>

          <select
            aria-label="Sélectionner un projet"
            value={p.id}
            onChange={(e) => onSelectProject(e.target.value)}
            className="px-3 py-1.5 text-xs font-medium bg-white border border-slate-200 rounded-lg text-slate-900 focus:outline-none focus:ring-2 focus:ring-[#004890]"
          >
            {projects.map((proj) => (
              <option key={proj.id} value={proj.id}>
                {proj.projectCode} — {proj.client}
              </option>
            ))}
          </select>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <button
            type="button"
            onClick={() => void handleCopyShareLink()}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-[#004890] bg-blue-50 border border-blue-200 hover:bg-blue-100 rounded-lg cursor-pointer"
          >
            {copiedLink ? <Check className="w-3.5 h-3.5 text-[#0A5C2B]" /> : <Link2 className="w-3.5 h-3.5" />}
            <span>{copiedLink ? 'Lien copié' : 'Partager le lien'}</span>
          </button>

          <button
            type="button"
            onClick={() => onEditProject(p.id)}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 rounded-lg cursor-pointer"
          >
            <Pencil className="w-3.5 h-3.5" />
            <span>Modifier</span>
          </button>

          <button
            type="button"
            onClick={() => void exportProjectExcel(p.id, p.projectCode)}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 rounded-lg cursor-pointer"
          >
            <FileSpreadsheet className="w-3.5 h-3.5 text-[#0A5C2B]" />
            <span>Exporter .xlsx</span>
          </button>

          <button
            type="button"
            onClick={onOpenExcelModal}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-white bg-[#0A5C2B] hover:bg-[#084A22] rounded-lg cursor-pointer"
          >
            <Upload className="w-3.5 h-3.5" />
            <span>Importer Excel</span>
          </button>

          <input ref={pbixInputRef} type="file" accept=".pbix" onChange={handlePbixUpload} className="hidden" />
          <button
            type="button"
            disabled={uploadingPbix}
            onClick={() => pbixInputRef.current?.click()}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 rounded-lg cursor-pointer"
          >
            <span>{uploadingPbix ? 'Import...' : 'Associer .pbix'}</span>
          </button>

          <button
            type="button"
            onClick={() => setDeleteModalOpen(true)}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-red-700 bg-red-50 border border-red-200 hover:bg-red-100 rounded-lg cursor-pointer"
          >
            <Trash2 className="w-3.5 h-3.5" />
            <span>Supprimer</span>
          </button>
        </div>
      </div>

      <DeleteProjectModal
        project={deleteModalOpen ? p : null}
        onClose={() => setDeleteModalOpen(false)}
        onConfirmDelete={onDeleteProject}
      />

      {error && (
        <div role="alert" className="p-3 bg-red-50 border border-red-200 rounded-lg text-xs text-red-700">
          {error}
        </div>
      )}
      {notice && (
        <div className="p-3 bg-emerald-50 border border-emerald-200 rounded-lg text-xs text-[#0A5C2B] font-medium">
          {notice}
        </div>
      )}

      {/* GEREP Environnement Power BI Page Header */}
      <div className="bg-white border border-slate-200 rounded-xl px-5 py-3.5 flex flex-col lg:flex-row lg:items-center justify-between gap-4">
        <GerepLogo />

        <h2 className="font-display text-xl sm:text-2xl font-bold text-[#0A5C2B] text-center">
          Projet {p.projectCode} - {p.client}
        </h2>

        {/* Power BI Navigation Buttons matching screenshots */}
        <div className="flex flex-wrap items-center justify-center gap-2">
          {page !== 'sommaire' && (
            <button
              type="button"
              onClick={() => setPage('sommaire')}
              className="px-3.5 py-2 bg-[#004890] hover:bg-[#00346A] text-white text-xs font-semibold rounded-md transition-colors whitespace-nowrap cursor-pointer"
            >
              ← Sommaire
            </button>
          )}
          {page !== 'gantt' && (
            <button
              type="button"
              onClick={() => setPage('gantt')}
              className="px-3.5 py-2 bg-[#004890] hover:bg-[#00346A] text-white text-xs font-semibold rounded-md transition-colors whitespace-nowrap cursor-pointer"
            >
              Gantt →
            </button>
          )}
          {page !== 'arborescence' && (
            <button
              type="button"
              onClick={() => setPage('arborescence')}
              className="px-3.5 py-2 bg-[#004890] hover:bg-[#00346A] text-white text-xs font-semibold rounded-md transition-colors whitespace-nowrap cursor-pointer"
            >
              Arborescence →
            </button>
          )}
          {page !== 'rh' && (
            <button
              type="button"
              onClick={() => setPage('rh')}
              className="px-3.5 py-2 bg-[#004890] hover:bg-[#00346A] text-white text-xs font-semibold rounded-md transition-colors whitespace-nowrap cursor-pointer"
            >
              Ressources humaines →
            </button>
          )}
        </div>
      </div>

      {/* ===================================================================== */}
      {/* PAGE 1: SOMMAIRE (Homepage_projet_8c5383a1.png)                       */}
      {/* ===================================================================== */}
      {page === 'sommaire' && (
        <div className="grid grid-cols-1 lg:grid-cols-[236px_1fr] gap-5 items-start">
          {/* Left Column: Chef de projet, Année, Équipe */}
          <aside className="space-y-3">
            <div className="bg-white border border-slate-200 rounded-xl p-4 text-center">
              <div className="text-xs font-bold italic text-[#0A5C2B] pb-2 border-b border-slate-100">
                Chef de projet
              </div>
              <div className="mt-2.5 text-sm font-medium text-slate-900">{p.projectManager}</div>
            </div>

            <div className="bg-white border border-slate-200 rounded-xl p-4 text-center">
              <div className="text-xs font-bold italic text-[#0A5C2B] pb-2 border-b border-slate-100">Année</div>
              <div className="mt-2.5 font-mono text-sm font-semibold text-slate-900 tabular-nums">{p.year}</div>
            </div>

            <div className="bg-white border border-slate-200 rounded-xl p-4">
              <div className="text-xs font-bold italic text-[#0A5C2B] text-center pb-2 border-b border-slate-100">
                Équipe
              </div>
              <table className="w-full text-xs mt-2">
                <thead>
                  <tr className="border-b border-slate-200 text-slate-700">
                    <th className="py-1.5 text-left font-semibold">Expert</th>
                    <th className="py-1.5 text-left font-semibold">Poste</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {bundle.experts.map((ex, idx) => (
                    <tr key={idx}>
                      <td className="py-2 pr-2 font-medium text-slate-800 align-top">{ex.name}</td>
                      <td className="py-2 text-slate-600 align-top">{ex.role}</td>
                    </tr>
                  ))}
                  {bundle.experts.length === 0 && (
                    <tr>
                      <td colSpan={2} className="py-4 text-center text-slate-400">
                        Aucun expert
                      </td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>
          </aside>

          {/* Right Main Content */}
          <div className="space-y-4 min-w-0">
            {/* 4 KPI Cards */}
            <div className="grid grid-cols-2 xl:grid-cols-4 gap-4">
              <div className="bg-white border border-slate-200 rounded-xl p-4 text-center">
                <div className="text-xs font-bold italic text-[#0A5C2B] pb-2 border-b border-slate-100">
                  Montant contractuel
                </div>
                <div className="mt-3 font-mono text-2xl font-semibold text-slate-900 tabular-nums">
                  {formatCompactK(p.contractAmount)}
                </div>
              </div>

              <div className="bg-white border border-slate-200 rounded-xl p-4 text-center">
                <div className="text-xs font-bold italic text-[#0A5C2B] pb-2 border-b border-slate-100">
                  Durée (mois)
                </div>
                <div className="mt-3 font-mono text-2xl font-semibold text-slate-900 tabular-nums">
                  {p.durationMonths}
                </div>
              </div>

              <div className="bg-white border border-slate-200 rounded-xl p-4 text-center">
                <div className="text-xs font-bold italic text-[#0A5C2B] pb-2 border-b border-slate-100">
                  Montant facturé
                </div>
                <div className="mt-3 font-mono text-2xl font-semibold text-slate-900 tabular-nums">
                  {formatCompactK(p.billedAmount)}
                </div>
              </div>

              <div className="bg-white border border-slate-200 rounded-xl p-4 text-center">
                <div className="text-xs font-bold italic text-[#0A5C2B] pb-2 border-b border-slate-100">
                  % restant à facturer
                </div>
                <div className="mt-3 font-mono text-2xl font-semibold text-slate-900 tabular-nums">
                  {remainingPct}%
                </div>
              </div>
            </div>

            {/* Synthèse du projet Table */}
            <section className="bg-white border border-slate-200 rounded-xl overflow-hidden">
              <div className="px-4 py-3 border-b border-slate-100">
                <h3 className="text-xs font-bold text-slate-900">Synthèse du projet</h3>
              </div>
              <div className="overflow-x-auto">
                <table className="w-full text-xs">
                  <thead>
                    <tr className="border-b border-slate-200 text-[#0A5C2B]">
                      <th className="px-3 py-2.5 text-left font-bold whitespace-nowrap">Project ID</th>
                      <th className="px-3 py-2.5 text-left font-bold min-w-[200px]">Intitulé</th>
                      <th className="px-3 py-2.5 text-left font-bold">Client</th>
                      <th className="px-3 py-2.5 text-right font-bold whitespace-nowrap">Nombre de phases</th>
                      <th className="px-3 py-2.5 text-right font-bold whitespace-nowrap">Phase en cours</th>
                      <th className="px-3 py-2.5 text-left font-bold whitespace-nowrap">Statut phase courante</th>
                      <th className="px-3 py-2.5 text-right font-bold whitespace-nowrap">Montant contractuel total</th>
                      <th className="px-3 py-2.5 text-right font-bold whitespace-nowrap">Montant facturé total</th>
                      <th className="px-3 py-2.5 text-right font-bold whitespace-nowrap">Reste à facturer</th>
                    </tr>
                  </thead>
                  <tbody>
                    <tr className="border-b border-slate-100">
                      <td className="px-3 py-2.5 font-mono text-slate-800 whitespace-nowrap">{p.projectCode}</td>
                      <td className="px-3 py-2.5 text-slate-900 font-medium">{p.title}</td>
                      <td className="px-3 py-2.5 text-slate-700">{p.client}</td>
                      <td className="px-3 py-2.5 text-right font-mono tabular-nums">{bundle.phases.length}</td>
                      <td className="px-3 py-2.5 text-right font-mono tabular-nums">{p.currentPhaseNumber}</td>
                      <td className="px-3 py-2.5 text-slate-700">{p.currentPhaseStatus}</td>
                      <td className="px-3 py-2.5 text-right font-mono tabular-nums whitespace-nowrap">
                        {formatCurrency(p.contractAmount, p.currency)}
                      </td>
                      <td className="px-3 py-2.5 text-right font-mono tabular-nums whitespace-nowrap">
                        {p.billedAmount > 0 ? formatCurrency(p.billedAmount, p.currency) : p.currency}
                      </td>
                      <td className="px-3 py-2.5 text-right font-mono tabular-nums whitespace-nowrap">
                        {formatCurrency(remainingAmount, p.currency)}
                      </td>
                    </tr>
                    <tr className="bg-slate-50 font-bold text-[#0A5C2B]">
                      <td className="px-3 py-2.5" colSpan={3}>
                        Total
                      </td>
                      <td className="px-3 py-2.5 text-right font-mono tabular-nums">{bundle.phases.length}</td>
                      <td className="px-3 py-2.5 text-right font-mono tabular-nums">{p.currentPhaseNumber}</td>
                      <td className="px-3 py-2.5">{p.currentPhaseStatus}</td>
                      <td className="px-3 py-2.5 text-right font-mono tabular-nums whitespace-nowrap">
                        {formatCurrency(p.contractAmount, p.currency)}
                      </td>
                      <td className="px-3 py-2.5 text-right font-mono tabular-nums whitespace-nowrap">
                        {p.billedAmount > 0 ? formatCurrency(p.billedAmount, p.currency) : p.currency}
                      </td>
                      <td className="px-3 py-2.5 text-right font-mono tabular-nums whitespace-nowrap">
                        {formatCurrency(remainingAmount, p.currency)}
                      </td>
                    </tr>
                  </tbody>
                </table>
              </div>
            </section>

            {/* Suivi des phases Table */}
            <section className="bg-white border border-slate-200 rounded-xl overflow-hidden">
              <div className="px-4 py-3 border-b border-slate-100 text-center">
                <h3 className="text-sm font-bold italic text-[#0A5C2B]">Suivi des phases</h3>
              </div>
              <div className="overflow-x-auto">
                <table className="w-full text-xs">
                  <thead>
                    <tr className="border-b border-slate-200 text-slate-800">
                      <th className="px-3 py-2.5 text-left font-bold">Phase</th>
                      <th className="px-3 py-2.5 text-left font-bold whitespace-nowrap">Statut</th>
                      <th className="px-3 py-2.5 text-left font-bold whitespace-nowrap">Début</th>
                      <th className="px-3 py-2.5 text-left font-bold whitespace-nowrap">Fin</th>
                      <th className="px-3 py-2.5 text-right font-bold whitespace-nowrap">Avancement</th>
                      <th className="px-3 py-2.5 text-right font-bold whitespace-nowrap">Retard phase (j)</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {bundle.phases.map((ph, idx) => (
                      <tr key={idx} className="hover:bg-slate-50">
                        <td className="px-3 py-2 text-slate-800 font-medium">
                          {ph.code} : {ph.title}
                        </td>
                        <td className="px-3 py-2 text-slate-700 whitespace-nowrap">{ph.status}</td>
                        <td className="px-3 py-2 font-mono tabular-nums text-slate-600 whitespace-nowrap">
                          {formatDateFr(ph.startDate)}
                        </td>
                        <td className="px-3 py-2 font-mono tabular-nums text-slate-600 whitespace-nowrap">
                          {formatDateFr(ph.endDate)}
                        </td>
                        <td className="px-3 py-2 text-right font-mono tabular-nums">{ph.progress}%</td>
                        <td className="px-3 py-2 text-right font-mono tabular-nums">
                          {ph.delayDays.toFixed(2)}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                  <tfoot>
                    <tr className="border-t-2 border-slate-200 bg-slate-50 font-bold text-slate-900">
                      <td className="px-3 py-2.5" colSpan={5}>
                        Total
                      </td>
                      <td className="px-3 py-2.5 text-right font-mono tabular-nums">
                        {bundle.phases.reduce((s, ph) => s + ph.delayDays, 0).toFixed(2)}
                      </td>
                    </tr>
                  </tfoot>
                </table>
              </div>
            </section>
          </div>
        </div>
      )}

      {/* ===================================================================== */}
      {/* PAGE 2: GANTT (projet_timeline_9a0fd1af.png)                          */}
      {/* ===================================================================== */}
      {page === 'gantt' && (
        <div className="space-y-4">
          {/* Top 4-card Filter & KPI strip */}
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
            <div className="bg-white border border-slate-200 rounded-xl p-4">
              <label htmlFor="gantt-phase-filter" className="block text-xs font-bold text-[#0A5C2B] mb-2">
                Filtre phase
              </label>
              <select
                id="gantt-phase-filter"
                value={ganttPhase}
                onChange={(e) => setGanttPhase(e.target.value)}
                className="w-full px-2.5 py-1.5 text-xs bg-white border border-slate-300 rounded-md"
              >
                <option value="ALL">Tout</option>
                {phaseFilterOptions.map((opt) => (
                  <option key={opt.value} value={opt.value}>
                    {opt.label}
                  </option>
                ))}
              </select>
            </div>

            <div className="bg-white border border-slate-200 rounded-xl p-4">
              <label htmlFor="gantt-type-filter" className="block text-xs font-bold text-[#0A5C2B] mb-2">
                Filtre type
              </label>
              <select
                id="gantt-type-filter"
                value={ganttType}
                onChange={(e) => setGanttType(e.target.value)}
                className="w-full px-2.5 py-1.5 text-xs bg-white border border-slate-300 rounded-md"
              >
                <option value="ALL">Tout</option>
                <option value="Phase">Phase</option>
                <option value="Tâche">Tâche</option>
                <option value="Jalon">Jalon</option>
                <option value="Validation">Validation</option>
                <option value="Livrable">Livrable</option>
              </select>
            </div>

            <div className="bg-white border border-slate-200 rounded-xl p-4 text-center">
              <div className="text-xs font-bold text-[#0A5C2B] pb-2 border-b border-slate-100">
                Activités en retard
              </div>
              <div className="mt-2 font-mono text-2xl font-semibold text-slate-900 tabular-nums">
                {delayedActivitiesCount > 0 ? delayedActivitiesCount : '--'}
              </div>
            </div>

            <div className="bg-white border border-slate-200 rounded-xl p-4 text-center">
              <div className="text-xs font-bold text-[#0A5C2B] pb-2 border-b border-slate-100">
                Avancement global
              </div>
              <div className="mt-2 font-mono text-2xl font-semibold text-slate-900 tabular-nums">{p.progress}%</div>
            </div>
          </div>

          {/* Gantt des phases */}
          <section className="bg-white border border-slate-200 rounded-xl p-5">
            <h3 className="text-xs font-bold text-[#0A5C2B] text-center mb-4">Gantt des phases</h3>
            <div className="overflow-x-auto">
              <div className="min-w-[760px]">
                {/* Year Headers */}
                <div className="grid grid-cols-[290px_1fr] border-b border-slate-200 pb-2 text-xs text-slate-600">
                  <div className="font-semibold pr-3">Phase</div>
                  <div
                    className="grid text-center font-mono"
                    style={{ gridTemplateColumns: `repeat(${ganttTimeline.years.length}, minmax(0, 1fr))` }}
                  >
                    {ganttTimeline.years.map((yr) => (
                      <div key={yr} className="border-l border-slate-200">
                        {yr}
                      </div>
                    ))}
                  </div>
                </div>

                {/* Phase Bars */}
                <div className="divide-y divide-slate-100">
                  {ganttPhasesFiltered.map((ph, idx) => {
                    const bar = calcBarStyle(ph.startDate, ph.endDate);
                    return (
                      <div key={idx} className="grid grid-cols-[290px_1fr] items-center py-2 text-xs">
                        <div className="pr-3 truncate text-slate-800" title={`${ph.code} : ${ph.title}`}>
                          {ph.code} : {ph.title}
                        </div>
                        <div className="relative h-5 bg-slate-50/70">
                          {/* Vertical year grid lines */}
                          <div
                            className="absolute inset-0 grid pointer-events-none"
                            style={{ gridTemplateColumns: `repeat(${ganttTimeline.years.length}, minmax(0, 1fr))` }}
                          >
                            {ganttTimeline.years.map((yr) => (
                              <div key={yr} className="border-l border-slate-200/70 h-full" />
                            ))}
                          </div>
                          <div
                            title={`${ph.code} (${formatDateFr(ph.startDate)} → ${formatDateFr(ph.endDate)}) — ${ph.progress}%`}
                            className="absolute top-0.5 bottom-0.5 bg-[#6BB832] rounded-xs transition-all"
                            style={bar}
                          />
                        </div>
                      </div>
                    );
                  })}
                </div>
              </div>
            </div>
          </section>

          {/* Gantt détaillé : tâches, jalons, validations et livrables */}
          <section className="bg-white border border-slate-200 rounded-xl p-5">
            <h3 className="text-xs font-bold text-[#0A5C2B] text-center mb-4">
              Gantt détaillé : tâches, jalons, validations et livrables
            </h3>
            <div className="overflow-x-auto max-h-[420px] overflow-y-auto">
              <div className="min-w-[760px]">
                <div className="grid grid-cols-[290px_1fr] border-b border-slate-200 pb-2 text-xs text-slate-600 sticky top-0 bg-white z-10">
                  <div className="font-semibold pr-3">Étiquette</div>
                  <div
                    className="grid text-center font-mono"
                    style={{ gridTemplateColumns: `repeat(${ganttTimeline.years.length}, minmax(0, 1fr))` }}
                  >
                    {ganttTimeline.years.map((yr) => (
                      <div key={yr} className="border-l border-slate-200">
                        {yr}
                      </div>
                    ))}
                  </div>
                </div>

                <div className="divide-y divide-slate-100">
                  {ganttTasksFiltered.map((t, idx) => {
                    const bar = calcBarStyle(t.startDate, t.endDate);
                    return (
                      <div key={idx} className="grid grid-cols-[290px_1fr] items-center py-2 text-xs">
                        <div
                          className="pr-3 truncate text-slate-800"
                          title={`${t.code} – ${t.description} (${t.activityType})`}
                        >
                          <span className="font-mono text-slate-500 mr-1">{t.code}</span>– {t.description}
                        </div>
                        <div className="relative h-4 bg-slate-50/70">
                          <div
                            className="absolute inset-0 grid pointer-events-none"
                            style={{ gridTemplateColumns: `repeat(${ganttTimeline.years.length}, minmax(0, 1fr))` }}
                          >
                            {ganttTimeline.years.map((yr) => (
                              <div key={yr} className="border-l border-slate-200/70 h-full" />
                            ))}
                          </div>
                          <div
                            title={`${t.code} [${t.activityType}] (${formatDateFr(t.startDate)} → ${formatDateFr(t.endDate)})`}
                            className="absolute top-0.5 bottom-0.5 bg-[#6BB832] rounded-xs"
                            style={bar}
                          />
                        </div>
                      </div>
                    );
                  })}
                  {ganttTasksFiltered.length === 0 && (
                    <div className="py-8 text-center text-xs text-slate-500">
                      Aucune activité ne correspond aux filtres sélectionnés.
                    </div>
                  )}
                </div>
              </div>
            </div>
          </section>
        </div>
      )}

      {/* ===================================================================== */}
      {/* PAGE 3: ARBORESCENCE (Arboresence_4ab416cf.png)                       */}
      {/* ===================================================================== */}
      {page === 'arborescence' && (
        <div className="grid grid-cols-1 lg:grid-cols-[236px_1fr] gap-5 items-start">
          {/* Left Slicer Rail */}
          <aside className="bg-white border border-slate-200 rounded-xl p-3 space-y-3">
            <div>
              <label htmlFor="tree-phase" className="block text-xs font-semibold text-slate-700 mb-1">
                Phase
              </label>
              <select
                id="tree-phase"
                value={treePhase}
                onChange={(e) => setTreePhase(e.target.value)}
                className="w-full px-2.5 py-1.5 text-xs bg-white border border-slate-300 rounded-md"
              >
                <option value="ALL">Tout</option>
                {phaseFilterOptions.map((opt) => (
                  <option key={opt.value} value={opt.value}>
                    {opt.label}
                  </option>
                ))}
              </select>
            </div>

            <div>
              <label htmlFor="tree-type" className="block text-xs font-semibold text-slate-700 mb-1">
                Type
              </label>
              <select
                id="tree-type"
                value={treeType}
                onChange={(e) => setTreeType(e.target.value)}
                className="w-full px-2.5 py-1.5 text-xs bg-white border border-slate-300 rounded-md"
              >
                <option value="ALL">Tout</option>
                <option value="Phase">Phase</option>
                <option value="Tâche">Tâche</option>
                <option value="Jalon">Jalon</option>
                <option value="Validation">Validation</option>
                <option value="Livrable">Livrable</option>
              </select>
            </div>

            <div>
              <label htmlFor="tree-task" className="block text-xs font-semibold text-slate-700 mb-1">
                Tâche
              </label>
              <select
                id="tree-task"
                value={treeTask}
                onChange={(e) => setTreeTask(e.target.value)}
                className="w-full px-2.5 py-1.5 text-xs bg-white border border-slate-300 rounded-md"
              >
                <option value="ALL">Tout</option>
                {Array.from(new Set(bundle.assignments.map((a) => a.taskCode))).map((tc) => (
                  <option key={tc} value={tc}>
                    {tc}
                  </option>
                ))}
              </select>
            </div>

            <div>
              <label htmlFor="tree-status" className="block text-xs font-semibold text-slate-700 mb-1">
                Statut
              </label>
              <select
                id="tree-status"
                value={treeStatus}
                onChange={(e) => setTreeStatus(e.target.value)}
                className="w-full px-2.5 py-1.5 text-xs bg-white border border-slate-300 rounded-md"
              >
                <option value="ALL">Tout</option>
                <option value="Non démarré">Non démarré</option>
                <option value="En cours">En cours</option>
                <option value="Terminé">Terminé</option>
                <option value="En retard">En retard</option>
              </select>
            </div>
          </aside>

          {/* Right KPIs + Interactive Decomposition Tree */}
          <div className="space-y-4 min-w-0">
            <div className="grid grid-cols-2 xl:grid-cols-4 gap-4">
              <div className="bg-white border border-slate-200 rounded-xl p-4 text-center">
                <div className="text-xs font-bold italic text-[#0A5C2B] pb-2 border-b border-slate-100">
                  Phases concernées
                </div>
                <div className="mt-3 font-mono text-2xl font-semibold text-slate-900 tabular-nums">
                  {phasesConcernedCount}
                </div>
              </div>

              <div className="bg-white border border-slate-200 rounded-xl p-4 text-center">
                <div className="text-xs font-bold italic text-[#0A5C2B] pb-2 border-b border-slate-100">
                  Tâches affectées
                </div>
                <div className="mt-3 font-mono text-2xl font-semibold text-slate-900 tabular-nums">
                  {assignedTasksCount}
                </div>
              </div>

              <div className="bg-white border border-slate-200 rounded-xl p-4 text-center">
                <div className="text-xs font-bold italic text-[#0A5C2B] pb-2 border-b border-slate-100">
                  Jalons affectés
                </div>
                <div className="mt-3 font-mono text-2xl font-semibold text-slate-900 tabular-nums">
                  {milestoneCount}
                </div>
              </div>

              <div className="bg-white border border-slate-200 rounded-xl p-4 text-center">
                <div className="text-xs font-bold italic text-[#0A5C2B] pb-2 border-b border-slate-100">
                  Avancement global
                </div>
                <div className="mt-3 font-mono text-2xl font-semibold text-slate-900 tabular-nums">
                  {p.progress}%
                </div>
              </div>
            </div>

            {/* Interactive Power BI Decomposition Tree */}
            <section className="bg-white border border-slate-200 rounded-xl p-5">
              <div className="flex items-center justify-between gap-2 mb-5">
                <h3 className="text-xs font-bold text-[#0A5C2B]">
                  Affectations &gt; Responsable &gt; Phases &gt; Tâches
                </h3>
                <span className="text-[11px] text-slate-500">
                  Cliquez sur un responsable ou une phase pour explorer les affectations
                </span>
              </div>

              <div className="overflow-x-auto">
                <div className="min-w-[780px] grid grid-cols-4 gap-6 items-start">
                  {/* Column 1: Root Affectations */}
                  <div className="pt-16">
                    <div className="text-[11px] font-semibold text-slate-500 border-b border-[#004890] pb-1 mb-4">
                      Racine
                    </div>
                    <div className="p-2.5 border border-slate-200 rounded-lg bg-slate-50/70">
                      <div className="h-2 bg-[#6BB832] rounded-xs mb-2" />
                      <div className="text-xs font-semibold text-slate-900">Affectations</div>
                      <div className="font-mono text-xs italic text-slate-600 tabular-nums">
                        {treeFilteredAssignments.length}
                      </div>
                    </div>
                  </div>

                  {/* Column 2: Responsable et poste */}
                  <div>
                    <div className="border-b-2 border-[#004890] pb-1 mb-3">
                      <div className="text-xs font-semibold text-slate-900">Responsable et poste</div>
                      <div className="text-[11px] text-slate-500 truncate">{activeTreeExpert || '—'}</div>
                    </div>
                    <div className="space-y-2.5">
                      {treeByExpert.map((ex) => {
                        const maxC = Math.max(...treeByExpert.map((x) => x.count), 1);
                        const active = activeTreeExpert === ex.expertName;
                        return (
                          <button
                            key={ex.expertName}
                            type="button"
                            onClick={() => setSelectedTreeExpert(ex.expertName)}
                            className={`w-full text-left p-2 rounded-lg border transition-colors cursor-pointer ${
                              active
                                ? 'border-[#004890] bg-blue-50/60'
                                : 'border-slate-200 hover:bg-slate-50'
                            }`}
                          >
                            <div className="h-1.5 bg-slate-100 rounded-xs overflow-hidden mb-1.5">
                              <div
                                className="h-full bg-[#6BB832]"
                                style={{ width: `${Math.round((ex.count / maxC) * 100)}%` }}
                              />
                            </div>
                            <div className="text-xs font-medium text-slate-900 truncate">
                              {ex.expertName} {ex.position ? `– ${ex.position}` : ''}
                            </div>
                            <div className="font-mono text-[11px] italic text-slate-600 tabular-nums">{ex.count}</div>
                          </button>
                        );
                      })}
                    </div>
                  </div>

                  {/* Column 3: Phases */}
                  <div>
                    <div className="border-b-2 border-[#004890] pb-1 mb-3">
                      <div className="text-xs font-semibold text-slate-900">Phase</div>
                      <div className="text-[11px] text-slate-500 truncate">{activeTreePhase || '—'}</div>
                    </div>
                    <div className="space-y-2.5">
                      {treePhasesForExpert.map((ph) => {
                        const maxC = Math.max(...treePhasesForExpert.map((x) => x.count), 1);
                        const active = activeTreePhase === ph.phaseCode;
                        const phMeta = bundle.phases.find(
                          (item) =>
                            item.code === ph.phaseCode ||
                            normalizePhaseToken(item.code) === normalizePhaseToken(ph.phaseCode) ||
                            extractShortPhaseToken(item.code) === extractShortPhaseToken(ph.phaseCode)
                        );
                        return (
                          <button
                            key={ph.phaseCode}
                            type="button"
                            onClick={() => setSelectedTreePhase(ph.phaseCode)}
                            className={`w-full text-left p-2 rounded-lg border transition-colors cursor-pointer ${
                              active
                                ? 'border-[#004890] bg-blue-50/60'
                                : 'border-slate-200 hover:bg-slate-50'
                            }`}
                          >
                            <div className="h-1.5 bg-slate-100 rounded-xs overflow-hidden mb-1.5">
                              <div
                                className="h-full bg-[#6BB832]"
                                style={{ width: `${Math.round((ph.count / maxC) * 100)}%` }}
                              />
                            </div>
                            <div className="text-xs font-medium text-slate-900 truncate">
                              {ph.phaseCode}
                              {phMeta ? ` : ${phMeta.title}` : ''}
                            </div>
                            <div className="font-mono text-[11px] italic text-slate-600 tabular-nums">{ph.count}</div>
                          </button>
                        );
                      })}
                    </div>
                  </div>

                  {/* Column 4: Étiquette (Tâches / Jalons / Livrables) */}
                  <div>
                    <div className="border-b-2 border-[#004890] pb-1 mb-3">
                      <div className="text-xs font-semibold text-slate-900">Étiquette</div>
                      <div className="text-[11px] text-slate-500">{treeLabelsForPhase.length} élément(s)</div>
                    </div>
                    <div className="space-y-2 max-h-[360px] overflow-y-auto pr-1">
                      {treeLabelsForPhase.map((item, idx) => (
                        <div key={idx} className="p-2 rounded-lg border border-slate-200 bg-white">
                          <div className="h-1.5 bg-[#0A5C2B] rounded-xs mb-1.5" />
                          <div className="text-xs font-medium text-slate-900 truncate" title={item.taskLabel}>
                            {item.taskLabel || item.taskCode}
                          </div>
                          <div className="text-[11px] text-slate-500 flex items-center justify-between mt-0.5">
                            <span>{item.activityType}</span>
                            <span className="font-mono tabular-nums">1</span>
                          </div>
                        </div>
                      ))}
                      {treeLabelsForPhase.length === 0 && (
                        <div className="text-xs text-slate-400 py-4">Aucune tâche associée.</div>
                      )}
                    </div>
                  </div>
                </div>
              </div>
            </section>
          </div>
        </div>
      )}

      {/* ===================================================================== */}
      {/* PAGE 4: RESSOURCES HUMAINES (Ressources_7715460d.png)                 */}
      {/* ===================================================================== */}
      {page === 'rh' && (
        <div className="grid grid-cols-1 lg:grid-cols-[236px_1fr] gap-5 items-start">
          {/* Left Slicers */}
          <aside className="bg-white border border-slate-200 rounded-xl p-3 space-y-3">
            <div>
              <label htmlFor="rh-expert" className="block text-xs font-semibold text-slate-700 mb-1">
                Expert
              </label>
              <select
                id="rh-expert"
                value={rhExpert}
                onChange={(e) => setRhExpert(e.target.value)}
                className="w-full px-2.5 py-1.5 text-xs bg-white border border-slate-300 rounded-md"
              >
                <option value="ALL">Tout</option>
                {Array.from(new Set(bundle.hrEntries.map((h) => h.expertName))).map((ex) => (
                  <option key={ex} value={ex}>
                    {ex}
                  </option>
                ))}
              </select>
            </div>

            <div>
              <label htmlFor="rh-task" className="block text-xs font-semibold text-slate-700 mb-1">
                Tâche
              </label>
              <select
                id="rh-task"
                value={rhTask}
                onChange={(e) => setRhTask(e.target.value)}
                className="w-full px-2.5 py-1.5 text-xs bg-white border border-slate-300 rounded-md"
              >
                <option value="ALL">Tout</option>
                {Array.from(new Set(bundle.hrEntries.map((h) => h.taskCode || h.taskTitle))).map((tc) => (
                  <option key={tc} value={tc}>
                    {tc}
                  </option>
                ))}
              </select>
            </div>
          </aside>

          {/* Right Main Area */}
          <div className="space-y-4 min-w-0">
            {/* 3 KPI Cards */}
            <div className="grid grid-cols-1 sm:grid-cols-3 gap-4">
              <div className="bg-white border border-slate-200 rounded-xl p-4 text-center">
                <div className="text-xs font-bold italic text-[#0A5C2B] pb-2 border-b border-slate-100">
                  Mois-expert
                </div>
                <div className="mt-3 font-mono text-2xl font-semibold text-slate-900 tabular-nums">
                  {rhStats.totalMonths}
                </div>
              </div>

              <div className="bg-white border border-slate-200 rounded-xl p-4 text-center">
                <div className="text-xs font-bold italic text-[#0A5C2B] pb-2 border-b border-slate-100">
                  Rémunération HT ({p.currency})
                </div>
                <div className="mt-3 font-mono text-2xl font-semibold text-slate-900 tabular-nums">
                  {formatCompactK(rhStats.totalRemuneration, p.currency)}
                </div>
              </div>

              <div className="bg-white border border-slate-200 rounded-xl p-4 text-center">
                <div className="text-xs font-bold italic text-[#0A5C2B] pb-2 border-b border-slate-100">
                  Taux ({p.currency} / mois)
                </div>
                <div className="mt-3 font-mono text-2xl font-semibold text-slate-900 tabular-nums">
                  {formatCompactK(rhStats.avgRate, p.currency)}
                </div>
              </div>
            </div>

            {/* Table 1: Ressources humaines par expert */}
            <section className="bg-white border border-slate-200 rounded-xl overflow-hidden">
              <div className="px-4 py-2.5 border-b border-slate-100 text-center">
                <h3 className="text-xs font-bold italic text-[#0A5C2B]">Ressources humaines par expert</h3>
              </div>
              <div className="overflow-x-auto">
                <table className="w-full text-xs">
                  <thead>
                    <tr className="border-b border-slate-200 text-slate-800">
                      <th className="px-3.5 py-2.5 text-left font-bold">Expert</th>
                      <th className="px-3.5 py-2.5 text-left font-bold">Poste</th>
                      <th className="px-3.5 py-2.5 text-right font-bold whitespace-nowrap">Mois-expert total</th>
                      <th className="px-3.5 py-2.5 text-right font-bold whitespace-nowrap">
                        Taux moyen ({p.currency}/mois)
                      </th>
                      <th className="px-3.5 py-2.5 text-right font-bold whitespace-nowrap">Rémunération totale HT</th>
                      <th className="px-3.5 py-2.5 text-right font-bold whitespace-nowrap">Part des mois-expert</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {rhStats.byExpert.map((ex, idx) => (
                      <tr key={idx}>
                        <td className="px-3.5 py-2 font-medium text-slate-900">{ex.expertName}</td>
                        <td className="px-3.5 py-2 text-slate-600">{ex.role}</td>
                        <td className="px-3.5 py-2 text-right font-mono tabular-nums">{ex.months}</td>
                        <td className="px-3.5 py-2 text-right font-mono tabular-nums whitespace-nowrap">
                          {formatCurrency(ex.avgRate, p.currency)}
                        </td>
                        <td className="px-3.5 py-2 text-right font-mono tabular-nums whitespace-nowrap">
                          {formatCurrency(ex.remuneration, p.currency)}
                        </td>
                        <td className="px-3.5 py-2 text-right font-mono tabular-nums">{ex.sharePct.toFixed(1)}%</td>
                      </tr>
                    ))}
                  </tbody>
                  <tfoot>
                    <tr className="border-t-2 border-slate-200 bg-slate-50 font-bold text-slate-900">
                      <td className="px-3.5 py-2.5" colSpan={2}>
                        Total
                      </td>
                      <td className="px-3.5 py-2.5 text-right font-mono tabular-nums">{rhStats.totalMonths}</td>
                      <td className="px-3.5 py-2.5 text-right font-mono tabular-nums whitespace-nowrap">
                        {formatCurrency(rhStats.avgRate, p.currency)}
                      </td>
                      <td className="px-3.5 py-2.5 text-right font-mono tabular-nums whitespace-nowrap">
                        {formatCurrency(rhStats.totalRemuneration, p.currency)}
                      </td>
                      <td className="px-3.5 py-2.5 text-right font-mono tabular-nums">100.0%</td>
                    </tr>
                  </tfoot>
                </table>
              </div>
            </section>

            {/* Middle Row: Expert x Task Matrix + Stacked Bar Chart */}
            <div className="grid grid-cols-1 xl:grid-cols-2 gap-4">
              {/* Matrix */}
              <section className="bg-white border border-slate-200 rounded-xl p-4 overflow-x-auto">
                <table className="w-full text-xs">
                  <thead>
                    <tr className="border-b-2 border-slate-200 text-slate-700">
                      <th className="py-2 text-left font-bold">Expert</th>
                      {rhStats.taskCodes.map((tc) => (
                        <th key={tc} className="py-2 px-2 text-right font-semibold font-mono">
                          {tc}
                        </th>
                      ))}
                      <th className="py-2 pl-2 text-right font-bold">Total</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {rhStats.matrix.map((row) => (
                      <tr key={row.expertName}>
                        <td className="py-2 font-medium text-slate-800 whitespace-nowrap pr-2">{row.expertName}</td>
                        {rhStats.taskCodes.map((tc) => (
                          <td key={tc} className="py-2 px-2 text-right font-mono tabular-nums text-slate-700">
                            {row.cols[tc] || 0}
                          </td>
                        ))}
                        <td className="py-2 pl-2 text-right font-mono font-bold tabular-nums text-slate-900">
                          {row.total}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                  <tfoot>
                    <tr className="border-t-2 border-slate-200 font-bold text-slate-900">
                      <td className="py-2">Total</td>
                      {rhStats.taskCodes.map((tc) => {
                        const colSum = rhStats.matrix.reduce((s, r) => s + (r.cols[tc] || 0), 0);
                        return (
                          <td key={tc} className="py-2 px-2 text-right font-mono tabular-nums">
                            {Math.round(colSum * 10) / 10}
                          </td>
                        );
                      })}
                      <td className="py-2 pl-2 text-right font-mono tabular-nums">{rhStats.totalMonths}</td>
                    </tr>
                  </tfoot>
                </table>
              </section>

              {/* Stacked Bar Chart: Rémunération HT par tâche et par expert */}
              <section className="bg-white border border-slate-200 rounded-xl p-4 flex flex-col justify-between">
                <div>
                  <h3 className="text-xs font-bold italic text-[#0A5C2B] text-center">
                    Rémunération HT par tâche et par expert ({p.currency})
                  </h3>
                  <p className="text-[11px] text-slate-500 mt-0.5 text-center">
                    Rémunération totale HT par Code tâche et Expert
                  </p>
                </div>

                <div className="mt-4 h-44 flex items-end justify-around gap-3 px-2 border-b border-slate-200 pb-2">
                  {rhStats.byTask.map((t) => {
                    const maxRem = Math.max(...rhStats.byTask.map((x) => x.remuneration), 1);
                    const totalHeightPct = Math.max(8, Math.round((t.remuneration / maxRem) * 100));
                    return (
                      <div key={t.taskCode} className="flex flex-col items-center flex-1 max-w-[64px] h-full justify-end">
                        <div className="text-[10px] font-mono text-slate-600 mb-1 tabular-nums">
                          {formatCompactK(t.remuneration)}
                        </div>
                        <div
                          className="w-full flex flex-col-reverse overflow-hidden rounded-t-xs"
                          style={{ height: `${totalHeightPct}%` }}
                        >
                          {rhStats.uniqueExperts.map((exp, eIdx) => {
                            const val = rhFiltered
                              .filter((h) => h.expertName === exp && (h.taskCode || h.taskTitle) === t.taskCode)
                              .reduce((s, h) => s + h.remunerationHt, 0);
                            if (val <= 0) return null;
                            const segPct = t.remuneration > 0 ? (val / t.remuneration) * 100 : 0;
                            return (
                              <div
                                key={exp}
                                title={`${t.taskCode} · ${exp}: ${formatCurrency(val, p.currency)}`}
                                style={{
                                  height: `${segPct}%`,
                                  backgroundColor: CHART_COLORS[eIdx % CHART_COLORS.length],
                                }}
                              />
                            );
                          })}
                        </div>
                        <div className="mt-1.5 text-[11px] font-mono text-slate-700">{t.taskCode}</div>
                      </div>
                    );
                  })}
                </div>

                <div className="mt-3 flex flex-wrap items-center justify-center gap-4 text-[11px] text-slate-700">
                  {rhStats.uniqueExperts.map((exp, idx) => (
                    <span key={exp} className="inline-flex items-center gap-1.5">
                      <span
                        className="w-2.5 h-2.5 rounded-full inline-block"
                        style={{ backgroundColor: CHART_COLORS[idx % CHART_COLORS.length] }}
                      />
                      <span>{exp}</span>
                    </span>
                  ))}
                </div>
              </section>
            </div>

            {/* Bottom Table: Budget par tâche */}
            <section className="bg-white border border-slate-200 rounded-xl overflow-hidden">
              <div className="px-4 py-2.5 border-b border-slate-100 text-center">
                <h3 className="text-xs font-bold italic text-[#0A5C2B]">
                  Budget par tâche (rémunération + remboursables au prorata)
                </h3>
              </div>
              <div className="overflow-x-auto">
                <table className="w-full text-xs">
                  <thead>
                    <tr className="border-b border-slate-200 text-slate-800">
                      <th className="px-3.5 py-2.5 text-left font-bold">Tâche</th>
                      <th className="px-3.5 py-2.5 text-right font-bold whitespace-nowrap">Mois-expert total</th>
                      <th className="px-3.5 py-2.5 text-right font-bold whitespace-nowrap">Rémunération totale HT</th>
                      <th className="px-3.5 py-2.5 text-right font-bold whitespace-nowrap">Budget HT par tâche</th>
                      <th className="px-3.5 py-2.5 text-right font-bold whitespace-nowrap">Part des mois-expert</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {rhStats.byTask.map((t, idx) => (
                      <tr key={idx}>
                        <td className="px-3.5 py-2 text-slate-800 font-medium">{t.taskTitle}</td>
                        <td className="px-3.5 py-2 text-right font-mono tabular-nums">{t.months}</td>
                        <td className="px-3.5 py-2 text-right font-mono tabular-nums whitespace-nowrap">
                          {formatCurrency(t.remuneration, p.currency)}
                        </td>
                        <td className="px-3.5 py-2 text-right font-mono tabular-nums whitespace-nowrap">
                          {formatCurrency(t.budget, p.currency)}
                        </td>
                        <td className="px-3.5 py-2 text-right font-mono tabular-nums">{t.sharePct.toFixed(1)}%</td>
                      </tr>
                    ))}
                  </tbody>
                  <tfoot>
                    <tr className="border-t-2 border-slate-200 bg-slate-50 font-bold text-slate-900">
                      <td className="px-3.5 py-2.5">Total</td>
                      <td className="px-3.5 py-2.5 text-right font-mono tabular-nums">{rhStats.totalMonths}</td>
                      <td className="px-3.5 py-2.5 text-right font-mono tabular-nums whitespace-nowrap">
                        {formatCurrency(rhStats.totalRemuneration, p.currency)}
                      </td>
                      <td className="px-3.5 py-2.5 text-right font-mono tabular-nums whitespace-nowrap">
                        {formatCurrency(rhStats.totalBudget, p.currency)}
                      </td>
                      <td className="px-3.5 py-2.5 text-right font-mono tabular-nums">100.0%</td>
                    </tr>
                  </tfoot>
                </table>
              </div>
            </section>
          </div>
        </div>
      )}
    </div>
  );
};
