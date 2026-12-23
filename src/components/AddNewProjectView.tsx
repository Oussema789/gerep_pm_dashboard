import React, { useEffect, useState } from 'react';
import {
  CheckCircle2,
  Download,
  FileSpreadsheet,
  Plus,
  RefreshCw,
  Save,
  Trash2,
  Upload,
} from 'lucide-react';
import type {
  ActivityType,
  Assignment,
  Expert,
  HrControl,
  HrEntry,
  Phase,
  ProjectInputPayload,
  ProjectStatus,
  Quote,
  Task,
  TaskStatus,
} from '../types/project.ts';
import {
  createProject,
  downloadExcelTemplate,
  exportProjectExcel,
  fetchProjectBundle,
  importExcelFile,
  parseExcelFile,
  updatePbixConfig,
  updateProject,
  uploadPbixFile,
  type ExcelParseResponse,
} from '../services/api.ts';
import { formatUiError } from '../services/firestoreErrors.ts';
import { DeleteProjectModal } from './DeleteProjectModal.tsx';

interface AddNewProjectViewProps {
  editingProjectId: string | null;
  onCancelEdit: () => void;
  onSavedProject: (projectId: string) => Promise<void>;
  onDeleteProject?: (projectId: string) => Promise<void>;
}

const todayIso = () => new Date().toISOString().slice(0, 10);

export const AddNewProjectView: React.FC<AddNewProjectViewProps> = ({
  editingProjectId,
  onCancelEdit,
  onSavedProject,
  onDeleteProject,
}) => {
  const [mode, setMode] = useState<'excel' | 'form'>(editingProjectId ? 'form' : 'excel');
  const [loadingInit, setLoadingInit] = useState(false);
  const [saving, setSaving] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [notice, setNotice] = useState<string | null>(null);
  const [deleteModalOpen, setDeleteModalOpen] = useState(false);

  // General Info
  const [projectCode, setProjectCode] = useState('');
  const [title, setTitle] = useState('');
  const [client, setClient] = useState('');
  const [projectManager, setProjectManager] = useState('');
  const [year, setYear] = useState(2026);
  const [signatureDate, setSignatureDate] = useState(todayIso());
  const [startDate, setStartDate] = useState(todayIso());
  const [endDate, setEndDate] = useState(todayIso());
  const [contractDurationDays, setContractDurationDays] = useState(365);
  const [durationMonths, setDurationMonths] = useState(12);
  const [contractAmount, setContractAmount] = useState(0);
  const [billedAmount, setBilledAmount] = useState(0);
  const [progress, setProgress] = useState(0);
  const [status, setStatus] = useState<ProjectStatus>('En cours');
  const [sector, setSector] = useState('Environnement & Ingénierie');
  const [currency, setCurrency] = useState('TND');
  const [currentPhaseNumber, setCurrentPhaseNumber] = useState(1);
  const [currentPhaseStatus, setCurrentPhaseStatus] = useState('En cours');
  const [phaseProgressText, setPhaseProgressText] = useState('');
  const [lastDeliveryDate, setLastDeliveryDate] = useState('');
  const [penaltyAmount, setPenaltyAmount] = useState(0);
  const [sourceType, setSourceType] = useState<'seed' | 'excel' | 'manual'>('manual');

  // Child collections
  const [phases, setPhases] = useState<Phase[]>([]);
  const [tasks, setTasks] = useState<Task[]>([]);
  const [experts, setExperts] = useState<Expert[]>([]);
  const [assignments, setAssignments] = useState<Assignment[]>([]);
  const [hrEntries, setHrEntries] = useState<HrEntry[]>([]);
  const [hrControls, setHrControls] = useState<HrControl[]>([]);
  const [quotes, setQuotes] = useState<Quote[]>([]);

  // Power BI association
  const [pbixFile, setPbixFile] = useState<File | null>(null);
  const [existingPbixName, setExistingPbixName] = useState<string>('');
  const [workspaceId, setWorkspaceId] = useState('');
  const [reportId, setReportId] = useState('');
  const [embedUrl, setEmbedUrl] = useState('');

  // Excel import state
  const [excelFile, setExcelFile] = useState<File | null>(null);
  const [excelPreview, setExcelPreview] = useState<ExcelParseResponse | null>(null);
  const [excelOverwrite, setExcelOverwrite] = useState(true);
  const [importingExcel, setImportingExcel] = useState(false);

  const applyPayloadToForm = (payload: ProjectInputPayload, preserveCode?: string) => {
    const p = payload.project;
    setProjectCode(preserveCode || p.projectCode);
    setTitle(p.title);
    setClient(p.client);
    setProjectManager(p.projectManager);
    setYear(p.year);
    setSignatureDate(p.signatureDate || p.startDate);
    setStartDate(p.startDate);
    setEndDate(p.endDate);
    setContractDurationDays(p.contractDurationDays);
    setDurationMonths(p.durationMonths);
    setContractAmount(p.contractAmount);
    setBilledAmount(p.billedAmount);
    setProgress(p.progress);
    setStatus(p.status);
    setSector(p.sector);
    setCurrency(p.currency);
    setCurrentPhaseNumber(p.currentPhaseNumber);
    setCurrentPhaseStatus(p.currentPhaseStatus);
    setPhaseProgressText(p.phaseProgressText ?? '');
    setLastDeliveryDate(p.lastDeliveryDate ?? '');
    setPenaltyAmount(p.penaltyAmount ?? 0);
    setSourceType(p.sourceType || 'excel');
    setPhases(payload.phases);
    setTasks(payload.tasks);
    setExperts(payload.experts);
    setAssignments(payload.assignments);
    setHrEntries(payload.hrEntries);
    setHrControls(payload.hrControls);
    setQuotes(payload.quotes ?? []);
  };

  useEffect(() => {
    setError(null);
    setNotice(null);
    setExcelFile(null);
    setExcelPreview(null);

    if (!editingProjectId) {
      setMode('excel');
      setProjectCode('');
      setTitle('');
      setClient('');
      setProjectManager('');
      setYear(2026);
      setSignatureDate(todayIso());
      setStartDate(todayIso());
      setEndDate(todayIso());
      setContractDurationDays(365);
      setDurationMonths(12);
      setContractAmount(0);
      setBilledAmount(0);
      setProgress(0);
      setStatus('En cours');
      setSector('Environnement & Ingénierie');
      setCurrency('TND');
      setCurrentPhaseNumber(1);
      setCurrentPhaseStatus('En cours');
      setPhaseProgressText('');
      setLastDeliveryDate('');
      setPenaltyAmount(0);
      setSourceType('manual');
      setPhases([
        {
          code: 'Phase A',
          title: 'Phase A — Études Préliminaires',
          startDate: todayIso(),
          endDate: todayIso(),
          durationDays: 60,
          progress: 0,
          delayDays: 0,
          status: 'Non démarré',
        },
      ]);
      setTasks([]);
      setExperts([]);
      setAssignments([]);
      setHrEntries([]);
      setHrControls([]);
      setQuotes([]);
      setPbixFile(null);
      setExistingPbixName('');
      setWorkspaceId('');
      setReportId('');
      setEmbedUrl('');
      return;
    }

    setMode('form');
    setLoadingInit(true);
    fetchProjectBundle(editingProjectId)
      .then((bundle) => {
        const p = bundle.project;
        setProjectCode(p.projectCode);
        setTitle(p.title);
        setClient(p.client);
        setProjectManager(p.projectManager);
        setYear(p.year);
        setSignatureDate(p.signatureDate);
        setStartDate(p.startDate);
        setEndDate(p.endDate);
        setContractDurationDays(p.contractDurationDays);
        setDurationMonths(p.durationMonths);
        setContractAmount(p.contractAmount);
        setBilledAmount(p.billedAmount);
        setProgress(p.progress);
        setStatus(p.status);
        setSector(p.sector);
        setCurrency(p.currency);
        setCurrentPhaseNumber(p.currentPhaseNumber);
        setCurrentPhaseStatus(p.currentPhaseStatus);
        setPhaseProgressText(p.phaseProgressText ?? '');
        setLastDeliveryDate(p.lastDeliveryDate ?? '');
        setPenaltyAmount(p.penaltyAmount ?? 0);
        setSourceType(p.sourceType);
        setPhases(bundle.phases);
        setTasks(bundle.tasks);
        setExperts(bundle.experts);
        setAssignments(bundle.assignments);
        setHrEntries(bundle.hrEntries);
        setHrControls(bundle.hrControls);
        setQuotes(bundle.quotes ?? []);
        setPbixFile(null);
        setExistingPbixName(bundle.pbixReport?.fileName || '');
        setWorkspaceId(bundle.pbixReport?.workspaceId || '');
        setReportId(bundle.pbixReport?.reportId || '');
        setEmbedUrl(bundle.pbixReport?.embedUrl || '');
      })
      .catch((err) => {
        setError(formatUiError(err, 'Erreur lors du chargement du projet.'));
      })
      .finally(() => setLoadingInit(false));
  }, [editingProjectId]);

  const handleSyncAssignmentsFromTasks = () => {
    const existingKeys = new Set(assignments.map((a) => `${a.expertName}::${a.taskCode}`));
    const generated: Assignment[] = tasks
      .filter((t) => !existingKeys.has(`${t.owner || projectManager}::${t.code}`))
      .map((t) => ({
        expertName: t.owner || projectManager || 'Chef de projet',
        positionCode: experts.find((ex) => ex.name === t.owner)?.role || 'Expert',
        phaseCode: t.phaseCode,
        taskCode: t.code,
        taskLabel: `${t.code} – ${t.description}`,
        activityType: t.activityType,
        status: t.status,
        interventionDays: t.durationDays,
        workloadPct: 60,
      }));
    if (generated.length > 0) {
      setAssignments((prev) => [...prev, ...generated]);
      setNotice(`${generated.length} affectation(s) ajoutée(s) depuis le planning.`);
    }
  };

  const handleSubmitForm = async (e: React.FormEvent) => {
    e.preventDefault();
    setError(null);
    setSaving(true);

    const derivedAssignments: Assignment[] =
      assignments.length > 0
        ? assignments
        : tasks.map((t) => ({
            expertName: t.owner || projectManager,
            positionCode: experts.find((ex) => ex.name === t.owner)?.role || 'Chef de projet',
            phaseCode: t.phaseCode,
            taskCode: t.code,
            taskLabel: `${t.code} – ${t.description}`,
            activityType: t.activityType,
            status: t.status,
            interventionDays: t.durationDays,
            workloadPct: 60,
          }));

    const derivedHrEntries: HrEntry[] =
      hrEntries.length > 0
        ? hrEntries
        : experts.map((ex, idx) => {
            const months = ex.expertMonths || Math.round((ex.plannedDays / 20) * 10) / 10 || 1;
            const rate = ex.monthlyRate || 17550;
            const rem = Math.round(months * rate);
            return {
              expertName: ex.name,
              role: ex.role,
              month: `${year}-0${(idx % 9) + 1}`,
              taskCode: tasks[idx]?.code || `T${idx + 1}`,
              taskTitle: tasks[idx]?.description || `Tâche ${idx + 1} – ${ex.role}`,
              expertMonths: months,
              monthlyRate: rate,
              remunerationHt: rem,
              budgetHt: Math.round(rem * 1.25),
              plannedHours: ex.plannedDays * 8,
              actualHours: ex.actualDays * 8,
              cost: rem,
            };
          });

    const derivedHrControls: HrControl[] =
      hrControls.length > 0
        ? hrControls
        : experts.map((ex) => ({
            period: String(year),
            expertName: ex.name,
            role: ex.role,
            budgetedDays: ex.plannedDays,
            consumedDays: ex.actualDays,
            remainingDays: Math.max(ex.plannedDays - ex.actualDays, 0),
            variancePct:
              ex.plannedDays > 0 ? Math.round(((ex.actualDays - ex.plannedDays) / ex.plannedDays) * 100) : 0,
            alertLevel: ex.actualDays > ex.plannedDays ? 'Dépassement' : 'Normal',
          }));

    const payload: ProjectInputPayload = {
      project: {
        projectCode: projectCode.trim(),
        title: title.trim(),
        client: client.trim(),
        projectManager: projectManager.trim(),
        year: Number(year) || 2026,
        signatureDate: signatureDate || startDate,
        startDate,
        endDate,
        contractDurationDays: Number(contractDurationDays) || 0,
        durationMonths: Number(durationMonths) || 12,
        contractAmount: Number(contractAmount) || 0,
        billedAmount: Number(billedAmount) || 0,
        progress: Math.min(100, Math.max(0, Number(progress) || 0)),
        status,
        sector: sector.trim() || 'Environnement & Ingénierie',
        currency: currency.trim() || 'TND',
        currentPhaseNumber: Number(currentPhaseNumber) || 0,
        currentPhaseStatus: currentPhaseStatus.trim() || status,
        ...(phaseProgressText.trim() ? { phaseProgressText: phaseProgressText.trim() } : {}),
        ...(lastDeliveryDate ? { lastDeliveryDate } : {}),
        penaltyAmount: Math.max(0, Number(penaltyAmount) || 0),
        sourceType: editingProjectId ? sourceType : 'manual',
      },
      phases,
      tasks,
      experts,
      assignments: derivedAssignments,
      hrEntries: derivedHrEntries,
      hrControls: derivedHrControls,
      quotes,
    };

    try {
      const saved = editingProjectId
        ? await updateProject(editingProjectId, payload)
        : await createProject(payload);

      if (pbixFile) {
        await uploadPbixFile(saved.project.id, pbixFile, {
          workspaceId,
          reportId,
          embedUrl,
        });
      } else if (workspaceId || reportId || embedUrl) {
        await updatePbixConfig(saved.project.id, {
          embedMode: workspaceId && reportId ? 'powerbi_service' : 'native_bi',
          workspaceId,
          reportId,
          embedUrl,
        });
      }

      await onSavedProject(saved.project.id);
    } catch (err) {
      setError(formatUiError(err, "Erreur lors de l'enregistrement."));
    } finally {
      setSaving(false);
    }
  };

  const handleSelectExcel = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setExcelFile(file);
    setExcelPreview(null);
    setError(null);
    setNotice(null);
    try {
      const parsed = await parseExcelFile(file);
      setExcelPreview(parsed);
    } catch (err) {
      setError(formatUiError(err, 'Erreur lors de la lecture du fichier Excel.'));
    }
  };

  const handleConfirmExcelImport = async () => {
    if (!excelFile) return;
    setImportingExcel(true);
    setError(null);
    try {
      const res = await importExcelFile(excelFile, excelOverwrite);
      await onSavedProject(res.bundle.project.id);
    } catch (err) {
      setError(formatUiError(err, "Erreur lors de l'importation Excel."));
    } finally {
      setImportingExcel(false);
    }
  };

  const handleApplyExcelToEditor = () => {
    if (!excelPreview?.valid || !excelPreview.payload) return;
    applyPayloadToForm(excelPreview.payload, editingProjectId ? projectCode : undefined);
    setMode('form');
    setNotice('Données Excel chargées dans le formulaire. Vérifiez puis enregistrez.');
  };

  if (loadingInit) {
    return <div className="h-96 bg-white border border-slate-200 rounded-xl animate-pulse" />;
  }

  return (
    <div className="space-y-6 max-w-6xl">
      {/* Mode Switcher */}
      <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-4">
        <div>
          <h2 className="font-display text-xl font-bold text-[#00346A]">
            {editingProjectId ? `Modifier le projet ${projectCode}` : 'Ajouter un nouveau projet'}
          </h2>
          <p className="text-xs text-slate-500 mt-0.5">
            {editingProjectId
              ? 'Modifiez directement les données du projet ou rechargez un classeur Excel (.xlsx) mis à jour.'
              : 'Importez un fichier Excel (.xlsx) pour générer le dashboard complet ou saisissez les données manuellement.'}
          </p>
        </div>

        <div className="flex items-center gap-2 self-start">
          {editingProjectId && (
            <>
              <button
                type="button"
                onClick={() => void exportProjectExcel(editingProjectId, projectCode || 'projet')}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-[#004890] bg-blue-50 hover:bg-blue-100 rounded-lg transition-colors whitespace-nowrap cursor-pointer"
              >
                <Download className="w-3.5 h-3.5" />
                <span>Exporter Excel</span>
              </button>
              {onDeleteProject && (
                <button
                  type="button"
                  onClick={() => setDeleteModalOpen(true)}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-red-700 bg-red-50 border border-red-200 hover:bg-red-100 rounded-lg transition-colors whitespace-nowrap cursor-pointer"
                >
                  <Trash2 className="w-3.5 h-3.5" />
                  <span>Supprimer</span>
                </button>
              )}
            </>
          )}
          {!editingProjectId && (
            <div className="flex items-center gap-1 p-1 bg-slate-200/70 rounded-lg">
              <button
                type="button"
                onClick={() => setMode('excel')}
                className={`px-3.5 py-1.5 text-xs font-semibold rounded-md transition-colors whitespace-nowrap cursor-pointer ${
                  mode === 'excel' ? 'bg-[#0A5C2B] text-white shadow-xs' : 'text-slate-600 hover:text-[#00346A]'
                }`}
              >
                Import Excel (.xlsx)
              </button>
              <button
                type="button"
                onClick={() => setMode('form')}
                className={`px-3.5 py-1.5 text-xs font-semibold rounded-md transition-colors whitespace-nowrap cursor-pointer ${
                  mode === 'form' ? 'bg-[#004890] text-white shadow-xs' : 'text-slate-600 hover:text-[#00346A]'
                }`}
              >
                Formulaire structuré
              </button>
            </div>
          )}
        </div>
      </div>

      {error && (
        <div role="alert" className="p-4 bg-red-50 border border-red-200 rounded-xl text-sm text-red-700">
          {error}
        </div>
      )}

      {notice && (
        <div className="p-3.5 bg-green-50 border border-[#6BB832]/40 rounded-xl text-xs font-medium text-[#0A5C2B]">
          {notice}
        </div>
      )}

      {/* EXCEL IMPORT MODE (New project OR quick Excel reload inside Edit mode) */}
      {(mode === 'excel' || editingProjectId !== null) && (
        <div className="bg-white border border-slate-200 rounded-xl p-6 space-y-5">
          <div className="flex flex-col md:flex-row md:items-center justify-between gap-4 pb-4 border-b border-slate-200">
            <div>
              <h3 className="font-display text-base font-semibold text-[#00346A]">
                {editingProjectId
                  ? 'Mettre à jour ce projet depuis un fichier Excel (.xlsx) — optionnel'
                  : 'Importer un projet depuis un fichier Excel (.xlsx)'}
              </h3>
              <p className="text-xs text-slate-500 mt-1">
                Feuilles prises en charge :{' '}
                <span className="font-mono text-slate-700">
                  Projet, Pénalités, Phases, Planning, Experts, Affectations, RH, Contrôle RH, Devis
                </span>{' '}
                (ou feuille unique synthétique).
              </p>
            </div>
            <button
              type="button"
              onClick={() => void downloadExcelTemplate()}
              className="inline-flex items-center gap-2 px-3.5 py-2 text-xs font-medium text-[#004890] bg-blue-50 hover:bg-blue-100 rounded-lg transition-colors whitespace-nowrap shrink-0 cursor-pointer"
            >
              <Download className="w-4 h-4" />
              <span>Télécharger le modèle Excel (.xlsx)</span>
            </button>
          </div>

          <label className="block border-2 border-dashed border-slate-300 hover:border-[#6BB832] rounded-xl p-6 text-center cursor-pointer transition-colors bg-slate-50/50">
            <FileSpreadsheet className="w-8 h-8 text-[#0A5C2B] mx-auto" />
            <div className="mt-2.5 text-sm font-medium text-slate-900">
              {excelFile ? excelFile.name : 'Sélectionner un fichier Excel (.xlsx)'}
            </div>
            <div className="mt-1 text-xs text-slate-500">
              Génération automatique des 5 vues Power BI : Sommaire, Gantt, Arborescence, Ressources humaines, Analyse financière.
            </div>
            <input type="file" accept=".xlsx" onChange={handleSelectExcel} className="hidden" />
          </label>

          {excelPreview && (
            <div className="space-y-4 pt-1">
              <div className="flex flex-wrap items-center gap-2 text-xs text-slate-600">
                <span className="font-medium text-slate-900">Feuilles détectées :</span>
                <span className="font-mono">{excelPreview.detectedSheets.join(' · ')}</span>
              </div>

              {!excelPreview.valid && (
                <div className="p-4 bg-red-50 border border-red-200 rounded-lg space-y-1 text-xs text-red-700">
                  <div className="font-semibold">Erreurs de validation :</div>
                  {excelPreview.errors.map((errMsg, i) => (
                    <div key={i}>{errMsg}</div>
                  ))}
                </div>
              )}

              {excelPreview.warnings.length > 0 && (
                <div className="p-3.5 bg-amber-50 border border-amber-200 rounded-lg space-y-1 text-xs text-amber-800">
                  {excelPreview.warnings.map((w, i) => (
                    <div key={i}>{w}</div>
                  ))}
                </div>
              )}

              {excelPreview.valid && excelPreview.payload && (
                <div className="p-5 bg-slate-50 border border-slate-200 rounded-xl space-y-4">
                  <div className="flex items-center gap-2 text-sm font-semibold text-[#0A5C2B]">
                    <CheckCircle2 className="w-4 h-4" />
                    <span>Classeur valide — Prêt à être importé</span>
                  </div>

                  <div className="grid grid-cols-2 md:grid-cols-4 gap-4 text-xs">
                    <div>
                      <div className="text-slate-500">Project ID</div>
                      <div className="font-mono font-semibold text-slate-900 mt-0.5">
                        {excelPreview.payload.project.projectCode}
                      </div>
                    </div>
                    <div>
                      <div className="text-slate-500">Intitulé</div>
                      <div className="font-medium text-slate-900 mt-0.5 truncate">
                        {excelPreview.payload.project.title}
                      </div>
                    </div>
                    <div>
                      <div className="text-slate-500">Client</div>
                      <div className="font-medium text-slate-900 mt-0.5">{excelPreview.payload.project.client}</div>
                    </div>
                    <div>
                      <div className="text-slate-500">Chef de projet</div>
                      <div className="font-medium text-slate-900 mt-0.5">
                        {excelPreview.payload.project.projectManager}
                      </div>
                    </div>
                    <div>
                      <div className="text-slate-500">Phases</div>
                      <div className="font-mono font-semibold text-slate-900 mt-0.5 tabular-nums">
                        {excelPreview.payload.phases.length}
                      </div>
                    </div>
                    <div>
                      <div className="text-slate-500">Tâches / Jalons</div>
                      <div className="font-mono font-semibold text-slate-900 mt-0.5 tabular-nums">
                        {excelPreview.payload.tasks.length}
                      </div>
                    </div>
                    <div>
                      <div className="text-slate-500">Experts</div>
                      <div className="font-mono font-semibold text-slate-900 mt-0.5 tabular-nums">
                        {excelPreview.payload.experts.length}
                      </div>
                    </div>
                    <div>
                      <div className="text-slate-500">Lignes RH</div>
                      <div className="font-mono font-semibold text-slate-900 mt-0.5 tabular-nums">
                        {excelPreview.payload.hrEntries.length}
                      </div>
                    </div>
                    <div>
                      <div className="text-slate-500">Devis labos</div>
                      <div className="font-mono font-semibold text-slate-900 mt-0.5 tabular-nums">
                        {excelPreview.payload.quotes?.length ?? 0}
                      </div>
                    </div>
                  </div>

                  <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3 pt-2">
                    <label className="inline-flex items-center gap-2 text-xs text-slate-700 cursor-pointer">
                      <input
                        type="checkbox"
                        checked={excelOverwrite}
                        onChange={(e) => setExcelOverwrite(e.target.checked)}
                        className="rounded border-slate-300 text-[#004890] focus:ring-[#004890]"
                      />
                      <span>Mettre à jour si le Project ID existe déjà</span>
                    </label>

                    <div className="flex flex-wrap items-center gap-2">
                      <button
                        type="button"
                        onClick={handleApplyExcelToEditor}
                        className="inline-flex items-center gap-1.5 px-3.5 py-2 bg-white border border-slate-300 hover:bg-slate-100 text-slate-800 text-xs font-semibold rounded-lg transition-colors whitespace-nowrap cursor-pointer"
                      >
                        <RefreshCw className="w-3.5 h-3.5" />
                        <span>Charger dans l’éditeur</span>
                      </button>

                      {!editingProjectId && (
                        <button
                          type="button"
                          disabled={importingExcel}
                          onClick={handleConfirmExcelImport}
                          className="inline-flex items-center gap-2 px-4 py-2 bg-[#0A5C2B] hover:bg-[#084A22] disabled:bg-slate-300 text-white text-xs font-semibold rounded-lg transition-colors whitespace-nowrap cursor-pointer"
                        >
                          <Upload className="w-4 h-4" />
                          <span>{importingExcel ? 'Importation...' : 'Importer & ouvrir le dashboard'}</span>
                        </button>
                      )}
                    </div>
                  </div>
                </div>
              )}
            </div>
          )}
        </div>
      )}

      {/* STRUCTURED FORM MODE */}
      {mode === 'form' && (
        <form onSubmit={handleSubmitForm} className="space-y-6">
          {/* 1. Informations générales */}
          <section className="bg-white border border-slate-200 rounded-xl p-6 space-y-4">
            <h3 className="font-display text-base font-semibold text-[#00346A]">1. Informations générales</h3>

            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">Project ID *</label>
                <input
                  type="text"
                  required
                  value={projectCode}
                  onChange={(e) => setProjectCode(e.target.value)}
                  placeholder="ex. 405-26"
                  className="w-full px-3 py-2 text-sm font-mono bg-white border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-[#004890]"
                />
              </div>

              <div className="sm:col-span-2 lg:col-span-3">
                <label className="block text-xs font-medium text-slate-700 mb-1">Intitulé / Objet *</label>
                <input
                  type="text"
                  required
                  value={title}
                  onChange={(e) => setTitle(e.target.value)}
                  placeholder="Intitulé complet de la mission"
                  className="w-full px-3 py-2 text-sm bg-white border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-[#004890]"
                />
              </div>

              <div className="sm:col-span-2">
                <label className="block text-xs font-medium text-slate-700 mb-1">Client *</label>
                <input
                  type="text"
                  required
                  value={client}
                  onChange={(e) => setClient(e.target.value)}
                  placeholder="ex. ONAS, ANGed, CPG..."
                  className="w-full px-3 py-2 text-sm bg-white border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-[#004890]"
                />
              </div>

              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">Chef de projet *</label>
                <input
                  type="text"
                  required
                  value={projectManager}
                  onChange={(e) => setProjectManager(e.target.value)}
                  placeholder="Nom du chef de projet"
                  className="w-full px-3 py-2 text-sm bg-white border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-[#004890]"
                />
              </div>

              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">Statut global</label>
                <select
                  value={status}
                  onChange={(e) => setStatus(e.target.value as ProjectStatus)}
                  className="w-full px-3 py-2 text-sm bg-white border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-[#004890]"
                >
                  <option value="En cours">En cours</option>
                  <option value="Non démarré">Non démarré</option>
                  <option value="Achevé">Achevé</option>
                  <option value="En retard">En retard</option>
                </select>
              </div>

              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">Secteur</label>
                <input
                  type="text"
                  value={sector}
                  onChange={(e) => setSector(e.target.value)}
                  className="w-full px-3 py-2 text-sm bg-white border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-[#004890]"
                />
              </div>

              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">Année</label>
                <input
                  type="number"
                  value={year}
                  onChange={(e) => setYear(Number(e.target.value))}
                  className="w-full px-3 py-2 text-sm font-mono tabular-nums bg-white border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-[#004890]"
                />
              </div>

              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">Phase en cours (N°)</label>
                <input
                  type="number"
                  min={0}
                  value={currentPhaseNumber}
                  onChange={(e) => setCurrentPhaseNumber(Number(e.target.value))}
                  className="w-full px-3 py-2 text-sm font-mono tabular-nums bg-white border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-[#004890]"
                />
              </div>

              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">Statut phase courante</label>
                <input
                  type="text"
                  value={currentPhaseStatus}
                  onChange={(e) => setCurrentPhaseStatus(e.target.value)}
                  placeholder="ex. En cours, Livrable remis..."
                  className="w-full px-3 py-2 text-sm bg-white border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-[#004890]"
                />
              </div>

              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">Date de signature</label>
                <input
                  type="date"
                  value={signatureDate}
                  onChange={(e) => setSignatureDate(e.target.value)}
                  className="w-full px-3 py-2 text-sm font-mono bg-white border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-[#004890]"
                />
              </div>

              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">Date de début *</label>
                <input
                  type="date"
                  required
                  value={startDate}
                  onChange={(e) => setStartDate(e.target.value)}
                  className="w-full px-3 py-2 text-sm font-mono bg-white border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-[#004890]"
                />
              </div>

              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">Date de fin *</label>
                <input
                  type="date"
                  required
                  value={endDate}
                  onChange={(e) => setEndDate(e.target.value)}
                  className="w-full px-3 py-2 text-sm font-mono bg-white border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-[#004890]"
                />
              </div>

              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">Durée (mois)</label>
                <input
                  type="number"
                  min={1}
                  value={durationMonths}
                  onChange={(e) => setDurationMonths(Number(e.target.value))}
                  className="w-full px-3 py-2 text-sm font-mono tabular-nums bg-white border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-[#004890]"
                />
              </div>

              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">Montant contractuel</label>
                <input
                  type="number"
                  min={0}
                  step="any"
                  value={contractAmount}
                  onChange={(e) => setContractAmount(Number(e.target.value))}
                  className="w-full px-3 py-2 text-sm font-mono tabular-nums bg-white border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-[#004890]"
                />
              </div>

              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">Montant facturé</label>
                <input
                  type="number"
                  min={0}
                  step="any"
                  value={billedAmount}
                  onChange={(e) => setBilledAmount(Number(e.target.value))}
                  className="w-full px-3 py-2 text-sm font-mono tabular-nums bg-white border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-[#004890]"
                />
              </div>

              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">Montant de pénalité HT</label>
                <input
                  type="number"
                  min={0}
                  step="any"
                  value={penaltyAmount}
                  onChange={(e) => setPenaltyAmount(Number(e.target.value))}
                  className="w-full px-3 py-2 text-sm font-mono tabular-nums bg-white border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-[#004890]"
                />
              </div>

              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">Avancement (%)</label>
                <input
                  type="number"
                  min={0}
                  max={100}
                  step="any"
                  value={progress}
                  onChange={(e) => setProgress(Number(e.target.value))}
                  className="w-full px-3 py-2 text-sm font-mono tabular-nums bg-white border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-[#004890]"
                />
              </div>

              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">Devise</label>
                <select
                  value={currency}
                  onChange={(e) => setCurrency(e.target.value)}
                  className="w-full px-3 py-2 text-sm font-mono bg-white border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-[#004890]"
                >
                  <option value="TND">TND</option>
                  <option value="MAD">MAD</option>
                  <option value="EUR">EUR</option>
                  <option value="USD">USD</option>
                </select>
              </div>

              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">Dernière date de remise</label>
                <input
                  type="date"
                  value={lastDeliveryDate}
                  onChange={(e) => setLastDeliveryDate(e.target.value)}
                  className="w-full px-3 py-2 text-sm font-mono bg-white border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-[#004890]"
                />
              </div>

              <div className="sm:col-span-2 lg:col-span-3">
                <label className="block text-xs font-medium text-slate-700 mb-1">Avancement de la phase</label>
                <input
                  type="text"
                  value={phaseProgressText}
                  onChange={(e) => setPhaseProgressText(e.target.value)}
                  placeholder="ex. Phase 1 : rapport minute remis le 03/12/2026, en attente du retour de l'ONTH"
                  className="w-full px-3 py-2 text-sm bg-white border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-[#004890]"
                />
              </div>
            </div>
          </section>

          {/* 2. Gestion des phases */}
          <section className="bg-white border border-slate-200 rounded-xl p-6 space-y-4">
            <div className="flex items-center justify-between gap-2">
              <h3 className="font-display text-base font-semibold text-[#00346A]">2. Gestion des phases</h3>
              <button
                type="button"
                onClick={() =>
                  setPhases((prev) => [
                    ...prev,
                    {
                      code: `Phase ${String.fromCharCode(65 + prev.length)}`,
                      title: '',
                      startDate,
                      endDate,
                      durationDays: 30,
                      progress: 0,
                      delayDays: 0,
                      status: 'Non démarré',
                    },
                  ])
                }
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-[#004890] bg-blue-50 hover:bg-blue-100 rounded-lg whitespace-nowrap cursor-pointer"
              >
                <Plus className="w-3.5 h-3.5" />
                <span>Ajouter une phase</span>
              </button>
            </div>

            {phases.length > 0 && (
              <div className="hidden md:grid md:grid-cols-[1fr_2fr_1.15fr_1.15fr_0.65fr_0.65fr_0.65fr_0.95fr_1.35fr] gap-2 text-[11px] font-semibold uppercase tracking-wide text-slate-500 px-0.5">
                <span>Code</span>
                <span>Intitulé</span>
                <span>Début</span>
                <span>Fin</span>
                <span>Avanc.%</span>
                <span>Retard (j)</span>
                <span>Pén. (%)</span>
                <span>Montant HT</span>
                <span className="text-right">Statut</span>
              </div>
            )}

            <div className="space-y-3">
              {phases.map((ph, idx) => (
                <div
                  key={idx}
                  className="space-y-2 pb-3 border-b border-slate-100 last:border-0"
                >
                  <div className="grid grid-cols-1 md:grid-cols-[1fr_2fr_1.15fr_1.15fr_0.65fr_0.65fr_0.65fr_0.95fr_1.35fr] gap-2 items-center">
                    <input
                      type="text"
                      placeholder="Code"
                      value={ph.code}
                      onChange={(e) =>
                        setPhases((prev) => prev.map((item, i) => (i === idx ? { ...item, code: e.target.value } : item)))
                      }
                      className="px-2.5 py-1.5 text-xs font-mono border border-slate-300 rounded-md"
                    />
                    <input
                      type="text"
                      placeholder="Intitulé de la phase"
                      value={ph.title}
                      onChange={(e) =>
                        setPhases((prev) => prev.map((item, i) => (i === idx ? { ...item, title: e.target.value } : item)))
                      }
                      className="px-2.5 py-1.5 text-xs border border-slate-300 rounded-md"
                    />
                    <input
                      type="date"
                      value={ph.startDate}
                      onChange={(e) =>
                        setPhases((prev) =>
                          prev.map((item, i) => (i === idx ? { ...item, startDate: e.target.value } : item))
                        )
                      }
                      className="px-2 py-1.5 text-xs font-mono border border-slate-300 rounded-md"
                    />
                    <input
                      type="date"
                      value={ph.endDate}
                      onChange={(e) =>
                        setPhases((prev) =>
                          prev.map((item, i) => (i === idx ? { ...item, endDate: e.target.value } : item))
                        )
                      }
                      className="px-2 py-1.5 text-xs font-mono border border-slate-300 rounded-md"
                    />
                    <input
                      type="number"
                      min={0}
                      max={100}
                      placeholder="%"
                      value={ph.progress}
                      onChange={(e) =>
                        setPhases((prev) =>
                          prev.map((item, i) => (i === idx ? { ...item, progress: Number(e.target.value) } : item))
                        )
                      }
                      className="px-2 py-1.5 text-xs font-mono tabular-nums border border-slate-300 rounded-md"
                    />
                    <input
                      type="number"
                      min={0}
                      step="any"
                      placeholder="Retard"
                      value={ph.delayDays}
                      onChange={(e) =>
                        setPhases((prev) =>
                          prev.map((item, i) => (i === idx ? { ...item, delayDays: Number(e.target.value) } : item))
                        )
                      }
                      className="px-2 py-1.5 text-xs font-mono tabular-nums border border-slate-300 rounded-md"
                    />
                    <input
                      type="number"
                      min={0}
                      max={100}
                      step="any"
                      placeholder="%"
                      value={ph.grossPenaltyPct ?? ''}
                      onChange={(e) => {
                        const raw = e.target.value;
                        setPhases((prev) =>
                          prev.map((item, i) =>
                            i === idx
                              ? {
                                  ...item,
                                  grossPenaltyPct: raw === '' ? undefined : Number(raw),
                                }
                              : item
                          )
                        );
                      }}
                      className="px-2 py-1.5 text-xs font-mono tabular-nums border border-slate-300 rounded-md"
                    />
                    <input
                      type="number"
                      min={0}
                      step="any"
                      placeholder="HT"
                      value={ph.contractAmountHt ?? ''}
                      onChange={(e) => {
                        const raw = e.target.value;
                        setPhases((prev) =>
                          prev.map((item, i) =>
                            i === idx
                              ? {
                                  ...item,
                                  contractAmountHt: raw === '' ? undefined : Number(raw),
                                }
                              : item
                          )
                        );
                      }}
                      className="px-2 py-1.5 text-xs font-mono tabular-nums border border-slate-300 rounded-md"
                    />
                    <div className="flex items-center gap-1">
                      <select
                        value={ph.status}
                        onChange={(e) =>
                          setPhases((prev) =>
                            prev.map((item, i) =>
                              i === idx ? { ...item, status: e.target.value as TaskStatus } : item
                            )
                          )
                        }
                        className="w-full px-1.5 py-1.5 text-xs border border-slate-300 rounded-md"
                      >
                        <option value="Non démarré">Non démarré</option>
                        <option value="En attente d'OS">En attente d&apos;OS</option>
                        <option value="En cours">En cours</option>
                        <option value="Terminé">Terminé</option>
                        <option value="En retard">En retard</option>
                        <option value="Bloqué">Bloqué</option>
                      </select>
                      <button
                        type="button"
                        onClick={() => setPhases((prev) => prev.filter((_, i) => i !== idx))}
                        aria-label="Supprimer la phase"
                        className="p-1 text-slate-400 hover:text-red-600 shrink-0 cursor-pointer"
                      >
                        <Trash2 className="w-4 h-4" />
                      </button>
                    </div>
                  </div>
                  <div className="grid grid-cols-1 md:grid-cols-12 gap-2 items-center bg-slate-50/70 p-2 rounded-md">
                    <div className="md:col-span-3">
                      <label className="block text-[10px] font-medium text-slate-500 mb-0.5">Livrable</label>
                      <input
                        type="text"
                        placeholder="ex. Livrable 1 – Rapport minute"
                        value={ph.deliverable ?? ''}
                        onChange={(e) =>
                          setPhases((prev) =>
                            prev.map((item, i) =>
                              i === idx ? { ...item, deliverable: e.target.value || undefined } : item
                            )
                          )
                        }
                        className="w-full px-2 py-1 text-xs bg-white border border-slate-300 rounded-md"
                      />
                    </div>
                    <div className="md:col-span-2">
                      <label className="block text-[10px] font-medium text-slate-500 mb-0.5">Date OS</label>
                      <input
                        type="date"
                        value={ph.serviceOrderDate ?? ''}
                        onChange={(e) =>
                          setPhases((prev) =>
                            prev.map((item, i) =>
                              i === idx ? { ...item, serviceOrderDate: e.target.value || undefined } : item
                            )
                          )
                        }
                        className="w-full px-2 py-1 text-xs font-mono bg-white border border-slate-300 rounded-md"
                      />
                    </div>
                    <div className="md:col-span-2">
                      <label className="block text-[10px] font-medium text-slate-500 mb-0.5">Date de remise</label>
                      <input
                        type="date"
                        value={ph.deliveryDate ?? ''}
                        onChange={(e) =>
                          setPhases((prev) =>
                            prev.map((item, i) =>
                              i === idx ? { ...item, deliveryDate: e.target.value || undefined } : item
                            )
                          )
                        }
                        className="w-full px-2 py-1 text-xs font-mono bg-white border border-slate-300 rounded-md"
                      />
                    </div>
                    <div className="md:col-span-2">
                      <label className="block text-[10px] font-medium text-slate-500 mb-0.5">Statut de la remise</label>
                      <input
                        type="text"
                        placeholder="ex. Remis le 03/12/2026"
                        value={ph.deliveryStatus ?? ''}
                        onChange={(e) =>
                          setPhases((prev) =>
                            prev.map((item, i) =>
                              i === idx ? { ...item, deliveryStatus: e.target.value || undefined } : item
                            )
                          )
                        }
                        className="w-full px-2 py-1 text-xs bg-white border border-slate-300 rounded-md"
                      />
                    </div>
                    <div className="md:col-span-3">
                      <label className="block text-[10px] font-medium text-slate-500 mb-0.5">
                        Avancement de la phase
                      </label>
                      <input
                        type="text"
                        placeholder="Note d'avancement"
                        value={ph.phaseProgressText ?? ''}
                        onChange={(e) =>
                          setPhases((prev) =>
                            prev.map((item, i) =>
                              i === idx ? { ...item, phaseProgressText: e.target.value || undefined } : item
                            )
                          )
                        }
                        className="w-full px-2 py-1 text-xs bg-white border border-slate-300 rounded-md"
                      />
                    </div>
                  </div>
                </div>
              ))}
              {phases.length === 0 && <p className="text-xs text-slate-500">Aucune phase ajoutée.</p>}
            </div>
          </section>

          {/* 3. Gestion du planning */}
          <section className="bg-white border border-slate-200 rounded-xl p-6 space-y-4">
            <div className="flex items-center justify-between gap-2">
              <h3 className="font-display text-base font-semibold text-[#00346A]">
                3. Gestion du planning (Gantt : tâches, jalons, livrables)
              </h3>
              <button
                type="button"
                onClick={() =>
                  setTasks((prev) => [
                    ...prev,
                    {
                      code: `T${prev.length + 1}`,
                      phaseCode: phases[0]?.code || 'Phase A',
                      description: '',
                      activityType: 'Tâche',
                      owner: projectManager || 'Chef de projet',
                      startDate,
                      endDate,
                      durationDays: 30,
                      dependencies: '',
                      deliverables: '',
                      status: 'Non démarré',
                      progress: 0,
                    },
                  ])
                }
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-[#004890] bg-blue-50 hover:bg-blue-100 rounded-lg whitespace-nowrap cursor-pointer"
              >
                <Plus className="w-3.5 h-3.5" />
                <span>Ajouter une activité</span>
              </button>
            </div>

            {tasks.length > 0 && (
              <div className="hidden md:grid md:grid-cols-12 gap-2 text-[11px] font-semibold uppercase tracking-wide text-slate-500">
                <span className="col-span-1">Code</span>
                <span className="col-span-1">Phase</span>
                <span className="col-span-1">Type</span>
                <span className="col-span-3">Étiquette / Description</span>
                <span className="col-span-2">Responsable</span>
                <span className="col-span-2">Début / Fin</span>
                <span className="col-span-1">Avanc.%</span>
                <span className="col-span-1 text-right">Statut</span>
              </div>
            )}

            <div className="space-y-2.5">
              {tasks.map((t, idx) => (
                <div
                  key={idx}
                  className="space-y-1.5 pb-2.5 border-b border-slate-100 last:border-0"
                >
                  <div className="grid grid-cols-1 md:grid-cols-12 gap-2 items-center">
                    <input
                      type="text"
                      placeholder="Code"
                      value={t.code}
                      onChange={(e) =>
                        setTasks((prev) => prev.map((item, i) => (i === idx ? { ...item, code: e.target.value } : item)))
                      }
                      className="md:col-span-1 px-2 py-1.5 text-xs font-mono border border-slate-300 rounded-md"
                    />
                    <input
                      type="text"
                      placeholder="Phase"
                      value={t.phaseCode}
                      onChange={(e) =>
                        setTasks((prev) =>
                          prev.map((item, i) => (i === idx ? { ...item, phaseCode: e.target.value } : item))
                        )
                      }
                      className="md:col-span-1 px-2 py-1.5 text-xs font-mono border border-slate-300 rounded-md"
                    />
                    <select
                      value={t.activityType}
                      onChange={(e) =>
                        setTasks((prev) =>
                          prev.map((item, i) =>
                            i === idx ? { ...item, activityType: e.target.value as ActivityType } : item
                          )
                        )
                      }
                      className="md:col-span-1 px-1.5 py-1.5 text-xs border border-slate-300 rounded-md"
                    >
                      <option value="Phase">Phase</option>
                      <option value="Tâche">Tâche</option>
                      <option value="Jalon">Jalon</option>
                      <option value="Validation">Validation</option>
                      <option value="Livrable">Livrable</option>
                    </select>
                    <input
                      type="text"
                      placeholder="Description de la tâche / jalon"
                      value={t.description}
                      onChange={(e) =>
                        setTasks((prev) =>
                          prev.map((item, i) => (i === idx ? { ...item, description: e.target.value } : item))
                        )
                      }
                      className="md:col-span-3 px-2 py-1.5 text-xs border border-slate-300 rounded-md"
                    />
                    <input
                      type="text"
                      placeholder="Responsable"
                      value={t.owner}
                      onChange={(e) =>
                        setTasks((prev) => prev.map((item, i) => (i === idx ? { ...item, owner: e.target.value } : item)))
                      }
                      className="md:col-span-2 px-2 py-1.5 text-xs border border-slate-300 rounded-md"
                    />
                    <div className="md:col-span-2 grid grid-cols-2 gap-1">
                      <input
                        type="date"
                        value={t.startDate}
                        onChange={(e) =>
                          setTasks((prev) =>
                            prev.map((item, i) => (i === idx ? { ...item, startDate: e.target.value } : item))
                          )
                        }
                        className="px-1.5 py-1.5 text-[11px] font-mono border border-slate-300 rounded-md"
                      />
                      <input
                        type="date"
                        value={t.endDate}
                        onChange={(e) =>
                          setTasks((prev) =>
                            prev.map((item, i) => (i === idx ? { ...item, endDate: e.target.value } : item))
                          )
                        }
                        className="px-1.5 py-1.5 text-[11px] font-mono border border-slate-300 rounded-md"
                      />
                    </div>
                    <input
                      type="number"
                      min={0}
                      max={100}
                      placeholder="%"
                      value={t.progress}
                      onChange={(e) =>
                        setTasks((prev) =>
                          prev.map((item, i) => (i === idx ? { ...item, progress: Number(e.target.value) } : item))
                        )
                      }
                      className="md:col-span-1 px-2 py-1.5 text-xs font-mono tabular-nums border border-slate-300 rounded-md"
                    />
                    <div className="md:col-span-1 flex items-center gap-1">
                      <select
                        value={t.status}
                        onChange={(e) =>
                          setTasks((prev) =>
                            prev.map((item, i) =>
                              i === idx ? { ...item, status: e.target.value as TaskStatus } : item
                            )
                          )
                        }
                        className="w-full px-1.5 py-1.5 text-xs border border-slate-300 rounded-md"
                      >
                        <option value="Non démarré">Non démarré</option>
                        <option value="En attente d'OS">En attente d&apos;OS</option>
                        <option value="En cours">En cours</option>
                        <option value="Terminé">Terminé</option>
                        <option value="En retard">En retard</option>
                        <option value="Bloqué">Bloqué</option>
                      </select>
                      <button
                        type="button"
                        onClick={() => setTasks((prev) => prev.filter((_, i) => i !== idx))}
                        aria-label="Supprimer la tâche"
                        className="p-1 text-slate-400 hover:text-red-600 shrink-0 cursor-pointer"
                      >
                        <Trash2 className="w-4 h-4" />
                      </button>
                    </div>
                  </div>
                  <div className="flex items-center gap-2 pl-0 md:pl-2">
                    <label className="text-[10px] font-medium text-slate-500 whitespace-nowrap">
                      Règle de suivi :
                    </label>
                    <input
                      type="text"
                      placeholder="ex. Date fixe : 03/12/2026 ou Conditionné par la recevabilité ONTH"
                      value={t.trackingRule ?? ''}
                      onChange={(e) =>
                        setTasks((prev) =>
                          prev.map((item, i) =>
                            i === idx ? { ...item, trackingRule: e.target.value || undefined } : item
                          )
                        )
                      }
                      className="flex-1 max-w-2xl px-2 py-1 text-xs bg-slate-50/70 border border-slate-200 rounded-md"
                    />
                  </div>
                </div>
              ))}
              {tasks.length === 0 && <p className="text-xs text-slate-500">Aucune tâche ajoutée.</p>}
            </div>
          </section>

          {/* 4. Gestion des experts */}
          <section className="bg-white border border-slate-200 rounded-xl p-6 space-y-4">
            <div className="flex items-center justify-between gap-2">
              <h3 className="font-display text-base font-semibold text-[#00346A]">
                4. Équipe & Experts mobilisés
              </h3>
              <button
                type="button"
                onClick={() =>
                  setExperts((prev) => [
                    ...prev,
                    {
                      name: '',
                      role: 'Expert Technique',
                      positionCode: `EXP-${String(prev.length + 1).padStart(2, '0')}`,
                      dailyRate: 877.5,
                      monthlyRate: 17550,
                      plannedDays: 40,
                      actualDays: 0,
                      expertMonths: 2,
                    },
                  ])
                }
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-[#004890] bg-blue-50 hover:bg-blue-100 rounded-lg whitespace-nowrap cursor-pointer"
              >
                <Plus className="w-3.5 h-3.5" />
                <span>Ajouter un expert</span>
              </button>
            </div>

            {experts.length > 0 && (
              <div className="hidden md:grid md:grid-cols-12 gap-2 text-[11px] font-semibold uppercase tracking-wide text-slate-500">
                <span className="col-span-1">Code</span>
                <span className="col-span-3">Nom de l’expert</span>
                <span className="col-span-3">Poste / Fonction</span>
                <span className="col-span-1">Mois-exp.</span>
                <span className="col-span-2">Taux mensuel</span>
                <span className="col-span-1">J. prévus</span>
                <span className="col-span-1 text-right">J. réels</span>
              </div>
            )}

            <div className="space-y-2.5">
              {experts.map((ex, idx) => (
                <div
                  key={idx}
                  className="grid grid-cols-1 md:grid-cols-12 gap-2 items-center pb-2.5 border-b border-slate-100 last:border-0"
                >
                  <input
                    type="text"
                    placeholder="EXP-01"
                    value={ex.positionCode}
                    onChange={(e) =>
                      setExperts((prev) =>
                        prev.map((item, i) => (i === idx ? { ...item, positionCode: e.target.value } : item))
                      )
                    }
                    className="md:col-span-1 px-2 py-1.5 text-xs font-mono border border-slate-300 rounded-md"
                  />
                  <input
                    type="text"
                    placeholder="Nom de l'expert"
                    value={ex.name}
                    onChange={(e) =>
                      setExperts((prev) => prev.map((item, i) => (i === idx ? { ...item, name: e.target.value } : item)))
                    }
                    className="md:col-span-3 px-2.5 py-1.5 text-xs border border-slate-300 rounded-md"
                  />
                  <input
                    type="text"
                    placeholder="Poste / Fonction"
                    value={ex.role}
                    onChange={(e) =>
                      setExperts((prev) => prev.map((item, i) => (i === idx ? { ...item, role: e.target.value } : item)))
                    }
                    className="md:col-span-3 px-2.5 py-1.5 text-xs border border-slate-300 rounded-md"
                  />
                  <input
                    type="number"
                    min={0}
                    step="0.5"
                    placeholder="Mois"
                    value={ex.expertMonths}
                    onChange={(e) =>
                      setExperts((prev) =>
                        prev.map((item, i) => (i === idx ? { ...item, expertMonths: Number(e.target.value) } : item))
                      )
                    }
                    className="md:col-span-1 px-2 py-1.5 text-xs font-mono tabular-nums border border-slate-300 rounded-md"
                  />
                  <input
                    type="number"
                    min={0}
                    placeholder="Taux mensuel"
                    value={ex.monthlyRate}
                    onChange={(e) =>
                      setExperts((prev) =>
                        prev.map((item, i) => (i === idx ? { ...item, monthlyRate: Number(e.target.value) } : item))
                      )
                    }
                    className="md:col-span-2 px-2.5 py-1.5 text-xs font-mono tabular-nums border border-slate-300 rounded-md"
                  />
                  <input
                    type="number"
                    min={0}
                    value={ex.plannedDays}
                    onChange={(e) =>
                      setExperts((prev) =>
                        prev.map((item, i) => (i === idx ? { ...item, plannedDays: Number(e.target.value) } : item))
                      )
                    }
                    className="md:col-span-1 px-2 py-1.5 text-xs font-mono tabular-nums border border-slate-300 rounded-md"
                  />
                  <div className="md:col-span-1 flex items-center gap-1">
                    <input
                      type="number"
                      min={0}
                      value={ex.actualDays}
                      onChange={(e) =>
                        setExperts((prev) =>
                          prev.map((item, i) => (i === idx ? { ...item, actualDays: Number(e.target.value) } : item))
                        )
                      }
                      className="w-full px-2 py-1.5 text-xs font-mono tabular-nums border border-slate-300 rounded-md"
                    />
                    <button
                      type="button"
                      onClick={() => setExperts((prev) => prev.filter((_, i) => i !== idx))}
                      aria-label="Supprimer l'expert"
                      className="p-1 text-slate-400 hover:text-red-600 shrink-0 cursor-pointer"
                    >
                      <Trash2 className="w-4 h-4" />
                    </button>
                  </div>
                </div>
              ))}
              {experts.length === 0 && <p className="text-xs text-slate-500">Aucun expert ajouté.</p>}
            </div>
          </section>

          {/* 5. Affectations (Arborescence) */}
          <section className="bg-white border border-slate-200 rounded-xl p-6 space-y-4">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <h3 className="font-display text-base font-semibold text-[#00346A]">
                5. Affectations (Arborescence Responsable &gt; Phase &gt; Tâche)
              </h3>
              <div className="flex items-center gap-2">
                {tasks.length > 0 && (
                  <button
                    type="button"
                    onClick={handleSyncAssignmentsFromTasks}
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-[#0A5C2B] bg-green-50 hover:bg-green-100 rounded-lg whitespace-nowrap cursor-pointer"
                  >
                    <RefreshCw className="w-3.5 h-3.5" />
                    <span>Synchroniser depuis Planning</span>
                  </button>
                )}
                <button
                  type="button"
                  onClick={() =>
                    setAssignments((prev) => [
                      ...prev,
                      {
                        expertName: experts[0]?.name || projectManager || 'Responsable',
                        positionCode: experts[0]?.role || 'Chef de projet',
                        phaseCode: phases[0]?.code || 'Phase A',
                        taskCode: tasks[0]?.code || `T${prev.length + 1}`,
                        taskLabel: tasks[0] ? `${tasks[0].code} – ${tasks[0].description}` : '',
                        activityType: 'Tâche',
                        status: 'Non démarré',
                        interventionDays: 10,
                        workloadPct: 50,
                      },
                    ])
                  }
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-[#004890] bg-blue-50 hover:bg-blue-100 rounded-lg whitespace-nowrap cursor-pointer"
                >
                  <Plus className="w-3.5 h-3.5" />
                  <span>Ajouter une affectation</span>
                </button>
              </div>
            </div>

            {assignments.length > 0 && (
              <div className="hidden md:grid md:grid-cols-12 gap-2 text-[11px] font-semibold uppercase tracking-wide text-slate-500">
                <span className="col-span-2">Responsable</span>
                <span className="col-span-2">Poste</span>
                <span className="col-span-2">Phase</span>
                <span className="col-span-1">Code</span>
                <span className="col-span-3">Étiquette tâche</span>
                <span className="col-span-1">Type</span>
                <span className="col-span-1 text-right">Statut</span>
              </div>
            )}

            <div className="space-y-2">
              {assignments.map((a, idx) => (
                <div
                  key={idx}
                  className="grid grid-cols-1 md:grid-cols-12 gap-2 items-center pb-2 border-b border-slate-100 last:border-0"
                >
                  <input
                    type="text"
                    placeholder="Responsable"
                    value={a.expertName}
                    onChange={(e) =>
                      setAssignments((prev) =>
                        prev.map((item, i) => (i === idx ? { ...item, expertName: e.target.value } : item))
                      )
                    }
                    className="md:col-span-2 px-2 py-1.5 text-xs border border-slate-300 rounded-md"
                  />
                  <input
                    type="text"
                    placeholder="Poste"
                    value={a.positionCode}
                    onChange={(e) =>
                      setAssignments((prev) =>
                        prev.map((item, i) => (i === idx ? { ...item, positionCode: e.target.value } : item))
                      )
                    }
                    className="md:col-span-2 px-2 py-1.5 text-xs border border-slate-300 rounded-md"
                  />
                  <input
                    type="text"
                    placeholder="Phase"
                    value={a.phaseCode}
                    onChange={(e) =>
                      setAssignments((prev) =>
                        prev.map((item, i) => (i === idx ? { ...item, phaseCode: e.target.value } : item))
                      )
                    }
                    className="md:col-span-2 px-2 py-1.5 text-xs font-mono border border-slate-300 rounded-md"
                  />
                  <input
                    type="text"
                    placeholder="Code"
                    value={a.taskCode}
                    onChange={(e) =>
                      setAssignments((prev) =>
                        prev.map((item, i) => (i === idx ? { ...item, taskCode: e.target.value } : item))
                      )
                    }
                    className="md:col-span-1 px-2 py-1.5 text-xs font-mono border border-slate-300 rounded-md"
                  />
                  <input
                    type="text"
                    placeholder="Étiquette"
                    value={a.taskLabel}
                    onChange={(e) =>
                      setAssignments((prev) =>
                        prev.map((item, i) => (i === idx ? { ...item, taskLabel: e.target.value } : item))
                      )
                    }
                    className="md:col-span-3 px-2 py-1.5 text-xs border border-slate-300 rounded-md"
                  />
                  <select
                    value={a.activityType}
                    onChange={(e) =>
                      setAssignments((prev) =>
                        prev.map((item, i) =>
                          i === idx ? { ...item, activityType: e.target.value as ActivityType } : item
                        )
                      )
                    }
                    className="md:col-span-1 px-1.5 py-1.5 text-xs border border-slate-300 rounded-md"
                  >
                    <option value="Phase">Phase</option>
                    <option value="Tâche">Tâche</option>
                    <option value="Jalon">Jalon</option>
                    <option value="Validation">Validation</option>
                    <option value="Livrable">Livrable</option>
                  </select>
                  <div className="md:col-span-1 flex items-center gap-1">
                    <select
                      value={a.status}
                      onChange={(e) =>
                        setAssignments((prev) =>
                          prev.map((item, i) => (i === idx ? { ...item, status: e.target.value as TaskStatus } : item))
                        )
                      }
                      className="w-full px-1.5 py-1.5 text-xs border border-slate-300 rounded-md"
                    >
                      <option value="Non démarré">Non démarré</option>
                      <option value="En attente d'OS">En attente d&apos;OS</option>
                      <option value="En cours">En cours</option>
                      <option value="Terminé">Terminé</option>
                      <option value="En retard">En retard</option>
                      <option value="Bloqué">Bloqué</option>
                    </select>
                    <button
                      type="button"
                      onClick={() => setAssignments((prev) => prev.filter((_, i) => i !== idx))}
                      aria-label="Supprimer l'affectation"
                      className="p-1 text-slate-400 hover:text-red-600 shrink-0 cursor-pointer"
                    >
                      <Trash2 className="w-4 h-4" />
                    </button>
                  </div>
                </div>
              ))}
              {assignments.length === 0 && (
                <p className="text-xs text-slate-500">
                  Aucune affectation personnalisée (générées automatiquement depuis le planning lors de l’enregistrement).
                </p>
              )}
            </div>
          </section>

          {/* 6. RH & Budget par tâche */}
          <section className="bg-white border border-slate-200 rounded-xl p-6 space-y-4">
            <div className="flex items-center justify-between gap-2">
              <h3 className="font-display text-base font-semibold text-[#00346A]">
                6. Ressources humaines & Budget par tâche
              </h3>
              <button
                type="button"
                onClick={() =>
                  setHrEntries((prev) => [
                    ...prev,
                    {
                      expertName: experts[0]?.name || projectManager || 'Expert',
                      role: experts[0]?.role || 'Chef de projet',
                      month: `${year}-01`,
                      taskCode: tasks[0]?.code || `T${prev.length + 1}`,
                      taskTitle: tasks[0]?.description || 'Nouvelle tâche budgétaire',
                      expertMonths: 1,
                      monthlyRate: experts[0]?.monthlyRate || 17550,
                      remunerationHt: experts[0]?.monthlyRate || 17550,
                      budgetHt: Math.round((experts[0]?.monthlyRate || 17550) * 1.25),
                      plannedHours: 160,
                      actualHours: 0,
                      cost: experts[0]?.monthlyRate || 17550,
                    },
                  ])
                }
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-[#004890] bg-blue-50 hover:bg-blue-100 rounded-lg whitespace-nowrap cursor-pointer"
              >
                <Plus className="w-3.5 h-3.5" />
                <span>Ajouter une ligne RH</span>
              </button>
            </div>

            {hrEntries.length > 0 && (
              <div className="hidden md:grid md:grid-cols-12 gap-2 text-[11px] font-semibold uppercase tracking-wide text-slate-500">
                <span className="col-span-2">Expert</span>
                <span className="col-span-1">Code T.</span>
                <span className="col-span-3">Intitulé tâche</span>
                <span className="col-span-1">Mois</span>
                <span className="col-span-1">Mois-exp.</span>
                <span className="col-span-1">Taux/mois</span>
                <span className="col-span-1">Rém. HT</span>
                <span className="col-span-2 text-right">Budget HT</span>
              </div>
            )}

            <div className="space-y-2">
              {hrEntries.map((h, idx) => (
                <div
                  key={idx}
                  className="grid grid-cols-1 md:grid-cols-12 gap-2 items-center pb-2 border-b border-slate-100 last:border-0"
                >
                  <input
                    type="text"
                    placeholder="Expert"
                    value={h.expertName}
                    onChange={(e) =>
                      setHrEntries((prev) =>
                        prev.map((item, i) => (i === idx ? { ...item, expertName: e.target.value } : item))
                      )
                    }
                    className="md:col-span-2 px-2 py-1.5 text-xs border border-slate-300 rounded-md"
                  />
                  <input
                    type="text"
                    placeholder="T1"
                    value={h.taskCode}
                    onChange={(e) =>
                      setHrEntries((prev) =>
                        prev.map((item, i) => (i === idx ? { ...item, taskCode: e.target.value } : item))
                      )
                    }
                    className="md:col-span-1 px-2 py-1.5 text-xs font-mono border border-slate-300 rounded-md"
                  />
                  <input
                    type="text"
                    placeholder="Intitulé de la tâche"
                    value={h.taskTitle}
                    onChange={(e) =>
                      setHrEntries((prev) =>
                        prev.map((item, i) => (i === idx ? { ...item, taskTitle: e.target.value } : item))
                      )
                    }
                    className="md:col-span-3 px-2 py-1.5 text-xs border border-slate-300 rounded-md"
                  />
                  <input
                    type="text"
                    placeholder="YYYY-MM"
                    value={h.month}
                    onChange={(e) =>
                      setHrEntries((prev) =>
                        prev.map((item, i) => (i === idx ? { ...item, month: e.target.value } : item))
                      )
                    }
                    className="md:col-span-1 px-2 py-1.5 text-xs font-mono border border-slate-300 rounded-md"
                  />
                  <input
                    type="number"
                    min={0}
                    step="0.25"
                    value={h.expertMonths}
                    onChange={(e) => {
                      const nextMonths = Number(e.target.value);
                      setHrEntries((prev) =>
                        prev.map((item, i) => {
                          if (i !== idx) return item;
                          const rem = Math.round(nextMonths * item.monthlyRate);
                          return {
                            ...item,
                            expertMonths: nextMonths,
                            remunerationHt: rem,
                            cost: rem,
                          };
                        })
                      );
                    }}
                    className="md:col-span-1 px-2 py-1.5 text-xs font-mono tabular-nums border border-slate-300 rounded-md"
                  />
                  <input
                    type="number"
                    min={0}
                    step="any"
                    value={h.monthlyRate}
                    onChange={(e) => {
                      const nextRate = Number(e.target.value);
                      setHrEntries((prev) =>
                        prev.map((item, i) => {
                          if (i !== idx) return item;
                          const rem = Math.round(item.expertMonths * nextRate);
                          return {
                            ...item,
                            monthlyRate: nextRate,
                            remunerationHt: rem,
                            cost: rem,
                          };
                        })
                      );
                    }}
                    className="md:col-span-1 px-2 py-1.5 text-xs font-mono tabular-nums border border-slate-300 rounded-md"
                  />
                  <input
                    type="number"
                    min={0}
                    step="any"
                    value={h.remunerationHt}
                    onChange={(e) => {
                      const val = Number(e.target.value);
                      setHrEntries((prev) =>
                        prev.map((item, i) => (i === idx ? { ...item, remunerationHt: val, cost: val } : item))
                      );
                    }}
                    className="md:col-span-1 px-2 py-1.5 text-xs font-mono tabular-nums border border-slate-300 rounded-md"
                  />
                  <div className="md:col-span-2 flex items-center gap-1">
                    <input
                      type="number"
                      min={0}
                      step="any"
                      value={h.budgetHt}
                      onChange={(e) =>
                        setHrEntries((prev) =>
                          prev.map((item, i) => (i === idx ? { ...item, budgetHt: Number(e.target.value) } : item))
                        )
                      }
                      className="w-full px-2 py-1.5 text-xs font-mono tabular-nums border border-slate-300 rounded-md"
                    />
                    <button
                      type="button"
                      onClick={() => setHrEntries((prev) => prev.filter((_, i) => i !== idx))}
                      aria-label="Supprimer la ligne RH"
                      className="p-1 text-slate-400 hover:text-red-600 shrink-0 cursor-pointer"
                    >
                      <Trash2 className="w-4 h-4" />
                    </button>
                  </div>
                </div>
              ))}
              {hrEntries.length === 0 && (
                <p className="text-xs text-slate-500">
                  Aucune ligne RH saisie (calculée automatiquement à partir des experts si laissée vide).
                </p>
              )}
            </div>
          </section>

          {/* 7. Devis & Analyse financière (Laboratoires) */}
          <section className="bg-white border border-slate-200 rounded-xl p-6 space-y-4">
            <div className="flex items-center justify-between gap-2">
              <h3 className="font-display text-base font-semibold text-[#00346A]">
                7. Devis &amp; Analyse financière (Laboratoires / Sous-traitants)
              </h3>
              <button
                type="button"
                onClick={() => {
                  const defaultDate = todayIso();
                  setQuotes((prev) => [
                    ...prev,
                    {
                      laboratory: '',
                      amountHt: 0,
                      validUntilDate: defaultDate,
                      validityDays: 0,
                      status: 'Valide',
                    },
                  ]);
                }}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-[#004890] bg-blue-50 hover:bg-blue-100 rounded-lg whitespace-nowrap cursor-pointer"
              >
                <Plus className="w-3.5 h-3.5" />
                <span>Ajouter un devis</span>
              </button>
            </div>

            {quotes.length > 0 && (
              <div className="hidden md:grid md:grid-cols-12 gap-2 text-[11px] font-semibold uppercase tracking-wide text-slate-500">
                <span className="col-span-4">Laboratoires</span>
                <span className="col-span-3">Montant Global HT</span>
                <span className="col-span-3">Date limite Validité de l&apos;offre</span>
                <span className="col-span-2 text-right">Statut</span>
              </div>
            )}

            <div className="space-y-2">
              {quotes.map((q, idx) => {
                const now = new Date();
                const todayUtc = Date.UTC(now.getFullYear(), now.getMonth(), now.getDate());
                const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(q.validUntilDate || '');
                const computedDays = m
                  ? Math.round((Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3])) - todayUtc) / 86400000)
                  : (q.validityDays ?? 0);
                const expired = computedDays < 0 || /expir/i.test(q.status ?? '');
                return (
                  <div
                    key={idx}
                    className="grid grid-cols-1 md:grid-cols-12 gap-2 items-center pb-2 border-b border-slate-100 last:border-0"
                  >
                    <input
                      type="text"
                      placeholder="Nom du laboratoire"
                      value={q.laboratory}
                      onChange={(e) =>
                        setQuotes((prev) =>
                          prev.map((item, i) => (i === idx ? { ...item, laboratory: e.target.value } : item))
                        )
                      }
                      className="md:col-span-4 px-2.5 py-1.5 text-xs border border-slate-300 rounded-md"
                    />
                    <input
                      type="number"
                      min={0}
                      step="any"
                      placeholder="Montant HT"
                      value={q.amountHt}
                      onChange={(e) =>
                        setQuotes((prev) =>
                          prev.map((item, i) => (i === idx ? { ...item, amountHt: Number(e.target.value) } : item))
                        )
                      }
                      className="md:col-span-3 px-2.5 py-1.5 text-xs font-mono tabular-nums border border-slate-300 rounded-md"
                    />
                    <input
                      type="date"
                      value={q.validUntilDate}
                      onChange={(e) => {
                        const dateVal = e.target.value;
                        const match = /^(\d{4})-(\d{2})-(\d{2})/.exec(dateVal);
                        const days = match
                          ? Math.round(
                              (Date.UTC(Number(match[1]), Number(match[2]) - 1, Number(match[3])) - todayUtc) / 86400000
                            )
                          : 0;
                        setQuotes((prev) =>
                          prev.map((item, i) =>
                            i === idx
                              ? {
                                  ...item,
                                  validUntilDate: dateVal,
                                  validityDays: days,
                                  status: days < 0 ? 'Expirée' : 'Valide',
                                }
                              : item
                          )
                        );
                      }}
                      className="md:col-span-3 px-2.5 py-1.5 text-xs font-mono border border-slate-300 rounded-md"
                    />
                    <div className="md:col-span-2 flex items-center justify-end gap-2">
                      <span
                        className={`px-2 py-1 text-[11px] font-semibold rounded ${
                          expired ? 'bg-[#F8D7DA] text-[#842029]' : 'bg-[#D9EAD3] text-[#1E4620]'
                        }`}
                      >
                        {expired ? `Expirée (${computedDays} j)` : `Valide (${computedDays} j)`}
                      </span>
                      <button
                        type="button"
                        onClick={() => setQuotes((prev) => prev.filter((_, i) => i !== idx))}
                        aria-label="Supprimer le devis"
                        className="p-1 text-slate-400 hover:text-red-600 shrink-0 cursor-pointer"
                      >
                        <Trash2 className="w-4 h-4" />
                      </button>
                    </div>
                  </div>
                );
              })}
              {quotes.length === 0 && (
                <p className="text-xs text-slate-500">Aucun devis saisi pour ce projet.</p>
              )}
            </div>
          </section>

          {/* 8. Association Power BI */}
          <section className="bg-white border border-slate-200 rounded-xl p-6 space-y-4">
            <h3 className="font-display text-base font-semibold text-[#00346A]">
              8. Association du Dashboard Power BI (.pbix) — optionnel
            </h3>

            <div className="grid grid-cols-1 md:grid-cols-2 gap-5">
              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1.5">
                  Importer ou remplacer le fichier .pbix
                </label>
                <label className="flex items-center justify-between gap-3 px-4 py-3 border border-slate-300 rounded-lg bg-slate-50 hover:bg-slate-100 cursor-pointer">
                  <span className="text-xs text-slate-700 truncate">
                    {pbixFile
                      ? pbixFile.name
                      : existingPbixName
                        ? `Actuel : ${existingPbixName}`
                        : 'Choisir un fichier .pbix...'}
                  </span>
                  <Upload className="w-4 h-4 text-[#004890] shrink-0" />
                  <input
                    type="file"
                    accept=".pbix"
                    onChange={(e) => setPbixFile(e.target.files?.[0] || null)}
                    className="hidden"
                  />
                </label>
              </div>

              <div className="grid grid-cols-2 gap-3">
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">Workspace ID (optionnel)</label>
                  <input
                    type="text"
                    value={workspaceId}
                    onChange={(e) => setWorkspaceId(e.target.value)}
                    placeholder="GUID Power BI Service"
                    className="w-full px-3 py-2 text-xs font-mono bg-white border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-[#004890]"
                  />
                </div>
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">Report ID (optionnel)</label>
                  <input
                    type="text"
                    value={reportId}
                    onChange={(e) => setReportId(e.target.value)}
                    placeholder="GUID Rapport Power BI"
                    className="w-full px-3 py-2 text-xs font-mono bg-white border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-[#004890]"
                  />
                </div>
              </div>
            </div>
          </section>

          <div className="flex items-center justify-end gap-3 pt-2">
            {editingProjectId && (
              <button
                type="button"
                onClick={onCancelEdit}
                className="px-4 py-2.5 text-sm font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-lg whitespace-nowrap cursor-pointer"
              >
                Annuler
              </button>
            )}
            <button
              type="submit"
              disabled={saving}
              className="inline-flex items-center gap-2 px-5 py-2.5 bg-[#004890] hover:bg-[#00346A] disabled:bg-slate-300 text-white text-sm font-semibold rounded-lg transition-colors whitespace-nowrap cursor-pointer"
            >
              <Save className="w-4 h-4" />
              <span>{saving ? 'Enregistrement...' : editingProjectId ? 'Mettre à jour le projet' : 'Enregistrer le projet'}</span>
            </button>
          </div>
        </form>
      )}

      {editingProjectId && onDeleteProject && (
        <DeleteProjectModal
          project={
            deleteModalOpen
              ? {
                  id: editingProjectId,
                  projectCode: projectCode || editingProjectId,
                  title: title || 'Projet',
                  client: client || '-',
                }
              : null
          }
          onClose={() => setDeleteModalOpen(false)}
          onConfirmDelete={onDeleteProject}
        />
      )}
    </div>
  );
};
