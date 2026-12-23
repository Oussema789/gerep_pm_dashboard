import React, { useMemo, useState } from 'react';
import { Download, FileSpreadsheet, FilterX, FolderPlus, Pencil, Trash2 } from 'lucide-react';
import type { PortfolioSummary, Project, ProjectOverviewMeta } from '../types/project.ts';
import { downloadExcelTemplate } from '../services/api.ts';
import { formatCompactK, formatCurrency, getProjectDeliveryDisplay } from '../utils/formatters.ts';
import { GerepLogo } from './GerepLogo.tsx';
import { DeleteProjectModal } from './DeleteProjectModal.tsx';

interface OverviewDashboardProps {
  projects: Project[];
  projectMeta: ProjectOverviewMeta[];
  summary: PortfolioSummary | null;
  loading: boolean;
  onOpenProject: (projectId: string) => void;
  onEditProject: (projectId: string) => void;
  onDeleteProject: (projectId: string) => Promise<void>;
  onAddNewProject: () => void;
  onOpenExcelModal: () => void;
}

export const OverviewDashboard: React.FC<OverviewDashboardProps> = ({
  projects,
  projectMeta,
  loading,
  onOpenProject,
  onEditProject,
  onDeleteProject,
  onAddNewProject,
  onOpenExcelModal,
}) => {
  const [selectedExpert, setSelectedExpert] = useState('ALL');
  const [selectedManager, setSelectedManager] = useState('ALL');
  const [selectedClient, setSelectedClient] = useState('ALL');
  const [selectedProjectCode, setSelectedProjectCode] = useState('ALL');
  const [selectedYear, setSelectedYear] = useState('ALL');
  const [projectToDelete, setProjectToDelete] = useState<Project | null>(null);

  const metaMap = useMemo(() => {
    const map = new Map<string, ProjectOverviewMeta>();
    for (const m of projectMeta) map.set(m.projectId, m);
    return map;
  }, [projectMeta]);

  const allExperts = useMemo(() => {
    const set = new Set<string>();
    for (const m of projectMeta) {
      for (const e of m.experts) set.add(e);
    }
    return Array.from(set).sort();
  }, [projectMeta]);

  const allManagers = useMemo(() => Array.from(new Set(projects.map((p) => p.projectManager))).sort(), [projects]);
  const allClients = useMemo(() => Array.from(new Set(projects.map((p) => p.client))).sort(), [projects]);
  const allYears = useMemo(
    () => Array.from(new Set(projects.map((p) => String(p.year)))).sort((a, b) => Number(a) - Number(b)),
    [projects]
  );

  const filteredProjects = useMemo(() => {
    return projects.filter((p) => {
      if (selectedManager !== 'ALL' && p.projectManager !== selectedManager) return false;
      if (selectedClient !== 'ALL' && p.client !== selectedClient) return false;
      if (selectedProjectCode !== 'ALL' && p.projectCode !== selectedProjectCode) return false;
      if (selectedYear !== 'ALL' && String(p.year) !== selectedYear) return false;
      if (selectedExpert !== 'ALL') {
        const meta = metaMap.get(p.id);
        if (!meta || !meta.experts.includes(selectedExpert)) return false;
      }
      return true;
    });
  }, [projects, selectedManager, selectedClient, selectedProjectCode, selectedYear, selectedExpert, metaMap]);

  const metrics = useMemo(() => {
    const totalProjects = filteredProjects.length;
    const totalClients = new Set(filteredProjects.map((p) => p.client)).size;
    const totalContract = filteredProjects.reduce((acc, p) => acc + p.contractAmount, 0);
    const totalBilled = filteredProjects.reduce((acc, p) => acc + p.billedAmount, 0);
    const totalRemaining = Math.max(totalContract - totalBilled, 0);
    const remainingRatePct = totalContract > 0 ? Math.round((totalRemaining / totalContract) * 100) : 0;

    return {
      totalProjects,
      totalClients,
      totalContract,
      totalBilled,
      totalRemaining,
      remainingRatePct,
    };
  }, [filteredProjects]);

  const hasFilters =
    selectedExpert !== 'ALL' ||
    selectedManager !== 'ALL' ||
    selectedClient !== 'ALL' ||
    selectedProjectCode !== 'ALL' ||
    selectedYear !== 'ALL';

  const resetFilters = () => {
    setSelectedExpert('ALL');
    setSelectedManager('ALL');
    setSelectedClient('ALL');
    setSelectedProjectCode('ALL');
    setSelectedYear('ALL');
  };

  if (loading) {
    return (
      <div className="space-y-4">
        <div className="h-16 bg-white border border-slate-200 rounded-xl animate-pulse" />
        <div className="grid grid-cols-1 lg:grid-cols-[240px_1fr] gap-5">
          <div className="h-[520px] bg-white border border-slate-200 rounded-xl animate-pulse" />
          <div className="h-[520px] bg-white border border-slate-200 rounded-xl animate-pulse" />
        </div>
      </div>
    );
  }

  if (projects.length === 0) {
    return (
      <div className="bg-white border border-slate-200 rounded-xl p-10 sm:p-12 text-center max-w-2xl mx-auto mt-8">
        <div className="flex justify-center">
          <GerepLogo />
        </div>
        <div className="w-12 h-1 bg-[#6BB832] rounded-full mx-auto mt-5" />
        <h2 className="font-display text-xl font-bold text-[#00346A] mt-4">
          Aucun projet dans le portefeuille
        </h2>
        <p className="text-sm text-slate-600 mt-2 max-w-lg mx-auto">
          L’espace est prêt. Importez un classeur Excel (.xlsx) contenant les données de votre projet pour générer
          automatiquement le tableau de bord portefeuille et les 4 vues détaillées (Sommaire, Gantt, Arborescence, RH).
        </p>
        <div className="mt-7 flex flex-wrap items-center justify-center gap-3">
          <button
            type="button"
            onClick={onOpenExcelModal}
            className="inline-flex items-center gap-2 px-4 py-2.5 bg-[#0A5C2B] hover:bg-[#084A22] text-white text-xs font-semibold rounded-lg transition-colors cursor-pointer"
          >
            <FileSpreadsheet className="w-4 h-4" />
            <span>Importer un fichier Excel (.xlsx)</span>
          </button>
          <button
            type="button"
            onClick={() => void downloadExcelTemplate()}
            className="inline-flex items-center gap-2 px-4 py-2.5 bg-white border border-slate-300 text-slate-700 hover:bg-slate-50 text-xs font-semibold rounded-lg transition-colors cursor-pointer"
          >
            <Download className="w-4 h-4 text-[#004890]" />
            <span>Télécharger le modèle (.xlsx)</span>
          </button>
          <button
            type="button"
            onClick={onAddNewProject}
            className="inline-flex items-center gap-2 px-4 py-2.5 bg-[#004890] hover:bg-[#00346A] text-white text-xs font-semibold rounded-lg transition-colors cursor-pointer"
          >
            <FolderPlus className="w-4 h-4" />
            <span>Créer manuellement</span>
          </button>
        </div>
      </div>
    );
  }

  return (
    <div className="space-y-5">
      {/* Power BI Dashboard Header Strip */}
      <div className="bg-white border border-slate-200 rounded-xl px-5 py-3.5 flex flex-col sm:flex-row sm:items-center justify-between gap-4">
        <GerepLogo />
        <h2 className="font-display text-xl sm:text-2xl font-bold text-[#0A5C2B] text-center">
          Dashboard de gestion des projets
        </h2>
        <button
          type="button"
          onClick={onOpenExcelModal}
          className="inline-flex items-center justify-center gap-2 px-3.5 py-2 bg-[#0A5C2B] hover:bg-[#084A22] text-white text-xs font-semibold rounded-lg transition-colors whitespace-nowrap shrink-0 cursor-pointer"
        >
          <FileSpreadsheet className="w-4 h-4" />
          <span>Ajouter via Excel (.xlsx)</span>
        </button>
      </div>

      {/* Main 2-column Power BI Sommaire Layout */}
      <div className="grid grid-cols-1 lg:grid-cols-[248px_1fr] gap-5 items-start">
        {/* Left Slicers & Project Quick-Access Grid */}
        <aside className="space-y-3">
          <div className="bg-white border border-slate-200 rounded-xl p-3 space-y-3">
            <div>
              <label htmlFor="sum-expert" className="block text-xs font-semibold text-slate-700 mb-1">
                Experts
              </label>
              <select
                id="sum-expert"
                value={selectedExpert}
                onChange={(e) => setSelectedExpert(e.target.value)}
                className="w-full px-2.5 py-1.5 text-xs bg-white border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-[#004890]"
              >
                <option value="ALL">Tout</option>
                {allExperts.map((ex) => (
                  <option key={ex} value={ex}>
                    {ex}
                  </option>
                ))}
              </select>
            </div>

            <div>
              <label htmlFor="sum-pm" className="block text-xs font-semibold text-slate-700 mb-1">
                Responsable étude
              </label>
              <select
                id="sum-pm"
                value={selectedManager}
                onChange={(e) => setSelectedManager(e.target.value)}
                className="w-full px-2.5 py-1.5 text-xs bg-white border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-[#004890]"
              >
                <option value="ALL">Tout</option>
                {allManagers.map((pm) => (
                  <option key={pm} value={pm}>
                    {pm}
                  </option>
                ))}
              </select>
            </div>

            <div>
              <label htmlFor="sum-client" className="block text-xs font-semibold text-slate-700 mb-1">
                Client
              </label>
              <select
                id="sum-client"
                value={selectedClient}
                onChange={(e) => setSelectedClient(e.target.value)}
                className="w-full px-2.5 py-1.5 text-xs bg-white border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-[#004890]"
              >
                <option value="ALL">Tout</option>
                {allClients.map((c) => (
                  <option key={c} value={c}>
                    {c}
                  </option>
                ))}
              </select>
            </div>

            <div>
              <label htmlFor="sum-code" className="block text-xs font-semibold text-slate-700 mb-1">
                Project ID
              </label>
              <select
                id="sum-code"
                value={selectedProjectCode}
                onChange={(e) => setSelectedProjectCode(e.target.value)}
                className="w-full px-2.5 py-1.5 text-xs bg-white border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-[#004890]"
              >
                <option value="ALL">Tout</option>
                {projects.map((p) => (
                  <option key={p.id} value={p.projectCode}>
                    {p.projectCode}
                  </option>
                ))}
              </select>
            </div>

            <div>
              <label htmlFor="sum-year" className="block text-xs font-semibold text-slate-700 mb-1">
                Année
              </label>
              <select
                id="sum-year"
                value={selectedYear}
                onChange={(e) => setSelectedYear(e.target.value)}
                className="w-full px-2.5 py-1.5 text-xs bg-white border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-[#004890]"
              >
                <option value="ALL">Tout</option>
                {allYears.map((y) => (
                  <option key={y} value={y}>
                    {y}
                  </option>
                ))}
              </select>
            </div>

            {hasFilters && (
              <button
                type="button"
                onClick={resetFilters}
                className="w-full inline-flex items-center justify-center gap-1.5 px-2.5 py-1.5 text-xs font-medium text-slate-700 bg-slate-100 hover:bg-slate-200 rounded-md cursor-pointer"
              >
                <FilterX className="w-3.5 h-3.5" />
                <span>Réinitialiser les filtres</span>
              </button>
            )}
          </div>

          {/* Accès aux projets button grid */}
          <div className="bg-white border border-slate-200 rounded-xl p-3 space-y-2.5">
            <div className="bg-[#004890] text-white text-xs font-semibold text-center py-2 rounded-md">
              Accès aux projets
            </div>
            <div className="grid grid-cols-3 gap-1.5">
              {filteredProjects.map((p) => (
                <button
                  key={p.id}
                  type="button"
                  onClick={() => onOpenProject(p.id)}
                  title={`${p.projectCode} — ${p.client}`}
                  className="py-1.5 px-1 bg-[#004890] hover:bg-[#00346A] text-white font-mono text-[11px] font-semibold rounded text-center truncate transition-colors cursor-pointer"
                >
                  {p.projectCode}
                </button>
              ))}
            </div>
          </div>
        </aside>

        {/* Right KPI Row + Summary Table */}
        <div className="space-y-4 min-w-0">
          {/* 4 Top KPI Cards */}
          <div className="grid grid-cols-2 xl:grid-cols-4 gap-4">
            <div className="bg-white border border-slate-200 rounded-xl p-4 text-center">
              <div className="text-xs font-bold italic text-[#0A5C2B] pb-2 border-b border-slate-100">
                Nombre des projets
              </div>
              <div className="mt-3 font-mono text-2xl font-semibold text-[#00346A] tabular-nums">
                {metrics.totalProjects}
              </div>
            </div>

            <div className="bg-white border border-slate-200 rounded-xl p-4 text-center">
              <div className="text-xs font-bold italic text-[#0A5C2B] pb-2 border-b border-slate-100">
                Nombre de clients
              </div>
              <div className="mt-3 font-mono text-2xl font-semibold text-[#00346A] tabular-nums">
                {metrics.totalClients}
              </div>
            </div>

            <div className="bg-white border border-slate-200 rounded-xl p-4 text-center">
              <div className="text-xs font-bold italic text-[#0A5C2B] pb-2 border-b border-slate-100">
                Montant Facturé total
              </div>
              <div className="mt-3 font-mono text-2xl font-semibold text-[#00346A] tabular-nums">
                {formatCompactK(metrics.totalBilled, 'TND')}
              </div>
            </div>

            <div className="bg-white border border-slate-200 rounded-xl p-4 text-center">
              <div className="text-xs font-bold italic text-[#0A5C2B] pb-2 border-b border-slate-100">
                Taux de Reste à Facturer
              </div>
              <div className="mt-3 font-mono text-2xl font-semibold text-[#00346A] tabular-nums">
                {metrics.remainingRatePct} %
              </div>
            </div>
          </div>

          {/* 01-Sommaire Portfolio Table */}
          <section className="bg-white border border-slate-200 rounded-xl overflow-hidden">
            <div className="overflow-x-auto">
              <table className="w-full text-xs">
                <thead>
                  <tr className="border-b-2 border-slate-200 text-[#0A5C2B] bg-white">
                    <th className="px-3 py-3 text-left font-bold whitespace-nowrap">Project ID</th>
                    <th className="px-3 py-3 text-left font-bold min-w-[200px]">Objet</th>
                    <th className="px-3 py-3 text-left font-bold">Client</th>
                    <th className="px-3 py-3 text-right font-bold whitespace-nowrap">Nb phases</th>
                    <th className="px-3 py-3 text-right font-bold whitespace-nowrap">Numéro de la phase en cours</th>
                    <th className="px-3 py-3 text-left font-bold min-w-[160px]">Statut de la phase en cours</th>
                    <th className="px-3 py-3 text-left font-bold whitespace-nowrap">Avancement / Remise</th>
                    <th className="px-3 py-3 text-right font-bold whitespace-nowrap">Montant Contractuel Total</th>
                    <th className="px-3 py-3 text-right font-bold whitespace-nowrap">Montant Facturé Total</th>
                    <th className="px-3 py-3 text-right font-bold whitespace-nowrap">Montant restant</th>
                    <th className="px-2 py-3 text-right font-bold whitespace-nowrap">Actions</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {filteredProjects.map((p, idx) => {
                    const meta = metaMap.get(p.id);
                    const remaining = Math.max(p.contractAmount - p.billedAmount, 0);
                    const delivery = getProjectDeliveryDisplay(p);
                    return (
                      <tr
                        key={p.id}
                        onClick={() => onOpenProject(p.id)}
                        className={`cursor-pointer transition-colors hover:bg-blue-50/50 ${
                          idx % 2 === 1 ? 'bg-slate-50/70' : 'bg-white'
                        }`}
                      >
                        <td className="px-3 py-2.5 font-mono font-bold text-[#004890] whitespace-nowrap">
                          {p.projectCode}
                        </td>
                        <td className="px-3 py-2.5 text-slate-800 font-medium">{p.title}</td>
                        <td className="px-3 py-2.5 text-slate-700 whitespace-nowrap">{p.client}</td>
                        <td className="px-3 py-2.5 text-right font-mono tabular-nums text-slate-700">
                          {meta?.phasesCount ?? 1}
                        </td>
                        <td className="px-3 py-2.5 text-right font-mono tabular-nums text-slate-700">
                          {p.currentPhaseNumber}
                        </td>
                        <td className="px-3 py-2.5 text-slate-700">{p.currentPhaseStatus || p.status}</td>
                        <td
                          className="px-3 py-2.5 whitespace-nowrap"
                          title={delivery.detail || undefined}
                        >
                          {delivery.isDelivered ? (
                            <span className="font-semibold text-[#0A5C2B]">{delivery.label}</span>
                          ) : (
                            <span className="font-mono tabular-nums text-slate-800">{delivery.label}</span>
                          )}
                        </td>
                        <td className="px-3 py-2.5 text-right font-mono tabular-nums text-slate-900 whitespace-nowrap">
                          {p.contractAmount > 0 ? formatCurrency(p.contractAmount, p.currency) : p.currency}
                        </td>
                        <td className="px-3 py-2.5 text-right font-mono tabular-nums text-slate-900 whitespace-nowrap">
                          {p.billedAmount > 0 ? formatCurrency(p.billedAmount, p.currency) : p.currency}
                        </td>
                        <td className="px-3 py-2.5 text-right font-mono tabular-nums text-slate-900 whitespace-nowrap">
                          {remaining > 0 ? formatCurrency(remaining, p.currency) : p.currency}
                        </td>
                        <td className="px-2 py-2.5 text-right whitespace-nowrap" onClick={(e) => e.stopPropagation()}>
                          <div className="inline-flex items-center gap-1">
                            <button
                              type="button"
                              onClick={() => onEditProject(p.id)}
                              title={`Modifier les données de ${p.projectCode}`}
                              aria-label={`Modifier ${p.projectCode}`}
                              className="p-1.5 text-slate-500 hover:text-[#004890] hover:bg-blue-50 rounded cursor-pointer"
                            >
                              <Pencil className="w-3.5 h-3.5" />
                            </button>
                            <button
                              type="button"
                              onClick={() => setProjectToDelete(p)}
                              title={`Supprimer le projet ${p.projectCode}`}
                              aria-label={`Supprimer ${p.projectCode}`}
                              className="p-1.5 text-slate-500 hover:text-red-700 hover:bg-red-50 rounded cursor-pointer"
                            >
                              <Trash2 className="w-3.5 h-3.5" />
                            </button>
                          </div>
                        </td>
                      </tr>
                    );
                  })}
                  {filteredProjects.length === 0 && (
                    <tr>
                      <td colSpan={11} className="px-4 py-10 text-center text-slate-500">
                        Aucun projet ne correspond aux filtres sélectionnés.
                      </td>
                    </tr>
                  )}
                </tbody>
                {filteredProjects.length > 0 && (
                  <tfoot>
                    <tr className="border-t-2 border-slate-300 bg-slate-50 font-bold text-[#0A5C2B]">
                      <td className="px-3 py-3" colSpan={7}>
                        Total
                      </td>
                      <td className="px-3 py-3 text-right font-mono tabular-nums whitespace-nowrap">
                        {formatCurrency(metrics.totalContract, 'TND')}
                      </td>
                      <td className="px-3 py-3 text-right font-mono tabular-nums whitespace-nowrap">
                        {formatCurrency(metrics.totalBilled, 'TND')}
                      </td>
                      <td className="px-3 py-3 text-right font-mono tabular-nums whitespace-nowrap">
                        {formatCurrency(metrics.totalRemaining, 'TND')}
                      </td>
                      <td />
                    </tr>
                  </tfoot>
                )}
              </table>
            </div>
          </section>
        </div>
      </div>

      <DeleteProjectModal
        project={projectToDelete}
        onClose={() => setProjectToDelete(null)}
        onConfirmDelete={onDeleteProject}
      />
    </div>
  );
};
