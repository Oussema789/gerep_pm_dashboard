import React, { useMemo, useState } from 'react';
import {
  ArrowUpDown,
  Download,
  ExternalLink,
  FileSpreadsheet,
  FolderPlus,
  Pencil,
  Search,
  Trash2,
} from 'lucide-react';
import type { Project, ProjectStatus } from '../types/project.ts';
import { exportProjectExcel } from '../services/api.ts';
import { formatUiError } from '../services/firestoreErrors.ts';
import {
  formatCurrency,
  formatDateFr,
  getProjectDeliveryDisplay,
  getProjectStatusStyle,
} from '../utils/formatters.ts';
import { GerepLogo } from './GerepLogo.tsx';

interface AllProjectsViewProps {
  projects: Project[];
  onOpenProject: (projectId: string) => void;
  onEditProject: (projectId: string) => void;
  onDeleteProject: (projectId: string) => Promise<void>;
  onAddNewProject: () => void;
  onOpenExcelModal: () => void;
}

type SortKey = 'projectCode' | 'contractAmount' | 'progress' | 'endDate';

export const AllProjectsView: React.FC<AllProjectsViewProps> = ({
  projects,
  onOpenProject,
  onEditProject,
  onDeleteProject,
  onAddNewProject,
  onOpenExcelModal,
}) => {
  const [search, setSearch] = useState('');
  const [statusFilter, setStatusFilter] = useState<'ALL' | ProjectStatus>('ALL');
  const [sortKey, setSortKey] = useState<SortKey>('projectCode');
  const [sortAsc, setSortAsc] = useState(true);
  const [confirmDeleteId, setConfirmDeleteId] = useState<string | null>(null);
  const [deletingId, setDeletingId] = useState<string | null>(null);
  const [actionError, setActionError] = useState<string | null>(null);

  const filtered = useMemo(() => {
    const q = search.trim().toLowerCase();
    const list = projects.filter((p) => {
      if (statusFilter !== 'ALL' && p.status !== statusFilter) return false;
      if (
        q &&
        !p.projectCode.toLowerCase().includes(q) &&
        !p.title.toLowerCase().includes(q) &&
        !p.client.toLowerCase().includes(q) &&
        !p.projectManager.toLowerCase().includes(q)
      ) {
        return false;
      }
      return true;
    });

    return [...list].sort((a, b) => {
      let cmp = 0;
      if (sortKey === 'contractAmount') cmp = a.contractAmount - b.contractAmount;
      else if (sortKey === 'progress') cmp = a.progress - b.progress;
      else if (sortKey === 'endDate') cmp = a.endDate.localeCompare(b.endDate);
      else cmp = a.projectCode.localeCompare(b.projectCode);
      return sortAsc ? cmp : -cmp;
    });
  }, [projects, search, statusFilter, sortKey, sortAsc]);

  const toggleSort = (key: SortKey) => {
    if (sortKey === key) setSortAsc(!sortAsc);
    else {
      setSortKey(key);
      setSortAsc(true);
    }
  };

  const handleConfirmDelete = async (id: string) => {
    setActionError(null);
    setDeletingId(id);
    try {
      await onDeleteProject(id);
      setConfirmDeleteId(null);
    } catch (err) {
      setActionError(formatUiError(err, 'Erreur lors de la suppression.'));
    } finally {
      setDeletingId(null);
    }
  };

  const handleExport = async (e: React.MouseEvent, p: Project) => {
    e.stopPropagation();
    setActionError(null);
    try {
      await exportProjectExcel(p.id, p.projectCode);
    } catch (err) {
      setActionError(formatUiError(err, "Erreur lors de l'export Excel."));
    }
  };

  const statusTabs: Array<'ALL' | ProjectStatus> = ['ALL', 'En cours', 'En retard', 'Achevé', 'Non démarré'];

  if (projects.length === 0) {
    return (
      <div className="bg-white border border-slate-200 rounded-xl p-10 text-center max-w-xl mx-auto mt-6">
        <div className="flex justify-center">
          <GerepLogo />
        </div>
        <h2 className="font-display text-lg font-bold text-[#00346A] mt-5">Aucun projet enregistré</h2>
        <p className="text-xs text-slate-600 mt-2">
          Importez un fichier Excel (.xlsx) pour ajouter votre premier projet ou créez-en un manuellement.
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
            <span>Add New Project</span>
          </button>
        </div>
      </div>
    );
  }

  return (
    <div className="space-y-5">
      {/* Toolbar */}
      <div className="bg-white border border-slate-200 rounded-xl p-4 flex flex-col lg:flex-row lg:items-center justify-between gap-4">
        <div className="flex flex-wrap items-center gap-2">
          <div className="flex items-center gap-1 p-1 bg-slate-100 rounded-lg">
            {statusTabs.map((tab) => (
              <button
                key={tab}
                type="button"
                onClick={() => setStatusFilter(tab)}
                className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap cursor-pointer ${
                  statusFilter === tab ? 'bg-white text-[#00346A] shadow-xs' : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                {tab === 'ALL' ? `Tous (${projects.length})` : tab}
              </button>
            ))}
          </div>
        </div>

        <div className="flex flex-col sm:flex-row items-stretch sm:items-center gap-2.5">
          <div className="relative">
            <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
            <input
              type="text"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder="Rechercher un projet..."
              className="pl-9 pr-3 py-2 text-sm bg-slate-50 border border-slate-200 rounded-lg w-full sm:w-60 focus:outline-none focus:ring-2 focus:ring-[#004890]"
            />
          </div>

          <button
            type="button"
            onClick={onOpenExcelModal}
            className="inline-flex items-center justify-center gap-2 px-3.5 py-2 bg-[#0A5C2B] hover:bg-[#084A22] text-white text-xs font-semibold rounded-lg transition-colors whitespace-nowrap cursor-pointer"
          >
            <FileSpreadsheet className="w-4 h-4" />
            <span>Importer Excel</span>
          </button>

          <button
            type="button"
            onClick={onAddNewProject}
            className="inline-flex items-center justify-center gap-2 px-3.5 py-2 bg-[#004890] hover:bg-[#00346A] text-white text-xs font-semibold rounded-lg transition-colors whitespace-nowrap cursor-pointer"
          >
            <FolderPlus className="w-4 h-4" />
            <span>Add New Project</span>
          </button>
        </div>
      </div>

      {actionError && (
        <div role="alert" className="p-3.5 bg-red-50 border border-red-200 rounded-lg text-sm text-red-700">
          {actionError}
        </div>
      )}

      {/* Projects Table */}
      <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
        <div className="overflow-x-auto">
          <table className="w-full text-sm">
            <thead>
              <tr className="bg-slate-50 border-b border-slate-200 text-xs text-slate-600">
                <th className="px-4 py-3 text-left font-semibold whitespace-nowrap">
                  <button
                    type="button"
                    onClick={() => toggleSort('projectCode')}
                    className="inline-flex items-center gap-1 hover:text-slate-900 cursor-pointer"
                  >
                    <span>Project ID</span>
                    <ArrowUpDown className="w-3 h-3" />
                  </button>
                </th>
                <th className="px-4 py-3 text-left font-semibold">Intitulé</th>
                <th className="px-4 py-3 text-left font-semibold">Client</th>
                <th className="px-4 py-3 text-left font-semibold whitespace-nowrap">Chef de projet</th>
                <th className="px-4 py-3 text-left font-semibold whitespace-nowrap">Date début</th>
                <th className="px-4 py-3 text-left font-semibold whitespace-nowrap">
                  <button
                    type="button"
                    onClick={() => toggleSort('endDate')}
                    className="inline-flex items-center gap-1 hover:text-slate-900 cursor-pointer"
                  >
                    <span>Date fin</span>
                    <ArrowUpDown className="w-3 h-3" />
                  </button>
                </th>
                <th className="px-4 py-3 text-right font-semibold whitespace-nowrap">
                  <button
                    type="button"
                    onClick={() => toggleSort('contractAmount')}
                    className="inline-flex items-center gap-1 hover:text-slate-900 cursor-pointer"
                  >
                    <span>Montant contractuel</span>
                    <ArrowUpDown className="w-3 h-3" />
                  </button>
                </th>
                <th className="px-4 py-3 text-right font-semibold whitespace-nowrap">
                  <button
                    type="button"
                    onClick={() => toggleSort('progress')}
                    className="inline-flex items-center gap-1 hover:text-slate-900 cursor-pointer"
                  >
                    <span>Avancement</span>
                    <ArrowUpDown className="w-3 h-3" />
                  </button>
                </th>
                <th className="px-4 py-3 text-left font-semibold whitespace-nowrap">Statut</th>
                <th className="px-4 py-3 text-right font-semibold whitespace-nowrap">Actions</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {filtered.map((p) => {
                const st = getProjectStatusStyle(p.status);
                const isConfirming = confirmDeleteId === p.id;
                const delivery = getProjectDeliveryDisplay(p);
                return (
                  <tr
                    key={p.id}
                    onClick={() => onOpenProject(p.id)}
                    className="hover:bg-slate-50 transition-colors cursor-pointer"
                  >
                    <td className="px-4 py-3 font-mono text-xs font-semibold text-[#004890] whitespace-nowrap">
                      {p.projectCode}
                    </td>
                    <td className="px-4 py-3 text-slate-900 font-medium max-w-xs truncate" title={p.title}>
                      {p.title}
                    </td>
                    <td className="px-4 py-3 text-slate-600 max-w-[160px] truncate" title={p.client}>
                      {p.client}
                    </td>
                    <td className="px-4 py-3 text-slate-700 whitespace-nowrap">{p.projectManager}</td>
                    <td className="px-4 py-3 font-mono text-xs text-slate-600 tabular-nums whitespace-nowrap">
                      {formatDateFr(p.startDate)}
                    </td>
                    <td className="px-4 py-3 font-mono text-xs text-slate-600 tabular-nums whitespace-nowrap">
                      {formatDateFr(p.endDate)}
                    </td>
                    <td className="px-4 py-3 text-right font-mono text-xs font-medium text-slate-900 tabular-nums whitespace-nowrap">
                      {formatCurrency(p.contractAmount, p.currency)}
                    </td>
                    <td
                      className="px-4 py-3 text-right text-xs whitespace-nowrap"
                      title={delivery.detail || undefined}
                    >
                      {delivery.isDelivered ? (
                        <span className="font-semibold text-[#0A5C2B]">{delivery.label}</span>
                      ) : (
                        <span className="font-mono text-slate-800 tabular-nums">{delivery.label}</span>
                      )}
                    </td>
                    <td className={`px-4 py-3 text-xs font-semibold whitespace-nowrap ${st.textClass}`}>
                      {st.label}
                    </td>
                    <td className="px-4 py-3 text-right whitespace-nowrap" onClick={(e) => e.stopPropagation()}>
                      {isConfirming ? (
                        <div className="inline-flex items-center gap-1.5">
                          <button
                            type="button"
                            disabled={deletingId === p.id}
                            onClick={() => handleConfirmDelete(p.id)}
                            className="px-2 py-1 text-xs font-medium bg-red-600 hover:bg-red-700 text-white rounded cursor-pointer"
                          >
                            {deletingId === p.id ? '...' : 'Confirmer'}
                          </button>
                          <button
                            type="button"
                            onClick={() => setConfirmDeleteId(null)}
                            className="px-2 py-1 text-xs font-medium bg-slate-100 hover:bg-slate-200 text-slate-700 rounded cursor-pointer"
                          >
                            Annuler
                          </button>
                        </div>
                      ) : (
                        <div className="inline-flex items-center gap-1">
                          <button
                            type="button"
                            onClick={() => onOpenProject(p.id)}
                            title="Ouvrir le dashboard détaillé"
                            className="p-1.5 text-slate-500 hover:text-[#004890] rounded hover:bg-blue-50 cursor-pointer"
                          >
                            <ExternalLink className="w-4 h-4" />
                          </button>
                          <button
                            type="button"
                            onClick={() => onEditProject(p.id)}
                            title="Modifier les données du projet"
                            className="p-1.5 text-slate-500 hover:text-[#00346A] rounded hover:bg-slate-100 cursor-pointer"
                          >
                            <Pencil className="w-4 h-4" />
                          </button>
                          <button
                            type="button"
                            onClick={(e) => handleExport(e, p)}
                            title="Exporter au format Excel (.xlsx)"
                            className="p-1.5 text-slate-500 hover:text-[#0A5C2B] rounded hover:bg-emerald-50 cursor-pointer"
                          >
                            <Download className="w-4 h-4" />
                          </button>
                          <button
                            type="button"
                            onClick={() => setConfirmDeleteId(p.id)}
                            title="Supprimer le projet"
                            className="p-1.5 text-slate-500 hover:text-red-700 rounded hover:bg-red-50 cursor-pointer"
                          >
                            <Trash2 className="w-4 h-4" />
                          </button>
                        </div>
                      )}
                    </td>
                  </tr>
                );
              })}
              {filtered.length === 0 && (
                <tr>
                  <td colSpan={10} className="px-4 py-12 text-center text-sm text-slate-500">
                    Aucun projet trouvé pour cette recherche.
                  </td>
                </tr>
              )}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
};
