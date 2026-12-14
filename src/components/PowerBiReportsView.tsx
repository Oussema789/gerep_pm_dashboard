import React, { useEffect, useState } from 'react';
import {
  CheckCircle2,
  Download,
  ExternalLink,
  Info,
  PieChart,
  Server,
  Upload,
} from 'lucide-react';
import type { PbixReport, PowerBiConfigStatus, Project } from '../types/project.ts';
import {
  exportProjectExcel,
  fetchAllPbixReports,
  fetchPowerBiStatus,
  updatePbixConfig,
  uploadPbixFile,
} from '../services/api.ts';
import { formatUiError } from '../services/firestoreErrors.ts';
import { formatDateFr, formatFileSize } from '../utils/formatters.ts';

interface PowerBiReportsViewProps {
  projects: Project[];
  onOpenProjectDashboard: (projectId: string) => void;
}

export const PowerBiReportsView: React.FC<PowerBiReportsViewProps> = ({
  projects,
  onOpenProjectDashboard,
}) => {
  const [reports, setReports] = useState<PbixReport[]>([]);
  const [status, setStatus] = useState<(PowerBiConfigStatus & { defaultCapacityType: string }) | null>(null);
  const [loading, setLoading] = useState(true);
  const [selectedProjectId, setSelectedProjectId] = useState<string>(projects[0]?.id ?? '');
  const [workspaceId, setWorkspaceId] = useState('');
  const [reportId, setReportId] = useState('');
  const [embedUrl, setEmbedUrl] = useState('');
  const [uploading, setUploading] = useState(false);
  const [message, setMessage] = useState<string | null>(null);
  const [error, setError] = useState<string | null>(null);

  const loadData = async () => {
    setLoading(true);
    try {
      const [repList, pbiStatus] = await Promise.all([fetchAllPbixReports(), fetchPowerBiStatus()]);
      setReports(repList);
      setStatus(pbiStatus);
    } catch (err) {
      setError(formatUiError(err, 'Erreur lors du chargement des rapports Power BI.'));
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    void loadData();
  }, []);

  useEffect(() => {
    if (!selectedProjectId && projects[0]?.id) {
      setSelectedProjectId(projects[0].id);
    }
  }, [projects, selectedProjectId]);

  const handleUploadPbix = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file || !selectedProjectId) return;
    setUploading(true);
    setError(null);
    setMessage(null);
    try {
      await uploadPbixFile(selectedProjectId, file, { workspaceId, reportId, embedUrl });
      await loadData();
      setMessage(`Rapport "${file.name}" associé au projet avec succès.`);
    } catch (err) {
      setError(formatUiError(err, "Échec de l'import .pbix."));
    } finally {
      setUploading(false);
    }
  };

  const handleSaveEmbedGuids = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!selectedProjectId) return;
    setError(null);
    setMessage(null);
    try {
      await updatePbixConfig(selectedProjectId, {
        embedMode: workspaceId && reportId ? 'powerbi_service' : 'native_bi',
        workspaceId,
        reportId,
        embedUrl,
      });
      await loadData();
      setMessage('Configuration Power BI Service enregistrée.');
    } catch (err) {
      setError(formatUiError(err, 'Erreur lors de la sauvegarde.'));
    }
  };

  return (
    <div className="space-y-6">
      {/* Header & Quick Upload Bar */}
      <section className="bg-white border border-slate-200 rounded-xl p-6 space-y-5">
        <div className="flex flex-col md:flex-row md:items-center justify-between gap-4">
          <div>
            <h2 className="font-display text-lg font-bold text-slate-900">
              Gestionnaire des Rapports Power BI (.pbix)
            </h2>
            <p className="text-xs text-slate-500 mt-1">
              Associez un fichier .pbix ou des identifiants Power BI Embedded à chaque projet GEREP.
            </p>
          </div>
          <div className="text-xs text-slate-600 flex items-center gap-2">
            <Server className="w-4 h-4 text-slate-400" />
            <span>
              Azure AD Embedded :{' '}
              <strong className={status?.azureConfigured ? 'text-[#0A5C2B]' : 'text-slate-800'}>
                {status?.azureConfigured ? 'Configuré (Production)' : 'Mode Prototype Natif Actif'}
              </strong>
            </span>
          </div>
        </div>

        {message && (
          <div className="p-3 bg-emerald-50 border border-emerald-200 rounded-lg text-xs text-emerald-800 flex items-center gap-2">
            <CheckCircle2 className="w-4 h-4 shrink-0" />
            <span>{message}</span>
          </div>
        )}
        {error && (
          <div className="p-3 bg-red-50 border border-red-200 rounded-lg text-xs text-red-700">{error}</div>
        )}

        {projects.length === 0 ? (
          <div className="p-4 bg-slate-50 border border-slate-200 rounded-lg text-xs text-slate-600">
            Aucun projet enregistré pour le moment. Importez d’abord un fichier Excel (.xlsx) ou créez un projet pour lui associer un rapport Power BI (.pbix).
          </div>
        ) : (
          <form onSubmit={handleSaveEmbedGuids} className="grid grid-cols-1 md:grid-cols-12 gap-3 items-end pt-2 border-t border-slate-100">
            <div className="md:col-span-3">
              <label className="block text-xs font-medium text-slate-700 mb-1">Projet cible</label>
              <select
                value={selectedProjectId}
                onChange={(e) => setSelectedProjectId(e.target.value)}
                className="w-full px-3 py-2 text-xs bg-white border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-[#004890]"
              >
                {projects.map((p) => (
                  <option key={p.id} value={p.id}>
                    {p.projectCode} — {p.title}
                  </option>
                ))}
              </select>
            </div>

            <div className="md:col-span-3">
              <label className="block text-xs font-medium text-slate-700 mb-1">Workspace ID (optionnel)</label>
              <input
                type="text"
                value={workspaceId}
                onChange={(e) => setWorkspaceId(e.target.value)}
                placeholder="xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx"
                className="w-full px-3 py-2 text-xs font-mono bg-white border border-slate-300 rounded-lg"
              />
            </div>

            <div className="md:col-span-3">
              <label className="block text-xs font-medium text-slate-700 mb-1">Report ID (optionnel)</label>
              <input
                type="text"
                value={reportId}
                onChange={(e) => setReportId(e.target.value)}
                placeholder="xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx"
                className="w-full px-3 py-2 text-xs font-mono bg-white border border-slate-300 rounded-lg"
              />
            </div>

            <div className="md:col-span-3 flex items-center gap-2">
              <label className="flex-1 inline-flex items-center justify-center gap-1.5 px-3 py-2 bg-[#004890] hover:bg-[#00346A] text-white text-xs font-medium rounded-lg cursor-pointer whitespace-nowrap">
                <Upload className="w-3.5 h-3.5" />
                <span>{uploading ? 'Import...' : 'Importer .pbix'}</span>
                <input type="file" accept=".pbix" onChange={handleUploadPbix} className="hidden" />
              </label>
              <button
                type="submit"
                className="px-3 py-2 text-xs font-medium text-slate-700 bg-slate-100 hover:bg-slate-200 rounded-lg whitespace-nowrap cursor-pointer"
              >
                Enregistrer GUID
              </button>
            </div>
          </form>
        )}
      </section>

      {/* Associated PBIX Table */}
      <section className="bg-white border border-slate-200 rounded-xl overflow-hidden">
        <div className="px-5 py-4 border-b border-slate-200 flex items-center justify-between">
          <h3 className="font-display text-base font-semibold text-slate-900">Rapports associés aux projets</h3>
          <span className="text-xs font-mono text-slate-500 tabular-nums">{reports.length} rapport(s)</span>
        </div>

        <div className="overflow-x-auto">
          <table className="w-full text-xs">
            <thead>
              <tr className="bg-slate-50 border-b border-slate-200 text-slate-600">
                <th className="px-4 py-3 text-left font-semibold">Project ID</th>
                <th className="px-4 py-3 text-left font-semibold">Fichier .pbix</th>
                <th className="px-4 py-3 text-left font-semibold">Pages détectées</th>
                <th className="px-4 py-3 text-left font-semibold">Mode d’affichage</th>
                <th className="px-4 py-3 text-left font-semibold">Taille</th>
                <th className="px-4 py-3 text-left font-semibold">Mis à jour</th>
                <th className="px-4 py-3 text-right font-semibold">Actions</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {loading && (
                <tr>
                  <td colSpan={7} className="px-4 py-8 text-center text-slate-500">
                    Chargement...
                  </td>
                </tr>
              )}
              {!loading && reports.length === 0 && (
                <tr>
                  <td colSpan={7} className="px-4 py-10 text-center text-slate-500">
                    Aucun rapport Power BI associé pour le moment.
                  </td>
                </tr>
              )}
              {!loading &&
                reports.map((r) => (
                  <tr key={r.id} className="hover:bg-slate-50">
                    <td className="px-4 py-3 font-mono font-semibold text-[#004890]">{r.projectCode}</td>
                    <td className="px-4 py-3 font-medium text-slate-900">
                      <span className="inline-flex items-center gap-2">
                        <PieChart className="w-3.5 h-3.5 text-[#6BB832] shrink-0" />
                        <span>{r.fileName}</span>
                      </span>
                    </td>
                    <td className="px-4 py-3 text-slate-600">
                      {r.pages.map((p) => p.displayName).join(' · ') || '4 pages standard'}
                    </td>
                    <td className="px-4 py-3 text-slate-700">
                      {r.embedMode === 'powerbi_service' ? 'Power BI Embedded' : 'Moteur BI Natif'}
                    </td>
                    <td className="px-4 py-3 font-mono tabular-nums text-slate-600">
                      {formatFileSize(r.fileSizeBytes)}
                    </td>
                    <td className="px-4 py-3 font-mono tabular-nums text-slate-600">
                      {formatDateFr(r.uploadedAt)}
                    </td>
                    <td className="px-4 py-3 text-right whitespace-nowrap space-x-2">
                      <button
                        type="button"
                        onClick={() => onOpenProjectDashboard(r.projectId)}
                        className="inline-flex items-center gap-1 text-[#004890] hover:underline font-medium cursor-pointer"
                      >
                        <ExternalLink className="w-3.5 h-3.5" />
                        <span>Ouvrir</span>
                      </button>
                      {r.projectCode && (
                        <button
                          type="button"
                          onClick={() => void exportProjectExcel(r.projectId, r.projectCode || 'projet')}
                          className="inline-flex items-center gap-1 text-slate-600 hover:text-slate-900 cursor-pointer"
                        >
                          <Download className="w-3.5 h-3.5" />
                          <span>Exporter Excel</span>
                        </button>
                      )}
                    </td>
                  </tr>
                ))}
            </tbody>
          </table>
        </div>
      </section>

      {/* Architecture & Licensing Study */}
      <section className="bg-white border border-slate-200 rounded-xl p-6 space-y-5">
        <div className="flex items-start gap-3">
          <Info className="w-5 h-5 text-[#004890] shrink-0 mt-0.5" />
          <div>
            <h3 className="font-display text-base font-semibold text-slate-900">
              Architecture technique & Licences pour l’intégration Power BI (.pbix)
            </h3>
            <p className="text-xs text-slate-600 mt-1 leading-relaxed">
              Un fichier <span className="font-mono">.pbix</span> est une archive propriétaire contenant le moteur
              analytique VertiPaq/XVelocity, le modèle DAX et la mise en page JSON : aucun navigateur Web (Flutter Web ou
              React) ne peut exécuter un <span className="font-mono">.pbix</span> directement côté client sans serveur
              Microsoft Power BI.
            </p>
          </div>
        </div>

        <div className="grid grid-cols-1 md:grid-cols-3 gap-4 text-xs">
          <div className="p-4 border border-slate-200 rounded-lg space-y-2">
            <div className="font-semibold text-slate-900">1. Power BI Embedded (App Owns Data)</div>
            <p className="text-slate-600 leading-relaxed">
              Architecture recommandée en production : les utilisateurs GEREP se connectent à la plateforme sans avoir
              besoin de licence Power BI individuelle. Le backend authentifie un <strong>Service Principal Azure AD</strong>,
              publie le <span className="font-mono">.pbix</span> via l’API REST Power BI (<code>POST /imports</code>) et
              génère un <code>EmbedToken</code> sécurisé consommé par le <strong>Power BI JavaScript SDK</strong>.
            </p>
            <div className="pt-1 font-mono text-[11px] text-slate-500">
              Coût : Capacité Azure A1 / Fabric F2 (~735 $/mois) ou EM1 + 1 licence Pro (~10 $/mois) pour publication.
            </div>
          </div>

          <div className="p-4 border border-slate-200 rounded-lg space-y-2">
            <div className="font-semibold text-slate-900">2. Power BI Service (User Owns Data)</div>
            <p className="text-slate-600 leading-relaxed">
              Chaque chef de projet se connecte via son compte Microsoft Entra ID (OAuth2). Aucune capacité dédiée A1/F2
              n’est requise, mais <strong>chaque utilisateur</strong> consultant les rapports doit détenir une licence
              Power BI Pro (~10 $/utilisateur/mois) ou Premium Per User (~20 $/mois).
            </p>
            <div className="pt-1 font-mono text-[11px] text-slate-500">
              Contrainte : Inadapté aux clients externes sans licence Microsoft.
            </div>
          </div>

          <div className="p-4 border border-slate-200 rounded-lg space-y-2">
            <div className="font-semibold text-slate-900">3. Solution Prototype & Hybride GEREP</div>
            <p className="text-slate-600 leading-relaxed">
              Tant que la capacité Azure Embedded n’est pas provisionnée, cette plateforme analyse le fichier{' '}
              <span className="font-mono">.pbix</span> côté serveur, extrait automatiquement les pages et tables depuis{' '}
              <span className="font-mono">Report/Layout</span>, et restitue un tableau de bord BI multi-pages interactif
              avec filtres persistants directement alimenté par Cloud Firestore.
            </p>
            <div className="pt-1 font-mono text-[11px] text-[#0A5C2B]">
              Coût : 0 $ de licence additionnelle — Migration 1-clic vers Power BI Embedded via .env.
            </div>
          </div>
        </div>
      </section>
    </div>
  );
};
