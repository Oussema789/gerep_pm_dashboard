import React, { useState } from 'react';
import { CheckCircle2, Download, FileSpreadsheet, Upload, X } from 'lucide-react';
import {
  downloadExcelTemplate,
  importExcelFile,
  parseExcelFile,
  type ExcelParseResponse,
} from '../services/api.ts';
import { formatUiError } from '../services/firestoreErrors.ts';

interface ExcelUploadModalProps {
  open: boolean;
  onClose: () => void;
  onImportedProject: (projectId: string) => Promise<void>;
}

export const ExcelUploadModal: React.FC<ExcelUploadModalProps> = ({
  open,
  onClose,
  onImportedProject,
}) => {
  const [file, setFile] = useState<File | null>(null);
  const [preview, setPreview] = useState<ExcelParseResponse | null>(null);
  const [overwrite, setOverwrite] = useState(true);
  const [parsing, setParsing] = useState(false);
  const [importing, setImporting] = useState(false);
  const [error, setError] = useState<string | null>(null);

  if (!open) return null;

  const handleSelectFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const selected = e.target.files?.[0];
    if (!selected) return;
    setFile(selected);
    setPreview(null);
    setError(null);
    setParsing(true);
    try {
      const parsed = await parseExcelFile(selected);
      setPreview(parsed);
    } catch (err) {
      setError(formatUiError(err, 'Erreur lors de la lecture du fichier Excel.'));
    } finally {
      setParsing(false);
    }
  };

  const handleImport = async () => {
    if (!file) return;
    setImporting(true);
    setError(null);
    try {
      const res = await importExcelFile(file, overwrite);
      await onImportedProject(res.bundle.project.id);
      setFile(null);
      setPreview(null);
      onClose();
    } catch (err) {
      setError(formatUiError(err, "Erreur lors de l'importation Excel."));
    } finally {
      setImporting(false);
    }
  };

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-[#00346A]/50">
      <div className="bg-white border border-slate-200 rounded-xl w-full max-w-2xl overflow-hidden">
        <div className="px-6 py-4 border-b border-slate-200 flex items-center justify-between">
          <div>
            <h2 className="font-display text-base font-bold text-[#00346A]">
              Ajouter un projet depuis un fichier Excel (.xlsx)
            </h2>
            <p className="text-xs text-slate-500 mt-0.5">
              Importez un classeur projet pour alimenter le portefeuille et générer Sommaire, Gantt, Arborescence et RH.
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Fermer"
            className="p-1.5 text-slate-400 hover:text-slate-700 rounded-md cursor-pointer"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-6 space-y-5">
          <div className="flex items-center justify-between gap-3 bg-slate-50 border border-slate-200 rounded-lg px-4 py-3 text-xs">
            <div className="text-slate-600">
              Feuilles supportées :{' '}
              <span className="font-mono text-slate-800">
                Projet, Pénalités, Phases, Planning, Experts, Affectations, RH, Contrôle RH, Devis
              </span>
            </div>
            <button
              type="button"
              onClick={() => void downloadExcelTemplate()}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 bg-white border border-slate-300 hover:bg-slate-100 text-[#004890] font-semibold rounded-md shrink-0 cursor-pointer"
            >
              <Download className="w-3.5 h-3.5" />
              <span>Télécharger modèle (.xlsx)</span>
            </button>
          </div>

          <label className="block border-2 border-dashed border-slate-300 hover:border-[#6BB832] rounded-xl p-7 text-center cursor-pointer transition-colors">
            <FileSpreadsheet className="w-8 h-8 text-[#0A5C2B] mx-auto" />
            <div className="mt-2.5 text-sm font-medium text-slate-900">
              {parsing ? 'Analyse des feuilles Excel...' : file ? file.name : 'Cliquer pour sélectionner votre fichier .xlsx'}
            </div>
            <div className="mt-1 text-xs text-slate-500">
              Les 4 vues détaillées du projet et le sommaire général sont générés immédiatement après l’import.
            </div>
            <input type="file" accept=".xlsx" onChange={handleSelectFile} className="hidden" />
          </label>

          {error && (
            <div role="alert" className="p-3.5 bg-red-50 border border-red-200 rounded-lg text-xs text-red-700">
              {error}
            </div>
          )}

          {preview && !preview.valid && (
            <div className="p-3.5 bg-red-50 border border-red-200 rounded-lg text-xs text-red-700 space-y-1">
              <div className="font-semibold">Erreurs détectées dans le fichier Excel :</div>
              {preview.errors.map((e, i) => (
                <div key={i}>{e}</div>
              ))}
            </div>
          )}

          {preview && preview.valid && preview.payload && (
            <div className="p-4 bg-[#6BB832]/10 border border-[#6BB832]/40 rounded-lg space-y-3 text-xs">
              <div className="flex items-center gap-2 font-semibold text-[#0A5C2B]">
                <CheckCircle2 className="w-4 h-4" />
                <span>
                  Projet {preview.payload.project.projectCode} ({preview.payload.project.client}) prêt à importer
                </span>
              </div>
              <div className="grid grid-cols-3 sm:grid-cols-7 gap-2 text-slate-700">
                <div>
                  Phases : <strong className="font-mono">{preview.payload.phases.length}</strong>
                </div>
                <div>
                  Tâches : <strong className="font-mono">{preview.payload.tasks.length}</strong>
                </div>
                <div>
                  Experts : <strong className="font-mono">{preview.payload.experts.length}</strong>
                </div>
                <div>
                  Affect. : <strong className="font-mono">{preview.payload.assignments.length}</strong>
                </div>
                <div>
                  RH : <strong className="font-mono">{preview.payload.hrEntries.length}</strong>
                </div>
                <div>
                  Contrôle : <strong className="font-mono">{preview.payload.hrControls.length}</strong>
                </div>
                <div>
                  Devis : <strong className="font-mono">{preview.payload.quotes?.length ?? 0}</strong>
                </div>
              </div>

              <label className="inline-flex items-center gap-2 text-slate-700 cursor-pointer pt-1">
                <input
                  type="checkbox"
                  checked={overwrite}
                  onChange={(e) => setOverwrite(e.target.checked)}
                  className="rounded border-slate-300 accent-[#004890]"
                />
                <span>Mettre à jour si le Project ID existe déjà</span>
              </label>
            </div>
          )}
        </div>

        <div className="px-6 py-4 bg-slate-50 border-t border-slate-200 flex items-center justify-end gap-3">
          <button
            type="button"
            onClick={onClose}
            className="px-4 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-100 rounded-lg cursor-pointer"
          >
            Annuler
          </button>
          <button
            type="button"
            disabled={!preview?.valid || importing}
            onClick={handleImport}
            className="inline-flex items-center gap-2 px-4 py-2 bg-[#004890] hover:bg-[#00346A] disabled:bg-slate-300 text-white text-xs font-semibold rounded-lg transition-colors cursor-pointer"
          >
            <Upload className="w-3.5 h-3.5" />
            <span>{importing ? 'Génération...' : 'Importer & ouvrir le dashboard'}</span>
          </button>
        </div>
      </div>
    </div>
  );
};
