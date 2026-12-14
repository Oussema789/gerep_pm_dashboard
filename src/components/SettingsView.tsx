import React, { useEffect, useState } from 'react';
import { CheckCircle2, Cloud, Server, ShieldCheck } from 'lucide-react';
import type { AuthUser, PowerBiConfigStatus } from '../types/project.ts';
import { fetchPowerBiStatus, updatePowerBiSettings } from '../services/api.ts';
import { formatUiError } from '../services/firestoreErrors.ts';

interface SettingsViewProps {
  user: AuthUser;
}

export const SettingsView: React.FC<SettingsViewProps> = ({ user }) => {
  const [pbiStatus, setPbiStatus] = useState<(PowerBiConfigStatus & { defaultCapacityType: string }) | null>(null);
  const [defaultWorkspaceId, setDefaultWorkspaceId] = useState('');
  const [defaultCapacityType, setDefaultCapacityType] = useState('Prototype Natif (sans licence Embedded)');
  const [pbiSaved, setPbiSaved] = useState(false);
  const [pbiError, setPbiError] = useState<string | null>(null);

  useEffect(() => {
    fetchPowerBiStatus()
      .then((s) => {
        setPbiStatus(s);
        setDefaultWorkspaceId(s.defaultWorkspaceId);
        setDefaultCapacityType(s.defaultCapacityType);
      })
      .catch(() => {});
  }, []);

  const handleSavePowerBi = async (e: React.FormEvent) => {
    e.preventDefault();
    setPbiSaved(false);
    setPbiError(null);
    try {
      await updatePowerBiSettings(defaultWorkspaceId, defaultCapacityType);
      setPbiSaved(true);
    } catch (err) {
      setPbiError(formatUiError(err, 'Erreur lors de la sauvegarde des paramètres BI.'));
    }
  };

  return (
    <div className="space-y-6 max-w-4xl">
      {/* User Profile & Cloud Persistence */}
      <section className="bg-white border border-slate-200 rounded-xl p-6 space-y-5">
        <div className="flex items-center gap-2.5">
          <ShieldCheck className="w-4 h-4 text-[#0A5C2B]" />
          <h2 className="font-display text-base font-semibold text-[#00346A]">
            Session & Compte connecté
          </h2>
        </div>

        <div className="grid grid-cols-1 sm:grid-cols-3 gap-4 p-4 bg-slate-50 border border-slate-200 rounded-lg text-xs">
          <div>
            <div className="text-slate-500">Email connecté</div>
            <div className="font-mono font-semibold text-slate-900 mt-0.5 truncate">{user.email || user.username}</div>
          </div>
          <div>
            <div className="text-slate-500">Nom affiché</div>
            <div className="font-medium text-slate-900 mt-0.5">{user.fullName}</div>
          </div>
          <div>
            <div className="text-slate-500">Rôle</div>
            <div className="font-medium text-slate-900 mt-0.5">{user.role}</div>
          </div>
        </div>

        <div className="flex items-start gap-3 p-4 bg-[#6BB832]/10 border border-[#6BB832]/30 rounded-lg text-xs text-slate-700">
          <Cloud className="w-4 h-4 text-[#0A5C2B] shrink-0 mt-0.5" />
          <p className="leading-relaxed">
            La session reste connectée automatiquement lors du rafraîchissement de la page jusqu’à déconnexion manuelle via{' '}
            <strong>Logout</strong>. Tous les projets importés et modifiés sont enregistrés dans Cloud Firestore et disponibles sur tout lien partagé.
          </p>
        </div>
      </section>

      {/* Power BI Service Configuration */}
      <section className="bg-white border border-slate-200 rounded-xl p-6 space-y-5">
        <div className="flex items-center gap-2.5">
          <Server className="w-4 h-4 text-[#004890]" />
          <h2 className="font-display text-base font-semibold text-[#00346A]">
            Paramètres Power BI Service & Environnement
          </h2>
        </div>

        <div className="grid grid-cols-1 sm:grid-cols-3 gap-3 text-xs">
          <div className="p-3 bg-slate-50 border border-slate-200 rounded-lg">
            <div className="text-slate-500">POWERBI_TENANT_ID</div>
            <div className="font-mono font-semibold mt-1 text-slate-900">
              {pbiStatus?.tenantIdSet ? 'Configuré' : 'Non défini (.env)'}
            </div>
          </div>
          <div className="p-3 bg-slate-50 border border-slate-200 rounded-lg">
            <div className="text-slate-500">POWERBI_CLIENT_ID</div>
            <div className="font-mono font-semibold mt-1 text-slate-900">
              {pbiStatus?.clientIdSet ? 'Configuré' : 'Non défini (.env)'}
            </div>
          </div>
          <div className="p-3 bg-slate-50 border border-slate-200 rounded-lg">
            <div className="text-slate-500">POWERBI_CLIENT_SECRET</div>
            <div className="font-mono font-semibold mt-1 text-slate-900">
              {pbiStatus?.clientSecretSet ? 'Configuré' : 'Non défini (.env)'}
            </div>
          </div>
        </div>

        {pbiError && (
          <div className="p-3 bg-red-50 border border-red-200 rounded-lg text-xs text-red-700">{pbiError}</div>
        )}

        <form onSubmit={handleSavePowerBi} className="space-y-4">
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">Workspace ID par défaut</label>
              <input
                type="text"
                value={defaultWorkspaceId}
                onChange={(e) => setDefaultWorkspaceId(e.target.value)}
                placeholder="GUID de l'espace de travail Power BI"
                className="w-full px-3 py-2 text-xs font-mono bg-white border border-slate-300 rounded-lg"
              />
            </div>

            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">Mode d’exécution BI</label>
              <select
                value={defaultCapacityType}
                onChange={(e) => setDefaultCapacityType(e.target.value)}
                className="w-full px-3 py-2 text-xs bg-white border border-slate-300 rounded-lg"
              >
                <option value="Prototype Natif (sans licence Embedded)">Prototype Natif (sans licence Embedded)</option>
                <option value="Power BI Embedded (App Owns Data - A1/F2)">
                  Power BI Embedded (App Owns Data - A1/F2)
                </option>
                <option value="Power BI Pro (User Owns Data)">Power BI Pro (User Owns Data)</option>
              </select>
            </div>
          </div>

          <div className="flex items-center gap-3">
            <button
              type="submit"
              className="px-4 py-2 bg-[#004890] hover:bg-[#00346A] text-white text-xs font-semibold rounded-lg transition-colors cursor-pointer"
            >
              Enregistrer les paramètres BI
            </button>
            {pbiSaved && (
              <span className="inline-flex items-center gap-1.5 text-xs text-[#0A5C2B] font-medium">
                <CheckCircle2 className="w-3.5 h-3.5" />
                <span>Paramètres enregistrés dans le cloud.</span>
              </span>
            )}
          </div>
        </form>
      </section>
    </div>
  );
};
