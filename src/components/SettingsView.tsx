import React, { useEffect, useState } from 'react';
import { CheckCircle2, KeyRound, Lock, Server } from 'lucide-react';
import type { AuthUser, PowerBiConfigStatus } from '../types/project.ts';
import { changePassword, fetchPowerBiStatus, updatePowerBiSettings } from '../services/api.ts';

interface SettingsViewProps {
  user: AuthUser;
}

export const SettingsView: React.FC<SettingsViewProps> = ({ user }) => {
  const [pbiStatus, setPbiStatus] = useState<(PowerBiConfigStatus & { defaultCapacityType: string }) | null>(null);
  const [defaultWorkspaceId, setDefaultWorkspaceId] = useState('');
  const [defaultCapacityType, setDefaultCapacityType] = useState('Prototype Natif (sans licence Embedded)');
  const [pbiSaved, setPbiSaved] = useState(false);

  const [currentPassword, setCurrentPassword] = useState('');
  const [newPassword, setNewPassword] = useState('');
  const [confirmPassword, setConfirmPassword] = useState('');
  const [pwMessage, setPwMessage] = useState<string | null>(null);
  const [pwError, setPwError] = useState<string | null>(null);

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
    await updatePowerBiSettings(defaultWorkspaceId, defaultCapacityType);
    setPbiSaved(true);
  };

  const handlePasswordChange = async (e: React.FormEvent) => {
    e.preventDefault();
    setPwMessage(null);
    setPwError(null);
    if (newPassword !== confirmPassword) {
      setPwError('La confirmation ne correspond pas au nouveau mot de passe.');
      return;
    }
    try {
      await changePassword(currentPassword, newPassword);
      setCurrentPassword('');
      setNewPassword('');
      setConfirmPassword('');
      setPwMessage('Mot de passe mis à jour avec succès (hachage scrypt côté serveur).');
    } catch (err) {
      setPwError(err instanceof Error ? err.message : 'Erreur lors du changement de mot de passe.');
    }
  };

  return (
    <div className="space-y-6 max-w-4xl">
      {/* User Profile & Security */}
      <section className="bg-white border border-slate-200 rounded-xl p-6 space-y-5">
        <div className="flex items-center gap-2.5">
          <Lock className="w-4 h-4 text-slate-700" />
          <h2 className="font-display text-base font-semibold text-slate-900">
            Compte & Sécurité d’authentification
          </h2>
        </div>

        <div className="grid grid-cols-1 sm:grid-cols-3 gap-4 p-4 bg-slate-50 border border-slate-200 rounded-lg text-xs">
          <div>
            <div className="text-slate-500">Identifiant</div>
            <div className="font-mono font-semibold text-slate-900 mt-0.5">{user.username}</div>
          </div>
          <div>
            <div className="text-slate-500">Nom complet</div>
            <div className="font-medium text-slate-900 mt-0.5">{user.fullName}</div>
          </div>
          <div>
            <div className="text-slate-500">Rôle</div>
            <div className="font-medium text-slate-900 mt-0.5">{user.role}</div>
          </div>
        </div>

        <form onSubmit={handlePasswordChange} className="space-y-4 pt-2">
          <h3 className="text-sm font-medium text-slate-800 flex items-center gap-2">
            <KeyRound className="w-4 h-4 text-slate-400" />
            <span>Modifier le mot de passe administrateur</span>
          </h3>

          {pwMessage && (
            <div className="p-3 bg-emerald-50 border border-emerald-200 rounded-lg text-xs text-emerald-800 flex items-center gap-2">
              <CheckCircle2 className="w-4 h-4 shrink-0" />
              <span>{pwMessage}</span>
            </div>
          )}
          {pwError && (
            <div className="p-3 bg-red-50 border border-red-200 rounded-lg text-xs text-red-700">{pwError}</div>
          )}

          <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">Mot de passe actuel</label>
              <input
                type="password"
                required
                value={currentPassword}
                onChange={(e) => setCurrentPassword(e.target.value)}
                className="w-full px-3 py-2 text-sm bg-white border border-slate-300 rounded-lg"
              />
            </div>
            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">Nouveau mot de passe</label>
              <input
                type="password"
                required
                minLength={6}
                value={newPassword}
                onChange={(e) => setNewPassword(e.target.value)}
                className="w-full px-3 py-2 text-sm bg-white border border-slate-300 rounded-lg"
              />
            </div>
            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">Confirmer</label>
              <input
                type="password"
                required
                minLength={6}
                value={confirmPassword}
                onChange={(e) => setConfirmPassword(e.target.value)}
                className="w-full px-3 py-2 text-sm bg-white border border-slate-300 rounded-lg"
              />
            </div>
          </div>

          <button
            type="submit"
            className="px-4 py-2 bg-[#00346A] hover:bg-[#00264F] text-white text-xs font-semibold rounded-lg transition-colors cursor-pointer"
          >
            Mettre à jour le mot de passe
          </button>
        </form>
      </section>

      {/* Power BI Service Configuration */}
      <section className="bg-white border border-slate-200 rounded-xl p-6 space-y-5">
        <div className="flex items-center gap-2.5">
          <Server className="w-4 h-4 text-[#004890]" />
          <h2 className="font-display text-base font-semibold text-slate-900">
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
            {pbiSaved && <span className="text-xs text-[#0A5C2B] font-medium">Paramètres enregistrés.</span>}
          </div>
        </form>
      </section>
    </div>
  );
};
