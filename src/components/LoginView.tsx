import React, { useState } from 'react';
import {
  createUserWithEmailAndPassword,
  signInWithEmailAndPassword,
  updateProfile,
} from 'firebase/auth';
import { Eye, EyeOff, Lock, Mail, ShieldCheck } from 'lucide-react';
import { auth } from '../firebase.ts';
import { ensureUserProfile } from '../services/firestoreProjects.ts';
import { formatUiError } from '../services/firestoreErrors.ts';
import type { AuthUser } from '../types/project.ts';
import { GerepLogo } from './GerepLogo.tsx';

interface LoginViewProps {
  onLoginSuccess: (user: AuthUser) => void;
}

const DEFAULT_EMAIL = 'direction@gerep-environnement.com';

export const LoginView: React.FC<LoginViewProps> = ({ onLoginSuccess }) => {
  const [email, setEmail] = useState(DEFAULT_EMAIL);
  const [password, setPassword] = useState('');
  const [showPassword, setShowPassword] = useState(false);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    setError(null);
    setLoading(true);

    const normalizedEmail = email.trim().toLowerCase();
    if (!normalizedEmail || !password) {
      setError('Veuillez saisir votre email et votre mot de passe.');
      setLoading(false);
      return;
    }

    try {
      let cred;
      try {
        cred = await signInWithEmailAndPassword(auth, normalizedEmail, password);
      } catch (signInErr) {
        const code =
          typeof signInErr === 'object' && signInErr !== null && 'code' in signInErr
            ? String((signInErr as { code: unknown }).code)
            : '';

        // First-time bootstrap if the default account hasn't been created in Firebase Auth yet
        if (
          (code === 'auth/invalid-credential' || code === 'auth/user-not-found') &&
          normalizedEmail === DEFAULT_EMAIL &&
          password === '123456'
        ) {
          try {
            cred = await createUserWithEmailAndPassword(auth, normalizedEmail, password);
            await updateProfile(cred.user, { displayName: 'Admin' }).catch(() => {});
          } catch (createErr) {
            const createCode =
              typeof createErr === 'object' && createErr !== null && 'code' in createErr
                ? String((createErr as { code: unknown }).code)
                : '';
            if (createCode === 'auth/email-already-in-use') {
              throw new Error('Email ou mot de passe incorrect.');
            }
            throw createErr;
          }
        } else {
          throw signInErr;
        }
      }

      const profile = await ensureUserProfile(cred.user);
      onLoginSuccess(profile);
    } catch (err) {
      const code = typeof err === 'object' && err !== null && 'code' in err ? String((err as { code: unknown }).code) : '';
      if (code === 'auth/operation-not-allowed') {
        setError(
          'Activez le fournisseur « Email/Mot de passe » dans Firebase Console → Authentication → Sign-in method → Email/Password.'
        );
      } else if (code === 'auth/invalid-credential' || code === 'auth/wrong-password' || code === 'auth/user-not-found') {
        setError('Email ou mot de passe incorrect.');
      } else if (code === 'auth/invalid-email') {
        setError('Adresse email invalide.');
      } else if (code === 'auth/too-many-requests') {
        setError('Trop de tentatives. Veuillez réessayer dans quelques instants.');
      } else {
        setError(formatUiError(err, 'Échec de la connexion.'));
      }
    } finally {
      setLoading(false);
    }
  };

  const handleFillCredentials = () => {
    setEmail(DEFAULT_EMAIL);
    setPassword('123456');
    setError(null);
  };

  return (
    <div className="min-h-screen bg-slate-50 flex flex-col lg:flex-row">
      {/* Left GEREP Environnement Architectural Panel */}
      <div className="lg:w-[46%] bg-[#00346A] text-white p-8 sm:p-12 lg:p-16 flex flex-col justify-between">
        <div>
          <div className="inline-flex items-center bg-white px-4 py-2.5 rounded-xl border border-white/20">
            <GerepLogo />
          </div>

          <div className="mt-14 max-w-md">
            <div className="w-12 h-1 bg-[#6BB832] rounded-full mb-5" />
            <h1 className="font-display text-3xl sm:text-4xl font-bold tracking-tight text-white leading-tight [text-wrap:balance]">
              GEREP Project Management
            </h1>
            <p className="mt-4 text-base text-blue-100/90 leading-relaxed">
              Plateforme unifiée de pilotage du portefeuille projets, import Excel structuré, suivi des phases,
              planification Gantt et intégration Power BI.
            </p>
          </div>
        </div>

        <div className="mt-12 pt-8 border-t border-white/15 space-y-4">
          <div className="grid grid-cols-3 gap-6">
            <div>
              <div className="font-mono text-xl font-semibold text-[#6BB832] tabular-nums">7</div>
              <div className="text-xs text-blue-100/80 mt-0.5">Feuilles Excel structurées</div>
            </div>
            <div>
              <div className="font-mono text-xl font-semibold text-[#6BB832] tabular-nums">BI</div>
              <div className="text-xs text-blue-100/80 mt-0.5">Tableaux de bord natifs</div>
            </div>
            <div>
              <div className="font-mono text-xl font-semibold text-[#6BB832] tabular-nums">360°</div>
              <div className="text-xs text-blue-100/80 mt-0.5">Suivi Délais, Budget & RH</div>
            </div>
          </div>
          <p className="text-xs text-blue-200/75">
            Authentification persistante par email et stockage Cloud Firestore partagé pour accéder aux mêmes projets depuis n’importe quel lien.
          </p>
        </div>
      </div>

      {/* Right Login Card */}
      <div className="flex-1 flex items-center justify-center p-6 sm:p-12">
        <div className="w-full max-w-md bg-white border border-slate-200 rounded-xl p-8">
          <div className="mb-8">
            <h2 className="font-display text-2xl font-bold text-[#00346A]">Connexion à l’espace projet</h2>
            <p className="text-sm text-slate-500 mt-1.5">
              Connectez-vous avec votre email professionnel GEREP Environnement pour accéder au portefeuille.
            </p>
          </div>

          {error && (
            <div
              role="alert"
              className="mb-6 p-3.5 rounded-lg bg-red-50 border border-red-200 text-sm text-red-700"
            >
              {error}
            </div>
          )}

          <form onSubmit={handleSubmit} className="space-y-5">
            <div>
              <label htmlFor="email" className="block text-sm font-medium text-slate-700 mb-1.5">
                Email
              </label>
              <div className="relative">
                <Mail className="w-4 h-4 text-slate-400 absolute left-3.5 top-1/2 -translate-y-1/2 pointer-events-none" />
                <input
                  id="email"
                  type="email"
                  autoComplete="email"
                  required
                  value={email}
                  onChange={(e) => setEmail(e.target.value)}
                  placeholder="direction@gerep-environnement.com"
                  className="w-full pl-10 pr-4 py-2.5 text-sm bg-white border border-slate-300 rounded-lg text-slate-900 placeholder:text-slate-400 focus:outline-none focus:ring-2 focus:ring-[#004890] focus:border-[#004890]"
                />
              </div>
            </div>

            <div>
              <label htmlFor="password" className="block text-sm font-medium text-slate-700 mb-1.5">
                Mot de passe
              </label>
              <div className="relative">
                <Lock className="w-4 h-4 text-slate-400 absolute left-3.5 top-1/2 -translate-y-1/2 pointer-events-none" />
                <input
                  id="password"
                  type={showPassword ? 'text' : 'password'}
                  autoComplete="current-password"
                  required
                  value={password}
                  onChange={(e) => setPassword(e.target.value)}
                  placeholder="••••••"
                  className="w-full pl-10 pr-11 py-2.5 text-sm bg-white border border-slate-300 rounded-lg text-slate-900 placeholder:text-slate-400 focus:outline-none focus:ring-2 focus:ring-[#004890] focus:border-[#004890]"
                />
                <button
                  type="button"
                  onClick={() => setShowPassword((prev) => !prev)}
                  aria-label={showPassword ? 'Masquer le mot de passe' : 'Afficher le mot de passe'}
                  className="absolute right-3 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-700 p-1 cursor-pointer"
                >
                  {showPassword ? <EyeOff className="w-4 h-4" /> : <Eye className="w-4 h-4" />}
                </button>
              </div>
            </div>

            <button
              type="submit"
              disabled={loading}
              className="w-full py-2.5 px-4 bg-[#004890] hover:bg-[#00346A] disabled:bg-slate-400 text-white text-sm font-semibold rounded-lg transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-[#004890] focus-visible:ring-offset-2 cursor-pointer"
            >
              {loading ? 'Connexion en cours...' : 'Login'}
            </button>
          </form>

          <div className="mt-6 pt-6 border-t border-slate-200 flex items-center justify-between gap-4">
            <div className="flex items-center gap-2 text-xs text-slate-500 min-w-0">
              <ShieldCheck className="w-4 h-4 text-[#0A5C2B] shrink-0" />
              <span className="truncate">
                <span className="font-mono text-slate-700">direction@gerep-environnement.com</span> /{' '}
                <span className="font-mono text-slate-700">123456</span>
              </span>
            </div>
            <button
              type="button"
              onClick={handleFillCredentials}
              className="text-xs font-semibold text-[#004890] hover:text-[#00346A] whitespace-nowrap shrink-0 cursor-pointer"
            >
              Pré-remplir
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};
