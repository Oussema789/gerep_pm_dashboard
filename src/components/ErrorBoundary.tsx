import React from 'react';
import { formatUiError } from '../services/firestoreErrors.ts';
import { GerepLogo } from './GerepLogo.tsx';

interface ErrorBoundaryState {
  hasError: boolean;
  message: string;
}

export class ErrorBoundary extends React.Component<{ children: React.ReactNode }, ErrorBoundaryState> {
  constructor(props: { children: React.ReactNode }) {
    super(props);
    this.state = { hasError: false, message: '' };
  }

  static getDerivedStateFromError(error: Error): ErrorBoundaryState {
    return {
      hasError: true,
      message: formatUiError(error, 'Une erreur inattendue est survenue.'),
    };
  }

  render() {
    if (this.state.hasError) {
      return (
        <div className="min-h-screen bg-slate-50 flex items-center justify-center p-6">
          <div className="max-w-md w-full bg-white border border-slate-200 rounded-xl p-8 text-center space-y-5">
            <div className="flex justify-center">
              <GerepLogo />
            </div>
            <div className="w-10 h-1 bg-[#6BB832] rounded-full mx-auto" />
            <h1 className="font-display text-lg font-bold text-[#00346A]">Erreur d’affichage</h1>
            <p className="text-xs text-red-700 bg-red-50 border border-red-200 rounded-lg p-3">
              {this.state.message}
            </p>
            <button
              type="button"
              onClick={() => window.location.reload()}
              className="px-4 py-2 bg-[#004890] hover:bg-[#00346A] text-white text-xs font-semibold rounded-lg transition-colors cursor-pointer"
            >
              Recharger l’application
            </button>
          </div>
        </div>
      );
    }

    return this.props.children;
  }
}
