import type { Project, ProjectStatus, TaskStatus } from '../types/project.ts';

export function formatCurrency(amount: number, currency = 'TND'): string {
  const safe = Number.isFinite(amount) ? amount : 0;
  return `${new Intl.NumberFormat('en-US', {
    minimumFractionDigits: 0,
    maximumFractionDigits: 0,
  }).format(Math.round(safe))} ${currency}`;
}

export function formatCompactK(amount: number, suffix = ''): string {
  const safe = Number.isFinite(amount) ? amount : 0;
  if (safe === 0) return suffix ? `0 ${suffix}`.trim() : '0';
  if (Math.abs(safe) >= 1_000_000) {
    const m = (safe / 1_000_000).toFixed(2).replace(/\.00$/, '');
    return suffix ? `${m}M ${suffix}` : `${m}M`;
  }
  if (Math.abs(safe) >= 1_000) {
    const k = Math.round(safe / 1_000);
    return suffix ? `${k}K ${suffix}` : `${k}K`;
  }
  return suffix ? `${Math.round(safe)} ${suffix}` : `${Math.round(safe)}`;
}

export function formatCompactCurrency(amount: number, currency = 'TND'): string {
  return formatCompactK(amount, currency);
}

export function formatDateFr(isoDate: string): string {
  if (!isoDate) return '—';
  const match = isoDate.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (!match) return isoDate;
  return `${match[3]}/${match[2]}/${match[1]}`;
}

export function formatDateLongFr(isoDate: string): string {
  if (!isoDate) return '';
  const match = isoDate.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (!match) return isoDate;
  const date = new Date(Date.UTC(Number(match[1]), Number(match[2]) - 1, Number(match[3])));
  return new Intl.DateTimeFormat('fr-FR', {
    weekday: 'long',
    day: 'numeric',
    month: 'long',
    year: 'numeric',
    timeZone: 'UTC',
  }).format(date);
}

export function getProjectDeliveryDisplay(project: Project): {
  isDelivered: boolean;
  label: string;
  detail: string;
} {
  const progressText = (project.phaseProgressText || '').trim();
  if (project.lastDeliveryDate) {
    const dateFr = formatDateFr(project.lastDeliveryDate);
    return {
      isDelivered: true,
      label: `Remis le ${dateFr}`,
      detail: progressText || `Remis le ${dateFr}`,
    };
  }
  const remisMatch = progressText.match(/remis\s+(?:le\s+)?(\d{1,2}[/-]\d{1,2}[/-]\d{4})/i);
  if (remisMatch?.[1]) {
    const normalized = remisMatch[1].replace(/-/g, '/');
    return {
      isDelivered: true,
      label: `Remis le ${normalized}`,
      detail: progressText,
    };
  }
  return {
    isDelivered: false,
    label: `${project.progress}%`,
    detail: progressText,
  };
}

export function formatFileSize(bytes: number): string {
  if (!bytes || bytes <= 0) return 'Modèle référentiel';
  if (bytes >= 1024 * 1024) return `${(bytes / (1024 * 1024)).toFixed(2)} Mo`;
  return `${Math.round(bytes / 1024)} Ko`;
}

export function getProjectStatusStyle(status: ProjectStatus): {
  textClass: string;
  barColor: string;
  label: string;
} {
  switch (status) {
    case 'Achevé':
      return { textClass: 'text-[#0A5C2B]', barColor: '#6BB832', label: 'Achevé' };
    case 'En retard':
      return { textClass: 'text-red-700', barColor: '#dc2626', label: 'En retard' };
    case 'Non démarré':
      return { textClass: 'text-slate-600', barColor: '#64748b', label: 'Non démarré' };
    case 'En cours':
    default:
      return { textClass: 'text-[#004890]', barColor: '#004890', label: 'En cours' };
  }
}

export function getTaskStatusStyle(status: TaskStatus): {
  textClass: string;
  barColor: string;
} {
  switch (status) {
    case 'Terminé':
      return { textClass: 'text-[#0A5C2B]', barColor: '#6BB832' };
    case 'En retard':
    case 'Bloqué':
      return { textClass: 'text-red-700', barColor: '#dc2626' };
    case "En attente d'OS":
      return { textClass: 'text-amber-700', barColor: '#d97706' };
    case 'Non démarré':
    case 'À faire':
      return { textClass: 'text-slate-600', barColor: '#64748b' };
    case 'En cours':
    default:
      return { textClass: 'text-[#004890]', barColor: '#004890' };
  }
}
