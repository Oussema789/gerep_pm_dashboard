import React from 'react';
import {
  BarChart3,
  FolderKanban,
  FolderPlus,
  LayoutDashboard,
  LogOut,
  PieChart,
  Settings,
  X,
} from 'lucide-react';
import type { AuthUser } from '../types/project.ts';
import { GerepLogo } from './GerepLogo.tsx';

export type NavSection =
  | 'overview'
  | 'all-projects'
  | 'project-details'
  | 'add-project'
  | 'powerbi-reports'
  | 'settings';

interface SidebarProps {
  activeSection: NavSection;
  onSelectSection: (section: NavSection) => void;
  onLogout: () => void;
  user: AuthUser;
  mobileOpen: boolean;
  onCloseMobile: () => void;
}

export const Sidebar: React.FC<SidebarProps> = ({
  activeSection,
  onSelectSection,
  onLogout,
  user,
  mobileOpen,
  onCloseMobile,
}) => {

  const navItems: Array<{ id: NavSection; label: string; icon: React.ReactNode }> = [
    { id: 'overview', label: 'Overview', icon: <LayoutDashboard className="w-4 h-4 shrink-0" /> },
    { id: 'all-projects', label: 'All Projects', icon: <FolderKanban className="w-4 h-4 shrink-0" /> },
    { id: 'project-details', label: 'Project Details', icon: <BarChart3 className="w-4 h-4 shrink-0" /> },
    { id: 'add-project', label: 'Add New Project', icon: <FolderPlus className="w-4 h-4 shrink-0" /> },
    { id: 'powerbi-reports', label: 'Power BI Reports', icon: <PieChart className="w-4 h-4 shrink-0" /> },
    { id: 'settings', label: 'Settings', icon: <Settings className="w-4 h-4 shrink-0" /> },
  ];

  const handleNav = (id: NavSection) => {
    onSelectSection(id);
    onCloseMobile();
  };

  const sidebarContent = (
    <div className="h-full w-64 bg-[#00346A] text-white flex flex-col justify-between select-none">
      <div>
        {/* Official GEREP Environnement Brand Header */}
        <div className="p-4 border-b border-white/15 flex items-center justify-between gap-2">
          <div className="bg-white rounded-lg px-2.5 py-1.5 flex items-center justify-center flex-1 min-w-0">
            <GerepLogo compact />
          </div>
          <button
            type="button"
            onClick={onCloseMobile}
            aria-label="Fermer le menu"
            className="lg:hidden p-1.5 text-blue-100 hover:text-white rounded-md shrink-0"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        {/* Subtle brand green accent rule */}
        <div className="h-1 bg-[#6BB832]" />

        {/* Navigation Items */}
        <nav aria-label="Navigation principale" className="px-3 py-4 space-y-1">
          {navItems.map((item) => {
            const active = activeSection === item.id;
            return (
              <button
                key={item.id}
                type="button"
                onClick={() => handleNav(item.id)}
                className={`w-full flex items-center gap-3 px-3 py-2.5 rounded-lg text-sm font-medium transition-colors whitespace-nowrap cursor-pointer ${
                  active
                    ? 'bg-[#0A5C2B] text-white'
                    : 'text-blue-100/90 hover:bg-[#004890] hover:text-white'
                }`}
              >
                {item.icon}
                <span className="truncate">{item.label}</span>
              </button>
            );
          })}
        </nav>
      </div>

      {/* Footer User & Logout */}
      <div className="p-3 border-t border-white/15 space-y-2">
        <div className="px-3 py-1.5">
          <div className="text-xs font-semibold text-white truncate">{user.fullName}</div>
          <div className="text-[11px] text-blue-200/80 truncate">{user.role}</div>
        </div>

        <button
          type="button"
          onClick={onLogout}
          className="w-full flex items-center gap-3 px-3 py-2.5 rounded-lg text-sm font-medium text-blue-100/90 hover:bg-[#004890] hover:text-white transition-colors whitespace-nowrap cursor-pointer"
        >
          <LogOut className="w-4 h-4 shrink-0" />
          <span>Logout</span>
        </button>
      </div>
    </div>
  );

  return (
    <>
      {/* Desktop persistent sidebar */}
      <aside className="hidden lg:block w-64 shrink-0 h-screen sticky top-0">{sidebarContent}</aside>

      {/* Mobile overlay drawer */}
      {mobileOpen && (
        <div className="fixed inset-0 z-50 lg:hidden flex">
          <div className="fixed inset-0 bg-[#00346A]/60" onClick={onCloseMobile} aria-hidden="true" />
          <div className="relative z-10 h-full">{sidebarContent}</div>
        </div>
      )}
    </>
  );
};
