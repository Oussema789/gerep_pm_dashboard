/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import { useCallback, useEffect, useState } from 'react';
import { onAuthStateChanged, signOut } from 'firebase/auth';
import { FileSpreadsheet, FolderPlus, Menu } from 'lucide-react';
import { auth } from './firebase.ts';
import type { AuthUser, PortfolioSummary, Project, ProjectOverviewMeta } from './types/project.ts';
import { deleteProject, fetchPortfolioSnapshot } from './services/api.ts';
import { ensureUserProfile } from './services/firestoreProjects.ts';
import { formatUiError } from './services/firestoreErrors.ts';
import { GerepLogo } from './components/GerepLogo.tsx';
import { LoginView } from './components/LoginView.tsx';
import { Sidebar, type NavSection } from './components/Sidebar.tsx';
import { OverviewDashboard } from './components/OverviewDashboard.tsx';
import { AllProjectsView } from './components/AllProjectsView.tsx';
import { ProjectDetailsView } from './components/ProjectDetailsView.tsx';
import { AddNewProjectView } from './components/AddNewProjectView.tsx';
import { PowerBiReportsView } from './components/PowerBiReportsView.tsx';
import { SettingsView } from './components/SettingsView.tsx';
import { ExcelUploadModal } from './components/ExcelUploadModal.tsx';

const SECTION_TITLES: Record<NavSection, string> = {
  overview: 'Overview — 01-Sommaire',
  'all-projects': 'All Projects',
  'project-details': 'Project Details',
  'add-project': 'Add New Project',
  'powerbi-reports': 'Power BI Reports',
  settings: 'Settings',
};

function readInitialProjectFromUrl(): string | null {
  if (typeof window === 'undefined') return null;
  const param = new URLSearchParams(window.location.search).get('project');
  return param && /^[a-zA-Z0-9_-]{1,128}$/.test(param) ? param : null;
}

function syncProjectQueryParam(projectId: string | null): void {
  if (typeof window === 'undefined') return;
  const url = new URL(window.location.href);
  if (projectId) {
    url.searchParams.set('project', projectId);
  } else {
    url.searchParams.delete('project');
  }
  window.history.replaceState(null, '', url.toString());
}

export default function App() {
  const [authReady, setAuthReady] = useState(false);
  const [user, setUser] = useState<AuthUser | null>(null);
  const [initialUrlProject] = useState<string | null>(() => readInitialProjectFromUrl());

  const [activeSection, setActiveSection] = useState<NavSection>(() =>
    readInitialProjectFromUrl() ? 'project-details' : 'overview'
  );
  const [mobileMenuOpen, setMobileMenuOpen] = useState(false);
  const [excelModalOpen, setExcelModalOpen] = useState(false);

  const [projects, setProjects] = useState<Project[]>([]);
  const [projectMeta, setProjectMeta] = useState<ProjectOverviewMeta[]>([]);
  const [summary, setSummary] = useState<PortfolioSummary | null>(null);
  const [loadingData, setLoadingData] = useState(false);
  const [dataError, setDataError] = useState<string | null>(null);

  const [selectedProjectId, setSelectedProjectId] = useState<string | null>(() => readInitialProjectFromUrl());
  const [editingProjectId, setEditingProjectId] = useState<string | null>(null);

  useEffect(() => {
    const unsubscribe = onAuthStateChanged(auth, (firebaseUser) => {
      if (!firebaseUser) {
        setUser(null);
        setAuthReady(true);
        return;
      }

      void ensureUserProfile(firebaseUser)
        .then((profile) => {
          setUser(profile);
        })
        .catch((err) => {
          setDataError(formatUiError(err, 'Erreur lors du chargement du profil utilisateur.'));
          setUser({
            id: firebaseUser.uid,
            uid: firebaseUser.uid,
            username: firebaseUser.email || firebaseUser.uid,
            fullName:
              firebaseUser.displayName && !/sofiene\s+elleuch/i.test(firebaseUser.displayName)
                ? firebaseUser.displayName
                : 'Admin',
            role: 'Chef de projet',
            email: firebaseUser.email || '',
          });
        })
        .finally(() => {
          setAuthReady(true);
        });
    });

    return () => unsubscribe();
  }, []);

  const refreshPortfolio = useCallback(async () => {
    setLoadingData(true);
    setDataError(null);
    try {
      const snapshot = await fetchPortfolioSnapshot();
      setProjects(snapshot.projects);
      setProjectMeta(snapshot.meta);
      setSummary(snapshot.summary);
      setSelectedProjectId((prev) => {
        if (prev && snapshot.projects.some((p) => p.id === prev)) return prev;
        if (initialUrlProject && snapshot.projects.some((p) => p.id === initialUrlProject)) {
          return initialUrlProject;
        }
        const p40526 = snapshot.projects.find((p) => p.projectCode === '405-26');
        return p40526?.id ?? snapshot.projects[0]?.id ?? null;
      });
    } catch (err) {
      setDataError(formatUiError(err, 'Erreur lors du chargement du portefeuille.'));
    } finally {
      setLoadingData(false);
    }
  }, [initialUrlProject]);

  useEffect(() => {
    if (authReady && user) {
      void refreshPortfolio();
    }
  }, [authReady, user, refreshPortfolio]);

  useEffect(() => {
    if (activeSection === 'project-details' && selectedProjectId) {
      syncProjectQueryParam(selectedProjectId);
    } else if (activeSection !== 'project-details') {
      syncProjectQueryParam(null);
    }
  }, [activeSection, selectedProjectId]);

  const handleLoginSuccess = (authenticatedUser: AuthUser) => {
    setUser(authenticatedUser);
    setActiveSection(initialUrlProject ? 'project-details' : 'overview');
  };

  const handleLogout = async () => {
    await signOut(auth);
    setUser(null);
    setProjects([]);
    setProjectMeta([]);
    setSummary(null);
    setSelectedProjectId(null);
    setEditingProjectId(null);
    syncProjectQueryParam(null);
  };

  const handleSelectSection = (section: NavSection) => {
    if (section === 'add-project') {
      setEditingProjectId(null);
    }
    setActiveSection(section);
  };

  const handleOpenProject = (projectId: string) => {
    setSelectedProjectId(projectId);
    setActiveSection('project-details');
  };

  const handleEditProject = (projectId: string) => {
    setEditingProjectId(projectId);
    setActiveSection('add-project');
  };

  const handleDeleteProject = async (projectId: string) => {
    await deleteProject(projectId);
    if (selectedProjectId === projectId) {
      setSelectedProjectId(null);
    }
    if (editingProjectId === projectId) {
      setEditingProjectId(null);
    }
    if (activeSection === 'project-details' || activeSection === 'add-project') {
      setActiveSection('overview');
    }
    await refreshPortfolio();
  };

  const handleSavedProject = async (projectId: string) => {
    setEditingProjectId(null);
    setSelectedProjectId(projectId);
    setActiveSection('project-details');
    await refreshPortfolio();
  };

  if (!authReady) {
    return (
      <div className="min-h-screen bg-slate-50 flex flex-col items-center justify-center p-6 gap-4">
        <GerepLogo />
        <div className="w-32 h-1 bg-[#6BB832] rounded-full animate-pulse" />
        <p className="text-xs text-slate-500 font-medium">Chargement de la session GEREP...</p>
      </div>
    );
  }

  if (!user) {
    return <LoginView onLoginSuccess={handleLoginSuccess} />;
  }

  return (
    <div className="min-h-screen bg-slate-100/70 flex">
      <Sidebar
        activeSection={activeSection}
        onSelectSection={handleSelectSection}
        onLogout={() => void handleLogout()}
        user={user}
        mobileOpen={mobileMenuOpen}
        onCloseMobile={() => setMobileMenuOpen(false)}
      />

      <div className="flex-1 min-w-0 flex flex-col">
        {/* Top Workspace Header */}
        <header className="bg-white border-b border-slate-200 px-4 sm:px-6 lg:px-8 py-3 flex items-center justify-between gap-4 sticky top-0 z-30">
          <div className="flex items-center gap-3 min-w-0">
            <button
              type="button"
              onClick={() => setMobileMenuOpen(true)}
              aria-label="Ouvrir le menu"
              className="lg:hidden p-2 -ml-2 text-slate-600 hover:text-slate-900 rounded-lg"
            >
              <Menu className="w-5 h-5" />
            </button>
            <div className="flex items-center gap-2 text-sm min-w-0">
              <span className="text-slate-400 hidden sm:inline whitespace-nowrap">GEREP</span>
              <span className="text-slate-300 hidden sm:inline">/</span>
              <h1 className="font-display font-semibold text-slate-900 truncate">
                {activeSection === 'add-project' && editingProjectId
                  ? 'Modifier le projet'
                  : SECTION_TITLES[activeSection]}
              </h1>
            </div>
          </div>

          <div className="flex items-center gap-2.5 shrink-0">
            <button
              type="button"
              onClick={() => setExcelModalOpen(true)}
              className="inline-flex items-center gap-1.5 px-3 py-2 bg-[#0A5C2B] hover:bg-[#084A22] text-white text-xs font-semibold rounded-lg transition-colors whitespace-nowrap shrink-0 cursor-pointer"
            >
              <FileSpreadsheet className="w-3.5 h-3.5" />
              <span>Importer Excel</span>
            </button>

            {activeSection !== 'add-project' && (
              <button
                type="button"
                onClick={() => handleSelectSection('add-project')}
                className="inline-flex items-center gap-1.5 px-3 py-2 bg-[#004890] hover:bg-[#00346A] text-white text-xs font-semibold rounded-lg transition-colors whitespace-nowrap shrink-0 cursor-pointer"
              >
                <FolderPlus className="w-3.5 h-3.5" />
                <span>Add New Project</span>
              </button>
            )}
          </div>
        </header>

        {/* Main Content Viewport */}
        <main className="flex-1 p-4 sm:p-6 max-w-[1440px] w-full mx-auto">
          {dataError && (
            <div role="alert" className="mb-6 p-4 bg-red-50 border border-red-200 rounded-xl text-sm text-red-700">
              {dataError}
            </div>
          )}

          {activeSection === 'overview' && (
            <OverviewDashboard
              projects={projects}
              projectMeta={projectMeta}
              summary={summary}
              loading={loadingData}
              onOpenProject={handleOpenProject}
              onEditProject={handleEditProject}
              onDeleteProject={handleDeleteProject}
              onAddNewProject={() => handleSelectSection('add-project')}
              onOpenExcelModal={() => setExcelModalOpen(true)}
            />
          )}

          {activeSection === 'all-projects' && (
            <AllProjectsView
              projects={projects}
              onOpenProject={handleOpenProject}
              onEditProject={handleEditProject}
              onDeleteProject={handleDeleteProject}
              onAddNewProject={() => handleSelectSection('add-project')}
              onOpenExcelModal={() => setExcelModalOpen(true)}
            />
          )}

          {activeSection === 'project-details' && (
            <ProjectDetailsView
              projects={projects}
              selectedProjectId={selectedProjectId}
              onSelectProject={(id) => setSelectedProjectId(id)}
              onBackToOverview={() => setActiveSection('overview')}
              onEditProject={handleEditProject}
              onDeleteProject={handleDeleteProject}
              onAddNewProject={() => handleSelectSection('add-project')}
              onOpenExcelModal={() => setExcelModalOpen(true)}
              onProjectUpdated={refreshPortfolio}
            />
          )}

          {activeSection === 'add-project' && (
            <AddNewProjectView
              editingProjectId={editingProjectId}
              onCancelEdit={() => {
                setEditingProjectId(null);
                setActiveSection('all-projects');
              }}
              onSavedProject={handleSavedProject}
              onDeleteProject={handleDeleteProject}
            />
          )}

          {activeSection === 'powerbi-reports' && (
            <PowerBiReportsView
              projects={projects}
              onOpenProjectDashboard={handleOpenProject}
            />
          )}

          {activeSection === 'settings' && <SettingsView user={user} />}
        </main>
      </div>

      <ExcelUploadModal
        open={excelModalOpen}
        onClose={() => setExcelModalOpen(false)}
        onImportedProject={handleSavedProject}
      />
    </div>
  );
}
