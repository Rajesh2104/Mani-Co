import React, { useEffect, useState } from 'react';
import { api } from './api.js';
import LoginView from './components/LoginView.jsx';
import DashboardView from './components/DashboardView.jsx';
import SpreadsheetWorkspace from './components/SpreadsheetWorkspace.jsx';

export default function App() {
  const [user, setUser] = useState(null);
  const [checkingAuth, setCheckingAuth] = useState(true);
  const [openWorkbookId, setOpenWorkbookId] = useState(null);

  useEffect(() => {
    api
      .me()
      .then((res) => setUser(res.user || null))
      .catch(() => setUser(null))
      .finally(() => setCheckingAuth(false));
  }, []);

  async function handleLogout() {
    try {
      await api.logout();
    } catch {
      // ignore
    }
    setUser(null);
    setOpenWorkbookId(null);
  }

  if (checkingAuth) {
    return (
      <div className="loading-screen">
        <span>Checking session…</span>
      </div>
    );
  }

  if (!user) {
    return <LoginView onLogin={(u) => setUser(u)} />;
  }

  if (openWorkbookId) {
    return (
      <SpreadsheetWorkspace
        user={user}
        workbookId={openWorkbookId}
        onBack={() => setOpenWorkbookId(null)}
        onLogout={handleLogout}
      />
    );
  }

  return (
    <DashboardView
      user={user}
      onOpenWorkbook={(id) => setOpenWorkbookId(id)}
      onLogout={handleLogout}
    />
  );
}
