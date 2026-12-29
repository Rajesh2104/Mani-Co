import React, { useEffect, useRef, useState } from 'react';
import {
  FileSpreadsheet,
  Upload,
  Plus,
  Users,
  KeyRound,
  LogOut,
  Search,
  Download,
  Trash2,
  Pencil,
  Clock,
  Shield,
  X,
} from 'lucide-react';
import { api } from '../api.js';
import { formatRelativeTime, formatTimestamp, getInitials } from '../utils/formatters.js';
import { ChangePasswordModal, UserManagementModal } from './UserManagementModal.jsx';
import SheetAccessModal from './SheetAccessModal.jsx';

export default function DashboardView({ user, onOpenWorkbook, onLogout }) {
  const [workbooks, setWorkbooks] = useState([]);
  const [loading, setLoading] = useState(true);
  const [search, setSearch] = useState('');
  const [error, setError] = useState('');
  const [uploading, setUploading] = useState(false);
  const [dragActive, setDragActive] = useState(false);

  const [showNewModal, setShowNewModal] = useState(false);
  const [newName, setNewName] = useState('');
  const [newTemplate, setNewTemplate] = useState('blank');
  const [creating, setCreating] = useState(false);

  const [renameTarget, setRenameTarget] = useState(null);
  const [renameValue, setRenameValue] = useState('');

  const [showUsersModal, setShowUsersModal] = useState(false);
  const [showChangePw, setShowChangePw] = useState(false);
  const [accessTarget, setAccessTarget] = useState(null);

  const fileInputRef = useRef(null);

  async function loadWorkbooks() {
    setLoading(true);
    try {
      const res = await api.listWorkbooks();
      setWorkbooks(res.workbooks || []);
    } catch (err) {
      setError(err.message);
    } finally {
      setLoading(false);
    }
  }

  useEffect(() => {
    loadWorkbooks();
  }, []);

  async function handleFiles(fileList) {
    const file = fileList?.[0];
    if (!file) return;
    setError('');
    setUploading(true);
    try {
      const res = await api.uploadWorkbook(file, file.name, '');
      await loadWorkbooks();
      onOpenWorkbook(res.workbook.id);
    } catch (err) {
      setError(err.message);
    } finally {
      setUploading(false);
      if (fileInputRef.current) fileInputRef.current.value = '';
    }
  }

  async function handleCreateWorkbook(e) {
    e.preventDefault();
    setError('');
    setCreating(true);
    try {
      const name = newName.trim() || 'Untitled.xlsx';
      const finalName = /\.(xlsx|csv)$/i.test(name) ? name : `${name}.xlsx`;
      const res = await api.createWorkbook({
        name: finalName,
        description: '',
        template: newTemplate,
      });
      setShowNewModal(false);
      setNewName('');
      setNewTemplate('blank');
      onOpenWorkbook(res.workbook.id);
    } catch (err) {
      setError(err.message);
    } finally {
      setCreating(false);
    }
  }

  async function handleRename(e) {
    e.preventDefault();
    if (!renameTarget) return;
    try {
      await api.renameWorkbook(renameTarget.id, { name: renameValue.trim() });
      setRenameTarget(null);
      await loadWorkbooks();
    } catch (err) {
      setError(err.message);
    }
  }

  async function handleDelete(wb) {
    if (!window.confirm(`Delete "${wb.name}"?`)) return;
    try {
      await api.deleteWorkbook(wb.id);
      await loadWorkbooks();
    } catch (err) {
      setError(err.message);
    }
  }

  const filtered = workbooks.filter((w) => {
    const q = search.trim().toLowerCase();
    if (!q) return true;
    return (
      w.name.toLowerCase().includes(q) ||
      (w.updatedBy || '').toLowerCase().includes(q) ||
      (w.updatedByName || '').toLowerCase().includes(q)
    );
  });

  const canEdit = user.role !== 'viewer';

  return (
    <div
      className={`dashboard-page ${dragActive ? 'drag-overlay-active' : ''}`}
      onDragOver={(e) => {
        if (!canEdit) return;
        e.preventDefault();
        setDragActive(true);
      }}
      onDragLeave={(e) => {
        if (e.currentTarget === e.target) setDragActive(false);
      }}
      onDrop={(e) => {
        if (!canEdit) return;
        e.preventDefault();
        setDragActive(false);
        handleFiles(e.dataTransfer.files);
      }}
    >
      <header className="topbar">
        <div className="topbar-left">
          <div className="brand-inline">
            <FileSpreadsheet size={20} />
            <span>SheetVault</span>
          </div>
        </div>

        <div className="topbar-right">
          <div className="user-chip">
            <span className="avatar-circle" style={{ background: user.color }}>
              {getInitials(user.displayName)}
            </span>
            <span className="user-chip-name">{user.displayName}</span>
            <code>{user.userId}</code>
          </div>

          {user.role === 'admin' && (
            <button className="btn btn-secondary btn-sm" onClick={() => setShowUsersModal(true)}>
              <Users size={14} />
              <span>Users</span>
            </button>
          )}

          <button className="btn btn-ghost btn-sm" onClick={() => setShowChangePw(true)}>
            <KeyRound size={14} />
            <span>Password</span>
          </button>

          <button className="btn btn-ghost btn-sm" onClick={onLogout}>
            <LogOut size={14} />
            <span>Logout</span>
          </button>
        </div>
      </header>

      <main className="dashboard-main">
        {error && (
          <div className="alert alert-error">
            <span>{error}</span>
            <button className="icon-btn" onClick={() => setError('')}><X size={14} /></button>
          </div>
        )}

        <div className="dashboard-actions-bar">
          <div className="search-box">
            <Search size={15} />
            <input
              type="text"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder="Search sheets..."
            />
          </div>

          {canEdit && (
            <div className="action-buttons">
              <input
                ref={fileInputRef}
                type="file"
                accept=".xlsx,.csv"
                style={{ display: 'none' }}
                onChange={(e) => handleFiles(e.target.files)}
              />
              <button
                className="btn btn-secondary btn-sm"
                onClick={() => fileInputRef.current?.click()}
                disabled={uploading}
              >
                <Upload size={15} />
                <span>{uploading ? 'Uploading…' : 'Upload .xlsx / .csv'}</span>
              </button>
              <button className="btn btn-primary btn-sm" onClick={() => setShowNewModal(true)}>
                <Plus size={15} />
                <span>New Sheet</span>
              </button>
            </div>
          )}
        </div>

        {loading ? (
          <div className="empty-state">Loading…</div>
        ) : filtered.length === 0 ? (
          <div className="empty-state">
            <FileSpreadsheet size={34} />
            <h3>No sheets yet</h3>
            {canEdit && (
              <div style={{ marginTop: 12, display: 'flex', gap: 8, justifyContent: 'center' }}>
                <button className="btn btn-secondary btn-sm" onClick={() => fileInputRef.current?.click()}>
                  Upload Excel
                </button>
                <button className="btn btn-primary btn-sm" onClick={() => setShowNewModal(true)}>
                  New Sheet
                </button>
              </div>
            )}
          </div>
        ) : (
          <div className="workbook-grid">
            {filtered.map((wb) => (
              <div key={wb.id} className="workbook-card">
                <div className="wb-card-top">
                  <div className="wb-icon" onClick={() => onOpenWorkbook(wb.id)}>
                    <FileSpreadsheet size={20} />
                  </div>
                  <div className="wb-title-block">
                    <h3 onClick={() => onOpenWorkbook(wb.id)}>{wb.name}</h3>
                    <div className="wb-sub-row">
                      <span>{wb.updatedByName} (<code>{wb.updatedBy}</code>)</span>
                      <span>·</span>
                      <span title={formatTimestamp(wb.updatedAt)}>
                        <Clock size={11} style={{ marginRight: 3, verticalAlign: '-1px' }} />
                        {formatRelativeTime(wb.updatedAt) || formatTimestamp(wb.updatedAt)}
                      </span>
                    </div>
                  </div>
                  <span className="version-pill">v{wb.currentVersionNum}</span>
                </div>

                <div className="wb-card-footer">
                  <div className="wb-counts">
                    <span>{wb.versionCount} {wb.versionCount === 1 ? 'version' : 'versions'}</span>
                    <span>·</span>
                    <span>{wb.editCount} {wb.editCount === 1 ? 'edit' : 'edits'}</span>
                  </div>

                  <div className="wb-card-actions">
                    <button className="btn btn-primary btn-xs" onClick={() => onOpenWorkbook(wb.id)}>
                      {wb.myAccess === 'read' ? 'View' : 'Open'}
                    </button>
                    {wb.myAccess === 'read' && (
                      <span className="tag-badge amber">Read-Only</span>
                    )}
                    <a
                      className="btn btn-secondary btn-xs"
                      href={api.getExportUrl(wb.id, wb.currentVersionNum, { highlights: false })}
                      download
                      title="Download latest .xlsx"
                    >
                      <Download size={13} />
                    </a>
                    {wb.myAccess === 'owner' && (
                      <button
                        className="btn btn-ghost btn-xs"
                        onClick={() => setAccessTarget(wb)}
                        title="Manage sheet access"
                      >
                        <Shield size={13} />
                      </button>
                    )}
                    {(wb.myAccess === 'owner' || wb.myAccess === 'edit') && (
                      <button
                        className="btn btn-ghost btn-xs"
                        onClick={() => {
                          setRenameTarget(wb);
                          setRenameValue(wb.name);
                        }}
                        title="Rename"
                      >
                        <Pencil size={13} />
                      </button>
                    )}
                    {wb.myAccess === 'owner' && (
                      <button
                        className="btn btn-ghost btn-xs danger-text"
                        onClick={() => handleDelete(wb)}
                        title="Delete"
                      >
                        <Trash2 size={13} />
                      </button>
                    )}
                  </div>
                </div>
              </div>
            ))}
          </div>
        )}
      </main>

      {showNewModal && (
        <div className="modal-backdrop" onClick={() => setShowNewModal(false)}>
          <div className="modal-card modal-sm" onClick={(e) => e.stopPropagation()}>
            <div className="modal-header">
              <h3>New Excel Sheet</h3>
              <button className="icon-btn" onClick={() => setShowNewModal(false)}><X size={18} /></button>
            </div>
            <form className="modal-body login-form" onSubmit={handleCreateWorkbook}>
              <label className="field">
                <span>Sheet Name</span>
                <input
                  type="text"
                  value={newName}
                  onChange={(e) => setNewName(e.target.value)}
                  placeholder="e.g. Monthly_Sales.xlsx"
                  autoFocus
                  required
                />
              </label>
              <label className="field">
                <span>Template</span>
                <select value={newTemplate} onChange={(e) => setNewTemplate(e.target.value)}>
                  <option value="blank">Blank</option>
                  <option value="inventory">Inventory</option>
                  <option value="budget">Budget</option>
                  <option value="attendance">Attendance</option>
                </select>
              </label>
              <button type="submit" className="btn btn-primary" disabled={creating}>
                {creating ? 'Creating…' : 'Create'}
              </button>
            </form>
          </div>
        </div>
      )}

      {renameTarget && (
        <div className="modal-backdrop" onClick={() => setRenameTarget(null)}>
          <div className="modal-card modal-sm" onClick={(e) => e.stopPropagation()}>
            <div className="modal-header">
              <h3>Rename Sheet</h3>
              <button className="icon-btn" onClick={() => setRenameTarget(null)}><X size={18} /></button>
            </div>
            <form className="modal-body login-form" onSubmit={handleRename}>
              <label className="field">
                <span>Name</span>
                <input
                  type="text"
                  value={renameValue}
                  onChange={(e) => setRenameValue(e.target.value)}
                  required
                  autoFocus
                />
              </label>
              <button type="submit" className="btn btn-primary">Save</button>
            </form>
          </div>
        </div>
      )}

      {showUsersModal && <UserManagementModal currentUser={user} onClose={() => setShowUsersModal(false)} />}
      {showChangePw && <ChangePasswordModal onClose={() => setShowChangePw(false)} />}
      {accessTarget && (
        <SheetAccessModal
          workbookId={accessTarget.id}
          workbookName={accessTarget.name}
          onClose={() => setAccessTarget(null)}
        />
      )}
    </div>
  );
}
