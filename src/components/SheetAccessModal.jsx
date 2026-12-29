import React, { useEffect, useState } from 'react';
import { X, UserPlus, Trash2, Lock, Shield } from 'lucide-react';
import { api } from '../api.js';

export default function SheetAccessModal({ workbookId, workbookName, onClose }) {
  const [permissions, setPermissions] = useState([]);
  const [availableUsers, setAvailableUsers] = useState([]);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState('');
  const [success, setSuccess] = useState('');

  // Grant existing user
  const [selectedUserId, setSelectedUserId] = useState('');
  const [permission, setPermission] = useState('edit');

  // Create dedicated read-only login for this sheet
  const [roUserId, setRoUserId] = useState('');
  const [roName, setRoName] = useState('');
  const [roPassword, setRoPassword] = useState('');

  async function load() {
    setLoading(true);
    try {
      const res = await api.getPermissions(workbookId);
      setPermissions(res.permissions || []);
      setAvailableUsers(res.availableUsers || []);
      if (res.availableUsers?.length && !selectedUserId) {
        setSelectedUserId(res.availableUsers[0].userId);
      }
    } catch (err) {
      setError(err.message);
    } finally {
      setLoading(false);
    }
  }

  useEffect(() => {
    load();
  }, [workbookId]);

  async function handleGrantExisting(e) {
    e.preventDefault();
    if (!selectedUserId) return;
    setError('');
    setSuccess('');
    try {
      await api.setPermission(workbookId, { userId: selectedUserId, permission });
      setSuccess(`Updated ${selectedUserId}`);
      await load();
    } catch (err) {
      setError(err.message);
    }
  }

  async function handleCreateReadOnlyLogin(e) {
    e.preventDefault();
    setError('');
    setSuccess('');
    try {
      await api.setPermission(workbookId, {
        createReadOnlyUser: true,
        userId: roUserId.trim(),
        displayName: roName.trim() || roUserId.trim(),
        password: roPassword,
      });
      setSuccess(`Read-only login "${roUserId.trim()}" created`);
      setRoUserId('');
      setRoName('');
      setRoPassword('');
      await load();
    } catch (err) {
      setError(err.message);
    }
  }

  async function handleChangePermission(userId, nextPerm) {
    setError('');
    setSuccess('');
    try {
      await api.setPermission(workbookId, { userId, permission: nextPerm });
      await load();
    } catch (err) {
      setError(err.message);
    }
  }

  async function handleRemove(userId) {
    setError('');
    setSuccess('');
    try {
      await api.removePermission(workbookId, userId);
      await load();
    } catch (err) {
      setError(err.message);
    }
  }

  return (
    <div className="modal-backdrop" onClick={onClose}>
      <div className="modal-card modal-wide" onClick={(e) => e.stopPropagation()}>
        <div className="modal-header">
          <div style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
            <Shield size={18} className="emerald-icon" />
            <h3>Access · {workbookName}</h3>
          </div>
          <button className="icon-btn" onClick={onClose}><X size={18} /></button>
        </div>

        <div className="modal-body">
          {error && <div className="alert alert-error">{error}</div>}
          {success && <div className="alert alert-success">{success}</div>}

          <div className="access-forms-grid">
            <form className="inline-user-form" onSubmit={handleGrantExisting}>
              <div className="access-section-title">Grant Member Access</div>
              <div className="access-row">
                <select
                  value={selectedUserId}
                  onChange={(e) => setSelectedUserId(e.target.value)}
                  disabled={!availableUsers.length}
                >
                  {availableUsers.map((u) => (
                    <option key={u.userId} value={u.userId}>
                      {u.userId} ({u.displayName})
                    </option>
                  ))}
                </select>
                <select value={permission} onChange={(e) => setPermission(e.target.value)}>
                  <option value="edit">Can Edit</option>
                  <option value="read">Read-Only</option>
                </select>
                <button type="submit" className="btn btn-primary btn-sm" disabled={!selectedUserId}>
                  <UserPlus size={14} />
                  <span>Add</span>
                </button>
              </div>
            </form>

            <form className="inline-user-form" onSubmit={handleCreateReadOnlyLogin}>
              <div className="access-section-title">
                <Lock size={13} />
                <span>New Sheet-Only Read-Only Login</span>
              </div>
              <div className="access-row">
                <input
                  type="text"
                  value={roUserId}
                  onChange={(e) => setRoUserId(e.target.value)}
                  placeholder="User ID"
                  required
                />
                <input
                  type="text"
                  value={roName}
                  onChange={(e) => setRoName(e.target.value)}
                  placeholder="Name"
                />
                <input
                  type="password"
                  value={roPassword}
                  onChange={(e) => setRoPassword(e.target.value)}
                  placeholder="Password"
                  required
                />
                <button type="submit" className="btn btn-secondary btn-sm">
                  Create
                </button>
              </div>
            </form>
          </div>

          <div className="users-table-wrap">
            {loading ? (
              <div className="empty-inline">Loading…</div>
            ) : permissions.length === 0 ? (
              <div className="empty-inline">Only you (creator) can see this sheet.</div>
            ) : (
              <table className="data-table">
                <thead>
                  <tr>
                    <th>User ID</th>
                    <th>Name</th>
                    <th>Access</th>
                    <th></th>
                  </tr>
                </thead>
                <tbody>
                  {permissions.map((p) => (
                    <tr key={p.userId}>
                      <td>
                        <div className="user-cell">
                          <span className="user-dot" style={{ background: p.color }} />
                          <code>{p.userId}</code>
                        </div>
                      </td>
                      <td>{p.displayName}</td>
                      <td>
                        <select
                          className="compact-select"
                          value={p.role === 'viewer' ? 'read' : p.permission}
                          disabled={p.role === 'viewer'}
                          onChange={(e) => handleChangePermission(p.userId, e.target.value)}
                        >
                          <option value="edit">Can Edit</option>
                          <option value="read">Read-Only</option>
                        </select>
                      </td>
                      <td style={{ textAlign: 'right' }}>
                        <button
                          type="button"
                          className="btn btn-ghost btn-xs danger-text"
                          onClick={() => handleRemove(p.userId)}
                          title="Remove access"
                        >
                          <Trash2 size={13} />
                        </button>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            )}
          </div>
        </div>
      </div>
    </div>
  );
}
