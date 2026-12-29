import React, { useEffect, useState } from 'react';
import { X, UserPlus, KeyRound, CheckCircle2, Ban } from 'lucide-react';
import { api } from '../api.js';
import { formatTimestamp } from '../utils/formatters.js';

export function UserManagementModal({ currentUser, onClose }) {
  const [users, setUsers] = useState([]);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState('');
  const [success, setSuccess] = useState('');

  // Create form
  const [userId, setUserId] = useState('');
  const [displayName, setDisplayName] = useState('');
  const [password, setPassword] = useState('');
  const [role, setRole] = useState('editor');
  const [creating, setCreating] = useState(false);

  // Reset password state
  const [resetTarget, setResetTarget] = useState(null);
  const [resetPassword, setResetPassword] = useState('');

  async function loadUsers() {
    setLoading(true);
    try {
      const res = await api.listUsers();
      setUsers(res.users || []);
    } catch (err) {
      setError(err.message);
    } finally {
      setLoading(false);
    }
  }

  useEffect(() => {
    loadUsers();
  }, []);

  async function handleCreateUser(e) {
    e.preventDefault();
    setError('');
    setSuccess('');
    setCreating(true);
    try {
      await api.createUser({
        userId: userId.trim(),
        displayName: displayName.trim() || userId.trim(),
        password,
        role,
      });
      setSuccess(`User "${userId.trim()}" created successfully.`);
      setUserId('');
      setDisplayName('');
      setPassword('');
      setRole('editor');
      await loadUsers();
    } catch (err) {
      setError(err.message);
    } finally {
      setCreating(false);
    }
  }

  async function handleToggleActive(u) {
    setError('');
    setSuccess('');
    try {
      await api.updateUser(u.userId, { isActive: !u.isActive });
      setSuccess(`Updated ${u.userId} status.`);
      await loadUsers();
    } catch (err) {
      setError(err.message);
    }
  }

  async function handleRoleChange(u, newRole) {
    setError('');
    setSuccess('');
    try {
      await api.updateUser(u.userId, { role: newRole });
      setSuccess(`Updated ${u.userId} role to ${newRole}.`);
      await loadUsers();
    } catch (err) {
      setError(err.message);
    }
  }

  async function handlePasswordReset(e) {
    e.preventDefault();
    if (!resetTarget) return;
    setError('');
    setSuccess('');
    try {
      await api.updateUser(resetTarget.userId, { password: resetPassword });
      setSuccess(`Password reset for "${resetTarget.userId}".`);
      setResetTarget(null);
      setResetPassword('');
    } catch (err) {
      setError(err.message);
    }
  }

  return (
    <div className="modal-backdrop" onClick={onClose}>
      <div className="modal-card modal-wide" onClick={(e) => e.stopPropagation()}>
        <div className="modal-header">
          <h3>Users</h3>
          <button className="icon-btn" onClick={onClose} title="Close">
            <X size={18} />
          </button>
        </div>

        <div className="modal-body">
          {error && <div className="alert alert-error">{error}</div>}
          {success && <div className="alert alert-success">{success}</div>}

          <form className="inline-user-form" onSubmit={handleCreateUser}>
            <div className="form-row-grid">
              <label className="field">
                <span>User ID *</span>
                <input
                  type="text"
                  value={userId}
                  onChange={(e) => setUserId(e.target.value)}
                  placeholder="e.g. ananya_fin"
                  required
                />
              </label>
              <label className="field">
                <span>Full Name</span>
                <input
                  type="text"
                  value={displayName}
                  onChange={(e) => setDisplayName(e.target.value)}
                  placeholder="e.g. Ananya Rao"
                />
              </label>
              <label className="field">
                <span>Password *</span>
                <input
                  type="password"
                  value={password}
                  onChange={(e) => setPassword(e.target.value)}
                  placeholder="Min 4 chars"
                  required
                />
              </label>
              <label className="field">
                <span>Role</span>
                <select value={role} onChange={(e) => setRole(e.target.value)}>
                  <option value="editor">Editor (Edit &amp; Save Versions)</option>
                  <option value="viewer">Viewer (Read-only &amp; Export)</option>
                  <option value="admin">Admin (Full Control)</option>
                </select>
              </label>
            </div>
            <button type="submit" className="btn btn-primary" disabled={creating}>
              <UserPlus size={15} />
              <span>{creating ? 'Adding...' : 'Create User'}</span>
            </button>
          </form>

          {resetTarget && (
            <form className="reset-pass-bar" onSubmit={handlePasswordReset}>
              <span>
                Set new password for <strong>{resetTarget.userId}</strong>:
              </span>
              <input
                type="password"
                value={resetPassword}
                onChange={(e) => setResetPassword(e.target.value)}
                placeholder="New password (min 4 chars)"
                required
                autoFocus
              />
              <button type="submit" className="btn btn-primary btn-sm">Save Password</button>
              <button
                type="button"
                className="btn btn-ghost btn-sm"
                onClick={() => {
                  setResetTarget(null);
                  setResetPassword('');
                }}
              >
                Cancel
              </button>
            </form>
          )}

          <div className="users-table-wrap">
            {loading ? (
              <div className="empty-inline">Loading users…</div>
            ) : (
              <table className="data-table">
                <thead>
                  <tr>
                    <th>User ID</th>
                    <th>Display Name</th>
                    <th>Role</th>
                    <th>Status</th>
                    <th>Last Login</th>
                    <th>Actions</th>
                  </tr>
                </thead>
                <tbody>
                  {users.map((u) => {
                    const isSelf = u.userId.toLowerCase() === currentUser.userId.toLowerCase();
                    return (
                      <tr key={u.userId}>
                        <td>
                          <div className="user-cell">
                            <span className="user-dot" style={{ background: u.color }} />
                            <code>{u.userId}</code>
                          </div>
                        </td>
                        <td>{u.displayName}</td>
                        <td>
                          <select
                            className="compact-select"
                            value={u.role}
                            onChange={(e) => handleRoleChange(u, e.target.value)}
                            disabled={isSelf}
                          >
                            <option value="admin">admin</option>
                            <option value="editor">editor</option>
                            <option value="viewer">viewer</option>
                          </select>
                        </td>
                        <td>
                          <span className={`status-pill ${u.isActive ? 'active' : 'inactive'}`}>
                            {u.isActive ? 'Active' : 'Disabled'}
                          </span>
                        </td>
                        <td className="mono-small">{formatTimestamp(u.lastLoginAt)}</td>
                        <td>
                          <div className="row-actions">
                            <button
                              type="button"
                              className="btn btn-ghost btn-xs"
                              onClick={() => {
                                setResetTarget(u);
                                setResetPassword('');
                              }}
                              title="Reset password"
                            >
                              <KeyRound size={13} />
                              <span>Reset PW</span>
                            </button>
                            {!isSelf && (
                              <button
                                type="button"
                                className="btn btn-ghost btn-xs"
                                onClick={() => handleToggleActive(u)}
                                title={u.isActive ? 'Deactivate user' : 'Reactivate user'}
                              >
                                {u.isActive ? <Ban size={13} /> : <CheckCircle2 size={13} />}
                                <span>{u.isActive ? 'Disable' : 'Enable'}</span>
                              </button>
                            )}
                          </div>
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            )}
          </div>
        </div>
      </div>
    </div>
  );
}

export function ChangePasswordModal({ onClose }) {
  const [currentPassword, setCurrentPassword] = useState('');
  const [newPassword, setNewPassword] = useState('');
  const [confirmPassword, setConfirmPassword] = useState('');
  const [error, setError] = useState('');
  const [done, setDone] = useState(false);
  const [saving, setSaving] = useState(false);

  async function handleSubmit(e) {
    e.preventDefault();
    setError('');
    if (newPassword !== confirmPassword) {
      setError('New passwords do not match.');
      return;
    }
    setSaving(true);
    try {
      await api.changePassword(currentPassword, newPassword);
      setDone(true);
    } catch (err) {
      setError(err.message);
    } finally {
      setSaving(false);
    }
  }

  return (
    <div className="modal-backdrop" onClick={onClose}>
      <div className="modal-card modal-sm" onClick={(e) => e.stopPropagation()}>
        <div className="modal-header">
          <h3>Change Your Password</h3>
          <button className="icon-btn" onClick={onClose}><X size={18} /></button>
        </div>
        <div className="modal-body">
          {error && <div className="alert alert-error">{error}</div>}
          {done ? (
            <div className="alert alert-success">
              Password updated successfully!
              <div style={{ marginTop: 12 }}>
                <button className="btn btn-primary btn-sm" onClick={onClose}>Done</button>
              </div>
            </div>
          ) : (
            <form onSubmit={handleSubmit} className="login-form">
              <label className="field">
                <span>Current Password</span>
                <input
                  type="password"
                  value={currentPassword}
                  onChange={(e) => setCurrentPassword(e.target.value)}
                  required
                  autoFocus
                />
              </label>
              <label className="field">
                <span>New Password</span>
                <input
                  type="password"
                  value={newPassword}
                  onChange={(e) => setNewPassword(e.target.value)}
                  required
                />
              </label>
              <label className="field">
                <span>Confirm New Password</span>
                <input
                  type="password"
                  value={confirmPassword}
                  onChange={(e) => setConfirmPassword(e.target.value)}
                  required
                />
              </label>
              <button type="submit" className="btn btn-primary" disabled={saving}>
                {saving ? 'Updating...' : 'Update Password'}
              </button>
            </form>
          )}
        </div>
      </div>
    </div>
  );
}
