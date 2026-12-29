import React, { useState } from 'react';
import { FileSpreadsheet, Lock, User, Eye, EyeOff } from 'lucide-react';
import { api } from '../api.js';

const DEMO_USERS = [
  { userId: 'admin', password: 'admin123', label: 'admin' },
  { userId: 'user1', password: 'pass123', label: 'user1' },
  { userId: 'user2', password: 'pass123', label: 'user2' },
  { userId: 'viewer', password: 'pass123', label: 'viewer' },
];

export default function LoginView({ onLogin }) {
  const [userId, setUserId] = useState('');
  const [password, setPassword] = useState('');
  const [showPass, setShowPass] = useState(false);
  const [error, setError] = useState('');
  const [loading, setLoading] = useState(false);

  async function handleSubmit(e) {
    e.preventDefault();
    setError('');
    setLoading(true);
    try {
      const res = await api.login(userId.trim(), password);
      onLogin(res.user);
    } catch (err) {
      setError(err.message || 'Invalid credentials');
    } finally {
      setLoading(false);
    }
  }

  return (
    <div className="login-page">
      <div className="login-card">
        <div className="login-brand">
          <div className="login-logo">
            <FileSpreadsheet size={24} />
          </div>
          <h1>SheetVault</h1>
        </div>

        {error && <div className="alert alert-error">{error}</div>}

        <form onSubmit={handleSubmit} className="login-form">
          <label className="field">
            <span>User ID</span>
            <div className="input-with-icon">
              <User size={16} />
              <input
                type="text"
                value={userId}
                onChange={(e) => setUserId(e.target.value)}
                placeholder="Enter User ID"
                autoFocus
                required
              />
            </div>
          </label>

          <label className="field">
            <span>Password</span>
            <div className="input-with-icon">
              <Lock size={16} />
              <input
                type={showPass ? 'text' : 'password'}
                value={password}
                onChange={(e) => setPassword(e.target.value)}
                placeholder="Enter password"
                required
              />
              <button
                type="button"
                className="icon-btn-inline"
                onClick={() => setShowPass((v) => !v)}
                aria-label="Toggle password visibility"
              >
                {showPass ? <EyeOff size={15} /> : <Eye size={15} />}
              </button>
            </div>
          </label>

          <button type="submit" className="btn btn-primary btn-full" disabled={loading}>
            {loading ? 'Signing in…' : 'Sign In'}
          </button>
        </form>

        <div className="demo-accounts-box">
          <div className="demo-title">Quick Login</div>
          <div className="demo-pills-row">
            {DEMO_USERS.map((d) => (
              <button
                key={d.userId}
                type="button"
                className="demo-pill"
                onClick={() => {
                  setUserId(d.userId);
                  setPassword(d.password);
                  setError('');
                }}
              >
                {d.label}
              </button>
            ))}
          </div>
        </div>
      </div>
    </div>
  );
}
