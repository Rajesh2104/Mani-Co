async function request(url, options = {}) {
  const res = await fetch(url, {
    credentials: 'include',
    ...options,
    headers: {
      ...(options.body && !(options.body instanceof ArrayBuffer) && !(options.body instanceof Blob)
        ? { 'Content-Type': 'application/json' }
        : {}),
      ...(options.headers || {}),
    },
  });

  const contentType = res.headers.get('content-type') || '';
  const data = contentType.includes('application/json') ? await res.json() : await res.text();

  if (!res.ok) {
    const err = new Error((data && data.error) || `Request failed (${res.status})`);
    err.status = res.status;
    err.data = data;
    throw err;
  }

  return data;
}

export const api = {
  // Auth
  me: () => request('/api/auth/me'),
  login: (userId, password) =>
    request('/api/auth/login', {
      method: 'POST',
      body: JSON.stringify({ userId, password }),
    }),
  logout: () => request('/api/auth/logout', { method: 'POST' }),
  changePassword: (currentPassword, newPassword) =>
    request('/api/auth/change-password', {
      method: 'POST',
      body: JSON.stringify({ currentPassword, newPassword }),
    }),

  // Users
  listUsers: () => request('/api/users'),
  createUser: (payload) =>
    request('/api/users', {
      method: 'POST',
      body: JSON.stringify(payload),
    }),
  updateUser: (userId, payload) =>
    request(`/api/users/${encodeURIComponent(userId)}`, {
      method: 'PATCH',
      body: JSON.stringify(payload),
    }),

  // Workbooks
  listWorkbooks: () => request('/api/workbooks'),
  createWorkbook: (payload) =>
    request('/api/workbooks', {
      method: 'POST',
      body: JSON.stringify(payload),
    }),
  uploadWorkbook: (file, name, description = '') =>
    request('/api/workbooks/upload', {
      method: 'POST',
      headers: {
        'Content-Type': 'application/octet-stream',
        'X-File-Name': encodeURIComponent(file.name),
        'X-Workbook-Name': encodeURIComponent(name || file.name),
        'X-Workbook-Desc': encodeURIComponent(description),
      },
      body: file,
    }),
  renameWorkbook: (id, payload) =>
    request(`/api/workbooks/${id}`, {
      method: 'PATCH',
      body: JSON.stringify(payload),
    }),
  deleteWorkbook: (id) =>
    request(`/api/workbooks/${id}`, {
      method: 'DELETE',
    }),

  // Sheet Access Permissions
  getPermissions: (id) => request(`/api/workbooks/${id}/permissions`),
  setPermission: (id, payload) =>
    request(`/api/workbooks/${id}/permissions`, {
      method: 'POST',
      body: JSON.stringify(payload),
    }),
  removePermission: (id, userId) =>
    request(`/api/workbooks/${id}/permissions/${encodeURIComponent(userId)}`, {
      method: 'DELETE',
    }),

  // Versions & Edits
  getWorkbook: (id, version = null, compareTo = null) => {
    const params = new URLSearchParams();
    if (version !== null && version !== undefined) params.set('version', String(version));
    if (compareTo !== null && compareTo !== undefined) params.set('compareTo', String(compareTo));
    const qs = params.toString();
    return request(`/api/workbooks/${id}${qs ? `?${qs}` : ''}`);
  },
  getVersion: (id, versionNum, compareTo = null) => {
    const params = new URLSearchParams();
    if (compareTo !== null && compareTo !== undefined) params.set('compareTo', String(compareTo));
    const qs = params.toString();
    return request(`/api/workbooks/${id}/versions/${versionNum}${qs ? `?${qs}` : ''}`);
  },
  saveVersion: (id, payload) =>
    request(`/api/workbooks/${id}/versions`, {
      method: 'POST',
      body: JSON.stringify(payload),
    }),
  restoreVersion: (id, versionNum, commitMessage = '') =>
    request(`/api/workbooks/${id}/versions/${versionNum}/restore`, {
      method: 'POST',
      body: JSON.stringify({ commitMessage }),
    }),
  getEdits: (id, filters = {}) => {
    const params = new URLSearchParams();
    Object.entries(filters).forEach(([k, v]) => {
      if (v !== undefined && v !== null && v !== '') params.set(k, String(v));
    });
    const qs = params.toString();
    return request(`/api/workbooks/${id}/edits${qs ? `?${qs}` : ''}`);
  },
  getExportUrl: (id, versionNum, { highlights = false, compareTo = null } = {}) => {
    const params = new URLSearchParams();
    if (highlights) params.set('highlights', '1');
    if (compareTo !== null && compareTo !== undefined) params.set('compareTo', String(compareTo));
    const qs = params.toString();
    return `/api/workbooks/${id}/versions/${versionNum}/export${qs ? `?${qs}` : ''}`;
  },
};
