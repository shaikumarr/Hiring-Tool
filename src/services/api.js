const BASE = 'http://localhost:9095/api';

async function request(path, method = 'GET', body) {
  const res = await fetch(BASE + path, {
    method,
    headers: { 'Content-Type': 'application/json' },
    body: body ? JSON.stringify(body) : undefined,
  });
  const data = await res.json().catch(() => ({}));
  if (!res.ok) throw new Error(data.message || 'Request failed');
  return data;
}

export const getResources = (status) => request(`/resources?status=${status}`);
export const addResource = (r) => request('/resources', 'POST', r);
export const releaseResource = (id) => request(`/resources/${encodeURIComponent(id)}/release`, 'PUT');
export const getTransactions = () => request('/transactions');
export const saveTransaction = (t) =>
  request(t.id ? `/transactions/${t.id}` : '/transactions', t.id ? 'PUT' : 'POST', t);