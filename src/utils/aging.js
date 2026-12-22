export function agingDays(dateStr) {
  if (!dateStr) return '';
  const [y, m, d] = String(dateStr).split('-').map(Number);
  const start = new Date(y, m - 1, d);
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  const days = Math.round((today - start) / 86400000);
  return Number.isNaN(days) || days < 0 ? '' : days;
}

export const addAging = (row) => ({ ...row, aging: agingDays(row.assignmentDate) });

export const withAging = (columns) => [...columns, { name: 'aging', label: 'Aging (Days)' }];