const key = (s) => String(s).toLowerCase().replace(/[^a-z]/g, '');
const pad = (n) => String(n).padStart(2, '0');
const MONTHS = ['jan','feb','mar','apr','may','jun','jul','aug','sep','oct','nov','dec'];

export function toIsoDate(value, fallbackYear = new Date().getFullYear()) {
  if (value === undefined || value === null || String(value).trim() === '') return null;
  if (value instanceof Date)
    return `${value.getFullYear()}-${pad(value.getMonth() + 1)}-${pad(value.getDate())}`;
  if (typeof value === 'number')
    return new Date(Date.UTC(1899, 11, 30) + Math.floor(value) * 86400000).toISOString().slice(0, 10);

  const s = String(value).trim();
  let m = s.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})$/);
  if (m) return `${m[3]}-${pad(m[2])}-${pad(m[1])}`;
  m = s.match(/^(\d{1,2})[- ]([A-Za-z]{3})[A-Za-z]*(?:[- ](\d{2,4}))?$/);
  if (m) {
    const month = MONTHS.indexOf(m[2].toLowerCase()) + 1;
    const year = m[3] ? (m[3].length === 2 ? `20${m[3]}` : m[3]) : fallbackYear;
    if (month) return `${year}-${pad(month)}-${pad(m[1])}`;
  }
  return s; // the backend reports anything it can't read
}

export function optionalFields(excelRow, year) {
  const row = Object.fromEntries(Object.entries(excelRow).map(([k, v]) => [key(k), v]));
  const text = (v) => String(v ?? '').trim() || null;
  return {
    interviewFeedback: text(row.interviewfeedback),
    projectAssignmentDate: toIsoDate(row.projectassignmentdate ?? row.projectallocationdate, year),
    projectAssignStatus: text(row.projectassignstatus),
    comments: text(row.comments),
  };
}