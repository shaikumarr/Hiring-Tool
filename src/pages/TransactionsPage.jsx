import { useEffect, useRef, useState } from 'react';
import * as XLSX from 'xlsx';
import { getResources, getTransactions, saveTransaction } from '../services/api';
import { Field, Message, Table, clean } from '../components/Common';

const skills = ['Java', 'Spring Boot', 'React.js', 'Angular', 'Python', 'SQL',
  'JavaScript', '.NET', 'DevOps', 'Manual & Automation Testing'];
const pmNames = ['Bharathi Selvaraj', 'Rajasekaran R', 'Arthy Ravi', 'Srinivasan S',
  'Srivathsa S', 'Praveen Santhanam', 'Hemamalini'];
const interviewStatuses = ['SCHEDULED', 'SELECTED', 'REJECTED'];
const assignStatuses = ['ASSIGNED', 'IN_PROGRESS', 'ON_HOLD'];
const blank = {};

const fields = [
  { name: 'assignDate', label: 'Assign Date', type: 'date', required: true },
  { name: 'interviewDate', label: 'Interview Date', type: 'date', required: true },
  { name: 'interviewStatus', label: 'Interview Status', required: true, options: interviewStatuses },
  { name: 'interviewFeedback', label: 'Feedback', max: 1000 },
  { name: 'projectAssignmentDate', label: 'Project Allocation Date', type: 'date' },
  { name: 'projectAssignStatus', label: 'Project Assign Status', options: assignStatuses },
  { name: 'comments', label: 'Comments', max: 1000 },
];
const previewColumns = [
  { name: 'empId', label: 'Emp ID', required: true },
  { name: 'employeeName', label: 'Employee Name', required: true },
  { name: 'skill', label: 'Skill', required: true, max: 200 },
  { name: 'assignPm', label: 'Assign PM', required: true, options: pmNames },
  ...fields,
];

const columnAliases = {
  empId: ['Employee ID', 'Emp ID', 'Employee Number', 'Employee No', 'Associate ID'],
  employeeName: ['Employee Name', 'Emp Name', 'Full Name', 'Name', 'Resource Name'],
  skill: ['Skill', 'Skills', 'Technology', 'Technical Skill'],
  assignPm: ['Assign PM', 'Assigned PM', 'PM', 'Project Manager', 'PM Name'],
  assignDate: ['Assign Date', 'Assignment Date'],
  interviewDate: ['Interview Date'],
  interviewStatus: ['Interview Status', 'Status'],
  interviewFeedback: ['Feedback', 'Interview Feedback'],
  projectAssignmentDate: ['Project Assignment Date', 'Project Allocation Date', 'Allocation Date'],
  projectAssignStatus: ['Assign Status', 'Project Assign Status', 'Project Assignment Status'],
  comments: ['Comments', 'Remarks'],
};
const valueAliases = {
  select: 'SELECTED', reject: 'REJECTED', hold: 'ON_HOLD', arthy: 'Arthy Ravi',
};

const normalize = (v) => String(v ?? '').toLowerCase().replace(/[^a-z0-9]/g, '');
const getAliases = (name) => [name, ...columnAliases[name]].map(normalize);

function matchOption(value, options) {
  const key = normalize(value);
  const wanted = normalize(valueAliases[key] ?? value);
  return options.find((o) => normalize(o) === wanted) || value;
}

const pad = (n) => String(n).padStart(2, '0');

function isValidDate(value) {
  if (!value) return true;
  if (!/^\d{4}-\d{2}-\d{2}$/.test(value)) return false;
  const [y, m, d] = value.split('-').map(Number);
  const date = new Date(Date.UTC(y, m - 1, d));
  return date.getUTCMonth() === m - 1 && date.getUTCDate() === d;
}

// Unreadable text is returned as it is, so the preview flags it
function formatExcelDate(value, fallbackYear) {
  if (value === null || value === undefined || value === '') return '';
  if (typeof value === 'number') {
    const p = XLSX.SSF.parse_date_code(value);
    return p ? `${p.y}-${pad(p.m)}-${pad(p.d)}` : String(value);
  }
  const text = String(value).trim();
  let m = text.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})$/);
  if (m) return `${m[3]}-${pad(m[2])}-${pad(m[1])}`;
  m = text.match(/^(\d{1,2})[-/\s]([A-Za-z]{3})(?:[-/\s](\d{4}))?$/);
  if (m) {
    const month = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug',
      'sep', 'oct', 'nov', 'dec'].indexOf(m[2].toLowerCase()) + 1;
    if (month) return `${m[3] || fallbackYear}-${pad(month)}-${pad(m[1])}`;
  }
  return text;
}

const readRows = (sheet) =>
  XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '', raw: true });

const findHeaderRow = (rows) =>
  rows.slice(0, 50).findIndex((row) => {
    const values = row.map(normalize);
    return ['empId', 'skill'].every((f) => getAliases(f).some((a) => values.includes(a)));
  });

function validateTransaction(row, people) {
  const missing = previewColumns.find((c) => c.required && !String(row[c.name] ?? '').trim());
  if (missing) return `${missing.label} is required`;
  if (!people.some((p) => String(p.empId).trim() === String(row.empId).trim()))
    return 'Employee ID does not exist in available resources';
  for (const c of previewColumns) {
    const value = row[c.name];
    if (!value) continue;
    if (c.options && !c.options.includes(value)) return `Select a valid ${c.label}`;
    if (c.type === 'date' && !isValidDate(value)) return `${c.label} is invalid`;
    if (c.max && String(value).length > c.max) return `${c.label} exceeds ${c.max} characters`;
  }
  return '';
}

export default function TransactionsPage() {
  const [rows, setRows] = useState([]);
  const [people, setPeople] = useState([]);
  const [form, setForm] = useState(blank);
  const [customSkill, setCustomSkill] = useState(false);
  const [msg, setMsg] = useState(null);
  const [excelRows, setExcelRows] = useState([]);
  const [fileName, setFileName] = useState('');
  const [sheetName, setSheetName] = useState('');
  const [dragging, setDragging] = useState(false);
  const [uploading, setUploading] = useState(false);
  const [progress, setProgress] = useState('');
  const [editingRow, setEditingRow] = useState(null);
  const [editData, setEditData] = useState({});
  const fileInputRef = useRef(null);

  const fail = (error) => setMsg({ type: 'error', text: error.message || String(error) });
  const load = () =>
    Promise.all([getTransactions(), getResources('AVAILABLE')])
      .then(([t, r]) => { setRows(t); setPeople(r); })
      .catch(fail);

  useEffect(() => { load(); }, []);

  const update = (name, value) => setForm((prev) => ({ ...prev, [name]: value }));
  const nameOf = (id) =>
    people.find((p) => String(p.empId).trim() === String(id).trim())?.employeeName;

  function resetForm() {
    setForm(blank);
    setCustomSkill(false);
  }

  function editTransaction(row) {
    setForm({
      ...row,
      projectAssignStatus: row.projectAssignStatus === 'PENDING' ? '' : row.projectAssignStatus,
    });
    setCustomSkill(Boolean(row.skill) && !skills.includes(row.skill));
    setMsg(null);
    window.scrollTo({ top: 0, behavior: 'smooth' });
  }

  async function submit(e) {
    e.preventDefault();
    const data = clean(form);
    if (!data.skill) return fail(new Error('Skill cannot be blank'));

    // Ask before adding the same person again
    const earlier = rows.filter((r) => String(r.empId) === String(data.empId));
    if (!data.id && earlier.length) {
      const list = earlier.map((r) => `• ${r.skill} (PM: ${r.assignPm || '—'})`).join('\n');
      const ok = window.confirm(
        `${data.employeeName} is already added in:\n${list}\n\nAdd again?`
      );
      if (!ok) return;
    }

    try {
      await saveTransaction(data);
      resetForm();
      setMsg({ type: 'success', text: 'Transaction saved successfully' });
      await load();
    } catch (err) { fail(err); }
  }

  function clearExcel() {
    setExcelRows([]);
    setFileName('');
    setSheetName('');
    setEditingRow(null);
    setEditData({});
    setMsg(null);
    if (fileInputRef.current) fileInputRef.current.value = '';
  }

  async function handleFile(file) {
    if (!file || uploading) return;
    if (!/\.(xlsx|xls|csv)$/i.test(file.name))
      return fail(new Error('Please upload an XLSX, XLS or CSV file'));
    try {
      clearExcel();
      const workbook = XLSX.read(await file.arrayBuffer(), {
        type: 'array', cellDates: false, raw: /\.csv$/i.test(file.name),
      });
      const name = workbook.SheetNames.find(
        (n) => findHeaderRow(readRows(workbook.Sheets[n])) >= 0);
      if (!name) throw new Error('No transaction sheet found. Check the Excel column headers.');

      const allRows = readRows(workbook.Sheets[name]);
      const start = findHeaderRow(allRows);
      const headers = allRows[start].map(normalize);

      const mapped = allRows.slice(start + 1).map((row, i) => {
        const item = { _excelRow: start + i + 2 };
        previewColumns.forEach((column) => {
          const aliases = getAliases(column.name);
          const index = headers.findIndex((h) => aliases.includes(h));
          let value = index >= 0 ? row[index] ?? '' : '';
          if (column.type === 'date') {
            const year = item.interviewDate?.slice(0, 4) || new Date().getFullYear();
            value = formatExcelDate(value, year);
          } else {
            value = String(value).trim();
            if (column.options) value = matchOption(value, column.options);
          }
          item[column.name] = value;
        });
        item.employeeName = nameOf(item.empId) || item.employeeName;
        return item;
      }).filter((row) => row.empId || row.skill);

      if (!mapped.length) throw new Error('No transaction records found');
      setExcelRows(mapped);
      setFileName(file.name);
      setSheetName(name);
      setMsg({ type: 'success', text: `${mapped.length} records extracted from "${name}"` });
    } catch (err) { fail(err); }
  }

  function updateEditField(name, value) {
    setEditData((prev) => ({
      ...prev,
      [name]: value,
      ...(name === 'empId' && { employeeName: nameOf(value) ?? '' }),
    }));
  }

  function saveEdit() {
    const error = validateTransaction(editData, people);
    if (error) return fail(new Error(error));
    setExcelRows((prev) => prev.map((row, i) =>
      i === editingRow ? { ...editData, _importError: '' } : row));
    setEditingRow(null);
    setMsg(null);
  }

  async function importTransactions() {
    if (!excelRows.length || uploading || editingRow !== null) return;
    setUploading(true);
    setMsg(null);
    // Assigned rows go last, so they don't block other rows for the same employee
    const ordered = [...excelRows].sort((a, b) =>
      (a.projectAssignStatus === 'ASSIGNED') - (b.projectAssignStatus === 'ASSIGNED'));
    const failed = [];
    for (let i = 0; i < ordered.length; i++) {
      const { _excelRow, _importError, ...transaction } = ordered[i];
      setProgress(`Importing ${i + 1} of ${ordered.length}`);
      try {
        await saveTransaction(clean(transaction));
      } catch (err) {
        failed.push({ ...ordered[i], _importError: err.message || 'Import failed' });
      }
    }
    await load();
    const done = ordered.length - failed.length;
    if (failed.length) {
      setExcelRows(failed);
      setMsg({ type: 'error', text: `${done} imported, ${failed.length} failed. Correct the rows below and retry.` });
    } else {
      clearExcel();
      setMsg({ type: 'success', text: `${done} transactions imported successfully` });
    }
    setUploading(false);
    setProgress('');
  }

  const invalidCount = excelRows.filter((r) => validateTransaction(r, people)).length;
  const busy = uploading || editingRow !== null;
  // Earlier transactions of the selected person
  const history = rows.filter(
    (r) => String(r.empId) === String(form.empId) && r.id !== form.id
  );

  return (
    <>
      {/* 1. ADD / EDIT FORM */}
      <h2>{form.id ? 'Edit' : 'Add'} Transaction</h2>
      <Message msg={msg} />

      {history.length > 0 && (
        <div style={{
          background: '#fff7e0', border: '1px solid #f0c36d',
          borderRadius: 8, padding: 14, marginBottom: 12,
        }}>
          <strong>
            {form.employeeName} ({form.empId}) is already added {history.length} time(s):
          </strong>
          <ul>
            {history.map((h) => (
              <li key={h.id}>
                <strong>{h.skill}</strong> | PM: {h.assignPm || '—'}
                {' | '}Interview: {h.interviewDate || '—'} ({h.interviewStatus || '—'})
                {' | '}Assign status: {h.projectAssignStatus || '—'}
              </li>
            ))}
          </ul>
        </div>
      )}

      <form onSubmit={submit}>
        <label>Emp ID *
          <select value={form.empId ?? ''} required disabled={!!form.id}
            onChange={(e) => setForm({ ...form, empId: e.target.value, employeeName: nameOf(e.target.value) ?? '' })}>
            <option value="">Select</option>
            {form.id && <option value={form.empId}>{form.empId}</option>}
            {!form.id && people.map((p) => <option key={p.empId} value={p.empId}>{p.empId}</option>)}
          </select>
        </label>
        <label>Employee Name
          <input value={form.employeeName ?? ''} readOnly />
        </label>
        <label>Skill *
          <select value={customSkill ? 'OTHERS' : form.skill ?? ''} required
            onChange={(e) => {
              const other = e.target.value === 'OTHERS';
              setCustomSkill(other);
              update('skill', other ? '' : e.target.value);
            }}>
            <option value="">Select Skill</option>
            {skills.map((s) => <option key={s} value={s}>{s}</option>)}
            <option value="OTHERS">Others (Custom Skill)</option>
          </select>
        </label>
        {customSkill && (
          <label>Enter Custom Skill *
            <input value={form.skill ?? ''} maxLength={200} required
              onChange={(e) => update('skill', e.target.value)} />
          </label>
        )}
        <label>Assign PM *
          <select value={form.assignPm ?? ''} required onChange={(e) => update('assignPm', e.target.value)}>
            <option value="">Select PM</option>
            {pmNames.map((pm) => <option key={pm} value={pm}>{pm}</option>)}
          </select>
        </label>
        {fields.map((f) => <Field key={f.name} field={f} form={form} setForm={setForm} />)}
        <button type="submit">Save</button>
        {form.id && <button type="button" onClick={resetForm}>Cancel</button>}
      </form>

      {/* 2. ALL TRANSACTIONS LIST */}
      <h2 style={{ marginTop: 30 }}>All Transactions</h2>
      <Table columns={[...previewColumns]} rows={rows}
        action={(row) => <button type="button" onClick={() => editTransaction(row)}>Edit</button>} />

      {/* 3. EXCEL IMPORT (DRAG & DROP) */}
      <h2 style={{ marginTop: 30 }}>Import Transactions from Excel</h2>
      <div
        onDrop={(e) => { e.preventDefault(); setDragging(false); handleFile(e.dataTransfer.files[0]); }}
        onDragOver={(e) => { e.preventDefault(); setDragging(true); }}
        onDragLeave={() => setDragging(false)}
        style={{
          border: `2px dashed ${dragging ? '#087f72' : '#aaa'}`, borderRadius: 10,
          padding: 30, textAlign: 'center', marginBottom: 20,
          background: dragging ? '#e8f7f4' : '#f8fafc',
        }}>
        <h3>Drag & Drop Excel File Here</h3>
        <p>Supported formats: .xlsx, .xls, .csv</p>
        <input ref={fileInputRef} type="file" accept=".xlsx,.xls,.csv" disabled={uploading}
          onChange={(e) => handleFile(e.target.files[0])} />
      </div>

      {excelRows.length > 0 && (
        <>
          <h3>Excel Preview: {fileName}</h3>
          <p>
            Worksheet: <strong>{sheetName}</strong> | Total: <strong>{excelRows.length}</strong>
            {' | '}Valid: <strong style={{ color: 'green' }}>{excelRows.length - invalidCount}</strong>
            {' | '}Needs Correction: <strong style={{ color: 'red' }}>{invalidCount}</strong>
          </p>
          <div className="scroll" style={{ maxHeight: 420, overflow: 'auto', marginBottom: 20 }}>
            <table style={{ minWidth: 1500 }}>
              <thead>
                <tr>
                  <th>Excel Row</th>
                  {previewColumns.map((c) => <th key={c.name}>{c.label}</th>)}
                  <th>Status</th>
                  <th>Actions</th>
                </tr>
              </thead>
              <tbody>
                {excelRows.map((row, index) => {
                  const error = validateTransaction(row, people);
                  const editing = editingRow === index;
                  return (
                    <tr key={row._excelRow}>
                      <td>{row._excelRow}</td>
                      {previewColumns.map((c) => (
                        <td key={c.name}
                          style={{ background: c.required && !row[c.name] ? '#fee2e2' : undefined }}>
                          {!editing ? (row[c.name] || (c.required ? 'Missing' : '—'))
                            : c.options ? (
                              <select value={editData[c.name] ?? ''}
                                onChange={(e) => updateEditField(c.name, e.target.value)}>
                                <option value="">Select</option>
                                {c.options.map((o) => <option key={o} value={o}>{o}</option>)}
                              </select>
                            ) : (
                              <input type={c.type || 'text'} value={editData[c.name] ?? ''}
                                maxLength={c.max} readOnly={c.name === 'employeeName'}
                                onChange={(e) => updateEditField(c.name, e.target.value)} />
                            )}
                        </td>
                      ))}
                      <td>
                        <strong style={{ color: error ? '#dc2626' : '#15803d' }}>
                          {error ? 'Needs Correction' : 'Ready'}
                        </strong>
                        <div style={{ color: '#dc2626', fontSize: 12 }}>
                          {error || row._importError}
                        </div>
                      </td>
                      <td>
                        {editing ? (
                          <>
                            <button type="button" onClick={saveEdit}>Save</button>{' '}
                            <button type="button" onClick={() => { setEditingRow(null); setMsg(null); }}>Cancel</button>
                          </>
                        ) : (
                          <>
                            <button type="button" disabled={busy}
                              onClick={() => { setEditingRow(index); setEditData({ ...row }); }}>Edit</button>{' '}
                            <button type="button" disabled={busy} style={{ background: '#dc2626' }}
                              onClick={() => setExcelRows((prev) => prev.filter((_, i) => i !== index))}>Delete</button>
                          </>
                        )}
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
          <button type="button" onClick={importTransactions} disabled={busy || invalidCount > 0}>
            {uploading ? 'Importing...' : `Import ${excelRows.length} Transactions`}
          </button>{' '}
          <button type="button" onClick={clearExcel} disabled={uploading}>Cancel Import</button>
          {progress && <p>{progress}</p>}
        </>
      )}
    </>
  );
}