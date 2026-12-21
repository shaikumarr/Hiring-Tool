
import { useEffect, useRef, useState } from 'react';
import * as XLSX from 'xlsx';

import {
  getResources,
  getTransactions,
  saveTransaction,
} from '../services/api';

import {
  Field,
  Message,
  Table,
  clean,
} from '../components/Common';

// ========================================
// DROPDOWN OPTIONS
// ========================================

const skills = [
  'Java',
  'Spring Boot',
  'React.js',
  'Angular',
  'Python',
  'SQL',
  'JavaScript',
  '.NET',
  'DevOps',
  'Manual & Automation Testing',
];

const pmNames = [
  'Bharathi Selvaraj',
  'Rajasekaran R',
  'Arthy Ravi',
  'Srinivasan S',
  'Srivathsa S',
  'Praveen Santhanam',
  'Hemamalini',
];

const blank = {
  projectAssignStatus: '',
};

const fields = [
  {
    name: 'assignDate',
    label: 'Assign Date',
    type: 'date',
    required: true,
  },
  {
    name: 'interviewDate',
    label: 'Interview Date',
    type: 'date',
    required: true,
  },
  {
    name: 'interviewStatus',
    label: 'Interview Status',
    required: true,
    options: ['SCHEDULED', 'SELECT', 'REJECT'],
  },
  {
    name: 'interviewFeedback',
    label: 'Feedback',
    max: 1000,
  },
  {
    name: 'projectAllocationDate',
    label: 'Project Allocation Date',
    type: 'date',
  },
  {
    name: 'projectAssignStatus',
    label: 'Project Assign Status',
    required: false,
    options: ['ASSIGNED', 'IN PROGRESS', 'ON-HOLD'],
  },
  {
    name: 'comments',
    label: 'Comments',
    max: 1000,
  },
];

const columns = [
  { name: 'empId', label: 'Emp ID' },
  { name: 'employeeName', label: 'Name' },
  { name: 'skill', label: 'Skill' },
  { name: 'assignPm', label: 'Assign PM' },
  ...fields,
];

// ========================================
// EXCEL COLUMN ALIASES
// ========================================

const columnAliases = {
  empId: [
    'Employee ID',
    'Emp ID',
    'EmpID',
    'Employee Number',
    'Employee No',
    'Associate ID',
  ],

  employeeName: [
    'Employee Name',
    'Emp Name',
    'Full Name',
    'Name',
    'Resource Name',
  ],

  skill: [
    'Skill',
    'Skills',
    'Technology',
    'Technical Skill',
  ],

  assignPm: [
    'Assign PM',
    'Assigned PM',
    'PM',
    'Project Manager',
    'PM Name',
  ],

  assignDate: [
    'Assign Date',
    'Assignment Date',
  ],

  interviewDate: [
    'Interview Date',
  ],

  interviewStatus: [
    'Interview Status',
    'Status',
  ],

  interviewFeedback: [
    'Feedback',
    'Interview Feedback',
  ],

  projectAllocationDate: [
    'Project Allocation Date',
    'Allocation Date',
  ],

  projectAssignStatus: [
    'Assign Status',
    'Project Assign Status',
    'Project Assignment Status',
  ],

  comments: [
    'Comments',
    'Remarks',
  ],
};

// ========================================
// HELPER FUNCTIONS
// ========================================

function normalize(value) {
  return String(value ?? '')
    .toLowerCase()
    .replace(/[^a-z0-9]/g, '');
}

function getAliases(fieldName) {
  return [
    fieldName,
    ...(columnAliases[fieldName] || []),
  ].map(normalize);
}

function matchOption(value, options) {
  const text = String(value ?? '').trim();

  if (!text) return '';

  return (
    options.find(
      (option) => normalize(option) === normalize(text)
    ) || text
  );
}

// ========================================
// DATE CONVERSION
// ========================================

function makeDate(year, month, day) {
  const y = Number(year);
  const m = Number(month);
  const d = Number(day);

  const date = new Date(Date.UTC(y, m - 1, d));

  if (
    date.getUTCFullYear() !== y ||
    date.getUTCMonth() + 1 !== m ||
    date.getUTCDate() !== d
  ) {
    return '';
  }

  return [
    String(y).padStart(4, '0'),
    String(m).padStart(2, '0'),
    String(d).padStart(2, '0'),
  ].join('-');
}

function formatExcelDate(value) {
  if (value === null || value === undefined || value === '') {
    return '';
  }

  // Excel numeric date
  if (typeof value === 'number') {
    const parsed = XLSX.SSF.parse_date_code(value);

    if (!parsed) return '';

    const year = String(parsed.y).padStart(4, '0');
    const month = String(parsed.m).padStart(2, '0');
    const day = String(parsed.d).padStart(2, '0');

    return `${year}-${month}-${day}`;
  }

  // JavaScript Date object
  if (value instanceof Date && !isNaN(value.getTime())) {
    const year = value.getFullYear();
    const month = String(value.getMonth() + 1).padStart(2, '0');
    const day = String(value.getDate()).padStart(2, '0');

    return `${year}-${month}-${day}`;
  }

  const text = String(value).trim();

  // YYYY-MM-DD
  if (/^\d{4}-\d{2}-\d{2}$/.test(text)) {
    return isValidDate(text) ? text : '';
  }

  // DD-MM-YYYY or DD/MM/YYYY
  const numericDate = text.match(
    /^(\d{1,2})[-/](\d{1,2})[-/](\d{4})$/
  );

  if (numericDate) {
    const day = numericDate[1].padStart(2, '0');
    const month = numericDate[2].padStart(2, '0');
    const year = numericDate[3];

    const formatted = `${year}-${month}-${day}`;

    return isValidDate(formatted) ? formatted : '';
  }

  // DD-MMM-YYYY, for example 21-Dec-2026
  const namedDate = text.match(
    /^(\d{1,2})[-/\s]([A-Za-z]{3})[-/\s](\d{4})$/
  );

  if (namedDate) {
    const months = {
      jan: '01', feb: '02', mar: '03',
      apr: '04', may: '05', jun: '06',
      jul: '07', aug: '08', sep: '09',
      oct: '10', nov: '11', dec: '12',
    };

    const month = months[namedDate[2].toLowerCase()];

    if (month) {
      const formatted =
        `${namedDate[3]}-${month}-${namedDate[1].padStart(2, '0')}`;

      return isValidDate(formatted) ? formatted : '';
    }
  }

  return '';
}

function isValidDate(value) {
  if (!value) return true;

  if (!/^\d{4}-\d{2}-\d{2}$/.test(value)) {
    return false;
  }

  const [year, month, day] = value.split('-').map(Number);

  const date = new Date(
    Date.UTC(year, month - 1, day)
  );

  return (
    date.getUTCFullYear() === year &&
    date.getUTCMonth() + 1 === month &&
    date.getUTCDate() === day
  );
}

// ========================================
// FIND EXCEL HEADER ROW
// ========================================

function findHeaderRow(sheet) {
  const allRows = XLSX.utils.sheet_to_json(sheet, {
    header: 1,
    defval: '',
    raw: true,
  });

  for (
    let i = 0;
    i < Math.min(allRows.length, 50);
    i++
  ) {
    const values = allRows[i].map(normalize);

    const hasId = values.some((value) =>
      getAliases('empId').includes(value)
    );

    const hasSkill = values.some((value) =>
      getAliases('skill').includes(value)
    );

    if (hasId && hasSkill) {
      return i;
    }
  }

  return -1;
}

function getCellValue(row, headers, fieldName) {
  const aliases = getAliases(fieldName);

  const index = headers.findIndex((header) =>
    aliases.includes(normalize(header))
  );

  return index >= 0 ? row[index] ?? '' : '';
}

// ========================================
// TRANSACTION VALIDATION
// ========================================

function validateTransaction(row, people) {
  if (!String(row.empId ?? '').trim()) {
    return 'Employee ID is required';
  }

  if (
    people.length &&
    !people.some(
      (person) =>
        String(person.empId).trim() ===
        String(row.empId).trim()
    )
  ) {
    return 'Employee ID does not exist in available resources';
  }

  if (!String(row.employeeName ?? '').trim()) {
    return 'Employee Name is required';
  }

  if (!String(row.skill ?? '').trim()) {
    return 'Skill is required';
  }

  if (String(row.skill).length > 200) {
    return 'Skill cannot exceed 200 characters';
  }

  if (!pmNames.includes(row.assignPm)) {
    return 'Select a valid Assign PM';
  }

  if (!row.assignDate) {
    return 'Assign Date is required';
  }

  if (!isValidDate(row.assignDate)) {
    return 'Assign Date is invalid';
  }

  if (!row.interviewDate) {
    return 'Interview Date is required';
  }

  if (!isValidDate(row.interviewDate)) {
    return 'Interview Date is invalid';
  }

  if (
    !['SCHEDULED', 'SELECT', 'REJECT'].includes(
      row.interviewStatus
    )
  ) {
    return 'Select a valid Interview Status';
  }

  // Assign Status is optional
  if (
    row.projectAssignStatus &&
    !['ASSIGNED', 'IN PROGRESS', 'ON-HOLD'].includes(
      row.projectAssignStatus
    )
  ) {
    return 'Select a valid Assign Status';
  }

  // Project Allocation Date is optional
  if (!isValidDate(row.projectAllocationDate)) {
    return 'Project Allocation Date is invalid';
  }

  for (const field of fields) {
    if (
      field.max &&
      String(row[field.name] ?? '').length > field.max
    ) {
      return `${field.label} exceeds ${field.max} characters`;
    }
  }

  return '';
}

// ========================================
// MAIN COMPONENT
// ========================================

export default function TransactionsPage() {
  const [rows, setRows] = useState([]);
  const [people, setPeople] = useState([]);

  const [form, setForm] = useState(blank);
  const [customSkill, setCustomSkill] = useState(false);

  const [msg, setMsg] = useState(null);

  // Excel states
  const [excelRows, setExcelRows] = useState([]);
  const [fileName, setFileName] = useState('');
  const [sheetName, setSheetName] = useState('');

  const [dragging, setDragging] = useState(false);
  const [uploading, setUploading] = useState(false);
  const [progress, setProgress] = useState('');

  const [editingRow, setEditingRow] = useState(null);
  const [editData, setEditData] = useState({});

  const fileInputRef = useRef(null);

  const fail = (error) => {
    setMsg({
      type: 'error',
      text: error.message || String(error),
    });
  };

  const load = () =>
    Promise.all([
      getTransactions(),
      getResources('AVAILABLE'),
    ])
      .then(([transactions, resources]) => {
        setRows(transactions);
        setPeople(resources);
      })
      .catch(fail);

  useEffect(() => {
    load();
  }, []);

  // ========================================
  // MANUAL TRANSACTION ENTRY
  // ========================================

  function pick(e) {
    const person = people.find(
      (p) => String(p.empId) === e.target.value
    );

    setForm((prev) => ({
      ...prev,
      empId: e.target.value,
      employeeName: person?.employeeName ?? '',
    }));
  }

  function handleSkillChange(e) {
    const value = e.target.value;

    if (value === 'OTHERS') {
      setCustomSkill(true);

      setForm((prev) => ({
        ...prev,
        skill: '',
      }));
    } else {
      setCustomSkill(false);

      setForm((prev) => ({
        ...prev,
        skill: value,
      }));
    }
  }

  function editTransaction(row) {
    setForm(row);

    setCustomSkill(
      Boolean(row.skill) && !skills.includes(row.skill)
    );

    setMsg(null);
  }

  function resetForm() {
    setForm(blank);
    setCustomSkill(false);
  }

  async function submit(e) {
    e.preventDefault();

    const data = clean(form);

    if (!data.empId) {
      return fail(new Error('Employee ID is required'));
    }

    if (!data.skill || !data.skill.trim()) {
      return fail(new Error('Skill cannot be blank'));
    }

    if (data.skill.length > 200) {
      return fail(new Error('Skill cannot exceed 200 characters'));
    }

    if (!data.assignPm) {
      return fail(new Error('Assign PM is required'));
    }

    if (!data.assignDate) {
      return fail(new Error('Assign Date is required'));
    }

    if (!data.interviewDate) {
      return fail(new Error('Interview Date is required'));
    }

    if (!data.interviewStatus) {
      return fail(new Error('Interview Status is required'));
    }

    try {
      await saveTransaction(data);

      resetForm();

      setMsg({
        type: 'success',
        text: 'Transaction saved successfully',
      });

      await load();
    } catch (err) {
      fail(err);
    }
  }

  // ========================================
  // READ EXCEL FILE
  // ========================================

  async function handleFile(file) {
    if (!file || uploading) return;

    const extension = file.name
      .split('.')
      .pop()
      .toLowerCase();

    if (!['xlsx', 'xls', 'csv'].includes(extension)) {
      return fail(
        new Error('Please upload an XLSX, XLS or CSV file')
      );
    }

    try {
      setMsg(null);
      setExcelRows([]);
      setFileName('');
      setSheetName('');
      setEditingRow(null);
      setEditData({});

      const buffer = await file.arrayBuffer();

      // Read raw Excel serial dates consistently
      const workbook = XLSX.read(buffer, {
        type: 'array',
        cellDates: false,
      });

      let selectedSheet = null;
      let selectedHeaderIndex = -1;

      // Find transaction worksheet
      for (const name of workbook.SheetNames) {
        const worksheet = workbook.Sheets[name];
        const headerIndex = findHeaderRow(worksheet);

        if (headerIndex >= 0) {
          selectedSheet = name;
          selectedHeaderIndex = headerIndex;
          break;
        }
      }

      if (!selectedSheet) {
        throw new Error(
          'No transaction sheet found. Check the Excel column headers.'
        );
      }

      const worksheet = workbook.Sheets[selectedSheet];

      const allRows = XLSX.utils.sheet_to_json(worksheet, {
        header: 1,
        defval: '',
        raw: true,
      });

      const headers = allRows[selectedHeaderIndex];

      const mappedRows = allRows
        .slice(selectedHeaderIndex + 1)
        .map((row, index) => {
          const transaction = {
            _excelRow: selectedHeaderIndex + index + 2,
          };

          const allFields = [
            'empId',
            'employeeName',
            'skill',
            'assignPm',
            ...fields.map((field) => field.name),
          ];

          allFields.forEach((fieldName) => {
            let value = getCellValue(
              row,
              headers,
              fieldName
            );

            const field = fields.find(
              (item) => item.name === fieldName
            );

            if (field?.type === 'date') {
              value = formatExcelDate(value);
            } else {
              value = String(value ?? '').trim();
            }

            if (fieldName === 'interviewStatus') {
              value = matchOption(value, [
                'SCHEDULED',
                'SELECT',
                'REJECT',
              ]);
            }

            if (fieldName === 'projectAssignStatus') {
              const statusAliases = {
                hold: 'ON-HOLD',
                onhold: 'ON-HOLD',
                inprogress: 'IN PROGRESS',
              };

              value =
                statusAliases[normalize(value)] ??
                matchOption(value, [
                  'ASSIGNED',
                  'IN PROGRESS',
                  'ON-HOLD',
                ]);
            }

            if (fieldName === 'assignPm') {
              const pmAliases = {
                arthy: 'Arthy Ravi',
              };

              value =
                pmAliases[normalize(value)] ??
                matchOption(value, pmNames);
            }

            transaction[fieldName] = value;
          });

          // Fill employee name using resource data
          const person = people.find(
            (p) =>
              String(p.empId).trim() ===
              String(transaction.empId).trim()
          );

          if (person) {
            transaction.employeeName = person.employeeName;
          }

          return transaction;
        })
        .filter((row) => row.empId || row.skill);

      if (!mappedRows.length) {
        throw new Error(
          'No transaction records found in the selected worksheet'
        );
      }

      setExcelRows(mappedRows);
      setFileName(file.name);
      setSheetName(selectedSheet);

      const invalidCount = mappedRows.filter(
        (row) => validateTransaction(row, people)
      ).length;

      setMsg({
        type: 'success',
        text:
          `${mappedRows.length} transaction records extracted from "${selectedSheet}". ` +
          `${invalidCount} records need correction before importing.`,
      });
    } catch (err) {
      fail(err);
    }
  }

  // ========================================
  // DRAG AND DROP
  // ========================================

  function handleDrop(e) {
    e.preventDefault();
    setDragging(false);

    if (uploading) return;

    handleFile(e.dataTransfer.files[0]);
  }

  function handleDragOver(e) {
    e.preventDefault();

    if (!uploading) {
      setDragging(true);
    }
  }

  function handleDragLeave(e) {
    e.preventDefault();
    setDragging(false);
  }

  // ========================================
  // EDIT EXCEL ROW
  // ========================================

  function startEdit(index) {
    if (uploading) return;

    setEditingRow(index);
    setEditData({ ...excelRows[index] });
    setMsg(null);
  }

  function updateEditField(name, value) {
    setEditData((previous) => ({
      ...previous,
      [name]: value,
    }));
  }

  function saveEdit() {
    const error = validateTransaction(editData, people);

    if (error) {
      return fail(new Error(error));
    }

    setExcelRows((previous) =>
      previous.map((row, index) =>
        index === editingRow ? { ...editData } : row
      )
    );

    setEditingRow(null);
    setEditData({});
    setMsg(null);
  }

  function cancelEdit() {
    setEditingRow(null);
    setEditData({});
    setMsg(null);
  }

  // ========================================
  // DELETE EXCEL ROW
  // ========================================

  function deleteExcelRow(index) {
    if (uploading) return;

    setExcelRows((previous) =>
      previous.filter((_, i) => i !== index)
    );

    setEditingRow(null);
    setEditData({});
    setMsg(null);
  }

  // ========================================
  // IMPORT TRANSACTIONS
  // ========================================

  async function importTransactions() {
    if (!excelRows.length || uploading) return;

    if (editingRow !== null) {
      return fail(
        new Error('Save or cancel your current edit before importing')
      );
    }

    const invalid = excelRows.find(
      (row) => validateTransaction(row, people)
    );

    if (invalid) {
      return fail(
        new Error(
          `Excel row ${invalid._excelRow}: ${
            validateTransaction(invalid, people)
          }. Please edit or delete this row.`
        )
      );
    }

    setUploading(true);
    setMsg(null);

    let successCount = 0;
    const failedRows = [];

    try {
      for (let i = 0; i < excelRows.length; i++) {
        const row = excelRows[i];

        const {
          _excelRow,
          ...transaction
        } = row;

        setProgress(
          `Importing ${i + 1} of ${excelRows.length}`
        );

        try {
          await saveTransaction(clean(transaction));
          successCount++;
        } catch (err) {
          failedRows.push({
            ...row,
            _importError: err.message || 'Import failed',
          });
        }
      }

      await load();

      if (failedRows.length === 0) {
        setExcelRows([]);
        setFileName('');
        setSheetName('');

        setMsg({
          type: 'success',
          text: `${successCount} transactions imported successfully`,
        });
      } else {
        setExcelRows(failedRows);

        setMsg({
          type: 'error',
          text:
            `${successCount} imported successfully. ` +
            `${failedRows.length} failed. Only failed rows remain for correction and retry.`,
        });
      }
    } catch (err) {
      fail(err);
    } finally {
      setUploading(false);
      setProgress('');
    }
  }

  // ========================================
  // CLEAR EXCEL
  // ========================================

  function clearExcel() {
    if (uploading) return;

    setExcelRows([]);
    setFileName('');
    setSheetName('');
    setProgress('');
    setEditingRow(null);
    setEditData({});
    setMsg(null);

    if (fileInputRef.current) {
      fileInputRef.current.value = '';
    }
  }

  // ========================================
  // PREVIEW COUNTS
  // ========================================

  const invalidCount = excelRows.filter(
    (row) => validateTransaction(row, people)
  ).length;

  const validCount = excelRows.length - invalidCount;

  const previewColumns = [
    { name: 'empId', label: 'Emp ID', required: true },
    { name: 'employeeName', label: 'Employee Name', required: true },
    { name: 'skill', label: 'Skill', required: true },
    { name: 'assignPm', label: 'Assign PM', required: true },
    ...fields,
  ];

  // ========================================
  // UI
  // ========================================

  return (
    <>
      <h2>
        {form.id ? 'Edit' : 'Add'} Transaction
      </h2>

      <Message msg={msg} />

      {/* MANUAL TRANSACTION FORM */}

      <form onSubmit={submit}>
        <label>
          Emp ID *

          <select
            value={form.empId ?? ''}
            onChange={pick}
            required
            disabled={!!form.id}
          >
            <option value="">Select</option>

            {form.id && (
              <option value={form.empId}>
                {form.empId}
              </option>
            )}

            {!form.id &&
              people.map((p) => (
                <option key={p.empId} value={p.empId}>
                  {p.empId}
                </option>
              ))}
          </select>
        </label>

        <label>
          Employee Name

          <input
            value={form.employeeName ?? ''}
            readOnly
          />
        </label>

        <label>
          Skill *

          <select
            value={
              customSkill ? 'OTHERS' : form.skill ?? ''
            }
            onChange={handleSkillChange}
            required
          >
            <option value="">Select Skill</option>

            {skills.map((skill) => (
              <option key={skill} value={skill}>
                {skill}
              </option>
            ))}

            <option value="OTHERS">
              Others (Custom Skill)
            </option>
          </select>
        </label>

        {customSkill && (
          <label>
            Enter Custom Skill *

            <input
              type="text"
              placeholder="Enter your skill"
              value={form.skill ?? ''}
              maxLength={200}
              required
              onChange={(e) =>
                setForm((prev) => ({
                  ...prev,
                  skill: e.target.value,
                }))
              }
            />
          </label>
        )}

        <label>
          Assign PM *

          <select
            value={form.assignPm ?? ''}
            required
            onChange={(e) =>
              setForm((prev) => ({
                ...prev,
                assignPm: e.target.value,
              }))
            }
          >
            <option value="">Select PM</option>

            {pmNames.map((pm) => (
              <option key={pm} value={pm}>
                {pm}
              </option>
            ))}
          </select>
        </label>

        {fields.map((field) => (
          <Field
            key={field.name}
            field={field}
            form={form}
            setForm={setForm}
          />
        ))}

        <button type="submit">
          Save
        </button>

        {form.id && (
          <button
            type="button"
            onClick={resetForm}
          >
            Cancel
          </button>
        )}
      </form>

      {/* EXCEL IMPORT SECTION */}

      <h2 style={{ marginTop: '30px' }}>
        Import Transactions from Excel
      </h2>

      <div
        onDrop={handleDrop}
        onDragOver={handleDragOver}
        onDragLeave={handleDragLeave}
        style={{
          border: dragging
            ? '2px dashed #087f72'
            : '2px dashed #aaa',
          borderRadius: '10px',
          padding: '30px',
          textAlign: 'center',
          background: dragging
            ? '#e8f7f4'
            : '#f8fafc',
          marginBottom: '20px',
        }}
      >
        <h3>Drag & Drop Excel File Here</h3>

        <p>Supported formats: .xlsx, .xls, .csv</p>

        <input
          ref={fileInputRef}
          type="file"
          accept=".xlsx,.xls,.csv"
          disabled={uploading}
          onChange={(e) =>
            handleFile(e.target.files[0])
          }
        />
      </div>

      {/* EXCEL PREVIEW */}

      {excelRows.length > 0 && (
        <>
          <h3>
            Excel Preview: {fileName}
          </h3>

          <p>
            Worksheet: <strong>{sheetName}</strong>
          </p>

          <p>
            Total: <strong>{excelRows.length}</strong>
            {' | '}
            Valid:{' '}
            <strong style={{ color: 'green' }}>
              {validCount}
            </strong>
            {' | '}
            Needs Correction:{' '}
            <strong style={{ color: 'red' }}>
              {invalidCount}
            </strong>
          </p>

          <div
            style={{
              maxHeight: '420px',
              overflow: 'auto',
              marginBottom: '20px',
              border: '1px solid #ddd',
              borderRadius: '8px',
            }}
          >
            <table
              style={{
                width: '100%',
                borderCollapse: 'collapse',
                minWidth: '1500px',
              }}
            >
              <thead>
                <tr>
                  <th style={headerStyle}>Excel Row</th>

                  {previewColumns.map((field) => (
                    <th
                      key={field.name}
                      style={headerStyle}
                    >
                      {field.label}
                    </th>
                  ))}

                  <th style={headerStyle}>Status</th>
                  <th style={headerStyle}>Actions</th>
                </tr>
              </thead>

              <tbody>
                {excelRows.map((row, index) => {
                  const error = validateTransaction(row, people);
                  const isEditing = editingRow === index;

                  return (
                    <tr
                      key={`${row._excelRow}-${index}`}
                    >
                      <td style={cellStyle}>
                        {row._excelRow}
                      </td>

                      {previewColumns.map((field) => {
                        const value = isEditing
                          ? editData[field.name] ?? ''
                          : row[field.name] ?? '';

                        const missing =
                          field.required &&
                          !String(row[field.name] ?? '').trim();

                        return (
                          <td
                            key={field.name}
                            style={{
                              ...cellStyle,
                              background: missing
                                ? '#fee2e2'
                                : 'transparent',
                            }}
                          >
                            {isEditing ? (
                              field.options ? (
                                <select
                                  value={value}
                                  onChange={(e) =>
                                    updateEditField(
                                      field.name,
                                      e.target.value
                                    )
                                  }
                                  style={inputStyle}
                                >
                                  <option value="">
                                    Select
                                  </option>

                                  {field.options.map((option) => (
                                    <option
                                      key={option}
                                      value={option}
                                    >
                                      {option}
                                    </option>
                                  ))}
                                </select>
                              ) : (
                                <input
                                  type={
                                    field.type === 'date'
                                      ? 'date'
                                      : 'text'
                                  }
                                  value={value}
                                  maxLength={field.max}
                                  onChange={(e) =>
                                    updateEditField(
                                      field.name,
                                      e.target.value
                                    )
                                  }
                                  style={inputStyle}
                                />
                              )
                            ) : (
                              value || (
                                <span
                                  style={{
                                    color: field.required
                                      ? '#dc2626'
                                      : '#9ca3af',
                                  }}
                                >
                                  {field.required
                                    ? 'Missing'
                                    : '—'}
                                </span>
                              )
                            )}
                          </td>
                        );
                      })}

                      <td style={cellStyle}>
                        {error ? (
                          <span
                            style={{
                              color: '#dc2626',
                              fontWeight: 'bold',
                            }}
                            title={error}
                          >
                            Needs Correction
                          </span>
                        ) : (
                          <span
                            style={{
                              color: '#15803d',
                              fontWeight: 'bold',
                            }}
                          >
                            Ready
                          </span>
                        )}

                        {row._importError && (
                          <div
                            style={{
                              color: '#dc2626',
                              fontSize: '12px',
                              marginTop: '5px',
                            }}
                          >
                            {row._importError}
                          </div>
                        )}
                      </td>

                      <td
                        style={{
                          ...cellStyle,
                          whiteSpace: 'nowrap',
                        }}
                      >
                        {isEditing ? (
                          <>
                            <button
                              type="button"
                              onClick={saveEdit}
                              disabled={uploading}
                            >
                              Save
                            </button>

                            <button
                              type="button"
                              onClick={cancelEdit}
                              disabled={uploading}
                              style={{ marginLeft: '6px' }}
                            >
                              Cancel
                            </button>
                          </>
                        ) : (
                          <>
                            <button
                              type="button"
                              onClick={() => startEdit(index)}
                              disabled={
                                uploading ||
                                editingRow !== null
                              }
                            >
                              Edit
                            </button>

                            <button
                              type="button"
                              onClick={() => deleteExcelRow(index)}
                              disabled={
                                uploading ||
                                editingRow !== null
                              }
                              style={{
                                marginLeft: '6px',
                                background: '#dc2626',
                                color: 'white',
                              }}
                            >
                              Delete
                            </button>
                          </>
                        )}
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>

          {/* IMPORT BUTTONS */}

          <button
            type="button"
            onClick={importTransactions}
            disabled={
              uploading ||
              invalidCount > 0 ||
              editingRow !== null
            }
          >
            {uploading
              ? 'Importing...'
              : `Import ${excelRows.length} Transactions`}
          </button>

          <button
            type="button"
            onClick={clearExcel}
            disabled={uploading}
            style={{ marginLeft: '10px' }}
          >
            Cancel Import
          </button>

          {progress && (
            <p>{progress}</p>
          )}

          {invalidCount > 0 && (
            <p style={{ color: '#dc2626' }}>
              Correct or delete the {invalidCount} invalid
              record(s) before importing.
            </p>
          )}
        </>
      )}

      {/* ALL TRANSACTIONS */}

      <h2 style={{ marginTop: '30px' }}>
        All Transactions
      </h2>

      <Table
        columns={columns}
        rows={rows}
        action={(row) => (
          <button
            type="button"
            onClick={() => editTransaction(row)}
          >
            Edit
          </button>
        )}
      />
    </>
  );
}

// ========================================
// STYLES
// ========================================

const headerStyle = {
  padding: '10px',
  border: '1px solid #ddd',
  background: '#e5e7eb',
  textAlign: 'left',
  whiteSpace: 'nowrap',
};

const cellStyle = {
  padding: '8px',
  border: '1px solid #ddd',
  verticalAlign: 'middle',
};

const inputStyle = {
  width: '100%',
  minWidth: '120px',
  padding: '7px',
  border: '1px solid #aaa',
  borderRadius: '4px',
  boxSizing: 'border-box',
};
