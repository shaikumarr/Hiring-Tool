import { useEffect, useRef, useState } from 'react';
import * as XLSX from 'xlsx';

import { addResource, getResources } from '../services/api';
import { Field, Message, Table, clean } from '../components/Common';
import { addAging, withAging } from '../utils/aging';

// ========================================
// DROPDOWN OPTIONS
// ========================================



const levels = [
  'L1', 'L2', 'L3', 'L4', 'L5',
  'L6', 'L7', 'L8', 'L9', 'L10',
];

const roles = [
	'Java FSD',
	'Java Backend',
	'AI Engineer',
	'Data Engineer',
	'Mainframe',
	'Product Owner',
	'Scrum Lead',
	'SDET',
	'QE',
];

// ========================================
// FORM FIELDS
// ========================================

export const fields = [
  {
    name: 'empId',
    label: 'Emp ID',
    required: true,
    max: 20,
  },
  {
    name: 'employeeName',
    label: 'Employee Name',
    required: true,
    max: 100,
  },
  {
    name: 'employmentType',
    label: 'Employment Type',
    required: true,
    options: ['INTERNAL', 'EXTERNAL'],
  },
  {
    name: 'shore',
    label: 'Shore',
    required: true,
    options: ['OFFSHORE', 'ONSHORE'],
  },
  {
    name: 'location',
    label: 'Location',
    max: 100,
  },
  {
    name: 'assignmentDate',
    label: 'Assignment Date',
    type: 'date',
  },
  {
    name: 'level',
    label: 'Level',
    options: levels,
  },
  {
    name: 'role',
    label: 'Role',
    options: roles,
  },
];

// ========================================
// EXCEL COLUMN ALIASES
// ========================================

const columnAliases = {
  empId: [
    'EMP ID',
    'Employee ID',
    'EmpID',
    'Employee Number',
    'Employee No',
    'Associate ID',
    'Associate Code',
  ],
  employeeName: [
    'Employee Name',
    'Emp Name',
    'Full Name',
    'Name',
    'Resource Name',
  ],
  employmentType: [
    'Internal / External',
    'Internal/External',
    'Employment Type',
    'Employee Type',
    'Type',
  ],
  shore: [
    'Offshore / Onshore',
    'Offshore/Onshore',
    'Shore',
    'Shore Type',
  ],
  location: [
    'Location',
    'Work Location',
    'Base Location',
    'City',
  ],
  assignmentDate: [
    'Assignment Date',
    'Assigned Date',
    'Date of Assignment',
  ],
  level: [
    'Level',
    'Grade',
    'Employee Level',
    'Band',
  ],
  role: [
    'Role',
    'Designation',
    'Job Role',
    'Job Title',
  ],
};

// ========================================
// HELPERS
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

  if (options === levels) {
    const match = text.match(/^(?:Level|L)\s*(\d+)$/i);

    if (match) {
      const result = `L${match[1]}`;

      if (levels.includes(result)) {
        return result;
      }
    }
  }

  const found = options.find(
    (option) => normalize(option) === normalize(text)
  );

  return found || text;
}

function formatExcelDate(value) {
  if (value === null || value === undefined || value === '') {
    return '';
  }

  if (value instanceof Date) {
    if (Number.isNaN(value.getTime())) return '';

    const year = value.getFullYear();
    const month = String(value.getMonth() + 1).padStart(2, '0');
    const day = String(value.getDate()).padStart(2, '0');

    return `${year}-${month}-${day}`;
  }

  if (typeof value === 'number') {
    const date = XLSX.SSF.parse_date_code(value);

    if (date && date.y && date.m && date.d) {
      return [
        date.y,
        String(date.m).padStart(2, '0'),
        String(date.d).padStart(2, '0'),
      ].join('-');
    }

    return '';
  }

  const text = String(value).trim();

  if (/^\d{4}-\d{2}-\d{2}$/.test(text)) {
    return text;
  }

  // DD-MM-YYYY or DD/MM/YYYY
  const numericDate = text.match(
    /^(\d{1,2})[-/](\d{1,2})[-/](\d{4})$/
  );

  if (numericDate) {
    const day = numericDate[1].padStart(2, '0');
    const month = numericDate[2].padStart(2, '0');
    const year = numericDate[3];

    return `${year}-${month}-${day}`;
  }

  // DD-MMM-YYYY, e.g. 15-Jan-2026
  const monthNames = {
    jan: '01',
    feb: '02',
    mar: '03',
    apr: '04',
    may: '05',
    jun: '06',
    jul: '07',
    aug: '08',
    sep: '09',
    oct: '10',
    nov: '11',
    dec: '12',
  };

  const namedDate = text.match(
    /^(\d{1,2})[-/\s]([A-Za-z]{3})[-/\s](\d{4})$/
  );

  if (namedDate) {
    const month = monthNames[namedDate[2].toLowerCase()];

    if (month) {
      return `${namedDate[3]}-${month}-${namedDate[1].padStart(2, '0')}`;
    }
  }

  // Dates like 15-Jan have no year.
  // Keep them blank rather than guessing the year.
  return '';
}

function isValidDate(value) {
  if (!value) return true;

  if (!/^\d{4}-\d{2}-\d{2}$/.test(value)) {
    return false;
  }

  const [year, month, day] = value.split('-').map(Number);

  const date = new Date(Date.UTC(year, month - 1, day));

  return (
    date.getUTCFullYear() === year &&
    date.getUTCMonth() + 1 === month &&
    date.getUTCDate() === day
  );
}

function findHeaderRow(sheet) {
  const allRows = XLSX.utils.sheet_to_json(sheet, {
    header: 1,
    defval: '',
    raw: true,
  });

  for (let i = 0; i < Math.min(allRows.length, 50); i++) {
    const values = allRows[i].map(normalize);

    const hasId = values.some((value) =>
      getAliases('empId').includes(value)
    );

    const hasName = values.some((value) =>
      getAliases('employeeName').includes(value)
    );

    if (hasId && hasName) {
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

function validateResource(row) {
  if (!String(row.empId ?? '').trim()) {
    return 'Employee ID is required';
  }

  if (!String(row.employeeName ?? '').trim()) {
    return 'Employee Name is required';
  }

  if (!['INTERNAL', 'EXTERNAL'].includes(row.employmentType)) {
    return 'Select a valid Employment Type';
  }

  if (!['OFFSHORE', 'ONSHORE'].includes(row.shore)) {
    return 'Select a valid Shore';
  }

  if (!isValidDate(row.assignmentDate)) {
    return 'Assignment Date is invalid';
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

export default function ResourcesPage() {
  const [rows, setRows] = useState([]);
  const [form, setForm] = useState({});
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

  const fail = (error) => {
    setMsg({
      type: 'error',
      text: error.message || String(error),
    });
  };

  const load = () =>
    getResources('AVAILABLE')
      .then(setRows)
      .catch(fail);

  useEffect(() => {
    load();
  }, []);

  // ========================================
  // MANUAL RESOURCE ADD
  // ========================================

  async function submit(e) {
    e.preventDefault();

    const data = clean(form);
    const error = validateResource(data);

    if (error) {
      return fail(new Error(error));
    }

    try {
      await addResource(data);

      setForm({});

      setMsg({
        type: 'success',
        text: 'Resource added successfully',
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

      const workbook = XLSX.read(buffer, {
        type: 'array',
        cellDates: true,
      });

      let selectedSheet = null;
      let selectedHeaderIndex = -1;

      // Search every worksheet for employee resource headers.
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
          'No employee resource sheet found. Please check the workbook headers.'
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
          const resource = {
            _excelRow: selectedHeaderIndex + index + 2,
          };

          fields.forEach((field) => {
            let value = getCellValue(
              row,
              headers,
              field.name
            );

            if (field.type === 'date') {
              value = formatExcelDate(value);
            } else {
              value = String(value ?? '').trim();
            }

            if (field.name === 'employmentType') {
              value = matchOption(
                value,
                ['INTERNAL', 'EXTERNAL']
              );
            }

            if (field.name === 'shore') {
              value = matchOption(
                value,
                ['OFFSHORE', 'ONSHORE']
              );
            }

            if (field.name === 'level') {
              value = matchOption(value, levels);
            }

            resource[field.name] = value;
          });

          return resource;
        })
        .filter((row) => row.empId || row.employeeName);

      if (mappedRows.length === 0) {
        throw new Error(
          'No employee records found in the selected worksheet'
        );
      }

      setExcelRows(mappedRows);
      setFileName(file.name);
      setSheetName(selectedSheet);

      const invalidCount = mappedRows.filter(
        (row) => validateResource(row)
      ).length;

      setMsg({
        type: 'success',
        text:
          `${mappedRows.length} employee records extracted from "${selectedSheet}". ` +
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
    const error = validateResource(editData);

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
  // IMPORT INTO MYSQL
  // ========================================

  async function importResources() {
    if (!excelRows.length || uploading) return;

    if (editingRow !== null) {
      return fail(
        new Error('Save or cancel your current edit before importing')
      );
    }

    const invalid = excelRows.find(
      (row) => validateResource(row)
    );

    if (invalid) {
      return fail(
        new Error(
          `Excel row ${invalid._excelRow}: ${validateResource(invalid)}. Please edit or delete this row.`
        )
      );
    }

    const ids = excelRows.map((row) =>
      String(row.empId).trim().toLowerCase()
    );

    if (new Set(ids).size !== ids.length) {
      return fail(
        new Error(
          'Duplicate Employee IDs found. Please edit or delete duplicate rows.'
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
          ...resource
        } = row;

        setProgress(
          `Importing ${i + 1} of ${excelRows.length}`
        );

        try {
          await addResource(clean(resource));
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
          text: `${successCount} resources imported successfully`,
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
    (row) => validateResource(row)
  ).length;

  const validCount = excelRows.length - invalidCount;

  // ========================================
  // UI
  // ========================================

  return (
    <>
      <h2>Add Resource</h2>

      <Message msg={msg} />

      {/* MANUAL RESOURCE ENTRY */}

      <form onSubmit={submit}>
        {fields.map((field) => (
          <Field
            key={field.name}
            field={field}
            form={form}
            setForm={setForm}
          />
        ))}

        <button type="submit">
          Add
        </button>
      </form>

      {/* EXCEL IMPORT */}

      <h2 style={{ marginTop: '30px' }}>
        Import Resources from Excel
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
          onChange={(e) => handleFile(e.target.files[0])}
        />
      </div>

      {/* EXCEL PREVIEW */}

      {excelRows.length > 0 && (
        <>
          <h3>Excel Preview: {fileName}</h3>

          <p>
            Worksheet: <strong>{sheetName}</strong>
          </p>

          <p>
            Total: <strong>{excelRows.length}</strong>
            {' | '}
            Valid: <strong style={{ color: 'green' }}>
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
                minWidth: '1200px',
              }}
            >
              <thead>
                <tr>
                  <th style={headerStyle}>Excel Row</th>

                  {fields.map((field) => (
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
                  const error = validateResource(row);
                  const isEditing = editingRow === index;

                  return (
                    <tr key={`${row._excelRow}-${index}`}>
                      <td style={cellStyle}>
                        {row._excelRow}
                      </td>

                      {fields.map((field) => {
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
                              field.name === 'employmentType' ||
                              field.name === 'shore' ? (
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
                                  <option value="">Select</option>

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
                                <span style={{ color: '#dc2626' }}>
                                  Missing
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
                              style={{
                                marginLeft: '6px',
                              }}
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
            onClick={importResources}
            disabled={
              uploading ||
              invalidCount > 0 ||
              editingRow !== null
            }
          >
            {uploading
              ? 'Importing...'
              : `Import ${excelRows.length} Resources`}
          </button>

          <button
            type="button"
            onClick={clearExcel}
            disabled={uploading}
            style={{
              marginLeft: '10px',
            }}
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

      {/* EXISTING RESOURCES */}

      <h2 style={{ marginTop: '30px' }}>
        Available Resources
      </h2>

      <Table columns={withAging(fields)} rows={rows.map(addAging)} />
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