import ExcelJS from 'exceljs';
import { getResources, getTransactions } from '../services/api';
import { addAging } from './aging';

const resourceColumns = [
  ['empId', 'Emp ID'], ['employeeName', 'Employee Name'],
  ['employmentType', 'Employment Type'], ['shore', 'Shore'],
  ['location', 'Location'], ['assignmentDate', 'Assignment Date'],
  ['level', 'Level'], ['role', 'Role'], ['status', 'Status'],
  ['aging', 'Aging (Days)'],
];

const transactionColumns = [
  ['empId', 'Emp ID'], ['employeeName', 'Employee Name'], ['skill', 'Skill'],
  ['assignPm', 'Assign PM'], ['assignDate', 'Assign Date'],
  ['interviewDate', 'Interview Date'], ['interviewStatus', 'Interview Status'],
  ['interviewFeedback', 'Feedback'],
  ['projectAssignmentDate', 'Project Allocation Date'],
  ['projectAssignStatus', 'Project Assign Status'], ['comments', 'Comments'],
];

function addSheet(book, name, columns, rows) {
  const sheet = book.addWorksheet(name);
  const data = rows.map((row) => columns.map(([key]) => row[key] ?? ''));

  sheet.addTable({
    name: `${name}Table`,
    ref: 'A1',
    headerRow: true,
    style: { theme: 'TableStyleMedium7', showRowStripes: true },
    columns: columns.map(([, label]) => ({ name: label, filterButton: true })),
    // an Excel table needs at least one row
    rows: data.length ? data : [columns.map(() => '')],
  });

  sheet.columns.forEach((column) => { column.width = 24; });
}

export async function downloadReport() {
  const [available, transactions, assigned] = await Promise.all([
    getResources('AVAILABLE'),
    getTransactions(),
    getResources('ASSIGNED'),
  ]);

  const book = new ExcelJS.Workbook();
  addSheet(book, 'Resources', resourceColumns, available.map(addAging));
  addSheet(book, 'Transactions', transactionColumns, transactions);
  addSheet(book, 'Assigned', resourceColumns, assigned.map(addAging));

  const buffer = await book.xlsx.writeBuffer();
  const url = URL.createObjectURL(new Blob([buffer]));
  const link = document.createElement('a');
  link.href = url;
  link.download = `resource-report-${new Date().toLocaleDateString('en-CA')}.xlsx`;
  link.click();
  URL.revokeObjectURL(url);
}