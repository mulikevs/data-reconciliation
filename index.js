const fs = require('fs');
const XLSX = require('xlsx');
const parse = require('csv-parse/sync');

// Read and parse System1.xlsx
const wb1 = XLSX.readFile('System1.xlsx');
const ws1 = wb1.Sheets['BankingTransactions'];
const data1 = XLSX.utils.sheet_to_json(ws1);

// Read and parse System2.csv
const csvContent = fs.readFileSync('System2.csv', 'utf8');
const data2 = parse.parse(csvContent, { columns: true, skip_empty_lines: true });

// Group transactions by transactionId for both systems
const system1 = new Map();
for (let row of data1) {
  const id = row.transactionId.trim();
  if (!system1.has(id)) {
    system1.set(id, []);
  }
  system1.get(id).push(row);
}

const system2 = new Map();
for (let row of data2) {
  const id = row.transactionId.trim();
  if (!system2.has(id)) {
    system2.set(id, []);
  }
  system2.get(id).push(row);
}

// Get unique IDs
const ids1 = new Set(system1.keys());
const ids2 = new Set(system2.keys());
const allIds = new Set([...ids1, ...ids2]);

// Classify IDs
const matched = new Set();
const only1 = new Set();
const only2 = new Set();
for (let id of allIds) {
  if (ids1.has(id) && ids2.has(id)) {
    matched.add(id);
  } else if (ids1.has(id)) {
    only1.add(id);
  } else {
    only2.add(id);
  }
}

// Count matched with same/different status (using first occurrence for duplicates)
let sameStatus = 0;
let diffStatus = 0;
for (let id of matched) {
  const status1 = system1.get(id)[0].status.trim();
  const status2 = system2.get(id)[0].status.trim();
  if (status1 === status2) {
    sameStatus++;
  } else {
    diffStatus++;
  }
}

// Status distribution (unique IDs, using first status)
const statusCount1 = {};
for (let [id, rows] of system1) {
  const status = rows[0].status.trim();
  statusCount1[status] = (statusCount1[status] || 0) + 1;
}

const statusCount2 = {};
for (let [id, rows] of system2) {
  const status = rows[0].status.trim();
  statusCount2[status] = (statusCount2[status] || 0) + 1;
}

// Detect duplicates
const dup1 = [];
for (let [id, rows] of system1) {
  if (rows.length > 1) {
    dup1.push({ id, count: rows.length });
  }
}

const dup2 = [];
for (let [id, rows] of system2) {
  if (rows.length > 1) {
    dup2.push({ id, count: rows.length });
  }
}

// Prepare Summary sheet data (array of arrays)
let summaryData = [
  ['Reconciliation Summary'],
  [],
  ['Metric', 'Value'],
  ['Total rows in System1', data1.length],
  ['Unique transactionIds in System1', ids1.size],
  ['Duplicate transactionIds in System1', dup1.length],
  ['Total rows in System2', data2.length],
  ['Unique transactionIds in System2', ids2.size],
  ['Duplicate transactionIds in System2', dup2.length],
  ['Matched transactionIds', matched.size],
  ['Only in System1', only1.size],
  ['Only in System2', only2.size],
  ['Matched with same status', sameStatus],
  ['Matched with different status', diffStatus],
  [],
  ['Status Distribution in System1'],
  ['Status', 'Count'],
  ...Object.entries(statusCount1).map(([k, v]) => [k, v]),
  [],
  ['Status Distribution in System2'],
  ['Status', 'Count'],
  ...Object.entries(statusCount2).map(([k, v]) => [k, v]),
  [],
  ['Duplicates in System1'],
  ['transactionId', 'Count'],
  ...dup1.map(d => [d.id, d.count]),
  [],
  ['Duplicates in System2'],
  ['transactionId', 'Count'],
  ...dup2.map(d => [d.id, d.count])
];

const summaryWs = XLSX.utils.aoa_to_sheet(summaryData);

// Prepare Details sheet data
const detailsHeader = ['transactionId', 'System1 Status', 'System2 Status', 'Reconciliation Status', 'Duplicate in System1', 'Duplicate in System2'];
let detailsRows = [];
for (let id of allIds) {
  let status1 = '';
  let status2 = '';
  let recStatus = '';
  const isDup1 = system1.has(id) && system1.get(id).length > 1 ? 'Yes' : 'No';
  const isDup2 = system2.has(id) && system2.get(id).length > 1 ? 'Yes' : 'No';

  if (matched.has(id)) {
    status1 = system1.get(id)[0].status.trim();
    status2 = system2.get(id)[0].status.trim();
    recStatus = status1 === status2 ? 'Matched - Same Status' : 'Matched - Different Status';
  } else if (only1.has(id)) {
    status1 = system1.get(id)[0].status.trim();
    status2 = '';
    recStatus = 'Only in System1';
  } else {
    status1 = '';
    status2 = system2.get(id)[0].status.trim();
    recStatus = 'Only in System2';
  }

  detailsRows.push([id, status1, status2, recStatus, isDup1, isDup2]);
}

// Sort details rows by transactionId
detailsRows.sort((a, b) => a[0].localeCompare(b[0]));

const detailsData = [detailsHeader, ...detailsRows];
const detailsWs = XLSX.utils.aoa_to_sheet(detailsData);

// Create new workbook and append sheets
const newWb = XLSX.utils.book_new();
XLSX.utils.book_append_sheet(newWb, summaryWs, 'Summary');
XLSX.utils.book_append_sheet(newWb, detailsWs, 'Details');

// Generate timestamp for filename
const now = new Date();
const timestamp = now.getFullYear() +
  ('0' + (now.getMonth() + 1)).slice(-2) +
  ('0' + now.getDate()).slice(-2) + '_' +
  ('0' + now.getHours()).slice(-2) +
  ('0' + now.getMinutes()).slice(-2) +
  ('0' + now.getSeconds()).slice(-2);
XLSX.writeFile(newWb, `ReconciliationReport_${timestamp}.xlsx`);

console.log(`Reconciliation report generated: ReconciliationReport_${timestamp}.xlsx`);