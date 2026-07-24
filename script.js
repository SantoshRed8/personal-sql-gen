/**
 * Excel → SQL Converter — script.js
 * ──────────────────────────────────
 * Pure frontend. Uses SheetJS (xlsx) to parse Excel files.
 * Converts rows to INSERT INTO certificates (...) VALUES (...) SQL.
 *
 * Supports TWO certificate types, each with its own Excel header
 * layout and its own SQL column mapping:
 *
 *  1. Course / Internship
 *     Excel headers: Name, Domain, StartDate, EndDate, Duration,
 *                    certificateId, Type, issueDate, studentId, mail
 *     SQL columns:   certificateId, studentName, studentId, title,
 *                    certificateCategory, achievement, duration,
 *                    startDate, completionDate, issueDate
 *     Notes: "Type" (Course/Internship) -> certificateCategory.
 *            "achievement" has no Excel source column -- it is fixed
 *            to 'Completion' for every row.
 *
 *  2. Hackathon
 *     Excel headers: student_name, certificate_id, certificate_type,
 *                    event_date, event_name, issue_date, mail
 *     SQL columns:   certificateId, studentName, title,
 *                    certificateCategory, achievement, eventDate, issueDate
 *     Notes: "certificate_type" (e.g. FIRST/SECOND) -> achievement.
 *            "certificateCategory" has no Excel source column -- it is
 *            fixed to 'Hackathon' for every row.
 *
 * "mail" is intentionally excluded from SQL output in both modes.
 */

/* -- Mode Configs ------------------------------------------------ */

const MODE_CONFIGS = {
  course: {
    label: 'Course / Internship',

    requiredHeaders: [
      'Name', 'Domain', 'StartDate', 'EndDate', 'Duration',
      'certificateId', 'Type', 'issueDate', 'studentId', 'mail',
    ],

    excelToSql: {
      'Name':          'studentName',
      'Domain':        'title',
      'StartDate':     'startDate',
      'EndDate':       'completionDate',
      'Duration':      'duration',
      'certificateId': 'certificateId',
      'Type':          'certificateCategory',
      'issueDate':     'issueDate',
      'studentId':     'studentId',
    },

    dateColumns: ['StartDate', 'EndDate', 'issueDate'],

    fixedValues: { achievement: 'Completion' },

    sqlColumns: [
      'certificateId', 'studentName', 'studentId', 'title',
      'certificateCategory', 'achievement', 'duration',
      'startDate', 'completionDate', 'issueDate',
    ],
  },

  hackathon: {
    label: 'Hackathon',

    requiredHeaders: [
      'student_name', 'certificate_id', 'certificate_type',
      'event_date', 'event_name', 'issue_date', 'mail',
    ],

    excelToSql: {
      'student_name':     'studentName',
      'certificate_id':   'certificateId',
      'certificate_type': 'achievement',
      'event_date':       'eventDate',
      'event_name':       'title',
      'issue_date':       'issueDate',
    },

    dateColumns: ['issue_date'],

    fixedValues: { certificateCategory: 'Hackathon' },

    sqlColumns: [
      'certificateId', 'studentName', 'title',
      'certificateCategory', 'achievement', 'eventDate', 'issueDate',
    ],
  },
};

const TABLE_NAME = 'certificates';

/* -- App State ---------------------------------------------------- */
let currentMode  = null;
let rows         = [];
let generatedSQL = '';

/* -- Element refs --------------------------------------------------*/
const modeSection     = document.getElementById('modeSection');
const modeCourseBtn    = document.getElementById('modeCourseBtn');
const modeHackathonBtn = document.getElementById('modeHackathonBtn');
const modeActiveLabel  = document.getElementById('modeActiveLabel');
const changeModeBtn    = document.getElementById('changeModeBtn');

const dropZone      = document.getElementById('dropZone');
const fileInput     = document.getElementById('fileInput');
const browseBtn     = document.getElementById('browseBtn');
const uploadStatus  = document.getElementById('uploadStatus');
const uploadSection = document.getElementById('uploadSection');
const tableSection  = document.getElementById('tableSection');
const actionsSection= document.getElementById('actionsSection');
const sqlSection    = document.getElementById('sqlSection');
const tableHead     = document.getElementById('tableHead');
const tableBody     = document.getElementById('tableBody');
const totalCount    = document.getElementById('totalCount');
const selectedCount = document.getElementById('selectedCount');
const selectAllBtn  = document.getElementById('selectAllBtn');
const deselectAllBtn= document.getElementById('deselectAllBtn');
const genSelectedBtn= document.getElementById('genSelectedBtn');
const genAllBtn     = document.getElementById('genAllBtn');
const sqlPreview    = document.getElementById('sqlPreview');
const sqlStats      = document.getElementById('sqlStats');
const downloadBtn   = document.getElementById('downloadBtn');
const copyBtn       = document.getElementById('copyBtn');

/* -- Mode Selection ------------------------------------------------ */

modeCourseBtn.addEventListener('click', () => selectMode('course'));
modeHackathonBtn.addEventListener('click', () => selectMode('hackathon'));
changeModeBtn.addEventListener('click', resetToModeSelection);

function selectMode(mode) {
  currentMode = mode;

  modeCourseBtn.classList.toggle('mode-selected', mode === 'course');
  modeHackathonBtn.classList.toggle('mode-selected', mode === 'hackathon');

  modeActiveLabel.textContent = MODE_CONFIGS[mode].label;

  uploadSection.classList.remove('hidden');
  tableSection.classList.add('hidden');
  actionsSection.classList.add('hidden');
  sqlSection.classList.add('hidden');

  rows = [];
  generatedSQL = '';
  fileInput.value = '';
  setStatus('', '');

  uploadSection.scrollIntoView({ behavior: 'smooth', block: 'start' });
}

function resetToModeSelection() {
  currentMode = null;
  rows = [];
  generatedSQL = '';
  fileInput.value = '';
  setStatus('', '');

  modeCourseBtn.classList.remove('mode-selected');
  modeHackathonBtn.classList.remove('mode-selected');

  uploadSection.classList.add('hidden');
  tableSection.classList.add('hidden');
  actionsSection.classList.add('hidden');
  sqlSection.classList.add('hidden');

  modeSection.scrollIntoView({ behavior: 'smooth', block: 'start' });
}

function getConfig() {
  return MODE_CONFIGS[currentMode];
}

/* -- Drag & Drop ----------------------------------------------------- */

['dragenter', 'dragover', 'dragleave', 'drop'].forEach(evt => {
  dropZone.addEventListener(evt, e => { e.preventDefault(); e.stopPropagation(); });
  document.body.addEventListener(evt, e => { e.preventDefault(); });
});

dropZone.addEventListener('dragenter', () => dropZone.classList.add('drag-over'));
dropZone.addEventListener('dragover',  () => dropZone.classList.add('drag-over'));
dropZone.addEventListener('dragleave', () => dropZone.classList.remove('drag-over'));

dropZone.addEventListener('drop', e => {
  dropZone.classList.remove('drag-over');
  const file = e.dataTransfer.files[0];
  if (file) handleFile(file);
});

dropZone.addEventListener('click', () => fileInput.click());
browseBtn.addEventListener('click', e => { e.stopPropagation(); fileInput.click(); });

fileInput.addEventListener('change', () => {
  if (fileInput.files[0]) handleFile(fileInput.files[0]);
});

/* -- File Handling ---------------------------------------------------- */

function handleFile(file) {
  if (!currentMode) {
    setStatus('Please select Course/Internship or Hackathon first.', 'error');
    return;
  }

  if (!file.name.match(/\.(xlsx|xls)$/i)) {
    setStatus('Only .xlsx and .xls files are accepted.', 'error');
    return;
  }

  setStatus('Reading file...', '');

  const reader = new FileReader();
  reader.onload = e => {
    try {
      const data     = new Uint8Array(e.target.result);
      const workbook = XLSX.read(data, { type: 'array', cellDates: false });

      const sheetName = workbook.SheetNames[0];
      const sheet     = workbook.Sheets[sheetName];

      const rawRows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });

      if (rawRows.length < 2) {
        setStatus('The file appears to be empty or contains only headers.', 'error');
        return;
      }

      const fileHeaders = rawRows[0].map(h => String(h).trim());
      const headersValid = validateHeaders(fileHeaders);

      if (!headersValid.ok) {
        setStatus(`Header mismatch. ${headersValid.message}`, 'error');
        return;
      }

      rows = parseRows(rawRows);

      if (rows.length === 0) {
        setStatus('No data rows found after skipping empty rows.', 'error');
        return;
      }

      setStatus(`"${file.name}" loaded -- ${rows.length} row${rows.length !== 1 ? 's' : ''} found.`, 'success');
      renderTable(rows);
      showSections();

    } catch (err) {
      setStatus(`Error reading file: ${err.message}`, 'error');
      console.error(err);
    }
  };

  reader.onerror = () => setStatus('Failed to read the file.', 'error');
  reader.readAsArrayBuffer(file);
}

/* -- Validation --------------------------------------------------------- */

function validateHeaders(fileHeaders) {
  const requiredHeaders = getConfig().requiredHeaders;

  if (fileHeaders.length < requiredHeaders.length) {
    return {
      ok: false,
      message: `Expected ${requiredHeaders.length} columns but found ${fileHeaders.length}. Expected headers: ${requiredHeaders.join(', ')}`,
    };
  }

  for (let i = 0; i < requiredHeaders.length; i++) {
    if (fileHeaders[i] !== requiredHeaders[i]) {
      return {
        ok: false,
        message: `Column ${i + 1} should be "${requiredHeaders[i]}" but got "${fileHeaders[i]}".`,
      };
    }
  }

  return { ok: true, message: '' };
}

/* -- Row Parsing ---------------------------------------------------------- */

function parseRows(rawRows) {
  const config = getConfig();
  const { requiredHeaders, excelToSql, dateColumns, fixedValues } = config;

  const dataRows = rawRows.slice(1);
  const result   = [];

  dataRows.forEach((raw, idx) => {
    if (raw.every(cell => String(cell).trim() === '')) return;

    const obj = {};

    requiredHeaders.forEach((excelCol, i) => {
      const cell   = raw[i];
      const sqlCol = excelToSql[excelCol];

      let value;
      if (typeof cell === 'number' && dateColumns.includes(excelCol) && isExcelDate(cell)) {
        value = excelDateToISO(cell);
      } else {
        value = String(cell ?? '').trim();
      }

      if (dateColumns.includes(excelCol) && value) {
        value = normaliseDate(value);
      }

      if (sqlCol) obj[sqlCol] = value;
    });

    Object.entries(fixedValues || {}).forEach(([sqlCol, val]) => {
      obj[sqlCol] = val;
    });

    obj._rowIndex = idx + 2;
    result.push(obj);
  });

  return result;
}

function normaliseDate(value) {
  if (!value) return value;

  if (/^\d{4}-\d{2}-\d{2}$/.test(value)) return value;

  const MONTHS = {
    january:1, february:2, march:3, april:4, may:5, june:6,
    july:7, august:8, september:9, october:10, november:11, december:12,
    jan:1, feb:2, mar:3, apr:4, jun:6, jul:7, aug:8,
    sep:9, oct:10, nov:11, dec:12,
  };

  const namedMatch = value.match(/^(\d{1,2})[-/\s]([A-Za-z]+)[-/\s](\d{4})$/);
  if (namedMatch) {
    const dd   = String(namedMatch[1]).padStart(2, '0');
    const mon  = MONTHS[namedMatch[2].toLowerCase()];
    const yyyy = namedMatch[3];
    if (mon) return `${yyyy}-${String(mon).padStart(2,'0')}-${dd}`;
  }

  const numericMatch = value.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})$/);
  if (numericMatch) {
    const dd   = String(numericMatch[1]).padStart(2, '0');
    const mm   = String(numericMatch[2]).padStart(2, '0');
    const yyyy = numericMatch[3];
    return `${yyyy}-${mm}-${dd}`;
  }

  return value;
}

function isExcelDate(value) {
  return Number.isInteger(value) && value > 1 && value < 100000;
}

function excelDateToISO(serial) {
  const adjustedSerial = serial > 59 ? serial - 1 : serial;
  const epoch    = new Date(1899, 11, 30);
  const msPerDay = 86400000;
  const date     = new Date(epoch.getTime() + adjustedSerial * msPerDay);

  const yyyy = date.getFullYear();
  const mm   = String(date.getMonth() + 1).padStart(2, '0');
  const dd   = String(date.getDate()).padStart(2, '0');
  return `${yyyy}-${mm}-${dd}`;
}

/* -- Table Rendering ---------------------------------------------------- */

function renderTable(data) {
  const { requiredHeaders, excelToSql } = getConfig();

  const trHead = document.createElement('tr');

  const thCheck = document.createElement('th');
  const masterCheck = document.createElement('input');
  masterCheck.type = 'checkbox';
  masterCheck.className = 'row-check';
  masterCheck.id = 'masterCheck';
  masterCheck.title = 'Toggle all';
  masterCheck.addEventListener('change', () => {
    const checked = masterCheck.checked;
    document.querySelectorAll('.row-check[data-row]').forEach(cb => {
      cb.checked = checked;
      cb.closest('tr').classList.toggle('row-selected', checked);
    });
    updateCounts();
  });
  thCheck.appendChild(masterCheck);
  trHead.appendChild(thCheck);

  requiredHeaders.forEach(h => {
    const th = document.createElement('th');
    th.textContent = h;
    trHead.appendChild(th);
  });

  tableHead.innerHTML = '';
  tableHead.appendChild(trHead);

  tableBody.innerHTML = '';

  data.forEach((row, i) => {
    const tr = document.createElement('tr');

    const tdCheck = document.createElement('td');
    const cb = document.createElement('input');
    cb.type = 'checkbox';
    cb.className = 'row-check';
    cb.dataset.row = i;
    cb.checked = true;
    tr.classList.add('row-selected');
    cb.addEventListener('change', () => {
      tr.classList.toggle('row-selected', cb.checked);
      syncMasterCheckbox();
      updateCounts();
    });
    tdCheck.appendChild(cb);
    tr.appendChild(tdCheck);

    requiredHeaders.forEach(excelCol => {
      const td = document.createElement('td');
      const sqlCol = excelToSql[excelCol] || excelCol;
      td.textContent = row[sqlCol] ?? row[excelCol] ?? '';
      tr.appendChild(td);
    });

    tableBody.appendChild(tr);
  });

  updateCounts();
}

function syncMasterCheckbox() {
  const all     = document.querySelectorAll('.row-check[data-row]');
  const checked = document.querySelectorAll('.row-check[data-row]:checked');
  const master  = document.getElementById('masterCheck');
  if (!master) return;

  if (checked.length === 0) {
    master.checked = false;
    master.indeterminate = false;
  } else if (checked.length === all.length) {
    master.checked = true;
    master.indeterminate = false;
  } else {
    master.checked = false;
    master.indeterminate = true;
  }
}

function updateCounts() {
  const total    = rows.length;
  const selected = document.querySelectorAll('.row-check[data-row]:checked').length;
  totalCount.textContent    = `Total Rows: ${total}`;
  selectedCount.textContent = `Selected Rows: ${selected}`;
}

/* -- Select / Deselect All ------------------------------------------------ */

selectAllBtn.addEventListener('click', () => {
  document.querySelectorAll('.row-check[data-row]').forEach(cb => {
    cb.checked = true;
    cb.closest('tr').classList.add('row-selected');
  });
  const master = document.getElementById('masterCheck');
  if (master) { master.checked = true; master.indeterminate = false; }
  updateCounts();
});

deselectAllBtn.addEventListener('click', () => {
  document.querySelectorAll('.row-check[data-row]').forEach(cb => {
    cb.checked = false;
    cb.closest('tr').classList.remove('row-selected');
  });
  const master = document.getElementById('masterCheck');
  if (master) { master.checked = false; master.indeterminate = false; }
  updateCounts();
});

/* -- SQL Generation --------------------------------------------------------- */

genAllBtn.addEventListener('click', () => {
  if (rows.length === 0) return;
  generatedSQL = buildSQL(rows);
  displaySQL(generatedSQL, rows.length, 'all');
});

genSelectedBtn.addEventListener('click', () => {
  const selected = getSelectedRows();
  if (selected.length === 0) {
    flashStatus('No rows selected -- please check at least one row.');
    return;
  }
  generatedSQL = buildSQL(selected);
  displaySQL(generatedSQL, selected.length, 'selected');
});

function getSelectedRows() {
  const checked = document.querySelectorAll('.row-check[data-row]:checked');
  return Array.from(checked).map(cb => rows[parseInt(cb.dataset.row, 10)]);
}

function buildSQL(data) {
  const { sqlColumns } = getConfig();
  return data.map(row => rowToInsert(row, sqlColumns)).join('\n\n');
}

function rowToInsert(row, sqlColumns) {
  const cols = sqlColumns.join(',\n    ');
  const vals = sqlColumns
    .map(col => `'${escapeSQLValue(row[col])}'`)
    .join(',\n    ');

  return (
    `INSERT INTO ${TABLE_NAME}\n` +
    `(\n    ${cols}\n)\n` +
    `VALUES\n` +
    `(\n    ${vals}\n` +
    `);`
  );
}

function escapeSQLValue(value) {
  return String(value ?? '').replace(/'/g, "''");
}

/* -- SQL Display ----------------------------------------------------------- */

function displaySQL(sql, count, scope) {
  sqlStats.textContent = `${count} INSERT statement${count !== 1 ? 's' : ''} -- ${scope === 'all' ? 'all rows' : 'selected rows'}`;

  sqlPreview.innerHTML = highlightSQL(sql);

  sqlSection.classList.remove('hidden');
  setTimeout(() => sqlSection.scrollIntoView({ behavior: 'smooth', block: 'start' }), 80);
}

function highlightSQL(sql) {
  let html = sql
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');

  html = html.replace(/\b(INSERT INTO|VALUES|INTO)\b/g,
    '<span class="sql-kw">$1</span>');

  html = html.replace(new RegExp(`\\b${TABLE_NAME}\\b`, 'g'),
    `<span class="sql-tbl">${TABLE_NAME}</span>`);

  html = html.replace(/'([^']*)'/g,
    `<span class="sql-val">'$1'</span>`);

  html = html.replace(/([();,])/g,
    '<span class="sql-punc">$1</span>');

  return html;
}

/* -- Download ------------------------------------------------------------ */

downloadBtn.addEventListener('click', () => {
  if (!generatedSQL) return;

  const filename = currentMode === 'hackathon'
    ? 'certificates_hackathon.sql'
    : 'certificates_course_internship.sql';

  const blob = new Blob([generatedSQL], { type: 'text/plain;charset=utf-8' });
  const url  = URL.createObjectURL(blob);
  const a    = document.createElement('a');
  a.href     = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
});

/* -- Copy ------------------------------------------------------------------ */

copyBtn.addEventListener('click', async () => {
  if (!generatedSQL) return;

  try {
    await navigator.clipboard.writeText(generatedSQL);
    const original = copyBtn.innerHTML;
    copyBtn.innerHTML = `<svg width="14" height="14" viewBox="0 0 14 14" fill="none"><path d="M2 7l4 4 6-6" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round"/></svg> Copied!`;
    copyBtn.style.color = 'var(--green)';
    setTimeout(() => {
      copyBtn.innerHTML = original;
      copyBtn.style.color = '';
    }, 2000);
  } catch {
    const range = document.createRange();
    range.selectNodeContents(sqlPreview);
    const sel = window.getSelection();
    sel.removeAllRanges();
    sel.addRange(range);
    copyBtn.textContent = 'Selected!';
    setTimeout(() => { copyBtn.textContent = 'Copy'; sel.removeAllRanges(); }, 2000);
  }
});

/* -- UI Helpers -------------------------------------------------------------- */

function setStatus(msg, type) {
  uploadStatus.textContent = msg;
  uploadStatus.className   = 'upload-status ' + type;
}

function flashStatus(msg) {
  const prev = uploadStatus.textContent;
  const prevClass = uploadStatus.className;
  uploadStatus.textContent = msg;
  uploadStatus.className = 'upload-status error';
  setTimeout(() => {
    uploadStatus.textContent = prev;
    uploadStatus.className = prevClass;
  }, 2800);
}

function showSections() {
  tableSection.classList.remove('hidden');
  actionsSection.classList.remove('hidden');
  sqlSection.classList.add('hidden');
  generatedSQL = '';
}
