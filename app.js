/**
 * Cell Exploder & Table Unroller
 * Clean, lightweight JS tool to explode delimiter-separated table cells for Excel.
 */

// DOM Elements
const rawInput = document.getElementById('raw-input');
const delimiterPreset = document.getElementById('delimiter-preset');
const customDelimiter = document.getElementById('custom-delimiter');
const columnSelect = document.getElementById('column-select');
const trimValuesCheckbox = document.getElementById('trim-values');
const ignoreEmptyCheckbox = document.getElementById('ignore-empty');
const hasHeaderCheckbox = document.getElementById('has-header');
const btnSample = document.getElementById('btn-sample');
const btnClear = document.getElementById('btn-clear');
const btnCopy = document.getElementById('btn-copy');
const toast = document.getElementById('toast');
const tableHeadRow = document.getElementById('table-head-row');
const tableBody = document.getElementById('table-body');
const statsBadge = document.getElementById('stats-badge');
const statOriginalRows = document.getElementById('stat-original-rows');
const statResultRows = document.getElementById('stat-result-rows');

// State
let parsedData = [];
let processedMatrix = [];

// Sample Data with edge cases (quotes, multiple columns)
const SAMPLE_DATA = `ID\tNama Produk\tKategori\tKeterangan
12; 23; 45\tLaptop "Gaming" Pro\tElektronik\tStok ada
101|102|103\tMouse & Keyboard "RGB"\tAksesoris\t"Penting: Fast sale!"
77; 88\tMonitor 4K 'Ultra'\tDisplay\t"Pilihan warna:\n- Black\n- Silver"`;

// Event Listeners
document.addEventListener('DOMContentLoaded', () => {
  // Preset delimiter handler
  delimiterPreset.addEventListener('change', () => {
    if (delimiterPreset.value === 'custom') {
      customDelimiter.classList.remove('hidden');
      customDelimiter.focus();
    } else {
      customDelimiter.classList.add('hidden');
    }
    processData();
  });

  customDelimiter.addEventListener('input', processData);
  rawInput.addEventListener('input', handleInputUpdate);
  columnSelect.addEventListener('change', processData);
  trimValuesCheckbox.addEventListener('change', processData);
  ignoreEmptyCheckbox.addEventListener('change', processData);
  hasHeaderCheckbox.addEventListener('change', handleInputUpdate);

  btnSample.addEventListener('click', () => {
    rawInput.value = SAMPLE_DATA;
    delimiterPreset.value = ';';
    customDelimiter.classList.add('hidden');
    handleInputUpdate();
  });

  btnClear.addEventListener('click', () => {
    rawInput.value = '';
    handleInputUpdate();
  });

  btnCopy.addEventListener('click', copyToClipboard);

  handleInputUpdate();
});

/**
 * Handle input textarea update (re-parse TSV structure & update column dropdown)
 */
function handleInputUpdate() {
  const text = rawInput.value;
  parsedData = parseTSV(text);

  updateColumnDropdown();
  processData();
}

/**
 * Robust TSV / Excel Clipboard Parser (RFC 4180 compliant for Tab-Separated Values)
 */
function parseTSV(text) {
  if (!text || !text.trim()) return [];

  const rows = [];
  let currentRow = [];
  let currentCell = '';
  let inQuotes = false;

  // Normalize CRLF to LF
  const str = text.replace(/\r\n/g, '\n').replace(/\r/g, '\n');

  for (let i = 0; i < str.length; i++) {
    const char = str[i];
    const nextChar = str[i + 1];

    if (inQuotes) {
      if (char === '"') {
        if (nextChar === '"') {
          // Escaped double quote inside quoted cell
          currentCell += '"';
          i++; // Skip next quote
        } else {
          // End of quoted cell
          inQuotes = false;
        }
      } else {
        currentCell += char;
      }
    } else {
      if (char === '"' && currentCell.length === 0) {
        // Start of quoted cell
        inQuotes = true;
      } else if (char === '\t') {
        // Column delimiter
        currentRow.push(currentCell);
        currentCell = '';
      } else if (char === '\n') {
        // Row delimiter
        currentRow.push(currentCell);
        rows.push(currentRow);
        currentRow = [];
        currentCell = '';
      } else {
        currentCell += char;
      }
    }
  }

  // Append remaining cell & row
  if (currentCell !== '' || currentRow.length > 0) {
    currentRow.push(currentCell);
    rows.push(currentRow);
  }

  // Remove trailing empty line if present
  if (rows.length > 0) {
    const lastRow = rows[rows.length - 1];
    if (lastRow.length === 1 && lastRow[0] === '') {
      rows.pop();
    }
  }

  return rows;
}

/**
 * Update the Column Select dropdown based on parsed headers / column counts
 */
function updateColumnDropdown() {
  const selectedValue = columnSelect.value;
  columnSelect.innerHTML = '';

  if (parsedData.length === 0) {
    const opt = document.createElement('option');
    opt.value = '0';
    opt.textContent = 'Kolom 1 (Default)';
    columnSelect.appendChild(opt);
    return;
  }

  const hasHeader = hasHeaderCheckbox.checked;
  const maxCols = Math.max(...parsedData.map(r => r.length));
  const headerRow = parsedData[0] || [];

  for (let i = 0; i < maxCols; i++) {
    const opt = document.createElement('option');
    opt.value = i.toString();

    let colName = `Kolom ${i + 1}`;
    if (hasHeader && headerRow[i] !== undefined && headerRow[i].trim() !== '') {
      colName += ` (${headerRow[i].trim()})`;
    }
    opt.textContent = colName;
    columnSelect.appendChild(opt);
  }

  // Preserve previously selected index if within range
  if (parseInt(selectedValue) < maxCols) {
    columnSelect.value = selectedValue;
  } else {
    columnSelect.value = '0';
  }
}

/**
 * Get current active delimiter string or regex
 */
function getDelimiter() {
  const preset = delimiterPreset.value;
  if (preset === 'custom') {
    return customDelimiter.value || ';';
  }
  if (preset === 'newline') {
    return /\r?\n/;
  }
  return preset;
}

/**
 * Main Processing Engine: Explode rows based on target column and delimiter
 */
function processData() {
  if (parsedData.length === 0) {
    processedMatrix = [];
    renderTable();
    return;
  }

  const targetColIndex = parseInt(columnSelect.value, 10) || 0;
  const delimiter = getDelimiter();
  const trimValues = trimValuesCheckbox.checked;
  const ignoreEmpty = ignoreEmptyCheckbox.checked;
  const hasHeader = hasHeaderCheckbox.checked;

  processedMatrix = [];

  let startIndex = 0;

  // Header row remains intact if checked
  if (hasHeader && parsedData.length > 0) {
    processedMatrix.push([...parsedData[0]]);
    startIndex = 1;
  }

  // Process data rows
  for (let r = startIndex; r < parsedData.length; r++) {
    const originalRow = parsedData[r];
    const targetCellVal = originalRow[targetColIndex] || '';

    // Split cell value
    let pieces = [];
    if (typeof delimiter === 'string' && delimiter !== '') {
      pieces = targetCellVal.split(delimiter);
    } else if (delimiter instanceof RegExp) {
      pieces = targetCellVal.split(delimiter);
    } else {
      pieces = [targetCellVal];
    }

    if (trimValues) {
      pieces = pieces.map(p => p.trim());
    }

    if (ignoreEmpty) {
      pieces = pieces.filter(p => p !== '');
    }

    // If pieces ended up empty (e.g. cell was empty and ignoreEmpty was true)
    if (pieces.length === 0) {
      const clonedRow = [...originalRow];
      clonedRow[targetColIndex] = '';
      processedMatrix.push(clonedRow);
    } else {
      for (const piece of pieces) {
        const clonedRow = [...originalRow];
        clonedRow[targetColIndex] = piece;
        processedMatrix.push(clonedRow);
      }
    }
  }

  renderTable();
}

/**
 * Render HTML Table preview & Stats
 */
function renderTable() {
  tableHeadRow.innerHTML = '';
  tableBody.innerHTML = '';

  if (processedMatrix.length === 0) {
    tableHeadRow.innerHTML = '<th>(Belum ada data)</th>';
    tableBody.innerHTML = '<tr><td class="empty-state">Silakan paste data di kolom input di atas.</td></tr>';
    statsBadge.classList.add('hidden');
    return;
  }

  const targetColIndex = parseInt(columnSelect.value, 10) || 0;
  const hasHeader = hasHeaderCheckbox.checked;
  const maxCols = Math.max(...processedMatrix.map(r => r.length));

  // Determine headers
  let headers = [];
  let dataRows = processedMatrix;

  if (hasHeader) {
    headers = processedMatrix[0];
    dataRows = processedMatrix.slice(1);
  } else {
    for (let i = 0; i < maxCols; i++) {
      headers.push(`Kolom ${i + 1}`);
    }
  }

  // Render Header
  headers.forEach((h, colIdx) => {
    const th = document.createElement('th');
    th.textContent = h;
    if (colIdx === targetColIndex) {
      th.style.backgroundColor = '#e6fffa';
      th.style.color = '#046c4e';
      th.title = 'Kolom yang di-split';
    }
    tableHeadRow.appendChild(th);
  });

  // Render Data Rows
  if (dataRows.length === 0) {
    const tr = document.createElement('tr');
    tr.innerHTML = `<td colspan="${maxCols}" class="empty-state">Hanya ada header, belum ada baris data.</td>`;
    tableBody.appendChild(tr);
  } else {
    dataRows.forEach(row => {
      const tr = document.createElement('tr');
      for (let c = 0; c < maxCols; c++) {
        const td = document.createElement('td');
        const val = row[c] !== undefined ? row[c] : '';
        td.textContent = val;
        if (c === targetColIndex) {
          td.classList.add('highlight-col');
        }
        tr.appendChild(td);
      }
      tableBody.appendChild(tr);
    });
  }

  // Update Stats
  const origCount = hasHeader ? Math.max(0, parsedData.length - 1) : parsedData.length;
  const resCount = dataRows.length;
  statOriginalRows.textContent = origCount;
  statResultRows.textContent = resCount;
  statsBadge.classList.remove('hidden');
}

/**
 * Convert Matrix to TSV string formatted strictly for Excel Clipboard
 */
function matrixToTSV(matrix) {
  return matrix.map(row => {
    return row.map(cell => {
      let val = (cell === null || cell === undefined) ? '' : String(cell);
      // If cell contains quotes, tabs, or newlines, enclose in quotes and escape internal quotes
      if (val.includes('"') || val.includes('\t') || val.includes('\n') || val.includes('\r')) {
        val = '"' + val.replace(/"/g, '""') + '"';
      }
      return val;
    }).join('\t');
  }).join('\r\n');
}

/**
 * Copy Processed Data to Clipboard in raw Excel TSV format (unformatted values)
 */
async function copyToClipboard() {
  if (processedMatrix.length === 0) {
    alert('Tidak ada data untuk di-copy.');
    return;
  }

  const tsvText = matrixToTSV(processedMatrix);

  try {
    if (navigator.clipboard && navigator.clipboard.writeText) {
      await navigator.clipboard.writeText(tsvText);
    } else {
      fallbackCopyText(tsvText);
    }
    showToast();
  } catch (err) {
    console.warn('Clipboard writeText error, trying fallback:', err);
    fallbackCopyText(tsvText);
    showToast();
  }
}

/**
 * Fallback copy using hidden textarea
 */
function fallbackCopyText(text) {
  const tempTextArea = document.createElement('textarea');
  tempTextArea.value = text;
  tempTextArea.style.position = 'fixed';
  tempTextArea.style.left = '-9999px';
  document.body.appendChild(tempTextArea);
  tempTextArea.select();
  document.execCommand('copy');
  document.body.removeChild(tempTextArea);
}

/**
 * Show temporary success toast
 */
function showToast() {
  toast.classList.remove('hidden');
  setTimeout(() => {
    toast.classList.add('hidden');
  }, 3500);
}
