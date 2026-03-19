// ── State ──
let workbook = null;
let sheetData = [];
let headers = [];
let qualifiedRows = [];
let disqualifiedRows = [];

// ── DOM Elements ──
const dropZone = document.getElementById('dropZone');
const fileInput = document.getElementById('fileInput');
const fileInfo = document.getElementById('fileInfo');
const fileName = document.getElementById('fileName');
const rowCount = document.getElementById('rowCount');
const removeFile = document.getElementById('removeFile');

const stepUpload = document.getElementById('step-upload');
const stepMap = document.getElementById('step-map');
const stepResults = document.getElementById('step-results');

const colExercicios = document.getElementById('colExercicios');
const colRoleplay = document.getElementById('colRoleplay');
const colNome = document.getElementById('colNome');
const positiveWords = document.getElementById('positiveWords');
const btnFilter = document.getElementById('btnFilter');

const qualifiedCount = document.getElementById('qualifiedCount');
const disqualifiedCount = document.getElementById('disqualifiedCount');
const totalCount = document.getElementById('totalCount');

const btnDownloadQualified = document.getElementById('btnDownloadQualified');
const btnDownloadExcluded = document.getElementById('btnDownloadExcluded');
const btnReset = document.getElementById('btnReset');

const tabs = document.querySelectorAll('.tab');
const resultsHead = document.getElementById('resultsHead');
const resultsBody = document.getElementById('resultsBody');

// ── File Upload ──
dropZone.addEventListener('click', () => fileInput.click());

dropZone.addEventListener('dragover', (e) => {
    e.preventDefault();
    dropZone.classList.add('drag-over');
});

dropZone.addEventListener('dragleave', () => {
    dropZone.classList.remove('drag-over');
});

dropZone.addEventListener('drop', (e) => {
    e.preventDefault();
    dropZone.classList.remove('drag-over');
    if (e.dataTransfer.files.length) {
        handleFile(e.dataTransfer.files[0]);
    }
});

fileInput.addEventListener('change', (e) => {
    if (e.target.files.length) {
        handleFile(e.target.files[0]);
    }
});

removeFile.addEventListener('click', resetAll);

function handleFile(file) {
    const reader = new FileReader();
    reader.onload = (e) => {
        try {
            workbook = XLSX.read(e.target.result, { type: 'array' });
            const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
            sheetData = XLSX.utils.sheet_to_json(firstSheet, { defval: '' });

            if (sheetData.length === 0) {
                alert('O ficheiro está vazio ou não tem dados válidos.');
                return;
            }

            headers = Object.keys(sheetData[0]);

            // Show file info
            fileName.textContent = file.name;
            rowCount.textContent = `${sheetData.length} candidaturas`;
            fileInfo.classList.remove('hidden');
            dropZone.classList.add('hidden');

            // Populate column selects
            populateSelects();

            // Show step 2
            stepMap.classList.remove('hidden');
            stepMap.scrollIntoView({ behavior: 'smooth' });
        } catch (err) {
            alert('Erro a ler o ficheiro. Verifica que é um Excel válido.');
            console.error(err);
        }
    };
    reader.readAsArrayBuffer(file);
}

function populateSelects() {
    [colExercicios, colRoleplay].forEach(sel => {
        sel.innerHTML = '<option value="">-- Seleciona --</option>';
        headers.forEach((h, i) => {
            const opt = document.createElement('option');
            opt.value = i;
            opt.textContent = truncate(h, 80);
            sel.appendChild(opt);
        });
    });

    // Nome select (with "none" option)
    colNome.innerHTML = '<option value="">-- Nenhuma --</option>';
    headers.forEach((h, i) => {
        const opt = document.createElement('option');
        opt.value = i;
        opt.textContent = truncate(h, 80);
        colNome.appendChild(opt);
    });

    // Auto-detect columns
    autoDetectColumns();
}

function autoDetectColumns() {
    headers.forEach((h, i) => {
        const lower = h.toLowerCase();
        if (lower.includes('exercício') || lower.includes('exercicio') || lower.includes('exercícios') || lower.includes('exercicios')) {
            colExercicios.value = i;
        }
        if (lower.includes('roleplay') || lower.includes('simulação') || lower.includes('simulacao') || lower.includes('reunião comercial')) {
            colRoleplay.value = i;
        }
        if (lower.includes('nome') && !lower.includes('sobrenome') && colNome.value === '') {
            colNome.value = i;
        }
    });
}

// ── Filtering ──
btnFilter.addEventListener('click', () => {
    const exerciciosIdx = colExercicios.value;
    const roleplayIdx = colRoleplay.value;

    if (exerciciosIdx === '' || roleplayIdx === '') {
        alert('Seleciona as duas colunas de qualificação.');
        return;
    }

    if (exerciciosIdx === roleplayIdx) {
        alert('As duas colunas não podem ser iguais.');
        return;
    }

    const positiveList = positiveWords.value
        .split(',')
        .map(w => w.trim().toLowerCase())
        .filter(w => w.length > 0);

    const exerciciosHeader = headers[parseInt(exerciciosIdx)];
    const roleplayHeader = headers[parseInt(roleplayIdx)];

    qualifiedRows = [];
    disqualifiedRows = [];

    sheetData.forEach(row => {
        const rawEx = row[exerciciosHeader];
        const rawRp = row[roleplayHeader];

        // Handle Excel booleans (true/false) and string values
        const answerEx = (typeof rawEx === 'boolean') ? String(rawEx).toLowerCase() : String(rawEx || '').trim().toLowerCase();
        const answerRp = (typeof rawRp === 'boolean') ? String(rawRp).toLowerCase() : String(rawRp || '').trim().toLowerCase();

        const passEx = positiveList.some(w => answerEx === w || answerEx.startsWith(w));
        const passRp = positiveList.some(w => answerRp === w || answerRp.startsWith(w));

        if (passEx && passRp) {
            qualifiedRows.push(row);
        } else {
            const reasons = [];
            if (!passEx) reasons.push('Não aceita exercícios');
            if (!passRp) reasons.push('Não aceita roleplay');
            disqualifiedRows.push({ ...row, 'Motivo de Exclusão': reasons.join(' + ') });
        }
    });

    // Update counts
    qualifiedCount.textContent = qualifiedRows.length;
    disqualifiedCount.textContent = disqualifiedRows.length;
    totalCount.textContent = sheetData.length;

    // Show results
    stepResults.classList.remove('hidden');
    showTable('qualified');
    stepResults.scrollIntoView({ behavior: 'smooth' });
});

// ── Results Table ──
function showTable(type) {
    const rows = type === 'qualified' ? qualifiedRows : disqualifiedRows;
    const cols = type === 'qualified' ? headers : [...headers, 'Motivo de Exclusão'];

    // Update active tab
    tabs.forEach(t => t.classList.toggle('active', t.dataset.tab === type));

    // Header
    resultsHead.innerHTML = '<tr>' + cols.map(c => `<th>${truncate(c, 40)}</th>`).join('') + '</tr>';

    // Body (limit to 100 rows for performance)
    const displayRows = rows.slice(0, 100);
    resultsBody.innerHTML = displayRows.map(row =>
        '<tr>' + cols.map(c => {
            const val = row[c] || '';
            const isReason = c === 'Motivo de Exclusão';
            return `<td${isReason ? ' class="reason-cell"' : ''}>${truncate(String(val), 60)}</td>`;
        }).join('') + '</tr>'
    ).join('');

    if (rows.length > 100) {
        resultsBody.innerHTML += `<tr><td colspan="${cols.length}" class="more-rows">... e mais ${rows.length - 100} linhas (descarrega o Excel para ver tudo)</td></tr>`;
    }

    if (rows.length === 0) {
        resultsBody.innerHTML = `<tr><td colspan="${cols.length}" class="empty-row">Nenhuma candidatura nesta categoria</td></tr>`;
    }
}

tabs.forEach(tab => {
    tab.addEventListener('click', () => showTable(tab.dataset.tab));
});

// ── Downloads ──
btnDownloadQualified.addEventListener('click', () => {
    downloadExcel(qualifiedRows, headers, 'qualificados.xlsx');
});

btnDownloadExcluded.addEventListener('click', () => {
    downloadExcel(disqualifiedRows, [...headers, 'Motivo de Exclusão'], 'excluidos.xlsx');
});

function downloadExcel(rows, cols, filename) {
    if (rows.length === 0) {
        alert('Não há dados para descarregar.');
        return;
    }

    const data = rows.map(row => {
        const obj = {};
        cols.forEach(c => { obj[c] = row[c] || ''; });
        return obj;
    });

    const ws = XLSX.utils.json_to_sheet(data, { header: cols });

    // Auto-width columns
    const colWidths = cols.map(c => {
        const maxLen = Math.max(c.length, ...rows.map(r => String(r[c] || '').length));
        return { wch: Math.min(maxLen + 2, 50) };
    });
    ws['!cols'] = colWidths;

    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Resultados');
    XLSX.writeFile(wb, filename);
}

// ── Reset ──
btnReset.addEventListener('click', resetAll);

function resetAll() {
    workbook = null;
    sheetData = [];
    headers = [];
    qualifiedRows = [];
    disqualifiedRows = [];

    fileInput.value = '';
    fileInfo.classList.add('hidden');
    dropZone.classList.remove('hidden');
    stepMap.classList.add('hidden');
    stepResults.classList.add('hidden');

    window.scrollTo({ top: 0, behavior: 'smooth' });
}

// ── Helpers ──
function truncate(str, max) {
    return str.length > max ? str.slice(0, max) + '…' : str;
}
