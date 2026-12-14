/**
 * DIAGRAMET VEKTORIALE - LANDIS+GYR
 * Versioni me boshte x=0, y=0 të theksuara, vija të holla çdo 20°,
 * dhe highlight me prapavijë të tejdukshme për vlerat e tensioneve dhe rrymave.
 */

// 1. STRUKTURA DHE KONFIGURIMI I FORMATIT EXCEL
const FORMAT_CONFIGS = {
    'ME_LN': {
        SERIAL: 1, STATION: 2, TIME: 3,
        I1: 5, I2: 6, I3: 7, I_LN: 8,
        U1: 9, U2: 10, U3: 11,
        ANG_I1: 12, ANG_I2: 13, ANG_I3: 14,
        ANG_U2: 15, ANG_U3: 16,
        anglesRelativeToU1: true
    },
    'PA_LN': {
        SERIAL: 1, STATION: 2, TIME: 3,
        I1: 5, I2: 6, I3: 7,
        U1: 8, U2: 9, U3: 10,
        ANG_I1: 11, ANG_I2: 12, ANG_I3: 13,
        ANG_U2: 14, ANG_U3: 15,
        anglesRelativeToU1: false
    }
};

// GJENDJA GLOBALE E APLIKACIONIT
let rawExcelData = [];
let parsedRows = [];
let filteredIndices = [];
let currentFilterPointer = 0;
let currentStatusFilter = 'all'; // 'all', 'error', 'warning', 'ok'
let selectedGrupi = 'ALL';
let selectedKonstanta = 'ALL';

// REFERENCAT E DOM
const canvas = document.getElementById('vectorCanvas');
const ctx = canvas.getContext('2d');

const topDistrikti = document.getElementById('topDistrikti');
const topNjehsori = document.getElementById('topNjehsori');
const topShifra = document.getElementById('topShifra');
const topKonsumatori = document.getElementById('topKonsumatori');
const topAdresa = document.getElementById('topAdresa');
const topEmriTS = document.getElementById('topEmriTS');
const topGrTarifor = document.getElementById('topGrTarifor');
const topKonstanta = document.getElementById('topKonstanta');

const btnPrevMeter = document.getElementById('btnPrevMeter');
const btnNextMeter = document.getElementById('btnNextMeter');
const badgeMeterNumber = document.getElementById('badgeMeterNumber');

const valU1 = document.getElementById('valU1');
const valU2 = document.getElementById('valU2');
const valU3 = document.getElementById('valU3');
const valI1 = document.getElementById('valI1');
const valI2 = document.getElementById('valI2');
const valI3 = document.getElementById('valI3');

const angI1 = document.getElementById('angI1');
const angI2 = document.getElementById('angI2');
const angI3 = document.getElementById('angI3');
const angU2 = document.getElementById('angU2');
const angU3 = document.getElementById('angU3');

const rowSlider = document.getElementById('rowSlider');
const currentRowSpan = document.getElementById('currentRow');
const totalRowsSpan = document.getElementById('totalRows');
const activeMeterDisplay = document.getElementById('activeMeterDisplay');

const cntTotal = document.getElementById('cntTotal');
const cntErrors = document.getElementById('cntErrors');
const cntWarnings = document.getElementById('cntWarnings');
const cntOK = document.getElementById('cntOK');
const filterStatusInfo = document.getElementById('filterStatusInfo');

const valP = document.getElementById('valP');
const valQ = document.getElementById('valQ');
const valS = document.getElementById('valS');
const valCosPhi = document.getElementById('valCosPhi');
const diagList = document.getElementById('diagList');

// INITIALIZATION
window.addEventListener('DOMContentLoaded', () => {
    initCanvasResolution();
    drawDiagram();
    setupEventListeners();
});

function initCanvasResolution() {
    canvas.width = 600;
    canvas.height = 600;
}

// 2. NGARKIMI DHE LEXIMI I SKEDARIT EXCEL
function setupEventListeners() {
    document.getElementById('excelFile').addEventListener('change', handleFileUpload);
    document.getElementById('btnSearch').addEventListener('click', performSearch);
    document.getElementById('searchMeter').addEventListener('keypress', (e) => {
        if (e.key === 'Enter') performSearch();
    });

    document.getElementById('btnPrev').addEventListener('click', () => navigateFiltered(-1));
    document.getElementById('btnNext').addEventListener('click', () => navigateFiltered(1));
    btnPrevMeter.addEventListener('click', () => navigateFiltered(-1));
    btnNextMeter.addEventListener('click', () => navigateFiltered(1));

    topNjehsori.addEventListener('keypress', (e) => {
        if (e.key === 'Enter') searchByField('serial', topNjehsori.value.trim());
    });
    topDistrikti.addEventListener('keypress', (e) => {
        if (e.key === 'Enter') searchByField('distrikti', topDistrikti.value.trim());
    });
    topShifra.addEventListener('keypress', (e) => {
        if (e.key === 'Enter') searchByField('shifra', topShifra.value.trim());
    });
    topKonsumatori.addEventListener('keypress', (e) => {
        if (e.key === 'Enter') searchByField('konsumatori', topKonsumatori.value.trim());
    });
    topAdresa.addEventListener('keypress', (e) => {
        if (e.key === 'Enter') searchByField('adresa', topAdresa.value.trim());
    });
    topEmriTS.addEventListener('keypress', (e) => {
        if (e.key === 'Enter') searchByField('emriTS', topEmriTS.value.trim());
    });

    topGrTarifor.addEventListener('change', () => {
        selectedGrupi = topGrTarifor.value;
        aplikoFiltratKryesore();
    });

    topKonstanta.addEventListener('change', () => {
        selectedKonstanta = topKonstanta.value;
        aplikoFiltratKryesore();
    });

    rowSlider.addEventListener('input', (e) => {
        if (filteredIndices.length === 0) return;
        currentFilterPointer = parseInt(e.target.value);
        loadParsedRow(filteredIndices[currentFilterPointer]);
        updateCounterDisplay();
    });

    document.getElementById('btnRedraw').addEventListener('click', () => {
        calculateAndDiagnose();
        drawDiagram();
    });

    document.getElementById('btnSwapAngles').addEventListener('click', () => {
        const u2 = angU2.value;
        angU2.value = angU3.value;
        angU3.value = u2;
        calculateAndDiagnose();
        drawDiagram();
    });

    document.querySelectorAll('.btn-filter').forEach(btn => {
        btn.addEventListener('click', (e) => {
            document.querySelectorAll('.btn-filter').forEach(b => b.classList.remove('active'));
            e.currentTarget.classList.add('active');
            currentStatusFilter = e.currentTarget.getAttribute('data-filter');
            aplikoFiltratKryesore();
        });
    });

    document.getElementById('btnExportPDF').addEventListener('click', exportPDF);
    document.getElementById('btnExportExcel').addEventListener('click', exportExcelReport);
}

function handleFileUpload(e) {
    const file = e.target.files[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (evt) => {
        const data = new Uint8Array(evt.target.result);
        const workbook = XLSX.read(data, { type: 'array' });
        const firstSheetName = workbook.SheetNames[0];
        const sheet = workbook.Sheets[firstSheetName];
        rawExcelData = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });

        if (rawExcelData.length < 2) {
            alert('Skedari nuk përmban të dhëna të mjaftueshme!');
            return;
        }

        parseEntireExcel();
    };
    reader.readAsArrayBuffer(file);
}

function detectFormat(headerRow) {
    for (let c = 0; c < headerRow.length; c++) {
        const cell = String(headerRow[c] || '').toUpperCase();
        if (cell.includes('91.7.0') || cell.includes('I_LN') || cell.includes('ILN')) {
            return 'ME_LN';
        }
    }
    return 'PA_LN';
}

function parseEntireExcel() {
    parsedRows = [];
    const header = rawExcelData[0];
    const formatType = detectFormat(header);
    const cfg = FORMAT_CONFIGS[formatType];

    const grupeSet = new Set();
    const konstanteSet = new Set();

    for (let r = 1; r < rawExcelData.length; r++) {
        const row = rawExcelData[r];
        if (!row || row.length < 5) continue;

        const serial = String(row[cfg.SERIAL] || '').trim();
        if (!serial) continue;

        const distrikti = String(row[17] || row[0] || 'DGL').trim();
        const shifra = String(row[18] || '').trim();
        const konsumatori = String(row[19] || '').trim();
        const adresa = String(row[20] || '').trim();
        const emriTS = String(row[cfg.STATION] || row[21] || '').trim();
        const grTarifor = String(row[22] || 'Tarifa standarde').trim();
        const konstanta = String(row[23] || '1').trim();

        if (grTarifor) grupeSet.add(grTarifor);
        if (konstanta) konstanteSet.add(konstanta);

        const u1 = Math.abs(parseFloat(row[cfg.U1]) || 0);
        const u2 = Math.abs(parseFloat(row[cfg.U2]) || 0);
        const u3 = Math.abs(parseFloat(row[cfg.U3]) || 0);

        const i1 = Math.abs(parseFloat(row[cfg.I1]) || 0);
        const i2 = Math.abs(parseFloat(row[cfg.I2]) || 0);
        const i3 = Math.abs(parseFloat(row[cfg.I3]) || 0);

        const rawAngI1 = parseAngle(row[cfg.ANG_I1], 0);
        const rawAngI2 = parseAngle(row[cfg.ANG_I2], 120);
        const rawAngI3 = parseAngle(row[cfg.ANG_I3], 240);
        const rawAngU2 = parseAngle(row[cfg.ANG_U2], 120);
        const rawAngU3 = parseAngle(row[cfg.ANG_U3], 240);

        let finalAngI1, finalAngI2, finalAngI3;

        if (cfg.anglesRelativeToU1) {
            finalAngI1 = rawAngI1;
            finalAngI2 = rawAngI2;
            finalAngI3 = rawAngI3;
        } else {
            finalAngI1 = rawAngI1;
            finalAngI2 = ((rawAngI2 + rawAngU2) % 360 + 360) % 360;
            finalAngI3 = ((rawAngI3 + rawAngU3) % 360 + 360) % 360;
        }

        const diagResult = performDiagnostics(u1, u2, u3, i1, i2, i3, finalAngI1, finalAngI2, finalAngI3, rawAngU2, rawAngU3, rawAngI2, rawAngI3, cfg.anglesRelativeToU1);

        parsedRows.push({
            index: parsedRows.length,
            serial, distrikti, shifra, konsumatori, adresa, emriTS,
            grTarifor, konstanta,
            u1, u2, u3,
            i1, i2, i3,
            angI1: finalAngI1, angI2: finalAngI2, angI3: finalAngI3,
            angU2: rawAngU2, angU3: rawAngU3,
            rawAngI2, rawAngI3,
            formatType,
            status: diagResult.worstStatus,
            diagnostics: diagResult.items,
            powers: diagResult.powers
        });
    }

    fillDropdown(topGrTarifor, grupeSet);
    fillDropdown(topKonstanta, konstanteSet);

    updateStatsCounters();
    aplikoFiltratKryesore();
}

function fillDropdown(selectElem, setValues) {
    const currVal = selectElem.value;
    selectElem.innerHTML = '<option value="ALL">- Të gjitha -</option>';
    const arr = Array.from(setValues).sort();
    arr.forEach(val => {
        const opt = document.createElement('option');
        opt.value = val;
        opt.textContent = val;
        selectElem.appendChild(opt);
    });
    if (setValues.has(currVal)) {
        selectElem.value = currVal;
    }
}

function parseAngle(val, defaultVal) {
    if (val === undefined || val === null || val === '') return defaultVal;
    const p = parseFloat(val);
    return isNaN(p) ? defaultVal : p;
}

// 3. FILTRIMI DHE NAVIGIMI
function aplikoFiltratKryesore() {
    filteredIndices = [];

    for (let i = 0; i < parsedRows.length; i++) {
        const item = parsedRows[i];

        // 1. Status Filter
        if (currentStatusFilter !== 'all' && item.status !== currentStatusFilter) {
            continue;
        }

        // 2. Gr. Tarifor Filter
        if (selectedGrupi !== 'ALL' && item.grTarifor !== selectedGrupi) {
            continue;
        }

        // 3. Konstanta Filter
        if (selectedKonstanta !== 'ALL' && item.konstanta !== selectedKonstanta) {
            continue;
        }

        filteredIndices.push(i);
    }

    currentFilterPointer = 0;

    let filterText = 'Të gjitha rastet';
    if (currentStatusFilter === 'error') filterText = 'Vetëm Gabimet (Errors)';
    else if (currentStatusFilter === 'warning') filterText = 'Vetëm Vërejtjet (Warnings)';
    else if (currentStatusFilter === 'ok') filterText = 'Vetëm Rastet Normale (OK)';

    if (selectedGrupi !== 'ALL') filterText += ` | Gr: ${selectedGrupi}`;
    if (selectedKonstanta !== 'ALL') filterText += ` | K: ${selectedKonstanta}`;

    filterStatusInfo.textContent = `Duke shfaqur: ${filterText} (${filteredIndices.length})`;

    if (filteredIndices.length > 0) {
        rowSlider.disabled = false;
        rowSlider.min = 0;
        rowSlider.max = filteredIndices.length - 1;
        rowSlider.value = 0;
        loadParsedRow(filteredIndices[0]);
    } else {
        rowSlider.disabled = true;
        rowSlider.min = 0;
        rowSlider.max = 0;
        rowSlider.value = 0;
        resetFieldsToEmpty();
    }

    updateCounterDisplay();
}

function updateStatsCounters() {
    let err = 0, warn = 0, ok = 0;
    parsedRows.forEach(r => {
        if (r.status === 'error') err++;
        else if (r.status === 'warning') warn++;
        else if (r.status === 'ok') ok++;
    });

    cntTotal.textContent = parsedRows.length;
    cntErrors.textContent = err;
    cntWarnings.textContent = warn;
    cntOK.textContent = ok;
}

function navigateFiltered(step) {
    if (filteredIndices.length === 0) return;
    currentFilterPointer += step;
    if (currentFilterPointer < 0) currentFilterPointer = filteredIndices.length - 1;
    if (currentFilterPointer >= filteredIndices.length) currentFilterPointer = 0;

    rowSlider.value = currentFilterPointer;
    loadParsedRow(filteredIndices[currentFilterPointer]);
    updateCounterDisplay();
}

function updateCounterDisplay() {
    if (filteredIndices.length === 0) {
        currentRowSpan.textContent = '0';
        totalRowsSpan.textContent = '0';
        activeMeterDisplay.textContent = '-';
        badgeMeterNumber.textContent = '-';
        topNjehsori.value = '-';
        return;
    }
    currentRowSpan.textContent = (currentFilterPointer + 1).toString();
    totalRowsSpan.textContent = filteredIndices.length.toString();
    const currentItem = parsedRows[filteredIndices[currentFilterPointer]];
    activeMeterDisplay.textContent = currentItem.serial;
    badgeMeterNumber.textContent = currentItem.serial;
}

function loadParsedRow(idx) {
    const item = parsedRows[idx];
    if (!item) return;

    topDistrikti.value = item.distrikti;
    topNjehsori.value = item.serial;
    badgeMeterNumber.textContent = item.serial;
    topShifra.value = item.shifra;
    topKonsumatori.value = item.konsumatori;
    topAdresa.value = item.adresa;
    topEmriTS.value = item.emriTS;

    valU1.value = item.u1.toFixed(2);
    valU2.value = item.u2.toFixed(2);
    valU3.value = item.u3.toFixed(2);

    valI1.value = item.i1.toFixed(2);
    valI2.value = item.i2.toFixed(2);
    valI3.value = item.i3.toFixed(2);

    angI1.value = item.angI1.toFixed(1);
    angI2.value = item.angI2.toFixed(1);
    angI3.value = item.angI3.toFixed(1);

    angU2.value = item.angU2.toFixed(1);
    angU3.value = item.angU3.toFixed(1);

    renderDiagnostics(item.diagnostics);
    renderPowers(item.powers);
    drawDiagram();
}

function resetFieldsToEmpty() {
    topDistrikti.value = '-';
    topNjehsori.value = '-';
    badgeMeterNumber.textContent = '-';
    topShifra.value = '-';
    topKonsumatori.value = '-';
    topAdresa.value = '-';
    topEmriTS.value = '-';

    diagList.innerHTML = '<div class="diag-item warning"><div class="diag-icon">!</div><div class="diag-text">Nuk ka rekorde me këtë filtër.</div></div>';
    valP.textContent = '0.00 kW';
    valQ.textContent = '0.00 kvar';
    valS.textContent = '0.00 kVA';
    valCosPhi.textContent = '1.000';
    clearCanvas();
}

// 4. KËRKIMI I PERSONALIZUAR
function performSearch() {
    const query = document.getElementById('searchMeter').value.trim();
    if (!query) return;
    searchByField('serial', query);
}

function searchByField(field, query) {
    if (!query || query === '-') return;
    const q = query.toLowerCase();

    const foundFilterIdx = filteredIndices.findIndex(idx => {
        const item = parsedRows[idx];
        return String(item[field] || '').toLowerCase().includes(q);
    });

    if (foundFilterIdx !== -1) {
        currentFilterPointer = foundFilterIdx;
        rowSlider.value = currentFilterPointer;
        loadParsedRow(filteredIndices[currentFilterPointer]);
        updateCounterDisplay();
    } else {
        const foundGlobalIdx = parsedRows.findIndex(item => {
            return String(item[field] || '').toLowerCase().includes(q);
        });

        if (foundGlobalIdx !== -1) {
            currentStatusFilter = 'all';
            selectedGrupi = 'ALL';
            selectedKonstanta = 'ALL';
            topGrTarifor.value = 'ALL';
            topKonstanta.value = 'ALL';
            document.querySelectorAll('.btn-filter').forEach(b => b.classList.remove('active'));
            document.querySelector('.btn-filter[data-filter="all"]').classList.add('active');

            aplikoFiltratKryesore();

            const newFilterIdx = filteredIndices.indexOf(foundGlobalIdx);
            if (newFilterIdx !== -1) {
                currentFilterPointer = newFilterIdx;
                rowSlider.value = currentFilterPointer;
                loadParsedRow(filteredIndices[currentFilterPointer]);
                updateCounterDisplay();
            }
        } else {
            alert(`Nuk u gjet asnjë rekord me ${field}: "${query}"`);
        }
    }
}

// 5. DIAGNOSTIKIMI DHE LLOGARITJA E FUQISË
function performDiagnostics(u1, u2, u3, i1, i2, i3, angI1_U1, angI2_U1, angI3_U1, angU2, angU3, rawI2, rawI3, isFormat1) {
    const items = [];
    let worst = 'ok';

    function addCheck(status, title, desc) {
        items.push({ status, title, desc });
        if (status === 'error') worst = 'error';
        else if (status === 'warning' && worst !== 'error') worst = 'warning';
    }

    // 1. Asimetria e Tensionit (Dallimi Absolut)
    const maxU = Math.max(u1, u2, u3);
    const minU = Math.min(u1, u2, u3);
    const diffU = maxU - minU;

    if (diffU > 15) {
        addCheck('error', 'VOLTAGE ASYMMETRY (KRITIKE)', `Asimetri e lartë e tensioneve (dallimi: ${diffU.toFixed(1)}V > 15V).`);
    } else if (diffU >= 5) {
        addCheck('warning', 'VOLTAGE UNBALANCE', `Mosbalancim i lehtë i tensioneve (dallimi: ${diffU.toFixed(1)}V).`);
    } else {
        addCheck('ok', 'VOLTAGE SYMMETRY', `Tensionet e balancuara (dallimi: ${diffU.toFixed(1)}V).`);
    }

    // 2. Këndet e Tensionit
    const diffU2 = Math.abs(angU2 - 120);
    const diffU3 = Math.abs(angU3 - 240);
    if (diffU2 > 10 || diffU3 > 10) {
        addCheck('warning', 'VOLTAGE ANGLE DEVIATION', `Zhvendosje e këndeve të tensionit (U2: ${angU2.toFixed(1)}°, U3: ${angU3.toFixed(1)}°).`);
    }

    // 3. Asimetria e Rrymave
    const maxI = Math.max(i1, i2, i3);
    const minI = Math.min(i1, i2, i3);
    const diffI = maxI - minI;

    if (maxI > 0.1) {
        if (diffI > 5.0) {
            addCheck('error', 'CURRENT ASYMMETRY (KRITIKE)', `Dallim i lartë i rrymave (dallimi: ${diffI.toFixed(2)}A > 5A).`);
        } else if (diffI >= 1.0) {
            addCheck('warning', 'CURRENT UNBALANCE', `Mosbalancim i ngarkesës (dallimi: ${diffI.toFixed(2)}A).`);
        } else {
            addCheck('ok', 'CURRENT SYMMETRY', `Rrymat e balancuara (dallimi: ${diffI.toFixed(2)}A).`);
        }
    }

    // 4. Analiza e Fazave: CT Reversed, Rrymë e Ulët, dhe cos phi
    const phases = [
        { name: 'L1', I: i1, U: u1, phi: angI1_U1 },
        { name: 'L2', I: i2, U: u2, phi: isFormat1 ? ((angI2_U1 - angU2 + 360) % 360) : rawI2 },
        { name: 'L3', I: i3, U: u3, phi: isFormat1 ? ((angI3_U1 - angU3 + 360) % 360) : rawI3 }
    ];

    let totalP = 0, totalQ = 0;

    phases.forEach(p => {
        let normPhi = ((p.phi % 360) + 360) % 360;
        let signedPhi = normPhi > 180 ? normPhi - 360 : normPhi;
        let rad = (signedPhi * Math.PI) / 180;
        let cosPhi = Math.cos(rad);
        let sinPhi = Math.sin(rad);

        let P = p.U * p.I * cosPhi;
        let Q = p.U * p.I * sinPhi;
        totalP += P;
        totalQ += Q;

        if (p.I < 0.1) {
            addCheck('warning', `NO LOAD / LOW CURRENT (${p.name})`, `Rrymë tejet e ulët (${p.I.toFixed(2)}A). Matja e cosφ e pasigurt.`);
        } else if (Math.abs(signedPhi) > 90) {
            addCheck('error', `CT REVERSED (${p.name})`, `Këndi relativ φ=${signedPhi.toFixed(1)}° tregon lidhje të kthyer të rrymës (P < 0).`);
        } else if (cosPhi < 0.70) {
            addCheck('error', `LOW COSΦ (${p.name})`, `Faktor fuqie shumë i ulët: ${cosPhi.toFixed(2)} (këndi: ${signedPhi.toFixed(1)}°).`);
        } else if (cosPhi < 0.90) {
            addCheck('warning', `SUB-OPTIMAL COSΦ (${p.name})`, `Faktor fuqie induktiv/kapacitiv: ${cosPhi.toFixed(2)}.`);
        } else {
            addCheck('ok', `COSΦ (${p.name})`, `Faktori i fuqisë normal: ${cosPhi.toFixed(2)}.`);
        }
    });

    const S = Math.sqrt(totalP * totalP + totalQ * totalQ);
    const overallCos = S > 0 ? (totalP / S) : 1.0;

    return {
        worstStatus: worst,
        items,
        powers: {
            P: totalP / 1000,
            Q: totalQ / 1000,
            S: S / 1000,
            cosPhi: overallCos
        }
    };
}

function calculateAndDiagnose() {
    const u1 = Math.abs(parseFloat(valU1.value) || 0);
    const u2 = Math.abs(parseFloat(valU2.value) || 0);
    const u3 = Math.abs(parseFloat(valU3.value) || 0);

    const i1 = Math.abs(parseFloat(valI1.value) || 0);
    const i2 = Math.abs(parseFloat(valI2.value) || 0);
    const i3 = Math.abs(parseFloat(valI3.value) || 0);

    const aI1 = parseFloat(angI1.value) || 0;
    const aI2 = parseFloat(angI2.value) || 0;
    const aI3 = parseFloat(angI3.value) || 0;

    const aU2 = parseFloat(angU2.value) || 120;
    const aU3 = parseFloat(angU3.value) || 240;

    const res = performDiagnostics(u1, u2, u3, i1, i2, i3, aI1, aI2, aI3, aU2, aU3, aI2, aI3, true);
    renderDiagnostics(res.items);
    renderPowers(res.powers);
}

function renderDiagnostics(items) {
    diagList.innerHTML = '';
    items.forEach(item => {
        const div = document.createElement('div');
        div.className = `diag-item ${item.status}`;
        const icon = item.status === 'ok' ? '✓' : (item.status === 'warning' ? '⚠' : '✗');
        div.innerHTML = `
            <div class="diag-icon">${icon}</div>
            <div class="diag-text">
                <strong>${item.title}</strong>
                <span>${item.desc}</span>
            </div>
        `;
        diagList.appendChild(div);
    });
}

function renderPowers(powers) {
    valP.textContent = `${powers.P.toFixed(2)} kW`;
    valQ.textContent = `${powers.Q.toFixed(2)} kvar`;
    valS.textContent = `${powers.S.toFixed(2)} kVA`;
    valCosPhi.textContent = powers.cosPhi.toFixed(3);
}

// 6. VIZATIMI I DIAGRAMIT VEKTORIAL (CANVAS)
function clearCanvas() {
    ctx.clearRect(0, 0, canvas.width, canvas.height);
}

function drawDiagram() {
    clearCanvas();

    const cx = canvas.width / 2;
    const cy = canvas.height / 2;
    const radius = 230;

    // 1. Vizato shkallën rrethore (boshtet kryesore dhe rrjetin)
    drawClockFace(ctx, cx, cy, radius);

    // Lexo vlerat nga UI
    const u1 = Math.abs(parseFloat(valU1.value) || 0);
    const u2 = Math.abs(parseFloat(valU2.value) || 0);
    const u3 = Math.abs(parseFloat(valU3.value) || 0);

    const i1 = Math.abs(parseFloat(valI1.value) || 0);
    const i2 = Math.abs(parseFloat(valI2.value) || 0);
    const i3 = Math.abs(parseFloat(valI3.value) || 0);

    const aI1 = parseFloat(angI1.value) || 0;
    const aI2 = parseFloat(angI2.value) || 0;
    const aI3 = parseFloat(angI3.value) || 0;

    const aU2 = parseFloat(angU2.value) || 120;
    const aU3 = parseFloat(angU3.value) || 240;

    // Shkallëzimi i vektorëve
    const lenU = radius * 0.82; // Tensionet
    const maxI = Math.max(i1, i2, i3, 0.001);
    const minLenI = radius * 0.30;
    const maxLenI = radius * 0.65;

    function getLenI(val) {
        if (val <= 0) return 0;
        return minLenI + (maxLenI - minLenI) * (val / maxI);
    }

    // 2. Vizato Tensionet (Kaltër #2563eb)
    drawVector(ctx, cx, cy, lenU, 0, '#2563eb', `U1=${u1.toFixed(2)}V`, true);
    drawVector(ctx, cx, cy, lenU, aU2, '#2563eb', `U2=${u2.toFixed(2)}V`, true);
    drawVector(ctx, cx, cy, lenU, aU3, '#2563eb', `U3=${u3.toFixed(2)}V`, true);

    // 3. Vizato Rrymat (Kuq #dc2626)
    if (i1 > 0) drawVector(ctx, cx, cy, getLenI(i1), aI1, '#dc2626', `I1=${i1.toFixed(2)}A`, false);
    if (i2 > 0) drawVector(ctx, cx, cy, getLenI(i2), aI2, '#dc2626', `I2=${i2.toFixed(2)}A`, false);
    if (i3 > 0) drawVector(ctx, cx, cy, getLenI(i3), aI3, '#dc2626', `I3=${i3.toFixed(2)}A`, false);

    // Pika e qendrës
    ctx.beginPath();
    ctx.arc(cx, cy, 3.5, 0, 2 * Math.PI);
    ctx.fillStyle = '#0f172a';
    ctx.fill();
}

/**
 * SHKALLA RRETHORE:
 * - 0° në anën e djathtë (East, boshti horizontal standard).
 * - Rritja në drejtim të kundërt të akrepave të orës (CCW).
 * - Boshte pak më të theksuara në x=0 dhe y=0.
 * - Vija shumë të holla, lehtë të dukshme çdo 20°.
 */
function drawClockFace(ctx, cx, cy, radius) {
    ctx.save();

    // 1. VIJA TE HOLLA ÇDO 20° (Radial Grid Lines)
    ctx.lineWidth = 0.6;
    ctx.strokeStyle = 'rgba(148, 163, 184, 0.25)'; // Shumë e hollë, vërehet lehtë
    for (let deg = 0; deg < 360; deg += 20) {
        if (deg % 90 === 0) continue; // Boshtet kryesore vizatohen veçmas
        const rad = (deg * Math.PI) / 180;
        const x = cx + radius * Math.cos(rad);
        const y = cy - radius * Math.sin(rad);
        ctx.beginPath();
        ctx.moveTo(cx, cy);
        ctx.lineTo(x, y);
        ctx.stroke();
    }

    // 2. RRETHET NDËRMJETËSE (Concentric Guide Rings)
    // Rrethi i brendshëm
    ctx.beginPath();
    ctx.arc(cx, cy, radius * 0.40, 0, 2 * Math.PI);
    ctx.strokeStyle = 'rgba(203, 213, 225, 0.45)';
    ctx.lineWidth = 0.75;
    ctx.stroke();

    // Rrethi i mesëm
    ctx.beginPath();
    ctx.arc(cx, cy, radius * 0.70, 0, 2 * Math.PI);
    ctx.strokeStyle = 'rgba(203, 213, 225, 0.45)';
    ctx.lineWidth = 0.75;
    ctx.stroke();

    // 3. BOSHTET KRYESORE x=0 dhe y=0 (MË TË THEKSUARA)
    // Horizontal (0° - 180°, y=0) dhe Vertikal (90° - 270°, x=0)
    ctx.lineWidth = 1.3;
    ctx.strokeStyle = '#94a3b8'; // Slate grey i theksuar, elegant pa qenë tepër i zi

    // Boshti Horizontal (y = 0)
    ctx.beginPath();
    ctx.moveTo(cx - radius, cy);
    ctx.lineTo(cx + radius, cy);
    ctx.stroke();

    // Boshti Vertikal (x = 0)
    ctx.beginPath();
    ctx.moveTo(cx, cy - radius);
    ctx.lineTo(cx, cy + radius);
    ctx.stroke();

    // 4. RRETHI I JASHTËM KRYESOR
    ctx.beginPath();
    ctx.arc(cx, cy, radius, 0, 2 * Math.PI);
    ctx.strokeStyle = '#94a3b8';
    ctx.lineWidth = 1.3;
    ctx.stroke();

    // 5. SHKALLËZIMI DHE NUMRAT E GRADËVE
    ctx.fillStyle = '#64748b';
    ctx.font = '10px "Inter", sans-serif';
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';

    for (let deg = 0; deg < 360; deg += 10) {
        const rad = (deg * Math.PI) / 180;
        const cos = Math.cos(rad);
        const sin = Math.sin(rad);

        const isAxis = (deg % 90 === 0);
        const isMajor = (deg % 30 === 0);
        const tickLen = isAxis ? 8 : (isMajor ? 6 : 4);

        // Vija e vogël e shkallëzimit (tick)
        const x1 = cx + (radius - tickLen) * cos;
        const y1 = cy - (radius - tickLen) * sin;
        const x2 = cx + radius * cos;
        const y2 = cy - radius * sin;

        ctx.beginPath();
        ctx.moveTo(x1, y1);
        ctx.lineTo(x2, y2);
        ctx.strokeStyle = isAxis ? '#64748b' : '#94a3b8';
        ctx.lineWidth = isAxis ? 1.4 : 0.8;
        ctx.stroke();

        // Numrat e shkallëve jashtë rrethit
        const labelRadius = radius + 15;
        const lx = cx + labelRadius * cos;
        const ly = cy - labelRadius * sin;
        ctx.fillText(deg.toString(), lx, ly);
    }

    ctx.restore();
}

/**
 * VIZATIMI I VEKTORIT ME HIGHLIGHT BADGE TË TEJDUKSHME
 */
function drawVector(ctx, cx, cy, length, angleDeg, color, label, isVoltage) {
    if (length <= 0) return;

    // CCW: rad = angle * PI / 180; y llogaritet me -sin sepse canvas rritet poshtë
    const rad = (angleDeg * Math.PI) / 180;
    const cos = Math.cos(rad);
    const sin = Math.sin(rad);

    const endX = cx + length * cos;
    const endY = cy - length * sin;

    ctx.save();

    // 1. Vija kryesore e vektorit
    ctx.beginPath();
    ctx.moveTo(cx, cy);
    ctx.lineTo(endX, endY);
    ctx.strokeStyle = color;
    ctx.lineWidth = isVoltage ? 2.2 : 2.0;
    ctx.stroke();

    // 2. Shigjeta në fund
    const headLen = 10;
    const arrowAngle = Math.PI / 7;
    const baseAngle = Math.atan2(-sin, cos); // këndi i drejtimit në canvas

    ctx.beginPath();
    ctx.moveTo(endX, endY);
    ctx.lineTo(
        endX - headLen * Math.cos(baseAngle - arrowAngle),
        endY - headLen * Math.sin(baseAngle - arrowAngle)
    );
    ctx.lineTo(
        endX - headLen * Math.cos(baseAngle + arrowAngle),
        endY - headLen * Math.sin(baseAngle + arrowAngle)
    );
    ctx.closePath();
    ctx.fillStyle = color;
    ctx.fill();

    // 3. Pozicioni i Tekstit dhe Highlight Badge
    const labelOffset = isVoltage ? 18 : 15;
    const lx = endX + labelOffset * cos;
    const ly = endY - labelOffset * sin;

    drawVectorLabelBadge(ctx, label, lx, ly, color, isVoltage);

    ctx.restore();
}

/**
 * BADGE HIGHLIGHT ME NGJYRE TË LEHTË TË TEJDUKSHME
 */
function drawVectorLabelBadge(ctx, text, x, y, color, isVoltage) {
    ctx.save();
    ctx.font = 'bold 11px "Inter", sans-serif';
    const metrics = ctx.measureText(text);
    const padX = 6;
    const padY = 3;
    const w = metrics.width + padX * 2;
    const h = 18;

    // Kufizo brenda skajeve të canvas
    let rx = x - w / 2;
    let ry = y - h / 2;
    rx = Math.max(4, Math.min(canvas.width - w - 4, rx));
    ry = Math.max(4, Math.min(canvas.height - h - 4, ry));

    // Ngjyra e lehtë e tejdukshme (e kaltër e lehtë për U, e kuqe e lehtë për I)
    ctx.fillStyle = isVoltage ? 'rgba(239, 246, 255, 0.92)' : 'rgba(254, 242, 242, 0.92)';

    // Hije e butë për dallim maksimal mbi vija
    ctx.shadowColor = 'rgba(0, 0, 0, 0.08)';
    ctx.shadowBlur = 4;
    ctx.shadowOffsetX = 0;
    ctx.shadowOffsetY = 1;

    ctx.beginPath();
    if (ctx.roundRect) {
        ctx.roundRect(rx, ry, w, h, 4);
    } else {
        ctx.rect(rx, ry, w, h);
    }
    ctx.fill();

    // Bordurë shumë e lehtë në ngjyrën përkatëse
    ctx.shadowColor = 'transparent';
    ctx.strokeStyle = isVoltage ? 'rgba(37, 99, 235, 0.35)' : 'rgba(220, 38, 38, 0.35)';
    ctx.lineWidth = 1;
    ctx.stroke();

    // Teksti i theksuar
    ctx.fillStyle = color;
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';
    ctx.fillText(text, rx + w / 2, ry + h / 2);

    ctx.restore();
}

// 7. EKSPORTIMI PDF DHE EXCEL
function exportPDF() {
    if (!window.jspdf) {
        alert('Libraria jsPDF nuk u gjet!');
        return;
    }
    const { jsPDF } = window.jspdf;
    const doc = new jsPDF('p', 'mm', 'a4');

    const serial = topNjehsori.value || 'Njehsori';
    const distrikti = topDistrikti.value || '-';
    const konsumatori = topKonsumatori.value || '-';
    const trafo = topEmriTS.value || '-';

    // Titulli
    doc.setFontSize(16);
    doc.setTextColor(15, 23, 42);
    doc.text('RAPORT DIAGNOSTIKIMI - VEKTORËT ELEKTRIKË', 14, 18);

    doc.setFontSize(10);
    doc.setTextColor(100, 116, 139);
    doc.text(`Tipi: LG | Njehsori: ${serial} | Distrikti: ${distrikti}`, 14, 25);
    doc.text(`Konsumatori: ${konsumatori} | TS: ${trafo}`, 14, 30);
    doc.text(`Data e gjenerimit: ${new Date().toLocaleString('sq-AL')}`, 14, 35);

    // Vendosja e Canvas Diagramit në PDF
    const imgData = canvas.toDataURL('image/png');
    doc.addImage(imgData, 'PNG', 35, 42, 140, 140);

    // Vlerat Elektrike
    doc.setFontSize(11);
    doc.setTextColor(15, 23, 42);
    doc.text('VLERAT E MATURA:', 14, 190);

    doc.setFontSize(9);
    doc.text(`Tensionet: U1=${valU1.value}V, U2=${valU2.value}V, U3=${valU3.value}V`, 14, 198);
    doc.text(`Rrymat: I1=${valI1.value}A, I2=${valI2.value}A, I3=${valI3.value}A`, 14, 204);
    doc.text(`Këndet (ndaj U1): I1-U1=${angI1.value}°, I2-U1=${angI2.value}°, I3-U1=${angI3.value}°`, 14, 210);
    doc.text(`Këndet e Tensionit: U1-U2=${angU2.value}°, U1-U3=${angU3.value}°`, 14, 216);

    // Fuqia
    doc.setFontSize(11);
    doc.text('FUQIA TOTALE:', 110, 190);
    doc.setFontSize(9);
    doc.text(`Aktiv (P): ${valP.textContent}`, 110, 198);
    doc.text(`Reaktiv (Q): ${valQ.textContent}`, 110, 204);
    doc.text(`Navide (S): ${valS.textContent}`, 110, 210);
    doc.text(`Faktori CosΦ: ${valCosPhi.textContent}`, 110, 216);

    // Diagnostikimi
    doc.setFontSize(11);
    doc.text('DIAGNOSTIKIMI DHE STATUSI:', 14, 228);

    let y = 236;
    const diagItems = diagList.querySelectorAll('.diag-item');
    diagItems.forEach(el => {
        const strong = el.querySelector('strong')?.textContent || '';
        const span = el.querySelector('span')?.textContent || '';
        doc.setFontSize(9);
        doc.setTextColor(30, 41, 59);
        doc.text(`• ${strong}: ${span}`, 14, y);
        y += 6;
        if (y > 285) {
            doc.addPage();
            y = 20;
        }
    });

    doc.save(`Raport_LG_${serial}.pdf`);
}

function exportExcelReport() {
    if (parsedRows.length === 0) {
        alert('Nuk ka të dhëna për eksport!');
        return;
    }

    const exportData = parsedRows.map((r, i) => {
        const diagStr = r.diagnostics.map(d => `[${d.status.toUpperCase()}] ${d.title}: ${d.desc}`).join(' | ');
        return {
            'Nr': i + 1,
            'Tipi': 'LG',
            'Distrikti': r.distrikti,
            'Njehsori': r.serial,
            'Shifra Konsumatorit': r.shifra,
            'Konsumatori': r.konsumatori,
            'Adresa': r.adresa,
            'Emri i TS': r.emriTS,
            'Gr. Tarifor': r.grTarifor,
            'Konstanta': r.konstanta,
            'Statusi': r.status.toUpperCase(),
            'U1 [V]': r.u1,
            'U2 [V]': r.u2,
            'U3 [V]': r.u3,
            'I1 [A]': r.i1,
            'I2 [A]': r.i2,
            'I3 [A]': r.i3,
            'Këndi I1-U1 [°]': r.angI1,
            'Këndi I2-U1 [°]': r.angI2,
            'Këndi I3-U1 [°]': r.angI3,
            'Këndi U1-U2 [°]': r.angU2,
            'Këndi U1-U3 [°]': r.angU3,
            'Fuqia P [kW]': parseFloat(r.powers.P.toFixed(2)),
            'Fuqia Q [kvar]': parseFloat(r.powers.Q.toFixed(2)),
            'Fuqia S [kVA]': parseFloat(r.powers.S.toFixed(2)),
            'CosΦ': parseFloat(r.powers.cosPhi.toFixed(3)),
            'Diagnostikimi': diagStr
        };
    });

    const worksheet = XLSX.utils.json_to_sheet(exportData);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, 'Raport_LandisGyr');
    XLSX.writeFile(workbook, `Raport_Diagnostikimi_LG_${new Date().toISOString().slice(0,10)}.xlsx`);
}
```
