// Konfigurimet e kolonave për dy formatet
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

// Variablat globale
let excelData = [];
let currentRowIndex = 0;
let headers = [];
let originalHeaders = [];
let rowStatuses = [];
let rowComments = [];
let rowDiagnostics = [];
let filteredIndices = [];

// Filtrat aktivë
let currentStatusFilter = 'all';
let selectedGrupi = 'ALL';
let selectedKonstanta = 'ALL';

let commentColIdx = -1;
let currentRowData = {};
let pdfDiagnostics = [];

let currentFormat = 'PA_LN';
let currentIDX = FORMAT_CONFIGS['PA_LN'];

let canvas, ctx;

// INICIALIZIMI PAS NGARKIMIT TË DOM-it
document.addEventListener('DOMContentLoaded', function () {
    canvas = document.getElementById('vektorCanvas');
    if (canvas) {
        ctx = canvas.getContext('2d');
    }

    inicializoBannerSearch();
    azhurnoTopBanner();
    perditesoManualisht();
});

// Inicializimi i fushave të kërkimit te Shirit i Zi
function inicializoBannerSearch() {
    const bannerInputs = document.querySelectorAll('.banner-input');

    bannerInputs.forEach(input => {
        input.addEventListener('focus', function () {
            this.select();
        });

        input.addEventListener('keydown', function (e) {
            if (e.key === 'Enter') {
                e.preventDefault();
                const field = this.getAttribute('data-field');
                const val = this.value;
                kerkoNgaBanner(field, val);
            } else if (e.key === 'Escape') {
                this.blur();
                azhurnoTopBanner();
            }
        });

        input.addEventListener('blur', function () {
            setTimeout(azhurnoTopBanner, 150);
        });
    });
}

// MBUSHJA E MENYVE TË FILTRAVE PËR GRUPIN DHE KONSTANTËN NGA EXCEL
function populloDropdowns() {
    const grupiSelect = document.getElementById('b_grupi_select');
    const konstantaSelect = document.getElementById('b_konstanta_select');

    const grupeSet = new Set();
    const konstanteSet = new Set();

    excelData.forEach(row => {
        const gVal = getGrupiTarifor(row);
        if (gVal && gVal !== '-') {
            grupeSet.add(String(gVal).trim());
        }

        const kVal = getKonstanta(row);
        if (kVal && kVal !== '-') {
            konstanteSet.add(String(kVal).trim());
        }
    });

    // Popullo Grupin
    grupiSelect.innerHTML = '<option value="ALL">- Të gjitha -</option>';

    Array.from(grupeSet).sort().forEach(g => {
        const opt = document.createElement('option');
        opt.value = g;
        opt.textContent = g;
        grupiSelect.appendChild(opt);
    });

    // Popullo Konstantën
    konstantaSelect.innerHTML = '<option value="ALL">- Të gjitha -</option>';

    Array.from(konstanteSet)
        .sort((a, b) => (parseFloat(a) || 0) - (parseFloat(b) || 0))
        .forEach(k => {
            const opt = document.createElement('option');
            opt.value = k;
            opt.textContent = k;
            konstantaSelect.appendChild(opt);
        });

    if (Array.from(grupiSelect.options).some(o => o.value === selectedGrupi)) {
        grupiSelect.value = selectedGrupi;
    }

    if (Array.from(konstantaSelect.options).some(o => o.value === selectedKonstanta)) {
        konstantaSelect.value = selectedKonstanta;
    }

    azhurnoVleratAktualeNeFiltra();
}

// FUNKSIONI QË THIRRET KUR ZGJIDHET NJË GRUP OSE KONSTANTË NË SHIRIT
function filtriBannerNdryshoi() {
    selectedGrupi = document.getElementById('b_grupi_select').value;
    selectedKonstanta = document.getElementById('b_konstanta_select').value;

    aplikoFiltratKryesore();

    if (filteredIndices.length > 0) {
        loadRow(filteredIndices[0]);
    } else {
        alert("Nuk ka asnjë njehsor me këto kritere filtrimi!");

        document.getElementById('b_grupi_select').value = 'ALL';
        document.getElementById('b_konstanta_select').value = 'ALL';

        selectedGrupi = 'ALL';
        selectedKonstanta = 'ALL';

        aplikoFiltratKryesore();
        loadRow(filteredIndices[0] || 0);
    }
}

// LOGJIKA QENDRORE E FILTRIMIT (STATUS + GRUP + KONSTANTË)
function aplikoFiltratKryesore() {
    filteredIndices = [];

    excelData.forEach((row, idx) => {
        const matchesStatus =
            currentStatusFilter === 'all' ||
            rowStatuses[idx] === currentStatusFilter;

        const rGrupi = String(getGrupiTarifor(row) || '').trim();
        const matchesGrupi =
            selectedGrupi === 'ALL' || rGrupi === selectedGrupi;

        const rKonst = String(getKonstanta(row) || '').trim();
        const matchesKonst =
            selectedKonstanta === 'ALL' || rKonst === selectedKonstanta;

        if (matchesStatus && matchesGrupi && matchesKonst) {
            filteredIndices.push(idx);
        }
    });

    const slider = document.getElementById('rowSlider');
    slider.max = Math.max(1, filteredIndices.length);

    document.getElementById('totalRows').textContent = filteredIndices.length;
}

function getRowValue(rowObj, keywords) {
    if (!rowObj) return '-';

    for (let key in rowObj) {
        let k = key.toLowerCase();

        for (let kw of keywords) {
            if (k.includes(kw)) {
                let v = rowObj[key];

                return (
                    v !== undefined &&
                    v !== null &&
                    String(v).trim() !== ''
                ) ? v : '-';
            }
        }
    }

    return '-';
}

// LG: normalizimi i emrave të kolonave Excel
function normalizoTitullKolone(value) {
    return String(value ?? '')
        .replace(/\u00a0/g, ' ')
        .normalize('NFD')
        .replace(/[\u0300-\u036f]/g, '')
        .toLowerCase()
        .replace(/\s+/g, ' ')
        .trim();
}

// LG: leximi i vlerës sipas pozicionit të kolonës në Excel.
function getExcelColumnValue(rowObj, columnIndex, fallbackKeywords = []) {
    if (!rowObj) return '-';

    // Së pari lexohet sipas pozicionit të kolonës në titujt e Excel-it.
    const header = originalHeaders[columnIndex];

    if (
        header !== undefined &&
        header !== null &&
        String(header).trim() !== ''
    ) {
        const exactValue = rowObj[header];

        if (
            exactValue !== undefined &&
            exactValue !== null &&
            String(exactValue).trim() !== ''
        ) {
            return exactValue;
        }

        // Krahasim i normalizuar: trajton hapësira shtesë dhe karaktere NBSP.
        const normalizedHeader = normalizoTitullKolone(header);

        const matchingKey = Object.keys(rowObj).find(key =>
            normalizoTitullKolone(key) === normalizedHeader
        );

        if (matchingKey !== undefined) {
            const matchedValue = rowObj[matchingKey];

            if (
                matchedValue !== undefined &&
                matchedValue !== null &&
                String(matchedValue).trim() !== ''
            ) {
                return matchedValue;
            }
        }
    }

    // Rezervë: kërko sipas emrit të kolonës nëse titulli ndryshon.
    if (fallbackKeywords.length) {
        const normalizedKeys = Object.keys(rowObj);

        for (const keyword of fallbackKeywords) {
            const normalizedKeyword = normalizoTitullKolone(keyword);

            const matchingKey = normalizedKeys.find(key =>
                normalizoTitullKolone(key).includes(normalizedKeyword)
            );

            if (matchingKey !== undefined) {
                const value = rowObj[matchingKey];

                if (
                    value !== undefined &&
                    value !== null &&
                    String(value).trim() !== ''
                ) {
                    return value;
                }
            }
        }
    }

    return '-';
}

// LG: kolona U (21-ta në Excel, indeksi 20 në JavaScript).
function getGrupiTarifor(rowObj) {
    return getExcelColumnValue(rowObj, 20, [
        'grupi tarifor',
        'grupi',
        'tarifor'
    ]);
}

// LG: kolona V (22-ta në Excel, indeksi 21 në JavaScript).
function getKonstanta(rowObj) {
    return getExcelColumnValue(rowObj, 21, [
        'konstanta',
        'konstant'
    ]);
}

// Shfaq vlerat aktuale të njehsorit poshtë dropdown-eve.
function azhurnoVleratAktualeNeFiltra() {
    const grupiInfo = document.getElementById('currentGrupiInfo');
    const konstantaInfo = document.getElementById('currentKonstantaInfo');

    function vendosInfo(element, etiketa, vlere) {
        if (!element) return;

        const span = document.createElement('span');
        span.className = 'banner-current-value';
        span.textContent = vlere || '-';

        element.replaceChildren(
            document.createTextNode(etiketa),
            span
        );
    }

    const grupiAktual = String(
        getGrupiTarifor(currentRowData) || '-'
    ).trim();

    const konstantaAktuale = String(
        getKonstanta(currentRowData) || '-'
    ).trim();

    vendosInfo(grupiInfo, 'Gr. tarifor: ', grupiAktual);
    vendosInfo(konstantaInfo, 'Konstanta: ', konstantaAktuale);
}

// KËRKIMI ME SHKRIM NGA SHIRITI
function kerkoNgaBanner(fieldName, query) {
    if (!excelData || excelData.length === 0) {
        alert("Ju lutem importoni fillimisht skedarin Excel!");
        azhurnoTopBanner();
        return;
    }

    if (!query || query.trim() === "" || query.trim() === "-") {
        azhurnoTopBanner();
        return;
    }

    const q = query.trim().toLowerCase();
    const total = excelData.length;
    let foundIdx = -1;

    const fieldKeywords = {
        'njehsori': ['njehsor', 'meter', 'serial', 'pa pajisjes'],
        'distrikti': ['distrikt'],
        'shifra': ['shifra'],
        'konsumatori': ['konsumator', 'emri'],
        'adresa': ['adresa', 'lokacioni'],
        'ts': ['emri i ts', 'ts', 'trafostacion']
    };

    const keywords = fieldKeywords[fieldName] || [fieldName];

    function getVal(rowObj) {
        if (fieldName === 'njehsori') {
            if (
                currentIDX &&
                rowObj[originalHeaders[currentIDX.SERIAL]] !== undefined
            ) {
                return String(rowObj[originalHeaders[currentIDX.SERIAL]]);
            }
        }

        return String(getRowValue(rowObj, keywords));
    }

    for (let i = 1; i <= total; i++) {
        let testIdx = (currentRowIndex + i) % total;
        let v = getVal(excelData[testIdx]).toLowerCase();

        if (v.includes(q)) {
            foundIdx = testIdx;
            break;
        }
    }

    if (foundIdx !== -1) {
        if (!filteredIndices.includes(foundIdx)) {
            if (confirm(
                `U gjet njehsori në rreshtin ${foundIdx + 1}, por nuk përfshihet në filtrat aktivë.\n\nA dëshironi të hiqni filtrat për ta shfaqur?`
            )) {
                document.getElementById('b_grupi_select').value = 'ALL';
                document.getElementById('b_konstanta_select').value = 'ALL';

                selectedGrupi = 'ALL';
                selectedKonstanta = 'ALL';

                setFilter('all');
                currentRowIndex = foundIdx;
                loadRow(currentRowIndex);
            } else {
                azhurnoTopBanner();
            }
        } else {
            currentRowIndex = foundIdx;
            loadRow(currentRowIndex);
        }
    } else {
        alert(`Nuk u gjet asnjë rezultat për: "${query}"`);
        azhurnoTopBanner();
    }
}

// PËRDITËSIMI I SHIRITIT DHE HAPËSIRËS SË NJEHSORIT
function azhurnoTopBanner() {
    const setVal = (id, val) => {
        const el = document.getElementById(id);

        if (el && document.activeElement !== el) {
            el.value = (
                val !== undefined &&
                val !== null &&
                String(val).trim() !== ''
            ) ? val : '-';
        }
    };

    setVal('b_distrikti', getRowValue(currentRowData, ['distrikt']));

    let njehVal = '-';

    if (
        currentIDX &&
        currentRowData &&
        currentRowData[originalHeaders[currentIDX.SERIAL]] !== undefined
    ) {
        njehVal = currentRowData[originalHeaders[currentIDX.SERIAL]];
    } else {
        njehVal = getRowValue(currentRowData, [
            'njehsor',
            'meter',
            'serial',
            'pa pajisjes'
        ]);
    }

    setVal('b_njehsori', njehVal);

    // Vendos numrin e njehsorit edhe mbi diagramin rrethor.
    const badgeEl = document.getElementById('badgeMeterNumber');
    if (badgeEl) badgeEl.textContent = njehVal;

    setVal('b_shifra', getRowValue(currentRowData, ['shifra']));
    setVal('b_konsumatori', getRowValue(currentRowData, ['konsumator', 'emri']));
    setVal('b_adresa', getRowValue(currentRowData, ['adresa', 'lokacioni']));
    setVal('b_ts', getRowValue(currentRowData, ['emri i ts', 'ts', 'trafostacion']));
}

function detektoFormat(headerArr) {
    const hasLN = headerArr.some(h => {
        const s = String(h).toLowerCase();
        return s.includes('91.7.0') || (s.includes('rryma') && s.includes('ln'));
    });

    return hasLN ? 'ME_LN' : 'PA_LN';
}

function parseAngle(val, def = 0) {
    if (val === undefined || val === null || val === '') return def;

    let n = parseFloat(val);
    return isNaN(n) ? def : n;
}

function getRelativeAngle(angI, angU) {
    let diff = angI - angU;

    while (diff > 180) diff -= 360;
    while (diff < -180) diff += 360;

    return diff;
}

// LEXIMI I SKEDARIT EXCEL
const excelFileInput = document.getElementById('excelFile');

if (excelFileInput) {
    excelFileInput.addEventListener('change', function (e) {
        const file = e.target.files[0];
        if (!file) return;

        const reader = new FileReader();

        reader.onload = function (evt) {
            const data = new Uint8Array(evt.target.result);
            const workbook = XLSX.read(data, { type: 'array' });
            const sheet = workbook.Sheets[workbook.SheetNames[0]];

            const rawData = XLSX.utils.sheet_to_json(sheet, { header: 1 });

            if (rawData.length < 2) {
                alert("Skedari nuk përmban të dhëna!");
                return;
            }

            // Ruajmë titujt dhe kolonat sipas pozicionit të tyre real në Excel.
            originalHeaders = (rawData[0] || []).map(h => String(h ?? '').trim());
            headers = originalHeaders.slice();

            currentFormat = detektoFormat(headers);
            currentIDX = FORMAT_CONFIGS[currentFormat];

            // Ndërtojmë objektet nga i njëjti grup rreshtash që u lexua me header:1.
            // Kështu kolonat U dhe V mbeten në pozicionet e sakta 20 dhe 21.
            const dataRows = rawData.slice(1).filter(row =>
                Array.isArray(row) &&
                row.some(value =>
                    value !== undefined &&
                    value !== null &&
                    String(value).trim() !== ''
                )
            );

            excelData = dataRows.map(values => {
                const rowObject = {};

                originalHeaders.forEach((header, colIndex) => {
                    if (header) {
                        rowObject[header] = values[colIndex] ?? '';
                    }
                });

                return rowObject;
            });

            rowComments = new Array(excelData.length).fill('');
            rowDiagnostics = new Array(excelData.length).fill('');

            komentoKolonen();
            klasifikoTeGjitha();

            // Mbush dropdowns e grupit dhe konstantës.
            populloDropdowns();

            document.getElementById('navControls').style.display = 'block';

            currentStatusFilter = 'all';
            selectedGrupi = 'ALL';
            selectedKonstanta = 'ALL';

            document.getElementById('b_grupi_select').value = 'ALL';
            document.getElementById('b_konstanta_select').value = 'ALL';

            aplikoFiltratKryesore();

            loadRow(0);
        };

        reader.readAsArrayBuffer(file);
    });
}

function komentoKolonen() {
    commentColIdx = headers.findIndex(h => {
        const s = h.toLowerCase();
        return (
            s.includes('koment') ||
            s.includes('vërejtje') ||
            s.includes('verejtje')
        );
    });

    if (commentColIdx !== -1) {
        const colName = originalHeaders[commentColIdx];

        excelData.forEach((row, idx) => {
            if (row[colName]) {
                rowComments[idx] = String(row[colName]);
            }
        });
    }
}
function klasifikoTeGjitha() {
    rowStatuses = [];
    const counts = { error: 0, warning: 0, ok: 0 };

    excelData.forEach((row, idx) => {
        const res = klasifikoDetajuar(row);

        rowStatuses.push(res.status);
        rowDiagnostics[idx] = res.messages.join(' | ');
        counts[res.status]++;
    });

    document.getElementById('cnt_all').textContent = excelData.length;
    document.getElementById('cnt_err').textContent = counts.error;
    document.getElementById('cnt_warn').textContent = counts.warning;
    document.getElementById('cnt_ok').textContent = counts.ok;
}

function klasifikoDetajuar(row) {
    const getVal = (idx) => Math.abs(parseFloat(row[originalHeaders[idx]]) || 0);

    const u1 = getVal(currentIDX.U1);
    const u2 = getVal(currentIDX.U2);
    const u3 = getVal(currentIDX.U3);

    const i1 = getVal(currentIDX.I1);
    const i2 = getVal(currentIDX.I2);
    const i3 = getVal(currentIDX.I3);

    const angU2 = parseAngle(row[originalHeaders[currentIDX.ANG_U2]], 120);
    const angU3 = parseAngle(row[originalHeaders[currentIDX.ANG_U3]], 240);

    const angI1_raw = parseAngle(row[originalHeaders[currentIDX.ANG_I1]], 0);
    const angI2_raw = parseAngle(row[originalHeaders[currentIDX.ANG_I2]], 0);
    const angI3_raw = parseAngle(row[originalHeaders[currentIDX.ANG_I3]], 0);

    let phi1_rel, phi2_rel, phi3_rel;

    if (currentIDX.anglesRelativeToU1) {
        phi1_rel = getRelativeAngle(angI1_raw, 0);
        phi2_rel = getRelativeAngle(angI2_raw, angU2);
        phi3_rel = getRelativeAngle(angI3_raw, angU3);
    } else {
        phi1_rel = angI1_raw;
        phi2_rel = angI2_raw;
        phi3_rel = angI3_raw;
    }

    const messages = [];
    let hasError = false;
    let hasWarning = false;

    // Tensioni
    const maxU = Math.max(u1, u2, u3);
    const minU = Math.min(u1, u2, u3);
    const dallimiU = maxU - minU;

    if (dallimiU > 15.0) {
        hasError = true;
        messages.push(`Asimetri e lartë tensioni (Dallimi: ${dallimiU.toFixed(1)}V)`);
    } else if (dallimiU >= 5.0) {
        hasWarning = true;
        messages.push(`Asimetri e lehtë tensioni (Dallimi: ${dallimiU.toFixed(1)}V)`);
    }

    // Rryma
    const maxI = Math.max(i1, i2, i3);
    const minI = Math.min(i1, i2, i3);
    const dallimiI = maxI - minI;

    if (maxI > 0.1) {
        if (dallimiI > 5.0) {
            hasError = true;
            messages.push(`Asimetri e theksuar rryme (Dallimi: ${dallimiI.toFixed(2)}A)`);
        } else if (dallimiI >= 1.0) {
            hasWarning = true;
            messages.push(`Asimetri e rrymës (Dallimi: ${dallimiI.toFixed(2)}A)`);
        }
    }

    // CT & cosφ
    const phis = [
        { name: 'L1', phi: phi1_rel, i: i1 },
        { name: 'L2', phi: phi2_rel, i: i2 },
        { name: 'L3', phi: phi3_rel, i: i3 }
    ];

    phis.forEach(p => {
        if (p.i < 0.1) {
            hasWarning = true;
            messages.push(`${p.name}: Rrymë shumë e vogël (${p.i.toFixed(2)}A)`);
        } else {
            if (Math.abs(p.phi) > 90) {
                hasError = true;
                messages.push(`${p.name}: CT i Kthyer mbrapsht! (Këndi: ${p.phi.toFixed(1)}°)`);
            }

            const pf = Math.cos(p.phi * Math.PI / 180);

            if (pf < 0.7) {
                hasError = true;
                messages.push(`${p.name}: Faktor fuqie shumë i ulët (${pf.toFixed(2)})`);
            } else if (pf < 0.9) {
                hasWarning = true;
                messages.push(`${p.name}: Faktor fuqie mesatar (${pf.toFixed(2)})`);
            }
        }
    });

    let status = 'ok';

    if (hasError) {
        status = 'error';
    } else if (hasWarning) {
        status = 'warning';
    }

    if (messages.length === 0) {
        messages.push("Gjendje e rregullt operimi.");
    }

    return { status, messages };
}

function setFilter(filterType) {
    currentStatusFilter = filterType;

    document.querySelectorAll('.f-btn').forEach(btn => {
        btn.classList.remove('active');
    });

    const btn = document.querySelector(
        `.f-${filterType === 'all'
            ? 'all'
            : filterType === 'error'
                ? 'err'
                : filterType === 'warning'
                    ? 'warn'
                    : 'ok'}`
    );

    if (btn) {
        btn.classList.add('active');
    }

    const descMap = {
        'all': 'Të gjitha rastet',
        'error': 'Vetëm Rastet me Gabime (Errors)',
        'warning': 'Vetëm Rastet me Paralajmërime (Warnings)',
        'ok': 'Vetëm Rastet e Rregullta (OK)'
    };

    document.getElementById('currentFilterLbl').textContent = descMap[filterType];

    aplikoFiltratKryesore();

    if (filteredIndices.length === 0) {
        alert("Nuk ka asnjë njehsor për këtë filtër!");
        setFilter('all');
        return;
    }

    let targetIdx = filteredIndices[0];

    if (filteredIndices.includes(currentRowIndex)) {
        targetIdx = currentRowIndex;
    }

    loadRow(targetIdx);
}

function prevRow() {
    let currPos = filteredIndices.indexOf(currentRowIndex);

    if (currPos > 0) {
        currPos--;
        loadRow(filteredIndices[currPos]);
    }
}

function nextRow() {
    let currPos = filteredIndices.indexOf(currentRowIndex);

    if (currPos < filteredIndices.length - 1) {
        currPos++;
        loadRow(filteredIndices[currPos]);
    }
}

function sliderChanged(val) {
    let pos = parseInt(val, 10) - 1;

    if (pos >= 0 && pos < filteredIndices.length) {
        loadRow(filteredIndices[pos]);
    }
}

function jumpToRow(val) {
    let pos = parseInt(val, 10) - 1;

    if (pos >= 0 && pos < filteredIndices.length) {
        loadRow(filteredIndices[pos]);
    } else {
        alert(`Numri duhet të jetë mes 1 dhe ${filteredIndices.length}`);
    }
}

function loadRow(index) {
    if (index < 0 || index >= excelData.length) return;

    currentRowIndex = index;

    let filteredPos = filteredIndices.indexOf(currentRowIndex);

    if (filteredPos === -1) {
        filteredPos = 0;
    }

    document.getElementById('rowSlider').value = filteredPos + 1;
    document.getElementById('manualRowInput').value = filteredPos + 1;
    document.getElementById('totalRows').textContent = filteredIndices.length;

    const row = excelData[currentRowIndex];
    currentRowData = row;

    // Përditëso grupin tarifor dhe konstantën aktuale.
    azhurnoVleratAktualeNeFiltra();

    const getVal = (idx) => Math.abs(parseFloat(row[originalHeaders[idx]]) || 0);

    const u1 = getVal(currentIDX.U1);
    const u2 = getVal(currentIDX.U2);
    const u3 = getVal(currentIDX.U3);

    const i1 = getVal(currentIDX.I1);
    const i2 = getVal(currentIDX.I2);
    const i3 = getVal(currentIDX.I3);

    const angU2 = parseAngle(row[originalHeaders[currentIDX.ANG_U2]], 120);
    const angU3 = parseAngle(row[originalHeaders[currentIDX.ANG_U3]], 240);

    const angI1_raw = parseAngle(row[originalHeaders[currentIDX.ANG_I1]], 0);
    const angI2_raw = parseAngle(row[originalHeaders[currentIDX.ANG_I2]], 0);
    const angI3_raw = parseAngle(row[originalHeaders[currentIDX.ANG_I3]], 0);

    let angI1_fromU1, angI2_fromU1, angI3_fromU1;

    if (currentIDX.anglesRelativeToU1) {
        angI1_fromU1 = angI1_raw;
        angI2_fromU1 = angI2_raw;
        angI3_fromU1 = angI3_raw;
    } else {
        angI1_fromU1 = angI1_raw;
        angI2_fromU1 = ((angI2_raw + angU2) % 360 + 360) % 360;
        angI3_fromU1 = ((angI3_raw + angU3) % 360 + 360) % 360;
    }

    document.getElementById('u1').value = u1.toFixed(2);
    document.getElementById('u2').value = u2.toFixed(2);
    document.getElementById('u3').value = u3.toFixed(2);

    document.getElementById('i1').value = i1.toFixed(2);
    document.getElementById('i2').value = i2.toFixed(2);
    document.getElementById('i3').value = i3.toFixed(2);

    document.getElementById('ang_u1_u2').value = angU2.toFixed(1);
    document.getElementById('ang_u1_u3').value = angU3.toFixed(1);

    document.getElementById('ang_i1').value = angI1_fromU1.toFixed(1);
    document.getElementById('ang_i2').value = angI2_fromU1.toFixed(1);
    document.getElementById('ang_i3').value = angI3_fromU1.toFixed(1);

    const serialVal = row[originalHeaders[currentIDX.SERIAL]] || '-';
    document.getElementById('lblNjehsori').textContent = serialVal;

    azhurnoTopBanner();
    perditesoManualisht();
}

function kerkoNjehsorin() {
    const query = document.getElementById('njehsoriInput').value.trim();

    if (!query) return;

    kerkoNgaBanner('njehsori', query);
}

function ndrroRrotullimin() {
    let u2 = parseFloat(document.getElementById('ang_u1_u2').value);
    let u3 = parseFloat(document.getElementById('ang_u1_u3').value);

    document.getElementById('ang_u1_u2').value = u3.toFixed(1);
    document.getElementById('ang_u1_u3').value = u2.toFixed(1);

    perditesoManualisht();
}

function perditesoManualisht() {
    vizato();
    kalkuloFuqine();
    diagnostikoRrjetin();
}

// DIAGRAMI VEKTORIAL (0° NË TË DJATHTË, CCW, FONTI INTER)
function vizato() {
    if (!canvas || !ctx) return;

    ctx.clearRect(0, 0, canvas.width, canvas.height);

    const cx = canvas.width / 2;
    const cy = canvas.height / 2;
    const radius = Math.min(cx, cy) - 38;

    // Rrathët bazë dhe rrjeti këndor ndihmës
    ctx.save();

    ctx.beginPath();
    ctx.arc(cx, cy, radius, 0, 2 * Math.PI);
    ctx.strokeStyle = '#dbe4ef';
    ctx.lineWidth = 1;
    ctx.stroke();

    ctx.beginPath();
    ctx.arc(cx, cy, radius * 0.5, 0, 2 * Math.PI);
    ctx.strokeStyle = '#e2e8f0';
    ctx.lineWidth = 0.9;
    ctx.stroke();

    // Vijat radiale shumë të lehta, në intervale prej 20°
    for (let deg = 0; deg < 360; deg += 20) {
        // Boshtet kryesore vizatohen veçmas më poshtë
        if (deg % 90 === 0) continue;

        const rad = (deg * Math.PI) / 180;
        const x = cx + radius * Math.cos(rad);
        const y = cy - radius * Math.sin(rad);

        ctx.beginPath();
        ctx.moveTo(cx, cy);
        ctx.lineTo(x, y);
        ctx.strokeStyle = 'rgba(148, 163, 184, 0.16)';
        ctx.lineWidth = 0.7;
        ctx.stroke();
    }

    // Boshtet X dhe Y (0°/180° dhe 90°/270°), pak më të theksuara
    ctx.beginPath();
    ctx.moveTo(cx - radius, cy);
    ctx.lineTo(cx + radius, cy);
    ctx.moveTo(cx, cy - radius);
    ctx.lineTo(cx, cy + radius);

    ctx.strokeStyle = 'rgba(100, 116, 139, 0.48)';
    ctx.lineWidth = 1.25;
    ctx.stroke();

    // Shkalla dhe shenjat e këndeve (çdo 10°)
    for (let deg = 0; deg < 360; deg += 10) {
        const rad = (deg * Math.PI) / 180;
        const isMajor = (deg % 30 === 0);
        const tickLen = isMajor ? 6 : 3;

        const x1 = cx + (radius - tickLen) * Math.cos(rad);
        const y1 = cy - (radius - tickLen) * Math.sin(rad);
        const x2 = cx + radius * Math.cos(rad);
        const y2 = cy - radius * Math.sin(rad);

        ctx.beginPath();
        ctx.moveTo(x1, y1);
        ctx.lineTo(x2, y2);
        ctx.strokeStyle = isMajor ? '#94a3b8' : '#cbd5e1';
        ctx.lineWidth = 1;
        ctx.stroke();

        const labelR = radius + 14;
        const lx = cx + labelR * Math.cos(rad);
        const ly = cy - labelR * Math.sin(rad);

        ctx.font = "9px 'Inter', sans-serif";
        ctx.fillStyle = '#94a3b8';
        ctx.textAlign = 'center';
        ctx.textBaseline = 'middle';
        ctx.fillText(deg.toString(), lx, ly);
    }

    ctx.restore();

    const u1Val = Math.abs(parseFloat(document.getElementById('u1').value) || 0);
    const u2Val = Math.abs(parseFloat(document.getElementById('u2').value) || 0);
    const u3Val = Math.abs(parseFloat(document.getElementById('u3').value) || 0);

    const i1Val = Math.abs(parseFloat(document.getElementById('i1').value) || 0);
    const i2Val = Math.abs(parseFloat(document.getElementById('i2').value) || 0);
    const i3Val = Math.abs(parseFloat(document.getElementById('i3').value) || 0);

    const angU1U2 = parseFloat(document.getElementById('ang_u1_u2').value) || 120;
    const angU1U3 = parseFloat(document.getElementById('ang_u1_u3').value) || 240;

    const angI1 = parseFloat(document.getElementById('ang_i1').value) || 0;
    const angI2 = parseFloat(document.getElementById('ang_i2').value) || 0;
    const angI3 = parseFloat(document.getElementById('ang_i3').value) || 0;

    const angU1 = 0;
    const angU2 = angU1U2;
    const angU3 = angU1U3;

    const rU = radius * 0.76;
    const rI = radius * 0.60;

    function vizatoVektor(
        angleDeg,
        length,
        color,
        lineWidth,
        labelText,
        labelBgColor,
        labelBorderColor,
        labelSideOffset = 0
    ) {
        const rad = (angleDeg * Math.PI) / 180;
        const x = cx + length * Math.cos(rad);
        const y = cy - length * Math.sin(rad);

        ctx.save();
        ctx.beginPath();
        ctx.moveTo(cx, cy);
        ctx.lineTo(x, y);
        ctx.strokeStyle = color;
        ctx.lineWidth = lineWidth;
        ctx.stroke();

        const arrowAngle = Math.atan2(y - cy, x - cx);
        const headLen = 9;

        ctx.beginPath();
        ctx.moveTo(x, y);
        ctx.lineTo(
            x - headLen * Math.cos(arrowAngle - Math.PI / 6),
            y - headLen * Math.sin(arrowAngle - Math.PI / 6)
        );
        ctx.lineTo(
            x - headLen * Math.cos(arrowAngle + Math.PI / 6),
            y - headLen * Math.sin(arrowAngle + Math.PI / 6)
        );
        ctx.closePath();
        ctx.fillStyle = color;
        ctx.fill();

        if (labelText) {
            const labelOffset = 18;

            // Zhvendosje e vogël anësore që etiketat U dhe I të mos mbivendosen
            const tx =
                x +
                labelOffset * Math.cos(rad) +
                Math.sin(rad) * labelSideOffset;

            const ty =
                y -
                labelOffset * Math.sin(rad) +
                Math.cos(rad) * labelSideOffset;

            ctx.font = "bold 11px 'Inter', sans-serif";
            ctx.textAlign = 'center';
            ctx.textBaseline = 'middle';

            const textWidth = ctx.measureText(labelText).width;
            const boxWidth = textWidth + 12;
            const boxHeight = 19;
            const boxX = tx - boxWidth / 2;
            const boxY = ty - boxHeight / 2;
            const cornerRadius = 5;

            // Sfond pastel i tejdukshëm dhe kornizë shumë e lehtë
            ctx.beginPath();

            if (typeof ctx.roundRect === 'function') {
                ctx.roundRect(boxX, boxY, boxWidth, boxHeight, cornerRadius);
            } else {
                ctx.rect(boxX, boxY, boxWidth, boxHeight);
            }

            ctx.fillStyle = labelBgColor;
            ctx.fill();

            ctx.strokeStyle = labelBorderColor;
            ctx.lineWidth = 0.7;
            ctx.stroke();

            ctx.fillStyle = color;
            ctx.fillText(labelText, tx, ty);
        }

        ctx.restore();
    }

    // Tensionet: sfond blu i lehtë; rrymat: sfond i kuq i lehtë
    const voltageLabelBg = 'rgba(219, 234, 254, 0.78)';
    const voltageLabelBorder = 'rgba(37, 99, 235, 0.22)';
    const currentLabelBg = 'rgba(254, 226, 226, 0.78)';
    const currentLabelBorder = 'rgba(220, 38, 38, 0.22)';

    if (u1Val > 0) {
        vizatoVektor(
            angU1, rU, '#2563eb', 2.2,
            `U1=${u1Val.toFixed(2)}V`,
            voltageLabelBg, voltageLabelBorder, -8
        );
    }

    if (u2Val > 0) {
        vizatoVektor(
            angU2, rU, '#2563eb', 2.2,
            `U2=${u2Val.toFixed(2)}V`,
            voltageLabelBg, voltageLabelBorder, -8
        );
    }

    if (u3Val > 0) {
        vizatoVektor(
            angU3, rU, '#2563eb', 2.2,
            `U3=${u3Val.toFixed(2)}V`,
            voltageLabelBg, voltageLabelBorder, -8
        );
    }

    if (i1Val > 0) {
        vizatoVektor(
            angI1, rI, '#dc2626', 2.2,
            `I1=${i1Val.toFixed(2)}A`,
            currentLabelBg, currentLabelBorder, 8
        );
    }

    if (i2Val > 0) {
        vizatoVektor(
            angI2, rI, '#dc2626', 2.2,
            `I2=${i2Val.toFixed(2)}A`,
            currentLabelBg, currentLabelBorder, 8
        );
    }

    if (i3Val > 0) {
        vizatoVektor(
            angI3, rI, '#dc2626', 2.2,
            `I3=${i3Val.toFixed(2)}A`,
            currentLabelBg, currentLabelBorder, 8
        );
    }
}
function kalkuloFuqine() {
    const u1 = Math.abs(parseFloat(document.getElementById('u1').value) || 0);
    const u2 = Math.abs(parseFloat(document.getElementById('u2').value) || 0);
    const u3 = Math.abs(parseFloat(document.getElementById('u3').value) || 0);

    const i1 = Math.abs(parseFloat(document.getElementById('i1').value) || 0);
    const i2 = Math.abs(parseFloat(document.getElementById('i2').value) || 0);
    const i3 = Math.abs(parseFloat(document.getElementById('i3').value) || 0);

    const angU2 = parseFloat(document.getElementById('ang_u1_u2').value) || 120;
    const angU3 = parseFloat(document.getElementById('ang_u1_u3').value) || 240;

    const angI1 = parseFloat(document.getElementById('ang_i1').value) || 0;
    const angI2 = parseFloat(document.getElementById('ang_i2').value) || 0;
    const angI3 = parseFloat(document.getElementById('ang_i3').value) || 0;

    const phi1 = getRelativeAngle(angI1, 0);
    const phi2 = getRelativeAngle(angI2, angU2);
    const phi3 = getRelativeAngle(angI3, angU3);

    const p1 = u1 * i1 * Math.cos(phi1 * Math.PI / 180);
    const p2 = u2 * i2 * Math.cos(phi2 * Math.PI / 180);
    const p3 = u3 * i3 * Math.cos(phi3 * Math.PI / 180);
    const pTot = (p1 + p2 + p3) / 1000;

    const q1 = u1 * i1 * Math.sin(phi1 * Math.PI / 180);
    const q2 = u2 * i2 * Math.sin(phi2 * Math.PI / 180);
    const q3 = u3 * i3 * Math.sin(phi3 * Math.PI / 180);
    const qTot = (q1 + q2 + q3) / 1000;

    const sTot = Math.sqrt(pTot * pTot + qTot * qTot);
    const pf = sTot > 0.001 ? Math.abs(pTot / sTot) : 1.0;

    document.getElementById('val_p').textContent = `${pTot.toFixed(2)} kW`;
    document.getElementById('val_q').textContent = `${qTot.toFixed(2)} kvar`;
    document.getElementById('val_s').textContent = `${sTot.toFixed(2)} kVA`;
    document.getElementById('val_pf').textContent = pf.toFixed(3);
}

function diagnostikoRrjetin() {
    const list = document.getElementById('alertsList');
    list.innerHTML = '';
    pdfDiagnostics = [];

    const u1 = Math.abs(parseFloat(document.getElementById('u1').value) || 0);
    const u2 = Math.abs(parseFloat(document.getElementById('u2').value) || 0);
    const u3 = Math.abs(parseFloat(document.getElementById('u3').value) || 0);

    const i1 = Math.abs(parseFloat(document.getElementById('i1').value) || 0);
    const i2 = Math.abs(parseFloat(document.getElementById('i2').value) || 0);
    const i3 = Math.abs(parseFloat(document.getElementById('i3').value) || 0);

    const angU2 = parseFloat(document.getElementById('ang_u1_u2').value) || 120;
    const angU3 = parseFloat(document.getElementById('ang_u1_u3').value) || 240;

    const angI1 = parseFloat(document.getElementById('ang_i1').value) || 0;
    const angI2 = parseFloat(document.getElementById('ang_i2').value) || 0;
    const angI3 = parseFloat(document.getElementById('ang_i3').value) || 0;

    const phi1 = getRelativeAngle(angI1, 0);
    const phi2 = getRelativeAngle(angI2, angU2);
    const phi3 = getRelativeAngle(angI3, angU3);

    const addAlert = (type, title, msg) => {
        const div = document.createElement('div');
        div.className = `alert-box alert-${type}`;

        const icon = type === 'ok' ? '✓' : type === 'warn' ? '⚠' : '✖';

        div.innerHTML = `
            <span class="icon">${icon}</span>
            <div class="alert-content">
                <strong>${title}</strong>
                <p>${msg}</p>
            </div>
        `;

        list.appendChild(div);
        pdfDiagnostics.push({ type, icon, title, msg });
    };

    const maxU = Math.max(u1, u2, u3);
    const minU = Math.min(u1, u2, u3);
    const dallimiU = maxU - minU;

    if (dallimiU > 15.0) {
        addAlert(
            'error',
            'HIGH VOLTAGE UNBALANCE',
            `Asimetri e lartë tensioni (dallimi: ${dallimiU.toFixed(2)}V).`
        );
    } else if (dallimiU >= 5.0) {
        addAlert(
            'warn',
            'VOLTAGE ASYMMETRY',
            `Dallim i lehtë tensioni (dallimi: ${dallimiU.toFixed(2)}V).`
        );
    } else {
        addAlert(
            'ok',
            'VOLTAGE SYMMETRY',
            `Tensionet e balancuara (dallimi: ${dallimiU.toFixed(2)}V).`
        );
    }

    const fazat = [
        { name: 'L1', i: i1, phi: phi1 },
        { name: 'L2', i: i2, phi: phi2 },
        { name: 'L3', i: i3, phi: phi3 }
    ];

    fazat.forEach(f => {
        if (f.i < 0.1) {
            addAlert(
                'warn',
                `NO CURRENT (${f.name})`,
                `Rryma shumë e vogël (${f.i.toFixed(2)}A) për matje të saktë këndi.`
            );
        } else {
            if (Math.abs(f.phi) > 90) {
                addAlert(
                    'error',
                    `CT REVERSED (${f.name})`,
                    `Këndi ${f.phi.toFixed(1)}° tregon se rryma po kthehet mbrapsht!`
                );
            }

            const pf = Math.cos(f.phi * Math.PI / 180);

            if (pf < 0.7) {
                addAlert(
                    'error',
                    `LOW POWER FACTOR (${f.name})`,
                    `Faktori i fuqisë shumë i ulët: ${pf.toFixed(2)}`
                );
            } else if (pf < 0.9) {
                addAlert(
                    'warn',
                    `SUB-OPTIMAL PF (${f.name})`,
                    `Faktori i fuqisë nën normalen: ${pf.toFixed(2)}`
                );
            } else {
                addAlert(
                    'ok',
                    `COSΦ (${f.name})`,
                    `Faktori i fuqisë normal: ${pf.toFixed(2)}`
                );
            }
        }
    });

    const maxI = Math.max(i1, i2, i3);
    const minI = Math.min(i1, i2, i3);
    const dallimiI = maxI - minI;

    if (maxI > 0.1) {
        if (dallimiI > 5.0) {
            addAlert(
                'error',
                'HEAVY CURRENT UNBALANCE',
                `Ngarkesë shumë e pabalancuar (dallimi: ${dallimiI.toFixed(2)}A).`
            );
        } else if (dallimiI >= 1.0) {
            addAlert(
                'warn',
                'DISBALANCED CURRENT',
                `Dallimi mes fazave: ${dallimiI.toFixed(2)}A.`
            );
        } else {
            addAlert(
                'ok',
                'CURRENT SYMMETRY',
                `Rrymat janë simetrike (dallimi: ${dallimiI.toFixed(2)}A).`
            );
        }
    }
}

function shkarkoPDF() {
    const { jsPDF } = window.jspdf;
    const doc = new jsPDF('p', 'mm', 'a4');

    doc.setFillColor(30, 41, 59);
    doc.rect(0, 0, 210, 24, 'F');

    doc.setTextColor(255, 255, 255);
    doc.setFontSize(14);
    doc.setFont('helvetica', 'bold');
    doc.text('RAPORT I MATJEVE ELEKTRIKE DHE DIAGNOSTIKIMIT', 14, 11);

    doc.setFontSize(9);
    doc.setFont('helvetica', 'normal');
    doc.setTextColor(203, 213, 225);
    doc.text('Sistemi i Analizës Vektoriale - Landis+Gyr', 14, 18);
    doc.text(`Data: ${new Date().toLocaleString('sq-AL')}`, 145, 18);

    let y = 32;

    const serial = document.getElementById('b_njehsori').value || '-';
    const kons = document.getElementById('b_konsumatori').value || '-';
    const dist = document.getElementById('b_distrikti').value || '-';
    const ts = document.getElementById('b_ts').value || '-';

    doc.setFontSize(10);
    doc.setTextColor(15, 23, 42);
    doc.setFont('helvetica', 'bold');
    doc.text('TË DHËNAT E NJEHSORIT DHE KONSUMATORIT:', 14, y);

    y += 6;

    doc.setFont('helvetica', 'normal');
    doc.setFontSize(9);

    doc.text(`Tipi: LG`, 14, y);
    doc.text(`Njehsori: ${serial}`, 55, y);
    doc.text(`Distrikti: ${dist}`, 120, y);

    y += 5;

    doc.text(`Konsumatori: ${kons}`, 14, y);
    doc.text(`Trafostacioni: ${ts}`, 120, y);

    y += 8;

    doc.setFillColor(241, 245, 249);
    doc.rect(14, y, 182, 7, 'F');

    doc.setFont('helvetica', 'bold');
    doc.text('Parametri', 20, y + 5);
    doc.text('Faza L1', 70, y + 5);
    doc.text('Faza L2', 115, y + 5);
    doc.text('Faza L3', 160, y + 5);

    y += 7;

    const u1 = document.getElementById('u1').value;
    const u2 = document.getElementById('u2').value;
    const u3 = document.getElementById('u3').value;

    const i1 = document.getElementById('i1').value;
    const i2 = document.getElementById('i2').value;
    const i3 = document.getElementById('i3').value;

    const angI1 = document.getElementById('ang_i1').value;
    const angI2 = document.getElementById('ang_i2').value;
    const angI3 = document.getElementById('ang_i3').value;

    doc.setFont('helvetica', 'normal');

    doc.text('Tensioni [V]:', 20, y + 5);
    doc.text(u1, 70, y + 5);
    doc.text(u2, 115, y + 5);
    doc.text(u3, 160, y + 5);

    y += 6;

    doc.text('Rryma [A]:', 20, y + 5);
    doc.text(i1, 70, y + 5);
    doc.text(i2, 115, y + 5);
    doc.text(i3, 160, y + 5);

    y += 6;

    doc.text('Këndi ndaj U1 [°]:', 20, y + 5);
    doc.text(angI1, 70, y + 5);
    doc.text(angI2, 115, y + 5);
    doc.text(angI3, 160, y + 5);

    y += 10;

    if (canvas) {
        const imgData = canvas.toDataURL('image/png');
        doc.addImage(imgData, 'PNG', 55, y, 100, 100);
        y += 106;
    }

    doc.setFont('helvetica', 'bold');
    doc.setFontSize(10);
    doc.text('REZULTATI I DIAGNOSTIKIMIT TË RRJETIT:', 14, y);

    y += 6;

    doc.setFontSize(8.5);

    pdfDiagnostics.forEach(d => {
        if (y > 280) {
            doc.addPage();
            y = 20;
        }

        if (d.type === 'error') {
            doc.setTextColor(185, 28, 28);
        } else if (d.type === 'warn') {
            doc.setTextColor(180, 83, 9);
        } else {
            doc.setTextColor(21, 128, 61);
        }

        doc.setFont('helvetica', 'bold');
        doc.text(`${d.icon} ${d.title}:`, 16, y);

        doc.setFont('helvetica', 'normal');
        doc.setTextColor(30, 41, 59);
        doc.text(d.msg, 65, y);

        y += 5;
    });

    doc.save(`Raport_${serial}_${new Date().toISOString().slice(0, 10)}.pdf`);
}

function eksportoExcelRaport() {
    if (!excelData || excelData.length === 0) {
        alert("Nuk ka të dhëna për eksportim!");
        return;
    }

    const exportRows = excelData.map((row, idx) => {
        const copy = { ...row };

        copy['Statusi_Analizuar'] = (rowStatuses[idx] || 'OK').toUpperCase();
        copy['Diagnostikimi'] = rowDiagnostics[idx] || '';

        return copy;
    });

    const ws = XLSX.utils.json_to_sheet(exportRows);
    const wb = XLSX.utils.book_new();

    XLSX.utils.book_append_sheet(wb, ws, "Analiza_Matjeve");

    XLSX.writeFile(
        wb,
        `Analiza_Matjeve_LG_${new Date().toISOString().slice(0, 10)}.xlsx`
    );
}
