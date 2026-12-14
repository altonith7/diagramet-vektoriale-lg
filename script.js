/**
 * Diagramet Vektoriale - Landis+Gyr (LG)
 * Përfshin: Boshtet x=0, y=0 pak më të theksuara, vija të holla çdo 20°,
 * dhe highlight me prapavijë të lehtë të tejdukshme te vlerat.
 */

// Gjendja globale e të dhënave
let allMeters = [];
let filteredMeters = [];
let currentIndex = 0;

// Filtrat aktivë
let currentStatusFilter = 'ALL';
let currentTarifFilter = 'ALL';
let currentConstFilter = 'ALL';
let currentSearchTerm = '';

// Nisja e aplikacionit
if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', initApp);
} else {
    initApp();
}

function initApp() {
    setupEventListeners();
    drawEmptyCanvas();
}

function setupEventListeners() {
    // Import Excel
    const fileInput = document.getElementById('excelFileInput');
    if (fileInput) {
        fileInput.addEventListener('change', handleExcelUpload);
    }

    // Filtrat e Statusit (Gjithsej, Gabime, Vërejtje, Rregullt)
    const pills = document.querySelectorAll('.stat-pill');
    pills.forEach(pill => {
        pill.addEventListener('click', (e) => {
            pills.forEach(p => p.classList.remove('active'));
            pill.classList.add('active');
            currentStatusFilter = pill.getAttribute('data-filter');
            applyFilters();
        });
    });

    // Kërkimi në Sidebar
    const searchInput = document.getElementById('sidebarSearch');
    if (searchInput) {
        searchInput.addEventListener('input', (e) => {
            currentSearchTerm = e.target.value.toLowerCase().trim();
            applyFilters();
        });
    }

    // Filtrat e Dropdowns në Banner
    const tarifSelect = document.getElementById('filterTarifGroup');
    if (tarifSelect) {
        tarifSelect.addEventListener('change', (e) => {
            currentTarifFilter = e.target.value;
            applyFilters();
        });
    }

    const constSelect = document.getElementById('filterConstant');
    if (constSelect) {
        constChangeHandler = (e) => {
            currentConstFilter = e.target.value;
            applyFilters();
        };
        constSelect.addEventListener('change', constChangeHandler);
    }

    // Navigimi me Njehsor (◄, ►, Input) në Banner
    const btnPrevMeter = document.getElementById('btnPrevMeter');
    const btnNextMeter = document.getElementById('btnNextMeter');
    const metaMeterInput = document.getElementById('metaMeterInput');

    if (btnPrevMeter) {
        btnPrevMeter.addEventListener('click', () => navigateRecord(currentIndex - 1));
    }
    if (btnNextMeter) {
        btnNextMeter.addEventListener('click', () => navigateRecord(currentIndex + 1));
    }
    if (metaMeterInput) {
        metaMeterInput.addEventListener('keydown', (e) => {
            if (e.key === 'Enter') {
                searchMeterDirectly(metaMeterInput.value.trim());
            }
        });
    }

    // Navigatori Slider në Panelin Qendror
    const recordSlider = document.getElementById('recordSlider');
    const sliderBtnPrev = document.getElementById('sliderBtnPrev');
    const sliderBtnNext = document.getElementById('sliderBtnNext');

    if (recordSlider) {
        recordSlider.addEventListener('input', (e) => {
            navigateRecord(parseInt(e.target.value, 10));
        });
    }
    if (sliderBtnPrev) {
        sliderBtnPrev.addEventListener('click', () => navigateRecord(currentIndex - 1));
    }
    if (sliderBtnNext) {
        sliderBtnNext.addEventListener('click', () => navigateRecord(currentIndex + 1));
    }

    // Eksportet
    const btnExportPDF = document.getElementById('btnExportPDF');
    const btnExportExcel = document.getElementById('btnExportExcel');

    if (btnExportPDF) {
        btnExportPDF.addEventListener('click', exportToPDF);
    }
    if (btnExportExcel) {
        btnExportExcel.addEventListener('click', exportToExcel);
    }
}

// ==========================================================================
// LEXIMI DHE PROCESIMI I EXCEL-IT
// ==========================================================================
function handleExcelUpload(e) {
    const file = e.target.files[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = function(evt) {
        try {
            const data = new Uint8Array(evt.target.result);
            const workbook = XLSX.read(data, { type: 'array' });
            const sheetName = workbook.SheetNames[0];
            const worksheet = workbook.Sheets[sheetName];
            
            const rows = XLSX.utils.sheet_to_json(worksheet, { header: 1, defval: '' });
            processRows(rows);
        } catch (err) {
            console.error("Gabim gjatë leximit të Excel:", err);
            alert("Gabim gjatë leximit të skedarit Excel. Sigurohuni që formati është i saktë.");
        }
    };
    reader.readAsArrayBuffer(file);
}

function processRows(rows) {
    if (!rows || rows.length < 2) {
        alert("Skedari nuk përmban të dhëna të mjaftueshme.");
        return;
    }

    let headerRowIdx = -1;
    for (let i = 0; i < Math.min(10, rows.length); i++) {
        const rowStr = rows[i].map(c => String(c).toUpperCase()).join(' ');
        if (rowStr.includes('NJEHSORI') || rowStr.includes('SERIAL') || rowStr.includes('KONSUMATORI') || rowStr.includes('U1') || rowStr.includes('32.7.0')) {
            headerRowIdx = i;
            break;
        }
    }

    if (headerRowIdx === -1) {
        headerRowIdx = 0;
    }

    const headers = rows[headerRowIdx].map(h => String(h).trim());
    const headerUpper = headers.map(h => h.toUpperCase());

    const hasNeutralCurrent = headerUpper.some(h => 
        h.includes('91.7.0') || 
        h.includes('IN') || 
        h.includes('I_N') || 
        h.includes('NEUT')
    );
    const fileFormat = hasNeutralCurrent ? 'ME_LN' : 'PA_LN';

    function findCol(keywords) {
        for (let kw of keywords) {
            const kwUp = kw.toUpperCase();
            const idx = headerUpper.findIndex(h => h.includes(kwUp));
            if (idx !== -1) return idx;
        }
        return -1;
    }

    const colIdx = {
        district: findCol(['DISTRIKTI', 'RAJONI']),
        meterNumber: findCol(['NJEHSORI', 'NR_NJEHSORIT', 'SERIAL', 'METER']),
        shifra: findCol(['SHIFRA', 'KODI_KONSUMATORIT', 'ID_KONSUMATORIT']),
        customer: findCol(['KONSUMATORI', 'EMRI_KONSUMATORIT', 'EMRI']),
        address: findCol(['ADRESA', 'VENDBANIMI']),
        tsName: findCol(['TRAFO', 'EMRI_I_TS', 'TS', 'STACIONI']),
        tarifGroup: findCol(['TARIF', 'GR_TARIF', 'GRUPI']),
        constant: findCol(['KONSTANTA', 'CONST', 'K']),

        // Tensionet dhe Këndet
        u1: findCol(['32.7.0', 'U1', 'VOLTAGE_1']),
        u2: findCol(['52.7.0', 'U2', 'VOLTAGE_2']),
        u3: findCol(['72.7.0', 'U3', 'VOLTAGE_3']),
        angU1: findCol(['ANGLE_U1', 'KENDI_U1', 'ANG_U1']),
        angU2: findCol(['ANGLE_U2', 'KENDI_U2', 'ANG_U2']),
        angU3: findCol(['ANGLE_U3', 'KENDI_U3', 'ANG_U3']),

        // Rrymat dhe Këndet
        i1: findCol(['31.7.0', 'I1', 'CURRENT_1']),
        i2: findCol(['51.7.0', 'I2', 'CURRENT_2']),
        i3: findCol(['71.7.0', 'I3', 'CURRENT_3']),
        inCurrent: findCol(['91.7.0', 'IN', 'CURRENT_N', 'NEUTRAL']),
        angI1: findCol(['ANGLE_I1', 'KENDI_I1', 'ANG_I1', '81.7.4']),
        angI2: findCol(['ANGLE_I2', 'KENDI_I2', 'ANG_I2', '81.7.15']),
        angI3: findCol(['ANGLE_I3', 'KENDI_I3', 'ANG_I3', '81.7.26']),

        // Fuqitë dhe cosφ
        cosPhi: findCol(['13.7.0', 'PF', 'COS_PHI', 'FAKTORI']),
        pActive: findCol(['1.7.0', 'P_AKTIVE', 'ACTIVE_POWER', 'P']),
        qReactive: findCol(['3.7.0', 'Q_REAKTIVE', 'REACTIVE_POWER', 'Q']),
        sApparent: findCol(['9.7.0', 'S_NAENNAINEN', 'APPARENT_POWER', 'S'])
    };

    allMeters = [];
    let uniqueTarifs = new Set();
    let uniqueConsts = new Set();

    for (let r = headerRowIdx + 1; r < rows.length; r++) {
        const row = rows[r];
        if (!row || row.length === 0) continue;

        const meterNum = colIdx.meterNumber !== -1 ? String(row[colIdx.meterNumber] || '').trim() : '';
        const customer = colIdx.customer !== -1 ? String(row[colIdx.customer] || '').trim() : '';

        if (!meterNum && !customer) continue;

        function getNum(idx) {
            if (idx === -1 || row[idx] === undefined || row[idx] === '') return 0;
            let valStr = String(row[idx]).replace(',', '.').trim();
            let parsed = parseFloat(valStr);
            return isNaN(parsed) ? 0 : Math.abs(parsed);
        }

        function getAngle(idx, defaultVal = 0) {
            if (idx === -1 || row[idx] === undefined || row[idx] === '') return defaultVal;
            let valStr = String(row[idx]).replace(',', '.').trim();
            let parsed = parseFloat(valStr);
            return isNaN(parsed) ? defaultVal : parsed;
        }

        const u1 = getNum(colIdx.u1);
        const u2 = getNum(colIdx.u2);
        const u3 = getNum(colIdx.u3);

        let angU1 = getAngle(colIdx.angU1, 0);
        let angU2 = getAngle(colIdx.angU2, 240);
        let angU3 = getAngle(colIdx.angU3, 120);

        const i1 = getNum(colIdx.i1);
        const i2 = getNum(colIdx.i2);
        const i3 = getNum(colIdx.i3);
        const inVal = colIdx.inCurrent !== -1 ? getNum(colIdx.inCurrent) : 0;

        let angI1 = getAngle(colIdx.angI1, 0);
        let angI2 = getAngle(colIdx.angI2, 240);
        let angI3 = getAngle(colIdx.angI3, 120);

        if (fileFormat === 'PA_LN') {
            angI2 = ((angI2 + angU2) % 360 + 360) % 360;
            angI3 = ((angI3 + angU3) % 360 + 360) % 360;
        }

        const district = colIdx.district !== -1 ? String(row[colIdx.district] || '').trim() : '-';
        const shifra = colIdx.shifra !== -1 ? String(row[colIdx.shifra] || '').trim() : '-';
        const address = colIdx.address !== -1 ? String(row[colIdx.address] || '').trim() : '-';
        const tsName = colIdx.tsName !== -1 ? String(row[colIdx.tsName] || '').trim() : '-';
        const tarifGroup = colIdx.tarifGroup !== -1 ? String(row[colIdx.tarifGroup] || '').trim() : '-';
        const constant = colIdx.constant !== -1 ? String(row[colIdx.constant] || '').trim() : '-';

        if (tarifGroup && tarifGroup !== '-') uniqueTarifs.add(tarifGroup);
        if (constant && constant !== '-') uniqueConsts.add(constant);

        const cosPhi = colIdx.cosPhi !== -1 ? getNum(colIdx.cosPhi) : 1.0;
        const pActive = colIdx.pActive !== -1 ? getNum(colIdx.pActive) : 0;
        const qReactive = colIdx.qReactive !== -1 ? getNum(colIdx.qReactive) : 0;
        const sApparent = colIdx.sApparent !== -1 ? getNum(colIdx.sApparent) : 0;

        const record = {
            id: allMeters.length + 1,
            district,
            meterNumber: meterNum || `NJEHSORI-${allMeters.length + 1}`,
            shifra,
            customer: customer || 'E Panjohur',
            address,
            tsName,
            tarifGroup,
            constant,
            u1, u2, u3,
            angU1, angU2, angU3,
            i1, i2, i3,
            inVal,
            angI1, angI2, angI3,
            cosPhi,
            pActive, qReactive, sApparent,
            fileFormat
        };

        record.diagnosis = runDiagnostics(record);
        allMeters.push(record);
    }

    populateDropdowns(Array.from(uniqueTarifs), Array.from(uniqueConsts));
    applyFilters();
}

// ==========================================================================
// DIAGNOZA AUTOMATIKE
// ==========================================================================
function runDiagnostics(m) {
    const issues = [];
    let status = 'OK';

    // 1. Tensionet
    const maxU = Math.max(m.u1, m.u2, m.u3);
    const minU = Math.min(m.u1, m.u2, m.u3);
    const diffU = maxU - minU;

    if (maxU > 10) {
        if (diffU > 15) {
            issues.push({ text: `Asimetri e rëndë e tensioneve (dallimi ${diffU.toFixed(1)}V > 15V)`, type: 'ERROR' });
            status = 'ERROR';
        } else if (diffU >= 5) {
            issues.push({ text: `Dallim tensionesh fazore (${diffU.toFixed(1)}V midis fazave)`, type: 'WARNING' });
            if (status !== 'ERROR') status = 'WARNING';
        }
    } else {
        issues.push({ text: 'Tensionet janë afër zeros ose mungojnë', type: 'ERROR' });
        status = 'ERROR';
    }

    // 2. Rrymat dhe CT Reversed
    const maxI = Math.max(m.i1, m.i2, m.i3);
    const minI = Math.min(m.i1, m.i2, m.i3);
    const diffI = maxI - minI;

    function checkPhaseCT(uAng, iAng, phaseName, iVal) {
        if (iVal < 0.1) {
            issues.push({ text: `Rrymë e ulët në ${phaseName} (${iVal.toFixed(2)}A < 0.1A)`, type: 'WARNING' });
            if (status !== 'ERROR') status = 'WARNING';
            return;
        }
        let diff = (iAng - uAng) % 360;
        if (diff > 180) diff -= 360;
        if (diff < -180) diff += 360;

        if (Math.abs(diff) > 90) {
            issues.push({ text: `CT i kthyer mbrapsht në ${phaseName} (këndi relativ: ${diff.toFixed(1)}°)`, type: 'ERROR' });
            status = 'ERROR';
        }
    }

    checkPhaseCT(m.angU1, m.angI1, 'Faza 1 (L1)', m.i1);
    checkPhaseCT(m.angU2, m.angI2, 'Faza 2 (L2)', m.i2);
    checkPhaseCT(m.angU3, m.angI3, 'Faza 3 (L3)', m.i3);

    if (maxI > 0.1) {
        if (diffI > 5) {
            issues.push({ text: `Asimetri e theksuar e rrymave (dallimi ${diffI.toFixed(2)}A > 5A)`, type: 'ERROR' });
            status = 'ERROR';
        } else if (diffI >= 1) {
            issues.push({ text: `Ngarkesë e paekuilibruar midis fazave (dallimi ${diffI.toFixed(2)}A)`, type: 'WARNING' });
            if (status !== 'ERROR') status = 'WARNING';
        }
    }

    // 3. Faktori i Fuqisë (cosφ)
    if (m.cosPhi < 0.70 && maxI >= 0.1) {
        issues.push({ text: `Faktori i fuqisë tepër i ulët (cosφ = ${m.cosPhi.toFixed(2)} < 0.70)`, type: 'ERROR' });
        status = 'ERROR';
    } else if (m.cosPhi < 0.90 && maxI >= 0.1) {
        issues.push({ text: `Faktori i fuqisë nën nivelin optimal (cosφ = ${m.cosPhi.toFixed(2)} < 0.90)`, type: 'WARNING' });
        if (status !== 'ERROR') status = 'WARNING';
    }

    if (issues.length === 0) {
        issues.push({ text: 'Të gjithë parametrat elektrikë janë brenda normave optimale.', type: 'OK' });
    }

    return { status, issues };
}

// ==========================================================================
// FILTRIMI DHE NAVIGIMI
// ==========================================================================
function populateDropdowns(tarifs, consts) {
    const selTarif = document.getElementById('filterTarifGroup');
    const selConst = document.getElementById('filterConstant');

    if (selTarif) {
        selTarif.innerHTML = '<option value="ALL">Të gjitha</option>';
        tarifs.sort().forEach(t => {
            selTarif.innerHTML += `<option value="${t}">${t}</option>`;
        });
    }

    if (selConst) {
        selConst.innerHTML = '<option value="ALL">Të gjitha</option>';
        consts.sort().forEach(c => {
            selConst.innerHTML += `<option value="${c}">${c}</option>`;
        });
    }
}

function applyFilters() {
    filteredMeters = allMeters.filter(m => {
        if (currentStatusFilter !== 'ALL' && m.diagnosis.status !== currentStatusFilter) {
            return false;
        }
        if (currentTarifFilter !== 'ALL' && m.tarifGroup !== currentTarifFilter) {
            return false;
        }
        if (currentConstFilter !== 'ALL' && m.constant !== currentConstFilter) {
            return false;
        }
        if (currentSearchTerm) {
            const meterMatch = m.meterNumber.toLowerCase().includes(currentSearchTerm);
            const custMatch = m.customer.toLowerCase().includes(currentSearchTerm);
            if (!meterMatch && !custMatch) return false;
        }
        return true;
    });

    updateCounters();
    renderSidebarTable();

    if (filteredMeters.length > 0) {
        if (currentIndex >= filteredMeters.length) {
            currentIndex = 0;
        }
        selectRecord(currentIndex);
    } else {
        currentIndex = 0;
        clearDetails();
        drawEmptyCanvas();
    }
}

function updateCounters() {
    const countAll = allMeters.length;
    const countError = allMeters.filter(m => m.diagnosis.status === 'ERROR').length;
    const countWarning = allMeters.filter(m => m.diagnosis.status === 'WARNING').length;
    const countOk = allMeters.filter(m => m.diagnosis.status === 'OK').length;

    document.getElementById('countAll').innerText = countAll;
    document.getElementById('countError').innerText = countError;
    document.getElementById('countWarning').innerText = countWarning;
    document.getElementById('countOk').innerText = countOk;
}

function renderSidebarTable() {
    const tbody = document.getElementById('meterTableBody');
    if (!tbody) return;

    if (filteredMeters.length === 0) {
        tbody.innerHTML = '<tr><td colspan="4" class="no-data">Nuk u gjet asnjë rekord me filtrat e zgjedhur.</td></tr>';
        return;
    }

    let html = '';
    const maxRows = Math.min(filteredMeters.length, 500);
    for (let i = 0; i < maxRows; i++) {
        const m = filteredMeters[i];
        const isSelected = i === currentIndex ? 'selected' : '';
        const tagClass = m.diagnosis.status === 'OK' ? 'tag-ok' : (m.diagnosis.status === 'WARNING' ? 'tag-warning' : 'tag-error');

        html += `
            <tr class="${isSelected}" onclick="selectRecord(${i})">
                <td style="color:#94a3b8;">${i + 1}</td>
                <td class="bold-val">${m.meterNumber}</td>
                <td title="${m.customer}">${m.customer}</td>
                <td style="text-align: center;"><span class="table-status-tag ${tagClass}"></span></td>
            </tr>
        `;
    }

    if (filteredMeters.length > 500) {
        html += `<tr><td colspan="4" style="text-align:center; color:#64748b; font-size:11px;">...dhe ${filteredMeters.length - 500} rekorde të tjera</td></tr>`;
    }

    tbody.innerHTML = html;
}

function navigateRecord(newIndex) {
    if (filteredMeters.length === 0) return;
    if (newIndex < 0) newIndex = filteredMeters.length - 1;
    if (newIndex >= filteredMeters.length) newIndex = 0;
    selectRecord(newIndex);
}

function selectRecord(index) {
    if (!filteredMeters[index]) return;
    currentIndex = index;

    const rows = document.querySelectorAll('#meterTableBody tr');
    rows.forEach((r, idx) => {
        if (idx === index) r.classList.add('selected');
        else r.classList.remove('selected');
    });

    const m = filteredMeters[currentIndex];
    populateDetails(m);
    drawVectorDiagram(m);
}

function searchMeterDirectly(query) {
    if (!query) return;
    const cleanQ = query.toLowerCase();
    const foundIdx = filteredMeters.findIndex(m => m.meterNumber.toLowerCase().includes(cleanQ));
    if (foundIdx !== -1) {
        selectRecord(foundIdx);
    } else {
        alert(`Njehsori me numër "${query}" nuk u gjet në listën e filtruar.`);
    }
}

// ==========================================================================
// SHFAQJA E DETAJEVE NË UI
// ==========================================================================
function populateDetails(m) {
    document.getElementById('metaDistrict').innerText = m.district || '-';
    document.getElementById('metaMeterInput').value = m.meterNumber || '';
    document.getElementById('metaShifra').innerText = m.shifra || '-';
    document.getElementById('metaCustomer').innerText = m.customer || '-';
    document.getElementById('metaCustomer').title = m.customer || '-';
    document.getElementById('metaAddress').innerText = m.address || '-';
    document.getElementById('metaAddress').title = m.address || '-';
    document.getElementById('metaTS').innerText = m.tsName || '-';
    document.getElementById('metaTS').title = m.tsName || '-';

    document.getElementById('badgeMeterNumber').innerText = m.meterNumber;
    const slider = document.getElementById('recordSlider');
    slider.disabled = false;
    slider.min = 0;
    slider.max = filteredMeters.length - 1;
    slider.value = currentIndex;
    document.getElementById('currentPositionIndicator').innerText = `${currentIndex + 1} / ${filteredMeters.length}`;

    document.getElementById('valU1').innerText = `${m.u1.toFixed(1)} V`;
    document.getElementById('valU2').innerText = `${m.u2.toFixed(1)} V`;
    document.getElementById('valU3').innerText = `${m.u3.toFixed(1)} V`;
    document.getElementById('angU1').innerText = `${m.angU1.toFixed(1)}°`;
    document.getElementById('angU2').innerText = `${m.angU2.toFixed(1)}°`;
    document.getElementById('angU3').innerText = `${m.angU3.toFixed(1)}°`;

    document.getElementById('valI1').innerText = `${m.i1.toFixed(2)} A`;
    document.getElementById('valI2').innerText = `${m.i2.toFixed(2)} A`;
    document.getElementById('valI3').innerText = `${m.i3.toFixed(2)} A`;
    document.getElementById('angI1').innerText = `${m.angI1.toFixed(1)}°`;
    document.getElementById('angI2').innerText = `${m.angI2.toFixed(1)}°`;
    document.getElementById('angI3').innerText = `${m.angI3.toFixed(1)}°`;

    document.getElementById('valIn').innerText = `${m.inVal.toFixed(2)} A`;
    document.getElementById('valCosPhi').innerText = m.cosPhi.toFixed(2);

    document.getElementById('valActivePower').innerText = `${m.pActive.toFixed(1)} kW`;
    document.getElementById('valReactivePower').innerText = `${m.qReactive.toFixed(1)} kvar`;
    document.getElementById('valApparentPower').innerText = `${m.sApparent.toFixed(1)} kVA`;

    const dot = document.getElementById('diagStatusDot');
    const mainText = document.getElementById('diagStatusMain');
    const issuesList = document.getElementById('diagIssuesList');

    issuesList.innerHTML = '';
    if (m.diagnosis.status === 'OK') {
        dot.style.background = '#10b981';
        mainText.innerText = 'Gjendje e Rregullt';
        mainText.style.color = '#047857';
    } else if (m.diagnosis.status === 'WARNING') {
        dot.style.background = '#f59e0b';
        mainText.innerText = 'Vërejtje Teknike';
        mainText.style.color = '#b45309';
    } else {
        dot.style.background = '#ef4444';
        mainText.innerText = 'Gabim / Problem Kritik';
        mainText.style.color = '#b91c1c';
    }

    m.diagnosis.issues.forEach(iss => {
        const li = document.createElement('li');
        li.innerText = iss.text;
        if (iss.type === 'ERROR') li.className = 'diag-error';
        else if (iss.type === 'WARNING') li.className = 'diag-warning';
        else li.className = 'diag-ok';
        issuesList.appendChild(li);
    });
}

function clearDetails() {
    document.getElementById('metaDistrict').innerText = '-';
    document.getElementById('metaMeterInput').value = '';
    document.getElementById('metaShifra').innerText = '-';
    document.getElementById('metaCustomer').innerText = '-';
    document.getElementById('metaAddress').innerText = '-';
    document.getElementById('metaTS').innerText = '-';
    document.getElementById('badgeMeterNumber').innerText = '-';

    const slider = document.getElementById('recordSlider');
    slider.disabled = true;
    slider.value = 0;
    document.getElementById('currentPositionIndicator').innerText = '0 / 0';

    ['valU1', 'valU2', 'valU3', 'valI1', 'valI2', 'valI3', 'valIn', 'valCosPhi', 'valActivePower', 'valReactivePower', 'valApparentPower'].forEach(id => {
        const el = document.getElementById(id);
        if (el) el.innerText = '-';
    });

    ['angU1', 'angU2', 'angU3', 'angI1', 'angI2', 'angI3'].forEach(id => {
        const el = document.getElementById(id);
        if (el) el.innerText = '0.0°';
    });

    document.getElementById('diagStatusDot').style.background = '#94a3b8';
    document.getElementById('diagStatusMain').innerText = 'Nuk ka të dhëna';
    document.getElementById('diagStatusMain').style.color = '#1e293b';
    document.getElementById('diagIssuesList').innerHTML = '<li>Ngarkoni të dhënat për të filluar analizën teknike.</li>';
}

// ==========================================================================
// VIZATIMI I DIAGRAMIT VEKTORIAL SIPAS SPECIFIKIMEVE TË REJA
// ==========================================================================

// Funksion i sigurt për badge highlight me prapavijë të lehtë të tejdukshme
function drawHighlightBadge(ctx, text, x, y, textColor, bgColor, borderColor) {
    ctx.save();
    ctx.font = 'bold 11px Inter, sans-serif';
    const textWidth = ctx.measureText(text).width;
    const paddingX = 6;
    const paddingY = 3;
    const badgeW = textWidth + paddingX * 2;
    const badgeH = 18;
    const bx = x - badgeW / 2;
    const by = y - badgeH / 2;
    const radius = 4;

    // Kuti e rrumbullakosur e sigurt pa ctx.roundRect
    ctx.beginPath();
    ctx.moveTo(bx + radius, by);
    ctx.lineTo(bx + badgeW - radius, by);
    ctx.quadraticCurveTo(bx + badgeW, by, bx + badgeW, by + radius);
    ctx.lineTo(bx + badgeW, by + badgeH - radius);
    ctx.quadraticCurveTo(bx + badgeW, by + badgeH, bx + badgeW - radius, by + badgeH);
    ctx.lineTo(bx + radius, by + badgeH);
    ctx.quadraticCurveTo(bx, by + badgeH, bx, by + badgeH - radius);
    ctx.lineTo(bx, by + radius);
    ctx.quadraticCurveTo(bx, by, bx + radius, by);
    ctx.closePath();

    // Prapavijë e lehtë e tejdukshme
    ctx.fillStyle = bgColor;
    ctx.fill();

    // Kornizë e lehtë
    ctx.strokeStyle = borderColor;
    ctx.lineWidth = 0.9;
    ctx.stroke();

    // Teksti
    ctx.fillStyle = textColor;
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';
    ctx.fillText(text, x, y + 0.5);
    ctx.restore();
}

function drawEmptyCanvas() {
    const canvas = document.getElementById('vectorCanvas');
    if (!canvas) return;
    const ctx = canvas.getContext('2d');
    
    ctx.clearRect(0, 0, canvas.width, canvas.height);
    const cx = canvas.width / 2;
    const cy = canvas.height / 2;
    const maxRadius = 195;

    // 1. Vija radiale shumë shumë të holla çdo 20° (vërehen tepër pak)
    ctx.save();
    ctx.lineWidth = 0.5;
    ctx.strokeStyle = 'rgba(148, 163, 184, 0.20)';
    for (let deg = 0; deg < 360; deg += 20) {
        if (deg % 90 === 0) continue; // Boshtet x=0 dhe y=0 vizatohen të theksuara veçmas
        const rad = (deg * Math.PI) / 180;
        ctx.beginPath();
        ctx.moveTo(cx, cy);
        ctx.lineTo(cx + maxRadius * Math.cos(rad), cy - maxRadius * Math.sin(rad));
        ctx.stroke();
    }
    ctx.restore();

    // 2. Rrathtë koncentrikë standardë
    ctx.strokeStyle = '#f1f5f9';
    ctx.lineWidth = 1.1;
    [50, 100, 150, maxRadius].forEach((r, idx) => {
        ctx.beginPath();
        ctx.arc(cx, cy, r, 0, 2 * Math.PI);
        ctx.strokeStyle = idx === 3 ? '#cbd5e1' : '#e2e8f0';
        ctx.stroke();
    });

    // 3. Boshtet x=0 dhe y=0 pak më të theksuara (jo shumë shumë të trasha)
    ctx.save();
    ctx.beginPath();
    ctx.moveTo(cx - maxRadius, cy);
    ctx.lineTo(cx + maxRadius, cy);
    ctx.moveTo(cx, cy - maxRadius);
    ctx.lineTo(cx, cy + maxRadius);
    ctx.strokeStyle = '#64748b';
    ctx.lineWidth = 1.3;
    ctx.stroke();
    ctx.restore();

    // 4. Shkallët e këndeve
    ctx.fillStyle = '#64748b';
    ctx.font = '10px Inter, sans-serif';
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';

    for (let deg = 0; deg < 360; deg += 30) {
        const rad = (deg * Math.PI) / 180;
        const tx = cx + (maxRadius + 15) * Math.cos(rad);
        const ty = cy - (maxRadius + 15) * Math.sin(rad);
        ctx.fillText(`${deg}°`, tx, ty);
    }
}

function drawVectorDiagram(m) {
    const canvas = document.getElementById('vectorCanvas');
    if (!canvas) return;
    const ctx = canvas.getContext('2d');

    ctx.clearRect(0, 0, canvas.width, canvas.height);
    const cx = canvas.width / 2;
    const cy = canvas.height / 2;
    const maxRadius = 195;

    // 1. Vija radiale shumë shumë të holla çdo 20° (vërehen tepër pak)
    ctx.save();
    ctx.lineWidth = 0.5;
    ctx.strokeStyle = 'rgba(148, 163, 184, 0.20)';
    for (let deg = 0; deg < 360; deg += 20) {
        if (deg % 90 === 0) continue; // Boshtet x=0 dhe y=0 vizatohen veç
        const rad = (deg * Math.PI) / 180;
        ctx.beginPath();
        ctx.moveTo(cx, cy);
        ctx.lineTo(cx + maxRadius * Math.cos(rad), cy - maxRadius * Math.sin(rad));
        ctx.stroke();
    }
    ctx.restore();

    // 2. Rrathtë koncentrikë
    [50, 100, 150, maxRadius].forEach((r, idx) => {
        ctx.beginPath();
        ctx.arc(cx, cy, r, 0, 2 * Math.PI);
        ctx.strokeStyle = idx === 3 ? '#cbd5e1' : '#f1f5f9';
        ctx.lineWidth = 1.1;
        ctx.stroke();
    });

    // 3. Boshtet x=0 dhe y=0 pak më të theksuara (jo shumë shumë të trasha)
    ctx.save();
    ctx.beginPath();
    ctx.moveTo(cx - maxRadius, cy);
    ctx.lineTo(cx + maxRadius, cy);
    ctx.moveTo(cx, cy - maxRadius);
    ctx.lineTo(cx, cy + maxRadius);
    ctx.strokeStyle = '#64748b';
    ctx.lineWidth = 1.3;
    ctx.stroke();
    ctx.restore();

    // 4. Shënimi i gradëve
    ctx.fillStyle = '#64748b';
    ctx.font = '10px Inter, sans-serif';
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';

    for (let deg = 0; deg < 360; deg += 30) {
        const rad = (deg * Math.PI) / 180;
        const tx = cx + (maxRadius + 15) * Math.cos(rad);
        const ty = cy - (maxRadius + 15) * Math.sin(rad);
        ctx.fillText(`${deg}°`, tx, ty);
    }

    // 5. Shkallëzimi i vektorëve
    const maxVoltage = Math.max(m.u1, m.u2, m.u3, 240);
    const maxCurrent = Math.max(m.i1, m.i2, m.i3, m.inVal, 5);

    function getVoltageLen(v) {
        return (v / maxVoltage) * (maxRadius - 20);
    }

    function getCurrentLen(i) {
        return (i / maxCurrent) * (maxRadius - 28);
    }

    // Funksion ndihmës për vizatimin e vektorit me shigjetë
    function drawArrow(angDeg, length, color, isDashed = false) {
        const rad = (angDeg * Math.PI) / 180;
        const ex = cx + length * Math.cos(rad);
        const ey = cy - length * Math.sin(rad);

        ctx.save();
        ctx.beginPath();
        if (isDashed) ctx.setLineDash([5, 3]);
        ctx.moveTo(cx, cy);
        ctx.lineTo(ex, ey);
        ctx.strokeStyle = color;
        ctx.lineWidth = 2.2;
        ctx.stroke();
        ctx.restore();

        // Koka e shigjetës
        const headLen = 9;
        const arrowAngle = Math.atan2(cy - ey, ex - cx);
        ctx.fillStyle = color;
        ctx.beginPath();
        ctx.moveTo(ex, ey);
        ctx.lineTo(
            ex - headLen * Math.cos(arrowAngle - Math.PI / 7),
            ey + headLen * Math.sin(arrowAngle - Math.PI / 7)
        );
        ctx.lineTo(
            ex - headLen * Math.cos(arrowAngle + Math.PI / 7),
            ey + headLen * Math.sin(arrowAngle + Math.PI / 7)
        );
        ctx.closePath();
        ctx.fill();

        return { ex, ey, rad };
    }

    // 6. Vizatimi i Tensioneve (me Highlight Badge të tejdukshëm)
    // U1
    if (m.u1 > 0) {
        const p = drawArrow(m.angU1, getVoltageLen(m.u1), '#ef4444', false);
        const lx = Math.max(30, Math.min(canvas.width - 30, p.ex + 20 * Math.cos(p.rad)));
        const ly = Math.max(16, Math.min(canvas.height - 16, p.ey - 20 * Math.sin(p.rad)));
        drawHighlightBadge(ctx, `U1 (${m.u1.toFixed(0)}V)`, lx, ly, '#b91c1c', 'rgba(254, 242, 242, 0.88)', 'rgba(239, 68, 68, 0.35)');
    }

    // U2
    if (m.u2 > 0) {
        const p = drawArrow(m.angU2, getVoltageLen(m.u2), '#16a34a', false);
        const lx = Math.max(30, Math.min(canvas.width - 30, p.ex + 20 * Math.cos(p.rad)));
        const ly = Math.max(16, Math.min(canvas.height - 16, p.ey - 20 * Math.sin(p.rad)));
        drawHighlightBadge(ctx, `U2 (${m.u2.toFixed(0)}V)`, lx, ly, '#15803d', 'rgba(240, 253, 244, 0.88)', 'rgba(22, 163, 74, 0.35)');
    }

    // U3
    if (m.u3 > 0) {
        const p = drawArrow(m.angU3, getVoltageLen(m.u3), '#2563eb', false);
        const lx = Math.max(30, Math.min(canvas.width - 30, p.ex + 20 * Math.cos(p.rad)));
        const ly = Math.max(16, Math.min(canvas.height - 16, p.ey - 20 * Math.sin(p.rad)));
        drawHighlightBadge(ctx, `U3 (${m.u3.toFixed(0)}V)`, lx, ly, '#1d4ed8', 'rgba(239, 246, 255, 0.88)', 'rgba(37, 99, 235, 0.35)');
    }

    // 7. Vizatimi i Rrymave (me Highlight Badge të tejdukshëm)
    // I1
    if (m.i1 > 0.05) {
        const p = drawArrow(m.angI1, getCurrentLen(m.i1), '#dc2626', true);
        const lx = Math.max(30, Math.min(canvas.width - 30, p.ex + 18 * Math.cos(p.rad)));
        const ly = Math.max(16, Math.min(canvas.height - 16, p.ey - 18 * Math.sin(p.rad)));
        drawHighlightBadge(ctx, `I1 (${m.i1.toFixed(1)}A)`, lx, ly, '#991b1b', 'rgba(254, 242, 242, 0.88)', 'rgba(220, 38, 38, 0.35)');
    }

    // I2
    if (m.i2 > 0.05) {
        const p = drawArrow(m.angI2, getCurrentLen(m.i2), '#15803d', true);
        const lx = Math.max(30, Math.min(canvas.width - 30, p.ex + 18 * Math.cos(p.rad)));
        const ly = Math.max(16, Math.min(canvas.height - 16, p.ey - 18 * Math.sin(p.rad)));
        drawHighlightBadge(ctx, `I2 (${m.i2.toFixed(1)}A)`, lx, ly, '#166534', 'rgba(240, 253, 244, 0.88)', 'rgba(21, 128, 61, 0.35)');
    }

    // I3
    if (m.i3 > 0.05) {
        const p = drawArrow(m.angI3, getCurrentLen(m.i3), '#1d4ed8', true);
        const lx = Math.max(30, Math.min(canvas.width - 30, p.ex + 18 * Math.cos(p.rad)));
        const ly = Math.max(16, Math.min(canvas.height - 16, p.ey - 18 * Math.sin(p.rad)));
        drawHighlightBadge(ctx, `I3 (${m.i3.toFixed(1)}A)`, lx, ly, '#1e40af', 'rgba(239, 246, 255, 0.88)', 'rgba(29, 78, 216, 0.35)');
    }

    // Pika qendrore
    ctx.beginPath();
    ctx.arc(cx, cy, 3.5, 0, 2 * Math.PI);
    ctx.fillStyle = '#0f172a';
    ctx.fill();
}

// ==========================================================================
// EKSPORTI NË PDF
// ==========================================================================
function exportToPDF() {
    if (filteredMeters.length === 0 || !filteredMeters[currentIndex]) {
        alert("Nuk ka të dhëna për të eksportuar.");
        return;
    }

    const { jsPDF } = window.jspdf;
    const doc = new jsPDF('p', 'mm', 'a4');
    const m = filteredMeters[currentIndex];

    doc.setFillColor(2, 132, 199);
    doc.rect(0, 0, 210, 20, 'F');
    doc.setFont("helvetica", "bold");
    doc.setFontSize(14);
    doc.setTextColor(255, 255, 255);
    doc.text("RAPORTI I DIAGNOZËS VEKTORIALE - LANDIS+GYR", 14, 13);

    doc.setFontSize(9);
    doc.text(`Data: ${new Date().toLocaleDateString('sq-AL')}`, 170, 13);

    doc.setFont("helvetica", "normal");
    doc.setFontSize(9);
    doc.setTextColor(30, 41, 59);

    let startY = 28;
    const leftX = 14;
    const midX = 80;
    const rightX = 145;

    doc.setFont("helvetica", "bold");
    doc.text("DISTRIKTI:", leftX, startY);
    doc.text("KONSUMATORI:", midX, startY);
    doc.text("NJEHSORI:", rightX, startY);

    doc.setFont("helvetica", "normal");
    doc.text(String(m.district || '-'), leftX, startY + 5);
    doc.text(String(m.customer || '-'), midX, startY + 5);
    doc.text(String(m.meterNumber || '-'), rightX, startY + 5);

    startY += 12;
    doc.setFont("helvetica", "bold");
    doc.text("SHIFRA KONS.:", leftX, startY);
    doc.text("ADRESA / TS:", midX, startY);
    doc.text("KONSTANTA / GR.:", rightX, startY);

    doc.setFont("helvetica", "normal");
    doc.text(String(m.shifra || '-'), leftX, startY + 5);
    doc.text(`${m.address || '-'} / ${m.tsName || '-'}`, midX, startY + 5);
    doc.text(`${m.constant || '-'} / ${m.tarifGroup || '-'}`, rightX, startY + 5);

    const canvas = document.getElementById('vectorCanvas');
    if (canvas) {
        const imgData = canvas.toDataURL("image/png");
        doc.addImage(imgData, 'PNG', 45, 52, 120, 105);
    }

    startY = 164;
    doc.setFillColor(241, 245, 249);
    doc.rect(14, startY, 182, 38, 'F');
    doc.setDrawColor(203, 213, 225);
    doc.rect(14, startY, 182, 38, 'S');

    doc.setFont("helvetica", "bold");
    doc.setFontSize(10);
    doc.setTextColor(15, 23, 42);
    doc.text("VLERAT E MATURA ELEKTRIKE", 18, startY + 6);

    doc.setFontSize(8.5);
    doc.text(`U1: ${m.u1.toFixed(1)} V  (${m.angU1.toFixed(1)}°)`, 18, startY + 14);
    doc.text(`U2: ${m.u2.toFixed(1)} V  (${m.angU2.toFixed(1)}°)`, 80, startY + 14);
    doc.text(`U3: ${m.u3.toFixed(1)} V  (${m.angU3.toFixed(1)}°)`, 142, startY + 14);

    doc.text(`I1: ${m.i1.toFixed(2)} A  (${m.angI1.toFixed(1)}°)`, 18, startY + 22);
    doc.text(`I2: ${m.i2.toFixed(2)} A  (${m.angI2.toFixed(1)}°)`, 80, startY + 22);
    doc.text(`I3: ${m.i3.toFixed(2)} A  (${m.angI3.toFixed(1)}°)`, 142, startY + 22);

    doc.text(`In: ${m.inVal.toFixed(2)} A`, 18, startY + 30);
    doc.text(`cos φ: ${m.cosPhi.toFixed(2)}`, 65, startY + 30);
    doc.text(`P: ${m.pActive.toFixed(1)} kW`, 110, startY + 30);
    doc.text(`Q: ${m.qReactive.toFixed(1)} kvar`, 150, startY + 30);

    startY = 208;
    doc.setFont("helvetica", "bold");
    doc.setFontSize(10);
    doc.text("DIAGNOZA AUTOMATIKE DHE REKOMANDIMET", 14, startY);

    startY += 5;
    doc.setFont("helvetica", "normal");
    doc.setFontSize(8.5);

    m.diagnosis.issues.forEach(iss => {
        if (iss.type === 'ERROR') doc.setTextColor(220, 38, 38);
        else if (iss.type === 'WARNING') doc.setTextColor(180, 83, 9);
        else doc.setTextColor(21, 128, 61);

        doc.text(`•  ${iss.text}`, 16, startY);
        startY += 5;
    });

    doc.save(`Raport_LG_${m.meterNumber}.pdf`);
}

// ==========================================================================
// EKSPORTI NË EXCEL
// ==========================================================================
function exportToExcel() {
    if (filteredMeters.length === 0) {
        alert("Nuk ka të dhëna për të eksportuar.");
        return;
    }

    const exportRows = filteredMeters.map((m, idx) => ({
        "Nr.": idx + 1,
        "Distrikti": m.district,
        "Njehsori": m.meterNumber,
        "Shifra": m.shifra,
        "Konsumatori": m.customer,
        "Adresa": m.address,
        "Trafo Stacioni": m.tsName,
        "Gr. Tarifor": m.tarifGroup,
        "Konstanta": m.constant,
        "U1 (V)": m.u1,
        "Këndi U1 (°)": m.angU1,
        "U2 (V)": m.u2,
        "Këndi U2 (°)": m.angU2,
        "U3 (V)": m.u3,
        "Këndi U3 (°)": m.angU3,
        "I1 (A)": m.i1,
        "Këndi I1 (°)": m.angI1,
        "I2 (A)": m.i2,
        "Këndi I2 (°)": m.angI2,
        "I3 (A)": m.i3,
        "Këndi I3 (°)": m.angI3,
        "In (A)": m.inVal,
        "cos φ": m.cosPhi,
        "P (kW)": m.pActive,
        "Q (kvar)": m.qReactive,
        "S (kVA)": m.sApparent,
        "Statusi": m.diagnosis.status,
        "Diagnoza": m.diagnosis.issues.map(i => i.text).join(' | ')
    }));

    const worksheet = XLSX.utils.json_to_sheet(exportRows);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "Njehsorët");

    XLSX.writeFile(workbook, `Analiza_Njehsorëve_LG_${new Date().toISOString().slice(0, 10)}.xlsx`);
}
