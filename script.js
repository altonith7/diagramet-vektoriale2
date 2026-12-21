// ======================================================
// KONFIGURIMET E KOLONAVE PËR DY FORMATET
// ======================================================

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


// ======================================================
// KONFIGURIMET SIPAS TIPIT TË NJEHSORIT
// ======================================================

const METER_TYPE_CONFIGS = {
    'E570': {
        angleReference: 'PHASE'
    }
};


// ======================================================
// VARIABLAT GLOBALE
// ======================================================

let excelData = [];
let currentRowIndex = 0;

let headers = [];
let originalHeaders = [];

let rowStatuses = [];
let rowComments = [];
let rowDiagnostics = [];

let filteredIndices = [];

let currentStatusFilter = 'all';

let selectedGrupi = 'ALL';
let selectedKonstanta = 'ALL';

let commentColIdx = -1;

let currentRowData = {};

let pdfDiagnostics = [];

let currentFormat = 'PA_LN';
let currentIDX = FORMAT_CONFIGS['PA_LN'];

// Para importimit tipi shfaqet si '-'.
let currentMeterType = '-';

// Modaliteti fillestar i krahasimit.
let currentAngleReference = 'U1';

let canvas, ctx;


// ======================================================
// INICIALIZIMI PAS NGARKIMIT TË DOM-it
// ======================================================

document.addEventListener('DOMContentLoaded', function () {

    canvas = document.getElementById('vektorCanvas');

    if (canvas) {
        ctx = canvas.getContext('2d');
    }

    inicializoBannerSearch();

    azhurnoTopBanner();

    perditesoManualisht();

});


// ======================================================
// INICIALIZIMI I FUSHAVE TË KËRKIMIT
// ======================================================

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


// ======================================================
// MBUSHJA E DROPDOWN-AVE NGA EXCEL
// ======================================================

function populloDropdowns() {

    const grupiSelect = document.getElementById('b_grupi_select');
    const konstantaSelect = document.getElementById('b_konstanta_select');

    const grupeSet = new Set();
    const konstanteSet = new Set();

    excelData.forEach(row => {

        const gVal = getRowValue(row, ['grupi', 'tarifor']);

        if (gVal && gVal !== '-') {
            grupeSet.add(String(gVal).trim());
        }

        const kVal = getRowValue(row, ['konstant']);

        if (kVal && kVal !== '-') {
            konstanteSet.add(String(kVal).trim());
        }

    });


    // GRUPI TARIFOR

    grupiSelect.innerHTML =
        '<option value="ALL">- Të gjitha -</option>';

    Array.from(grupeSet).sort().forEach(g => {

        const opt = document.createElement('option');

        opt.value = g;

        opt.textContent = g;

        grupiSelect.appendChild(opt);

    });


    // KONSTANTA

    konstantaSelect.innerHTML =
        '<option value="ALL">- Të gjitha -</option>';

    Array.from(konstanteSet)
        .sort((a, b) => (parseFloat(a) || 0) - (parseFloat(b) || 0))
        .forEach(k => {

            const opt = document.createElement('option');

            opt.value = k;

            opt.textContent = k;

            konstantaSelect.appendChild(opt);

        });


    // Shfaq vlerat aktuale poshtë dropdown-eve.

    azhurnoVleratAktualeNeFiltra();

}


// ======================================================
// PËRDITËSIMI I GRUPIT TARIFOR DHE KONSTANTËS AKTUALE
// ======================================================

function azhurnoVleratAktualeNeFiltra() {

    const grupiInfo = document.getElementById('currentGrupiInfo');

    const konstantaInfo = document.getElementById('currentKonstantaInfo');


    const grupiAktual = String(
        getRowValue(currentRowData, ['grupi', 'tarifor']) || '-'
    ).trim();

    const konstantaAktuale = String(
        getRowValue(currentRowData, ['konstant']) || '-'
    ).trim();


    // SHFAQJA E GRUPIT TARIFOR

    if (grupiInfo) {

        grupiInfo.textContent =
            `Gr. tarifor: ${grupiAktual || '-'}`;

    }


    // SHFAQJA E KONSTANTËS

    if (konstantaInfo) {

        konstantaInfo.textContent =
            `Konstanta: ${konstantaAktuale || '-'}`;

    }


    // RUAJTJA E FILTRAVE AKTIVË

    const grupiSelect = document.getElementById('b_grupi_select');

    const konstantaSelect = document.getElementById('b_konstanta_select');


    if (
        grupiSelect &&
        Array.from(grupiSelect.options).some(o => o.value === selectedGrupi)
    ) {

        grupiSelect.value = selectedGrupi;

    }


    if (
        konstantaSelect &&
        Array.from(konstantaSelect.options).some(o => o.value === selectedKonstanta)
    ) {

        konstantaSelect.value = selectedKonstanta;

    }

}


// ======================================================
// FILTRI I BANNER-IT
// ======================================================

function filtriBannerNdryshoi() {

    selectedGrupi =
        document.getElementById('b_grupi_select').value;

    selectedKonstanta =
        document.getElementById('b_konstanta_select').value;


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


// ======================================================
// LOGJIKA QENDRORE E FILTRIMIT
// STATUS + GRUP + KONSTANTË
// ======================================================

function aplikoFiltratKryesore() {

    filteredIndices = [];

    excelData.forEach((row, idx) => {

        const matchesStatus = (
            currentStatusFilter === 'all' ||
            rowStatuses[idx] === currentStatusFilter
        );


        const rGrupi = String(
            getRowValue(row, ['grupi', 'tarifor']) || ''
        ).trim();

        const matchesGrupi = (
            selectedGrupi === 'ALL' ||
            rGrupi === selectedGrupi
        );


        const rKonst = String(
            getRowValue(row, ['konstant']) || ''
        ).trim();

        const matchesKonst = (
            selectedKonstanta === 'ALL' ||
            rKonst === selectedKonstanta
        );


        if (matchesStatus && matchesGrupi && matchesKonst) {

            filteredIndices.push(idx);

        }

    });


    const slider = document.getElementById('rowSlider');

    slider.max = Math.max(1, filteredIndices.length);

    document.getElementById('totalRows').textContent =
        filteredIndices.length;

}


// ======================================================
// MARRJA E VLERAVE NGA RRESHTI I EXCEL-IT
// ======================================================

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


// ======================================================
// KËRKIMI NGA BANNER-I
// ======================================================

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

        'njehsori': [
            'njehsor',
            'meter',
            'serial',
            'pa pajisjes'
        ],

        'distrikti': ['distrikt'],

        'shifra': ['shifra'],

        'konsumatori': [
            'konsumator',
            'emri'
        ],

        'adresa': [
            'adresa',
            'lokacioni'
        ],

        'ts': [
            'emri i ts',
            'ts',
            'trafostacion'
        ]

    };


    const keywords = fieldKeywords[fieldName] || [fieldName];


    function getVal(rowObj) {

        if (fieldName === 'njehsori') {

            if (
                currentIDX &&
                rowObj[originalHeaders[currentIDX.SERIAL]] !== undefined
            ) {

                return String(
                    rowObj[originalHeaders[currentIDX.SERIAL]]
                );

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
                `U gjet njehsori në rreshtin ${foundIdx + 1}, ` +
                `por nuk përfshihet në filtrat aktivë.\n\n` +
                `A dëshironi të hiqni filtrat për ta shfaqur?`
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


// ======================================================
// PËRDITËSIMI I BANNER-IT
// ======================================================

function azhurnoTopBanner() {

    const typeEl = document.getElementById('b_tipi');

    if (typeEl) {
        typeEl.textContent = currentMeterType;
    }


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


    setVal(
        'b_distrikti',
        getRowValue(currentRowData, ['distrikt'])
    );


    let njehVal = '-';


    if (
        currentIDX &&
        currentRowData &&
        currentRowData[originalHeaders[currentIDX.SERIAL]] !== undefined
    ) {

        njehVal =
            currentRowData[originalHeaders[currentIDX.SERIAL]];

    } else {

        njehVal = getRowValue(
            currentRowData,
            ['njehsor', 'meter', 'serial', 'pa pajisjes']
        );

    }


    setVal('b_njehsori', njehVal);


    // Vendos numrin e njehsorit edhe mbi diagramin rrethor.

    const badgeEl = document.getElementById('badgeMeterNumber');

    if (badgeEl) {
        badgeEl.textContent = njehVal;
    }


    setVal(
        'b_shifra',
        getRowValue(currentRowData, ['shifra'])
    );

    setVal(
        'b_konsumatori',
        getRowValue(currentRowData, ['konsumator', 'emri'])
    );

    setVal(
        'b_adresa',
        getRowValue(currentRowData, ['adresa', 'lokacioni'])
    );

    setVal(
        'b_ts',
        getRowValue(currentRowData, ['emri i ts', 'ts', 'trafostacion'])
    );

}


// ======================================================
// DETEKTIMI I FORMATIT TË EXCEL-IT
// ======================================================

function detektoFormat(headerArr) {

    const hasLN = headerArr.some(h => {

        const s = String(h).toLowerCase();

        return (
            s.includes('91.7.0') ||
            (s.includes('rryma') && s.includes('ln'))
        );

    });

    return hasLN ? 'ME_LN' : 'PA_LN';

}


// ======================================================
// FUNKSIONET E KËNDEVE
// ======================================================

function parseAngle(val, def = 0) {

    if (
        val === undefined ||
        val === null ||
        val === ''
    ) {
        return def;
    }

    let n = parseFloat(val);

    return isNaN(n) ? def : n;

}


function getRelativeAngle(angI, angU) {

    let diff = angI - angU;

    while (diff > 180) diff -= 360;

    while (diff < -180) diff += 360;

    return diff;

}


// Normalizimi për paraqitje: këndi negativ shfaqet në formatin 0–360°.

function normalizoKendin(angle) {

    return ((angle % 360) + 360) % 360;

}


// ======================================================
// NXJERRJA E TIPIT NGA EMRI I FAJLLIT
// ======================================================

function nxirrTipinNgaEmri(fileName) {

    const paPrapashtese = String(fileName || '')
        .replace(/\.[^.]+$/, '')
        .trim();

    const pjesaPare = paPrapashtese
        .split(/\s*[-–—]\s*/)[0]
        .trim();

    return pjesaPare || '-';

}


// ======================================================
// CAKTIMI I TIPIT DHE MËNYRËS SË KRAHASIMIT
// ======================================================

function caktoTipinENjehsorit(fileName) {

    currentMeterType = nxirrTipinNgaEmri(fileName);

    const typeConfig =
        METER_TYPE_CONFIGS[currentMeterType.toUpperCase()];

    currentAngleReference = typeConfig
        ? typeConfig.angleReference
        : 'U1';


    const labels = currentAngleReference === 'PHASE'
        ? ['U1-I1', 'U2-I2', 'U3-I3']
        : ['U1-I1', 'U1-I2', 'U1-I3'];


    const labelIds = [
        'ang_i1_label',
        'ang_i2_label',
        'ang_i3_label'
    ];

    labelIds.forEach((id, index) => {

        const el = document.getElementById(id);

        if (el) {
            el.textContent = labels[index];
        }

    });


    const typeEl = document.getElementById('b_tipi');

    if (typeEl) {
        typeEl.textContent = currentMeterType;
    }

}


// ======================================================
// KTHIMI I KËNDEVE TË EXCEL-IT NË KËNDE ABSOLUTE
// ======================================================

function merrKendetAbsoluteTeRrymave(
    angI1Raw,
    angI2Raw,
    angI3Raw,
    angU2,
    angU3
) {

    if (currentIDX.anglesRelativeToU1) {

        return [

            normalizoKendin(angI1Raw),

            normalizoKendin(angI2Raw),

            normalizoKendin(angI3Raw)

        ];

    }


    // Në formatin PA_LN, këndet e fazave 2 dhe 3
    // janë relative ndaj tensioneve përkatëse.

    return [

        normalizoKendin(angI1Raw),

        normalizoKendin(angI2Raw + angU2),

        normalizoKendin(angI3Raw + angU3)

    ];

}


// ======================================================
// KËNDET QË SHFAQEN NË FUSHAT INPUT
// ======================================================

function merrKendetPerFushat(
    kendetAbsolute,
    angU2,
    angU3
) {

    if (currentAngleReference === 'PHASE') {

        return [

            normalizoKendin(kendetAbsolute[0]),

            normalizoKendin(kendetAbsolute[1] - angU2),

            normalizoKendin(kendetAbsolute[2] - angU3)

        ];

    }


    return kendetAbsolute.map(normalizoKendin);

}


// ======================================================
// KTHIMI I KËNDEVE TË INPUT-EVE NË KËNDE ABSOLUTE
// ======================================================

function merrKendetAbsoluteNgaFushat(
    kendetNeFusha,
    angU2,
    angU3
) {

    if (currentAngleReference === 'PHASE') {

        return [

            normalizoKendin(kendetNeFusha[0]),

            normalizoKendin(kendetNeFusha[1] + angU2),

            normalizoKendin(kendetNeFusha[2] + angU3)

        ];

    }


    return kendetNeFusha.map(normalizoKendin);

}


// ======================================================
// KËNDET E PËRDORURA PËR DIAGNOSTIKIM
// ======================================================

function merrKendetPerDiagnostikim(
    kendetAbsolute,
    angU2,
    angU3
) {

    if (currentAngleReference === 'PHASE') {

        return [

            getRelativeAngle(kendetAbsolute[0], 0),

            getRelativeAngle(kendetAbsolute[1], angU2),

            getRelativeAngle(kendetAbsolute[2], angU3)

        ];

    }


    return [

        getRelativeAngle(kendetAbsolute[0], 0),

        getRelativeAngle(kendetAbsolute[1], 0),

        getRelativeAngle(kendetAbsolute[2], 0)

    ];

}


// ======================================================
// KËNDET REALE PËR LLOGARITJEN P/Q
// GJITHMONË KRAHASOHEN ME TENSIONIN E FAZËS PËRKATËSE
// ======================================================

function merrKendetPerFuqine(
    kendetAbsolute,
    angU2,
    angU3
) {

    return [

        getRelativeAngle(kendetAbsolute[0], 0),

        getRelativeAngle(kendetAbsolute[1], angU2),

        getRelativeAngle(kendetAbsolute[2], angU3)

    ];

}


// ======================================================
// LEXIMI I SKEDARIT EXCEL
// ======================================================

const excelFileInput = document.getElementById('excelFile');

if (excelFileInput) {

    excelFileInput.addEventListener('change', function (e) {

        const file = e.target.files[0];

        if (!file) return;


        // Tipi merret nga pjesa e parë e emrit të fajllit.

        caktoTipinENjehsorit(file.name);


        const reader = new FileReader();

        reader.onload = function (evt) {

            const data = new Uint8Array(evt.target.result);

            const workbook = XLSX.read(
                data,
                { type: 'array' }
            );

            const sheet = workbook.Sheets[
                workbook.SheetNames[0]
            ];


            const rawData = XLSX.utils.sheet_to_json(
                sheet,
                { header: 1 }
            );

            if (rawData.length < 2) {

                alert("Skedari nuk përmban të dhëna!");

                return;

            }


            originalHeaders = rawData[0];

            headers = originalHeaders.map(
                h => String(h || '').trim()
            );


            currentFormat = detektoFormat(headers);

            currentIDX = FORMAT_CONFIGS[currentFormat];


            excelData = XLSX.utils.sheet_to_json(sheet);

            rowComments = new Array(excelData.length).fill('');

            rowDiagnostics = new Array(excelData.length).fill('');


            komentoKolonen();

            klasifikoTeGjitha();

            populloDropdowns();


            document.getElementById('navControls').style.display =
                'block';


            currentStatusFilter = 'all';

            selectedGrupi = 'ALL';

            selectedKonstanta = 'ALL';


            aplikoFiltratKryesore();


            if (excelData.length > 0) {
                loadRow(0);
            }

        };


        reader.readAsArrayBuffer(file);

    });

}


// ======================================================
// GJETJA E KOLONËS SË KOMENTEVE
// ======================================================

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


// ======================================================
// KLASIFIKIMI I TË GJITHA RRESHTAVE
// ======================================================

function klasifikoTeGjitha() {

    rowStatuses = [];

    const counts = {
        error: 0,
        warning: 0,
        ok: 0
    };


    excelData.forEach((row, idx) => {

        const res = klasifikoDetajuar(row);

        rowStatuses.push(res.status);

        rowDiagnostics[idx] = res.messages.join(' | ');

        counts[res.status]++;

    });


    document.getElementById('cnt_all').textContent =
        excelData.length;

    document.getElementById('cnt_err').textContent =
        counts.error;

    document.getElementById('cnt_warn').textContent =
        counts.warning;

    document.getElementById('cnt_ok').textContent =
        counts.ok;

}


// ======================================================
// KLASIFIKIMI I NJË RRESHTI
// ======================================================

function klasifikoDetajuar(row) {

    const getVal = (idx) => Math.abs(
        parseFloat(row[originalHeaders[idx]]) || 0
    );


    const u1 = getVal(currentIDX.U1);

    const u2 = getVal(currentIDX.U2);

    const u3 = getVal(currentIDX.U3);


    const i1 = getVal(currentIDX.I1);

    const i2 = getVal(currentIDX.I2);

    const i3 = getVal(currentIDX.I3);


    const angU2 = parseAngle(
        row[originalHeaders[currentIDX.ANG_U2]],
        120
    );

    const angU3 = parseAngle(
        row[originalHeaders[currentIDX.ANG_U3]],
        240
    );


    const angI1_raw = parseAngle(
        row[originalHeaders[currentIDX.ANG_I1]],
        0
    );

    const angI2_raw = parseAngle(
        row[originalHeaders[currentIDX.ANG_I2]],
        0
    );

    const angI3_raw = parseAngle(
        row[originalHeaders[currentIDX.ANG_I3]],
        0
    );


    const kendetAbsolute = merrKendetAbsoluteTeRrymave(
        angI1_raw,
        angI2_raw,
        angI3_raw,
        angU2,
        angU3
    );


    const [
        phi1_rel,
        phi2_rel,
        phi3_rel
    ] = merrKendetPerDiagnostikim(
        kendetAbsolute,
        angU2,
        angU3
    );


    const messages = [];

    let hasError = false;

    let hasWarning = false;


    // TENSIONI

    const maxU = Math.max(u1, u2, u3);

    const minU = Math.min(u1, u2, u3);

    const dallimiU = maxU - minU;


    if (dallimiU > 15.0) {

        hasError = true;

        messages.push(
            `Asimetri e lartë tensioni (Dallimi: ${dallimiU.toFixed(1)}V)`
        );

    } else if (dallimiU >= 5.0) {

        hasWarning = true;

        messages.push(
            `Asimetri e lehtë tensioni (Dallimi: ${dallimiU.toFixed(1)}V)`
        );

    }


    // RRYMA

    const maxI = Math.max(i1, i2, i3);

    const minI = Math.min(i1, i2, i3);

    const dallimiI = maxI - minI;


    if (maxI > 0.1) {

        if (dallimiI > 5.0) {

            hasError = true;

            messages.push(
                `Asimetri e theksuar rryme (Dallimi: ${dallimiI.toFixed(2)}A)`
            );

        } else if (dallimiI >= 1.0) {

            hasWarning = true;

            messages.push(
                `Asimetri e rrymës (Dallimi: ${dallimiI.toFixed(2)}A)`
            );

        }

    }


    // CT DHE cosφ

    const phis = [

        { name: 'L1', phi: phi1_rel, i: i1 },

        { name: 'L2', phi: phi2_rel, i: i2 },

        { name: 'L3', phi: phi3_rel, i: i3 }

    ];


    phis.forEach(p => {

        if (p.i < 0.1) {

            hasWarning = true;

            messages.push(
                `${p.name}: Rrymë shumë e vogël (${p.i.toFixed(2)}A)`
            );

        } else {

            if (Math.abs(p.phi) > 90) {

                hasError = true;

                messages.push(
                    `${p.name}: CT i Kthyer mbrapsht! (Këndi: ${p.phi.toFixed(1)}°)`
                );

            }


            const pf = Math.cos(p.phi * Math.PI / 180);


            if (pf < 0.7) {

                hasError = true;

                messages.push(
                    `${p.name}: Faktor fuqie shumë i ulët (${pf.toFixed(2)})`
                );

            } else if (pf < 0.9) {

                hasWarning = true;

                messages.push(
                    `${p.name}: Faktor fuqie mesatar (${pf.toFixed(2)})`
                );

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


    return {
        status,
        messages
    };

}


// ======================================================
// FILTRIMI SIPAS STATUSIT
// ======================================================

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


    document.getElementById('currentFilterLbl').textContent =
        descMap[filterType];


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


// ======================================================
// NAVIGIMI PARAPRAK
// ======================================================

function prevRow() {

    let currPos = filteredIndices.indexOf(currentRowIndex);

    if (currPos > 0) {

        currPos--;

        loadRow(filteredIndices[currPos]);

    }

}


// ======================================================
// NAVIGIMI PASUES
// ======================================================

function nextRow() {

    let currPos = filteredIndices.indexOf(currentRowIndex);

    if (currPos < filteredIndices.length - 1) {

        currPos++;

        loadRow(filteredIndices[currPos]);

    }

}


// ======================================================
// NAVIGIMI ME SLIDER
// ======================================================

function sliderChanged(val) {

    let pos = parseInt(val, 10) - 1;

    if (pos >= 0 && pos < filteredIndices.length) {

        loadRow(filteredIndices[pos]);

    }

}


// ======================================================
// KALIMI NË NJË RRESHT TË CAKTUAR
// ======================================================

function jumpToRow(val) {

    let pos = parseInt(val, 10) - 1;

    if (pos >= 0 && pos < filteredIndices.length) {

        loadRow(filteredIndices[pos]);

    } else {

        alert(
            `Numri duhet të jetë mes 1 dhe ${filteredIndices.length}`
        );

    }

}


// ======================================================
// NGARKIMI I NJË RRESHTI NGA EXCEL
// ======================================================

function loadRow(index) {

    if (index < 0 || index >= excelData.length) return;


    currentRowIndex = index;


    let filteredPos = filteredIndices.indexOf(currentRowIndex);

    if (filteredPos === -1) {
        filteredPos = 0;
    }


    document.getElementById('rowSlider').value =
        filteredPos + 1;

    document.getElementById('manualRowInput').value =
        filteredPos + 1;

    document.getElementById('totalRows').textContent =
        filteredIndices.length;


    const row = excelData[currentRowIndex];

    currentRowData = row;


    // Përditëso grupin tarifor dhe konstantën aktuale poshtë dropdown-eve.

    azhurnoVleratAktualeNeFiltra();


    const getVal = (idx) => Math.abs(
        parseFloat(row[originalHeaders[idx]]) || 0
    );


    const u1 = getVal(currentIDX.U1);

    const u2 = getVal(currentIDX.U2);

    const u3 = getVal(currentIDX.U3);


    const i1 = getVal(currentIDX.I1);

    const i2 = getVal(currentIDX.I2);

    const i3 = getVal(currentIDX.I3);


    const angU2 = parseAngle(
        row[originalHeaders[currentIDX.ANG_U2]],
        120
    );

    const angU3 = parseAngle(
        row[originalHeaders[currentIDX.ANG_U3]],
        240
    );


    const angI1_raw = parseAngle(
        row[originalHeaders[currentIDX.ANG_I1]],
        0
    );

    const angI2_raw = parseAngle(
        row[originalHeaders[currentIDX.ANG_I2]],
        0
    );

    const angI3_raw = parseAngle(
        row[originalHeaders[currentIDX.ANG_I3]],
        0
    );


    const kendetAbsolute = merrKendetAbsoluteTeRrymave(
        angI1_raw,
        angI2_raw,
        angI3_raw,
        angU2,
        angU3
    );


    const [
        angI1_fromU1,
        angI2_fromU1,
        angI3_fromU1
    ] = merrKendetPerFushat(
        kendetAbsolute,
        angU2,
        angU3
    );


    // TENSIONET

    document.getElementById('u1').value =
        u1.toFixed(2);

    document.getElementById('u2').value =
        u2.toFixed(2);

    document.getElementById('u3').value =
        u3.toFixed(2);


    // RRYMAT

    document.getElementById('i1').value =
        i1.toFixed(2);

    document.getElementById('i2').value =
        i2.toFixed(2);

    document.getElementById('i3').value =
        i3.toFixed(2);


    // KËNDET E TENSIONEVE

    document.getElementById('ang_u1_u2').value =
        angU2.toFixed(1);

    document.getElementById('ang_u1_u3').value =
        angU3.toFixed(1);


    // KËNDET E RRYMAVE

    document.getElementById('ang_i1').value =
        angI1_fromU1.toFixed(1);

    document.getElementById('ang_i2').value =
        angI2_fromU1.toFixed(1);

    document.getElementById('ang_i3').value =
        angI3_fromU1.toFixed(1);


    const serialVal =
        row[originalHeaders[currentIDX.SERIAL]] || '-';

    document.getElementById('lblNjehsori').textContent =
        serialVal;


    azhurnoTopBanner();

    perditesoManualisht();

}


// ======================================================
// KËRKIMI I NJEHSORIT
// ======================================================

function kerkoNjehsorin() {

    const query =
        document.getElementById('njehsoriInput').value.trim();

    if (!query) return;

    kerkoNgaBanner('njehsori', query);

}


// ======================================================
// NDRYSHIMI I RROTULLIMIT TË FAZAVE
// ======================================================

function ndrroRrotullimin() {

    let u2 = parseFloat(
        document.getElementById('ang_u1_u2').value
    );

    let u3 = parseFloat(
        document.getElementById('ang_u1_u3').value
    );


    document.getElementById('ang_u1_u2').value =
        u3.toFixed(1);

    document.getElementById('ang_u1_u3').value =
        u2.toFixed(1);


    perditesoManualisht();

}


// ======================================================
// PËRDITËSIMI KRYESOR
// ======================================================

function perditesoManualisht() {

    vizato();

    kalkuloFuqine();

    diagnostikoRrjetin();

}


// ======================================================
// DIAGRAMI VEKTORIAL
// ======================================================

function vizato() {

    if (!canvas || !ctx) return;


    ctx.clearRect(
        0,
        0,
        canvas.width,
        canvas.height
    );


    const cx = canvas.width / 2;

    const cy = canvas.height / 2;

    const radius = Math.min(cx, cy) - 38;


    ctx.save();


    // RRETHI I JASHTËM

    ctx.beginPath();

    ctx.arc(
        cx,
        cy,
        radius,
        0,
        2 * Math.PI
    );

    ctx.strokeStyle = '#dbe4ef';

    ctx.lineWidth = 1;

    ctx.stroke();


    // RRETHI I BRENDSHËM

    ctx.beginPath();

    ctx.arc(
        cx,
        cy,
        radius * 0.5,
        0,
        2 * Math.PI
    );

    ctx.strokeStyle = '#e2e8f0';

    ctx.lineWidth = 0.9;

    ctx.stroke();


    // VIJAT RADIALE ÇDO 20°
    // SHUMË TË HOLLËTA DHE TË TRANSPARENTA

    for (let deg = 0; deg < 360; deg += 20) {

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


    // BOSHTI X DHE Y
    // PAK MË TË THEKSUARA

    ctx.beginPath();

    ctx.moveTo(cx - radius, cy);

    ctx.lineTo(cx + radius, cy);

    ctx.moveTo(cx, cy - radius);

    ctx.lineTo(cx, cy + radius);

    ctx.strokeStyle = 'rgba(100, 116, 139, 0.48)';

    ctx.lineWidth = 1.25;

    ctx.stroke();


    // SHKALLA E KËNDEVE ÇDO 10°

    for (let deg = 0; deg < 360; deg += 10) {

        const rad = (deg * Math.PI) / 180;

        const isMajor = (deg % 30 === 0);

        const tickLen = isMajor ? 6 : 3;


        const x1 =
            cx + (radius - tickLen) * Math.cos(rad);

        const y1 =
            cy - (radius - tickLen) * Math.sin(rad);

        const x2 =
            cx + radius * Math.cos(rad);

        const y2 =
            cy - radius * Math.sin(rad);


        ctx.beginPath();

        ctx.moveTo(x1, y1);

        ctx.lineTo(x2, y2);

        ctx.strokeStyle = isMajor
            ? '#94a3b8'
            : '#cbd5e1';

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


    // TENSIONET

    const u1Val = Math.abs(
        parseFloat(document.getElementById('u1').value) || 0
    );

    const u2Val = Math.abs(
        parseFloat(document.getElementById('u2').value) || 0
    );

    const u3Val = Math.abs(
        parseFloat(document.getElementById('u3').value) || 0
    );


    // RRYMAT

    const i1Val = Math.abs(
        parseFloat(document.getElementById('i1').value) || 0
    );

    const i2Val = Math.abs(
        parseFloat(document.getElementById('i2').value) || 0
    );

    const i3Val = Math.abs(
        parseFloat(document.getElementById('i3').value) || 0
    );


    // KËNDET E TENSIONEVE

    const angU1U2 = parseFloat(
        document.getElementById('ang_u1_u2').value
    ) || 120;

    const angU1U3 = parseFloat(
        document.getElementById('ang_u1_u3').value
    ) || 240;


    // KËNDET E RRYMAVE NË FUSHA

    const angI1 = parseFloat(
        document.getElementById('ang_i1').value
    ) || 0;

    const angI2 = parseFloat(
        document.getElementById('ang_i2').value
    ) || 0;

    const angI3 = parseFloat(
        document.getElementById('ang_i3').value
    ) || 0;


    const angU1 = 0;

    const angU2 = angU1U2;

    const angU3 = angU1U3;


    // Te E570 input-et jane relative ndaj fazes;
    // per diagram kthehen ne kend absolut.

    const [
        angI1Draw,
        angI2Draw,
        angI3Draw
    ] = merrKendetAbsoluteNgaFushat(
        [angI1, angI2, angI3],
        angU2,
        angU3
    );


    const rU = radius * 0.76;

    const rI = radius * 0.60;


    // ==================================================
    // FUNKSIONI I VIZATIMIT TË VEKTORIT
    // ==================================================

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


        // VIJA E VEKTORIT

        ctx.beginPath();

        ctx.moveTo(cx, cy);

        ctx.lineTo(x, y);

        ctx.strokeStyle = color;

        ctx.lineWidth = lineWidth;

        ctx.stroke();


        // SHIGJETA

        const arrowAngle = Math.atan2(
            y - cy,
            x - cx
        );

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


        // ETIKETAT ME BACKGROUND TRANSPARENT

        if (labelText) {

            const labelOffset = 18;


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


            const textWidth =
                ctx.measureText(labelText).width;

            const boxWidth = textWidth + 12;

            const boxHeight = 19;

            const boxX = tx - boxWidth / 2;

            const boxY = ty - boxHeight / 2;

            const cornerRadius = 5;


            // SFONDI I TEJKDUKSHËM

            ctx.beginPath();

            if (typeof ctx.roundRect === 'function') {

                ctx.roundRect(
                    boxX,
                    boxY,
                    boxWidth,
                    boxHeight,
                    cornerRadius
                );

            } else {

                ctx.rect(
                    boxX,
                    boxY,
                    boxWidth,
                    boxHeight
                );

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


    // NGJYRAT E ETIKETAVE

    const voltageLabelBg =
        'rgba(219, 234, 254, 0.78)';

    const voltageLabelBorder =
        'rgba(37, 99, 235, 0.22)';

    const currentLabelBg =
        'rgba(254, 226, 226, 0.78)';

    const currentLabelBorder =
        'rgba(220, 38, 38, 0.22)';


    // TENSIONET

    if (u1Val > 0) {

        vizatoVektor(
            angU1,
            rU,
            '#2563eb',
            2.2,
            `U1=${u1Val.toFixed(2)}V`,
            voltageLabelBg,
            voltageLabelBorder,
            -8
        );

    }

    if (u2Val > 0) {

        vizatoVektor(
            angU2,
            rU,
            '#2563eb',
            2.2,
            `U2=${u2Val.toFixed(2)}V`,
            voltageLabelBg,
            voltageLabelBorder,
            -8
        );

    }

    if (u3Val > 0) {

        vizatoVektor(
            angU3,
            rU,
            '#2563eb',
            2.2,
            `U3=${u3Val.toFixed(2)}V`,
            voltageLabelBg,
            voltageLabelBorder,
            -8
        );

    }


    // RRYMAT

    if (i1Val > 0) {

        vizatoVektor(
            angI1Draw,
            rI,
            '#dc2626',
            2.2,
            `I1=${i1Val.toFixed(2)}A`,
            currentLabelBg,
            currentLabelBorder,
            8
        );

    }

    if (i2Val > 0) {

        vizatoVektor(
            angI2Draw,
            rI,
            '#dc2626',
            2.2,
            `I2=${i2Val.toFixed(2)}A`,
            currentLabelBg,
            currentLabelBorder,
            8
        );

    }

    if (i3Val > 0) {

        vizatoVektor(
            angI3Draw,
            rI,
            '#dc2626',
            2.2,
            `I3=${i3Val.toFixed(2)}A`,
            currentLabelBg,
            currentLabelBorder,
            8
        );

    }

}


// ======================================================
// LLOGARITJA E FUQISË
// ======================================================

function kalkuloFuqine() {

    const u1 = Math.abs(
        parseFloat(document.getElementById('u1').value) || 0
    );

    const u2 = Math.abs(
        parseFloat(document.getElementById('u2').value) || 0
    );

    const u3 = Math.abs(
        parseFloat(document.getElementById('u3').value) || 0
    );


    const i1 = Math.abs(
        parseFloat(document.getElementById('i1').value) || 0
    );

    const i2 = Math.abs(
        parseFloat(document.getElementById('i2').value) || 0
    );

    const i3 = Math.abs(
        parseFloat(document.getElementById('i3').value) || 0
    );


    const angU2 = parseFloat(
        document.getElementById('ang_u1_u2').value
    ) || 120;

    const angU3 = parseFloat(
        document.getElementById('ang_u1_u3').value
    ) || 240;


    const angI1 = parseFloat(
        document.getElementById('ang_i1').value
    ) || 0;

    const angI2 = parseFloat(
        document.getElementById('ang_i2').value
    ) || 0;

    const angI3 = parseFloat(
        document.getElementById('ang_i3').value
    ) || 0;


    const kendetAbsolute = merrKendetAbsoluteNgaFushat(
        [angI1, angI2, angI3],
        angU2,
        angU3
    );


    const [phi1, phi2, phi3] = merrKendetPerFuqine(
        kendetAbsolute,
        angU2,
        angU3
    );


    // FUQIA AKTIVE

    const p1 =
        u1 * i1 * Math.cos(phi1 * Math.PI / 180);

    const p2 =
        u2 * i2 * Math.cos(phi2 * Math.PI / 180);

    const p3 =
        u3 * i3 * Math.cos(phi3 * Math.PI / 180);

    const pTot = (p1 + p2 + p3) / 1000;


    // FUQIA REAKTIVE

    const q1 =
        u1 * i1 * Math.sin(phi1 * Math.PI / 180);

    const q2 =
        u2 * i2 * Math.sin(phi2 * Math.PI / 180);

    const q3 =
        u3 * i3 * Math.sin(phi3 * Math.PI / 180);

    const qTot = (q1 + q2 + q3) / 1000;


    // FUQIA APARENTE

    const sTot = Math.sqrt(
        pTot * pTot + qTot * qTot
    );


    // FAKTORI I FUQISË

    const pf = sTot > 0.001
        ? Math.abs(pTot / sTot)
        : 1.0;


    document.getElementById('val_p').textContent =
        `${pTot.toFixed(2)} kW`;

    document.getElementById('val_q').textContent =
        `${qTot.toFixed(2)} kvar`;

    document.getElementById('val_s').textContent =
        `${sTot.toFixed(2)} kVA`;

    document.getElementById('val_pf').textContent =
        pf.toFixed(3);

}


// ======================================================
// DIAGNOSTIKIMI I RRJETIT
// ======================================================

function diagnostikoRrjetin() {

    const list = document.getElementById('alertsList');

    list.innerHTML = '';

    pdfDiagnostics = [];


    const u1 = Math.abs(
        parseFloat(document.getElementById('u1').value) || 0
    );

    const u2 = Math.abs(
        parseFloat(document.getElementById('u2').value) || 0
    );

    const u3 = Math.abs(
        parseFloat(document.getElementById('u3').value) || 0
    );


    const i1 = Math.abs(
        parseFloat(document.getElementById('i1').value) || 0
    );

    const i2 = Math.abs(
        parseFloat(document.getElementById('i2').value) || 0
    );

    const i3 = Math.abs(
        parseFloat(document.getElementById('i3').value) || 0
    );


    const angU2 = parseFloat(
        document.getElementById('ang_u1_u2').value
    ) || 120;

    const angU3 = parseFloat(
        document.getElementById('ang_u1_u3').value
    ) || 240;


    const angI1 = parseFloat(
        document.getElementById('ang_i1').value
    ) || 0;

    const angI2 = parseFloat(
        document.getElementById('ang_i2').value
    ) || 0;

    const angI3 = parseFloat(
        document.getElementById('ang_i3').value
    ) || 0;


    const kendetAbsolute = merrKendetAbsoluteNgaFushat(
        [angI1, angI2, angI3],
        angU2,
        angU3
    );


    const [phi1, phi2, phi3] = merrKendetPerDiagnostikim(
        kendetAbsolute,
        angU2,
        angU3
    );


    // FUNKSIONI PËR SHTIMIN E NJOFTIMEVE

    const addAlert = (type, title, msg) => {

        const div = document.createElement('div');

        div.className = `alert-box alert-${type}`;

        const icon = type === 'ok'
            ? '✓'
            : type === 'warn'
                ? '⚠'
                : '✖';


        div.innerHTML =
            `<span class="icon">${icon}</span>` +
            `<div class="alert-content">` +
            `<strong>${title}</strong>` +
            `<p>${msg}</p>` +
            `</div>`;


        list.appendChild(div);

        pdfDiagnostics.push({
            type,
            icon,
            title,
            msg
        });

    };


    // ASIMETRIA E TENSIONEVE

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


    // ANALIZA E FAZAVE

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


    // ASIMETRIA E RRYMAVE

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


// ======================================================
// EKSPORTI PDF
// ======================================================

function shkarkoPDF() {

    const { jsPDF } = window.jspdf;

    const doc = new jsPDF('p', 'mm', 'a4');


    // HEADER

    doc.setFillColor(30, 41, 59);

    doc.rect(0, 0, 210, 24, 'F');


    doc.setTextColor(255, 255, 255);

    doc.setFontSize(14);

    doc.setFont('helvetica', 'bold');

    doc.text(
        'RAPORT I MATJEVE ELEKTRIKE DHE DIAGNOSTIKIMIT',
        14,
        11
    );


    doc.setFontSize(9);

    doc.setFont('helvetica', 'normal');

    doc.setTextColor(203, 213, 225);

    doc.text(
        `Sistemi i Analizës Vektoriale - ${currentMeterType}`,
        14,
        18
    );

    doc.text(
        `Data: ${new Date().toLocaleString('sq-AL')}`,
        145,
        18
    );


    let y = 32;


    // TË DHËNAT E NJEHSORIT

    const serial =
        document.getElementById('b_njehsori').value || '-';

    const kons =
        document.getElementById('b_konsumatori').value || '-';

    const dist =
        document.getElementById('b_distrikti').value || '-';

    const ts =
        document.getElementById('b_ts').value || '-';


    doc.setFontSize(10);

    doc.setTextColor(15, 23, 42);

    doc.setFont('helvetica', 'bold');

    doc.text(
        'TË DHËNAT E NJEHSORIT DHE KONSUMATORIT:',
        14,
        y
    );

    y += 6;


    doc.setFont('helvetica', 'normal');

    doc.setFontSize(9);


    doc.text(
        `Tipi: ${currentMeterType}`,
        14,
        y
    );

    doc.text(
        `Njehsori: ${serial}`,
        55,
        y
    );

    doc.text(
        `Distrikti: ${dist}`,
        120,
        y
    );

    y += 5;


    doc.text(
        `Konsumatori: ${kons}`,
        14,
        y
    );

    doc.text(
        `Trafostacioni: ${ts}`,
        120,
        y
    );

    y += 8;


    // TABELA E MATJEVE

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


    // TENSIONET

    doc.text('Tensioni [V]:', 20, y + 5);

    doc.text(u1, 70, y + 5);

    doc.text(u2, 115, y + 5);

    doc.text(u3, 160, y + 5);

    y += 6;


    // RRYMAT

    doc.text('Rryma [A]:', 20, y + 5);

    doc.text(i1, 70, y + 5);

    doc.text(i2, 115, y + 5);

    doc.text(i3, 160, y + 5);

    y += 6;


    // KËNDET

    const angleReportLabel = currentAngleReference === 'PHASE'
        ? 'Këndet ndaj fazës përkatëse [°]:'
        : 'Këndet ndaj U1 [°]:';


    doc.text(angleReportLabel, 20, y + 5);

    doc.text(angI1, 70, y + 5);

    doc.text(angI2, 115, y + 5);

    doc.text(angI3, 160, y + 5);

    y += 10;


    // DIAGRAMI

    if (canvas) {

        const imgData = canvas.toDataURL('image/png');

        doc.addImage(
            imgData,
            'PNG',
            55,
            y,
            100,
            100
        );

        y += 106;

    }


    // DIAGNOSTIKIMI

    doc.setFont('helvetica', 'bold');

    doc.setFontSize(10);

    doc.text(
        'REZULTATI I DIAGNOSTIKIMIT TË RRJETIT:',
        14,
        y
    );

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

        doc.text(
            `${d.icon} ${d.title}:`,
            16,
            y
        );


        doc.setFont('helvetica', 'normal');

        doc.setTextColor(30, 41, 59);

        doc.text(
            d.msg,
            65,
            y
        );


        y += 5;

    });


    doc.save(
        `Raport_${serial}_${new Date().toISOString().slice(0, 10)}.pdf`
    );

}


// ======================================================
// EKSPORTI EXCEL
// ======================================================

function eksportoExcelRaport() {

    if (!excelData || excelData.length === 0) {

        alert("Nuk ka të dhëna për eksportim!");

        return;

    }


    const exportRows = excelData.map((row, idx) => {

        const copy = { ...row };

        copy['Statusi_Analizuar'] =
            (rowStatuses[idx] || 'OK').toUpperCase();

        copy['Diagnostikimi'] =
            rowDiagnostics[idx] || '';

        return copy;

    });


    const ws = XLSX.utils.json_to_sheet(exportRows);

    const wb = XLSX.utils.book_new();

    XLSX.utils.book_append_sheet(
        wb,
        ws,
        "Analiza_Matjeve"
    );


    XLSX.writeFile(
        wb,
        `Analiza_Matjeve_${currentMeterType}_${new Date().toISOString().slice(0, 10)}.xlsx`
    );

}
