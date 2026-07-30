// ============================================
// DIAGRAMET VEKTORIALE - VERSIONI FAZOR
// Këndet: I1-U1, I2-U2, I3-U3
// ============================================

const canvas = document.getElementById('vektorCanvas');
const ctx = canvas.getContext('2d');

// Rregullimi i canvas per ekranin retina
function setupCanvas() {
    const dpr = window.devicePixelRatio || 1;
    const rect = canvas.getBoundingClientRect();
    canvas.width = rect.width * dpr;
    canvas.height = rect.height * dpr;
    ctx.scale(dpr, dpr);
}

// Variabla globale per Excel
let excelData = [];
let currentRowIndex = 0;
let headers = [];

// ============================================
// LEXIMI I EXCEL-IT
// ============================================
document.getElementById('excelFile').addEventListener('change', function(e) {
    const file = e.target.files[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = function(event) {
        const data = new Uint8Array(event.target.result);
        const workbook = XLSX.read(data, { type: 'array' });
        const sheetName = workbook.SheetNames[0];
        const sheet = workbook.Sheets[sheetName];
        const jsonData = XLSX.utils.sheet_to_json(sheet, { header: 1 });

        if (jsonData.length < 2) {
            alert('Excel-i është bosh ose nuk ka të dhëna!');
            return;
        }

        headers = jsonData[0].map(h => String(h).toLowerCase().trim());
        excelData = jsonData.slice(1).filter(row => row.length > 0);

        // Aktivizo kontrollet
        document.getElementById('searchBox').style.display = 'flex';
        document.getElementById('navControls').style.display = 'flex';
        document.getElementById('rowCounterWrapper').style.display = 'block';

        // Konfiguro slider-in
        const slider = document.getElementById('rowSlider');
        slider.max = excelData.length - 1;
        slider.value = 0;
        document.getElementById('totalRows').textContent = excelData.length;
        document.getElementById('manualRowInput').max = excelData.length;

        currentRowIndex = 0;
        loadRow(0);
    };
    reader.readAsArrayBuffer(file);
});

// ============================================
// GJEJ INDEKSIN E KOLONES
// ============================================
function findColumnIndex(possibleNames) {
    for (let name of possibleNames) {
        const idx = headers.findIndex(h => h.includes(name.toLowerCase()));
        if (idx !== -1) return idx;
    }
    return -1;
}

// ============================================
// NGARKO NJE RRESHT NGA EXCEL
// ============================================
function loadRow(index) {
    if (index < 0 || index >= excelData.length) return;
    currentRowIndex = index;
    const row = excelData[index];

    // Gjej kolonat automatikisht
    const idxU1 = findColumnIndex(['u1', 'v1', 'voltage1', 'tension1']);
    const idxU2 = findColumnIndex(['u2', 'v2', 'voltage2', 'tension2']);
    const idxU3 = findColumnIndex(['u3', 'v3', 'voltage3', 'tension3']);
    const idxI1 = findColumnIndex(['i1', 'current1', 'rryma1']);
    const idxI2 = findColumnIndex(['i2', 'current2', 'rryma2']);
    const idxI3 = findColumnIndex(['i3', 'current3', 'rryma3']);
    const idxAngI1 = findColumnIndex(['ang_i1', 'phi1', 'kendi1', 'angle1']);
    const idxAngI2 = findColumnIndex(['ang_i2', 'phi2', 'kendi2', 'angle2']);
    const idxAngI3 = findColumnIndex(['ang_i3', 'phi3', 'kendi3', 'angle3']);
    const idxAngU2 = findColumnIndex(['ang_u2', 'u12', 'kendu2']);
    const idxAngU3 = findColumnIndex(['ang_u3', 'u13', 'kendu3']);
    const idxSerial = findColumnIndex(['serial', 'njehsor', 'meter', 'id']);

    // Vendos vlerat
    if (idxU1 !== -1) document.getElementById('u1_mag').value = parseFloat(row[idxU1]) || 0;
    if (idxU2 !== -1) document.getElementById('u2_mag').value = parseFloat(row[idxU2]) || 0;
    if (idxU3 !== -1) document.getElementById('u3_mag').value = parseFloat(row[idxU3]) || 0;
    if (idxI1 !== -1) document.getElementById('i1_mag').value = parseFloat(row[idxI1]) || 0;
    if (idxI2 !== -1) document.getElementById('i2_mag').value = parseFloat(row[idxI2]) || 0;
    if (idxI3 !== -1) document.getElementById('i3_mag').value = parseFloat(row[idxI3]) || 0;
    if (idxAngI1 !== -1) document.getElementById('ang_i1').value = parseFloat(row[idxAngI1]) || 30;
    if (idxAngI2 !== -1) document.getElementById('ang_i2').value = parseFloat(row[idxAngI2]) || 30;
    if (idxAngI3 !== -1) document.getElementById('ang_i3').value = parseFloat(row[idxAngI3]) || 30;
    if (idxAngU2 !== -1) document.getElementById('ang_u2').value = parseFloat(row[idxAngU2]) || 240;
    if (idxAngU3 !== -1) document.getElementById('ang_u3').value = parseFloat(row[idxAngU3]) || 120;

    // Shfaq numrin serik
    if (idxSerial !== -1) {
        document.getElementById('serialDisplay').textContent = 'Njehsori: ' + (row[idxSerial] || '-');
    }

    // Perditeso kontrollet
    document.getElementById('rowSlider').value = index;
    document.getElementById('manualRowInput').value = index + 1;

    vizato();
}

// ============================================
// NAVIGIMI
// ============================================
function prevRow() {
    if (currentRowIndex > 0) loadRow(currentRowIndex - 1);
}

function nextRow() {
    if (currentRowIndex < excelData.length - 1) loadRow(currentRowIndex + 1);
}

function sliderChange() {
    const val = parseInt(document.getElementById('rowSlider').value);
    loadRow(val);
}

function jumpToRow() {
    const val = parseInt(document.getElementById('manualRowInput').value) - 1;
    if (val >= 0 && val < excelData.length) loadRow(val);
}

function searchMeter() {
    const query = document.getElementById('searchInput').value.trim().toLowerCase();
    if (!query || excelData.length === 0) return;

    const idxSerial = findColumnIndex(['serial', 'njehsor', 'meter', 'id']);
    if (idxSerial === -1) {
        alert('Nuk u gjet kolona e njehsorit!');
        return;
    }

    for (let i = 0; i < excelData.length; i++) {
        if (String(excelData[i][idxSerial]).toLowerCase().includes(query)) {
            loadRow(i);
            return;
        }
    }
    alert('Njehsori nuk u gjet!');
}

// ============================================
// SWAP KENDET E TENSIONEVE
// ============================================
function swapKendetTensionit() {
    const u2 = document.getElementById('ang_u2');
    const u3 = document.getElementById('ang_u3');
    const temp = u2.value;
    u2.value = u3.value;
    u3.value = temp;
    vizato();
}

// ============================================
// FUNKSIONI KRYESOR - VIZATIMI I DIAGRAMIT
// ============================================
function vizato() {
    setupCanvas();
    const w = canvas.getBoundingClientRect().width;
    const h = canvas.getBoundingClientRect().height;
    const cx = w / 2;
    const cy = h / 2;
    const R = Math.min(w, h) / 2 - 30;

    // Pastro
    ctx.clearRect(0, 0, w, h);

    // Vizato rrethin dhe shkallen
    vizatoShkallen(cx, cy, R);

    // Merr vlerat
    const U1 = parseFloat(document.getElementById('u1_mag').value) || 0;
    const U2 = parseFloat(document.getElementById('u2_mag').value) || 0;
    const U3 = parseFloat(document.getElementById('u3_mag').value) || 0;
    const I1 = parseFloat(document.getElementById('i1_mag').value) || 0;
    const I2 = parseFloat(document.getElementById('i2_mag').value) || 0;
    const I3 = parseFloat(document.getElementById('i3_mag').value) || 0;

    // Këndet e tensioneve (U1 = 0°, U2 dhe U3 nga inputi)
    const angU1 = 0;
    const angU2 = parseFloat(document.getElementById('ang_u2').value) || 240;
    const angU3 = parseFloat(document.getElementById('ang_u3').value) || 120;

    // KENDET E RRYMAVE - RELATIVE ndaj tensioneve përkatëse!
    // I1 është ndaj U1, I2 ndaj U2, I3 ndaj U3
    const angI1_rel = parseFloat(document.getElementById('ang_i1').value) || 0;
    const angI2_rel = parseFloat(document.getElementById('ang_i2').value) || 0;
    const angI3_rel = parseFloat(document.getElementById('ang_i3').value) || 0;

    // Kalkulo këndet absolute të rrymave
    const angI1 = (angU1 + angI1_rel) % 360;
    const angI2 = (angU2 + angI2_rel) % 360;
    const angI3 = (angU3 + angI3_rel) % 360;

    // Skala per tensionet dhe rrymat
    const maxU = Math.max(U1, U2, U3, 1);
    const maxI = Math.max(I1, I2, I3, 0.1);
    const scaleU = (R * 0.75) / maxU;
    const scaleI = (R * 0.65) / maxI;

    // Vizato vektoret e tensioneve (BLU)
    vizatoVektor(cx, cy, U1 * scaleU, angU1, '#2563eb', 'U1', U1.toFixed(2) + 'V', false);
    vizatoVektor(cx, cy, U2 * scaleU, angU2, '#2563eb', 'U2', U2.toFixed(2) + 'V', false);
    vizatoVektor(cx, cy, U3 * scaleU, angU3, '#2563eb', 'U3', U3.toFixed(2) + 'V', false);

    // Vizato vektoret e rrymave (KUQ)
    vizatoVektor(cx, cy, I1 * scaleI, angI1, '#dc2626', 'I1', I1.toFixed(2) + 'A', true);
    vizatoVektor(cx, cy, I2 * scaleI, angI2, '#dc2626', 'I2', I2.toFixed(2) + 'A', true);
    vizatoVektor(cx, cy, I3 * scaleI, angI3, '#dc2626', 'I3', I3.toFixed(2) + 'A', true);

    // Kalkulo fuqinë dhe analizë
    kalkuloFuqinë(U1, U2, U3, I1, I2, I3, angI1_rel, angI2_rel, angI3_rel);
    diagnostikoRrjetin(U1, U2, U3, I1, I2, I3, angI1_rel, angI2_rel, angI3_rel);
}

// ============================================
// VIZATO SHKALLEN E RRETHIT
// ============================================
function vizatoShkallen(cx, cy, R) {
    // Rrethi kryesor
    ctx.beginPath();
    ctx.arc(cx, cy, R, 0, 2 * Math.PI);
    ctx.strokeStyle = '#e2e8f0';
    ctx.lineWidth = 1;
    ctx.stroke();

    // Vizato numrat dhe vijat cdo 10 grade
    ctx.font = '10px Segoe UI';
    ctx.fillStyle = '#64748b';
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';

    for (let deg = 0; deg < 360; deg += 10) {
        const rad = (deg - 90) * Math.PI / 180; // -90 sepse 0° eshte lart
        const x1 = cx + Math.cos(rad) * R;
        const y1 = cy + Math.sin(rad) * R;
        const x2 = cx + Math.cos(rad) * (R - (deg % 30 === 0 ? 10 : 5));
        const y2 = cy + Math.sin(rad) * (R - (deg % 30 === 0 ? 10 : 5));

        ctx.beginPath();
        ctx.moveTo(x1, y1);
        ctx.lineTo(x2, y2);
        ctx.strokeStyle = deg % 30 === 0 ? '#94a3b8' : '#cbd5e1';
        ctx.stroke();

        // Numrat cdo 10 grade
        const tx = cx + Math.cos(rad) * (R + 15);
        const ty = cy + Math.sin(rad) * (R + 15);
        ctx.fillStyle = deg % 30 === 0 ? '#334155' : '#94a3b8';
        ctx.font = deg % 30 === 0 ? 'bold 11px Segoe UI' : '9px Segoe UI';
        ctx.fillText(deg, tx, ty);
    }
}

// ============================================
// VIZATO NJE VEKTOR
// ============================================
function vizatoVektor(cx, cy, length, angleDeg, color, label, valueText, isCurrent) {
    if (length <= 0) return;

    const rad = (angleDeg - 90) * Math.PI / 180;
    const x2 = cx + Math.cos(rad) * length;
    const y2 = cy + Math.sin(rad) * length;

    // Vija
    ctx.beginPath();
    ctx.moveTo(cx, cy);
    ctx.lineTo(x2, y2);
    ctx.strokeStyle = color;
    ctx.lineWidth = 2.5;
    ctx.stroke();

    // Shigjeta
    const arrowSize = 10;
    const arrowAngle = Math.PI / 7;
    ctx.beginPath();
    ctx.moveTo(x2, y2);
    ctx.lineTo(
        x2 - arrowSize * Math.cos(rad - arrowAngle),
        y2 - arrowSize * Math.sin(rad - arrowAngle)
    );
    ctx.lineTo(
        x2 - arrowSize * Math.cos(rad + arrowAngle),
        y2 - arrowSize * Math.sin(rad + arrowAngle)
    );
    ctx.closePath();
    ctx.fillStyle = color;
    ctx.fill();

    // Etiketa (label + vlera)
    const labelOffset = 18;
    const lx = cx + Math.cos(rad) * (length + labelOffset);
    const ly = cy + Math.sin(rad) * (length + labelOffset);

    ctx.fillStyle = color;
    ctx.font = 'bold 12px Segoe UI';
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';

    if (isCurrent) {
        ctx.fillText(label + '=' + valueText, lx, ly);
    } else {
        ctx.fillText(label, lx, ly);
    }
}

// ============================================
// KALKULIMI I FUQIVE
// ============================================
function kalkuloFuqinë(U1, U2, U3, I1, I2, I3, phi1, phi2, phi3) {
    // Konverto këndet në radiane
    const rad1 = phi1 * Math.PI / 180;
    const rad2 = phi2 * Math.PI / 180;
    const rad3 = phi3 * Math.PI / 180;

    // Fuqia aktive per faze (P = U*I*cos(phi))
    const P1 = U1 * I1 * Math.cos(rad1);
    const P2 = U2 * I2 * Math.cos(rad2);
    const P3 = U3 * I3 * Math.cos(rad3);
    const P_total = (P1 + P2 + P3) / 1000; // kW

    // Fuqia reaktive per faze (Q = U*I*sin(phi))
    const Q1 = U1 * I1 * Math.sin(rad1);
    const Q2 = U2 * I2 * Math.sin(rad2);
    const Q3 = U3 * I3 * Math.sin(rad3);
    const Q_total = (Q1 + Q2 + Q3) / 1000; // kvar

    // Fuqia e dukshme
    const S_total = Math.sqrt(P_total * P_total + Q_total * Q_total);

    // Faktor fuqia
    const PF = S_total !== 0 ? P_total / S_total : 0;

    // Shfaq
    document.getElementById('val_P').textContent = P_total.toFixed(2) + ' kW';
    document.getElementById('val_Q').textContent = Q_total.toFixed(2) + ' kvar';
    document.getElementById('val_S').textContent = S_total.toFixed(2) + ' kVA';
    document.getElementById('val_PF').textContent = PF.toFixed(3);
}

// ============================================
// DIAGNOSTIKIMI INTELIGJENT
// ============================================
function diagnostikoRrjetin(U1, U2, U3, I1, I2, I3, phi1, phi2, phi3) {
    const raport = document.getElementById('analizaRaport');
    raport.innerHTML = '';

    // 1. Simetria e tensioneve
    const maxU = Math.max(U1, U2, U3);
    const minU = Math.min(U1, U2, U3);
    const asimetriU = ((maxU - minU) / maxU) * 100;

    if (asimetriU < 2) {
        addAlert(raport, 'ok', '✅', 'VOLTAGE SYMMETRY', 'Tensionet e balancuara.');
    } else if (asimetriU < 5) {
        addAlert(raport, 'warn', '⚠️', 'VOLTAGE ASYMMETRY', 'Asimetri e lehtë: ' + asimetriU.toFixed(1) + '%');
    } else {
        addAlert(raport, 'err', '❌', 'VOLTAGE ASYMMETRY', 'Asimetri e lartë: ' + asimetriU.toFixed(1) + '%');
    }

    // 2. Kontrollo POLARITETIN per secilën fazë
    kontrolloFazen(raport, 1, U1, I1, phi1);
    kontrolloFazen(raport, 2, U2, I2, phi2);
    kontrolloFazen(raport, 3, U3, I3, phi3);

    // 3. Asimetria e rrymave
    const maxI = Math.max(I1, I2, I3);
    const minI = Math.min(I1, I2, I3);
    if (maxI > 0.1) {
        const asimetriI = ((maxI - minI) / maxI) * 100;
        if (asimetriI < 10) {
            addAlert(raport, 'ok', '✅', 'CURRENT BALANCE', 'Rrymat e balancuara.');
        } else if (asimetriI < 30) {
            addAlert(raport, 'warn', '⚠️', 'DISBALANCED CURRENT', 
                'Asimetri rryme (Max: ' + maxI.toFixed(1) + 'A, Min: ' + minI.toFixed(1) + 'A)');
        } else {
            addAlert(raport, 'err', '❌', 'HIGH CURRENT DISBALANCE', 
                'Asimetri e lartë: ' + asimetriI.toFixed(1) + '%');
        }
    }
}

// ============================================
// KONTROLLO NJE FAZE
// ============================================
function kontrolloFazen(raport, nr, U, I, phi) {
    // Normalizo këndin në -180 deri 180
    let phiNorm = phi;
    while (phiNorm > 180) phiNorm -= 360;
    while (phiNorm < -180) phiNorm += 360;

    const absPhi = Math.abs(phiNorm);
    const cosPhi = Math.cos(phi * Math.PI / 180);

    // Kontrollo nese ka rryma
    if (I < 0.1) {
        addAlert(raport, 'warn', '⚠️', 'NO CURRENT (L' + nr + ')', 
            'Nuk ka rrymë në fazën ' + nr + ' (I' + nr + ' = ' + I.toFixed(2) + 'A)');
        return;
    }

    // Kontrollo polaritetin (kendi > 90° do të thotë polaritet i kundërt)
    if (absPhi > 90) {
        addAlert(raport, 'err', '❌', 'CT REVERSED (L' + nr + ')', 
            'Polaritet i kundërt! Cosφ = ' + cosPhi.toFixed(2));
        return;
    }

    // Klasifiko karakterin
    let karakter = '';
    if (phiNorm > 5) {
        karakter = '(Induktiv)';
    } else if (phiNorm < -5) {
        karakter = '(Kapacitiv)';
    } else {
        karakter = '(Rezistiv)';
    }

    // Vlerëso cosφ
    if (cosPhi >= 0.9) {
        addAlert(raport, 'ok', '✅', 'COSφ (L' + nr + ')', 
            'Fakt. fuqisë normal: ' + cosPhi.toFixed(2) + ' ' + karakter);
    } else if (cosPhi >= 0.7) {
        addAlert(raport, 'warn', '⚠️', 'COSφ (L' + nr + ')', 
            'Fakt. fuqisë mesatar: ' + cosPhi.toFixed(2) + ' ' + karakter);
    } else {
        addAlert(raport, 'err', '❌', 'LOW COSφ (L' + nr + ')', 
            'Faktor fuqie i dobët: ' + cosPhi.toFixed(2) + ' ' + karakter);
    }
}

// ============================================
// FUNKSION NDIHMES PER ALERTS
// ============================================
function addAlert(container, type, icon, title, message) {
    const div = document.createElement('div');
    div.className = 'alert alert-' + type;
    div.innerHTML = `
        <span class="alert-icon">${icon}</span>
        <div class="alert-content">
            <span class="alert-title">${title}</span>
            <span>${message}</span>
        </div>
    `;
    container.appendChild(div);
}

// ============================================
// EKSPORTIMI NE PDF
// ============================================
function eksportoPDF() {
    const { jsPDF } = window.jspdf;
    const pdf = new jsPDF('p', 'mm', 'a4');

    // Titulli
    pdf.setFontSize(16);
    pdf.setFont(undefined, 'bold');
    pdf.text('DIAGRAMI VEKTORIAL - RAPORT', 105, 15, { align: 'center' });

    pdf.setFontSize(10);
    pdf.setFont(undefined, 'normal');
    pdf.text('Data: ' + new Date().toLocaleString('sq-AL'), 105, 22, { align: 'center' });

    // Njehsori
    const serial = document.getElementById('serialDisplay').textContent;
    pdf.text(serial, 105, 28, { align: 'center' });

    // Vija ndarese
    pdf.line(10, 32, 200, 32);

    // Grafiku
    const imgData = canvas.toDataURL('image/png');
    pdf.addImage(imgData, 'PNG', 55, 36, 100, 100);

    // Tabela e vlerave
    let y = 145;
    pdf.setFontSize(11);
    pdf.setFont(undefined, 'bold');
    pdf.text('MATJET:', 15, y);

    y += 6;
    pdf.setFont(undefined, 'normal');
    pdf.setFontSize(10);

    const U1 = document.getElementById('u1_mag').value;
    const U2 = document.getElementById('u2_mag').value;
    const U3 = document.getElementById('u3_mag').value;
    const I1 = document.getElementById('i1_mag').value;
    const I2 = document.getElementById('i2_mag').value;
    const I3 = document.getElementById('i3_mag').value;
    const A1 = document.getElementById('ang_i1').value;
    const A2 = document.getElementById('ang_i2').value;
    const A3 = document.getElementById('ang_i3').value;

    pdf.text(`U1 = ${U1} V     |     I1 = ${I1} A     |     φ(I1-U1) = ${A1}°`, 15, y); y += 5;
    pdf.text(`U2 = ${U2} V     |     I2 = ${I2} A     |     φ(I2-U2) = ${A2}°`, 15, y); y += 5;
    pdf.text(`U3 = ${U3} V     |     I3 = ${I3} A     |     φ(I3-U3) = ${A3}°`, 15, y); y += 8;

    // Fuqia
    pdf.setFont(undefined, 'bold');
    pdf.text('FUQIA:', 15, y); y += 6;
    pdf.setFont(undefined, 'normal');

    const P = document.getElementById('val_P').textContent;
    const Q = document.getElementById('val_Q').textContent;
    const S = document.getElementById('val_S').textContent;
    const PF = document.getElementById('val_PF').textContent;

    pdf.text(`P = ${P}     |     Q = ${Q}     |     S = ${S}     |     cosφ = ${PF}`, 15, y); y += 8;

    // Diagnostikimi
    pdf.setFont(undefined, 'bold');
    pdf.text('DIAGNOSTIKIMI:', 15, y); y += 6;
    pdf.setFont(undefined, 'normal');

    const alerts = document.querySelectorAll('#analizaRaport .alert');
    alerts.forEach(alert => {
        const title = alert.querySelector('.alert-title').textContent;
        const msg = alert.querySelectorAll('span')[2].textContent;
        pdf.text('• ' + title + ': ' + msg, 15, y);
        y += 5;
        if (y > 280) { pdf.addPage(); y = 20; }
    });

    // Ruaj
    pdf.save('Diagrami_Vektorial_' + Date.now() + '.pdf');
}

// ============================================
// INICIALIZIMI
// ============================================
window.addEventListener('load', vizato);
window.addEventListener('resize', vizato);
