

const USEREMAIL = "muniorganos@gmail.com";
const USERPASSWORD = "muni2025";

const loginContainer = document.getElementById('login-container');
const app = document.getElementById('app');
const loginForm = document.getElementById('login-form');
const loginError = document.getElementById('login-error');
const btnLogout = document.getElementById('btn-logout');
const formRegistro = document.getElementById('form-registro');
const filtroAAHH = document.getElementById('filtro-aahh');
const tbody = document.getElementById('tbody');
const totalEmp = document.getElementById('total-emp');
const totalVis = document.getElementById('total-vis');
const totalApt = document.getElementById('total-apt');
const btnExcel = document.getElementById('btn-excel');
const btnPDF = document.getElementById('btn-pdf');

let rows = [];


function mostrarLogin() {
  loginContainer.classList.remove("hidden");
  app.classList.add("hidden");
}

function mostrarApp() {
  loginContainer.classList.add("hidden");
  app.classList.remove("hidden");
}

function cargarDatos() {
  const guardado = localStorage.getItem('daniela_rows');
  if (guardado) {
    rows = JSON.parse(guardado);
  }
  renderTabla();
}

function guardarDatos() {
  localStorage.setItem('daniela_rows', JSON.stringify(rows));
}


window.addEventListener("load", () => {
  mostrarLogin();
  cargarDatos();
});


loginForm.addEventListener("submit", (e) => {
  e.preventDefault();
  const email = document.getElementById('email').value.trim();
  const pass = document.getElementById('password').value.trim();
  
  if (email === USEREMAIL && pass === USERPASSWORD) {
    loginError.textContent = "";
    localStorage.setItem("daniela_logged", "true");
    mostrarApp();
    loginForm.reset();
  } else {
    loginError.textContent = "Correo o contraseña incorrectos.";
  }
});

btnLogout.addEventListener("click", () => {
  localStorage.removeItem("daniela_logged");
  mostrarLogin();
});


formRegistro.addEventListener("submit", (e) => {
  e.preventDefault();
  const aaNombre = document.getElementById('aa').value;
  if (!aaNombre) return;
  
  const titular = document.getElementById('titular').value;
  const emp = Number(document.getElementById('empadronados').value) || 0;
  const vis = Number(document.getElementById('visitas').value) || 0;
  const apt = Number(document.getElementById('aptos').value) || 0;
  
  rows.push({ aa: aaNombre, titular, emp, vis, apt });
  guardarDatos();
  
  formRegistro.reset();
  document.getElementById('empadronados').value = 0;
  document.getElementById('visitas').value = 0;
  document.getElementById('aptos').value = 0;
  renderTabla();
});


filtroAAHH.addEventListener("change", renderTabla);

function renderTabla() {
  const filtro = filtroAAHH.value;
  tbody.innerHTML = '';
  
  let sumEmp = 0;
  let sumVis = 0;
  let sumApt = 0;
  
  rows
    .filter(r => filtro === "todos" ? true : r.aa === filtro)
    .forEach((r, index) => {
      const tr = document.createElement('tr');
      const aptoTexto = r.apt > 0 ? 'SÍ' : 'NO';
      
      const realIndex = rows.indexOf(r);
      
      tr.innerHTML = `
        <td>${r.aa}</td>
        <td>${r.titular || '-'}</td>
        <td>${r.emp}</td>
        <td>${r.vis}</td>
        <td>${aptoTexto}</td>
        <td style="text-align: center;">
          <button class="btn btn-eliminar" data-index="${realIndex}" onclick="eliminarFila(${realIndex})">🗑️ Eliminar</button>
        </td>
      `;
      tbody.appendChild(tr);
      
      sumEmp += r.emp;
      sumVis += r.vis;
      sumApt += r.apt;
    });
  
  totalEmp.textContent = sumEmp;
  totalVis.textContent = sumVis;
  totalApt.textContent = sumApt;
}


function eliminarFila(index) {
  if (confirm('¿Deseas eliminar este registro?')) {
    rows.splice(index, 1);
    guardarDatos();
    renderTabla();
  }
}

btnExcel.addEventListener("click", () => {
  const filtro = filtroAAHH.value;
  const filtrados = rows.filter(r => filtro === "todos" ? true : r.aa === filtro);
  
  if (filtrados.length === 0) {
    alert("No hay datos para exportar");
    return;
  }

  const datos = [['AA.HH', 'Titular', 'Empadronados', 'Visitas', 'Aptos']];
  
  filtrados.forEach(r => {
    datos.push([r.aa, r.titular || '-', r.emp, r.vis, r.apt > 0 ? 'SÍ' : 'NO']);
  });
  
  datos.push([
    'TOTAL',
    '',
    Number(totalEmp.textContent) || 0,
    Number(totalVis.textContent) || 0,
    Number(totalApt.textContent) || 0
  ]);

  const ws = XLSX.utils.aoa_to_sheet(datos);

  // Header - Verde intenso
  for (let col = 0; col < 5; col++) {
    const cellRef = XLSX.utils.encode_col(col) + "1";
    if (ws[cellRef]) {
      ws[cellRef].s = {
        fill: { patternType: "solid", fgColor: { rgb: "FF2E7D32" } },
        font: { bold: true, color: { rgb: "FFFFFFFF" }, sz: 12 },
        alignment: { horizontal: "center", vertical: "center", wrapText: true },
        border: {
          top: { style: "medium", color: { rgb: "FF000000" } },
          bottom: { style: "medium", color: { rgb: "FF000000" } },
          left: { style: "thin", color: { rgb: "FF000000" } },
          right: { style: "thin", color: { rgb: "FF000000" } }
        }
      };
    }
  }

  for (let row = 1; row < datos.length - 1; row++) {
    for (let col = 0; col < 5; col++) {
      const cellRef = XLSX.utils.encode_col(col) + (row + 1);
      if (ws[cellRef]) {
        const bgColor = row % 2 === 0 ? "FFFFFFFF" : "FFF0F8F0";
        ws[cellRef].s = {
          fill: { patternType: "solid", fgColor: { rgb: bgColor } },
          font: { sz: 11, color: { rgb: "FF000000" } },
          alignment: { horizontal: "center", vertical: "center" },
          border: {
            top: { style: "thin", color: { rgb: "FFDDDDDD" } },
            bottom: { style: "thin", color: { rgb: "FFDDDDDD" } },
            left: { style: "thin", color: { rgb: "FFDDDDDD" } },
            right: { style: "thin", color: { rgb: "FFDDDDDD" } }
          }
        };
      }
    }
  }


  const totalRow = datos.length;
  for (let col = 0; col < 5; col++) {
    const cellRef = XLSX.utils.encode_col(col) + totalRow;
    if (ws[cellRef]) {
      ws[cellRef].s = {
        fill: { patternType: "solid", fgColor: { rgb: "FFE8F5E9" } },
        font: { bold: true, sz: 12, color: { rgb: "FF1B5E20" } },
        alignment: { horizontal: "center", vertical: "center" },
        border: {
          top: { style: "medium", color: { rgb: "FF2E7D32" } },
          bottom: { style: "medium", color: { rgb: "FF2E7D32" } },
          left: { style: "thin", color: { rgb: "FF2E7D32" } },
          right: { style: "thin", color: { rgb: "FF2E7D32" } }
        }
      };
    }
  }

  ws['!cols'] = [
    { wch: 22 },
    { wch: 28 },
    { wch: 16 },
    { wch: 14 },
    { wch: 12 }
  ];

  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "Empadronamiento");
  XLSX.writeFile(wb, `empadronamiento-daniela-${new Date().toISOString().split('T')[0]}.xlsx`);
});


btnPDF.addEventListener("click", () => {
  if (rows.length === 0) {
    alert("No hay datos para exportar");
    return;
  }
  
  const filtro = filtroAAHH.value;
  const filtrados = rows.filter(r => filtro === "todos" ? true : r.aa === filtro);
  
  const { jsPDF } = window.jspdf;
  const doc = new jsPDF();
  
  doc.setFontSize(18);
  doc.setFont(undefined, 'bold');
  doc.text('Empadronamiento Daniela', 14, 20);
  doc.setFontSize(12);
  doc.setFont(undefined, 'normal');
  doc.text('Listado de asentamientos humanos', 14, 28);
  doc.text(`Fecha: ${new Date().toLocaleDateString('es-PE')}`, 14, 36);
  
  const head = [['AA.HH', 'Titular', 'Empadronados', 'Visitas', 'Aptos']];
  const body = filtrados.map(r => [
    r.aa,
    r.titular || '-',
    r.emp.toString(),
    r.vis.toString(),
    r.apt > 0 ? 'SÍ' : 'NO'
  ]);
  body.push([
    'TOTAL', '',
    totalEmp.textContent,
    totalVis.textContent,
    totalApt.textContent
  ]);
  
  doc.autoTable({
    startY: 45,
    head,
    body,
    theme: 'grid',
    styles: { fontSize: 10, cellPadding: 4 },
    headStyles: { fillColor: [46, 125, 50], textColor: 255, halign: 'center', fontStyle: 'bold' },
    columnStyles: {
      0: { halign: 'left' },
      1: { halign: 'left' },
      2: { halign: 'center' },
      3: { halign: 'center' },
      4: { halign: 'center' }
    }
  });
  
  doc.save(`empadronamiento-daniela-${new Date().toISOString().split('T')[0]}.pdf`);
});
