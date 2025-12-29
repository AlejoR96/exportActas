// === CARGA DE EXCEL ===
document.getElementById("excelFile").addEventListener("change", cargarExcel);

window.excelRows = [];       // Todas las filas del Excel
window.rowSelected = null;   // Fila seleccionada para el acta

function cargarExcel(event) {
    const file = event.target.files[0];
    if (!file) return;

    const reader = new FileReader();

    reader.onload = function (e) {
        const data = new Uint8Array(e.target.result);
        const workbook = XLSX.read(data, { type: "array" });

        const sheet = workbook.Sheets[workbook.SheetNames[0]];
        const rows = XLSX.utils.sheet_to_json(sheet);

        // Guardar globalmente
        window.excelRows = rows;

        // Render en la UI
        renderGrid(rows);
    };

    reader.readAsArrayBuffer(file);
}



// === RENDER GRID CON BOTÓN DE EXPORTAR ===
function renderGrid(rows) {
    const grid = document.getElementById("grid");
    grid.innerHTML = "";

    rows.forEach((row, index) => {

        const rowData = JSON.stringify(row).replace(/"/g, '&quot;');

        const card = `
            <div class="card">
                <div class="kv">
                    

                    <div class="k">Nombre</div><div class="v">${row.Nombre || ""}</div>
                    <div class="k">IP</div><div class="v">${row.IP || ""}</div>
                    <div class="k">Ambiente</div><div class="v">${row.Ambiente || ""}</div>
                    <div class="k">Dominio</div><div class="v">${row.Dominio || ""}</div>
                    <div class="k">CPU</div><div class="v">${row.CPU || ""}</div>
                    <div class="k">Memoria</div><div class="v">${row.Memoria || ""}</div>
                    <div class="k">Discos en S.O</div><div class="v">${row.DiscosenSO || ""}</div>
                    <div class="k">Unidad de Negocio</div><div class="v">${row.UnidaddeNegocio || ""}</div>
                    <div class="k">Sistema Operativo</div><div class="v">${row.SistemaOperativo || ""}</div>
                    <div class="k">Versión S.O</div><div class="v">${row.Version_SO || ""}</div>
                    <div class="k">Rol App</div><div class="v">${row.RolApp || ""}</div>
                    <div class="k">Integracion con AD </div><div class="v">${row.IntegracionconAD || ""}</div>
                    <div class="k">Lider Técnico App </div><div class="v">${row.LiderTecnicoServicesApp || ""}</div>
                    <div class="k">Subred</div><div class="v">${row.Subred || ""}</div>
                    <div class="k">Reglas De Seguridad </div><div class="v">${row.ReglasDeSeguridad || ""}</div>
                    <div class="k">Puertos De FW Hablitados</div><div class="v">${row.PuertosDeFwHablitados|| ""}</div>
                    <div class="k">Conectividad a otras redes</div><div class="v">${row.ConectividadAOtrasRedes || ""}</div>
                    <div class="k">Licenciamiento</div><div class="v">${row.Licenciamiento || ""}</div>
                    <div class="k">Modo de acceso al servidor</div><div class="v">${row.ModoDeAccesoServidor || ""}</div>
                    <div class="k">Criticidad</div><div class="v">${row.Criticidad || ""}</div>
                    <div class="k">Cortex</div><div class="v">${row.Cortex || ""}</div>
                    <div class="k">Qualys</div><div class="v">${row.Qualys || ""}</div>
                    <div class="k">Parchado</div><div class="v">${row.Parchado || ""}</div>
                    <div class="k">CertificadosSSL_TLS</div><div class="v">${row.CertificadosSSL_TLS || ""}</div>
                    <div class="k">Agente Monitoreo</div><div class="v">${row.AgenteMonitoreo || ""}</div>
                    <div class="k">DRP</div><div class="v">${row.DRP || ""}</div>
                    <div class="k">Alta Disponibilidad</div><div class="v">${row.AltaDisponibilidad || ""}</div>
                    <div class="k">RTO</div><div class="v">${row.RTO || ""}</div>
                    <div class="k">RPO</div><div class="v">${row.RPO || ""}</div>
                    <div class="k">Plan de mantenimiento</div><div class="v">${row.Plandemantenimiento || ""}</div>
                    

                    <button class="btn-export" onclick="seleccionarParaActa(${rowData})">
                        🧾 Exportar a Acta
                    </button>

                    <button class="btn-export" onclick='exportarHojaVida(${JSON.stringify(row)})'>
                       📄 Hoja de Vida
                    </button>

                </div>
            </div>
        `;

        grid.innerHTML += card;
    });
}






// === SELECCIONAR UN REGISTRO PARA EL ACTA ===
function seleccionarParaActa(data) {
    window.rowSelected = data;
    alert("Registro seleccionado para el Acta de Entrega.");
}

// === EXPORTAR A PDF: ACTA DE ENTREGA ===
/* document.getElementById("exportPdfBtn").addEventListener("click", exportActaPDF);

async function exportActaPDF() {
    const { jsPDF } = window.jspdf;

    if (!window.rowSelected) {
        alert("Primero selecciona un registro dando clic en 'Exportar a Acta'.");
        return;
    }

    const reg = window.rowSelected;
    const doc = new jsPDF({ unit: "pt", format: "a4" });
    const pageWidth = doc.internal.pageSize.getWidth();

    // Encabezado
    doc.setFontSize(14);
    doc.setFont("helvetica", "bold");
    doc.text("ACTA DE ENTREGA Y TRANSFERENCIA DE ADMINISTRACIÓN DE SERVIDORES", pageWidth / 2, 50, { align: "center" });

    doc.setFontSize(11);
    doc.setFont("helvetica", "normal");
    doc.text(`Fecha: ${new Date().toLocaleDateString()}`, 40, 80);
    doc.text("Lugar: Barranquilla – Colombia", 40, 100);

    // Sección 1: Identificación de las partes
    doc.setFont("helvetica", "bold");
    doc.text("1. Identificación de las partes", 40, 130);
    doc.setFont("helvetica", "normal");
    doc.text("PROMIGAS S.A. E.S.P. – Propietario del activo tecnológico.", 60, 150);
    doc.text("ACCENTURE S.A. – Proveedor responsable de la administración actual.", 60, 165);
    doc.text("TI724 – Proveedor entrante que asumirá la administración.", 60, 180);

   // Sección 2: Objeto
    doc.setFont("helvetica", "bold");
    doc.text("2. Objeto del Acta", 40, 210);
    doc.setFont("helvetica", "normal");
    doc.text(
  "De acuerdo con la solicitud expresada por el líder de Servidores de PROMIGAS, Francisco Osorio, el presente documento tiene como finalidad formalizar la transferencia de la administración total, operativa y técnica del servidor descrito en la Sección 4 hacia el proveedor TI724. A partir de la firma del presente documento, ACCENTURE queda eximido del cumplimiento del ANS/SLA de administración previamente vigente sobre dicho activo (ver Anexo #5). Asimismo, y como parte del proceso de transición solicitado por Promigas, ACCENTURE continuará apoyando el seguimiento de las actividades en calidad de gestor de proveedores, proporcionando acompañamiento al gestor del servicio de TI724. Se deja constancia de que toda la información solicitada como parte de la hoja de vida del servidor ha sido entregada completa y validada por las partes involucradas.",
  40,
  230,
  { maxWidth: 520 }
);


    

    // Sección 3: Alcance
    doc.setFont("helvetica", "bold");
    doc.text("3. Alcance de la Transferencia", 40, 260);
    doc.setFont("helvetica", "normal");
    doc.text("De acuerdo con la solicitud expresada por el líder de Servidores de  PROMIGAS, Francisco Osorio, el presente documento tiene como finalidad formalizar la transferencia de la administración total, operativa y técnica del servidor descrito en la Sección 4 hacia el proveedor TI724. A partir de la firma del presente documento, ACCENTURE queda eximido del cumplimiento del ANS/SLA de administración previamente vigente sobre dicho activo (ver Anexo #5). Asimismo, y como parte del proceso de transición solicitado por Promigas, ACCENTURE continuará apoyando el seguimiento de las actividades en calidad de gestor de proveedores, proporcionando acompañamiento al gestor del servicio de TI724. Se deja constancia de que toda la información solicitada como parte de la hoja de vida del servidor ha sido entregada completa y validada por las partes involucradas.", 40, 380); 




    // Sección 4: Detalle del servidor
    doc.setFont("helvetica", "bold");
    doc.text("4. Características del Servidor / Máquina Transferida", 40, 310);

    doc.autoTable({
        startY: 320,
        theme: 'grid',
        styles: { fontSize: 10 },
        head: [["Campo", "Valor"]],
        body: [
            ["Nombre del servidor / hostname", reg.Nombre || ""],
            ["Dirección IP", reg.IP || ""],
            ["Sistema operativo", reg.SistemaOperativo || ""],
            ["Rol", reg.RolApp || ""],
            ["Unidad de Negocio", reg.UnidaddeNegocio || ""]
        ]
    });

    // Sección 5: Declaraciones
    let y = doc.lastAutoTable.finalY + 20;
    doc.setFont("helvetica", "bold");
    doc.text("5. Declaraciones", 40, y);
    doc.setFont("helvetica", "normal");
    doc.text("Las partes confirman que la información técnica suministrada es veraz y completa.", 60, y + 20);

    // Sección 6: Firmas
    y += 60;
    doc.setFont("helvetica", "bold");
    doc.text("7. Firmas", 40, y);

    doc.autoTable({
        startY: y + 20,
        theme: 'grid',
        styles: { fontSize: 12 },
        head: [["Entidad", "Nombre y Cargo", "Firma", "Fecha"]],
        headStyles: { halign: 'center' },
        body: [
            ["PROMIGAS", "Francisco Osorio / Hernando Mazó / Ricardo Rodriguez", " ", `${new Date().toLocaleDateString()}`],
            ["ACCENTURE", "Robin Sotelo / Adolfo Reyes", " ", `${new Date().toLocaleDateString()}`],
            ["TI724", "Carlos Montoya / Carlos Muñoz", " ", `${new Date().toLocaleDateString()}`]
        ],
        styles: { fontSize: 12, cellPadding: 8 },
        headStyles: { fontSize: 12, halign: 'center' },
        columnStyles: { 0: { cellWidth: 100 }, 
        1: { cellWidth: 200 }, 
        2: { cellWidth: 120 }, 
        3: { cellWidth: 80 } }, 
        
        tableWidth: 'auto'


    });

    // Pie de página con fecha/hora
    doc.setFontSize(9);
    doc.text(
        `Generado automáticamente el ${new Date().toLocaleDateString()} ${new Date().toLocaleTimeString()}`,
        40,
        doc.internal.pageSize.getHeight() - 30
    );

    doc.save("Acta_Entrega.pdf");
}
 */

function exportActaPDF() {

  const { jsPDF } = window.jspdf;
  const doc = new jsPDF("p", "mm", "a4");

  // ===============================
  // CONFIGURACIÓN GENERAL
  // ===============================
  const marginX = 40;
  const topMargin = 40;
  const bottomMargin = 30;

  const pageWidth = doc.internal.pageSize.getWidth();
  const pageHeight = doc.internal.pageSize.getHeight();
  const contentWidth = pageWidth - marginX * 2;

  let currentY = topMargin;

  doc.setFont("helvetica");
  doc.setFontSize(10);
  doc.setLineHeightFactor(1.4);

  // ===============================
  // FUNCIÓN SALTO DE PÁGINA
  // ===============================
  function checkPageBreak(extraHeight = 0) {
    if (currentY + extraHeight > pageHeight - bottomMargin) {
      doc.addPage();
      currentY = topMargin;
    }
  }

  // ===============================
  // 1. IDENTIFICACIÓN DE LAS PARTES
  // ===============================
  checkPageBreak(30);
  doc.setFont("helvetica", "bold");
  doc.text("1. Identificación de las partes", marginX, currentY);
  currentY += 14;

  doc.setFont("helvetica", "normal");

  const partes = [
    "PROMIGAS S.A. E.S.P. – Propietario del activo tecnológico.",
    "ACCENTURE S.A. – Proveedor responsable de la administración actual.",
    "TI724 – Proveedor entrante que asumirá la administración."
  ];

  partes.forEach(p => {
    checkPageBreak(5);
    doc.text(`• ${p}`, marginX + 6, currentY, { maxWidth: contentWidth });
    currentY += 10;
  });

  currentY += 6;

  // ===============================
  // 2. OBJETO DEL ACTA
  // ===============================
  checkPageBreak(30);
  doc.setFont("helvetica", "bold");
  doc.text("2. Objeto del Acta", marginX, currentY);
  currentY += 14;

  doc.setFont("helvetica", "normal");

  const textoObjeto = `De acuerdo con la solicitud expresada por el líder de Servidores de PROMIGAS, Francisco Osorio, el presente documento tiene como finalidad formalizar la transferencia de la administración total, operativa y técnica del servidor descrito en la Sección 4 hacia el proveedor TI724. A partir de la firma del presente documento, ACCENTURE queda eximido del cumplimiento del ANS/SLA de administración previamente vigente sobre dicho activo (ver Anexo #5). Asimismo, y como parte del proceso de transición solicitado por Promigas, ACCENTURE continuará apoyando el seguimiento de las actividades en calidad de gestor de proveedores, proporcionando acompañamiento al gestor del servicio de TI724.Se deja constancia de que toda la información solicitada como parte de la hoja de vida del servidor ha sido entregada completa y validada por las partes involucradas.
  `;

  const objetoLines = doc.splitTextToSize(textoObjeto, contentWidth);
  const objetoHeight = objetoLines.length * 12;

  checkPageBreak(objetoHeight);
  doc.text(objetoLines, marginX, currentY);
  currentY += objetoHeight + 8;

  // ===============================
  // 3. ALCANCE DE LA TRANSFERENCIA
  // ===============================
  /* checkPageBreak(30);
  doc.setFont("helvetica", "bold");
  doc.text("3. Alcance de la Transferencia", marginX, currentY);
  currentY += 14;

  doc.setFont("helvetica", "normal");
  doc.text(
    "La transferencia contempla la administración total del servidor a nivel operativo, técnico y de soporte.",
    marginX,
    currentY,
    { maxWidth: contentWidth }
  );

  currentY += 20; */

    checkPageBreak(30);
  doc.setFont("helvetica", "bold");
  doc.text("2. Objeto del Acta", marginX, currentY);
  currentY += 14;

  doc.setFont("helvetica", "normal");

  const textoObjeto2 = `Con la firma de la presente acta, TI724 recibe la totalidad de las responsabilidades relacionadas con:
•	Administración del sistema operativo y red.
•	Gestión de usuarios, servicios y procesos.
•	Instalación de aplicaciones, servicios y plug-in adicionales que requieran las aplicaciones
•	Aplicar parches y actualizaciones, remediación de vulnerabilidades
•	Aceptación del EOF/EOS  (Si aplica)
•	Aceptación de un sistemas operativo Open Source (Si aplica)
•	Monitoreo, alertamiento y gestión de eventos.
•	Gestión de capacidad, rendimiento y disponibilidad.
•	Soporte operativo y técnico de acuerdo con los lineamientos del cliente Promigas.
Accenture,  declara haber entregado toda la documentación e información técnica relevante para garantizar una transición exitosa.
.
  `;

  const objetoLines2 = doc.splitTextToSize(textoObjeto2, contentWidth);
  const objetoHeight2 = objetoLines.length * 12;

  checkPageBreak(objetoHeight2);
  doc.text(objetoLines2, marginX, currentY);
  currentY += objetoHeight + 8;
  // ===============================
  // 4. CARACTERÍSTICAS DEL SERVIDOR
  // ===============================
  checkPageBreak(40);
  doc.setFont("helvetica", "bold");
  doc.text("4. Características del Servidor / Máquina Transferida", marginX, currentY);
  currentY += 10;

  doc.autoTable({
    startY: currentY,
    margin: { left: marginX, right: marginX },
    head: [["Campo", "Valor"]],
    body: [
      ["Nombre del servidor / hostname", "COBOGGDOTER01"],
      ["Dirección IP", "10.48.50.110"],
      ["Sistema operativo", "WINDOWS"],
      ["Rol", "SIGGAS"],
      ["Unidad de Negocio", "GDO"]
    ],
    styles: {
      fontSize: 10,
      cellPadding: 6
    },
    headStyles: {
      fillColor: [26, 188, 156],
      textColor: 255,
      fontStyle: "bold"
    }
  });

  currentY = doc.lastAutoTable.finalY + 16;

  // ===============================
  // 5. DECLARACIONES
  // ===============================
  checkPageBreak(30);
  doc.setFont("helvetica", "bold");
  doc.text("5. Declaraciones", marginX, currentY);
  currentY += 14;

  doc.setFont("helvetica", "normal");
  doc.text(
    "Las partes confirman que la información técnica suministrada es veraz y completa.",
    marginX,
    currentY,
    { maxWidth: contentWidth }
  );

  currentY += 24;

  // ===============================
  // 7. FIRMAS
  // ===============================
  checkPageBreak(50);
  doc.setFont("helvetica", "bold");
  doc.text("7. Firmas", marginX, currentY);
  currentY += 10;

  doc.autoTable({
    startY: currentY,
    margin: { left: marginX, right: marginX },
    head: [["Entidad", "Nombre y Cargo", "Firma", "Fecha"]],
    body: [
      ["PROMIGAS", "Francisco Osorio / Hernando Mazó / Ricardo Rodríguez", "", "23/12/2025"],
      ["ACCENTURE", "Robin Sotelo / Adolfo Reyes", "", "23/12/2025"]
    ],
    styles: {
      fontSize: 10,
      cellPadding: 6
    },
    headStyles: {
      fillColor: [26, 188, 156],
      textColor: 255,
      fontStyle: "bold"
    }
  });

  // ===============================
  // GUARDAR PDF
  // ===============================
  doc.save("Acta_Transferencia_Servidor.pdf");
}


// ======================================================
//   EXPORTAR PDF - HOJA DE VIDA DEL SERVIDOR (AutoTable)
// ======================================================
function exportarHojaVida(rowData) {
  const { jsPDF } = window.jspdf;
  const pdf = new jsPDF({ unit: "mm", format: "a4" });

  // --- Configuración de layout ---
  const MARGIN_LEFT = 15;
  const MARGIN_RIGHT = 15;
  const MARGIN_TOP = 18;
  const MARGIN_BOTTOM = 18;

  const PAGE_WIDTH = pdf.internal.pageSize.getWidth();
  const PAGE_HEIGHT = pdf.internal.pageSize.getHeight();

  // --- Colores corporativos (verde clarito) ---
  const BRAND_LIGHT = "#C8E6C9"; // fondo encabezado tabla
  const BRAND_LINE  = "#A5D6A7"; // líneas de la tabla
  const BRAND_MAIN  = "#2E7D32"; // título / acentos

  // --- Tamaños de fuente ---
  const TITLE_SIZE = 16;
  const TABLE_FONT_SIZE = 12;

  // --- Encabezado y pie ---
  function drawHeader() {
    pdf.setFont("helvetica", "bold");
    pdf.setFontSize(TITLE_SIZE);
    pdf.setTextColor(BRAND_MAIN);
    pdf.text("HOJA DE VIDA DEL SERVIDOR", MARGIN_LEFT, MARGIN_TOP);

    // Línea/acento debajo del título
    pdf.setDrawColor(BRAND_MAIN);
    pdf.setLineWidth(0.6);
    pdf.line(MARGIN_LEFT, MARGIN_TOP + 3.8, PAGE_WIDTH - MARGIN_RIGHT, MARGIN_TOP + 3.8);
    pdf.setTextColor(0); // volver a negro para el resto
  }

  function drawFooter(pageNumber, totalPages) {
    const fecha = new Date();
    const footerY = PAGE_HEIGHT - MARGIN_BOTTOM + 5;

    pdf.setFont("helvetica", "normal");
    pdf.setFontSize(10);
    pdf.text("Documento generado automáticamente.", MARGIN_LEFT, footerY - 6);

    pdf.setFontSize(9);
    const fechaTexto = `Fecha: ${fecha.toLocaleDateString("es-CO")} ${fecha.toLocaleTimeString("es-CO")}`;
    pdf.text(fechaTexto, PAGE_WIDTH - MARGIN_RIGHT, footerY, { align: "right" });

    pdf.text(`Página ${pageNumber} de ${totalPages}`, MARGIN_LEFT, footerY);
  }

  // --- Datos (corregimos duplicados y valores N/A) ---
  const fields = [
    ["Nombre", rowData.Nombre || rowData.Hostname || "N/A"],
    ["IP", rowData.IP || "N/A"],
    ["Ambiente", rowData.Ambiente || "N/A"],
    ["Dominio", rowData.Dominio || "N/A"],
    ["CPU", rowData.CPU || "N/A"],
    ["Memoria", rowData.Memoria || "N/A"],
    ["Discos en SO", rowData.DiscosenSO || "N/A"],               // corregido
    ["Unidad de negocio", rowData.UnidaddeNegocio || "N/A"],
    ["Sistema Operativo", rowData.SistemaOperativo || "N/A"],
    ["Versión SO", rowData.Version_SO || "N/A"],
    ["Rol App", rowData.RolApp || "N/A"],
    ["Integración A.D", rowData.IntegracionconAD || "N/A"],
    ["Líder técnico", rowData.LiderTecnicoServicesApp || "N/A"],
    ["Subred", rowData.Subred || "N/A"],
    ["Reglas de seguridad", rowData.ReglasDeSeguridad || "N/A"],
    ["Puertos FW habilitados", rowData.PuertosDeFwHablitados || "N/A"],
    ["Conectividad a otras redes", rowData.ConectividadAOtrasRedes || "N/A"],
    ["Licenciamiento", rowData.Licenciamiento || "N/A"],
    ["Modo de acceso", rowData.ModoDeAccesoServidor || "N/A"],
    ["Criticidad", rowData.Criticidad || "N/A"],
    ["Cortex", rowData.Cortex || "N/A"],
    ["Qualys", rowData.Qualys || "N/A"],
    ["Parchado", rowData.Parchado || "N/A"],
    ["Certificados SSL/TLS", rowData.CertificadosSSL_TLS || "N/A"],
    ["Agente Monitoreo", rowData.AgenteMonitoreo || "N/A"],
    ["DRP", rowData.AltaDisponibilidad || "N/A"],                 // revisa si DRP corresponde a otro campo
    ["Alta Disponibilidad", rowData.RTO || "N/A"],                // revisa mapeo RTO/RPO/HA
    ["RPO", rowData.RPO || "N/A"],
    ["Plan de mantenimiento", rowData.Plandemantenimiento || "N/A"],
  ];

  // --- Dibujar encabezado en la primera página ---
  drawHeader();

  // --- Tabla con líneas y verde corporativo ---
  const startY = MARGIN_TOP + 10; // debajo del header
  pdf.autoTable({
    startY,
    head: [["Campo", "Valor"]],
    body: fields,
    theme: "grid",
    margin: { left: MARGIN_LEFT, right: MARGIN_RIGHT },
    tableWidth: "auto",
    styles: {
      font: "helvetica",
      fontSize: TABLE_FONT_SIZE,
      textColor: 0,
      lineColor: BRAND_LINE,
      lineWidth: 0.4,
      cellPadding: { top: 3, right: 3, bottom: 3, left: 3 },
      overflow: "linebreak",
      valign: "top",
    },
    headStyles: {
      fillColor: BRAND_LIGHT,
      textColor: BRAND_MAIN,
      fontStyle: "bold",
      lineColor: BRAND_LINE,
      lineWidth: 0.5,
    },
    columnStyles: {
      0: { cellWidth: 60, fontStyle: "bold" }, // columna 'Campo'
      1: { cellWidth: "auto" },                // columna 'Valor'
    },
    // Repite encabezado/pie en cada página
    didDrawPage: function () {
      drawHeader();
      // El pie con total se dibuja al final en un segundo pase
    },
  });

  // --- Pie de página con numeración total ---
  const totalPages = pdf.getNumberOfPages();
  for (let p = 1; p <= totalPages; p++) {
    pdf.setPage(p);
    drawFooter(p, totalPages);
  }

  // --- Guardar ---
  const filename = `HojaDeVida_${rowData.Hostname || rowData.Nombre || "Servidor"}.pdf`;
  pdf.save(filename);
}
``




