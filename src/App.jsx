import { useEffect, useState } from "react";
import ExcelJS from "exceljs";
import RegistroForm, { ENTRENADORES } from "./components/RegistroForm";
import CalendarView from "./components/CalendarView";

const STORAGE_KEY = "club-registro-horas";

const EMPRESA = {
  razonSocial: "ADC ALQUIMIA INLINE",
  cif: "G70306493",
  ccc: "",
};

// ============================================================
// 1. NOMBRES COMPLETOS DE LOS TRABAJADORES / ENTRENADORES
// ============================================================
const TRABAJADORES = {
  Silvia: "Silvia González Pereiro",
  Carmen: "María Del Carmen Solla Juncal",
  Ramón: "Ramón Maañón López",
  Ame: "America Veiga Rivas",
  Candela: "Candela Suárez García",
  Iker: "Iker Lodeiro Pérez",
  Pablo: "Pablo Gómez Rodríguez",
  Diego: "Diego Calviño",
};

// ============================================================
// 2. DNI DE CADA TRABAJADOR (INTRODUCE AQUÍ LOS DNI A MANO)
// ============================================================
const DNI_TRABAJADORES = {
  Silvia: "76827327J",
  Carmen: "77406397N",
  Ramón: "77596612V",
  Ame: "",
  Candela: "",
  Iker: "",
  Pablo: "45145429V",
  Diego: "",
};

const NOMBRES_MESES = [
  "Enero",
  "Febrero",
  "Marzo",
  "Abril",
  "Mayo",
  "Junio",
  "Julio",
  "Agosto",
  "Septiembre",
  "Octubre",
  "Noviembre",
  "Diciembre",
];

function calcularSegundos(inicio, fin) {
  if (!inicio || !fin) return 0;
  const [h1, m1] = inicio.split(":").map(Number);
  const [h2, m2] = fin.split(":").map(Number);
  let segundos = h2 * 3600 + m2 * 60 - (h1 * 3600 + m1 * 60);
  if (segundos < 0) segundos += 24 * 3600;
  return segundos;
}

function segundosAHMS(segundos) {
  const horas = Math.floor(segundos / 3600);
  const minutos = Math.floor((segundos % 3600) / 60);
  const segs = segundos % 60;
  const pad = (n) => String(n).padStart(2, "0");
  return `${horas}:${pad(minutos)}:${pad(segs)}`;
}

function segundosADecimal(segundos) {
  return (segundos / 3600).toFixed(2).replace(".", ",");
}

function diasDelMes(year, month) {
  return new Date(year, month + 1, 0).getDate();
}

function nombreDiaCorto(year, month, day) {
  const dias = ["DO", "LU", "MA", "MI", "JU", "VI", "SA"];
  return dias[new Date(year, month, day).getDay()];
}

const thinBorder = {
  top: { style: "thin", color: { argb: "FF000000" } },
  left: { style: "thin", color: { argb: "FF000000" } },
  bottom: { style: "thin", color: { argb: "FF000000" } },
  right: { style: "thin", color: { argb: "FF000000" } },
};

const greenFill = {
  type: "pattern",
  pattern: "solid",
  fgColor: { argb: "FF92D050" },
};

const grayFill = {
  type: "pattern",
  pattern: "solid",
  fgColor: { argb: "FFD9D9D9" },
};

const boldFont = { name: "Arial", size: 10, bold: true };
const normalFont = { name: "Arial", size: 10, bold: false };

const centerAlign = { vertical: "middle", horizontal: "center" };
const centerWrapAlign = {
  vertical: "middle",
  horizontal: "center",
  wrapText: true,
};
const rightAlign = { vertical: "middle", horizontal: "right" };
const leftAlign = { vertical: "middle", horizontal: "left" };

async function exportarAExcelPorEntrenador(registros) {
  const registrosExcel = registros.filter((r) => r.clase !== "Guardias");

  if (registrosExcel.length === 0) {
    alert("No hay registros (sin contar Guardias) para exportar.");
    return;
  }

  const primerRegistro = registrosExcel[0];
  const [yearStr, monthStr] = primerRegistro.fecha.split("-");
  const year = Number(yearStr);
  const month = Number(monthStr) - 1;
  const mesLabel = `${NOMBRES_MESES[month]} ${year}`;
  const totalDias = diasDelMes(year, month);

  const hoy = new Date();
  const fechaHoy = `${String(hoy.getDate()).padStart(2, "0")}/${String(
    hoy.getMonth() + 1
  ).padStart(2, "0")}/${hoy.getFullYear()}`;

  const workbook = new ExcelJS.Workbook();
  workbook.creator = "Control horario club";
  workbook.created = new Date();

  ENTRENADORES.forEach((entrenadorCorto) => {
    const nombreCompleto = TRABAJADORES[entrenadorCorto] || entrenadorCorto;
    const dniTrabajador = DNI_TRABAJADORES[entrenadorCorto] || "";
    const nombreHoja = nombreCompleto.slice(0, 31);

    const ws = workbook.addWorksheet(nombreHoja, {
      pageSetup: { paperSize: 9, orientation: "portrait", fitToPage: true },
    });

    ws.columns = [
      { width: 6 },
      { width: 6 },
      { width: 12 },
      { width: 20 },
      { width: 14 },
      { width: 20 },
      { width: 14 },
    ];

    // Fila 1
    ws.mergeCells("A1:C1");
    ws.mergeCells("D1:G1");
    ws.getCell("A1").value = "DATOS IDENTIFICATIVOS EMPRESA";
    ws.getCell("D1").value = "DATOS IDENTIFICATIVOS TRABAJADOR";
    ws.getRow(1).height = 22;
    for (let c = 1; c <= 7; c++) {
      const cell = ws.getRow(1).getCell(c);
      cell.fill = greenFill;
      cell.font = boldFont;
      cell.alignment = centerAlign;
      cell.border = thinBorder;
    }

    // Fila 2
    ws.mergeCells("A2:B2");
    ws.mergeCells("E2:G2");
    ws.getCell("A2").value = "Razón social";
    ws.getCell("C2").value = EMPRESA.razonSocial;
    ws.getCell("D2").value = "Nombre";
    ws.getCell("E2").value = nombreCompleto;
    ws.getCell("A2").alignment = rightAlign;
    ws.getCell("A2").font = boldFont;
    ws.getCell("C2").alignment = centerAlign;
    ws.getCell("D2").alignment = rightAlign;
    ws.getCell("D2").font = boldFont;
    ws.getCell("E2").alignment = centerAlign;
    for (let c = 1; c <= 7; c++) ws.getRow(2).getCell(c).border = thinBorder;

    // Fila 3
    ws.mergeCells("A3:B3");
    ws.mergeCells("E3:G3");
    ws.getCell("A3").value = "CIF";
    ws.getCell("C3").value = EMPRESA.cif;
    ws.getCell("D3").value = "DNI";
    ws.getCell("E3").value = dniTrabajador;
    ws.getCell("A3").alignment = rightAlign;
    ws.getCell("A3").font = boldFont;
    ws.getCell("C3").alignment = centerAlign;
    ws.getCell("D3").alignment = rightAlign;
    ws.getCell("D3").font = boldFont;
    ws.getCell("E3").alignment = centerAlign;
    for (let c = 1; c <= 7; c++) ws.getRow(3).getCell(c).border = thinBorder;

    // Fila 4
    ws.mergeCells("A4:B4");
    ws.mergeCells("E4:G4");
    ws.getCell("A4").value = "CCC";
    ws.getCell("C4").value = EMPRESA.ccc;
    ws.getCell("D4").value = "MES";
    ws.getCell("E4").value = mesLabel;
    ws.getCell("A4").alignment = rightAlign;
    ws.getCell("A4").font = boldFont;
    ws.getCell("C4").alignment = centerAlign;
    ws.getCell("D4").alignment = rightAlign;
    ws.getCell("D4").font = boldFont;
    ws.getCell("E4").alignment = centerAlign;
    for (let c = 1; c <= 7; c++) ws.getRow(4).getCell(c).border = thinBorder;

    // Fila 5
    ws.getRow(5).height = 12;

    // Fila 6
    const row6 = ws.getRow(6);
    row6.values = [
      "DÍA", "",
      "HORA DE INICIO",
      "FIRMA TRABAJADOR",
      "HORA DE FIN",
      "FIRMA TRABAJADOR",
      "Nº DE HORAS",
    ];
    row6.height = 28;
    for (let c = 1; c <= 7; c++) {
      const cell = row6.getCell(c);
      cell.fill = greenFill;
      cell.font = boldFont;
      cell.alignment = centerAlign;
      cell.border = thinBorder;
    }

    // Días
    let currentRow = 7;
    let totalSegundos = 0;

    for (let d = 1; d <= totalDias; d++) {
      const diaSemana = nombreDiaCorto(year, month, d);
      const fechaKey = `${year}-${String(month + 1).padStart(2, "0")}-${String(d).padStart(2, "0")}`;

      const regsDia = registrosExcel
        .filter((r) => r.entrenador === entrenadorCorto && r.fecha === fechaKey)
        .sort((a, b) => a.horaInicio.localeCompare(b.horaInicio));

      if (regsDia.length === 0) {
        const row = ws.getRow(currentRow++);
        row.values = [diaSemana, d, "", "", "", "", "0:00:00"];
        for (let c = 1; c <= 7; c++) {
          const cell = row.getCell(c);
          cell.border = thinBorder;
          cell.font = normalFont;
          cell.alignment = c === 7 ? rightAlign : centerAlign;
        }
      } else {
        regsDia.forEach((r) => {
          const segs = calcularSegundos(r.horaInicio, r.horaFin);
          totalSegundos += segs;
          const horas = segundosAHMS(segs);
          const row = ws.getRow(currentRow++);
          row.values = [diaSemana, d, r.horaInicio, "", r.horaFin, "", horas];
          for (let c = 1; c <= 7; c++) {
            const cell = row.getCell(c);
            cell.border = thinBorder;
            cell.font = normalFont;
            cell.alignment = c === 7 ? rightAlign : centerAlign;
          }
        });
      }
    }

    // TOTAL
    const filaTotalNum = currentRow++;
    const filaTotal = ws.getRow(filaTotalNum);
    filaTotal.height = 20;

    ws.mergeCells(`B${filaTotalNum}:E${filaTotalNum}`);
    ws.getCell(`B${filaTotalNum}`).fill = grayFill;
    ws.getCell(`F${filaTotalNum}`).value = "TOTAL";
    ws.getCell(`F${filaTotalNum}`).fill = grayFill;
    ws.getCell(`F${filaTotalNum}`).font = boldFont;
    ws.getCell(`F${filaTotalNum}`).alignment = centerAlign;
    ws.getCell(`G${filaTotalNum}`).value = segundosADecimal(totalSegundos);
    ws.getCell(`G${filaTotalNum}`).font = boldFont;
    ws.getCell(`G${filaTotalNum}`).alignment = rightAlign;

    for (let c = 2; c <= 7; c++) {
      ws.getCell(filaTotalNum, c).border = thinBorder;
    }

    ws.getRow(currentRow++).height = 12;

    // RECUADRO Fdo. Empresa / FECHA
    const r1 = currentRow++;
    ws.getRow(r1).height = 26;
    ws.mergeCells(`B${r1}:G${r1}`);
    ws.getCell(`B${r1}`).value = "Fdo. Empresa";
    ws.getCell(`B${r1}`).font = boldFont;
    ws.getCell(`B${r1}`).alignment = leftAlign;
    for (let c = 2; c <= 7; c++) ws.getCell(r1, c).border = thinBorder;

    const r2 = currentRow++;
    ws.getRow(r2).height = 26;
    ws.mergeCells(`B${r2}:G${r2}`);
    for (let c = 2; c <= 7; c++) ws.getCell(r2, c).border = thinBorder;

    const r3 = currentRow++;
    ws.getRow(r3).height = 20;
    ws.getCell(`B${r3}`).value = "FECHA";
    ws.getCell(`B${r3}`).font = boldFont;
    ws.getCell(`B${r3}`).alignment = leftAlign;
    ws.mergeCells(`C${r3}:G${r3}`);
    ws.getCell(`C${r3}`).value = fechaHoy;
    ws.getCell(`C${r3}`).font = normalFont;
    ws.getCell(`C${r3}`).alignment = leftAlign;
    for (let c = 2; c <= 7; c++) ws.getCell(r3, c).border = thinBorder;

    ws.getRow(currentRow++).height = 12;

    // ========================================================
    // TEXTO LEGAL EN UN ÚNICO RECUADRO (UNA SOLA CELDA COMBINADA)
    // ========================================================
    const l1 = currentRow++;
    ws.getRow(l1).height = 34; // Altura para las dos líneas
    ws.mergeCells(`A${l1}:G${l1}`);
    ws.getCell(`A${l1}`).value =
      "La empresa y el trabajador muestran su conformidad al registro diario y a la totalización mensual efectuada (según el artículo 35.5 del ET)";
    ws.getCell(`A${l1}`).font = normalFont;
    ws.getCell(`A${l1}`).alignment = centerWrapAlign;
    for (let c = 1; c <= 7; c++) ws.getCell(l1, c).border = thinBorder;
  });

  const buffer = await workbook.xlsx.writeBuffer();
  const blob = new Blob([buffer], {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = `registro_horario_${mesLabel}.xlsx`;
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  URL.revokeObjectURL(url);
}

export default function App() {
  const [tab, setTab] = useState("registro");
  const [registros, setRegistros] = useState(() => {
    try {
      return JSON.parse(localStorage.getItem(STORAGE_KEY)) || [];
    } catch {
      return [];
    }
  });

  useEffect(() => {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(registros));
  }, [registros]);

  const addRegistro = (r) => setRegistros((prev) => [...prev, r]);
  const deleteRegistro = (id) =>
    setRegistros((prev) => prev.filter((r) => r.id !== id));

  return (
    <div className="app-container">
      <div
        style={{
          display: "flex",
          justifyContent: "space-between",
          alignItems: "center",
          gap: 8,
          flexWrap: "wrap",
        }}
      >
        <h1>Control horario del club</h1>
        <button
          type="button"
          className="btn-secondary no-print"
          onClick={() => exportarAExcelPorEntrenador(registros)}
          style={{ fontWeight: 600 }}
        >
          Exportar a Excel (formato oficial)
        </button>
      </div>

      <div className="tabs no-print">
        <button
          className={tab === "registro" ? "active" : ""}
          onClick={() => setTab("registro")}
        >
          Registrar clase
        </button>
        <button
          className={tab === "calendario" ? "active" : ""}
          onClick={() => setTab("calendario")}
        >
          Calendario mensual
        </button>
      </div>

      {tab === "registro" && (
        <RegistroForm
          registros={registros}
          onAdd={addRegistro}
          onDelete={deleteRegistro}
        />
      )}

      {tab === "calendario" && <CalendarView registros={registros} />}
    </div>
  );
}