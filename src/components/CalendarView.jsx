import { useMemo, useState } from "react";

const DIAS_SEMANA = ["Lun", "Mar", "Mié", "Jue", "Vie", "Sáb", "Dom"];

// Colores por clase
const CLASS_COLORS = {
  "Guardias": { bg: "#ffd6d6", border: "#d32f2f", text: "#7f0000" },                // Rojo
  "Festivos": { bg: "#ffd6d6", border: "#d32f2f", text: "#7f0000" },                // Rojo (igual que Guardias)
  "Competición Hockey": { bg: "#fff3b0", border: "#f9a825", text: "#6b4e00" },     // Amarillo
  "Competición Velocidad": { bg: "#d7f5dd", border: "#2e7d32", text: "#145214" },  // Verde
  "DESCANSO": { bg: "#d7f5dd", border: "#2e7d32", text: "#145214" },               // Verde
  "Vacaciones": { bg: "#d7f5dd", border: "#2e7d32", text: "#145214" },             // Verde (igual que DESCANSO)
};

const DEFAULT_COLOR = { bg: "#e8f0fe", border: "#1a73e8", text: "#1a3d7c" };

function getColorForClass(clase) {
  return CLASS_COLORS[clase] || DEFAULT_COLOR;
}

function getMonthMatrix(year, month) {
  const firstDay = new Date(year, month, 1);
  const lastDay = new Date(year, month + 1, 0);

  let startDow = firstDay.getDay();
  startDow = startDow === 0 ? 6 : startDow - 1;

  const days = [];
  for (let i = 0; i < startDow; i++) days.push(null);
  for (let d = 1; d <= lastDay.getDate(); d++) days.push(d);

  while (days.length % 7 !== 0) days.push(null);
  return days;
}

export default function CalendarView({ registros }) {
  const [current, setCurrent] = useState(() => {
    const now = new Date();
    return { year: now.getFullYear(), month: now.getMonth() };
  });

  const { year, month } = current;
  const days = useMemo(() => getMonthMatrix(year, month), [year, month]);

  const monthLabel = new Date(year, month, 1).toLocaleDateString("es-ES", {
    month: "long",
    year: "numeric",
  });

  const registrosPorDia = useMemo(() => {
    const map = {};
    registros.forEach((r) => {
      if (!map[r.fecha]) map[r.fecha] = [];
      map[r.fecha].push(r);
    });
    return map;
  }, [registros]);

  const fechaKey = (day) => {
    const mm = String(month + 1).padStart(2, "0");
    const dd = String(day).padStart(2, "0");
    return `${year}-${mm}-${dd}`;
  };

  const prevMonth = () =>
    setCurrent((c) => {
      const m = c.month - 1;
      if (m < 0) return { year: c.year - 1, month: 11 };
      return { year: c.year, month: m };
    });

  const nextMonth = () =>
    setCurrent((c) => {
      const m = c.month + 1;
      if (m > 11) return { year: c.year + 1, month: 0 };
      return { year: c.year, month: m };
    });

  return (
    <div className="card">
      <div className="calendar-header no-print">
        <button className="btn-secondary" onClick={prevMonth}>
          ← Anterior
        </button>
        <strong style={{ textTransform: "capitalize" }}>{monthLabel}</strong>
        <button className="btn-secondary" onClick={nextMonth}>
          Siguiente →
        </button>
        <button
          className="btn-primary"
          style={{ width: "auto", padding: "8px 14px" }}
          onClick={() => window.print()}
        >
          Imprimir / PDF
        </button>
      </div>

      <h2
        style={{
          display: "none",
          fontSize: "1.2rem",
          marginBottom: 12,
          textTransform: "capitalize",
        }}
        className="print-title"
      >
        Registro mensual — {monthLabel}
      </h2>

      <div className="calendar-grid">
        {DIAS_SEMANA.map((d) => (
          <div key={d} className="calendar-dow">
            {d}
          </div>
        ))}

        {days.map((day, idx) => {
          if (day === null) {
            return <div key={idx} className="calendar-cell empty" />;
          }
          const key = fechaKey(day);
          const items = registrosPorDia[key] || [];
          return (
            <div key={idx} className="calendar-cell">
              <div className="calendar-day-number">{day}</div>
              {items.map((r) => {
                const color = getColorForClass(r.clase);
                return (
                  <div
                    key={r.id}
                    className="calendar-entry"
                    style={{
                      backgroundColor: color.bg,
                      color: color.text,
                      borderLeft: `4px solid ${color.border}`,
                    }}
                  >
                    <strong>{r.horaInicio}</strong> {r.entrenador}
                    <br />
                    {r.clase} · {r.instalacion}
                  </div>
                );
              })}
            </div>
          );
        })}
      </div>
    </div>
  );
}