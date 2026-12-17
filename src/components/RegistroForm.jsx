import { useState } from "react";
import {
  ENTRENADORES,
  CLASES,
  INSTALACIONES,
  PLANTILLAS_ACTIVIDADES,
} from "../config/actividades";

export { ENTRENADORES };

export default function RegistroForm({ onAdd, onDelete, registros }) {
  const [plantillaIdx, setPlantillaIdx] = useState(0);
  const [entrenador, setEntrenador] = useState(ENTRENADORES[1]);
  const [clase, setClase] = useState(PLANTILLAS_ACTIVIDADES[0].clase);
  const [instalacion, setInstalacion] = useState(PLANTILLAS_ACTIVIDADES[0].instalacion);
  const [fecha, setFecha] = useState(() => new Date().toISOString().slice(0, 10));
  const [horaInicio, setHoraInicio] = useState(PLANTILLAS_ACTIVIDADES[0].horaInicio);
  const [horaFin, setHoraFin] = useState(PLANTILLAS_ACTIVIDADES[0].horaFin);

  const aplicarPlantilla = (idx) => {
    setPlantillaIdx(idx);
    const p = PLANTILLAS_ACTIVIDADES[idx];
    if (!p) return;
    setClase(p.clase);
    setInstalacion(p.instalacion);
    setHoraInicio(p.horaInicio);
    setHoraFin(p.horaFin);
  };

  const handleSubmit = (e) => {
    e.preventDefault();
    if (!fecha || !horaInicio || !horaFin) {
      alert("Completa fecha y horas");
      return;
    }
    onAdd({
      id: Date.now().toString(),
      entrenador,
      clase,
      instalacion,
      fecha,
      horaInicio,
      horaFin,
    });
  };

  return (
    <div>
      <div className="card no-print">
        <form onSubmit={handleSubmit}>
          <div className="form-group">
            <label>Actividad predefinida</label>
            <select
              value={plantillaIdx}
              onChange={(e) => aplicarPlantilla(Number(e.target.value))}
            >
              {PLANTILLAS_ACTIVIDADES.map((p, idx) => (
                <option key={p.nombre} value={idx}>
                  {p.nombre}
                </option>
              ))}
            </select>
          </div>

          <div className="form-group">
            <label>Entrenador / Monitor</label>
            <select
              value={entrenador}
              onChange={(e) => setEntrenador(e.target.value)}
            >
              {ENTRENADORES.map((n) => (
                <option key={n} value={n}>
                  {n}
                </option>
              ))}
            </select>
          </div>

          <div className="form-group">
            <label>Clase</label>
            <select value={clase} onChange={(e) => setClase(e.target.value)}>
              {CLASES.map((c) => (
                <option key={c} value={c}>
                  {c}
                </option>
              ))}
            </select>
          </div>

          <div className="form-group">
            <label>Instalación</label>
            <select
              value={instalacion}
              onChange={(e) => setInstalacion(e.target.value)}
            >
              {INSTALACIONES.map((i) => (
                <option key={i} value={i}>
                  {i}
                </option>
              ))}
            </select>
          </div>

          <div className="form-group">
            <label>Fecha</label>
            <input
              type="date"
              value={fecha}
              onChange={(e) => setFecha(e.target.value)}
            />
          </div>

          <div className="form-group">
            <label>Hora inicio</label>
            <input
              type="time"
              value={horaInicio}
              onChange={(e) => setHoraInicio(e.target.value)}
            />
          </div>

          <div className="form-group">
            <label>Hora fin</label>
            <input
              type="time"
              value={horaFin}
              onChange={(e) => setHoraFin(e.target.value)}
            />
          </div>

          <button type="submit" className="btn-primary">
            Guardar registro
          </button>
        </form>
      </div>

      <h2 style={{ fontSize: "1.1rem", marginTop: 24 }}>Últimos registros</h2>
      <div className="card">
        {registros.length === 0 && <p>No hay registros todavía.</p>}
        {registros
          .slice()
          .reverse()
          .map((r) => (
            <div key={r.id} className="registro-item">
              <div className="registro-info">
                <strong>
                  {r.fecha} · {r.horaInicio}–{r.horaFin}
                </strong>
                {r.entrenador} — {r.clase} — {r.instalacion}
              </div>
              <button
                className="btn-delete"
                onClick={() => onDelete(r.id)}
                type="button"
              >
                Borrar
              </button>
            </div>
          ))}
      </div>
    </div>
  );
}