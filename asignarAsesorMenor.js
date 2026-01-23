function asignarAsesorMenor() {
  const hojaObjetivo = "Data Junior";
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(hojaObjetivo);

  const asesores = [
    "Angely Estrada",
    "César Mazo",
    "Daniel Jabana",
    "Sebastián Acevedo",
  ];

  const COL_A = 1; // Asesor final (ÚNICA columna que se escribe)
  const COL_B = 2; // Lead (si está vacío, no se asigna)
  const COL_F = 6; // Responsable del lead / "Sin asignación" (NO se toca)

  if (!sheet) throw new Error(`La hoja '${hojaObjetivo}' no existe.`);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;

  const data = sheet.getRange(1, 1, lastRow, 7).getValues();

  // Normalizador: minúsculas, sin tildes, espacios limpios
  const norm = (v) =>
    String(v ?? "")
      .trim()
      .toLowerCase()
      .normalize("NFD")
      .replace(/[\u0300-\u036f]/g, "")
      .replace(/\s+/g, " ");

  // Mapa: nombre normalizado -> { name: "César Mazo", idx: 1 }
  const advisorByNorm = new Map();
  asesores.forEach((name, idx) => advisorByNorm.set(norm(name), { name, idx }));

  // G puede venir como "Sin asignación" (tu estándar) o "No aplica" (legado)
  const isSinAsignacion = (gNorm) => gNorm === "sin asignacion" || gNorm === "no aplica";

  // En A solo se debe escribir un asesor.
  // Solo consideramos "editable" si A está vacío o trae placeholders legados.
  const isEditableA = (aNorm) =>
    !aNorm || aNorm === "sin asignacion" || aNorm === "no aplica";

  const props = PropertiesService.getScriptProperties();
  const KEY_NEXT = "RR_NEXT_ASESOR_INDEX_DATA_MAYOR";
  const KEY_OLD = "RR_ASESOR_INDEX_DATA_MAYOR"; // por si existía antes

  // Migración automática si vienes de una versión anterior
  if (!props.getProperty(KEY_NEXT) && props.getProperty(KEY_OLD)) {
    const oldIdx = parseInt(props.getProperty(KEY_OLD), 10);
    if (Number.isInteger(oldIdx) && oldIdx >= 0 && oldIdx < asesores.length) {
      props.setProperty(KEY_NEXT, String(oldIdx));
      props.deleteProperty(KEY_OLD);
    }
  }

  const validIdx = (i) => Number.isInteger(i) && i >= 0 && i < asesores.length;

  // nextIdx = "siguiente asesor" para asignación automática cuando G = Sin asignación
  let nextIdx = parseInt(props.getProperty(KEY_NEXT), 10);
  if (!validIdx(nextIdx)) nextIdx = null;

  // Si no hay estado guardado, inferimos el estado simulando el historial:
  // - Avanza ciclo cuando A tiene asesor y G = "Sin asignación" o G es asesor
  if (nextIdx === null) {
    nextIdx = 0; // arranca en Angely
    for (let i = 1; i < data.length; i++) {
      const lead = String(data[i][COL_B - 1] ?? "").trim();
      if (!lead) continue;

      const aNorm = norm(data[i][COL_A - 1]);
      const gNorm = norm(data[i][COL_F - 1]);

      const aAdvisor = advisorByNorm.get(aNorm);
      const gAdvisor = advisorByNorm.get(gNorm);

      if (aAdvisor && (isSinAsignacion(gNorm) || gAdvisor)) {
        nextIdx = (aAdvisor.idx + 1) % asesores.length; // RR normal
      }
    }
  }

  if (nextIdx === null) nextIdx = 0; // garantía extra

  const updates = [];
  let stateChanged = false;

  for (let i = 1; i < data.length; i++) {
    const lead = String(data[i][COL_B - 1] ?? "").trim();
    if (!lead) continue;

    const aRaw = data[i][COL_A - 1];
    const aNorm = norm(aRaw);

    // Si A ya tiene un asesor, NO tocar
    if (advisorByNorm.has(aNorm)) continue;

    // Si A tiene algo distinto a vacío / placeholder, por seguridad no lo tocamos
    if (!isEditableA(aNorm)) continue;

    const gRaw = data[i][COL_F - 1];
    const gNorm = norm(gRaw);

    const gAdvisor = advisorByNorm.get(gNorm);

    // Si G es un asesor => A = ese asesor y el ciclo continúa desde el siguiente
    if (gAdvisor) {
      updates.push({ row: i + 1, value: gAdvisor.name });
      nextIdx = (gAdvisor.idx + 1) % asesores.length;
      stateChanged = true;
      continue;
    }

    // Regla RR: si G = "Sin asignación" => asigna por ciclo y avanza
    if (isSinAsignacion(gNorm)) {
      updates.push({ row: i + 1, value: asesores[nextIdx] });
      nextIdx = (nextIdx + 1) % asesores.length;
      stateChanged = true;
      continue;
    }

    // Si G está vacía u otro valor raro, no hacemos nada (según tus reglas)
  }

  // Escritura en bloques contiguos (más rápido)
  if (updates.length) {
    updates.sort((a, b) => a.row - b.row);

    let start = updates[0].row;
    let block = [[updates[0].value]];

    for (let k = 1; k < updates.length; k++) {
      const prevRow = updates[k - 1].row;
      const curRow = updates[k].row;

      if (curRow === prevRow + 1) {
        block.push([updates[k].value]);
      } else {
        sheet.getRange(start, COL_A, block.length, 1).setValues(block);
        start = curRow;
        block = [[updates[k].value]];
      }
    }
    sheet.getRange(start, COL_A, block.length, 1).setValues(block);
  }

  // Persistimos el puntero del ciclo
  if (stateChanged) {
    props.setProperty(KEY_NEXT, String(nextIdx));
  }
}
