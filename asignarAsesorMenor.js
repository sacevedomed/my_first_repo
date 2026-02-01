function asignarAsesorMenor() {
  const hojaObjetivo = "Data Junior";
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(hojaObjetivo);

  const asesoresCiclo = ["Angely Estrada", "César Mazo", "Daniel Jabana"];
  const asesorProveedor = "Sebastián Acevedo";
  const asesores = [...asesoresCiclo, asesorProveedor];

  const COL_A = 1; // Asesor final (ÚNICA columna que se escribe)
  const COL_B = 2; // Lead (si está vacío, no se asigna)
  const COL_F = 6; // Responsable del lead / "Sin asignación" (NO se toca)
  const COL_H = 8; // Tipo de perfil (Proveedor / Marca propia / Dropshipper)

  if (!sheet) throw new Error(`La hoja '${hojaObjetivo}' no existe.`);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;

  const data = sheet.getRange(1, 1, lastRow, 8).getValues();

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

  const cycleAdvisorByNorm = new Map();
  asesoresCiclo.forEach((name, idx) =>
    cycleAdvisorByNorm.set(norm(name), { name, idx })
  );

  // G puede venir como "Sin asignación" (tu estándar) o "No aplica" (legado)
  const isSinAsignacion = (gNorm) =>
    gNorm === "sin asignacion" || gNorm === "no aplica";

  // En A solo se debe escribir un asesor.
  // Solo consideramos "editable" si A está vacío o trae placeholders legados.
  const isEditableA = (aNorm) =>
    !aNorm || aNorm === "sin asignacion" || aNorm === "no aplica";

  const isProveedor = (hNorm) => hNorm === "proveedor";

  const props = PropertiesService.getScriptProperties();
  const KEY_NEXT = "RR_NEXT_ASESOR_INDEX_DATA_MENOR";
  const KEY_OLD = "RR_ASESOR_INDEX_DATA_MENOR"; // por si existía antes

  // Migración automática si vienes de una versión anterior
  if (!props.getProperty(KEY_NEXT) && props.getProperty(KEY_OLD)) {
    const oldIdx = parseInt(props.getProperty(KEY_OLD), 10);
    if (Number.isInteger(oldIdx) && oldIdx >= 0 && oldIdx < asesoresCiclo.length) {
      props.setProperty(KEY_NEXT, String(oldIdx));
      props.deleteProperty(KEY_OLD);
    }
  }

  const validIdx = (i) => Number.isInteger(i) && i >= 0 && i < asesoresCiclo.length;

  // Calculamos el siguiente índice de manera determinística con el historial actual.
  let nextIdxFromData = null;
  for (let i = 1; i < data.length; i++) {
    const lead = String(data[i][COL_B - 1] ?? "").trim();
    if (!lead) continue;

    const hNorm = norm(data[i][COL_H - 1]);
    if (isProveedor(hNorm)) continue;

    const aNorm = norm(data[i][COL_A - 1]);
    const gNorm = norm(data[i][COL_F - 1]);

    const aAdvisor = cycleAdvisorByNorm.get(aNorm);
    const gAdvisor = cycleAdvisorByNorm.get(gNorm);

    if (aAdvisor && (isSinAsignacion(gNorm) || gAdvisor)) {
      nextIdxFromData = (aAdvisor.idx + 1) % asesoresCiclo.length;
    }
  }

  let nextIdx = nextIdxFromData;

  if (nextIdx === null) {
    const storedIdx = parseInt(props.getProperty(KEY_NEXT), 10);
    nextIdx = validIdx(storedIdx) ? storedIdx : 0;
  }

  const updates = [];
  let cycleAdvanced = false;

  for (let i = 1; i < data.length; i++) {
    const lead = String(data[i][COL_B - 1] ?? "").trim();
    if (!lead) continue;

    const aRaw = data[i][COL_A - 1];
    const aNorm = norm(aRaw);

    // Si A ya tiene un asesor, NO tocar
    if (advisorByNorm.has(aNorm)) continue;

    // Si A tiene algo distinto a vacío / placeholder, por seguridad no lo tocamos
    if (!isEditableA(aNorm)) continue;

    const hNorm = norm(data[i][COL_H - 1]);

    if (isProveedor(hNorm)) {
      updates.push({ row: i + 1, value: asesorProveedor });
      continue;
    }

    const gNorm = norm(data[i][COL_F - 1]);
    const gAdvisor = cycleAdvisorByNorm.get(gNorm);

    // Si G es un asesor del ciclo => A = ese asesor y el ciclo continúa desde el siguiente
    if (gAdvisor) {
      updates.push({ row: i + 1, value: gAdvisor.name });
      nextIdx = (gAdvisor.idx + 1) % asesoresCiclo.length;
      cycleAdvanced = true;
      continue;
    }

    // Regla RR: si G = "Sin asignación" => asigna por ciclo y avanza
    if (isSinAsignacion(gNorm)) {
      updates.push({ row: i + 1, value: asesoresCiclo[nextIdx] });
      nextIdx = (nextIdx + 1) % asesoresCiclo.length;
      cycleAdvanced = true;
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
  if (cycleAdvanced) {
    props.setProperty(KEY_NEXT, String(nextIdx));
  }
}
