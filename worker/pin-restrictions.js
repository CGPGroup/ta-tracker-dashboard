// CAMBIOS PARA EL WORKER ta-tracker-public-read (pendientes de desplegar).
// Alcance: quien hizo cada cambio de campo queda registrado en Activity (HistorialTable).
// Sin restriccion por reclutador: cualquier reclutador con PIN puede editar cualquier req.
//
// PASO 1. En el Worker, reemplazar la funcion completa doUpdateField(...) por la de abajo.
// PASO 2. En handleRecruiterWrite(), cambiar la linea:
//     if (action === "updateField") return await doUpdateField(payload, token, base);
// por:
//     if (action === "updateField") return await doUpdateField(payload, recruiterName, token, base);

async function doUpdateField(payload, recruiterName, token, base) {
  const positionId = typeof payload.positionId === "string" ? payload.positionId.trim() : "";
  if (!positionId) return jsonError(400, "positionId is required.");
  let columnLetter = typeof payload.columnLetter === "string" ? payload.columnLetter.trim() : "";
  const header = typeof payload.header === "string" ? payload.header.trim() : "";
  if (!columnLetter && !header) return jsonError(400, "columnLetter or header is required.");
  if (!("value" in payload)) return jsonError(400, "value is required.");

  const excelRow = await resolvePositionExcelRow(positionId, token, base);
  if (excelRow < 0) return jsonError(404, `Position "${positionId}" was not found.`);

  if (!columnLetter) {
    const headerResp = await graph(`${base}/tables('PositionsTable')/headerRowRange`, token);
    const headers = headerResp.values[0] || [];
    const i = headers.indexOf(header);
    if (i < 0) return jsonError(404, `Column "${header}" was not found in the shared file.`);
    columnLetter = excelColumnLetter(i);
  }

  const address = `${columnLetter}${excelRow}`;
  await graphWrite(`${base}/worksheets('Positions')/range(address='${address}')`, token, { values: [[payload.value]] });

  // Quien hizo el cambio: queda en Activity con el nombre del reclutador verificado por PIN.
  const fieldName = header || `column ${columnLetter}`;
  const shown = payload.value === null || payload.value === "" ? "(empty)" : String(payload.value);
  await doAppendHistorial({
    positionId,
    positionTitle: typeof payload.positionTitle === "string" ? payload.positionTitle : "",
    text: `${fieldName} set to ${shown}.`,
    type: "manual",
  }, recruiterName, token, base);

  return new Response(JSON.stringify({ ok: true }), { headers: { "Content-Type": "application/json", ...corsHeaders() } });
}
