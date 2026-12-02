// CAMBIOS PARA EL WORKER ta-tracker-public-read (NO desplegados todavia).
// Pegar estas funciones en el Worker y aplicar los dos cambios de abajo. Despues, Save and Deploy en Cloudflare.
// Nada de esto toca KV, secretos ni el GET publico.

// ---------------------------------------------------------------------------
// 1) RESTRINGIR: cada reclutador con PIN solo escribe en sus propios reqs.
//    Insertar dentro de handleRecruiterWrite(), justo despues de:
//      if (!match) return jsonError(401, "Invalid recruiter name or PIN.");
//    y antes del bloque "try { if (action === \"updateField\") ...".
// ---------------------------------------------------------------------------
//
//   const POSITION_ACTIONS = ["updateField", "appendHistorial", "appendBatch", "deleteBatch",
//     "appendBatchCandidate", "updateBatchCandidateField", "deleteBatchCandidate", "uploadFile"];
//   if (POSITION_ACTIONS.includes(action)) {
//     let targetPosition = typeof payload.positionId === "string" ? payload.positionId.trim() : "";
//     if (!targetPosition && payload.candidateRowId) {
//       targetPosition = await positionIdOfCandidateRow(String(payload.candidateRowId).trim(), token, base);
//     }
//     if (!targetPosition) return jsonError(400, "This action needs a requisition.");
//     if (!(await canWritePosition(targetPosition, recruiterName, token, base))) {
//       return jsonError(403, "This requisition is not assigned to you.");
//     }
//   }

async function assignedRecruiterOf(positionId, token, base) {
  const headerResp = await graph(`${base}/tables('PositionsTable')/headerRowRange`, token);
  const headers = headerResp.values[0] || [];
  const idCol = headers.indexOf("Position ID");
  const recCol = headers.indexOf("Recruiter");
  if (idCol < 0 || recCol < 0) throw new Error("PositionsTable must have Position ID and Recruiter columns.");
  const rowsResp = await graph(`${base}/tables('PositionsTable')/rows?$select=values`, token);
  const hit = rowsResp.value.map(r => r.values[0]).find(row => row[idCol] === positionId);
  return hit ? hit[recCol] : null;
}

async function canWritePosition(positionId, recruiterName, token, base) {
  const assigned = await assignedRecruiterOf(positionId, token, base);
  return assigned === recruiterName;
}

// Position ID de una fila de BatchCandidatesTable (para acciones que solo mandan candidateRowId).
async function positionIdOfCandidateRow(candidateRowId, token, base) {
  const { row, headers } = await resolveTableRowByColumn("BatchCandidatesTable", "Candidate Row ID", candidateRowId, token, base);
  if (row < 0) return "";
  const idCol = headers.indexOf("Position ID");
  const rowsResp = await graph(`${base}/tables('BatchCandidatesTable')/rows?$select=values`, token);
  const r = rowsResp.value[row - 2]; // row = numero de fila en la hoja (encabezado = 1)
  return r && idCol >= 0 ? r.values[0][idCol] : "";
}

// ---------------------------------------------------------------------------
// 2) QUIEN HIZO CADA CAMBIO: cada updateField queda en Activity (HistorialTable)
//    con el nombre del reclutador verificado por PIN.
//    Reemplazar doUpdateField(payload, token, base) por esta version (agrega recruiterName):
//    y en handleRecruiterWrite cambiar la llamada a:
//      if (action === "updateField") return await doUpdateField(payload, recruiterName, token, base);
// ---------------------------------------------------------------------------
//
// async function doUpdateField(payload, recruiterName, token, base) {
//   const positionId = typeof payload.positionId === "string" ? payload.positionId.trim() : "";
//   if (!positionId) return jsonError(400, "positionId is required.");
//   let columnLetter = typeof payload.columnLetter === "string" ? payload.columnLetter.trim() : "";
//   const header = typeof payload.header === "string" ? payload.header.trim() : "";
//   if (!columnLetter && !header) return jsonError(400, "columnLetter or header is required.");
//   if (!("value" in payload)) return jsonError(400, "value is required.");
//
//   const excelRow = await resolvePositionExcelRow(positionId, token, base);
//   if (excelRow < 0) return jsonError(404, `Position "${positionId}" was not found.`);
//
//   if (!columnLetter) {
//     const headerResp = await graph(`${base}/tables('PositionsTable')/headerRowRange`, token);
//     const headers = headerResp.values[0] || [];
//     const i = headers.indexOf(header);
//     if (i < 0) return jsonError(404, `Column "${header}" was not found in the shared file.`);
//     columnLetter = excelColumnLetter(i);
//   }
//
//   const address = `${columnLetter}${excelRow}`;
//   await graphWrite(`${base}/worksheets('Positions')/range(address='${address}')`, token, { values: [[payload.value]] });
//
//   // Quien hizo el cambio: se registra en Activity con el reclutador verificado por PIN.
//   const fieldName = header || `column ${columnLetter}`;
//   await doAppendHistorial({
//     positionId,
//     positionTitle: typeof payload.positionTitle === "string" ? payload.positionTitle : "",
//     text: `${fieldName} set to ${payload.value === null || payload.value === "" ? "(empty)" : payload.value}.`,
//     type: "manual",
//   }, recruiterName, token, base);
//
//   return new Response(JSON.stringify({ ok: true }), { headers: { "Content-Type": "application/json", ...corsHeaders() } });
// }
//
// NOTA: el historial de Excel (la version de archivo) siempre dira la cuenta de Nicolas, porque las
// escrituras salen con su credencial delegada. Quien hizo cada cambio queda en Activity (HistorialTable).
