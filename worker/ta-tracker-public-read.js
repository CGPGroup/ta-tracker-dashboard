// TA Tracker — Cloudflare Worker: public read-only data proxy
//
// Este Worker usa TU PROPIO permiso delegado (el mismo que ya usas hoy al conectarte al
// tracker), no un permiso de aplicacion — por eso NO necesita ninguna aprobacion de un
// administrador de IT. Guarda un refresh token tuyo de forma segura (nunca en el navegador,
// nunca en este archivo) y lo usa para pedirle datos a Microsoft Graph como si fueras tu
// mismo entrando a ver el archivo.
//
// El refresh token que Microsoft entrega se "renueva" cada vez que se usa (Microsoft emite
// uno nuevo en cada refresh) — por eso este Worker necesita un espacio de almacenamiento (KV)
// donde guardar la version mas reciente, no solo el que arranca en el Secret.
//
// Variables/Secrets a configurar en Cloudflare (Settings -> Variables and Secrets), todas
// como "Secret" (encriptadas), NUNCA escritas aqui en el codigo:
//   TENANT_ID      -> 242ae368-a0e0-411f-9c46-cf0c4f7fa575 (el tenant de CGP)
//   CLIENT_ID      -> 218de17a-fdce-4e90-a75f-65d09250ba9e (mismo Client ID de la app)
//   REFRESH_TOKEN  -> el contenido de REFRESH_TOKEN.txt (generado con get_refresh_token.ps1)
//   FILE_PATH      -> /TA Tracker/TA_Tracker.xlsx
//   WRITE_SECRET   -> clave larga y aleatoria, solo para el endpoint POST /write-pipeline
//                     (ver mas abajo) — nunca la misma que ninguna otra credencial
//
// Ademas hay que crear un KV Namespace en Cloudflare (Workers -> KV -> Create) y "bindearlo"
// a este Worker con el nombre TOKEN_KV (Settings -> Bindings -> Add -> KV Namespace).
//
// POST /write-pipeline: unico endpoint de escritura de este Worker, protegido con WRITE_SECRET
// (header "Authorization: Bearer <WRITE_SECRET>"). Solo puede tocar 5 campos numericos
// (Sourced/Direct Apps/Submitted/Active (count)/Rejected) de una posicion que YA existe — no
// puede crear filas, borrar nada, ni tocar ninguna otra columna. Usa la MISMA credencial
// delegada de Nicolas que ya usa el resto del Worker (nada de acceso nuevo o mas amplio);
// esa credencial solo alcanza este archivo especifico, nunca sistemas de KeyStone o Irth (son
// tenants de Microsoft 365 completamente separados, esta credencial no tiene relacion con ellos).
// Pensado para que una rutina programada (sin sesion de Nicolas activa) llame esto cada semana
// con los numeros ya calculados desde Spott.
//
// POST /recruiter-write: para reclutadores SIN sesion de Microsoft 365 propia (ver
// pinModeActive en index.html — creado 2026-09-10 porque el login real de Microsoft nunca
// funciono para un reclutador nuevo, David, pese a agotar cada causa diagnosticable). Body:
// { recruiterName, pin, action, ...parametros de la accion }. El PIN se verifica en vivo
// contra la columna PIN de RecruitersTable (agregada para esto, ver instrucciones a Nicolas)
// ANTES de intentar cualquier escritura — un PIN invalido nunca llega a tocar Graph.
//
// Las columnas de RecruitersTable se leen por POSICION (A Name, B Email, C Active?, D Photo
// URL, E Job Title, F PIN — ver REC_COL mas abajo), igual que ya hace parseRecruitersTable() en
// index.html, en vez de por el texto exacto del encabezado — mas confiable que asumir que la
// celda de encabezado dice literalmente "PIN"/"Recruiter Name" (nunca confirmado contra el
// Excel real), y es ademas la razon de que el GET de arriba pueda quitar la columna PIN de su
// respuesta publica de forma segura sin depender de ese texto tampoco.
//
// 2026-09-16: el nuevo sign-in screen (landing page antes de entrar al tracker) pide SOLO el
// PIN, sin pedir primero el nombre — por eso la primera accion ya no es "verifyPin" (que exigia
// recruiterName+pin desde el principio) sino "identifyPin" (solo pin, encuentra a que
// reclutador pertenece y devuelve su nombre + email para el banner de confirmacion "Are you
// trying to log in as X?" que muestra el cliente antes de terminar de loguear). Las otras tres
// acciones si siguen exigiendo recruiterName+pin (ya se sabe el nombre en ese punto, viene del
// login ya confirmado) y cada una es espejo de una funcion ya existente en index.html:
//   updateField: { positionId, columnLetter | header, value } — como graphUpdatePositionField()
//   appendHistorial: { positionId, positionTitle, text, type, date } — como graphAppendHistorial();
//     el author SIEMPRE es el recruiterName ya verificado, nunca lo que mande el cliente.
//   appendBatch: { positionId, date, batchType, candidateCount } — como graphAppendBatch()
// Misma credencial delegada de Nicolas que el resto del Worker en las cuatro — no es un permiso
// nuevo ni mas amplio, solo una forma de identificarse antes de usarla.
//
// 2026-09-15: 4 acciones mas, para el tracking de candidatos por batch (nombre, CV, estado — ver
// [[project_batch_candidates]] en memoria). Hasta 2026-10-14, BatchCandidatesTable nunca salia por
// el GET publico de abajo (eran datos personales de gente que aplico) — decision explicita de
// Nicolas ese dia: el GET publico ahora SI incluye BatchCandidatesTable completa (ver el
// try/catch junto a "batches" mas abajo), para que notas/feedback de candidato se puedan ver desde
// cualquier workspace/vista/usuario, login o no. Las 4 acciones de ESCRITURA de abajo siguen
// exclusivas de un reclutador en PIN mode ya verificado — un visitante publico sigue sin poder
// escribir nada, solo leer:
//   getMyCandidates: sin parametros extra — como graphFetch + mergeBatchCandidates() del lado
//     del cliente, pero ya filtrado por recruiterName antes de salir de este Worker. Desde que el
//     GET publico de abajo trae TODOS los candidatos de TODAS las posiciones, esto quedo
//     redundante para solo-lectura (tryLoadPublicSnapshot() ya trae lo mismo, sin filtrar) — se
//     deja igual porque sigue sirviendo para la carga inicial inmediata en PIN mode, sin esperar
//     el cache de 2 minutos del GET publico.
//   appendBatchCandidate: { positionId, batchDate, name, email, status, cvLink } — como
//     graphAppendBatchCandidate(); el author SIEMPRE es el recruiterName ya verificado.
//   updateBatchCandidateField: { candidateRowId, header, value } — como
//     graphUpdateBatchCandidateField(), resuelve la fila en vivo por Candidate Row ID (no
//     Position ID, una posicion tiene muchos candidatos).
//   deleteBatchCandidate: { candidateRowId } — borra la fila (nunca el CV real ya subido a
//     OneDrive, eso queda huerfano ahi, inofensivo).
//   deleteBatch: { positionId, date } — borra el/los batch(es) que matcheen, y en cascada
//     cualquier candidato logueado bajo ese mismo batch (BatchCandidatesTable), para que no
//     queden huerfanos.
//   uploadFile: { folder, positionId, fileName, fileContentBase64 } — sube el archivo (hasta 4MB)
//     a una carpeta "{folder}/{positionId}/" al lado del Excel, vía PUT de contenido directo a
//     Graph (no toca el workbook), y devuelve el webUrl real del archivo subido como fileLink.
//     folder se valida contra UPLOAD_FOLDERS (lista blanca) — actualmente "Candidate CVs" e
//     "Intake Waiver Evidence" (ver [[project_batch_candidates]] y el Waive Intake Meeting modal
//     en index.html).
//
// 2026-12-02: cada cambio de campo (updateField) queda en Activity (HistorialTable) con el nombre
// del reclutador verificado por PIN, para saber quien hizo cada cambio. El historial interno del
// Excel sigue mostrando la cuenta delegada de Nicolas, porque las escrituras salen con esa credencial.

export default {
  async fetch(request, env, ctx) {
    if (request.method === "OPTIONS") {
      return new Response(null, { headers: corsHeaders() });
    }
    const url = new URL(request.url);
    if (request.method === "POST" && url.pathname === "/write-pipeline") {
      return handleWritePipeline(request, env);
    }
    if (request.method === "POST" && url.pathname === "/recruiter-write") {
      return handleRecruiterWrite(request, env);
    }
    if (request.method !== "GET") {
      return new Response("Method not allowed", { status: 405, headers: corsHeaders() });
    }

    const cache = caches.default;
    const cacheKey = new Request(request.url, request);
    const cached = await cache.match(cacheKey);
    if (cached) return cached;

    try {
      const token = await getDelegatedAccessToken(env);
      const path = encodeFilePath(env.FILE_PATH);
      const base = `https://graph.microsoft.com/v1.0/me/drive/root:${path}:/workbook`;

      const [posRowsResp, posHeaderResp, recRowsResp, histRowsResp, histHeaderResp] = await Promise.all([
        graph(`${base}/tables('PositionsTable')/rows?$select=values`, token),
        graph(`${base}/tables('PositionsTable')/headerRowRange`, token),
        graph(`${base}/tables('RecruitersTable')/rows?$select=values`, token),
        graph(`${base}/tables('HistorialTable')/rows?$select=values`, token),
        graph(`${base}/tables('HistorialTable')/headerRowRange`, token),
      ]);
      // El PIN de cada reclutador (columna F, ver REC_COL) NUNCA debe salir en esta respuesta
      // publica sin autenticacion — se quita por posicion antes de mandar la fila. Filtrar por
      // indice fijo es seguro incluso en filas mas cortas (si la columna PIN todavia no existe
      // en el Excel real, ese indice simplemente nunca aparece y no se quita nada).
      const recRows = recRowsResp.value.map(r => r.values[0].filter((_, i) => i !== REC_COL.pin));

      // BatchesTable es opcional (historial de envios de candidatos, Initial vs Pivot
      // Follow-up) — si todavia no existe en el archivo real, esto se resuelve a null en vez
      // de tumbar toda la respuesta, y el tracker simplemente no muestra esa seccion.
      let batches = null;
      try {
        const [batchRowsResp, batchHeaderResp] = await Promise.all([
          graph(`${base}/tables('BatchesTable')/rows?$select=values`, token),
          graph(`${base}/tables('BatchesTable')/headerRowRange`, token),
        ]);
        batches = {
          headers: batchHeaderResp.values[0],
          rows: batchRowsResp.value.map(r => r.values[0]),
        };
      } catch (err) { /* BatchesTable no existe todavia, no pasa nada */ }

      // BatchCandidatesTable (nombre/email/CV/status/notas de cada candidato) — decision explicita
      // de Nicolas, 2026-10-14: antes de esto, nunca salia por este GET (ver el comentario grande
      // junto a "2026-09-15" mas arriba, antes de handleRecruiterWrite) porque eran datos
      // personales de gente que aplico. Ahora si, para que cualquier workspace/vista/usuario
      // (login o no) pueda ver el feedback de candidato, no solo quien ya tenia sesion completa de
      // Microsoft 365. Mismo patron opcional que "batches": si la tabla todavia no existe, esto se
      // resuelve a null sin tumbar el resto de la respuesta.
      let batchCandidates = null;
      try {
        const [bcRowsResp, bcHeaderResp] = await Promise.all([
          graph(`${base}/tables('BatchCandidatesTable')/rows?$select=values`, token),
          graph(`${base}/tables('BatchCandidatesTable')/headerRowRange`, token),
        ]);
        batchCandidates = {
          headers: bcHeaderResp.values[0],
          rows: bcRowsResp.value.map(r => r.values[0]),
        };
      } catch (err) { /* BatchCandidatesTable no existe todavia, no pasa nada */ }

      const body = JSON.stringify({
        positions: {
          headers: posHeaderResp.values[0],
          rows: posRowsResp.value.map(r => r.values[0]),
        },
        recruiters: {
          rows: recRows,
        },
        historial: {
          headers: histHeaderResp.values[0],
          rows: histRowsResp.value.map(r => r.values[0]),
        },
        batches,
        batchCandidates,
        fetchedAt: new Date().toISOString(),
      });

      const res = new Response(body, {
        headers: {
          "Content-Type": "application/json",
          "Cache-Control": "public, max-age=120", // 2 minutos: suaviza rafagas sin quedar viejo
          ...corsHeaders(),
        },
      });
      ctx.waitUntil(cache.put(cacheKey, res.clone()));
      return res;
    } catch (err) {
      return new Response(JSON.stringify({ error: String(err) }), {
        status: 502,
        headers: { "Content-Type": "application/json", ...corsHeaders() },
      });
    }
  },
};

function corsHeaders() {
  return {
    "Access-Control-Allow-Origin": "*",
    "Access-Control-Allow-Methods": "GET, POST, OPTIONS",
    "Access-Control-Allow-Headers": "Authorization, Content-Type",
  };
}

function encodeFilePath(path) {
  return path.split("/").map(encodeURIComponent).join("/");
}

// Pide un access token nuevo usando el refresh token mas reciente que tengamos guardado (KV
// si ya se renovo alguna vez, o el Secret original la primera vez). Guarda el que Microsoft
// devuelva de vuelta en KV para la proxima llamada, porque el anterior deja de servir.
async function getDelegatedAccessToken(env) {
  let refreshToken = await env.TOKEN_KV.get("refresh_token");
  if (!refreshToken) refreshToken = env.REFRESH_TOKEN;

  const resp = await fetch(`https://login.microsoftonline.com/${env.TENANT_ID}/oauth2/v2.0/token`, {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams({
      client_id: env.CLIENT_ID,
      grant_type: "refresh_token",
      refresh_token: refreshToken,
      scope: "Files.ReadWrite offline_access",
    }),
  });
  const json = await resp.json();
  if (!json.access_token) throw new Error("Could not refresh token: " + JSON.stringify(json));
  if (json.refresh_token) await env.TOKEN_KV.put("refresh_token", json.refresh_token);
  return json.access_token;
}

async function graph(path, token) {
  const resp = await fetch(path, { headers: { Authorization: `Bearer ${token}` } });
  if (!resp.ok) throw new Error(`Graph error ${resp.status} on ${path}: ${await resp.text()}`);
  return resp.json();
}
async function graphWrite(path, token, body) {
  const resp = await fetch(path, {
    method: "PATCH",
    headers: { Authorization: `Bearer ${token}`, "Content-Type": "application/json" },
    body: JSON.stringify(body),
  });
  if (!resp.ok) throw new Error(`Graph error ${resp.status} on ${path}: ${await resp.text()}`);
  return resp.json();
}
async function graphPost(path, token, body) {
  const resp = await fetch(path, {
    method: "POST",
    headers: { Authorization: `Bearer ${token}`, "Content-Type": "application/json" },
    body: JSON.stringify(body),
  });
  if (!resp.ok) throw new Error(`Graph error ${resp.status} on ${path}: ${await resp.text()}`);
  return resp.json();
}
// DELETE de Graph responde 204 sin cuerpo — a diferencia de graph()/graphWrite()/graphPost(), que
// siempre esperan JSON, este nunca llama resp.json().
async function graphDelete(path, token) {
  const resp = await fetch(path, { method: "DELETE", headers: { Authorization: `Bearer ${token}` } });
  if (!resp.ok) throw new Error(`Graph error ${resp.status} on ${path}: ${await resp.text()}`);
}

// index 0-based -> letra de columna de Excel (0->A, 25->Z, 26->AA...). Mismo helper que
// excelColumnLetter() en index.html, duplicado aqui porque este Worker no comparte codigo con
// el sitio (son dos runtimes distintos).
function excelColumnLetter(index) {
  let n = index + 1, s = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}
// Mismo helper que excelValToDateStr() en index.html, duplicado aqui porque este Worker no
// comparte codigo con el sitio — Graph a veces devuelve un serial de Excel (dias desde
// 1899-12-30) en vez del string ya formateado para una celda de fecha.
function excelValToDateStr(v) {
  if (v === null || v === undefined || v === "") return null;
  if (typeof v === "string") return v.slice(0, 10);
  if (typeof v === "number") {
    return new Date(Math.round((v - 25569) * 86400000)).toISOString().slice(0, 10);
  }
  return null;
}

// Columnas de RecruitersTable por posicion (A..F) — ver el comentario grande arriba del
// export default para por que esto se lee por indice y no por el texto del encabezado.
const REC_COL = { name: 0, email: 1, active: 2, photo: 3, title: 4, pin: 5 };

const PIPELINE_FIELDS = [
  { key: "sourced", header: "Sourced" },
  { key: "directApps", header: "Direct Apps" },
  { key: "submitted", header: "Submitted" },
  { key: "active", header: "Active (count)" },
  { key: "rejected", header: "Rejected" },
];

// Unico endpoint de escritura del Worker — ver el comentario grande arriba del export default
// para el alcance y por que es seguro. Cualquier fallo de validacion responde 4xx sin tocar
// Graph para nada.
async function handleWritePipeline(request, env) {
  const auth = request.headers.get("Authorization") || "";
  const expected = `Bearer ${env.WRITE_SECRET}`;
  if (!env.WRITE_SECRET || auth !== expected) {
    return new Response(JSON.stringify({ error: "Unauthorized" }), {
      status: 401,
      headers: { "Content-Type": "application/json", ...corsHeaders() },
    });
  }

  let payload;
  try {
    payload = await request.json();
  } catch (err) {
    return jsonError(400, "Body must be valid JSON.");
  }
  const positionId = typeof payload.positionId === "string" ? payload.positionId.trim() : "";
  if (!positionId) return jsonError(400, "positionId is required.");

  const updates = [];
  for (const f of PIPELINE_FIELDS) {
    if (!(f.key in payload)) continue;
    const raw = payload[f.key];
    if (raw === null || raw === "") continue; // se permite dejar un campo sin tocar
    const num = Number(raw);
    if (!Number.isFinite(num) || num < 0 || num > 100000) {
      return jsonError(400, `${f.key} must be a number between 0 and 100000.`);
    }
    updates.push({ header: f.header, value: Math.round(num) });
  }
  if (!updates.length) return jsonError(400, "No valid pipeline fields provided.");

  try {
    const token = await getDelegatedAccessToken(env);
    const path = encodeFilePath(env.FILE_PATH);
    const base = `https://graph.microsoft.com/v1.0/me/drive/root:${path}:/workbook`;

    // Fila real de esta posicion (busqueda en vivo, no cacheada, por si alguien borro/agrego
    // filas desde que se cargo la app por ultima vez).
    const idColResp = await graph(`${base}/tables('PositionsTable')/columns('Position ID')/range?$select=values`, token);
    const idValues = idColResp.values || [];
    let rowIndex = -1;
    for (let i = 1; i < idValues.length; i++) {
      if (idValues[i][0] === positionId) { rowIndex = i - 1; break; }
    }
    if (rowIndex < 0) return jsonError(404, `Position "${positionId}" was not found.`);
    const excelRow = rowIndex + 2;

    const headerResp = await graph(`${base}/tables('PositionsTable')/headerRowRange`, token);
    const headers = headerResp.values[0];

    const applied = [];
    for (const u of updates) {
      const colIndex = headers.indexOf(u.header);
      if (colIndex < 0) continue; // columna no existe en este archivo, se omite sin tumbar el resto
      const address = `${excelColumnLetter(colIndex)}${excelRow}`;
      await graphWrite(`${base}/worksheets('Positions')/range(address='${address}')`, token, { values: [[u.value]] });
      applied.push(u.header);
    }

    return new Response(JSON.stringify({ ok: true, positionId, applied }), {
      headers: { "Content-Type": "application/json", ...corsHeaders() },
    });
  } catch (err) {
    return jsonError(502, String(err));
  }
}

// Endpoint de escritura para reclutadores SIN sesion de Microsoft 365 propia (ver
// pinModeActive en index.html) — el PIN por reclutador reemplaza el login real como forma de
// identificarse, pero la escritura en si sigue pasando con la MISMA credencial delegada de
// Nicolas que ya usa el resto de este Worker. El PIN se verifica en vivo contra RecruitersTable
// ANTES de intentar cualquier accion — nunca se confia en nada que venga solo del cliente.
async function handleRecruiterWrite(request, env) {
  let payload;
  try {
    payload = await request.json();
  } catch (err) {
    return jsonError(400, "Body must be valid JSON.");
  }
  const action = typeof payload.action === "string" ? payload.action : "";
  if (!["identifyPin", "updateField", "appendHistorial", "appendBatch", "deleteBatch", "getMyCandidates", "appendBatchCandidate", "updateBatchCandidateField", "deleteBatchCandidate", "uploadFile"].includes(action)) {
    return jsonError(400, "Unknown action.");
  }

  let token, base;
  try {
    token = await getDelegatedAccessToken(env);
    const path = encodeFilePath(env.FILE_PATH);
    base = `https://graph.microsoft.com/v1.0/me/drive/root:${path}:/workbook`;
  } catch (err) {
    return jsonError(502, String(err));
  }

  // identifyPin es la unica accion que arranca con SOLO un PIN, sin nombre todavia (el sign-in
  // screen del cliente pide el PIN primero y con la respuesta arma el banner de confirmacion
  // "Are you trying to log in as X?") — por eso tiene su propio camino, antes de exigir
  // recruiterName como las otras tres.
  if (action === "identifyPin") {
    const pin = typeof payload.pin === "string" ? payload.pin.trim() : "";
    if (!pin) return jsonError(400, "PIN is required.");
    try {
      return await doIdentifyPin(pin, token, base);
    } catch (err) {
      return jsonError(502, String(err));
    }
  }

  const recruiterName = typeof payload.recruiterName === "string" ? payload.recruiterName.trim() : "";
  const pin = typeof payload.pin === "string" ? payload.pin.trim() : "";
  if (!recruiterName || !pin) return jsonError(401, "Missing recruiter name or PIN.");
  try {
    const rowsResp = await graph(`${base}/tables('RecruitersTable')/rows?$select=values`, token);
    const match = rowsResp.value.some(r => {
      const row = r.values[0];
      return row[REC_COL.name] === recruiterName && String(row[REC_COL.pin] ?? "") === pin;
    });
    if (!match) return jsonError(401, "Invalid recruiter name or PIN.");
  } catch (err) {
    return jsonError(502, String(err));
  }

  try {
    if (action === "updateField") return await doUpdateField(payload, recruiterName, token, base);
    if (action === "appendHistorial") return await doAppendHistorial(payload, recruiterName, token, base);
    if (action === "appendBatch") return await doAppendBatch(payload, token, base);
    if (action === "deleteBatch") return await doDeleteBatch(payload, token, base);
    if (action === "getMyCandidates") return await doGetMyCandidates(recruiterName, token, base);
    if (action === "appendBatchCandidate") return await doAppendBatchCandidate(payload, recruiterName, token, base);
    if (action === "updateBatchCandidateField") return await doUpdateBatchCandidateField(payload, token, base);
    if (action === "deleteBatchCandidate") return await doDeleteBatchCandidate(payload, token, base);
    if (action === "uploadFile") return await doUploadFile(payload, token, env);
  } catch (err) {
    return jsonError(502, String(err));
  }
}

// Candidatos son datos personales de gente que aplico — a diferencia del resto de este Worker
// (que ya sirve PositionsTable/BatchesTable/etc. publicamente sin login), BatchCandidatesTable
// NUNCA sale por el GET publico de arriba. Un reclutador en modo PIN si necesita verlos, pero
// solo los de SUS PROPIAS posiciones — se filtra por la columna Recruiter de PositionsTable,
// nunca se manda la tabla completa.
async function doGetMyCandidates(recruiterName, token, base) {
  const [posHeaderResp, posRowsResp, bcHeaderResp, bcRowsResp] = await Promise.all([
    graph(`${base}/tables('PositionsTable')/headerRowRange`, token),
    graph(`${base}/tables('PositionsTable')/rows?$select=values`, token),
    graph(`${base}/tables('BatchCandidatesTable')/headerRowRange`, token),
    graph(`${base}/tables('BatchCandidatesTable')/rows?$select=values`, token),
  ]);
  const posHeaders = posHeaderResp.values[0] || [];
  const idCol = posHeaders.indexOf("Position ID");
  const recCol = posHeaders.indexOf("Recruiter");
  const myPositionIds = new Set(
    posRowsResp.value.map(r => r.values[0]).filter(row => row[recCol] === recruiterName).map(row => row[idCol])
  );
  const bcHeaders = bcHeaderResp.values[0] || [];
  const bcIdCol = bcHeaders.indexOf("Position ID");
  const rows = bcRowsResp.value.map(r => r.values[0]).filter(row => myPositionIds.has(row[bcIdCol]));
  return new Response(JSON.stringify({ ok: true, headers: bcHeaders, rows }), {
    headers: { "Content-Type": "application/json", ...corsHeaders() },
  });
}

// Busqueda en vivo por columna cualquiera (no solo Position ID) — BatchCandidatesTable necesita
// ubicar una fila especifica por su Candidate Row ID, no por Position ID (varias filas comparten
// el mismo Position ID). Mismo motivo que resolvePositionExcelRow: nunca un indice cacheado.
async function resolveTableRowByColumn(tableName, columnHeader, value, token, base) {
  const headerResp = await graph(`${base}/tables('${tableName}')/headerRowRange`, token);
  const headers = headerResp.values[0] || [];
  const col = headers.indexOf(columnHeader);
  if (col < 0) return { row: -1, headers };
  const colResp = await graph(`${base}/tables('${tableName}')/columns('${columnHeader}')/range?$select=values`, token);
  const colValues = colResp.values || [];
  for (let i = 1; i < colValues.length; i++) {
    if (colValues[i][0] === value) return { row: i + 1, headers };
  }
  return { row: -1, headers };
}

// BUG REAL encontrado 2026-09-19, antes de que esto se usara con datos reales: "Candidate Email"
// quedo agregada al FINAL de la tabla real (columna I, despues de Added Date), no justo despues
// de Candidate Name como se penso al principio — confirmado leyendo el Excel real directamente.
// rows/add escribe por posicion, asi que el orden viejo habria corrido Status/CV Link/Added
// By/Added Date un puesto (el correo pisando Status, etc.).
// BUG REAL 2026-10-08 (David, via PIN, el mismo "Graph error 400... The number of rows or
// columns in the input array doesn't match the size or dimensions of the range" que ya se habia
// arreglado del lado de index.html — graphAppendBatchCandidate() ahi SI lee el ancho real antes
// de escribir, pero esta funcion espejo en el Worker (la que de verdad corre para cualquiera en
// modo PIN, nunca pasa por el codigo de index.html) seguia con la fila de ancho fijo original.
// BatchCandidatesTable crecio desde entonces (Fill Date, Start Date, Filled Position ID,
// agregadas despues y escritas aparte una vez el candidato realmente tiene esa fecha — ver
// doUpdateBatchCandidateField) — mismo fix aqui: leer el header real y ajustar la fila a ese
// ancho exacto antes de rows/add.
async function doAppendBatchCandidate(payload, recruiterName, token, base) {
  const positionId = typeof payload.positionId === "string" ? payload.positionId.trim() : "";
  const batchDate = typeof payload.batchDate === "string" ? payload.batchDate : "";
  const name = typeof payload.name === "string" ? payload.name.trim() : "";
  const email = typeof payload.email === "string" ? payload.email.trim() : "";
  const status = typeof payload.status === "string" ? payload.status : "Hiring Manager Review";
  const cvLink = typeof payload.cvLink === "string" ? payload.cvLink : "";
  if (!positionId || !name) return jsonError(400, "positionId and name are required.");
  const id = `${positionId}-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`;
  const today = new Date().toISOString().slice(0, 10);
  const headerResp = await graph(`${base}/tables('BatchCandidatesTable')/headerRowRange`, token);
  const fullRow = [id, positionId, batchDate, name, status, cvLink, recruiterName, today, email];
  const colCount = (headerResp.values && headerResp.values[0] && headerResp.values[0].length) || fullRow.length;
  const row = colCount >= fullRow.length
    ? fullRow.concat(Array(colCount - fullRow.length).fill(""))
    : fullRow.slice(0, colCount);
  await graphPost(`${base}/tables('BatchCandidatesTable')/rows/add`, token, {
    values: [row],
  });
  return new Response(JSON.stringify({ ok: true, id }), { headers: { "Content-Type": "application/json", ...corsHeaders() } });
}

// BUG REAL encontrado 2026-09-17 (mismo lado cliente, ver graphUpdateBatchCandidateField() en
// index.html): la pestaña real donde Nicolas creo BatchCandidatesTable se llama
// 'BatchCandidatesTable' (igual que la tabla), no 'BatchCandidates' como asumia el resto del
// archivo por el patron de las demas tablas (Positions/History/etc.) — worksheets('BatchCandidates')
// nunca existio, asi que esto siempre devolvia 404 ItemNotFound.
async function doUpdateBatchCandidateField(payload, token, base) {
  const candidateRowId = typeof payload.candidateRowId === "string" ? payload.candidateRowId.trim() : "";
  const header = typeof payload.header === "string" ? payload.header.trim() : "";
  if (!candidateRowId || !header) return jsonError(400, "candidateRowId and header are required.");
  if (!("value" in payload)) return jsonError(400, "value is required.");

  const { row, headers } = await resolveTableRowByColumn("BatchCandidatesTable", "Candidate Row ID", candidateRowId, token, base);
  if (row < 0) return jsonError(404, `Candidate row "${candidateRowId}" was not found.`);
  const colIdx = headers.indexOf(header);
  if (colIdx < 0) return jsonError(404, `Column "${header}" was not found in BatchCandidatesTable.`);

  const address = `${excelColumnLetter(colIdx)}${row}`;
  await graphWrite(`${base}/worksheets('BatchCandidatesTable')/range(address='${address}')`, token, { values: [[payload.value]] });
  return new Response(JSON.stringify({ ok: true }), { headers: { "Content-Type": "application/json", ...corsHeaders() } });
}

// Nicolas: "en los batches debe estar la opcion de eliminar candidatos por si nos equivocamos de
// ponerles en el batch que no es o algo asi" — resuelve la fila EN VIVO (mismo motivo que arriba,
// nunca un indice cacheado) y la borra de la tabla. resolveTableRowByColumn() devuelve el numero
// de fila de la HOJA (1-based, header=fila 1), no el indice de la TABLA que pide rows/itemAt —
// row-2 convierte uno al otro (fila 2 = primera fila de datos = indice 0).
async function doDeleteBatchCandidate(payload, token, base) {
  const candidateRowId = typeof payload.candidateRowId === "string" ? payload.candidateRowId.trim() : "";
  if (!candidateRowId) return jsonError(400, "candidateRowId is required.");
  const { row } = await resolveTableRowByColumn("BatchCandidatesTable", "Candidate Row ID", candidateRowId, token, base);
  if (row < 0) return jsonError(404, `Candidate row "${candidateRowId}" was not found.`);
  await graphDelete(`${base}/tables('BatchCandidatesTable')/rows/itemAt(index=${row - 2})`, token);
  return new Response(JSON.stringify({ ok: true }), { headers: { "Content-Type": "application/json", ...corsHeaders() } });
}

// Generico (antes doUploadCandidateCv, solo para CVs) — cualquier archivo real que un req
// necesite adjuntar (CV de un candidato, la captura de un correo que sustenta un Intake Waived,
// etc.) sube a una carpeta "{folder}/{positionId}/" al lado del Excel (no adentro del workbook),
// via PUT de contenido — hasta 4MB. folder se valida contra una lista blanca (mismo motivo que
// UPLOAD_FOLDERS en index.html) para que un payload no pueda escribir en cualquier ruta arbitraria
// del drive. fileContentBase64 nunca se registra ni se loguea, solo se reenvia a Graph.
const UPLOAD_FOLDERS = ["Candidate CVs", "Intake Waiver Evidence"];
async function doUploadFile(payload, token, env) {
  const folder = typeof payload.folder === "string" ? payload.folder : "";
  const positionId = typeof payload.positionId === "string" ? payload.positionId.trim() : "";
  const fileName = typeof payload.fileName === "string" ? payload.fileName.trim() : "";
  const fileContentBase64 = typeof payload.fileContentBase64 === "string" ? payload.fileContentBase64 : "";
  if (!UPLOAD_FOLDERS.includes(folder)) return jsonError(400, `Unknown upload folder "${folder}".`);
  if (!positionId || !fileName || !fileContentBase64) return jsonError(400, "positionId, fileName and fileContentBase64 are required.");

  const bytes = Uint8Array.from(atob(fileContentBase64), c => c.charCodeAt(0));
  if (bytes.byteLength > 4 * 1024 * 1024) return jsonError(413, "File is larger than 4MB.");

  const folderPath = env.FILE_PATH.replace(/\/[^/]+$/, "");
  // BUG REAL encontrado 2026-09-17 (mismo lado cliente, ver graphUploadFile()/ensureGraphFolder()
  // en index.html): PUT .../root:{path}:/content no crea carpetas intermedias que falten —
  // primer CV subido a un req sin adjuntos previos rompia con 404 ItemNotFound. Mismo fix aqui.
  // SEGUNDO BUG REAL, mismo dia: incluso con la carpeta ya creada, la subida seguia dando el
  // mismo 404 — demora real de propagacion de OneDrive/SharePoint (una carpeta recien creada por
  // POST no siempre queda visible de inmediato para una resolucion de path separada, milisegundos
  // despues). Si ensureGraphFolder() acaba de CREAR la carpeta mas profunda en esta misma
  // llamada, subimos por su item id directo (ya lo tenemos del response de creacion) en vez de
  // re-resolver el path completo desde la raiz.
  const freshFolderId = await ensureGraphFolder(`${folderPath}/${folder}/${positionId}`, token);
  const uploadUrl = freshFolderId
    ? `https://graph.microsoft.com/v1.0/me/drive/items/${freshFolderId}:/${encodeURIComponent(fileName)}:/content`
    : `https://graph.microsoft.com/v1.0/me/drive/root:${encodeFilePath(`${folderPath}/${folder}/${positionId}/${fileName}`)}:/content`;
  const resp = await fetch(uploadUrl, {
    method: "PUT",
    headers: { Authorization: `Bearer ${token}`, "Content-Type": "application/octet-stream" },
    body: bytes,
  });
  if (!resp.ok) return jsonError(502, `Graph error ${resp.status} on file upload: ${await resp.text()}`);
  const item = await resp.json();
  return new Response(JSON.stringify({ ok: true, fileLink: item.webUrl }), { headers: { "Content-Type": "application/json", ...corsHeaders() } });
}
// Crea cada nivel de carpeta que falte, uno por uno, tratando un 409 (ya existe) como exito —
// nunca conflictBehavior "replace", que borraria una carpeta ya existente con archivos adentro.
// Devuelve el item id de la carpeta mas profunda SOLO si se acaba de crear en esta misma llamada
// (201) — null si ya existia de antes (409), para que quien llama sepa si subir por id (recien
// creada, riesgo de demora de propagacion) o por path (ya existia, sin ese riesgo).
async function ensureGraphFolder(fullPath, token) {
  const segments = fullPath.split("/").filter(Boolean);
  let currentPath = "";
  let lastCreatedId = null;
  for (const seg of segments) {
    const parentPath = currentPath;
    currentPath += "/" + seg;
    const childrenUrl = parentPath
      ? `https://graph.microsoft.com/v1.0/me/drive/root:${encodeFilePath(parentPath)}:/children`
      : `https://graph.microsoft.com/v1.0/me/drive/root/children`;
    const res = await fetch(childrenUrl, {
      method: "POST",
      headers: { Authorization: `Bearer ${token}`, "Content-Type": "application/json" },
      body: JSON.stringify({ name: seg, folder: {}, "@microsoft.graph.conflictBehavior": "fail" }),
    });
    if (res.ok) {
      const item = await res.json();
      lastCreatedId = item.id;
    } else if (res.status === 409) {
      lastCreatedId = null;
    } else {
      throw new Error(`Could not create folder "${seg}": Graph API error (${res.status})`);
    }
  }
  return lastCreatedId;
}

// PIN-only lookup para el sign-in screen: el cliente solo tiene un PIN escrito, todavia no un
// nombre — encuentra a que reclutador pertenece en vez de comparar un par nombre+PIN. Un PIN
// duplicado entre 2 reclutadores (nunca deberia pasar, pero nada en el Excel lo impide) se
// trata como error en vez de adivinar cual de los dos es — mas seguro que loguear al primero
// que calce.
async function doIdentifyPin(pin, token, base) {
  const rowsResp = await graph(`${base}/tables('RecruitersTable')/rows?$select=values`, token);
  const matches = rowsResp.value
    .map(r => r.values[0])
    .filter(row => String(row[REC_COL.pin] ?? "") === pin);
  if (matches.length === 0) return jsonError(401, "PIN not recognized.");
  if (matches.length > 1) return jsonError(409, "This PIN is assigned to more than one recruiter — ask your admin to fix it.");
  const row = matches[0];
  return new Response(JSON.stringify({
    ok: true,
    recruiterName: row[REC_COL.name],
    email: row[REC_COL.email] || "",
  }), { headers: { "Content-Type": "application/json", ...corsHeaders() } });
}

// Busqueda en vivo de la fila real por Position ID, nunca un indice cacheado — mismo motivo
// que handleWritePipeline() de arriba (otra pestaña pudo haber borrado/agregado filas desde la
// ultima vez que se cargaron los datos).
async function resolvePositionExcelRow(positionId, token, base) {
  const idColResp = await graph(`${base}/tables('PositionsTable')/columns('Position ID')/range?$select=values`, token);
  const idValues = idColResp.values || [];
  for (let i = 1; i < idValues.length; i++) {
    if (idValues[i][0] === positionId) return i + 1; // fila real de Excel (1-based, datos empiezan en la 2)
  }
  return -1;
}

// 2026-12-02: ademas de escribir el campo, deja registrado en Activity (HistorialTable) quien lo cambio
// (recruiterName, ya verificado por PIN arriba), para que se vea en el tracker.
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

  // Quien hizo el cambio: queda en Activity con el reclutador verificado por PIN.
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

// author SIEMPRE es el recruiterName ya verificado por PIN arriba, nunca lo que venga en
// payload.author — evita que un PIN valido pueda firmar una accion con el nombre de otra
// persona.
async function doAppendHistorial(payload, recruiterName, token, base) {
  const positionId = typeof payload.positionId === "string" ? payload.positionId.trim() : "";
  const positionTitle = typeof payload.positionTitle === "string" ? payload.positionTitle : "";
  const text = typeof payload.text === "string" ? payload.text : "";
  const type = typeof payload.type === "string" ? payload.type : "manual";
  const date = typeof payload.date === "string" ? payload.date : new Date().toISOString().slice(0, 10);
  const time = typeof payload.time === "string" ? payload.time : "";
  if (!positionId || !text) return jsonError(400, "positionId and text are required.");

  // Mismo motivo que graphAppendPosition() en index.html (ver [[project_compensation_field]]):
  // rows/add exige el mismo numero EXACTO de columnas que la Tabla real ahora mismo. Time es
  // opcional/nuevo — si Nicolas todavia no agrego esa columna, mandar 7 valores contra una tabla
  // de 6 rompe TODO log de Activity, no solo el timestamp. Se lee el ancho real justo antes de
  // escribir y se recorta la fila a ese tamaño, nunca un numero fijo asumido de antemano.
  const headerResp = await graph(`${base}/tables('HistorialTable')/headerRowRange`, token);
  const colCount = (headerResp.values && headerResp.values[0] && headerResp.values[0].length) || 6;
  const fullRow = [positionId, `${positionTitle} ${positionId}`, date, type, text, recruiterName, time];
  await graphPost(`${base}/tables('HistorialTable')/rows/add`, token, {
    values: [fullRow.slice(0, colCount)],
  });
  return new Response(JSON.stringify({ ok: true }), { headers: { "Content-Type": "application/json", ...corsHeaders() } });
}

// BUG REAL encontrado 2026-10-08 (Nicolas preguntando si esto podia fallar como ya habia fallado
// antes con BatchCandidatesTable/HistorialTable): esta funcion escribia una fila de ancho FIJO (4
// columnas) sin leer el ancho real de BatchesTable primero, a diferencia de doAppendHistorial/
// doAppendBatchCandidate (arriba/abajo), que ya tienen este mismo fix desde el bug real de David.
// Hoy BatchesTable sigue teniendo exactamente 4 columnas asi que no truena, pero si alguna vez se
// le agrega una columna nueva (igual que paso con las otras dos tablas), esto habria vuelto a
// fallar con el mismo "Graph error 400... no coincide con las dimensiones del rango". Mismo fix
// preventivo aqui: leer el header real y ajustar la fila a ese ancho exacto antes de rows/add.
async function doAppendBatch(payload, token, base) {
  const positionId = typeof payload.positionId === "string" ? payload.positionId.trim() : "";
  const date = typeof payload.date === "string" ? payload.date : "";
  const batchType = typeof payload.batchType === "string" ? payload.batchType : "";
  const candidateCount = "candidateCount" in payload ? payload.candidateCount : "";
  if (!positionId || !date) return jsonError(400, "positionId and date are required.");

  const headerResp = await graph(`${base}/tables('BatchesTable')/headerRowRange`, token);
  const fullRow = [positionId, date, batchType, candidateCount];
  const colCount = (headerResp.values && headerResp.values[0] && headerResp.values[0].length) || fullRow.length;
  const row = colCount >= fullRow.length
    ? fullRow.concat(Array(colCount - fullRow.length).fill(""))
    : fullRow.slice(0, colCount);
  await graphPost(`${base}/tables('BatchesTable')/rows/add`, token, {
    values: [row],
  });
  return new Response(JSON.stringify({ ok: true }), { headers: { "Content-Type": "application/json", ...corsHeaders() } });
}

// Nicolas: opcion de borrar un batch entero (ej. uno de prueba, o logueado por error) — resuelto
// por Position ID + Date ya que BatchesTable no tiene un ID propio por fila, de atras hacia
// adelante para que los indices de las filas restantes nunca se corran a mitad de camino. Cascada
// a BatchCandidatesTable (candidatos logueados bajo ese mismo batch quedarian huerfanos si no) —
// envuelta en try/catch propio, esa tabla es opcional y no deberia tumbar el borrado del batch.
async function doDeleteBatch(payload, token, base) {
  const positionId = typeof payload.positionId === "string" ? payload.positionId.trim() : "";
  const date = typeof payload.date === "string" ? payload.date : "";
  if (!positionId || !date) return jsonError(400, "positionId and date are required.");

  const rowsResp = await graph(`${base}/tables('BatchesTable')/rows?$select=values`, token);
  const rows = rowsResp.value || [];
  for (let i = rows.length - 1; i >= 0; i--) {
    const v = rows[i].values[0];
    if (v[0] === positionId && excelValToDateStr(v[1]) === date) {
      await graphDelete(`${base}/tables('BatchesTable')/rows/itemAt(index=${i})`, token);
    }
  }
  try {
    const bcRowsResp = await graph(`${base}/tables('BatchCandidatesTable')/rows?$select=values`, token);
    const bcRows = bcRowsResp.value || [];
    for (let i = bcRows.length - 1; i >= 0; i--) {
      const v = bcRows[i].values[0];
      if (v[1] === positionId && excelValToDateStr(v[2]) === date) {
        await graphDelete(`${base}/tables('BatchCandidatesTable')/rows/itemAt(index=${i})`, token);
      }
    }
  } catch (err) {
    console.warn("Could not cascade-delete batch candidates (non-fatal):", err);
  }
  return new Response(JSON.stringify({ ok: true }), { headers: { "Content-Type": "application/json", ...corsHeaders() } });
}

function jsonError(status, message) {
  return new Response(JSON.stringify({ error: message }), {
    status,
    headers: { "Content-Type": "application/json", ...corsHeaders() },
  });
}
