// Pruebas de aceptacion del tracker. Cada prueba verifica una regla del skill (Irth Recruiting Workflows)
// o un comportamiento que Nicolas pidio. Se corren en la consola de la pagina ya cargada (demo o en vivo):
//   1. Abre la pagina del tracker y la consola del navegador (F12).
//   2. Pega este archivo completo y presiona Enter.
//   3. Escribe: runAcceptanceTests()
// Devuelve una lista PASS/FAIL. Si alguna falla, la regla no se esta cumpliendo y hay que revisarla.
function runAcceptanceTests(){
  const results = [];
  const check = (name, fn) => {
    try { const ok = fn(); results.push({name, ok: !!ok}); }
    catch(e){ results.push({name, ok: false, error: String(e && e.message || e)}); }
  };
  const d = (s) => parseD(s);
  const daysFromToday = (n) => { const x = new Date(); x.setDate(x.getDate() - n); return x.toISOString().slice(0,10); };

  // 1. Dias habiles: un festivo de Colombia no cuenta. Lun 7 dic 2026 a Mie 9 dic: el 8 es festivo.
  check("business days skip Colombian holiday (Dec 8, 2026)", () => bizDaysBetween(d("2026-12-07"), d("2026-12-09")) === 1);

  // 2. Codigo de job: "SE 005" y "SE-005" son el mismo codigo.
  check("job code ignores dash, space and case", () => normalizeJobCode("SE 005") === normalizeJobCode("se-005") && normalizeJobCode("SE-005") === "SE005");

  // 3. Feedback: una nota del reclutador NO cuenta como feedback del hiring manager.
  check("recruiter note does not clear the feedback clock", () => {
    const p = {id: "TEST-1", recruiter: "Test", batchCandidates: [], remarksHistory: [
      {date: daysFromToday(10), time: "09:00", type: "action", author: "Test", text: "Ana's status changed from Hiring Manager Review to Technical Interview."},
      {date: daysFromToday(0), time: "09:00", type: "candidateNote", author: "Test", text: "Remark logged for Ana: follow-up sent."}
    ], extra: []};
    return candidateFeedbackCadence(p, {id: "c1", name: "Ana", status: "Technical Interview"}).overdue === true;
  });

  // 4. Sin handover no hay credito extra: el rol solo aparece a su dueño.
  check("no handover: only the owner sees the requisition", () => {
    const p = {id: "TEST-2", recruiter: "David", batchCandidates: [{id: "c2", name: "Ana", status: "Technical Interview"}], remarksHistory: [
      {date: daysFromToday(4), time: "09:00", type: "action", author: "Nicolas", text: "Ana's status changed from Hiring Manager Review to Technical Interview."}
    ], extra: []};
    return positionInvolvesRecruiter(p, "David") === true && positionInvolvesRecruiter(p, "Nicolas") === false;
  });

  // 5. Handover con primera entrevista ANTES del traspaso: el original conserva el candidato y el rol.
  check("handover after first interview: original keeps the requisition", () => {
    const p = {id: "TEST-3", recruiter: "Pratik", handoffFrom: "David", handoffDate: daysFromToday(2), batchCandidates: [{id: "c3", name: "Ana", status: "Technical Interview"}], remarksHistory: [
      {date: daysFromToday(6), time: "09:00", type: "action", author: "David", text: "Ana's status changed from Hiring Manager Review to Technical Interview."}
    ], extra: []};
    return positionInvolvesRecruiter(p, "David") === true && positionInvolvesRecruiter(p, "Pratik") === true;
  });

  // 6. Handover con primera entrevista DESPUES del traspaso: el original ya no ve el rol.
  check("handover before first interview: original does not keep it", () => {
    const p = {id: "TEST-4", recruiter: "Pratik", handoffFrom: "David", handoffDate: daysFromToday(6), batchCandidates: [{id: "c4", name: "Ana", status: "Technical Interview"}], remarksHistory: [
      {date: daysFromToday(2), time: "09:00", type: "action", author: "Pratik", text: "Ana's status changed from Hiring Manager Review to Technical Interview."}
    ], extra: []};
    return positionInvolvesRecruiter(p, "David") === false && positionInvolvesRecruiter(p, "Pratik") === true;
  });

  // 7. Handover: la etiqueta dice "Handover to" con el reclutador actual.
  check("handover label reads 'Handover to <current recruiter>'", () => {
    const p = {id: "TEST-5", title: "Role", recruiter: "Pratik Kurhekar", handoffFrom: "Nicolas", handoffAcceptedDate: daysFromToday(1), batchCandidates: [], remarksHistory: [], extra: []};
    return posLabel(p).includes("Handover to Pratik Kurhekar");
  });

  // 8. Cuarentena: una fila con Position ID invalido se aparta y no entra al tracker.
  check("malformed Position ID is quarantined, valid row kept", () => {
    const headers = ["Position ID", "Position Title", "Client", "Hiring Manager", "Recruiter", "Status"];
    const kept = quarantinePositionRows(headers, [["SE-001","A","C","H","R","Submitted"], ["??", "B", "C", "H", "R", "Submitted"]]);
    return kept.length === 1 && SCHEMA_QUARANTINE.rows.length === 1 && SCHEMA_QUARANTINE.rows[0].sheetRow === 3;
  });

  // 9. Cuarentena: si falta una columna requerida, queda registrada para revision.
  check("missing required column is recorded for review", () => {
    quarantinePositionRows(["Position ID", "Position Title"], [["SE-001", "A"]]);
    return SCHEMA_QUARANTINE.missing.includes("Recruiter") && SCHEMA_QUARANTINE.missing.includes("Status");
  });

  // 10. Filtro de codigo: un codigo que no existe no coincide con ninguna req.
  check("job code filter matches nothing for an unknown code", () => !POSITIONS.map(p => normalizeJobCode(p.id)).includes(normalizeJobCode("ZZ-999")));

  // 11. Nombre de estado: la posicion usa "Client Review" (el mismo nombre del skill).
  check("position status name is 'Client Review' (matches the skill)", () => STATUS_ORDER.includes("Client Review") && !STATUS_ORDER.includes("Client Interview"));

  // 12. Marcas de datos: una requisicion en Client Review sin candidatos en entrevista se marca.
  check("data check flags Client Review with no interview candidate", () => positionDataIssues({id: "TEST-6", status: "Client Review", batchCandidates: [{id: "c6", name: "Ana", status: "Hiring Manager Review"}], remarksHistory: [], extra: []}).length >= 1);

  const passed = results.filter(r => r.ok).length;
  console.table(results);
  console.log(`Acceptance tests: ${passed}/${results.length} passed`);
  return results;
}
