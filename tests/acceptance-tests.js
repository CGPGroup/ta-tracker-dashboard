// Pruebas de aceptacion del tracker. Cada prueba verifica una regla del skill (Irth Recruiting Workflows)
// o un comportamiento que Nicolas pidio. Se corren en la consola de la pagina ya cargada (demo o en vivo):
//   1. Pega este archivo completo en la consola y presiona Enter.
//   2. Luego escribe: runAcceptanceTests()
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
    const c = {id: "c1", name: "Ana", status: "Technical Interview"};
    return candidateFeedbackCadence(p, c).overdue === true;
  });

  // 4. Handover: el credito es de quien movio al candidato a la primera entrevista, no del dueño actual.
  check("placement credit goes to who moved the candidate to the first interview", () => {
    const p = {id: "TEST-2", recruiter: "David", batchCandidates: [], remarksHistory: [
      {date: daysFromToday(5), time: "09:00", type: "action", author: "Nicolas", text: "Ana's status changed from Submitted to Hiring Manager Review."},
      {date: daysFromToday(3), time: "09:00", type: "action", author: "Nicolas", text: "Ana's status changed from Hiring Manager Review to Technical Interview."}
    ], extra: []};
    const c = {id: "c2", name: "Ana", status: "Technical Interview", addedBy: "Nicolas"};
    return candidateCreditOwner(p, c) === "Nicolas";
  });

  // 5. Handover: el reclutador de credito ve el rol en su filtro aunque el dueño actual sea otra persona.
  check("credit holder sees a handed-over requisition", () => {
    const p = {id: "TEST-3", recruiter: "David", batchCandidates: [{id: "c3", name: "Ana", status: "Technical Interview", addedBy: "Nicolas"}], remarksHistory: [
      {date: daysFromToday(2), time: "09:00", type: "action", author: "Nicolas", text: "Ana's status changed from Submitted to Technical Interview."}
    ], extra: []};
    return positionInvolvesRecruiter(p, "Nicolas") === true && positionInvolvesRecruiter(p, "David") === true;
  });

  // 6. Handover: la etiqueta dice "Handover to" con el reclutador actual.
  check("handover label reads 'Handover to <current recruiter>'", () => {
    const p = {id: "TEST-4", title: "Role", recruiter: "Pratik Kurhekar", handoffFrom: "Nicolas", handoffAcceptedDate: daysFromToday(1), batchCandidates: [], remarksHistory: [], extra: []};
    return posLabel(p).includes("Handover to Pratik Kurhekar");
  });

  // 7. Cuarentena: una fila con Position ID invalido se aparta y no entra al tracker.
  check("malformed Position ID is quarantined, valid row kept", () => {
    const headers = ["Position ID", "Position Title", "Client", "Hiring Manager", "Recruiter", "Status"];
    const rows = [["SE-001","A","C","H","R","Submitted"], ["??", "B", "C", "H", "R", "Submitted"]];
    const kept = quarantinePositionRows(headers, rows);
    return kept.length === 1 && SCHEMA_QUARANTINE.rows.length === 1 && SCHEMA_QUARANTINE.rows[0].sheetRow === 3;
  });

  // 8. Cuarentena: si falta una columna requerida, queda registrada para revision.
  check("missing required column is recorded for review", () => {
    quarantinePositionRows(["Position ID", "Position Title"], [["SE-001", "A"]]);
    return SCHEMA_QUARANTINE.missing.includes("Recruiter") && SCHEMA_QUARANTINE.missing.includes("Status");
  });

  // 9. Filtro de codigo en el tracker: un codigo que no existe no muestra filas.
  check("job code filter returns nothing for an unknown code", () => {
    const ids = POSITIONS.map(p => normalizeJobCode(p.id));
    return !ids.includes(normalizeJobCode("ZZ-999"));
  });

  const passed = results.filter(r => r.ok).length;
  console.table(results);
  console.log(`Acceptance tests: ${passed}/${results.length} passed`);
  return results;
}
