// LTR KSA – Warehouse Audit: scores one Microsoft Forms response, saves it to the dashboard tables
// and returns the HTML audit report (Power Automate converts it to PDF and emails it).
interface Result { html: string; fileName: string; subject: string; score: number; rating: string; store: string; level: string; businessLine: string; auditorEmail: string; critical: number; }
interface KeyRow { code: string; bl: string; level: string; area: string; areaTitle: string; text: string; w: number; crit: boolean; ty: string; }

function main(workbook: ExcelScript.Workbook, responseJson: string, responder: string, submitDate: string, responseId: string): Result {
  const resp = JSON.parse(responseJson) as Record<string, string>;
  // ---- reference tables
  const keyVals = workbook.getTable("tblKey").getRangeBetweenHeaderAndTotal().getValues();
  const KEY: Record<string, KeyRow> = {}; const byItem: Record<string, string> = {};
  for (const r of keyVals) {
    const k: KeyRow = { code: String(r[0]), bl: String(r[1]), level: String(r[2]), area: String(r[3]), areaTitle: String(r[4]), text: String(r[5]), w: Number(r[6]) || 1, crit: String(r[7]) === "Y", ty: String(r[8]) };
    KEY[k.code] = k; if (r[9]) byItem[String(r[9])] = k.code;
  }
  const roles: Record<string, string> = {};
  for (const r of workbook.getTable("tblFormMap").getRangeBetweenHeaderAndTotal().getValues()) roles[String(r[0])] = String(r[1]);
  const stores: Record<string, string[]> = {};
  for (const r of workbook.getTable("tblStores").getRangeBetweenHeaderAndTotal().getValues()) stores[String(r[0])] = [String(r[1]), String(r[2]), String(r[3])];

  // ---- read the response
  let level = "", storeTxt = "", date = "", auditor = "", team = "", findings: string[] = [], measures: string[] = [];
  const ans: Record<string, string> = {};
  const codeOf = (s: string): string => { const m = s.match(/\[([A-Z0-9]+)\]/); return m ? m[1] : ""; };
  for (const id of Object.keys(resp)) {
    const v = resp[id] === null || resp[id] === undefined ? "" : String(resp[id]);
    if (!v) continue;
    const role = roles[id] || "";
    if (role === "level") level = v;
    else if (role.indexOf("store_") === 0) storeTxt = v;
    else if (role === "date") date = v;
    else if (role === "auditor") auditor = v;
    else if (role === "team") team = v;
    else if (role === "findings") findings.push(v);
    else if (role === "measure") measures.push(v);
    else if (byItem[id]) ans[byItem[id]] = v;
    else if (v.charAt(0) === "{") { // Likert returned as one JSON object: {"[CODE] statement": "answer"}
      try { const o = JSON.parse(v) as Record<string, string>; for (const st of Object.keys(o)) { const c = codeOf(st); if (c && KEY[c]) ans[c] = String(o[st]); } } catch (e) { }
    }
  }
  const LV: Record<string, string> = { "Executive Walk-through": "EXEC", "Compliance & Operations Audit": "HEAD", "Daily Warehouse Check": "DAILY" };
  const lv = LV[level] || "HEAD";
  const storeCode = storeTxt.split(" · ")[0].trim();
  const st = stores[storeCode] || [storeTxt, "", ""];
  const bl = st[1] || (storeTxt.split("— ")[1] || "").trim();
  const dt = (date || submitDate || "").slice(0, 10);
  const month = dt.slice(0, 7);
  const ymd = dt.split("-").map(x => Number(x));
  const serial = ymd.length === 3 && ymd[0] ? (Date.UTC(ymd[0], ymd[1] - 1, ymd[2]) - Date.UTC(1899, 11, 30)) / 86400000 : 0;

  // ---- score
  const VAL: Record<string, number> = { "Fully compliant": 1, "Satisfactory": 0.75, "To be improved": 0.4, "Not compliant": 0, "Met": 1, "Partly met": 0.5, "Not met": 0, "Yes": 1, "No": 0 };
  let pts = 0, max = 0, crit = 0, nc = 0;
  const areas: Record<string, number[]> = {}; const areaOrder: string[] = []; const critList: string[] = []; const ncList: string[] = [];
  const codes = Object.keys(KEY).filter(c => KEY[c].level === lv && KEY[c].bl === bl);
  for (const c of codes) {
    const k = KEY[c]; if (areaOrder.indexOf(k.area) < 0) areaOrder.push(k.area);
    const a = ans[c]; if (!a || a === "N/A" || VAL[a] === undefined) continue;
    const v = VAL[a]; pts += v * k.w; max += k.w;
    if (!areas[k.area]) areas[k.area] = [0, 0]; areas[k.area][0] += v * k.w; areas[k.area][1] += k.w;
    if (v === 0) { nc++; ncList.push(c); if (k.crit) { crit++; critList.push(c); } }
  }
  const score = max ? Math.round(pts / max * 1000) / 10 : 0;
  const band = (p: number): string => p >= 90 ? "Excellent" : p >= 80 ? "Good" : p >= 70 ? "Needs improvement" : "Unsatisfactory";
  const rating = crit > 0 ? "Not compliant" : band(score);
  const LVN: Record<string, string> = { EXEC: "Executive Walk-through", HEAD: "Compliance & Operations Audit", DAILY: "Daily Warehouse Check" };
  const lvName = level || LVN[lv];

  // ---- save to dashboard tables
  const rid = responseId || ("R" + Date.now());
  const tR = workbook.getTable("tblResults");
  const existing = tR.getColumnByName("ResponseID").getRangeBetweenHeaderAndTotal().getValues().map(x => String(x[0]));
  const putRows = (t: ExcelScript.Table, rows: (string | number)[][]) => {
    const body = t.getRangeBetweenHeaderAndTotal(); const first = body.getValues();
    if (first.length === 1 && String(first[0][0]) === "") { body.getRow(0).setValues([rows[0]]); rows = rows.slice(1); }
    if (rows.length) t.addRows(-1, rows);
  };
  if (existing.indexOf(rid) < 0) {
    putRows(tR, [[rid, serial, month, lv, lvName, storeCode, st[0], bl, auditor, responder, score, rating, crit, nc, critList.join(", "), findings.join("\n"), measures.join("\n"), team, submitDate]]);
    const tA = workbook.getTable("tblAreas"); const rows: (string | number)[][] = [];
    for (const ar of areaOrder) if (areas[ar] && areas[ar][1]) { const k = KEY[codes.filter(c => KEY[c].area === ar)[0]]; rows.push([rid, serial, month, lv, storeCode, bl, ar, k.areaTitle, Math.round(areas[ar][0] / areas[ar][1] * 1000) / 10]); }
    if (rows.length) putRows(tA, rows);
  }

  // ---- HTML report
  const esc = (s: string): string => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
  const col = (p: number): string => p >= 90 ? "#2e8b57" : p >= 80 ? "#5a9e5c" : p >= 70 ? "#d89400" : "#c4003c";
  const aCol = (a: string): string => VAL[a] === undefined ? "#777" : VAL[a] >= 0.75 ? "#2e8b57" : VAL[a] >= 0.4 ? "#d89400" : "#c4003c";
  const blName: Record<string, string> = { "DF": "Duty Free", "F&B": "Food & Beverage", "DP": "Duty Paid" };
  let h = `<html><head><meta charset="utf-8"><style>body{font-family:Arial,Helvetica,sans-serif;color:#3C3C3C;font-size:10pt}h1{color:#00305E;font-size:18pt;margin:0}h2{background:#00305E;color:#fff;font-size:11pt;padding:5px 8px;margin:14px 0 6px}table{border-collapse:collapse;width:100%}td,th{border:1px solid #ccd;padding:4px 6px;vertical-align:top;font-size:9pt}th{background:#eef1f6;color:#00305E;text-align:left}.k{color:#777;font-size:8pt}</style></head><body>`;
  h += `<table style="border:none"><tr><td style="border:none"><span style="font-size:20pt;font-weight:bold;color:#00305E">Lagardère</span><br><span style="color:#E6007E;font-weight:bold;font-size:9pt">TRAVEL RETAIL · SAUDI ARABIA</span></td><td style="border:none;text-align:right"><span style="font-size:9pt;color:#777">Warehouse Audit Report</span></td></tr></table>`;
  h += `<div style="border-top:4px solid #E6007E;margin:6px 0 10px"></div><h1>AUDIT – ${esc(storeCode)} · ${esc(st[0])}</h1>`;
  h += `<p style="margin:4px 0 10px"><b>${esc(lvName)}</b> · Business line: <b>${esc(bl)} – ${esc(blName[bl] || "")}</b> · ${esc(st[2])}</p>`;
  h += `<table width="100%" cellpadding="4" cellspacing="0" border="1"><tr><th>Audit date</th><td>${esc(dt)}</td><th>Auditor</th><td>${esc(auditor)}<br><span class="k">${esc(responder)}</span></td></tr><tr><th>Persons met</th><td colspan="3">${esc(team)}</td></tr></table>`;
  h += `<table width="100%" cellpadding="6" cellspacing="0" border="1" style="margin-top:10px"><tr><td style="text-align:center;width:33%"><div style="font-size:26pt;font-weight:bold;color:${col(score)}">${score}%</div><div class="k">Overall score</div></td><td style="text-align:center;width:33%"><div style="font-size:16pt;font-weight:bold;color:${crit ? "#c4003c" : col(score)}">${rating}</div><div class="k">Rating</div></td><td style="text-align:center"><div style="font-size:18pt;font-weight:bold;color:${crit ? "#c4003c" : "#00305E"}">${crit} / ${nc}</div><div class="k">Critical / all non-compliant checks</div></td></tr></table>`;
  if (critList.length) { h += `<h2>⚠ Critical non-compliance</h2><table width="100%" cellpadding="4" cellspacing="0" border="1">`; for (const c of critList) h += `<tr><td style="width:60px"><b>${c}</b></td><td>${esc(KEY[c].text)}</td></tr>`; h += `</table>`; }
  h += `<h2>Score by area</h2><table width="100%" cellpadding="4" cellspacing="0" border="1"><tr><th>Area</th><th style="width:70px">Score</th></tr>`;
  for (const ar of areaOrder) { const k = KEY[codes.filter(c => KEY[c].area === ar)[0]]; const s = areas[ar] && areas[ar][1] ? Math.round(areas[ar][0] / areas[ar][1] * 1000) / 10 : -1; h += `<tr><td>${esc(ar)} · ${esc(k.areaTitle)}</td><td style="font-weight:bold;color:${s < 0 ? "#777" : col(s)}">${s < 0 ? "N/A" : s + "%"}</td></tr>`; }
  h += `</table>`;
  if (findings.length) h += `<h2>Findings & required actions</h2><div>${esc(findings.join("\n")).replace(/\n/g, "<br>")}</div>`;
  if (measures.length) h += `<h2>Key measurements / observations</h2><div>${esc(measures.join("\n")).replace(/\n/g, "<br>")}</div>`;
  h += `<h2>Checklist detail</h2>`;
  for (const ar of areaOrder) {
    const cs = codes.filter(c => KEY[c].area === ar);
    h += `<table width="100%" cellpadding="4" cellspacing="0" border="1" style="margin-bottom:6px"><tr><th colspan="3">${esc(ar)} · ${esc(KEY[cs[0]].areaTitle)}</th></tr>`;
    for (const c of cs) { const a = ans[c] || "–"; h += `<tr><td style="width:55px">${c}${KEY[c].crit ? " ⚠" : ""}</td><td>${esc(KEY[c].text)}</td><td style="width:95px;font-weight:bold;color:${aCol(a)}">${esc(a)}</td></tr>`; }
    h += `</table>`;
  }
  h += `<p class="k" style="margin-top:14px">Scoring: weighted average of answered checks (N/A excluded). Any critical check answered Not compliant / No / Not met makes the audit Not compliant. Bands: ≥90 Excellent · ≥80 Good · ≥70 Needs improvement · &lt;70 Unsatisfactory.<br>Lagardère Travel Retail Saudi Arabia · Response ${esc(rid)}</p></body></html>`;

  const fileName = `AUDIT – ${storeCode} – ${lvName} – ${dt}`.replace(/[\\/:*?"<>|]/g, "-");
  return { html: h, fileName: fileName, subject: `AUDIT – ${storeCode} – ${lvName} – ${dt} – ${score}% ${rating}`, score: score, rating: rating, store: storeCode, level: lv, businessLine: bl, auditorEmail: responder, critical: crit };
}
