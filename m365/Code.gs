/**
 * LTR KSA – Warehouse Audit · back end (Google Apps Script web app)
 * Receives each submitted audit from the QR app and emails it (PDF attached) to the company inbox.
 * Power Automate ("Warehouse Audit – reports to auditor and Teams") then forwards it to the auditor
 * from the company mailbox, posts it in the Teams channel and saves the PDF in the channel files.
 * Nothing is stored in Google Drive; the Gmail sent copy is deleted straight away.
 *
 * Deploy > New deployment > Web app · Execute as: Me · Who has access: Anyone
 */
var INBOX = 'a.mani@lagardere-tr.com';
var SENDER_NAME = 'Lagardère Travel Retail Saudi Arabia';
var DOMAINS = ['lagardere-tr.com'];

function doGet(e) {
  return json_({ ok: true, service: 'LTR KSA Warehouse Audit back end' });
}

function doPost(e) {
  var out;
  try {
    var body = JSON.parse(e.postData.contents);
    out = route_(body.action, body.data || {});
  } catch (err) {
    out = { ok: false, error: String(err && err.message ? err.message : err) };
  }
  return json_(out);
}

function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function route_(action, data) {
  switch (action) {
    case 'config': return { ok: true, domains: DOMAINS };
    case 'submit': return submit_(data);
    default: return { ok: false, error: 'Not available' };
  }
}

function esc_(s) { return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }
function validEmail_(s) { return /^[^\s@;,]+@[^\s@;,]+\.[^\s@;,]+$/.test(String(s || '').trim()); }

function submit_(d) {
  var s = d.summary || {};
  var a = d.audit || {};
  // drafts (no PDF) are only acknowledged
  if (!d.pdf) return { ok: true, saved: 'draft' };

  var g = a.general || {};
  var sub = [s.loc, g.ctype ? cap_(g.ctype) + ' check' : '', g.shift ? cap_(g.shift) + ' shift' : ''].filter(String).join(' · ');
  var pct = s.pct == null ? '' : Math.round(s.pct) + '%';
  var subject = 'AUDIT – ' + s.code + ' ' + s.wh + ' – ' + s.level + ' – ' + (pct ? pct + ' – ' : '') + s.rating;
  var areaHtml = String(s.areas || '');
  var crit = Number(s.crit || 0);
  var auditor = String(s.email || '').trim();

  var html = '<div style="font-family:Arial,sans-serif;max-width:620px">' +
    '<div style="background:#00305E;color:#fff;padding:12px 16px;border-radius:8px;font-weight:bold">AUDIT – ' + esc_(s.code + ' ' + s.wh) +
    '<br><span style="font-weight:normal">' + esc_(s.level) + '</span></div>' +
    '<div style="border:2px solid #E6007E;border-radius:8px;margin-top:10px;text-align:center">' +
    '<div style="padding:10px;font-weight:bold">' + esc_(s.wh) + ' (' + esc_(s.code) + ')<br><span style="font-weight:normal;color:#666">' + esc_(sub) + '</span></div>' +
    '<div style="font-size:34px;font-weight:bold;padding:6px">' + esc_(pct || '–') + '</div>' +
    '<div style="background:#E6007E;color:#fff;padding:10px">Score ' + esc_(s.pts) + '/' + esc_(s.max) + ' · by ' + esc_(s.aud) + (s.role ? ' (' + esc_(s.role) + ')' : '') +
    '<br><b style="color:#fff">' + esc_(s.rating) + '</b></div></div>' +
    (s.summary ? '<p>' + esc_(s.summary).replace(/\n/g, '<br>') + '</p>' : '') +
    (crit ? '<p style="color:#c4003c"><b>Critical findings (' + crit + '):</b> ' + esc_(s.critList) + '</p>' : '') +
    (areaHtml ? '<p style="color:#2e8b57"><b>Areas:</b> ' + esc_(areaHtml) + '</p>' : '') +
    '<p style="color:#888;font-size:12px">Full report attached (PDF). Audit ID ' + esc_(s.id) + '.</p>' +
    '<p style="color:#888;font-size:11px">Auditor email: ' + esc_(validEmail_(auditor) ? auditor : INBOX) + ' ;</p></div>';

  var pdfBlob = Utilities.newBlob(Utilities.base64Decode(d.pdf), 'application/pdf', d.pdfName || ('AUDIT_' + s.code + '.pdf'));
  try {
    GmailApp.sendEmail(INBOX, subject, 'Warehouse audit report attached (PDF).', {
      name: SENDER_NAME, replyTo: INBOX, htmlBody: html, attachments: [pdfBlob]
    });
  } catch (err) {
    return { ok: false, error: 'Email could not be sent: ' + (err && err.message ? err.message : err) };
  }
  cleanSent_(subject);
  return { ok: true, emailed: validEmail_(auditor) ? auditor : INBOX };
}

function cap_(s) { s = String(s || ''); return s.charAt(0).toUpperCase() + s.slice(1); }

// delete the Gmail sent copy (keeps the personal mailbox clean and free of company data)
function cleanSent_(subject) {
  try {
    Utilities.sleep(1500);
    var q = 'in:sent to:' + INBOX + ' subject:"' + subject.replace(/"/g, '') + '" newer_than:1d';
    GmailApp.search(q, 0, 5).forEach(function (t) { t.moveToTrash(); });
  } catch (e) { }
}

/** Run once from the editor to grant permissions (sends nothing). */
function authorize() { GmailApp.getInboxUnreadCount(); }
