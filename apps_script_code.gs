/**
 * LinkedIn Ads Dashboard - Live Data API
 *
 * Paste this whole file into Extensions > Apps Script of the LinkedIn Ads Data sheet,
 * then Deploy > Manage deployments > pencil icon > Version: New version > Deploy.
 * The Web App URL stays the same.
 *
 *   <URL>             -> ad performance rows from Sheet1 (unchanged)
 *   <URL>?type=leads  -> one row per lead from the live LinkedIn leads sheet, with its pipeline status
 *                        looked up by email in the manual leads tracker, plus the Form Map tab
 *
 * The leads response never includes names, emails, phone numbers, companies or notes,
 * because this web app is open to anyone with the URL.
 */

const SCRIPT_VERSION = 'leads-3';
const SHEET_NAME = 'Sheet1';
const FORM_MAP_SHEET = 'Form Map';
const LEADS_TRACKER_ID = '1dtJCM3_F5X1RR89FshbRecNgh9HL-tG6Hzse_PBRTh0';
const LEADS_TAB = 'Working sheet';
// Live LinkedIn leads sheet (filled automatically). Lead counts and lead quality come from here.
const LIVE_LEADS_ID = '1EbE3EXcANNANl2W8-reKrObDVRhTOeXWZgJp-FJGdzI';
const LIVE_TABS = [{tab:'PMDM'}, {tab:'PDV New'}, {tab:'PDV'}, {tab:'Old'}];

function doGet(e) {
  const type = e && e.parameter && e.parameter.type;
  let payload;
  try {
    payload = type === 'leads' ? getLeads(e.parameter.key) : getAdRows();
  } catch (err) {
    payload = { error: String(err && err.message || err), version: SCRIPT_VERSION };
  }
  payload.version = SCRIPT_VERSION;
  payload.generated_at = new Date().toISOString();
  return ContentService.createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

function getAdRows() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  const data = sheet.getDataRange().getValues();
  const col = {};
  data[0].forEach((h, i) => { col[String(h).trim()] = i; });

  const rows = [];
  for (let r = 1; r < data.length; r++) {
    const row = data[r];
    const dateIso = normalizeDate(row[col['Start Date (in UTC)']]);
    if (!dateIso) continue;
    rows.push({
      date: dateIso,
      campaign: String(row[col['Campaign Name']] || '').trim(),
      adset: String(row[col['Ad Set Name']] || '').trim(),
      adsetId: String(row[col['Ad Set ID']] || '').trim(),
      clicks: Number(row[col['Clicks']] || 0),
      spend: Number(row[col['Total Spent']] || 0),
      impressions: Number(row[col['Impressions']] || 0),
      leads: Number(row[col['Leads']] || 0),
      conversions: Number(row[col['Conversions']] || 0),
      status: String(row[col['Campaign Status']] || 'Active').trim(),
      campaignStart: normalizeDate(row[col['Campaign Start Date']]) || '',
      adsetStart: normalizeDate(row[col['Ad Set Start Date']]) || ''
    });
  }
  return { rows: rows };
}

function getLeads(key) {
  // ---- Form Map: Form Name | Ad Set ID | Ad Set Name | Campaign | Product ----
  const mapSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(FORM_MAP_SHEET);
  const formMap = [];
  if (mapSheet) {
    const m = mapSheet.getDataRange().getValues();
    for (let r = 1; r < m.length; r++) {
      const form = String(m[r][0] || '').trim();
      if (!form) continue;
      formMap.push({
        form: form,
        adsetId: String(m[r][1] || '').trim(),
        adset: String(m[r][2] || '').trim(),
        campaign: String(m[r][3] || '').trim(),
        product: String(m[r][4] || '').trim()
      });
    }
  }

  const filled = (v) => String(v === null || v === undefined ? '' : v).trim() !== '';
  const baseForm = (f) => String(f || '').trim().replace(/\s*\d+$/, '');
  const cleanEmail = (e) => String(e || '').trim().toLowerCase();

  // ---- Pipeline status from the manual leads tracker, keyed by email ----
  // Working sheet columns (1-based): A Date, B Form Name, I Personal Email, J Work Email, L Followup calls 1,
  // O Whatsapp, S Overall Status, T Not Interested, U Meeting, V Interest Evaluation, W Demo, X POC, Y Sale
  const ws = SpreadsheetApp.openById(LEADS_TRACKER_ID).getSheetByName(LEADS_TAB);
  const t = ws.getRange(2, 1, Math.max(ws.getLastRow() - 1, 1), 25).getValues();
  const statusByEmail = {};
  // Names and notes of positive responses are only returned with the right passcode.
  // Set it in Apps Script > Project Settings > Script properties, as PIPELINE_KEY.
  const secret = PropertiesService.getScriptProperties().getProperty('PIPELINE_KEY');
  const unlocked = !!secret && String(key || '') === secret;
  const positives = [];
  t.forEach(row => {
    const st = String(row[18] || '').trim();
    if (st === 'Interested' || filled(row[20])) {
      const p = {
        date: normalizeLeadDate(row[0]) || '',
        form: baseForm(row[1]),
        status: st || 'Interested',
        responseDate: dateText(row[15]),
        meeting: dateText(row[20]).slice(0, 60),
        evaluation: dateText(row[21]).slice(0, 60),
        demo: dateText(row[22]).slice(0, 60),
        poc: dateText(row[23]).slice(0, 60),
        sale: dateText(row[24]).slice(0, 60)
      };
      if (unlocked) {
        p.name = (String(row[2] || '') + ' ' + String(row[3] || '')).trim();
        p.company = String(row[4] || '').trim();
        p.title = String(row[6] || '').trim();
        p.notes = String(row[17] || '').trim().slice(0, 300);
      }
      positives.push(p);
    }
  });
  t.forEach(row => {
    const rec = {
      called: filled(row[11]),
      whatsapp: /shared|sent/i.test(String(row[14] || '')),
      status: String(row[18] || '').trim(),
      notInterested: filled(row[19]),
      meeting: filled(row[20]),
      evaluation: filled(row[21]),
      demo: filled(row[22]),
      poc: filled(row[23]),
      sale: filled(row[24])
    };
    [cleanEmail(row[8]), cleanEmail(row[9])].forEach(e => { if (e && e.indexOf('@') > 0) statusByEmail[e] = rec; });
  });

  // ---- Leads from the live LinkedIn leads sheet (filled automatically) ----
  const live = SpreadsheetApp.openById(LIVE_LEADS_ID);
  const leads = [];
  const seen = {};
  LIVE_TABS.forEach(cfg => {
    const sh = live.getSheetByName(cfg.tab);
    if (!sh || sh.getLastRow() < 2) return;
    const v = sh.getDataRange().getValues();
    const col = {};
    v[0].forEach((h, i) => { col[String(h).trim().toLowerCase()] = i; });
    const ci = (names) => { for (const n of names) if (col[n] !== undefined) return col[n]; return -1; };
    const iForm = ci(['form', 'form name', 'form_name']);
    const iDate = ci(['date', 'created', 'created_time', 'created_date']);
    const iEmail = ci(['email', 'email address', 'work email']);
    const iTitle = ci(['title', 'job title']);
    if (iForm < 0) return;
    for (let r = 1; r < v.length; r++) {
      const form = baseForm(v[r][iForm]);
      if (!form) continue;
      const email = iEmail >= 0 ? cleanEmail(v[r][iEmail]) : '';
      const key = email ? email + '|' + form.toLowerCase() : '';
      if (key) { if (seen[key]) continue; seen[key] = true; }
      const st = email ? statusByEmail[email] : null;
      leads.push(Object.assign({
        date: normalizeLeadDate(iDate >= 0 ? v[r][iDate] : '') || '',
        form: form,
        seniority: seniorityOf(iTitle >= 0 ? v[r][iTitle] : ''),
        inTracker: !!st
      }, st || {called:false, whatsapp:false, status:'', notInterested:false, meeting:false, evaluation:false, demo:false, poc:false, sale:false}));
    }
  });
  return { leads: leads, formMap: formMap, positives: positives, unlocked: unlocked };
}

function dateText(v) {
  if (Object.prototype.toString.call(v) === '[object Date]') return isoFromDate(v);
  return String(v === null || v === undefined ? '' : v).trim();
}

function seniorityOf(title) {
  const t = ' ' + String(title || '').toLowerCase().replace(/[^a-z0-9]+/g, ' ') + ' ';
  if (!t.trim()) return 'Not given';
  if (/ (student|intern|fresher|seeking|open to work|aspiring|trainee) /.test(t)) return 'Student or job seeker';
  if (/ (chief|ceo|cto|cio|ciso|cfo|coo|cdo|cpo|cxo|founder|cofounder|co founder|owner|president|managing director|md|partner|chairman) /.test(t)) return 'CXO or founder';
  if (/ (vp|svp|evp|avp|vice president|head|gm|general manager) /.test(t)) return 'VP or head';
  if (/ director /.test(t)) return 'Director';
  if (/ (manager|lead|principal|architect|specialist|consultant) /.test(t)) return 'Manager or specialist';
  return 'Other';
}

function normalizeDate(val) {
  // Handles real Date objects and text like "6/4/2026" (M/D/YYYY) or "06-04-2026" (MM-DD-YYYY)
  if (Object.prototype.toString.call(val) === '[object Date]') return isoFromDate(val);
  const s = String(val).trim();
  let m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m) return `${m[3]}-${m[1].padStart(2,'0')}-${m[2].padStart(2,'0')}`;
  m = s.match(/^(\d{2})-(\d{2})-(\d{4})$/);
  if (m) return `${m[3]}-${m[1]}-${m[2]}`;
  return null;
}

function normalizeLeadDate(val) {
  // The leads tracker mixes formats: ISO timestamps, YYYY-MM-DD, DD-MM-YYYY, M/D/YYYY and "December 7, 2026, 5:12 AM"
  if (Object.prototype.toString.call(val) === '[object Date]') return isoFromDate(val);
  const s = String(val).trim();
  let m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return `${m[1]}-${m[2]}-${m[3]}`;
  m = s.match(/^(\d{1,2})-(\d{1,2})-(\d{4})$/);
  if (m) return `${m[3]}-${m[2].padStart(2,'0')}-${m[1].padStart(2,'0')}`;
  m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m) return `${m[3]}-${m[1].padStart(2,'0')}-${m[2].padStart(2,'0')}`;
  m = s.match(/^([A-Za-z]+) (\d{1,2}), (\d{4})/);
  if (m) {
    const mi = ['january','february','march','april','may','june','july','august','september','october','november','december'].indexOf(m[1].toLowerCase());
    if (mi >= 0) return `${m[3]}-${String(mi + 1).padStart(2,'0')}-${m[2].padStart(2,'0')}`;
  }
  return null;
}

function isoFromDate(val) {
  const tz = Session.getScriptTimeZone();
  return Utilities.formatDate(val, tz, 'yyyy-MM-dd');
}
