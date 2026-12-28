/**
 * LinkedIn Ads Dashboard - Live Data API
 *
 * Paste this whole file into Extensions > Apps Script of the LinkedIn Ads Data sheet,
 * then Deploy > Manage deployments > pencil icon > Version: New version > Deploy.
 * The Web App URL stays the same.
 *
 *   <URL>             -> ad performance rows from Sheet1 (unchanged)
 *   <URL>?type=leads  -> lead pipeline rows from the LinkedIn leads tracker + the Form Map tab
 *
 * The leads response never includes names, emails, phone numbers, companies or notes,
 * because this web app is open to anyone with the URL.
 */

const SHEET_NAME = 'Sheet1';
const FORM_MAP_SHEET = 'Form Map';
const LEADS_TRACKER_ID = '1dtJCM3_F5X1RR89FshbRecNgh9HL-tG6Hzse_PBRTh0';
const LEADS_TAB = 'Working sheet';

function doGet(e) {
  const type = e && e.parameter && e.parameter.type;
  const payload = type === 'leads' ? getLeads() : getAdRows();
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

function getLeads() {
  // Form Map: Form Name | Ad Set ID | Ad Set Name | Campaign | Product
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

  // Working sheet columns (1-based): A Date, B Form Name, L Followup calls 1, O Whatsapp,
  // S Overall Status, T Not Interested, U Meeting, V Interest Evaluation, W Demo, X POC, Y Sale
  const ws = SpreadsheetApp.openById(LEADS_TRACKER_ID).getSheetByName(LEADS_TAB);
  const d = ws.getRange(2, 1, Math.max(ws.getLastRow() - 1, 1), 25).getValues();
  const filled = (v) => String(v === null || v === undefined ? '' : v).trim() !== '';
  const leads = [];
  d.forEach(row => {
    let rawDate = row[0];
    let form = String(row[1] || '').trim();
    // Some rows were pasted one column to the left (form name in the Date column)
    if (!form && filled(rawDate) && !normalizeLeadDate(rawDate)) { form = String(rawDate).trim(); rawDate = ''; }
    if (!form) return;
    leads.push({
      date: normalizeLeadDate(rawDate) || '',
      form: form.replace(/\s*\d+$/, ''),
      called: filled(row[11]),
      whatsapp: /shared|sent/i.test(String(row[14] || '')),
      status: String(row[18] || '').trim(),
      notInterested: filled(row[19]),
      meeting: filled(row[20]),
      evaluation: filled(row[21]),
      demo: filled(row[22]),
      poc: filled(row[23]),
      sale: filled(row[24])
    });
  });
  return { leads: leads, formMap: formMap };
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
