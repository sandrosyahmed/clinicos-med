/**
 * Universal 2-Way Google Sheets Sync Engine (Zero-Cost Cloud Database)
 * Works in any standalone vertical SaaS (ClinicOS, FitPass, DairyFlow, FactoryOS).
 * Connects directly to the client's own Google Sheet via a free Google Apps Script Web App.
 */
(function (global) {
  function getAppsScriptCode(appName, sheetTabs) {
    const tabsJson = JSON.stringify(sheetTabs || ['Data']);
    return `// ============================================================
// ${appName} — Free Google Sheets 2-Way Cloud Sync Bridge
// 1. Open your Google Sheet -> Extensions -> Apps Script
// 2. Paste this code -> Save -> Deploy -> New deployment -> Web app
// 3. Execute as: Me | Who has access: Anyone -> Copy Web App URL
// ============================================================
const TABS = ${tabsJson};

function getOrCreateSheet(ss, name) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  return sh;
}

function doGet(e) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const meta = getOrCreateSheet(ss, '_CLOUD_STATE');
  const raw = meta.getRange('A1').getValue();
  return ContentService.createTextOutput(raw || '{"ok":true,"empty":true}')
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const payload = JSON.parse(e.postData.contents || '{}');
  // 1. Save full JSON state for instant multi-device sync
  const meta = getOrCreateSheet(ss, '_CLOUD_STATE');
  meta.getRange('A1').setValue(JSON.stringify({ ok: true, updatedAt: new Date().toISOString(), state: payload.state }));

  // 2. Write human-readable tables into clean Google Sheet tabs
  if (payload.tables) {
    Object.keys(payload.tables).forEach(function(tabName) {
      const rows = payload.tables[tabName];
      if (!rows || !rows.length) return;
      const sh = getOrCreateSheet(ss, tabName);
      sh.clearContents();
      const headers = Object.keys(rows[0]);
      const values = [headers].concat(rows.map(function(r) {
        return headers.map(function(h) {
          const v = r[h];
          return typeof v === 'object' ? JSON.stringify(v) : (v === undefined || v === null ? '' : v);
        });
      }));
      sh.getRange(1, 1, values.length, headers.length).setValues(values);
      sh.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    });
  }
  return ContentService.createTextOutput(JSON.stringify({ ok: true, syncedAt: new Date().toISOString() }))
    .setMimeType(ContentService.MimeType.JSON);
}`;
  }

  class SheetsSyncClient {
    constructor(appKey, appName, tabNames) {
      this.appKey = appKey;
      this.appName = appName;
      this.tabNames = tabNames;
      this.urlKey = `${appKey}_gsheet_url`;
      this.lastSyncKey = `${appKey}_gsheet_last`;
    }
    getUrl() { return localStorage.getItem(this.urlKey) || ''; }
    setUrl(url) { localStorage.setItem(this.urlKey, (url || '').trim()); }
    getLastSync() { return localStorage.getItem(this.lastSyncKey) || 'لم تتم المزامنة بعد'; }
    getScript() { return getAppsScriptCode(this.appName, this.tabNames); }

    async push(state, tables) {
      const url = this.getUrl();
      if (!url) throw new Error('الرجاء لصق رابط Google Apps Script Web App أولاً');
      await fetch(url, {
        method: 'POST',
        mode: 'no-cors',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify({ app: this.appName, state, tables })
      });
      const ts = new Date().toLocaleString('ar-EG');
      localStorage.setItem(this.lastSyncKey, ts);
      return { ok: true, syncedAt: ts };
    }

    async pull() {
      const url = this.getUrl();
      if (!url) throw new Error('الرجاء لصق رابط Google Apps Script Web App أولاً');
      const r = await fetch(url);
      const data = await r.json();
      if (data && data.state) {
        const ts = new Date().toLocaleString('ar-EG');
        localStorage.setItem(this.lastSyncKey, ts);
        return data.state;
      }
      throw new Error('الشيت فارغ حالياً — اضغط رفع البيانات أولاً');
    }

    exportCsv(filename, rows) {
      if (!rows || !rows.length) return;
      const headers = Object.keys(rows[0]);
      const esc = v => `"${String(v == null ? '' : (typeof v === 'object' ? JSON.stringify(v) : v)).replace(/"/g, '""')}"`;
      const csv = '\uFEFF' + headers.join(',') + '\n' + rows.map(r => headers.map(h => esc(r[h])).join(',')).join('\n');
      const a = document.createElement('a');
      a.href = URL.createObjectURL(new Blob([csv], { type: 'text/csv;charset=utf-8' }));
      a.download = filename;
      a.click();
    }
  }

  global.SheetsSyncClient = SheetsSyncClient;
})(typeof window !== 'undefined' ? window : globalThis);
