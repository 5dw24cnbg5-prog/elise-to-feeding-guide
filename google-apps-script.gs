/**
 * Google Apps Script backend for Elise To's Little Table
 * Bound to Google Sheet: 1-NB6-r0Xn3vw8GVZvWs7gEBKBMcmwLvea5XxUBLAJcw
 *
 * Setup (1-time, ~60 seconds):
 * 1. Open your Google Sheet -> Extensions -> Apps Script
 * 2. Delete default code, paste this entire file, and press Save
 * 3. Click Deploy -> New deployment -> Select type: Web app
 * 4. Execute as: "Me" | Who has access: "Anyone"
 * 5. Click Deploy, authorize, and copy the Web app URL (ends in /exec)
 * 6. In Elise's website, tap the cloud icon (☁️) -> paste the URL -> Save & Sync!
 */

const SPREADSHEET_ID = '1-NB6-r0Xn3vw8GVZvWs7gEBKBMcmwLvea5XxUBLAJcw';
// Optional: set a passcode here (must match the passcode box in the web app)
const SYNC_TOKEN = '';

const LOG_HEADERS = ['date','time','wee','poo','med','bath','milk_ml','notes','slot','food','portion','texture','mood','fruit','nap_mins','updated_at'];
const MENU_HEADERS = ['date','lunch','snack','dinner','updated_at'];
const RECIPE_HEADERS = ['id','title_en','title_zh','title_tl','photo','ingredients_json','steps_json','tip_json','created_at'];

function getSS_() {
  return SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(SPREADSHEET_ID);
}

function getSheet_(name, headers) {
  const ss = getSS_();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#F8E5EC');
  }
  return sh;
}

function jsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function checkToken_(token) {
  return !SYNC_TOKEN || String(token || '') === SYNC_TOKEN;
}

function readTable_(sh) {
  const vals = sh.getDataRange().getValues();
  if (vals.length < 2) return [];
  const headers = vals[0].map(String);
  const rows = [];
  for (let i = 1; i < vals.length; i++) {
    const r = vals[i];
    if (!r || r.every(c => c === '' || c === null)) continue;
    const obj = {};
    headers.forEach((h, idx) => {
      let v = r[idx];
      if (v instanceof Date) {
        if (h === 'date') v = Utilities.formatDate(v, 'Asia/Hong_Kong', 'yyyy-MM-dd');
        else if (h === 'time') v = Utilities.formatDate(v, 'Asia/Hong_Kong', 'HH:mm');
        else v = v.toISOString();
      }
      obj[h] = v;
    });
    rows.push(obj);
  }
  return rows;
}

function doGet(e) {
  try {
    const p = (e && e.parameter) || {};
    if (!checkToken_(p.token)) return jsonOut_({ ok: false, error: 'Unauthorized' });
    const logs = readTable_(getSheet_('Logs', LOG_HEADERS));
    const menus = readTable_(getSheet_('Menus', MENU_HEADERS));
    const recipes = readTable_(getSheet_('Recipes', RECIPE_HEADERS));
    return jsonOut_({
      ok: true,
      spreadsheetId: SPREADSHEET_ID,
      count: { logs: logs.length, menus: menus.length, recipes: recipes.length },
      logs: logs,
      menus: menus,
      recipes: recipes,
      updatedAt: new Date().toISOString()
    });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err) });
  }
}

function replaceDateRows_(sh, targetDate, newRows) {
  const lastRow = sh.getLastRow();
  const kept = [];
  if (lastRow >= 2) {
    const vals = sh.getRange(2, 1, lastRow - 1, LOG_HEADERS.length).getValues();
    vals.forEach(r => {
      let d = r[0];
      if (d instanceof Date) d = Utilities.formatDate(d, 'Asia/Hong_Kong', 'yyyy-MM-dd');
      if (String(d).trim() !== targetDate) kept.push(r);
    });
  }
  const merged = kept.concat(newRows);
  if (lastRow >= 2) sh.getRange(2, 1, lastRow - 1, LOG_HEADERS.length).clearContent();
  if (merged.length > 0) {
    sh.getRange(2, 1, merged.length, LOG_HEADERS.length).setValues(merged);
  }
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const body = JSON.parse(raw);
    if (!checkToken_(body.token)) return jsonOut_({ ok: false, error: 'Unauthorized' });
    const action = body.action || '';
    const nowIso = new Date().toISOString();

    if (action === 'upsert_day') {
      const date = String(body.date || '').trim();
      if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) return jsonOut_({ ok: false, error: 'Invalid date' });
      const sh = getSheet_('Logs', LOG_HEADERS);
      const meals = Array.isArray(body.meals) ? body.meals : [];
      const naps = body.naps || {};
      const rows = meals.map((m, idx) => [
        date,
        String(m.time || ''),
        Boolean(m.weewee),
        Boolean(m.poopoo),
        false,
        false,
        Number(m.milkMl) || 0,
        String(m.notes || ''),
        String(m.slot || ''),
        String(m.food || ''),
        String(m.portion || ''),
        String(m.texture || ''),
        String(m.mood || ''),
        String(m.fruit || ''),
        idx < 4 ? (Number(naps[idx]) || 0) : 0,
        nowIso
      ]);
      replaceDateRows_(sh, date, rows);
      return jsonOut_({ ok: true, action: action, date: date, savedRows: rows.length, updatedAt: nowIso });
    }

    if (action === 'upsert_menu') {
      const date = String(body.date || '').trim();
      if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) return jsonOut_({ ok: false, error: 'Invalid date' });
      const sh = getSheet_('Menus', MENU_HEADERS);
      const lastRow = sh.getLastRow();
      const kept = [];
      if (lastRow >= 2) {
        sh.getRange(2, 1, lastRow - 1, MENU_HEADERS.length).getValues().forEach(r => {
          let d = r[0];
          if (d instanceof Date) d = Utilities.formatDate(d, 'Asia/Hong_Kong', 'yyyy-MM-dd');
          if (String(d).trim() !== date) kept.push(r);
        });
      }
      kept.push([date, String(body.lunch || ''), String(body.snack || ''), String(body.dinner || ''), nowIso]);
      if (lastRow >= 2) sh.getRange(2, 1, lastRow - 1, MENU_HEADERS.length).clearContent();
      sh.getRange(2, 1, kept.length, MENU_HEADERS.length).setValues(kept);
      return jsonOut_({ ok: true, action: action, date: date, updatedAt: nowIso });
    }

    if (action === 'upsert_recipe' && body.recipe) {
      const rec = body.recipe;
      const sh = getSheet_('Recipes', RECIPE_HEADERS);
      const lastRow = sh.getLastRow();
      const kept = [];
      if (lastRow >= 2) {
        sh.getRange(2, 1, lastRow - 1, RECIPE_HEADERS.length).getValues().forEach(r => {
          if (String(r[0]) !== String(rec.id)) kept.push(r);
        });
      }
      kept.push([
        String(rec.id || ''),
        String((rec.title && rec.title.en) || ''),
        String((rec.title && rec.title.zh) || ''),
        String((rec.title && rec.title.tl) || ''),
        String(rec.photo || 'congee'),
        JSON.stringify(rec.ingredients || []),
        JSON.stringify(rec.steps || []),
        JSON.stringify(rec.tip || {}),
        nowIso
      ]);
      if (lastRow >= 2) sh.getRange(2, 1, lastRow - 1, RECIPE_HEADERS.length).clearContent();
      sh.getRange(2, 1, kept.length, RECIPE_HEADERS.length).setValues(kept);
      return jsonOut_({ ok: true, action: action, id: rec.id, updatedAt: nowIso });
    }

    if (action === 'push_all') {
      const dailyLogs = body.dailyLogs || {};
      const allDates = Object.keys(dailyLogs).sort();
      const shLogs = getSheet_('Logs', LOG_HEADERS);
      const outLogs = [];
      allDates.forEach(date => {
        const log = dailyLogs[date] || {};
        const meals = Array.isArray(log.meals) ? log.meals : [];
        const naps = log.naps || {};
        meals.forEach((m, idx) => {
          if ((Number(m.milkMl) || 0) > 0 || m.weewee || m.poopoo || m.notes || m.food || (idx < 4 && Number(naps[idx]) > 0)) {
            outLogs.push([
              date, String(m.time || ''), Boolean(m.weewee), Boolean(m.poopoo), false, false,
              Number(m.milkMl) || 0, String(m.notes || ''), String(m.slot || ''), String(m.food || ''),
              String(m.portion || ''), String(m.texture || ''), String(m.mood || ''), String(m.fruit || ''),
              idx < 4 ? (Number(naps[idx]) || 0) : 0, nowIso
            ]);
          }
        });
      });
      const lastL = shLogs.getLastRow();
      if (lastL >= 2) shLogs.getRange(2, 1, lastL - 1, LOG_HEADERS.length).clearContent();
      if (outLogs.length > 0) shLogs.getRange(2, 1, outLogs.length, LOG_HEADERS.length).setValues(outLogs);

      const dailyMenus = body.dailyMenus || {};
      const menuDates = Object.keys(dailyMenus).sort();
      if (menuDates.length > 0) {
        const shM = getSheet_('Menus', MENU_HEADERS);
        const lastM = shM.getLastRow();
        if (lastM >= 2) shM.getRange(2, 1, lastM - 1, MENU_HEADERS.length).clearContent();
        shM.getRange(2, 1, menuDates.length, MENU_HEADERS.length).setValues(
          menuDates.map(d => [d, dailyMenus[d].lunch || '', dailyMenus[d].snack || '', dailyMenus[d].dinner || '', nowIso])
        );
      }
      return jsonOut_({ ok: true, action: action, savedLogRows: outLogs.length, savedMenus: menuDates.length, updatedAt: nowIso });
    }

    return jsonOut_({ ok: false, error: 'Unknown action: ' + action });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err) });
  }
}
