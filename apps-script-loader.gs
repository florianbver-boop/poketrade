/**
 * PokeTrade — chargeur automatique (à coller UNE SEULE FOIS dans Extensions > Apps Script).
 *
 * Ce petit script va chercher le vrai code de PokeTrade sur GitHub
 * (https://github.com/florianbver-boop/poketrade/blob/main/apps-script.gs)
 * et l'exécute. Les mises à jour de l'app sont donc prises en compte
 * automatiquement, sans recoller ni redéployer.
 * Le code est gardé en cache 5 minutes, avec une copie de secours si GitHub ne répond pas.
 */
const POKETRADE_SRC = 'https://raw.githubusercontent.com/florianbver-boop/poketrade/main/apps-script.gs';

function chargerPokeTrade_() {
  const cache = CacheService.getScriptCache();
  let code = cache.get('poketrade_code');
  if (!code) {
    try {
      const r = UrlFetchApp.fetch(POKETRADE_SRC + '?t=' + Date.now(), { muteHttpExceptions: true });
      if (r.getResponseCode() === 200) {
        code = r.getContentText();
        cache.put('poketrade_code', code, 300);
        sauverSecours_(code);
      }
    } catch (e) {}
    if (!code) code = lireSecours_();
  }
  if (!code) throw new Error('Code PokeTrade introuvable (GitHub injoignable et pas de copie de secours).');
  return new Function('__POKETRADE_AUTO', code + '\nreturn { doGet: doGet, doPost: doPost };')(true);
}

function sauverSecours_(code) {
  const p = PropertiesService.getScriptProperties();
  const n = Math.ceil(code.length / 8000);
  const o = { BK_N: String(n) };
  for (let i = 0; i < n; i++) o['BK_' + i] = code.substr(i * 8000, 8000);
  p.setProperties(o);
}

function lireSecours_() {
  const p = PropertiesService.getScriptProperties();
  const n = Number(p.getProperty('BK_N')) || 0;
  let s = '';
  for (let i = 0; i < n; i++) s += p.getProperty('BK_' + i) || '';
  return s;
}

function erreur_(err) {
  return ContentService.createTextOutput(JSON.stringify({ ok: false, error: String(err) })).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  try { return chargerPokeTrade_().doGet(e); } catch (err) { return erreur_(err); }
}

function doPost(e) {
  try { return chargerPokeTrade_().doPost(e); } catch (err) { return erreur_(err); }
}

/* Ne pas supprimer : sert à ce que Google demande les bonnes autorisations (Sheet, verrou). */
function autorisations_() {
  SpreadsheetApp.getActiveSpreadsheet();
  LockService.getScriptLock();
}
