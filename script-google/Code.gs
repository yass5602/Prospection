/**
 * Lien en temps réel entre « Parcours appel avocats.html » et ton Google Sheets.
 * À coller dans le Sheets : Extensions > Apps Script, puis Déployer > Nouveau déploiement > Application Web.
 *
 * Lecture (GET)  : nom, domaine, ville, téléphone, statut et couleur de chaque ligne de « Offre 1 Essentielle ».
 * Écriture (POST): statut (colonne T) et couleur (colonne A) sur « Offre 1 Essentielle » et « Toutes offres »,
 *                  seulement si le nom en colonne D est toujours celui de la ligne.
 */
const TOKEN = "Y12M-jPjv6BZVOaEW-qiCA5Vu9JIpbt5";   // le même que dans config.js
const SPREADSHEET_ID = "13U9FzRj_dd1JRh1L61hWpzzQC7LyAjmk3UZFJnWP_Yc";
const MAIN = "Offre 1 Essentielle";
const MIRRORS = ["Toutes offres"];

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  if (!e || !e.parameter || e.parameter.token !== TOKEN) return out_({ error: "token" });
  const sh = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(MAIN);
  const n = sh.getLastRow() - 1;
  if (n < 1) return out_({ rows: [] });
  const v = sh.getRange(2, 1, n, 20).getDisplayValues();   // colonnes A à T
  const bg = sh.getRange(2, 1, n, 1).getBackgrounds();
  const rows = [];
  for (let i = 0; i < n; i++) {
    if (!v[i][3]) continue;
    rows.push({ row: i + 2, dom: v[i][1], nom: v[i][3], ville: v[i][7], tel: v[i][10], statut: v[i][19], bg: bg[i][0] });
  }
  return out_({ rows: rows, at: new Date().toISOString() });
}

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (err) { return out_({ error: "json" }); }
  if (b.token !== TOKEN) return out_({ error: "token" });
  const color = /^#[0-9a-f]{6}$/i;
  if (!(b.row >= 2) || !b.nom || typeof b.statut !== "string" || !color.test(b.color)) return out_({ error: "input" });

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const same = (sh, row, nom) => String(sh.getRange(row, 4).getDisplayValue()).trim() === String(nom).trim();
    const main = ss.getSheetByName(MAIN);
    if (!same(main, b.row, b.nom)) return out_({ error: "moved", message: "La ligne a bougé dans le Sheets." });

    const sheets = [main].concat(MIRRORS.map(n => ss.getSheetByName(n)).filter(Boolean));
    sheets.forEach(sh => {
      if (!same(sh, b.row, b.nom)) return;
      sh.getRange(b.row, 20).setValue(b.statut);
      sh.getRange(b.row, 1).setBackground(b.color);
    });
    (b.repaint || []).forEach(r => {
      if (!(r.row >= 2) || !color.test(r.color)) return;
      sheets.forEach(sh => { if (same(sh, r.row, r.nom)) sh.getRange(r.row, 1).setBackground(r.color); });
    });
    return out_({ ok: true });
  } finally {
    lock.releaseLock();
  }
}
