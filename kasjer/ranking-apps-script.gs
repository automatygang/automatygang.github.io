/**
 * Ranking do gry „Zmiana na kasie”.
 * Wklej ten kod w Arkuszu Google: Rozszerzenia → Apps Script,
 * potem Wdróż → Nowe wdrożenie → Aplikacja internetowa
 * (Wykonaj jako: Ja, Kto ma dostęp: Każdy).
 * Wyniki trafiają do karty „Wyniki”; możesz w niej ręcznie kasować wpisy.
 */
const KARTA = 'Wyniki';
const MAX_PKT = 5000;   // wyniki powyżej tej wartości są odrzucane
const TOP = 20;

function karta_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(KARTA);
  if (!sh) {
    sh = ss.insertSheet(KARTA);
    sh.appendRow(['Kiedy', 'Imię / ksywka', 'Punkty', 'Dzień', 'ID gracza']);
    sh.setFrozenRows(1);
  }
  return sh;
}

function ranking_() {
  const sh = karta_();
  const rows = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues() : [];
  const best = {};
  rows.forEach(r => {
    const id = String(r[4] || r[1]), pkt = Number(r[2]) || 0;
    if (!best[id] || pkt > best[id].score) best[id] = { id: id, name: String(r[1]), score: pkt, we: r[3] === 'sobota' };
  });
  const top = Object.keys(best).map(k => best[k]).sort((a, b) => b.score - a.score).slice(0, TOP);
  return ContentService.createTextOutput(JSON.stringify({ top: top })).setMimeType(ContentService.MimeType.JSON);
}

function doGet() { return ranking_(); }

function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents);
    const name = String(d.name || '').replace(/[\u0000-\u001f<>]/g, '').trim().slice(0, 18);
    const score = Math.round(Number(d.score));
    const id = String(d.id || '').replace(/[^a-z0-9]/gi, '').slice(0, 40);
    if (name && id && score > 0 && score <= MAX_PKT) {
      const lock = LockService.getScriptLock();
      lock.waitLock(10000);
      try { karta_().appendRow([new Date(), name, score, d.we ? 'sobota' : 'wtorek', id]); }
      finally { lock.releaseLock(); }
    }
  } catch (err) { /* błędne dane: ignorujemy i zwracamy ranking */ }
  return ranking_();
}
