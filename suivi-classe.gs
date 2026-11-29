/**
 * SUIVI DE CLASSE – « Dernière semaine de décembre » (Google Apps Script)
 *
 * MISE EN PLACE
 * 1. Feuille Google avec un onglet « Eleves » : colonne A = Code, colonne B = Nom (3C1, 3D12, eleveTest…).
 * 2. Extensions > Apps Script : colle ce fichier à la place de l'ancien code, enregistre.
 * 3. Déployer > Gérer les déploiements > (crayon) Modifier > Version : « Nouvelle version » > Déployer.
 *    (la première fois : Nouveau déploiement > Application Web, exécuter en tant que « moi », accès « Tout le monde »)
 * L'URL « …/exec » reste la même si tu modifies le déploiement existant.
 *
 * Onglets créés automatiquement :
 *   « Etat »  : une ligne par élève et par partie (scores des séries terminées, série en cours) – lisible directement.
 *   « Serie » : journal brut de chaque réponse (date, élève, partie, juste = 1 / faux = 0).
 * Le mot de passe professeur est celui du site (même empreinte SHA-256).
 */
const PROF_HASH = '961d75c79e083995f25435b5a60c783c50f10336c97f29cb4e35d55ed40bcea1';
const N = 20;   // questions par série

function sheet_(name, header) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(header); }
  return sh;
}
const etat_ = () => sheet_('Etat', ['Élève', 'Partie', 'Réponses', 'Scores des séries terminées', 'En cours : faites', 'En cours : justes']);
function sha_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8)
    .map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('');
}
function eleves_() {
  const v = SpreadsheetApp.getActive().getSheetByName('Eleves').getDataRange().getValues().slice(1);
  const m = {};
  v.forEach(r => { const c = String(r[0]).trim().toUpperCase(); if (c) m[c] = String(r[1]).trim(); });
  return m;
}
const out_ = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const scores_ = t => String(t === '' || t == null ? '' : t).split(';').filter(x => x !== '').map(Number);

function doPost(e) {
  let q;
  try { q = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, err: 'format' }); }
  const E = eleves_();

  if (q.a === 'report') {                       // réservé au professeur
    if (sha_(String(q.pwd || '').trim()) !== PROF_HASH) return out_({ ok: false, err: 'pwd' });
    const v = etat_().getDataRange().getValues().slice(1);
    return out_({ ok: true, eleves: Object.values(E),
      rows: v.map(r => [String(r[0]), String(r[1]), scores_(r[3]), Number(r[4]) || 0, Number(r[5]) || 0]) });
  }

  const code = String(q.code || '').trim().toUpperCase(), nom = E[code];
  if (!nom) return out_({ ok: false, err: 'code' });
  if (q.a === 'login') return out_({ ok: true, nom: nom });

  if (q.a === 'prog') {                          // progression de l'élève dans chaque partie
    const parts = {};
    etat_().getDataRange().getValues().slice(1).forEach(r => {
      if (String(r[0]) === nom) parts[String(r[1])] = { scores: scores_(r[3]), done: Number(r[4]) || 0, ok: Number(r[5]) || 0 };
    });
    return out_({ ok: true, nom: nom, parts: parts });
  }

  if (q.a === 'ans') {                           // une réponse
    const part = String(q.part || '');
    if (!/^[a-z0-9]{1,12}$/.test(part)) return out_({ ok: false, err: 'part' });
    const lock = LockService.getScriptLock(); lock.waitLock(20000);
    try {
      const sh = etat_(), v = sh.getDataRange().getValues();
      let i = -1; for (let r = 1; r < v.length; r++) if (String(v[r][0]) === nom && String(v[r][1]) === part) { i = r; break; }
      let tot = 0, sc = [], done = 0, okc = 0;
      if (i > 0) { tot = Number(v[i][2]) || 0; sc = scores_(v[i][3]); done = Number(v[i][4]) || 0; okc = Number(v[i][5]) || 0; }
      tot++; done++; if (q.ok) okc++;
      if (done >= N) { sc.push(okc); done = 0; okc = 0; }
      const row = [nom, part, tot, sc.join(';'), done, okc];
      if (i > 0) sh.getRange(i + 1, 1, 1, 6).setValues([row]); else sh.appendRow(row);
      sheet_('Serie', ['Date', 'Élève', 'Partie', 'Juste']).appendRow([new Date(), nom, part, q.ok ? 1 : 0]);
      return out_({ ok: true });
    } finally { lock.releaseLock(); }
  }
  return out_({ ok: false, err: 'action' });
}
