/* ═══════════════════════════════════════════════════════════════
   RÉPONSES DES INVITÉS → GOOGLE SHEET
   1. Crée un nouveau Google Sheet (un par mariage).
   2. Menu Extensions > Apps Script : efface tout et colle ce fichier.
   3. Déployer > Nouveau déploiement > Application Web
        Exécuter en tant que : Moi
        Qui a accès : Tout le monde
   4. Copie l'adresse qui finit par /exec
      et colle-la dans js/config.js, dans SCRIPT_URL.
   ═══════════════════════════════════════════════════════════════ */
function doPost(e) {
  const verrou = LockService.getScriptLock();
  try {
    verrou.waitLock(20000);
    const feuille = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
    if (feuille.getLastRow() === 0) {
      feuille.appendRow(['Date', 'Nom', 'Prénom', 'Mairie', 'Houppa', 'Soirée', 'Message']);
      feuille.getRange('A1:G1').setFontWeight('bold').setBackground('#efe6da');
      feuille.setFrozenRows(1);
    }
    const d = JSON.parse(e.postData.contents);
    // Un texte qui commence par = + - @ ne doit pas être lu comme une formule
    const texte = v => { const s = String(v || '').slice(0, 2000); return /^[=+\-@]/.test(s) ? "'" + s : s; };
    const nombre = v => Math.max(0, Math.min(20, parseInt(v, 10) || 0));
    feuille.appendRow([new Date(), texte(d.nom), texte(d.prenom), nombre(d.mairie), nombre(d.houppa), nombre(d.soiree), texte(d.message)]);
    return reponse({ status: 'ok' });
  } catch (err) {
    return reponse({ status: 'erreur', detail: String(err) });
  } finally {
    verrou.releaseLock();
  }
}
function doGet() { return reponse({ status: 'ok' }); }
function reponse(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
