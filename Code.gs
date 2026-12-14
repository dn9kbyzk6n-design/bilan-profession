/**
 * Réception des réponses du questionnaire « Bilan de fin de session ».
 * À coller dans Extensions > Apps Script de ta feuille Google Sheets.
 */

function doPost(e) {
  const verrou = LockService.getScriptLock();
  verrou.waitLock(10000);
  try {
    const p = e.parameter || {};
    const classeur = SpreadsheetApp.getActiveSpreadsheet();

    if (p.type === "appreciation") {
      const onglet = obtenirOnglet(classeur, "Appréciation (anonyme)",
        ["Date", "Appréciation du cours (1 à 5)", "1. Ce qui m'a aidé à apprendre", "2. À améliorer",
         "3. Note de l'enseignante (1 à 5)", "3. Commentaire sur l'enseignante"]);
      const date = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");
      const ligne = [date, nettoyer(p.note), nettoyer(p.q1), nettoyer(p.q2),
                     nettoyer(p.note_ens), nettoyer(p.q_ens)];

      const derniere = onglet.getLastRow();
      const position = 1 + Math.floor(Math.random() * derniere);
      onglet.insertRowAfter(position);
      onglet.getRange(position + 1, 1, 1, ligne.length).setValues([ligne]);

    } else if (p.type === "journal") {
      const onglet = obtenirOnglet(classeur, "Journal de bord",
        ["Horodatage", "Nom", "4. Grille de cours", "5. CV de stage"]);
      onglet.appendRow([new Date(), nettoyer(p.nom), nettoyer(p.q3), nettoyer(p.q4)]);
    }

    return ContentService.createTextOutput("ok");
  } finally {
    verrou.releaseLock();
  }
}

function obtenirOnglet(classeur, nom, entetes) {
  let onglet = classeur.getSheetByName(nom);
  if (!onglet) {
    onglet = classeur.insertSheet(nom);
    onglet.setFrozenRows(1);
  }
  // Les titres de colonnes sont toujours remis à jour.
  onglet.getRange(1, 1, 1, entetes.length).setValues([entetes]).setFontWeight("bold");
  return onglet;
}

function nettoyer(valeur) {
  const v = String(valeur || "").trim().slice(0, 5000);
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}
