// Fichier : Code.gs
// Lykos Futsal Club - Réservation des numéros de maillot

var SHEET_NAME = 'Maillots';

// Listes blanches pour valider les données envoyées par le client
var FORMULES_VALABLES = ['Formule 1 - Nouveau joueur', 'Formule 2 - Renouvellement', 'Formule 3 - Loisirs'];
var TAILLES_VALABLES = ['XS', 'S', 'M', 'L', 'XL', 'XXL'];
var POINTURES_VALABLES = ['38', '39', '40', '41', '42', '43', '44', '45', '46', '47', '48'];

function doGet(e) {
  var template = HtmlService.createTemplateFromFile('Index');
  var html = template.evaluate();
  html.setTitle('Choix du maillot - Lykos FC');
  html.setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  return html;
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function getNumbersStatus() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) { return []; }
  var data = sheet.getRange(2, 1, lastRow - 1, 3).getValues();
  return data.map(function(row) {
    return { number: row[0], status: row[1], player: row[2] };
  });
}

function validatePlayerInfo(info) {
  if (!info || info.number === undefined || info.number === null || info.number === '') return 'Numéro manquant.';
  if (!info.nom || !info.nom.trim()) return 'Nom manquant.';
  if (!info.prenom || !info.prenom.trim()) return 'Prénom manquant.';
  if (!info.flocage || !info.flocage.trim()) return 'Flocage manquant.';
  if (FORMULES_VALABLES.indexOf(info.formule) === -1) return 'Formule invalide.';
  if (TAILLES_VALABLES.indexOf(info.tailleHaut) === -1) return 'Taille haut invalide.';
  if (info.formule.indexOf('Loisirs') === -1) {
    if (TAILLES_VALABLES.indexOf(info.tailleBas) === -1) return 'Taille bas invalide.';
    if (POINTURES_VALABLES.indexOf(String(info.pointure)) === -1) return 'Pointure invalide.';
  }
  return null; // pas d'erreur
}

function registerNumber(playerInfo) {
  var erreur = validatePlayerInfo(playerInfo);
  if (erreur) {
    return { success: false, message: 'Erreur : ' + erreur };
  }

  var lock = LockService.getScriptLock();
  var gotLock = lock.tryLock(15000);
  if (!gotLock) {
    return { success: false, message: 'Le serveur est occupé, réessaie dans quelques secondes.' };
  }

  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) {
      return { success: false, message: 'Erreur : aucun numéro configuré dans la feuille.' };
    }

    var dataRange = sheet.getRange(2, 1, lastRow - 1, 3);
    var data = dataRange.getValues();

    for (var i = 0; i < data.length; i++) {
      if (data[i][0] == playerInfo.number) {
        if (data[i][1] === 'Pris') {
          var existingPlayer = data[i][2];
          return { success: false, message: "Désolé, ce numéro vient d'être pris par l'abominable " + existingPlayer + " !" };
        }

        // 8 colonnes maintenant (Status, Flocage, Nom, Prenom, Formule, TailleHaut, TailleBas, Pointure)
        sheet.getRange(i + 2, 2, 1, 8).setValues([[
          'Pris',
          playerInfo.flocage,
          playerInfo.nom,
          playerInfo.prenom,
          playerInfo.formule,
          playerInfo.tailleHaut,
          playerInfo.tailleBas,
          playerInfo.pointure
        ]]);

        return {
          success: true,
          message: 'Félicitations ' + playerInfo.flocage + ', le numéro ' + playerInfo.number + ' est réservé !',
          formule: playerInfo.formule
        };
      }
    }
    return { success: false, message: "Erreur : ce numéro n'existe pas dans la feuille." };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Fonction d'ADMINISTRATION à lancer manuellement une fois par saison
 * (dans l'éditeur Apps Script : sélectionner cette fonction dans le menu déroulant > Exécuter).
 */
function archiverEtReinitialiserSaison() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) throw new Error('Feuille "' + SHEET_NAME + '" introuvable.');

  var dateArchive = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  var nomArchive = 'Archive_' + dateArchive;

  var archive = sheet.copyTo(ss);
  archive.setName(nomArchive);

  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  if (lastRow >= 2 && lastCol >= 2) {
    sheet.getRange(2, 2, lastRow - 1, lastCol - 1).clearContent();
  }

  SpreadsheetApp.getUi().alert('Saison archivée sous "' + nomArchive + '" et feuille "' + SHEET_NAME + '" réinitialisée.');
}