/** @OnlyCurrentDoc */
// Caisse buvette ASGSN · Fa Sol'Ac — réception des ventes dans Google Sheets
// À coller dans la feuille : Extensions > Apps Script, puis Déployer > Nouveau déploiement > Application Web
// (Exécuter en tant que : moi ; Qui a accès : tout le monde).

const FEUILLE = 'Ventes';
const ENTETE = ['ID', 'Date', 'Heure', 'Caissier', 'Appareil', 'Paiement', 'Total (€)', 'Reçu (€)', 'Rendu (€)', 'Détail', 'Statut', 'Reçu le'];

function feuilleVentes_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(FEUILLE);
  if (!sh) {
    sh = ss.insertSheet(FEUILLE, 0);
    sh.appendRow(ENTETE);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, ENTETE.length).setFontWeight('bold').setBackground('#1f9a46').setFontColor('#ffffff');
    sh.getRange('G:I').setNumberFormat('0.00 €');
    creerRecap_(ss);
  }
  return sh;
}

// Si les formules du Récap affichent #ERROR! (feuille en français), les retaper avec des ; à la place des , entre arguments.
function creerRecap_(ss) {
  if (ss.getSheetByName('Récap')) return;
  const r = ss.insertSheet('Récap', 1);
  r.getRange('A1').setValue('Total encaissé').setFontWeight('bold');
  r.getRange('B1').setFormula("=SUMIFS(Ventes!G:G,Ventes!K:K,\"<>Supprimée\")").setNumberFormat('0.00 €');
  r.getRange('A3').setValue('Par caissier').setFontWeight('bold');
  r.getRange('A4').setFormula("=QUERY(Ventes!A:K,\"select D, sum(G), count(A) where A is not null and (K is null or K <> 'Supprimée') group by D label D 'Caissier', sum(G) 'Total', count(A) 'Ventes'\",1)");
  r.getRange('F3').setValue('Par paiement').setFontWeight('bold');
  r.getRange('F4').setFormula("=QUERY(Ventes!A:K,\"select F, sum(G) where A is not null and (K is null or K <> 'Supprimée') group by F label F 'Paiement', sum(G) 'Total'\",1)");
  r.getRange('I3').setValue('Par jour').setFontWeight('bold');
  r.getRange('I4').setFormula("=QUERY(Ventes!A:K,\"select B, sum(G), count(A) where A is not null and (K is null or K <> 'Supprimée') group by B label B 'Jour', sum(G) 'Total', count(A) 'Ventes'\",1)");
}

// Liste des produits partagée entre les téléphones (feuille « Réglages », masquée).
function reglages_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('Réglages');
  if (!sh) {
    sh = ss.insertSheet('Réglages');
    sh.getRange('A1:C1').setValues([['produits', '', 0]]);
    sh.hideSheet();
  }
  return sh;
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents || '{}');
    const sh = feuilleVentes_();
    const n = sh.getLastRow() - 1;
    const ids = n > 0 ? sh.getRange(2, 1, n, 1).getValues().map(r => String(r[0])) : [];
    const ok = [];
    const lignes = [];
    for (const v of d.ventes || []) {
      const id = String(v.id);
      if (!ids.includes(id)) {
        lignes.push([id, v.jour, v.heure, v.caissier, d.appareil || '', v.mode, v.total, v.recu, v.rendu, v.detail, '', new Date()]);
        ids.push(id);
      }
      ok.push(id);
    }
    if (lignes.length) sh.getRange(sh.getLastRow() + 1, 1, lignes.length, ENTETE.length).setValues(lignes);
    for (const id of d.suppr || []) {
      const i = ids.indexOf(String(id));
      if (i >= 0) sh.getRange(i + 2, 11).setValue('Supprimée');
      ok.push('x' + id);
    }
    for (const m of d.modif || []) {
      const i = ids.indexOf(String(m.id));
      if (i >= 0) sh.getRange(i + 2, 6, 1, 4).setValues([[m.mode, sh.getRange(i + 2, 7).getValue(), m.recu, m.rendu]]);
      ok.push('m' + m.id);
    }
    const rg = reglages_();
    let maj = Number(rg.getRange('C1').getValue()) || 0;
    let prodOk;
    if (d.produits && Array.isArray(d.produits.liste)) {
      prodOk = Number(d.produits.maj) > maj;
      if (prodOk) {
        maj = Number(d.produits.maj);
        rg.getRange('B1:D1').setValues([[JSON.stringify(d.produits.liste), maj, JSON.stringify(d.produits.cfg || {})]]);
      }
    }
    const rep = { ok: true, ids: ok };
    if (prodOk !== undefined) rep.prodOk = prodOk;
    if (maj > (Number(d.prodMaj) || 0)) rep.produits = { liste: JSON.parse(rg.getRange('B1').getValue() || '[]'), maj: maj, cfg: JSON.parse(rg.getRange('D1').getValue() || '{}') };
    return json_(rep);
  } catch (err) {
    return json_({ ok: false, erreur: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return json_({ ok: true, message: 'Caisse buvette : script prêt.' });
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
