/**
 * NAHL & CO - Factures automatiques par e-mail.
 * À ajouter dans le même projet Apps Script que le serveur des commandes, dans un nouveau fichier.
 * L'ancien script n'est pas modifié et il n'y a rien à redéployer.
 *
 * 1. testerFacture : envoie tout de suite une facture inventée, pour voir le résultat.
 * 2. installerFactures : active l'envoi automatique : la facture part quand vous acceptez une commande.
 * 3. arreterFactures : coupe l'envoi automatique.
 */
var FACTURE = {
  specimen: true,              // true = facture de TEST ; mettre false quand le modèle définitif est prêt
  quand: 'acceptee',           // 'acceptee' = quand vous cliquez sur Accepter ; 'commande' = dès la commande
  email: 'Nahl-andco@hotmail.com',                   // vide = l'adresse du compte Google propriétaire du script
  premier: 1,                  // premier numéro de facture
  nom: 'NAHL & CO',
  adresse: ['Adresse : à compléter', 'N° d’identification : à compléter'],
  telephone: '+212 717 081 419',
  contact: 'Nahl-andco@hotmail.com',
  conditions: ['Conditions de vente : à compléter.', 'TVA et mentions légales : à compléter.'],
  paiement: [['Virement bancaire', 'à compléter'], ['PayPal', 'à compléter']],
  merci: 'Merci pour votre confiance !',
  fuseau: 'Africa/Casablanca'
};

function testerFacture() {
  var o = {
    ref: 'NAHL-EXEMPLE', name: 'Cliente Exemple', phone: '00 00 00 00 00', city: 'Paris', address: '1 rue de l’Exemple', remark: 'Commande inventée pour le test',
    items: [
      { name: 'Huile de ricin', cont: '100 ml', qty: 10, price: 2.5 },
      { name: 'Crème argan bio', cont: '50 ml', qty: 10, price: 4 },
      { name: 'Miel de lavande', cont: '250 g', qty: 10, price: 5 }
    ],
    sub: 115, weight: 6200, ship: 12.4, total: 127.4, dep: '', receivedAt: Date.now()
  };
  factureEnvoyer_(o, 'TEST-0000', true);
}

function installerFactures() {
  arreterFactures();
  // Les commandes déjà acceptées avant l'activation ne reçoivent pas de facture.
  var ss = SpreadsheetApp.getActiveSpreadsheet(), faites = factureFaites_(factureLignes_(ss)), avant = [];
  factureCommandes_(ss).forEach(function (o) {
    if (!faites[o.ref] && (FACTURE.quand !== 'acceptee' || o.status === 'accepted')) avant.push(o.ref);
  });
  PropertiesService.getScriptProperties().setProperty('facture_avant', JSON.stringify(avant));
  ScriptApp.newTrigger('factureVerifier').timeBased().everyMinutes(1).create();
}

function arreterFactures() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'factureVerifier') ScriptApp.deleteTrigger(t);
  });
}

function factureCommandes_(ss) {
  var sh = ss.getSheetByName('Commandes'), liste = [];
  if (!sh || sh.getLastRow() < 2) return liste;
  sh.getRange(2, 10, sh.getLastRow() - 1, 1).getValues().forEach(function (r) {
    try { var o = JSON.parse(r[0]); if (o && o.ref && Array.isArray(o.items)) liste.push(o); } catch (e) {}
  });
  return liste;
}
function factureLignes_(ss) {
  var sh = ss.getSheetByName('Factures'), n = sh ? sh.getLastRow() : 0;
  return n > 1 ? sh.getRange(2, 1, n - 1, 3).getValues() : [];
}
function factureFaites_(lignes) {
  var f = {};
  lignes.forEach(function (r) { f[String(r[2])] = true; });
  return f;
}

// Lancée chaque minute : cherche les commandes acceptées qui n'ont pas encore de facture.
function factureVerifier() {
  var lock = LockService.getDocumentLock();
  if (!lock.tryLock(5000)) return;
  try {
    var avant = PropertiesService.getScriptProperties().getProperty('facture_avant');
    if (!avant) return;
    var ss = SpreadsheetApp.getActiveSpreadsheet(), lignes = factureLignes_(ss), faites = factureFaites_(lignes), envois = 0;
    JSON.parse(avant).forEach(function (ref) { faites[ref] = true; });
    factureCommandes_(ss).forEach(function (o) {
      if (faites[o.ref]) return;
      if (FACTURE.quand === 'acceptee' ? o.status !== 'accepted' : o.status === 'refused') return;
      if (envois >= 10 || MailApp.getRemainingDailyQuota() < 1) return;   // le reste partira au passage suivant
      var num = factureNumero_(lignes);
      try {
        factureEnvoyer_(o, num, FACTURE.specimen);
      } catch (e) { console.error('Facture ' + o.ref + ' : ' + e); return; }
      var ligne = [num, factureDate_(Date.now()), o.ref, factureTexte_(o.name), Number(o.total) || 0];
      var reg = factureRegistre_(ss);
      reg.getRange(reg.getLastRow() + 1, 1, 1, 5).setNumberFormats([['@', '@', '@', '@', '0.00']]).setValues([ligne]);
      SpreadsheetApp.flush();
      lignes.push(ligne); faites[o.ref] = true; envois++;
    });
  } finally { lock.releaseLock(); }
}

function factureRegistre_(ss) {
  var sh = ss.getSheetByName('Factures');
  if (!sh) {
    sh = ss.insertSheet('Factures');
    sh.getRange(1, 1, 1, 5).setValues([['Numéro', 'Date', 'Réf commande', 'Client', 'Total €']]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

// Numéros qui se suivent : 2026-001, 2026-002… (TEST-2026-001 tant que specimen vaut true)
function factureNumero_(lignes) {
  var pre = (FACTURE.specimen ? 'TEST-' : '') + Utilities.formatDate(new Date(), FACTURE.fuseau, 'yyyy') + '-', max = FACTURE.premier - 1;
  lignes.forEach(function (r) {
    var v = String(r[0]);
    if (v.indexOf(pre) === 0) max = Math.max(max, parseInt(v.substring(pre.length), 10) || 0);
  });
  return pre + ('00' + (max + 1)).slice(-Math.max(3, String(max + 1).length));
}

function factureEnvoyer_(o, num, specimen) {
  var titre = (specimen ? 'TEST - ' : '') + 'Facture ' + num + ' - ' + factureTexte_(o.name) + ' - ' + factureEur_(o.total);
  var fichier = 'Facture ' + num + ' ' + factureTexte_(o.name).replace(/[^A-Za-zÀ-ÿ0-9 _-]/g, '').substring(0, 50);
  var pdf = Utilities.newBlob(factureHtml_(o, num, specimen), 'text/html', 'facture.html').getAs('application/pdf').setName(fichier + '.pdf');
  MailApp.sendEmail({
    to: FACTURE.email || Session.getEffectiveUser().getEmail(),
    subject: titre, name: FACTURE.nom + ' - Commandes', attachments: [pdf],
    body: 'Client : ' + factureTexte_(o.name) + '\nTéléphone : ' + factureTexte_(o.phone) + '\nVille : ' + factureTexte_(o.city) +
      '\nAdresse : ' + (factureTexte_(o.address) || 'Non renseignée') + '\nCommande : ' + factureTexte_(o.ref) + ' du ' + factureDate_(o.receivedAt) +
      '\n\n' + o.items.map(function (i) { return i.qty + ' x ' + factureProduit_(i) + ' : ' + factureEur_(i.qty * i.price); }).join('\n') +
      '\n\nTotal avec envoi : ' + factureEur_(o.total) + '\n\nLa facture est en pièce jointe.'
  });
}

function factureTexte_(v) { return String(v == null ? '' : v).replace(/\s+/g, ' ').trim(); }
function factureEsc_(v) { return factureTexte_(v).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }
function factureEur_(n) { return (Number(n) || 0).toFixed(2).replace('.', ',') + ' €'; }
function factureDate_(ms) { return Utilities.formatDate(new Date(Number(ms) || Date.now()), FACTURE.fuseau, 'dd/MM/yyyy'); }
function factureProduit_(i) { return factureTexte_(i.name) + (i.cont ? ' (' + factureTexte_(i.cont) + ')' : ''); }

function factureLongue_(ms) {
  var d = factureDate_(ms).split('/');
  return Number(d[0]) + ' ' + ['janvier', 'février', 'mars', 'avril', 'mai', 'juin', 'juillet', 'août', 'septembre', 'octobre', 'novembre', 'décembre'][d[1] - 1] + ' ' + d[2];
}

function factureHtml_(o, num, specimen) {
  var e = factureEsc_, G = '#dedede', trait = 'border-top:1px solid #d4d4d4;', c = 'text-align:center;white-space:nowrap;';
  var table = function (style, contenu) { return '<table width="100%" cellspacing="0" cellpadding="0" style="border-collapse:collapse;' + style + '">' + contenu + '</table>'; };
  var th = function (t, w, s) { return '<th width="' + w + '" style="padding:15px 6px;font-size:13px;' + s + '">' + t + '</th>'; };
  var produits = o.items.map(function (i, n) {
    var td = function (t, s) { return '<td style="padding:9px 6px;' + s + '">' + t + '</td>'; };
    return '<tr' + (n % 2 ? '' : ' bgcolor="' + G + '" style="background-color:' + G + '"') + '>' + td(n + 1, c) + td(e(factureProduit_(i)), 'text-align:left;') +
      td(e(i.qty), c) + td(factureEur_(i.price), c) + td(factureEur_(i.qty * i.price), c) + '</tr>';
  }).join('');
  var somme = function (l, v, total) {
    var s = 'padding:9px 14px;' + (total ? 'font-weight:bold;' : '');
    return '<tr' + (total ? ' bgcolor="' + G + '" style="background-color:' + G + '"' : '') + '><td style="' + s + '">' + l + '</td><td style="' + s + 'text-align:right;white-space:nowrap">' + v + '</td></tr>';
  };
  var qui = function (titre, nom, lignes) {
    return '<td width="50%" valign="top" style="padding:22px 26px 24px"><b style="font-size:13px">' + titre + '</b><div style="font-size:14px;margin:9px 0 11px">' + e(nom) +
      '</div><b style="font-size:13px">Adresse</b>' + lignes.filter(String).map(function (l) { return '<div>' + e(l) + '</div>'; }).join('') + '</td>';
  };
  var dep = /^(\d{4})-(\d\d)-(\d\d)$/.exec(o.dep || '');
  var infos = ['Commande ' + factureTexte_(o.ref) + ' du ' + factureDate_(o.receivedAt) + '.'];
  if (dep) infos.push('Départ prévu le ' + dep[3] + '/' + dep[2] + '/' + dep[1] + '.');
  infos = infos.concat(FACTURE.conditions);
  if (o.remark) infos.push('Remarque du client : ' + factureTexte_(o.remark));

  return '<!DOCTYPE html><html><head><meta charset="utf-8"></head><body style="font-family:Montserrat,Helvetica,Arial,sans-serif;font-size:12px;line-height:1.5;color:#222222;margin:20px">' +
    (specimen ? '<div style="color:#b0282a;text-align:center;font-size:11px;font-weight:bold;margin-bottom:10px">SPÉCIMEN : FACTURE DE TEST, SANS VALEUR</div>' : '') +
    '<div style="text-align:center;font-family:Georgia,serif;font-size:30px;font-weight:bold;padding:4px 0 22px">' + e(FACTURE.nom) + '</div>' +
    table(trait + 'border-bottom:1px solid #d4d4d4;', '<tr><td style="padding:12px;font-size:27px;font-weight:bold">FACTURE</td><td style="padding:12px 16px;text-align:right"><b style="font-size:14px">' +
      factureLongue_(Date.now()) + '</b><br>N° ' + e(num) + '</td></tr>') +
    table('', '<tr>' + qui('De', FACTURE.nom, FACTURE.adresse.concat(FACTURE.telephone)) + qui('À', o.name, [factureTexte_(o.address), factureTexte_(o.city), factureTexte_(o.phone)]) + '</tr>') +
    table(trait + 'border-bottom:1px solid #d4d4d4;', '<tr>' + th('Réf', '9%', c) + th('Description', '43%', 'text-align:left;') + th('Qté', '12%', c) + th('Prix unitaire', '18%', c) + th('Montant', '18%', c) + '</tr>' + produits) +
    table('margin-top:14px;', '<tr><td width="56%" valign="top" style="padding:6px 24px 0 4px"><b style="font-size:13px">Informations et conditions</b>' +
      infos.filter(String).map(function (l) { return '<div style="font-style:italic;font-size:11px;margin-top:7px">' + e(l) + '</div>'; }).join('') + '</td><td width="44%" valign="top">' +
      table('', somme('Sous-total', factureEur_(o.sub)) + somme('Frais d’envoi (' + ((Number(o.weight) || 0) / 1000).toFixed(2).replace('.', ',') + ' kg)', factureEur_(o.ship)) + somme('Total', factureEur_(o.total), true)) + '</td></tr>') +
    table('margin-top:34px;page-break-inside:avoid;', '<tr><td bgcolor="' + G + '" style="background-color:' + G + ';padding:24px">' +
      (FACTURE.paiement.length ? table('', '<tr>' + FACTURE.paiement.map(function (p) {
        return '<td bgcolor="#f7f7f7" style="background-color:#f7f7f7;padding:13px 10px;text-align:center"><b>' + e(p[0]) + ' :</b> <i>' + e(p[1]) + '</i></td>';
      }).join('') + '</tr>') : '') +
      table('margin-top:22px;', '<tr><td width="24%"><div style="border-top:2px solid #444444;font-size:1px">&nbsp;</div></td><td style="text-align:center;font-size:16px;font-style:italic;font-weight:bold">' + e(FACTURE.merci) +
        '</td><td width="24%"><div style="border-top:2px solid #444444;font-size:1px">&nbsp;</div></td></tr>') + '</td></tr>') +
    table('margin-top:16px;font-size:11px;', '<tr><td width="36%" valign="top">' + FACTURE.adresse.map(e).join('<br>') + '</td><td width="32%" style="text-align:center">WhatsApp : ' + e(FACTURE.telephone) +
      '</td><td width="32%" style="text-align:right">' + e(FACTURE.contact) + '</td></tr>') + '</body></html>';
}
