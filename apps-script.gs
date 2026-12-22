/**
 * PokeTrade — liaison entre l'app et ce Google Sheet.
 * À coller dans : Extensions > Apps Script (remplace tout le contenu), puis Déployer > Nouveau déploiement > Application Web.
 * Les onglets Bilan, Cartes, Items, Frais et Annonces sont créés automatiquement au premier appel.
 */
const CARTES = ['ID', 'Achetée le', 'Type', 'Nom', 'Numéro', 'Série', 'Langue', 'Gradation', 'Note', 'Prix achat', 'Coût gradation', 'Prix vente', 'Vendue le', 'Bénéfice', 'Statut'];
const CK = ['id', 'buyDate', 'type', 'name', 'number', 'set', 'lang', 'gradeCompany', 'grade', 'buyPrice', 'gradeCost', 'sellPrice', 'sellDate'];
const ITEMS = ['ID', 'Acheté le', 'Catégorie', 'Nom', 'Série', 'Langue', 'Quantité', 'Prix achat', 'Prix vente', 'Vendu le', 'Bénéfice', 'Statut', 'Photo'];
/* 'photo' (colonne M) = URL d'une image produit, remplie par Claude depuis les mails du bot. */
const IK = ['id', 'buyDate', 'cat', 'name', 'set', 'lang', 'qty', 'buyPrice', 'sellPrice', 'sellDate'];
const IK_READ = IK.concat(['bk', 'status', 'photo', 'info', 'step', 'pay', 'paidDate']);
const CK_READ = CK.concat(['bk', 'st', 'step', 'pay', 'paidDate']);
const BILAN_V = '3';
const ANNONCES = ['ID', 'ID objet', 'Créée le', 'Objet', 'Demande', 'Réponse'];
const AK = ['id', 'objId', 'date', 'objName', 'prompt', 'text'];
const TRESO = ['ID', 'Date', 'Solde Revolut', 'Note'];
const TK = ['id', 'snapDate', 'amount', 'note'];
const FRAIS = ['ID', 'Nom', 'Catégorie', 'Montant', 'Fréquence', 'Début', 'Fin', 'Total payé'];
const FK = ['id', 'name', 'cat', 'amount', 'freq', 'start', 'end'];
const CMD_SHEET = 'Commandes bot';
const CMDK = ['date', 'site', 'order', 'product', 'qty', 'amount', 'status', 'carrier', 'tracking', 'updated', 'link', 'notes', 'itemId'];
const CMD_STATUS = ['Confirmée', 'Expédiée', 'Livrée', 'Annulée'];
const MONEY = '#,##0.00 "€"';
const PROFIT = '#,##0.00 "€";[Red]-#,##0.00 "€"';

function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }

function header_(sh, cols) {
  sh.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight('bold').setBackground('#1a1d24').setFontColor('#ffcb05');
  sh.setFrozenRows(1);
  sh.hideColumns(1);
}

function setup() {
  const ss = ss_();
  if (!ss.getSheetByName('Cartes')) {
    const first = ss.getSheets()[0];
    const c = (ss.getSheets().length === 1 && first.getLastRow() === 0) ? first.setName('Cartes') : ss.insertSheet('Cartes');
    ['C', 'D', 'E', 'F', 'G', 'H', 'I'].forEach(l => c.getRange(l + ':' + l).setNumberFormat('@'));
    c.getRange('J:L').setNumberFormat(MONEY);
    c.getRange('N:N').setNumberFormat(PROFIT);
    c.getRange('B:B').setNumberFormat('dd/mm/yyyy');
    c.getRange('M:M').setNumberFormat('dd/mm/yyyy');
    header_(c, CARTES);
    c.setColumnWidth(4, 220);
  }
  if (!ss.getSheetByName('Frais')) {
    const f = ss.insertSheet('Frais');
    ['B', 'C', 'E'].forEach(l => f.getRange(l + ':' + l).setNumberFormat('@'));
    f.getRange('D:D').setNumberFormat(MONEY);
    f.getRange('H:H').setNumberFormat(MONEY);
    f.getRange('F:G').setNumberFormat('dd/mm/yyyy');
    header_(f, FRAIS);
    f.setColumnWidth(2, 200);
  }
  if (!ss.getSheetByName('Items')) {
    const it = ss.insertSheet('Items');
    ['C', 'D', 'E', 'F'].forEach(l => it.getRange(l + ':' + l).setNumberFormat('@'));
    it.getRange('H:I').setNumberFormat(MONEY);
    it.getRange('K:K').setNumberFormat(PROFIT);
    it.getRange('B:B').setNumberFormat('dd/mm/yyyy');
    it.getRange('J:J').setNumberFormat('dd/mm/yyyy');
    header_(it, ITEMS);
    it.setColumnWidth(4, 220);
  }
  if (!ss.getSheetByName('Annonces')) {
    const a = ss.insertSheet('Annonces');
    a.getRange('A:F').setNumberFormat('@');
    header_(a, ANNONCES);
    a.setColumnWidth(4, 220);
    a.setColumnWidth(5, 300);
    a.setColumnWidth(6, 420);
  }
  if (!ss.getSheetByName('Trésorerie')) {
    const t = ss.insertSheet('Trésorerie');
    t.getRange('B:B').setNumberFormat('dd/mm/yyyy');
    t.getRange('C:C').setNumberFormat(MONEY);
    t.getRange('D:D').setNumberFormat('@');
    header_(t, TRESO);
    t.setColumnWidth(4, 260);
  }
  let b = ss.getSheetByName('Bilan');
  if (!b) b = ss.insertSheet('Bilan', 0);
  if (PropertiesService.getScriptProperties().getProperty('BILAN_V') !== BILAN_V) buildBilan_(b);
  repair_();
}

const BILAN = [
  ['Bilan PokeTrade', ''],
  ['', ''],
  ['Cartes achetées', '=COUNTA(Cartes!A2:A)'],
  ['Items achetés (lignes)', '=COUNTA(Items!A2:A)'],
  ['Objets vendus', '=COUNT(Cartes!L2:L)+COUNT(Items!I2:I)'],
  ['Total achats (cartes + items)', '=SUM(Cartes!J2:J)+SUM(Items!H2:H)'],
  ['Total gradation', '=SUM(Cartes!K2:K)'],
  ['Total ventes', '=SUM(Cartes!L2:L)+SUM(Items!I2:I)'],
  ['Coût des objets vendus', '=SUMIFS(Cartes!J2:J,Cartes!L2:L,"<>")+SUMIFS(Cartes!K2:K,Cartes!L2:L,"<>")+SUMIFS(Items!H2:H,Items!I2:I,"<>")'],
  ['Marge sur les ventes', '=B8-B9'],
  ['Frais annexes (bot, cookgroup, proxies…)', '=SUM(Frais!H2:H)'],
  ['BÉNÉFICE NET', '=B10-B11'],
  ['ROI net', '=IFERROR(B12/(B9+B11),0)'],
  ['Stock non vendu (coût)', '=B6+B7-B9'],
  ['Trésorerie (ventes − toutes les dépenses)', '=B8-B6-B7-B11'],
  ['', ''],
  ['Marge sur les cartes', '=SUM(Cartes!N2:N)'],
  ['Marge sur les items', '=SUM(Items!K2:K)']
];

function buildBilan_(b) {
  b.clear();
  b.getRange(1, 1, BILAN.length, 1).setValues(BILAN.map(r => [r[0]]));
  bilanFormulas_(b);
  b.getRange('A1').setFontSize(16).setFontWeight('bold');
  b.getRange('B6:B12').setNumberFormat(PROFIT);
  b.getRange('B14:B15').setNumberFormat(PROFIT);
  b.getRange('B17:B18').setNumberFormat(PROFIT);
  b.getRange('B13').setNumberFormat('0.0%');
  b.getRange('A12:B12').setFontWeight('bold').setFontSize(13).setBackground('#fff4c2');
  b.setColumnWidth(1, 330);
  b.setColumnWidth(2, 140);
  PropertiesService.getScriptProperties().setProperty('BILAN_V', BILAN_V);
}

/* Séparateur des formules : "," ou ";" selon la langue du Sheet (détecté une fois). */
function sep_() {
  const props = PropertiesService.getScriptProperties();
  let s = props.getProperty('SEP');
  if (s) return s;
  const c = ss_().getSheetByName('Bilan').getRange('D1');
  c.setFormula('=IF(1=1,1,0)');
  SpreadsheetApp.flush();
  s = c.getDisplayValue() === '1' ? ',' : ';';
  c.clearContent();
  props.setProperty('SEP', s);
  return s;
}
function F_(range, f) { range.setFormula(sep_() === ',' ? f : f.replace(/,/g, ';')); }

function bilanFormulas_(b) {
  BILAN.forEach((r, i) => { if (r[1]) F_(b.getRange(i + 1, 2), r[1]); });
}

/* Répare les formules si elles affichent une erreur (ex. ancienne version du script). */
function repair_() {
  const ss = ss_();
  const bad = rg => /ERROR|ERREUR/i.test(rg.getDisplayValue());
  const b = ss.getSheetByName('Bilan'), c = ss.getSheetByName('Cartes'), f = ss.getSheetByName('Frais'), it = ss.getSheetByName('Items');
  const broken = bad(b.getRange('B9')) || (c.getLastRow() > 1 && bad(c.getRange(2, 15))) || (f.getLastRow() > 1 && bad(f.getRange(2, 8)));
  if (!broken) return;
  PropertiesService.getScriptProperties().deleteProperty('SEP');
  bilanFormulas_(b);
  for (let r = 2; r <= c.getLastRow(); r++) rowFormulas_('Cartes', c, r);
  for (let r = 2; r <= f.getLastRow(); r++) rowFormulas_('Frais', f, r);
  for (let r = 2; r <= it.getLastRow(); r++) rowFormulas_('Items', it, r);
}

function read_() {
  setup();
  const ss = ss_();
  const tz = ss.getSpreadsheetTimeZone();
  const rd = (name, keys) => {
    const sh = ss.getSheetByName(name);
    const n = sh.getLastRow() - 1;
    if (n < 1) return [];
    return sh.getRange(2, 1, n, Math.min(keys.length, sh.getMaxColumns())).getValues().filter(r => r[0] !== '').map(r => {
      const o = {};
      keys.forEach((k, i) => { let v = r[i]; if (v instanceof Date) v = Utilities.formatDate(v, tz, 'yyyy-MM-dd'); o[k] = v; });
      return o;
    });
  };
  return { ok: true, v: 9, sync: SYNC_V, lastSync: PropertiesService.getScriptProperties().getProperty('LAST_SYNC') || '', cmds: readCmds_(tz), auto: typeof __POKETRADE_AUTO !== 'undefined' && __POKETRADE_AUTO === true, url: ss.getUrl(), cartes: rd('Cartes', CK_READ).map(o => { delete o.bk; delete o.st; return o; }), items: rd('Items', IK_READ).map(o => { delete o.bk; delete o.status; return o; }), frais: rd('Frais', FK), annonces: rd('Annonces', AK), treso: rd('Trésorerie', TK) };
}

/* Onglet « Commandes bot » (rempli par Claude depuis les mails du bot) : lu tel quel, l'ID = numéro de ligne. */
function readCmds_(tz) {
  const sh = ss_().getSheetByName(CMD_SHEET);
  if (!sh) return [];
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  const out = [];
  sh.getRange(2, 1, n, Math.min(CMDK.length, sh.getMaxColumns())).getValues().forEach((r, i) => {
    if (r[1] === '' && r[2] === '' && r[3] === '') return;
    const o = { row: i + 2 };
    CMDK.forEach((k, j) => { let v = r[j]; if (v instanceof Date) v = Utilities.formatDate(v, tz, 'dd/MM/yyyy'); o[k] = v; });
    out.push(o);
  });
  return out;
}

function saveCmd_(d) {
  const sh = ss_().getSheetByName(CMD_SHEET);
  if (!sh) throw new Error('Onglet « ' + CMD_SHEET + ' » introuvable');
  const r = Number(d.row);
  if (!(r >= 2) || r > sh.getLastRow()) throw new Error('Ligne introuvable');
  if (String(sh.getRange(r, 3).getValue()) !== String(d.order)) throw new Error('Le Sheet a changé : actualise l’app (⟳) puis réessaie');
  if (CMD_STATUS.indexOf(d.status) < 0) throw new Error('Statut inconnu');
  sh.getRange(r, 7).setValue(d.status);
  sh.getRange(r, 10).setValue(Utilities.formatDate(new Date(), ss_().getSpreadsheetTimeZone(), 'dd/MM/yyyy'));
  if (d.notes !== undefined) sh.getRange(r, 12).setValue(String(d.notes));
}

function cell_(k, v) {
  if (v === undefined || v === null || v === '') return '';
  if (/Date$/.test(k) || k === 'start' || k === 'end') {
    const p = String(v).split('-').map(Number);
    return p.length === 3 ? new Date(p[0], p[1] - 1, p[2], 12) : '';
  }
  if (k === 'date' || k === 'prompt' || k === 'text') return String(v);
  if (['buyPrice', 'gradeCost', 'sellPrice', 'amount', 'qty'].indexOf(k) >= 0) return Number(v);
  return String(v);
}

function rowOf_(sh, id) {
  const n = sh.getLastRow() - 1;
  if (n < 1) return -1;
  const ids = sh.getRange(2, 1, n, 1).getValues().map(r => String(r[0]));
  const i = ids.indexOf(String(id));
  return i < 0 ? -1 : i + 2;
}

function upsert_(name, keys, data) {
  const sh = ss_().getSheetByName(name);
  let r = rowOf_(sh, data.id);
  if (r < 0) r = sh.getLastRow() + 1;
  sh.getRange(r, 1, 1, keys.length).setValues([keys.map(k => cell_(k, data[k]))]);
  rowFormulas_(name, sh, r);
}

function rowFormulas_(name, sh, r) {
  if (name === 'Cartes') {
    F_(sh.getRange(r, 14), '=IF(L' + r + '="","",L' + r + '-J' + r + '-K' + r + ')');
    F_(sh.getRange(r, 15), '=IF(L' + r + '="","En stock","Vendue")');
  } else if (name === 'Items') {
    F_(sh.getRange(r, 11), '=IF(I' + r + '="","",I' + r + '-H' + r + ')');
    F_(sh.getRange(r, 12), '=IF(I' + r + '="","En stock","Vendu")');
  } else if (name === 'Frais') {
    const fin = 'IF(G' + r + '="",TODAY(),MIN(G' + r + ',TODAY()))';
    F_(sh.getRange(r, 8), '=IFERROR(IF(E' + r + '="Ponctuel",D' + r + ',(IF(E' + r + '="Annuel",DATEDIF(F' + r + ',' + fin + ',"Y"),DATEDIF(F' + r + ',' + fin + ',"M"))+1)*D' + r + '),0)');
  }
}

function del_(name, id) {
  const sh = ss_().getSheetByName(name);
  const r = rowOf_(sh, id);
  if (r > 0) sh.deleteRow(r);
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  try { return out_(read_()); } catch (err) { return out_({ ok: false, error: String(err) }); }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const req = JSON.parse(e.postData.contents);
    setup();
    if (req.action === 'saveCard') { upsert_('Cartes', CK, req.data); stepWrite_('card', req.data); }
    else if (req.action === 'deleteCard') del_('Cartes', req.id);
    else if (req.action === 'saveItem') { upsert_('Items', IK, req.data); stepWrite_('item', req.data); }
    else if (req.action === 'saveItems') (req.data || []).forEach(d => { upsert_('Items', IK, d); stepWrite_('item', d); });
    else if (req.action === 'setStep') stepWrite_(req.data.kind, req.data);
    else if (req.action === 'deleteItem') del_('Items', req.id);
    else if (req.action === 'saveTreso') upsert_('Trésorerie', TK, req.data);
    else if (req.action === 'deleteTreso') del_('Trésorerie', req.id);
    else if (req.action === 'saveCost') upsert_('Frais', FK, req.data);
    else if (req.action === 'deleteCost') del_('Frais', req.id);
    else if (req.action === 'saveCmd') saveCmd_(req.data);
    else if (req.action === 'syncMails') { const r = syncMails_(req.data || {}); SpreadsheetApp.flush(); const o = read_(); o.syncResult = r; return out_(o); }
    else if (req.action === 'saveAnnonce') upsert_('Annonces', AK, req.data);
    else if (req.action === 'deleteAnnonce') del_('Annonces', req.id);
    else throw new Error('Action inconnue : ' + req.action);
    SpreadsheetApp.flush();
    return out_(read_());
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

/* =====================================================================
 * SYNCHRONISATION DES MAILS (bouton « Actualiser les mails » + toutes les heures)
 * Lit Gmail (boîte du propriétaire du Sheet) et relie chaque article acheté pour la revente
 * à ses mails : commande → expédition → livraison → vente Vinted.
 *  - Mails du bot : transférés depuis gradylamar0sgqszzc@gmail.com (adresses iCloud « Hide My Email »).
 *  - Ventes Vinted : « Ton article s'est vendu ! » → l'item / la carte en stock correspondant passe en vendu.
 *  - Achats Vinted : « Ton reçu pour la commande … » → nouvelle commande + item / carte.
 *  - Transporteurs : un n° de suivi connu (ou un n° de commande connu) dans n'importe quel mail met le statut à jour.
 * Chaque mail traité est noté (onglet « Journal mails ») et n'est jamais traité deux fois.
 * ===================================================================== */
const SYNC_V = 1;
const JOURNAL = 'Journal mails';
const JOURNAL_H = ['Traité le', 'Date du mail', 'ID message', 'De', 'Objet', 'Action', 'Lien'];
const SEEN = '_mails_vus';
const SYNC_START = '2026/12/18';           /* les mails plus anciens ont déjà été traités à la main */
const BOT_ADDR = 'gradylamar0sgqszzc@gmail.com';
const ST_RANK = { 'Confirmée': 1, 'Expédiée': 2, 'Livrée': 3 };
const BOT_LABELS = { 'Confirmée': 'Bot/1 - Confirmée', 'Expédiée': 'Bot/2 - Expédiée', 'Livrée': 'Bot/3 - Livrée', 'Annulée': 'Bot/4 - Annulée' };
const SEALED_RE = /\b(etb|coffret|display|upc|ultra[- ]premium|booster|blister|tripack|bundle|pok[eé]box|mini[- ]tin|tin|scell[ée]|console|manette|dualsense|playstation|ps5)\b/i;

/* ---------- Texte ---------- */
function plain_(s) {
  return String(s || '').replace(/\u00a0|\u202f|\ufeff|\u00ad|\u034f/g, ' ').replace(/&#39;|&rsquo;/g, "'").replace(/&amp;/g, '&')
    .replace(/[*|]/g, ' ').replace(/[ \t]+/g, ' ');
}
function htmlText_(h) {
  return String(h || '').replace(/<style[\s\S]*?<\/style>/gi, ' ').replace(/<br\s*\/?>|<\/(p|div|tr|li|h\d)>/gi, '\n').replace(/<[^>]+>/g, ' ')
    .replace(/&nbsp;/g, ' ').replace(/&#39;/g, "'").replace(/&amp;/g, '&').replace(/&euro;/g, '€');
}
function norm_(s) {
  return String(s || '').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .replace(/grand theft auto\s*(vi|6)|gta\s*(vi|6)|gta6/g, ' gta ').replace(/\bblack\b|\bnoire?\b/g, ' noir ').replace(/\bwhite\b|\bblanche?\b/g, ' blanc ')
    .replace(/\bnoctali\b|\bumbreon\b/g, ' nuit ').replace(/\bmentali\b|\bespeon\b/g, ' jour ')
    .replace(/coffret dresseur d.?elite|elite trainer box/g, ' etb ').replace(/ultra[- ]premium/g, ' upc ')
    .replace(/playstation\s*5|playstation®5/g, ' ps5 ').replace(/[^a-z0-9/]+/g, ' ').trim();
}
const STOP_ = 'pokemon pokémon le la les de du des et en pour avec neuf neuve neuves scelle scellee scelles edition limitee limited collection fr jp en sony sans fil wireless controller pc mac mobile go a au aux un une version officiel officielle lot article articles'.split(' ');
function toks_(s) { return norm_(s).split(' ').filter(t => t && t.length > 1 && STOP_.indexOf(t) < 0); }
const TYPES_ = [['manette', /\bmanette\b|\bdualsense\b|\bcontroller\b/], ['console', /\bconsole\b/], ['etb', /\betb\b/], ['display', /\bdisplay\b/], ['upc', /\bupc\b/],
  ['booster', /\bbooster\b/], ['blister', /\bblister\b/], ['tripack', /\btripack\b/], ['bundle', /\bbundle\b/], ['pokebox', /\bpokebox\b/], ['tin', /\btin\b/], ['coffret', /\bcoffret\b/]];
function typesOf_(s) { const n = ' ' + norm_(s) + ' '; return TYPES_.filter(t => t[1].test(n)).map(t => t[0]); }
function money_(s) { if (s === undefined || s === null) return NaN; const v = String(s).replace(/\s/g, '').replace(/€/g, '').replace(',', '.'); return Number(v); }
function cardRaw_(s) { const m = String(s || '').match(/\b(\d{1,3}\s*\/\s*\d{1,3})\b/); return m ? m[1].replace(/\s/g, '') : ''; }
function cardNum_(s) { const m = String(s || '').match(/\b0*(\d{1,3})\s*\/\s*0*(\d{1,3})\b/); return m ? Number(m[1]) + '/' + Number(m[2]) : ''; }

/* ---------- Classement d'un mail ---------- */
function isBotMail_(from, text) {
  return from.indexOf(BOT_ADDR) >= 0 || /_at_[^@\s<>]*@icloud\.com/i.test(from) || /Hide My Email/i.test(text) || /_at_[^@\s<>]*@icloud\.com/i.test(text);
}
function siteOf_(from, text) {
  const fw = text.match(/De\s*:\s*([^<\n]+?)\s*<[^>]*_at_/i) || text.match(/From\s*:\s*([^<\n]+?)\s*<[^>]*_at_/i);
  let n = fw ? fw[1] : String(from).replace(/<.*>/, '').replace(/"/g, '').trim();
  n = n.replace(/^L'équipe\s+/i, '').trim();
  if (/playstation|sony/i.test(n + ' ' + from)) return 'PlayStation Direct';
  if (/colissimo|la ?poste/i.test(n)) return 'Colissimo';
  return n || 'Inconnu';
}
function statusOf_(subj, text) {
  const s = (subj + ' \n ' + text).toLowerCase();
  if (/annul|cancel|rembours|refund|rupture de stock|n'a pas pu être traitée/.test(s)) return 'Annulée';
  if (/n.avons pas pu vous remettre|avis de passage|tentative de livraison|instance|bureau de poste|point relais|disponible au retrait|à retirer|vous attend/.test(s)) return 'À récupérer';
  if (/a été livré|a bien été livré|colis livré|confirmation de la livraison|delivered|livraison effectuée|a été remis|vous a été remis|retiré|déposé dans (votre|ta) boîte/.test(s)) return 'Livrée';
  if (/expédi|shipped|en route|en transit|en cours d.acheminement|en cours de livraison|out for delivery|sera livré|arrive|pris en charge|retard/.test(s)) return 'Expédiée';
  if (/facture|confirm|validée|enregistrée|merci pour (votre|ta) commande|paiement (a été )?(reçu|accepté)|order (confirmed|received)/.test(s)) return 'Confirmée';
  return '';
}
function outgoingParcel_(text) { return /votre destinataire|vient d.être déposé|colis a été déposé|confirmation (du )?dépôt|le destinataire a bien récupéré|bordereau/i.test(text); }
function carrierOf_(from, text) {
  const s = from + ' ' + text.slice(0, 600);
  if (/colissimo|la ?poste/i.test(s)) return 'Colissimo';
  if (/chronopost/i.test(s)) return 'Chronopost';
  if (/\bdpd\b|pickup/i.test(s)) return 'DPD';
  if (/\bups\b/i.test(s)) return 'UPS';
  if (/\bdhl\b/i.test(s)) return 'DHL';
  if (/mondial ?relay/i.test(s)) return 'Mondial Relay';
  if (/colis ?priv/i.test(s)) return 'Colis Privé';
  if (/\bgls\b/i.test(s)) return 'GLS';
  if (/vinted ?go/i.test(s)) return 'Vinted Go';
  return '';
}
function trackings_(text) {
  const out = {};
  const add = t => { t = String(t).replace(/\s/g, '').toUpperCase(); if (t.length >= 10 && !/^\d{15}$/.test(t)) out[t] = 1; };
  const t = String(text);
  [/N°\s*(?:du|de)\s*(?:colis|suivi)\s*:?\s*([A-Z0-9]{10,20})/gi, /(?:num[ée]ro|n°)\s*de\s*suivi\s*:?\s*([A-Z0-9]{10,30})/gi, /tracking\s*(?:number|n°|no\.?)?\s*:?\s*([A-Z0-9]{10,30})/gi,
    /\b(\d[A-Z]\d{11})\b/g, /\b([A-Z]{2}\d{9}[A-Z]{2})\b/g, /\b(1Z[0-9A-Z]{16})\b/g].forEach(re => { let m; while ((m = re.exec(t))) add(m[1]); });
  return Object.keys(out);
}

/* ---------- Lecture d'une commande (facture / confirmation) ---------- */
function niceName_(n) {
  n = String(n || '').replace(/\s+/g, ' ').replace(/[®™]/g, '').replace(/\s*-\s*$/, '').trim();
  const l = norm_(n);
  if (/dualsense|manette/.test(l) && /gta/.test(l)) return 'Manette DualSense GTA VI ' + (/blanc/.test(l) ? 'White' : 'Black');
  if (/console/.test(l) && /ps5/.test(l)) return 'Console PS5 ' + (/numerique|digital/.test(l) ? 'Édition Numérique' : 'Standard') + (/825/.test(l) ? ' 825 Go' : '');
  return n.length > 90 ? n.slice(0, 90) : n;
}
function parseOrder_(subj, text) {
  const t = plain_(text);
  const o = { order: '', lines: [], total: NaN, date: '' };
  const om = t.match(/Num[ée]ro de (?:la )?commande\s*:?\s*([A-Z0-9][A-Z0-9-]{4,})/i) || t.match(/commande\s*(?:n[°ºo]\.?|#|num[ée]ro)\s*:?\s*([A-Z0-9][A-Z0-9-]{4,})/i)
    || (subj + ' ').match(/(?:commande|order)\s*(?:n[°ºo]\.?\s*|#\s*)?([A-Z0-9]*\d[A-Z0-9-]{4,})/i) || t.match(/order\s*(?:#|no\.?|number)\s*:?\s*([A-Z0-9-]{5,})/i);
  if (om) o.order = om[1];
  const dm = t.match(/Date de (?:la )?(?:facture|commande)\s*:?\s*(\d{2})\/(\d{2})\/(\d{4})/i);
  if (dm) o.date = dm[3] + '-' + dm[2] + '-' + dm[1];
  /* Lignes « Nom \n Quantité : n … Prix (TVA incluse) : €x » (PlayStation Direct et la plupart des factures) */
  const re = /\n\s*([^\n]{4,160}(?:\n[^\n:]{2,80})?)\n\s*Quantit[ée]\s*:\s*(\d+)([^\n]*(?:\n[^\n]*){0,12})/gi;
  let m;
  while ((m = re.exec(t))) {
    re.lastIndex = m.index + m[0].length - m[3].length;   /* la ligne suivante peut commencer juste après */
    m[3] = m[3].split(/\n\s*[^\n]{4,160}\n\s*Quantit/i)[0];
    const name = m[1].split('\n').map(x => x.trim()).filter(x => x && !/:|n°|^(d[ée]tails|facture|total|tva)\b/i.test(x)).join(' ').trim();
    if (name.length < 4) continue;
    const pm = m[3].match(/Prix\s*\(TVA incluse\)\s*:\s*€?\s*([\d\s]+[.,]\d{2})/i) || m[3].match(/Prix(?: unitaire)?\s*(?:TTC)?\s*:\s*€?\s*([\d\s]+[.,]\d{2})/i);
    o.lines.push({ name: niceName_(name), raw: name, qty: Number(m[2]) || 1, price: pm ? money_(pm[1]) : NaN });
  }
  const tm = t.match(/Total(?:\s*TTC)?\s*:\s*€?\s*([\d\s]+[.,]\d{2})\s*€?(?![\s\S]*Total(?:\s*TTC)?\s*:)/i) || t.match(/Montant (?:total|payé)\s*:?\s*([\d\s]+[.,]\d{2})\s*€/i);
  if (tm) o.total = money_(tm[1]);
  if (o.lines.length === 1 && isNaN(o.lines[0].price) && !isNaN(o.total)) o.lines[0].price = o.total;   /* prix de la ligne entière */
  return o;
}

/* ---------- Vinted ---------- */
function parseVintedSale_(text) {
  const t = plain_(text).replace(/\s+/g, ' ');
  const m = t.match(/(\S+) a achet[ée] (.+?) (\d[\d ]*[.,]\d{2}) ?€/);
  if (!m) return null;
  const lot = m[2].match(/^(\d+) Lot \d+ articles?$/i);
  return { buyer: m[1], title: lot ? 'Lot ' + lot[1] + ' articles' : m[2].trim(), lot: lot ? Number(lot[1]) : 0, price: money_(m[3]) };
}
function parseVintedPurchase_(subj, text) {
  const t = plain_(text).replace(/\s+/g, ' ');
  const title = (subj.match(/commande «\s*(.+?)\s*»/) || t.match(/Commande (.+?) Montant pay/) || [])[1];
  const paid = t.match(/Montant pay[ée] (\d[\d ]*[.,]\d{2}) ?€/);
  const art = t.match(/Article (\d[\d ]*[.,]\d{2}) ?€/);
  const seller = t.match(/Vendeur (\S+)/);
  const tr = t.match(/N° de transaction (\d+)/);
  const dm = t.match(/Date du paiement (\d{2})\/(\d{2})\/(\d{4})/);
  if (!title || !paid) return null;
  return { title: title.trim(), paid: money_(paid[1]), article: art ? money_(art[1]) : NaN, seller: seller ? seller[1] : '', tr: tr ? tr[1] : '', date: dm ? dm[3] + '-' + dm[2] + '-' + dm[1] : '' };
}

/* ---------- Rapprochement d'une vente avec le stock ---------- */
function matchScore_(title, obj, kind) {
  const tt = toks_(title);
  if (kind === 'card') {
    const a = cardNum_(title), b = cardNum_(obj.number);
    if (!a || !b || a !== b) return 0;
    const nm = toks_(obj.name).filter(x => !/^\d/.test(x));
    return nm.length && nm.some(x => tt.indexOf(x) >= 0) ? 1 : 0;
  }
  const T = typesOf_(title), I = typesOf_(obj.name + ' ' + (obj.cat || ''));
  if (T.length && I.length && !T.some(x => I.indexOf(x) >= 0)) return 0;
  if (T.length && !I.length) return 0;
  const it = toks_(obj.name + ' ' + (obj.set || '')).filter(x => ['autre', 'item'].indexOf(x) < 0);
  if (!it.length) return 0;
  const hit = it.filter(x => tt.indexOf(x) >= 0).length;
  return hit / it.length;
}
function bestMatch_(title, pool) {
  let best = null;
  pool.forEach(p => {
    const s = matchScore_(title, p.o, p.kind);
    if (s < 0.5) return;
    if (!best || s > best.s + 1e-9 || (Math.abs(s - best.s) < 1e-9 && String(p.o.buyDate || '9') < String(best.p.o.buyDate || '9'))) best = { p: p, s: s };
  });
  return best ? best.p : null;
}

/* ---------- Accès au Sheet pour la synchro (toujours par ID, jamais par numéro de ligne mémorisé) ---------- */
function syncSheets_() {
  const ss = ss_();
  let j = ss.getSheetByName(JOURNAL);
  if (!j) { j = ss.insertSheet(JOURNAL); j.getRange(1, 1, 1, JOURNAL_H.length).setValues([JOURNAL_H]).setFontWeight('bold').setBackground('#1a1d24').setFontColor('#ffcb05'); j.setFrozenRows(1); j.setColumnWidth(5, 280); j.setColumnWidth(6, 420); }
  let v = ss.getSheetByName(SEEN);
  if (!v) { v = ss.insertSheet(SEEN); v.hideSheet(); }
  const it = ss.getSheetByName('Items');
  if (it.getMaxColumns() < 14) it.insertColumnsAfter(it.getMaxColumns(), 14 - it.getMaxColumns());
  if (it.getRange(1, 13).getValue() !== 'Photo') it.getRange(1, 13).setValue('Photo');
  if (it.getRange(1, 14).getValue() !== 'Infos') it.getRange(1, 14, 1, 1).setValues([['Infos']]).setFontWeight('bold').setBackground('#1a1d24').setFontColor('#ffcb05');
  stepCols_();
  const c = ss.getSheetByName(CMD_SHEET);
  if (!c) {
    const s = ss.insertSheet(CMD_SHEET);
    s.getRange(1, 1, 1, 13).setValues([['Date', 'Site', 'N° commande', 'Produit', 'Qté', 'Montant (€)', 'Statut', 'Transporteur', 'N° suivi', 'Dernière MAJ', 'Lien mail', 'Notes', 'Item ID']]).setFontWeight('bold');
    s.setFrozenRows(1);
  }
  return { journal: j, seen: v };
}
function today_() { return Utilities.formatDate(new Date(), ss_().getSpreadsheetTimeZone(), 'dd/MM/yyyy'); }
function ymd_(d) { return Utilities.formatDate(d, ss_().getSpreadsheetTimeZone(), 'yyyy-MM-dd'); }
function frDate_(ymd) { const p = String(ymd).split('-'); return p.length === 3 ? p[2] + '/' + p[1] + '/' + p[0] : String(ymd); }
function slug_(s) { return norm_(s).replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '').slice(0, 40); }

function loadAll_() {
  const ss = ss_(), tz = ss.getSpreadsheetTimeZone();
  const rows = (name, n) => { const sh = ss.getSheetByName(name); const k = sh.getLastRow() - 1; return k < 1 ? [] : sh.getRange(2, 1, k, Math.min(n, sh.getMaxColumns())).getValues(); };
  const d = v => v instanceof Date ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : String(v || '');
  const items = rows('Items', 17).filter(r => r[0] !== '').map(r => ({ id: String(r[0]), buyDate: d(r[1]), cat: String(r[2]), name: String(r[3]), set: String(r[4]), buyPrice: r[7], sellPrice: r[8], sellDate: d(r[9]), photo: String(r[12] || ''), info: String(r[13] || ''), step: String(r[14] || ''), pay: String(r[15] || ''), paidDate: d(r[16]) }));
  const cards = rows('Cartes', 18).filter(r => r[0] !== '').map(r => ({ id: String(r[0]), buyDate: d(r[1]), name: String(r[3]), number: String(r[4]), set: String(r[5]), buyPrice: r[9], sellPrice: r[11], sellDate: d(r[12]), step: String(r[15] || ''), pay: String(r[16] || ''), paidDate: d(r[17]) }));
  const cmds = rows(CMD_SHEET, 13).filter(r => r[1] !== '' || r[2] !== '').map(r => ({ date: String(r[0]), site: String(r[1]), order: String(r[2]), product: String(r[3]), amount: r[5], status: String(r[6]), carrier: String(r[7]), tracking: String(r[8]).replace(/\s/g, '').toUpperCase(), notes: String(r[11]), itemId: String(r[12]) }));
  return { items: items, cards: cards, cmds: cmds };
}
function cmdRow_(c) {
  const sh = ss_().getSheetByName(CMD_SHEET);
  const n = sh.getLastRow() - 1; if (n < 1) return -1;
  const v = sh.getRange(2, 1, n, 13).getValues();
  for (let i = 0; i < v.length; i++) {
    const o = String(v[i][2]), t = String(v[i][8]).replace(/\s/g, '').toUpperCase();
    if (c.order && c.order !== '—' && o === c.order && (!c.product || String(v[i][3]) === c.product) && (!c.itemId || String(v[i][12]) === c.itemId)) return i + 2;
    if ((!c.order || c.order === '—') && c.tracking && t === c.tracking) return i + 2;
  }
  return -1;
}
function cmdAppend_(c) {
  const sh = ss_().getSheetByName(CMD_SHEET);
  sh.appendRow([frDate_(c.date), c.site, c.order || '—', c.product, c.qty || 1, isNaN(c.amount) ? '' : c.amount, c.status, c.carrier || '', c.tracking || '', today_(), c.link || '', c.notes || '', c.itemId || '']);
}
function cmdUpdate_(c, patch) {
  const r = cmdRow_(c); if (r < 0) return false;
  const sh = ss_().getSheetByName(CMD_SHEET);
  if (patch.status) sh.getRange(r, 7).setValue(patch.status);
  if (patch.carrier) sh.getRange(r, 8).setValue(patch.carrier);
  if (patch.tracking) sh.getRange(r, 9).setValue(patch.tracking);
  sh.getRange(r, 10).setValue(today_());
  if (patch.link) sh.getRange(r, 11).setValue(patch.link);
  if (patch.notes !== undefined) sh.getRange(r, 12).setValue(patch.notes);
  return true;
}
function itemAppend_(o) {
  upsert_('Items', IK, { id: o.id, buyDate: o.buyDate, cat: o.cat || 'Autre', name: o.name, set: o.set || '', lang: o.lang || 'FR', qty: 1, buyPrice: isNaN(o.price) ? '' : o.price, sellPrice: o.sellPrice, sellDate: o.sellDate });
  const sh = ss_().getSheetByName('Items'), r = rowOf_(sh, o.id);
  if (r > 0) sh.getRange(r, 13, 1, 2).setValues([[o.photo || '', o.info || '']]);
}
function cardAppend_(o) {
  upsert_('Cartes', CK, { id: o.id, buyDate: o.buyDate, type: 'Carte', name: o.name, number: o.number || '', set: o.set || '', lang: o.lang || '', gradeCompany: o.gradeCompany || '', grade: o.grade || '', buyPrice: isNaN(o.price) ? '' : o.price, gradeCost: '', sellPrice: o.sellPrice, sellDate: o.sellDate });
}
function setSold_(kind, id, price, ymd, info) {
  const name = kind === 'card' ? 'Cartes' : 'Items';
  const sh = ss_().getSheetByName(name), r = rowOf_(sh, id);
  if (r < 0) return false;
  const col = kind === 'card' ? 12 : 9;
  if (sh.getRange(r, col).getValue() !== '') return false;           /* déjà vendu : on ne touche pas */
  sh.getRange(r, col).setValue(isNaN(price) ? '' : price);
  sh.getRange(r, col + 1).setValue(cell_('sellDate', ymd)).setNumberFormat('dd/mm/yyyy');
  if (kind === 'item' && info) { const c = sh.getRange(r, 14); c.setValue((c.getValue() ? c.getValue() + ' · ' : '') + info); }
  return true;
}
function uniqId_(base, items, cards) {
  let id = base, k = 2;
  const ex = x => items.some(i => i.id === x) || cards.some(c => c.id === x);
  while (ex(id)) id = base + '-' + (k++);
  return id;
}
function photoFromHtml_(html, name) {
  const re = /<img[^>]+src="(https:[^"]+)"[^>]*>/gi; let m;
  const words = toks_(name).filter(x => x.length > 3);
  while ((m = re.exec(String(html || '')))) {
    const tag = m[0], src = m[1];
    if (/logo|icon|pixel|spacer|banner|social|facebook|instagram|tiktok|twitter|footer|track|open\./i.test(src)) continue;
    const alt = (tag.match(/alt="([^"]*)"/i) || [])[1] || '';
    if (/media\.direct\.playstation\.com\/is\/image/i.test(src) || words.some(w => norm_(alt + ' ' + src).indexOf(w) >= 0)) return src;
  }
  return '';
}

/* ---------- Synchronisation ---------- */
function syncMails_(opts) {
  opts = opts || {};
  const sh = syncSheets_();
  const tz = ss_().getSpreadsheetTimeZone();
  const seenSet = {};
  const seenN = sh.seen.getLastRow();
  if (seenN > 0) sh.seen.getRange(1, 1, seenN, 1).getValues().forEach(r => { seenSet[String(r[0])] = 1; });
  const props = PropertiesService.getScriptProperties();
  const startS = props.getProperty('SYNC_START') || SYNC_START;
  const days = Math.max(1, Math.min(60, Number(opts.days) || 21));
  const lim = new Date(Date.now() - days * 864e5);
  const start = new Date(startS.replace(/\//g, '-') + 'T00:00:00');
  const since = lim > start ? lim : start;
  const q = 'after:' + Utilities.formatDate(since, tz, 'yyyy/MM/dd') + ' -in:sent -in:chats -category:promotions -category:social ' +
    '(from:' + BOT_ADDR + ' OR from:icloud.com OR "Hide My Email" OR from:vinted.fr OR colissimo OR laposte OR chronopost OR dpd OR ups OR dhl OR "mondial relay" OR "colis privé" OR gls OR commande OR order OR facture OR expédié OR expédiée OR livré OR livrée)';
  const threads = GmailApp.search(q, 0, 150);
  const msgs = [], took = {};
  threads.forEach(th => th.getMessages().forEach(m => { if (!seenSet[m.getId()] && m.getDate() >= since) { msgs.push({ m: m, th: th }); took[m.getId()] = 1; } }));

  msgs.sort((a, b) => a.m.getDate() - b.m.getDate());
  const todo = msgs.slice(0, 200);
  const db = loadAll_();
  const res = { mails: todo.length, restants: Math.max(0, msgs.length - todo.length), commandes: 0, maj: 0, ventes: 0, achats: 0, aVerifier: 0, lignes: [] };
  const jrows = [], seenNew = [];
  const log = (x, act, flag) => {
    jrows.push([today_(), Utilities.formatDate(x.m.getDate(), tz, 'dd/MM/yyyy HH:mm'), x.m.getId(), x.m.getFrom(), x.m.getSubject(), act, x.th.getPermalink()]);
    res.lignes.push({ date: Utilities.formatDate(x.m.getDate(), tz, 'dd/MM'), action: act, flag: !!flag });
    if (flag) res.aVerifier++;
  };
  const label = (x, st) => { try { const l = BOT_LABELS[st] && (GmailApp.getUserLabelByName(BOT_LABELS[st]) || GmailApp.createLabel(BOT_LABELS[st])); if (l) x.th.addLabel(l); } catch (e) { } };
  const openCmds = () => db.cmds.filter(c => c.status !== 'Annulée');

  todo.forEach(x => {
    try {
      const m = x.m, from = m.getFrom(), subj = m.getSubject() || '';
      let body = m.getPlainBody(); if (!body || body.length < 40) body = htmlText_(m.getBody());
      const text = plain_(body), link = x.th.getPermalink(), mDate = ymd_(m.getDate());
      const isVinted = /vinted/i.test(from) && !/_at_/i.test(from);
      const bot = !isVinted && isBotMail_(from, body);

      /* ===== VINTED ===== */
      if (isVinted) {
        if (/s.est vendu/i.test(subj)) {
          const s = parseVintedSale_(body);
          if (!s) { log(x, 'Vente Vinted illisible : à vérifier', true); return; }
          const info = 'Vinted : ' + s.buyer;
          const dup = db.items.some(i => i.info.indexOf(info) >= 0 && i.sellDate === mDate) ||
            db.items.concat(db.cards).some(o => o.sellDate === mDate && Number(o.sellPrice) === s.price && (matchScore_(s.title, o, o.number !== undefined ? 'card' : 'item') >= 0.5 || /^Lot /.test(s.title)));
          if (dup) { log(x, 'Vente déjà enregistrée : ' + s.title + ' — ' + s.price + ' € (' + s.buyer + ')'); return; }
          const pool = (s.lot ? [] : db.items.filter(i => i.sellPrice === '' || i.sellPrice === null).map(o => ({ o: o, kind: 'item' })))
            .concat(s.lot ? [] : db.cards.filter(c => c.sellPrice === '' || c.sellPrice === null).map(o => ({ o: o, kind: 'card' })));
          const hit = bestMatch_(s.title, pool);
          if (hit && setSold_(hit.kind, hit.o.id, s.price, mDate, info)) {
            payWrite_(hit.kind, hit.o.id, { pay: 'Attente acheteur' }); hit.o.pay = 'Attente acheteur';
            hit.o.sellPrice = s.price; hit.o.sellDate = mDate; if (hit.kind === 'item') hit.o.info = (hit.o.info ? hit.o.info + ' · ' : '') + info;
            res.ventes++; log(x, '✅ Vendu : ' + hit.o.name + (hit.o.number ? ' ' + hit.o.number : '') + ' → ' + s.price + ' € (' + s.buyer + ')');
          } else {
            const isCard = !s.lot && !!cardNum_(s.title) && !SEALED_RE.test(s.title);
            const id = uniqId_('vinted-' + mDate.replace(/-/g, '') + '-' + slug_(s.title), db.items, db.cards);
            if (isCard) { cardAppend_({ id: id, buyDate: '', name: s.title.slice(0, 80), number: cardRaw_(s.title), sellPrice: s.price, sellDate: mDate }); db.cards.push({ id: id, name: s.title, number: cardNum_(s.title), sellPrice: s.price, sellDate: mDate }); }
            else { itemAppend_({ id: id, buyDate: '', cat: s.lot ? 'Autre' : (typesOf_(s.title)[0] || 'Autre').replace(/^./, c => c.toUpperCase()).replace('Etb', 'ETB').replace('Upc', 'UPC'), name: s.title.slice(0, 80) + ' (vente Vinted)', price: NaN, sellPrice: s.price, sellDate: mDate, info: info }); db.items.push({ id: id, name: s.title, info: info, sellPrice: s.price, sellDate: mDate }); }
            res.ventes++; log(x, '⚠ Vendu sans article correspondant en stock : ' + s.title + ' → ' + s.price + ' € (' + s.buyer + ') — prix d’achat à saisir', true);
          }
          return;
        }
        if (/re[çc]u pour (la|ta) commande/i.test(subj)) {
          const p = parseVintedPurchase_(subj, body);
          if (!p) { log(x, 'Reçu Vinted illisible : à vérifier', true); return; }
          if (db.cmds.some(c => c.order === p.tr && p.tr)) { log(x, 'Achat Vinted déjà enregistré : ' + p.title); return; }
          const ymd = p.date || mDate;
          const sealed = SEALED_RE.test(p.title) && !cardNum_(p.title);
          const near = (sealed ? db.items.map(o => ({ o: o, kind: 'item' })) : db.cards.map(o => ({ o: o, kind: 'card' }))).filter(z => {
            const dd = Math.abs(new Date(z.o.buyDate) - new Date(ymd)) / 864e5;
            return dd <= 6 && Math.abs(Number(z.o.buyPrice) - p.paid) <= Math.max(2, p.paid * 0.05);
          });
          let itemId;
          if (near.length) { itemId = near[0].o.id; log(x, 'Achat Vinted relié à ta saisie : ' + near[0].o.name + ' (' + p.paid + ' €)'); }
          else {
            itemId = uniqId_('vinted-achat-' + ymd.replace(/-/g, '') + '-' + slug_(p.title), db.items, db.cards);
            if (sealed) { itemAppend_({ id: itemId, buyDate: ymd, cat: (typesOf_(p.title)[0] || 'Autre').replace(/^./, c => c.toUpperCase()).replace('Etb', 'ETB').replace('Upc', 'UPC'), name: p.title.slice(0, 80), price: p.paid, info: 'Acheté sur Vinted à ' + p.seller }); db.items.push({ id: itemId, name: p.title, buyDate: ymd, buyPrice: p.paid, sellPrice: '' }); }
            else { cardAppend_({ id: itemId, buyDate: ymd, name: p.title.slice(0, 80), number: cardRaw_(p.title), price: p.paid }); db.cards.push({ id: itemId, name: p.title, number: cardNum_(p.title), buyDate: ymd, buyPrice: p.paid, sellPrice: '' }); }
            res.achats++; log(x, '🛒 Achat Vinted ajouté : ' + p.title + ' — ' + p.paid + ' € (vendeur ' + p.seller + ') — vérifie le nom / la catégorie', true);
          }
          const c = { date: ymd, site: 'Vinted', order: p.tr, product: p.title, amount: p.paid, status: 'Confirmée', link: link, notes: 'Vendeur : ' + p.seller, itemId: itemId };
          cmdAppend_(c); db.cmds.push(c); res.commandes++;
          return;
        }
        const recent = (Date.now() - x.m.getDate().getTime()) < 10 * 864e5;
        /* Les paiements Vinted reçus jusqu'au 22/12/2026 ont été reportés à la main dans le Sheet (colonnes Paiement / Payé le) */
        if (mDate < PAY_START && /transaction est finalis|transfert bancaire|probl[èe]me avec la commande/i.test(subj)) { log(x, 'Paiement Vinted déjà reporté dans le Sheet'); return; }
        const litige = subj.match(/probl[èe]me avec la commande «\s*(.+?)\s*»/i);
        if (litige) {
          const pool = soldPool_(db).filter(z => z.o.pay !== 'Reçu');
          const hit = bestMatch_(litige[1], pool, true);
          if (hit) { payWrite_(hit.kind, hit.o.id, { pay: 'Litige' }); hit.o.pay = 'Litige'; log(x, '⚠ ' + hit.o.name + ' : l’acheteur a signalé un problème — paiement bloqué jusqu’à résolution', true); }
          else log(x, '⚠ Problème signalé par un acheteur sur « ' + litige[1] + ' »', true);
          return;
        }
        if (/transaction est finalis/i.test(subj)) {
          const f = parseVintedFinal_(body);
          if (!f) { log(x, 'Transaction finalisée illisible : à vérifier', true); return; }
          const pool = soldPool_(db).filter(z => ['Porte-monnaie Vinted', 'Virement en cours', 'Reçu'].indexOf(z.o.pay) < 0);
          const hit = /^Lot \d+ articles?$/i.test(f.title) ? pool.find(z => norm_(z.o.name).indexOf(norm_(f.title)) === 0) : bestMatch_(f.title, pool, true);
          if (!hit) { log(x, 'Vente finalisée « ' + f.title + ' » : pas d’article vendu en attente de paiement correspondant', recent); return; }
          payWrite_(hit.kind, hit.o.id, { pay: 'Porte-monnaie Vinted' }); hit.o.pay = 'Porte-monnaie Vinted'; hit.o.finalDate = mDate;
          log(x, '💰 ' + hit.o.name + ' : argent arrivé sur ton porte-monnaie Vinted (' + eurTxt_(hit.o.sellPrice) + ')');
          return;
        }
        if (/transfert bancaire/i.test(subj)) {
          const t = parseVintedTransfer_(body);
          if (!t) { log(x, 'Virement Vinted illisible : à vérifier', true); return; }
          const wallet = soldPool_(db).filter(z => z.o.pay === 'Porte-monnaie Vinted').sort((a, b) => String(a.o.finalDate || a.o.sellDate).localeCompare(String(b.o.finalDate || b.o.sellDate)));
          const pick = subsetSum_(wallet, t.amount);
          if (!pick) { log(x, '⚠ Virement Vinted de ' + eurTxt_(t.amount) + ' vers ta banque (arrivée ' + frDate_(t.arrival) + ') : je ne retrouve pas quelles ventes il paie — passe-les en « Vendu payé » à la main', recent); return; }
          pick.forEach(z => { payWrite_(z.kind, z.o.id, { pay: 'Virement en cours', paidDate: t.arrival }); z.o.pay = 'Virement en cours'; z.o.paidDate = t.arrival; });
          log(x, '🏦 Virement Vinted de ' + eurTxt_(t.amount) + ' vers ta banque (arrivée prévue le ' + frDate_(t.arrival) + ') : ' + pick.map(z => z.o.name).join(', '));
          return;
        }
        const up = subj.match(/Commande mise à jour pour (.+)$/i);
        if (up) {
          const c = db.cmds.find(k => k.site === 'Vinted' && k.status !== 'Annulée' && norm_(k.product) === norm_(up[1].trim()));
          if (c) {
            const st = /rembours/i.test(text) ? 'Annulée' : statusOf_('', text);
            if (st && st !== c.status && (st === 'Annulée' || st === 'À récupérer' || (ST_RANK[st] || 0) > (ST_RANK[c.status] || 0))) {
              const realSt = st === 'À récupérer' ? 'Expédiée' : st;
              cmdUpdate_(c, { status: realSt, link: link, notes: st === 'À récupérer' ? '⚠ Colis à récupérer' : (c.notes || '') });
              c.status = realSt; res.maj++; label(x, realSt);
              log(x, '📦 Achat Vinted « ' + c.product + ' » : ' + (st === 'À récupérer' ? 'colis à récupérer' : realSt.toLowerCase()), st === 'À récupérer');
              return;
            }
          }
        }
        if (/a été remboursée/i.test(subj)) { log(x, 'Remboursement Vinted : ' + subj + ' — vérifie l’article concerné', true); return; }
        seenNew.push([m.getId()]); return;   /* autre notification Vinted : ignorée */
      }

      /* ===== Rapprochement avec une commande connue (n° de commande ou n° de suivi) ===== */
      const tr = trackings_(body);
      let c = openCmds().find(k => k.order && k.order !== '—' && k.order.length >= 5 && body.indexOf(k.order) >= 0);
      if (!c && tr.length) c = openCmds().find(k => k.tracking && tr.indexOf(k.tracking) >= 0);
      const st = statusOf_(subj, body);
      const carrier = carrierOf_(from, body);
      if (c) {
        const realSt = st === 'À récupérer' ? 'Expédiée' : st;
        const patch = { link: link };
        if (!c.tracking && tr.length) { patch.tracking = tr[0]; c.tracking = tr[0]; }
        if (carrier && !c.carrier) { patch.carrier = carrier; c.carrier = carrier; }
        let changed = false;
        if (realSt && (realSt === 'Annulée' || (ST_RANK[realSt] || 0) > (ST_RANK[c.status] || 0))) { patch.status = realSt; changed = true; }
        if (st === 'À récupérer') patch.notes = '⚠ Colis à récupérer (' + (carrier || 'transporteur') + ')';
        else if (realSt === 'Livrée' && /à récupérer/i.test(c.notes)) patch.notes = '';
        if (changed || patch.tracking || patch.notes !== undefined) {
          /* une même commande peut avoir plusieurs lignes (un exemplaire par ligne) : on les met toutes à jour */
          db.cmds.filter(k => k.order === c.order && (c.order !== '—' || k.tracking === c.tracking)).forEach(k => { cmdUpdate_(k, patch); if (patch.status) k.status = patch.status; });
          res.maj++; if (patch.status) label(x, patch.status);
          log(x, (st === 'À récupérer' ? '⚠ ' : '📦 ') + c.product + ' (' + c.site + ' ' + c.order + ') : ' + (st === 'À récupérer' ? 'colis à récupérer' : (patch.status || c.status).toLowerCase()) + (patch.tracking ? ' — suivi ' + patch.tracking : ''), st === 'À récupérer');
        } else seenNew.push([m.getId()]);
        return;
      }

      if (!bot) { seenNew.push([m.getId()]); return; }   /* hors bot et sans lien connu : rien à faire */
      if (outgoingParcel_(body)) { seenNew.push([m.getId()]); return; }

      /* ===== Mail du bot : nouvelle commande ? ===== */
      const site = siteOf_(from, body);
      const o = parseOrder_(subj, body);
      if (o.order && o.lines.length && !db.cmds.some(k => k.order === o.order)) {
        const ymd = o.date || mDate;
        let html = ''; try { html = m.getBody(); } catch (e) { }
        o.lines.forEach(L => {
          const unit = !isNaN(L.price) ? Math.round(L.price / L.qty * 100) / 100 : (!isNaN(o.total) && o.lines.length === 1 ? Math.round(o.total / L.qty * 100) / 100 : NaN);
          const known = db.items.find(i => norm_(i.name) === norm_(L.name) && i.photo);
          const photo = photoFromHtml_(html, L.name) || (known ? known.photo : '');
          for (let q = 0; q < L.qty; q++) {
            const id = uniqId_('bot-' + o.order + (L.qty > 1 || o.lines.length > 1 ? '-' + (q + 1) : ''), db.items, db.cards);
            const cat = /console|manette|dualsense/i.test(L.name) ? 'Autre' : (typesOf_(L.name)[0] || 'Autre').replace(/^./, c => c.toUpperCase()).replace('Etb', 'ETB').replace('Upc', 'UPC');
            itemAppend_({ id: id, buyDate: ymd, cat: cat, name: L.name, price: unit, photo: photo, info: 'Commande ' + site + ' ' + o.order });
            db.items.push({ id: id, name: L.name, buyDate: ymd, buyPrice: unit, sellPrice: '', photo: photo, info: '' });
            const cc = { date: ymd, site: site, order: o.order, product: L.name, qty: 1, amount: unit, status: st === 'Livrée' || st === 'Expédiée' ? st : 'Confirmée', carrier: carrier, tracking: tr[0] || '', link: link, notes: '', itemId: id };
            cmdAppend_(cc); db.cmds.push(cc);
          }
          res.commandes++;
          log(x, '🛒 Nouvelle commande ' + site + ' ' + o.order + ' : ' + L.qty + ' × ' + L.name + (isNaN(unit) ? ' — prix à saisir' : ' à ' + unit + ' €'), isNaN(unit));
        });
        label(x, 'Confirmée');
        return;
      }
      /* Mail transporteur du bot sans lien : on essaie par le nom de l'expéditeur, sinon on garde le colis de côté */
      if (carrier && tr.length) {
        const shipper = (text.match(/[Vv]otre colis\s+([A-Z][^.\n]{2,40}?)(?:\.|\s+(?:sera|est|arrive|a été))/) || [])[1] || '';
        const cand = openCmds().filter(k => !k.tracking && k.status !== 'Livrée' && shipper && norm_(k.site).split(' ').some(w => w.length > 3 && norm_(shipper).indexOf(w) >= 0));
        const orders = cand.map(k => k.order).filter((v, i, a) => a.indexOf(v) === i);
        if (orders.length === 1) {
          const realSt = st === 'À récupérer' ? 'Expédiée' : (st || 'Expédiée');
          db.cmds.filter(k => k.order === orders[0]).forEach(k => { cmdUpdate_(k, { tracking: tr[0], carrier: carrier, status: realSt, link: link, notes: st === 'À récupérer' ? '⚠ Colis à récupérer' : undefined }); k.tracking = tr[0]; k.status = realSt; });
          res.maj++; label(x, realSt);
          log(x, '📦 Colis ' + carrier + ' ' + tr[0] + ' relié à la commande ' + cand[0].site + ' ' + orders[0] + ' : ' + (st === 'À récupérer' ? 'à récupérer' : realSt.toLowerCase()), st === 'À récupérer');
          return;
        }
        if (!db.cmds.some(k => k.tracking === tr[0])) {
          const realSt = st === 'À récupérer' ? 'Expédiée' : (st || 'Expédiée');
          const cc = { date: mDate, site: shipper || site, order: '—', product: 'Colis (contenu à préciser)', amount: NaN, status: realSt, carrier: carrier, tracking: tr[0], link: link, notes: st === 'À récupérer' ? '⚠ Colis à récupérer' : 'Colis non relié à une commande', itemId: '' };
          cmdAppend_(cc); db.cmds.push(cc); res.maj++;
          log(x, '❓ Colis ' + carrier + ' ' + tr[0] + (shipper ? ' (' + shipper + ')' : '') + ' : je ne sais pas à quelle commande il correspond', true);
          return;
        }
      }
      if (o.order && db.cmds.some(k => k.order === o.order)) { seenNew.push([m.getId()]); return; }
      if (st) { log(x, '❓ Mail du bot non compris (' + st.toLowerCase() + ') : ' + subj, true); return; }
      seenNew.push([m.getId()]);
    } catch (e) {
      log(x, 'Erreur de lecture : ' + e, true);
    }
  });

  if (jrows.length) sh.journal.getRange(sh.journal.getLastRow() + 1, 1, jrows.length, JOURNAL_H.length).setValues(jrows);
  const allSeen = seenNew.concat(jrows.map(r => [r[2]]));
  if (allSeen.length) sh.seen.getRange(sh.seen.getLastRow() + 1, 1, allSeen.length, 1).setValues(allSeen);
  if (sh.seen.getLastRow() > 6000) sh.seen.deleteRows(1, sh.seen.getLastRow() - 5000);
  refreshSteps_();
  props.setProperty('LAST_SYNC', new Date().toISOString());
  return res;
}

/* Appelé toutes les heures par le déclencheur installé depuis le chargeur (fonction « autoriser »). */
function syncAuto_() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return;
  try { setup(); syncMails_({}); } finally { lock.releaseLock(); }
}

/* =====================================================================
 * ÉTAPES DE CHAQUE ARTICLE : Achat → Confirmé → Expédié → Livré → Vendu → Vendu payé
 * Items : O Étape | P Paiement | Q Payé le      Cartes : P Étape | Q Paiement | R Payé le
 * Paiement d'une vente Vinted : Attente acheteur → Porte-monnaie Vinted (transaction finalisée)
 *   → Virement en cours (transfert bancaire, avec date d'arrivée) → Reçu (date passée = argent sur ton compte).
 * ===================================================================== */
const PAY_START = '2026-12-22';
const STEPS = ['Achat', 'Confirmé', 'Expédié', 'Livré', 'Vendu', 'Vendu payé'];
const CMD2STEP = { 'Confirmée': 'Confirmé', 'Expédiée': 'Expédié', 'Livrée': 'Livré' };
const STEP_COL = { item: 15, card: 16 };
function stepCols_() {
  const ss = ss_();
  [['Items', 15], ['Cartes', 16]].forEach(([n, c]) => {
    const sh = ss.getSheetByName(n); if (!sh) return;
    if (sh.getMaxColumns() < c + 2) sh.insertColumnsAfter(sh.getMaxColumns(), c + 2 - sh.getMaxColumns());
    if (sh.getRange(1, c).getValue() !== 'Étape') {
      sh.getRange(1, c, 1, 3).setValues([['Étape', 'Paiement', 'Payé le']]).setFontWeight('bold').setBackground('#1a1d24').setFontColor('#ffcb05');
      sh.getRange(2, c + 2, Math.max(1, sh.getMaxRows() - 1), 1).setNumberFormat('dd/mm/yyyy');
      try {
        const rule = SpreadsheetApp.newDataValidation().requireValueInList(STEPS, true).setAllowInvalid(true).build();
        sh.getRange(2, c, Math.max(1, sh.getMaxRows() - 1), 1).setDataValidation(rule);
      } catch (e) { }
    }
  });
}
function eurTxt_(v) { const n = Number(v); return isNaN(n) ? '?' : n.toFixed(2).replace('.', ',') + ' €'; }
function todayYmd_() { return Utilities.formatDate(new Date(), ss_().getSpreadsheetTimeZone(), 'yyyy-MM-dd'); }
function parseVintedFinal_(text) {
  const t = plain_(text).replace(/\s+/g, ' ');
  const m = t.match(/La vente de (.+?) a été réalisée avec succès/i);
  if (!m) return null;
  const tr = t.match(/N° de Transaction[\s|*:]*#?(\d+)/i);
  return { title: m[1].trim(), tr: tr ? tr[1] : '' };
}
function parseVintedTransfer_(text) {
  const t = plain_(text).replace(/\s+/g, ' ');
  const a = t.match(/Montant du transfert[\s|*:]*(\d[\d ]*[.,]\d{2})\s*€/i);
  if (!a) return null;
  const r = t.match(/Réception estimée du transfert[\s|*:]*(\d{2})\/(\d{2})\/(\d{4})/i);
  const e = t.match(/Transfert émis le[\s|*:]*(\d{2})\/(\d{2})\/(\d{4})/i);
  const arrival = r ? r[3] + '-' + r[2] + '-' + r[1] : (e ? e[3] + '-' + e[2] + '-' + e[1] : todayYmd_());
  return { amount: money_(a[1]), arrival: arrival };
}
function soldPool_(db) {
  const sold = o => o.sellPrice !== '' && o.sellPrice !== null && o.sellPrice !== undefined;
  return db.items.filter(sold).map(o => ({ o: o, kind: 'item' })).concat(db.cards.filter(sold).map(o => ({ o: o, kind: 'card' })));
}
/* Quelles ventes (dans l'ordre où elles ont été finalisées) font exactement le montant du virement ? */
function subsetSum_(list, amount) {
  const target = Math.round(amount * 100);
  const c = list.map(z => Math.round(Number(z.o.sellPrice) * 100));
  const one = c.findIndex(v => v === target); if (one >= 0) return [list[one]];
  let s = 0; for (let i = 0; i < c.length; i++) { s += c[i]; if (s === target) return list.slice(0, i + 1); if (s > target) break; }
  const n = Math.min(c.length, 40), from = {}, prev = {}; from[0] = -1;
  for (let i = 0; i < n; i++) {
    Object.keys(from).map(Number).sort((a, b) => b - a).forEach(v => { const w = v + c[i]; if (w <= target && from[w] === undefined) { from[w] = i; prev[w] = v; } });
    if (from[target] !== undefined) break;
  }
  if (from[target] === undefined) return null;
  const out = []; let v = target; while (v > 0) { out.unshift(list[from[v]]); v = prev[v]; }
  return out;
}
function payWrite_(kind, id, p) {
  const sh = ss_().getSheetByName(kind === 'card' ? 'Cartes' : 'Items'), r = rowOf_(sh, id);
  if (r < 0) return false;
  const c = STEP_COL[kind];
  if (p.pay !== undefined) sh.getRange(r, c + 1).setValue(p.pay);
  if (p.paidDate !== undefined) sh.getRange(r, c + 2).setValue(cell_('paidDate', p.paidDate)).setNumberFormat('dd/mm/yyyy');
  return true;
}
/* Étape choisie à la main dans l'app (ou à la création d'un item) */
function stepWrite_(kind, d) {
  if (!d || !d.id || !d.step || STEPS.indexOf(d.step) < 0) return;
  stepCols_();
  const sh = ss_().getSheetByName(kind === 'card' ? 'Cartes' : 'Items'), r = rowOf_(sh, d.id);
  if (r < 0) return;
  const c = STEP_COL[kind];
  sh.getRange(r, c).setValue(d.step);
  if (d.restore) {  /* annulation depuis l'app : on remet exactement l'état d'avant */
    sh.getRange(r, c + 1).setValue(d.pay || '');
    sh.getRange(r, c + 2).setValue(d.paidDate ? cell_('paidDate', d.paidDate) : '').setNumberFormat('dd/mm/yyyy');
    return;
  }
  if (d.step === 'Vendu payé') {
    /* choisi à la main = l'argent est sur ton compte : payé aujourd'hui (remplace une date de virement prévue) */
    sh.getRange(r, c + 1).setValue('Reçu');
    sh.getRange(r, c + 2).setValue(cell_('paidDate', d.paidDate || todayYmd_())).setNumberFormat('dd/mm/yyyy');
  } else if (d.step === 'Vendu') {
    if (sh.getRange(r, c + 1).getValue() === 'Reçu' || sh.getRange(r, c + 1).getValue() === '') { sh.getRange(r, c + 1).setValue('Attente acheteur'); sh.getRange(r, c + 2).setValue(''); }
  } else { sh.getRange(r, c + 1, 1, 2).setValues([['', '']]); }
}
/* Recalcule l'étape de chaque ligne d'après les ventes, les paiements et l'onglet « Commandes bot ». */
function refreshSteps_() {
  stepCols_();
  const db = loadAll_(), today = todayYmd_();
  const byItem = {};
  db.cmds.forEach(c => String(c.itemId || '').split(/\s*,\s*/).filter(Boolean).forEach(id => { (byItem[id] = byItem[id] || []).push(c); }));
  const rank = { 'Achat': 0, 'Confirmé': 1, 'Expédié': 2, 'Livré': 3 };
  const fix = (kind, list) => {
    const sh = ss_().getSheetByName(kind === 'card' ? 'Cartes' : 'Items'); const col = STEP_COL[kind];
    const n = sh.getLastRow() - 1; if (n < 1) return;
    const ids = sh.getRange(2, 1, n, 1).getValues().map(r => String(r[0]));
    list.forEach(o => {
      const sold = o.sellPrice !== '' && o.sellPrice !== null && o.sellPrice !== undefined;
      let step = o.step, pay = o.pay;
      if (sold) {
        if (o.pay === 'Reçu') { step = 'Vendu payé'; }
        else if (o.paidDate && o.paidDate <= today) { step = 'Vendu payé'; pay = 'Reçu'; }
        else if (o.step === 'Vendu payé' && !o.paidDate) { step = 'Vendu payé'; pay = 'Reçu'; }
        else if (!pay && o.sellDate && (new Date(today) - new Date(o.sellDate)) > 30 * 864e5) { step = 'Vendu payé'; pay = 'Reçu'; }
        else { step = 'Vendu'; if (!pay || pay === 'Reçu') pay = 'Attente acheteur'; }
      } else {
        const cs = (byItem[o.id] || []).filter(c => c.status !== 'Annulée');
        if (cs.length) { const fromCmd = cs.map(c => CMD2STEP[c.status] || 'Achat').sort((a, b) => rank[a] - rank[b])[0]; step = rank[o.step] > rank[fromCmd] ? o.step : fromCmd; }
        else if (!step || step === 'Vendu' || step === 'Vendu payé') step = 'Livré';
        pay = '';
      }
      if (step !== o.step || pay !== o.pay) {
        const i = ids.indexOf(o.id); if (i < 0) return;
        sh.getRange(i + 2, col, 1, 2).setValues([[step, pay]]);
      }
    });
  };
  fix('item', db.items); fix('card', db.cards);
}
