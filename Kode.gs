/**
 * FEELM – Oppfølgingssystem
 * Erstatter det forrige scriptet. Inneholder alt:
 *   1. Automatisk logging av sendte mailer til arket
 *   2. Dashbordet som nettside (doGet)
 *   3. Knappene i dashbordet som skriver tilbake til arket
 *   4. Daglig morgenmail med hvem som må følges opp
 */

// ====== INNSTILLINGER ======
var DAGER_TILBAKE    = 14;
var OPPFOLGING_DAGER = 5;
var FANE_KUNDER      = 'Kunder';
var FANE_FINN        = 'Finn.no';
var FINN_ETIKETT     = 'Finn';
var IGNORER_DOMENER  = ['feelm.no'];
var MINE_ADRESSER    = ['simon@feelm.no']; // logger KUN mail sendt herfra
var LUKKET_STATUS    = ['Svart', 'Møte booket', 'Vunnet', 'Tapt'];

// LIM INN ID-EN TIL ARKET DITT HER (den lange koden i nettadressen til regnearket)
var ARK_ID = 'LIM_INN_ID_HER';

// Valgfritt: API-nøkkel fra console.anthropic.com. Med nøkkel skrives mailene
// personlig ut fra kundens nettside. Uten nøkkel brukes en enkel mal.
var AI_NOKKEL = '';
var AI_MODELL = 'claude-sonnet-5';
// ===========================


/* ============ 0. TILKOBLING TIL ARKET ============ */

function bok() {
  if (ARK_ID && ARK_ID !== 'LIM_INN_ID_HER') {
    return SpreadsheetApp.openById(ARK_ID);
  }
  var aktiv = SpreadsheetApp.getActiveSpreadsheet();
  if (!aktiv) {
    throw new Error('Fant ikke arket. Lim inn ARK_ID øverst i Kode.gs.');
  }
  return aktiv;
}

// Kjør denne for å sjekke at alt henger sammen
function testTilkobling() {
  var b = bok();
  var leads = hentLeads();
  Logger.log('Ark: ' + b.getName());
  Logger.log('Faner: ' + b.getSheets().map(function (s) { return s.getName(); }).join(', '));
  Logger.log('Fant ' + leads.length + ' rader til dashbordet.');
  if (leads.length) { Logger.log('Første: ' + leads[0].selskap + ' / ' + leads[0].emne); }
}


/* ============ 1. DASHBORDET SOM NETTSIDE ============ */

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('FEELM — Oppfølging')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}


/* ============ 2. HENTE DATA TIL DASHBORDET ============ */

function hentLeads() {
  var ss = bok();
  var alle = [];

  var k = ss.getSheetByName(FANE_KUNDER);
  if (k) {
    lesRader(k).forEach(function (r) {
      if (!r.v[0]) { return; }
      var notat = String(r.v[5] || '');
      alle.push(lagLead({
        ark: FANE_KUNDER, rad: r.rad,
        selskap: r.v[0], kontakt: r.v[1], epost: r.v[2],
        sendt: r.v[3], emne: r.v[4], notat: notat,
        oppfolging: r.v[6], status: r.v[7],
        kilde: /linkedin/i.test(notat) ? 'linkedin' : 'epost',
        rolle: '', lenke: ''
      }));
    });
  }

  var f = ss.getSheetByName(FANE_FINN);
  if (f) {
    lesRader(f).forEach(function (r) {
      if (!r.v[0]) { return; }
      alle.push(lagLead({
        ark: FANE_FINN, rad: r.rad,
        selskap: r.v[0], rolle: r.v[1], kontakt: r.v[2], epost: r.v[3],
        lenke: r.v[4], sendt: r.v[6], emne: r.v[7], notat: r.v[8],
        oppfolging: r.v[9], status: r.v[10],
        kilde: 'finn'
      }));
    });
  }

  // Forfalte først, deretter nærmeste oppfølging
  alle.sort(function (a, b) {
    if (a.forfalt !== b.forfalt) { return a.forfalt ? -1 : 1; }
    return (a.sortDato || 9e15) - (b.sortDato || 9e15);
  });

  return alle;
}

function lesRader(ark) {
  var siste = ark.getLastRow();
  if (siste < 2) { return []; }
  var bredde = ark.getLastColumn();
  var verdier = ark.getRange(2, 1, siste - 1, bredde).getValues();
  return verdier.map(function (v, i) { return { rad: i + 2, v: v }; });
}

function lagLead(o) {
  var iDag    = nullstill(new Date());
  var oppf    = (o.oppfolging instanceof Date) ? nullstill(o.oppfolging) : null;
  var status  = String(o.status || '').trim();
  var lukket  = LUKKET_STATUS.indexOf(status) !== -1;
  var forfalt = !lukket && !!oppf && oppf.getTime() <= iDag.getTime();

  var dager = '';
  if (o.sendt instanceof Date) {
    dager = Math.round((iDag - nullstill(o.sendt)) / 86400000);
  }

  return {
    ark: o.ark, rad: o.rad,
    selskap: String(o.selskap || ''),
    rolle: String(o.rolle || ''),
    kontakt: String(o.kontakt || ''),
    epost: String(o.epost || ''),
    lenke: String(o.lenke || ''),
    emne: String(o.emne || ''),
    notat: String(o.notat || ''),
    status: status,
    kilde: o.kilde,
    lukket: lukket,
    forfalt: forfalt,
    sendt: fmt(o.sendt),
    oppfolging: fmt(o.oppfolging),
    dagerSiden: dager,
    sortDato: oppf ? oppf.getTime() : null,
    sendtMs: (o.sendt instanceof Date) ? o.sendt.getTime() : null,
    oppfISO: oppf ? Utilities.formatDate(oppf, Session.getScriptTimeZone(), 'yyyy-MM-dd') : ''
  };
}


/* ============ 3. KNAPPENE I DASHBORDET ============ */

function markerPurret(ark, rad) {
  var s = kolonner(ark);
  var a = bok().getSheetByName(ark);
  var na = String(a.getRange(rad, s.status).getValue());
  a.getRange(rad, s.status).setValue(na === 'Purret 1x' ? 'Purret 2x' : 'Purret 1x');
  a.getRange(rad, s.oppfolging).setValue(leggTilVirkedager(new Date(), OPPFOLGING_DAGER));
  return hentLeads();
}

function markerBesvart(ark, rad) {
  var s = kolonner(ark);
  bok().getSheetByName(ark)
    .getRange(rad, s.status).setValue('Svart');
  return hentLeads();
}

function utsett(ark, rad, dager) {
  var s = kolonner(ark);
  var a = bok().getSheetByName(ark);
  var na = a.getRange(rad, s.oppfolging).getValue();
  var fra = (na instanceof Date) ? na : new Date();
  if (fra < new Date()) { fra = new Date(); }
  a.getRange(rad, s.oppfolging).setValue(leggTilVirkedager(fra, dager));
  return hentLeads();
}

function kolonner(ark) {
  return (ark === FANE_FINN)
    ? { oppfolging: 10, status: 11 }
    : { oppfolging: 7,  status: 8  };
}


/* ============ 4. AUTOMATISK LOGGING AV SENDTE MAILER ============ */

function loggSendteMailer() {
  var ss = bok();
  var arkKunder = ss.getSheetByName(FANE_KUNDER);
  var arkFinn   = ss.getSheetByName(FANE_FINN);
  if (!arkKunder) { throw new Error('Fant ikke fanen "' + FANE_KUNDER + '"'); }

  var loggede = {};
  hentKolonne(arkKunder, 3).forEach(function (e) { loggede[e] = true; });
  if (arkFinn) { hentKolonne(arkFinn, 4).forEach(function (e) { loggede[e] = true; }); }

  var minEpost = Session.getActiveUser().getEmail();
  var traader  = GmailApp.search('in:sent newer_than:' + DAGER_TILBAKE + 'd', 0, 100);
  var nye = 0;

  traader.forEach(function (traad) {
    var erFinn = traad.getLabels().some(function (l) {
      return l.getName().toLowerCase() === FINN_ETIKETT.toLowerCase();
    });

    traad.getMessages().forEach(function (melding) {
      if (!erMin(melding.getFrom())) { return; }

      parseMottakere(melding.getTo()).forEach(function (m) {
        if (!m.epost || loggede[m.epost] || erIgnorert(m.epost)) { return; }

        var sendt = melding.getDate();
        var oppf  = leggTilVirkedager(sendt, OPPFOLGING_DAGER);
        var sel   = selskapFraEpost(m.epost);

        if (erFinn && arkFinn) {
          skrivRad(arkFinn, [sel, '', m.navn, m.epost, '', sendt, sendt,
                             melding.getSubject(), utdrag(melding), oppf, 'Sendt']);
        } else {
          skrivRad(arkKunder, [sel, m.navn, m.epost, sendt,
                               melding.getSubject(), utdrag(melding), oppf, 'Sendt']);
        }
        loggede[m.epost] = true;
        nye++;
      });
    });
  });

  Logger.log('Logget ' + nye + ' nye mailer.');
}


/* ============ 5. DAGLIG MORGENMAIL ============ */

function dagligOppsummering() {
  var forfalte = hentLeads().filter(function (l) { return l.forfalt; });
  var meg = Session.getActiveUser().getEmail();
  if (!forfalte.length) {
    return; // ingen mail når det ikke er noe å purre
  }

  var rader = forfalte.map(function (l) {
    return '<tr>' +
      '<td style="padding:10px 14px;border-bottom:1px solid #E2E4DE">' +
        '<b style="font-size:15px">' + esc(l.selskap) + '</b><br>' +
        '<span style="color:#5C6068;font-size:13px">' + esc(l.kontakt) +
        (l.rolle ? ' · ' + esc(l.rolle) : '') + '</span>' +
      '</td>' +
      '<td style="padding:10px 14px;border-bottom:1px solid #E2E4DE;color:#5C6068;font-size:13px">' +
        esc(l.emne) + '<br><span style="color:#8A8F97">' +
        (l.dagerSiden !== '' ? l.dagerSiden + ' dager siden' : '') + '</span>' +
      '</td>' +
    '</tr>';
  }).join('');

  var url = ScriptApp.getService().getUrl();
  var html =
    '<div style="font-family:Helvetica,Arial,sans-serif;max-width:640px">' +
    '<p style="font-size:20px;margin:0 0 4px"><b>' + forfalte.length +
      (forfalte.length === 1 ? ' kunde' : ' kunder') + ' å følge opp i dag</b></p>' +
    '<p style="color:#5C6068;margin:0 0 18px;font-size:14px">FEELM oppfølging</p>' +
    '<table style="border-collapse:collapse;width:100%">' + rader + '</table>' +
    (url ? '<p style="margin-top:22px"><a href="' + url +
      '" style="background:#14161A;color:#fff;padding:11px 18px;text-decoration:none;' +
      'border-radius:3px;font-size:14px">Åpne dashbordet</a></p>' : '') +
    '</div>';

  MailApp.sendEmail({
    to: meg,
    subject: 'Oppfølging i dag: ' + forfalte.length,
    htmlBody: html
  });
}


/* ============ HJELPEFUNKSJONER ============ */

function hentKolonne(ark, kol) {
  var siste = ark.getLastRow();
  if (siste < 2) { return []; }
  return ark.getRange(2, kol, siste - 1, 1).getValues()
    .map(function (r) { return String(r[0]).trim().toLowerCase(); })
    .filter(function (v) { return v !== ''; });
}

function skrivRad(ark, verdier) {
  var kol = ark.getRange(1, 1, ark.getMaxRows(), 1).getValues();
  var siste = 1;
  for (var i = 0; i < kol.length; i++) {
    if (String(kol[i][0]).trim() !== '') { siste = i + 1; }
  }
  ark.getRange(siste + 1, 1, 1, verdier.length).setValues([verdier]);
}

function parseMottakere(til) {
  if (!til) { return []; }
  return til.split(',').map(function (d) {
    d = d.trim();
    var t = d.match(/^(.*?)\s*<(.+?)>$/);
    return t
      ? { navn: t[1].replace(/["']/g, '').trim(), epost: t[2].trim().toLowerCase() }
      : { navn: '', epost: d.toLowerCase() };
  });
}

function utdrag(melding) {
  var t = String(melding.getPlainBody() || '')
    .replace(/\r/g, '')
    .split('\n')
    .filter(function (l) { return l.trim() !== ''; });
  // hopp over hilsen på første linje
  if (t.length > 1 && t[0].length < 40) { t.shift(); }
  var tekst = t.slice(0, 2).join(' ').trim();
  return tekst.length > 220 ? tekst.slice(0, 217) + '…' : tekst;
}

function erMin(fra) {
  var f = String(fra).toLowerCase();
  return MINE_ADRESSER.some(function (a) { return f.indexOf(a.toLowerCase()) !== -1; });
}

function erIgnorert(e) {
  return IGNORER_DOMENER.some(function (d) { return e.indexOf('@' + d) !== -1; });
}

function selskapFraEpost(e) {
  var n = (e.split('@')[1] || '').split('.')[0];
  return n ? n.charAt(0).toUpperCase() + n.slice(1) : '';
}

function leggTilVirkedager(dato, antall) {
  var d = new Date(dato.getTime()), lagt = 0;
  while (lagt < antall) {
    d.setDate(d.getDate() + 1);
    var u = d.getDay();
    if (u !== 0 && u !== 6) { lagt++; }
  }
  return d;
}

function nullstill(d) {
  var n = new Date(d.getTime());
  n.setHours(0, 0, 0, 0);
  return n;
}

function fmt(d) {
  if (!(d instanceof Date)) { return ''; }
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'dd.MM');
}

function esc(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}


/* ====== KJØR DENNE ÉN GANG FOR Å SLÅ PÅ ALT ====== */
function settOppAutomatikk() {
  ScriptApp.getProjectTriggers().forEach(function (t) { ScriptApp.deleteTrigger(t); });

  ScriptApp.newTrigger('loggSendteMailer').timeBased().everyHours(1).create();

  ScriptApp.newTrigger('synkGmail').timeBased().everyHours(2).create();

  ScriptApp.newTrigger('dagligOppsummering').timeBased()
    .atHour(8).nearMinute(0).everyDays(1).create();

  Logger.log('Ferdig. Logging kjører hver time, morgenmail kl. 08.');
}


/* ============ 6. NYTT FINN-LEAD FRA LENKE ============ */

var SIGNATUR =
  '\n\nmvh,\n' +
  'Simon Dieu | FEELM\n' +
  '+47 467 74 002\n' +
  'Feelm.no | Linkedin | Instagram\n' +
  'Industriveien 24, 1481 Hagan';

/**
 * Tar en finn.no-lenke, henter ut annonsen, lager mailutkast
 * og skriver raden til Finn.no-fanen. Kalles fra dashbordet.
 */
function nyttFinnLead(url) {
  url = String(url || '').trim();
  if (url.indexOf('finn.no') === -1) {
    throw new Error('Det ser ikke ut som en finn.no-lenke.');
  }

  var a = lesAnnonse(url);

  if (!a.epost) {
    throw new Error('Fant ingen e-postadresse i annonsen (' +
      (a.selskap || 'ukjent selskap') + '). Legg den inn manuelt i arket.');
  }

  var ark = bok().getSheetByName(FANE_FINN);
  if (!ark) { throw new Error('Fant ikke fanen ' + FANE_FINN + '.'); }

  // allerede logget?
  var finnes = hentKolonne(ark, 4);
  if (finnes.indexOf(a.epost.toLowerCase()) !== -1) {
    throw new Error(a.epost + ' ligger allerede i Finn.no-fanen.');
  }

  var emne = 'Film og innhold mens dere ansetter';
  var brev = byggFinnMail(a);

  GmailApp.createDraft(a.epost, emne, brev);

  var iDag = new Date();
  skrivRad(ark, [
    a.selskap, a.rolle, a.kontakt, a.epost, url,
    iDag, iDag, emne,
    'Utlyste ' + (a.rolle || 'stilling') + '. Vinkel: produksjon frem til oppstart, ' +
      'pluss kampanjefilm ved siden av den som ansettes.' +
      (a.frist ? ' Søknadsfrist ' + a.frist + '.' : ''),
    leggTilVirkedager(iDag, OPPFOLGING_DAGER),
    'Ikke sendt'
  ]);

  return {
    selskap: a.selskap,
    rolle: a.rolle,
    kontakt: a.kontakt,
    epost: a.epost,
    leads: hentLeads()
  };
}

function lesAnnonse(url) {
  var svar = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true });
  if (svar.getResponseCode() !== 200) {
    throw new Error('Fikk ikke lest annonsen (kode ' + svar.getResponseCode() + ').');
  }
  var html = svar.getContentText();

  // ren tekst uten tagger
  var tekst = html
    .replace(/<script[\s\S]*?<\/script>/gi, ' ')
    .replace(/<style[\s\S]*?<\/style>/gi, ' ')
    .replace(/<[^>]+>/g, ' ')
    .replace(/&amp;/g, '&').replace(/&nbsp;/g, ' ')
    .replace(/\s+/g, ' ');

  var ogTittel = plukk(html, /property=["']og:title["'][^>]*content=["']([^"']+)["']/i)
              || plukk(html, /content=["']([^"']+)["'][^>]*property=["']og:title["']/i)
              || '';

  var rolle = '', selskap = '';
  if (ogTittel) {
    var deler = ogTittel.split('|')[0].split('·');
    rolle = (deler[0] || '').trim();
    if (deler.length > 2) { selskap = (deler[deler.length - 1] || '').trim(); }
    else if (deler.length === 2) { selskap = (deler[1] || '').trim(); }
  }
  selskap = selskap.replace(/^rganisasjonen\s+/i, 'Organisasjonen ').trim();

  var kontakt = plukk(tekst, /Kontaktperson[:\s]+([A-ZÆØÅ][\wÆØÅæøå.\-]+(?:\s+[A-ZÆØÅ][\wÆØÅæøå.\-]+){0,3})/);

  var frist = plukk(tekst, /Frist[:\s]*(\d{1,2}\.\d{1,2}\.\d{4})/);

  // e-post, hopp over finn/schibsted-adresser
  var alle = tekst.match(/[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}/g) || [];
  var epost = '';
  for (var i = 0; i < alle.length; i++) {
    var e = alle[i].toLowerCase();
    if (/(finn\.no|schibsted|sentry|example)/.test(e)) { continue; }
    epost = e;
    break;
  }

  return {
    selskap: selskap || 'Ukjent',
    rolle: rolle || '',
    kontakt: kontakt || '',
    epost: epost,
    frist: frist || ''
  };
}

// Gjor "Daymaker: the physical GTM tool" om til "Daymaker"
function reinsSelskap(tittel) {
  var t = String(tittel || '').split(/[|\u2013\u2014\u00b7:\u2022]/)[0];
  t = t.replace(/\s*[-\u2013]\s.*$/, '');                    // "Navn - tagline"
  t = t.replace(/^(velkommen til|hjem|forside|home)\s+/i, '');
  t = t.replace(/\s*(AS|ASA|AB|Ltd|Inc|LLC)\.?$/i, '');
  t = t.trim();
  if (t.length > 40) { t = t.split(/\s{2,}|,/)[0].trim(); }
  return t;
}

function plukk(str, re) {
  var t = String(str).match(re);
  return t ? t[1].trim() : '';
}

function byggFinnMail(a) {
  var fornavn = (a.kontakt || '').split(' ')[0];
  var hei = fornavn ? 'Hei ' + fornavn + ',' : 'Hei,';
  var rolle = a.rolle ? a.rolle.toLowerCase() : 'en innholdsperson';

  return hei + '\n\n' +
    'Så at dere søker ' + rolle + '. Da er behovet for film og innhold ' +
    'sannsynligvis allerede der.\n\n' +
    'Vi i FEELM lager brand- og sosiale filmer for selskaper innen sport, lifestyle, ' +
    'property og tech, blant annet BMW og Salomon. Arbeidet vårt ligger på feelm.no.\n\n' +
    'To ting vi ofte løser i sånne situasjoner: produksjon i mellomtiden frem til ' +
    'vedkommende er på plass, og de tyngre kampanjefilmene ved siden av, sånn at én ' +
    'person slipper å stå for strategi, filming, klipping og analyse alene.\n\n' +
    'Vi sitter på flere konsepter vi har lyst til å få til med dere. Kunne vi tatt en ' +
    'kort Google Meet på 15 minutter der vi presenterer noen av tankene?' +
    SIGNATUR;
}


/* ============ 7. NYTT E-POST-LEAD FRA NETTSIDE ============ */

var TONER = {
  lekent:     'Leken og uformell. Tør å være morsom, men aldri fjollete.',
  informativt:'Saklig og konkret. Fakta og verdi, lite pynt.',
  ordentlig:  'Voksen og profesjonell, men varm. Passer store merkevarer og offentlig sektor.',
  kort:       'Maks 70 ord. Rett på sak, ingen oppvarming.'
};

function nyttEpostLead(epost, url, tone) {
  epost = String(epost || '').trim().toLowerCase();
  url   = String(url || '').trim();

  if (!/^[^@\s]+@[^@\s]+\.[a-z]{2,}$/i.test(epost)) {
    throw new Error('Det ser ikke ut som en gyldig e-postadresse.');
  }
  if (url && url.indexOf('http') !== 0) { url = 'https://' + url; }

  var ark = bok().getSheetByName(FANE_KUNDER);
  if (!ark) { throw new Error('Fant ikke fanen ' + FANE_KUNDER + '.'); }
  if (hentKolonne(ark, 3).indexOf(epost) !== -1) {
    throw new Error(epost + ' ligger allerede i Kunder-fanen.');
  }

  var side = url ? lesNettside(url) : { tittel: '', tekst: '', sosiale: [] };
  var res  = skrivKundeMail(side, tone, epost, url);

  GmailApp.createDraft(epost, res.emne, res.brev);

  var iDag = new Date();
  skrivRad(ark, [
    side.selskap || epost.split('@')[1].split('.')[0],
    '', epost, iDag, res.emne,
    res.oppsummering,
    leggTilVirkedager(iDag, OPPFOLGING_DAGER),
    'Ikke sendt'
  ]);

  return { epost: epost, selskap: side.selskap, emne: res.emne, leads: hentLeads() };
}

function lesNettside(url) {
  var svar = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true });
  if (svar.getResponseCode() !== 200) {
    throw new Error('Fikk ikke lest nettsiden (kode ' + svar.getResponseCode() + ').');
  }
  var html = svar.getContentText();

  var sosiale = [];
  ['instagram.com', 'linkedin.com', 'tiktok.com', 'youtube.com', 'facebook.com']
    .forEach(function (d) {
      var t = html.match(new RegExp('https?://[^"\'\\s>]*' + d.replace('.', '\\.') + '[^"\'\\s>]*', 'i'));
      if (t) { sosiale.push(t[0]); }
    });

  var beskrivelse = plukk(html, /name=["']description["'][^>]*content=["']([^"']+)["']/i)
                 || plukk(html, /property=["']og:description["'][^>]*content=["']([^"']+)["']/i)
                 || '';
  var tittel = plukk(html, /<title[^>]*>([^<]+)<\/title>/i) || '';

  var tekst = html
    .replace(/<script[\s\S]*?<\/script>/gi, ' ')
    .replace(/<style[\s\S]*?<\/style>/gi, ' ')
    .replace(/<[^>]+>/g, ' ')
    .replace(/&amp;/g, '&').replace(/&nbsp;/g, ' ').replace(/&#39;/g, "'")
    .replace(/\s+/g, ' ')
    .trim();

  return {
    selskap: reinsSelskap(tittel),
    tittel: tittel,
    beskrivelse: beskrivelse,
    tekst: tekst.slice(0, 6000),
    sosiale: sosiale
  };
}

function skrivKundeMail(side, tone, epost, url) {
  var tonetekst = TONER[tone] || TONER.informativt;

  if (AI_NOKKEL) {
    try { return aiMail(side, tonetekst, url); }
    catch (e) { Logger.log('AI feilet, bruker mal: ' + e.message); }
  }

  var navn = side.selskap || 'dere';
  var brev = 'Hei,\n\n' +
    'Jeg tok en titt på ' + navn + ', og tenkte med en gang at det er mye her ' +
    'som fortjener å bli fortalt visuelt.\n\n' +
    'Vi i FEELM lager brand- og sosiale filmer for selskaper innen sport, lifestyle, ' +
    'property og tech, blant annet BMW og Salomon. Arbeidet vårt ligger på feelm.no.\n\n' +
    'Vi sitter på flere konsepter vi har lyst til å få til med dere. Kunne vi tatt en ' +
    'kort Google Meet på 15 minutter der vi presenterer noen av tankene?' + SIGNATUR;

  return {
    emne: 'Film og innhold for ' + navn,
    brev: brev,
    oppsummering: 'Generell intro sendt via dashbordet. Mal, ikke personalisert.'
  };
}

function aiMail(side, tonetekst, url) {
  var system =
    'Du skriver kald outreach på vegne av FEELM, et norsk kreativt studio som jobber i ' +
    'krysningspunktet sport, lifestyle, property og tech, og som selger kreativ tenkning, ' +
    'strategi og regi. Referanser: BMW og Salomon.\n' +
    'REGLER:\n' +
    '- Finn EN konkret ting hos kunden og bygg mailen på den. Aldri generisk skryt.\n' +
    '- ALDRI bruk tankestrek (—). Bruk punktum eller komma.\n' +
    '- Skriv menneskelig, som en travel person som skrev raskt. Ingen buzzwords.\n' +
    '- Nevn feelm.no en gang, naturlig i teksten.\n' +
    '- Avslutt med at vi sitter på konsepter vi vil dele, og foreslå 15 min Google Meet.\n' +
    '- IKKE skriv hilsen eller signatur til slutt. Avslutt på CTA-en.\n' +
    '- Maks 130 ord. Skriv på samme språk som nettsiden.\n' +
    '- Ikke dikt opp fakta.\n' +
    'TONE: ' + tonetekst + '\n' +
    'SVARFORMAT: forste linje "EMNE: ...", deretter blank linje, deretter brodteksten. ' +
    'Helt til slutt en linje "NOTAT: ..." med en kort setning om hvilken vinkel du valgte.';

  var bruker = 'Nettside: ' + (url || 'ukjent') + '\n' +
    'Tittel: ' + side.tittel + '\n' +
    'Beskrivelse: ' + side.beskrivelse + '\n' +
    (side.sosiale.length ? 'Sosiale kanaler: ' + side.sosiale.join(', ') + '\n' : '') +
    'Innhold fra siden:\n' + side.tekst;

  var svar = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
    method: 'post',
    contentType: 'application/json',
    muteHttpExceptions: true,
    headers: { 'x-api-key': AI_NOKKEL, 'anthropic-version': '2023-06-01' },
    payload: JSON.stringify({
      model: AI_MODELL,
      max_tokens: 900,
      system: system,
      messages: [{ role: 'user', content: bruker }]
    })
  });

  if (svar.getResponseCode() !== 200) {
    throw new Error('API svarte ' + svar.getResponseCode() + ': ' + svar.getContentText().slice(0, 200));
  }

  var data = JSON.parse(svar.getContentText());
  var ut = (data.content && data.content[0] && data.content[0].text) || '';
  if (!ut) { throw new Error('Tomt svar fra API.'); }

  var emne = plukk(ut, /EMNE:\s*(.+)/) || 'En idé til dere';
  var notat = plukk(ut, /NOTAT:\s*([\s\S]+)$/) || '';

  var brev = ut
    .replace(/EMNE:.*\n?/, '')
    .replace(/NOTAT:[\s\S]*$/, '')
    .trim();

  return { emne: emne, brev: brev + SIGNATUR, oppsummering: notat };
}


/* ====== TEST AT API-NØKKELEN VIRKER ====== */
function testAI() {
  if (!AI_NOKKEL) {
    Logger.log('Ingen nøkkel satt. Lim inn i AI_NOKKEL øverst i Kode.gs.');
    return;
  }
  var side = lesNettside('https://feelm.no');
  Logger.log('Leste nettside: ' + (side.selskap || side.tittel));
  var r = aiMail(side, TONER.informativt, 'https://feelm.no');
  Logger.log('EMNE: ' + r.emne);
  Logger.log('VINKEL: ' + r.oppsummering);
  Logger.log('---- MAIL ----\n' + r.brev);
}


/* ============ 8. STATUS, PÅMINNELSE OG GMAIL-SYNK ============ */

var ALLE_STATUS = ['Ikke sendt', 'Sendt', 'Purret 1x', 'Purret 2x',
                   'Svart', 'Møte booket', 'Vunnet', 'Tapt'];

function statusValg() { return ALLE_STATUS; }

function settStatus(ark, rad, status) {
  if (ALLE_STATUS.indexOf(status) === -1) { throw new Error('Ukjent status: ' + status); }
  var k = kolonner(ark);
  bok().getSheetByName(ark).getRange(rad, k.status).setValue(status);
  return hentLeads();
}

function settOppfolging(ark, rad, iso) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(iso))) {
    throw new Error('Ugyldig dato.');
  }
  var d = new Date(iso + 'T09:00:00');
  var k = kolonner(ark);
  bok().getSheetByName(ark).getRange(rad, k.oppfolging).setValue(d);
  return hentLeads();
}

/**
 * Leser Gmail og oppdaterer radene selv:
 *  - har kunden svart, settes status til Svart
 *  - har du sendt en ny mail til dem, flyttes oppfølgingsdatoen og status bumpes
 */
function synkGmail() {
  var b = bok();
  var endret = 0;

  [FANE_KUNDER, FANE_FINN].forEach(function (navn) {
    var ark = b.getSheetByName(navn);
    if (!ark) { return; }

    var k        = kolonner(navn);
    var epostKol = (navn === FANE_FINN) ? 4 : 3;
    var sendtKol = (navn === FANE_FINN) ? 7 : 4;
    var siste    = ark.getLastRow();
    if (siste < 2) { return; }

    var data = ark.getRange(2, 1, siste - 1, ark.getLastColumn()).getValues();

    data.forEach(function (r, i) {
      var rad   = i + 2;
      var epost = String(r[epostKol - 1] || '').trim().toLowerCase();
      if (!epost) { return; }

      var status = String(r[k.status - 1] || '').trim();
      if (LUKKET_STATUS.indexOf(status) !== -1) { return; }

      // 1. Har de svart?
      if (GmailApp.search('from:' + epost + ' newer_than:90d', 0, 1).length) {
        ark.getRange(rad, k.status).setValue('Svart');
        endret++;
        return;
      }

      // 2. Har jeg sendt noe nytt til dem?
      var sisteSendt = null;
      GmailApp.search('to:' + epost + ' in:sent newer_than:90d', 0, 5)
        .forEach(function (t) {
          t.getMessages().forEach(function (m) {
            if (erMin(m.getFrom())) {
              if (!sisteSendt || m.getDate() > sisteSendt) { sisteSendt = m.getDate(); }
            }
          });
        });

      var logget = r[sendtKol - 1];
      if (sisteSendt && logget instanceof Date &&
          sisteSendt.getTime() > logget.getTime() + 60000) {
        ark.getRange(rad, sendtKol).setValue(sisteSendt);
        ark.getRange(rad, k.oppfolging)
           .setValue(leggTilVirkedager(sisteSendt, OPPFOLGING_DAGER));
        if (status === 'Sendt')           { ark.getRange(rad, k.status).setValue('Purret 1x'); }
        else if (status === 'Purret 1x')  { ark.getRange(rad, k.status).setValue('Purret 2x'); }
        endret++;
      }
    });
  });

  Logger.log('Synk ferdig. ' + endret + ' rader oppdatert.');
  return hentLeads();
}
