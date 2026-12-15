/*
 * BALLERS53 Signatur-Add-in · Event-Handler
 * Wird von build.py erzeugt (Daten aus team.json). Nicht direkt bearbeiten:
 * Änderungen in src/launchevent.template.js bzw. team.json, dann build.py.
 *
 * Läuft in zwei Umgebungen:
 *  - Outlook Web / neues Outlook / Mac / Mobil: im Browser-Runtime über commands.html
 *  - klassisches Outlook für Windows: im reinen JavaScript-Runtime (kein DOM!)
 * Deshalb hier: kein document, kein window, kein fetch – nur reine Funktionen.
 */
var B53SIG_DATA = {
  "base_url": "https://ballers53.github.io/outlook-signatur",
  "layout": "A",
  "claim": "7 Tage. Dein Team. Barcelona.",
  "firma": {
    "name": "BALLERS53 GmbH",
    "strasse": "Röttgener Straße 192",
    "ort": "53127 Bonn",
    "email": "hello@ballers53.com",
    "telefon": "+49 228 97168653",
    "web": "ballers53.com",
    "web_url": "https://ballers53.com",
    "geschaeftsfuehrer": "Francisco Lahora Chulian, Frederic Groß",
    "register": "Amtsgericht Bonn · HRB 30717"
  },
  "utm": "utm_source=email&utm_medium=signatur&utm_campaign=signatur",
  "banner": {
    "aktiv": true,
    "von": "2026-12-15",
    "bis": "2027-03-19",
    "bild": "banner.png",
    "breite": 440,
    "hoehe": 110,
    "alt": "LIGHT UP THE COURT. · BALLERS CUP 2027 · 20. bis 26. März 2027 in Barcelona · Infos für euer Team",
    "link": "https://ballers53.com",
    "nur_neue_mails": true
  },
  "personen": {
    "fran@ballers53.com": {
      "name": "Fran Lahora",
      "titel": "CEO & Mitgründer",
      "mobil": "+49 171 1010596"
    },
    "frederic@ballers53.com": {
      "name": "Frederic Groß",
      "titel": "CFO & Mitgründer",
      "telefon": "+49 228 97168653"
    },
    "jupp@ballers53.com": {
      "name": "Jupp Heumann",
      "titel": "Sales & Operations",
      "telefon": "+49 228 97168653"
    },
    "lina@ballers53.com": {
      "name": "Lina Lindner",
      "titel": "Sponsoring & Marketing",
      "telefon": "+49 228 97168653"
    },
    "tim@ballers53.com": {
      "name": "Tim Lueg",
      "titel": "Werkstudent · Sales & Operations",
      "telefon": "+49 228 97168653"
    },
    "felix@ballers53.com": {
      "name": "Felix Stenzenberger",
      "titel": "Werkstudent · Assistenz GF",
      "telefon": "+49 228 97168653"
    },
    "hello@ballers53.com": {
      "name": "Team BALLERS53",
      "titel": "BALLERS CUP 2027 · Barcelona",
      "telefon": "+49 228 97168653"
    }
  }
};

var B53Sig = (function () {
  var D = B53SIG_DATA;

  function esc(s) {
    return String(s == null ? '' : s)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }
  function tel(s) { return 'tel:' + String(s).replace(/[^+\d]/g, ''); }
  function withUtm(url, content) {
    var u = url + (url.indexOf('?') === -1 ? '?' : '&') + D.utm;
    return content ? u + '&utm_content=' + encodeURIComponent(content) : u;
  }
  function isoDate(d) {
    var m = d.getMonth() + 1, t = d.getDate();
    return d.getFullYear() + '-' + (m < 10 ? '0' : '') + m + '-' + (t < 10 ? '0' : '') + t;
  }

  /* Person zur Absenderadresse; Unbekannte bekommen Name + Adresse aus dem Konto. */
  function person(email, displayName) {
    var key = String(email || '').toLowerCase().trim();
    var p = D.personen[key];
    // Anzeigenamen in Microsoft 365 heißen „Vorname Nachname | BALLERS53“ → Zusatz weg
    var clean = String(displayName || '').replace(/\s*[|·–-]\s*BALLERS53\s*$/i, '').trim();
    var out = { email: key, name: clean || key, titel: '', mobil: '', telefon: '' };
    if (p) { for (var k in p) { if (p.hasOwnProperty(k)) out[k] = p[k]; } }
    return out;
  }

  function bannerActive(variant, today) {
    var b = D.banner;
    if (!b || !b.aktiv) return false;
    if (b.nur_neue_mails && variant !== 'neu') return false;
    var t = isoDate(today || new Date());
    if (b.von && t < b.von) return false;
    if (b.bis && t > b.bis) return false;
    return true;
  }

  var FONT = 'font-family:Arial,Helvetica,sans-serif;';
  var GREEN = '#0F4837', GOLD = '#C9A84C', INK = '#1A1A1A', GREY = '#8A8A85', VIO = '#5B32D6';

  function row(label, value, href) {
    return '<tr>' +
      '<td style="' + FONT + 'font-size:12px;line-height:18px;color:' + GREY + ';padding:0 14px 0 0;white-space:nowrap;">' + esc(label) + '</td>' +
      '<td style="' + FONT + 'font-size:12px;line-height:18px;color:' + INK + ';padding:0;white-space:nowrap;">' +
        '<a href="' + esc(href) + '" style="color:' + INK + ';text-decoration:none;">' + esc(value) + '</a></td>' +
      '</tr>';
  }

  function tbl(inner, extra) {
    return '<table cellpadding="0" cellspacing="0" border="0" role="presentation" style="border-collapse:collapse;' + (extra || '') + '">' + inner + '</table>';
  }

  function nameBlock(p, titleColor) {
    var h = '<tr><td style="' + FONT + 'font-size:15px;line-height:20px;font-weight:bold;color:' + INK + ';padding:0;">' + esc(p.name) + '</td></tr>';
    if (p.titel) h += '<tr><td style="' + FONT + 'font-size:12px;line-height:17px;font-weight:bold;color:' + titleColor + ';padding:1px 0 0;">' + esc(p.titel) + '</td></tr>';
    var rows = '';
    if (p.mobil) rows += row('Mobil', p.mobil, tel(p.mobil));
    if (p.telefon) rows += row('Telefon', p.telefon, tel(p.telefon));
    if (p.email) rows += row('E-Mail', p.email, 'mailto:' + p.email);
    if (rows) h += '<tr><td style="padding:10px 0 0;">' + tbl(rows) + '</td></tr>';
    return h;
  }

  function logo(padTop) {
    return '<tr><td style="padding:' + padTop + 'px 0 0;">' +
      '<a href="' + esc(withUtm(D.firma.web_url, 'logo')) + '" style="text-decoration:none;">' +
      '<img src="' + esc(D.base_url + '/assets/logo.png') + '" width="200" height="20" alt="BALLERS53" ' +
      'style="display:block;width:200px;height:20px;border:0;outline:none;"></a></td></tr>';
  }

  function banner(variant, today) {
    if (!bannerActive(variant, today)) return '';
    var bn = D.banner;
    return '<tr><td style="padding:16px 0 0;">' +
      '<a href="' + esc(withUtm(bn.link, 'banner')) + '" style="text-decoration:none;">' +
      '<img src="' + esc(D.base_url + '/assets/' + bn.bild) + '" width="' + bn.breite + '" height="' + bn.hoehe + '" alt="' + esc(bn.alt) + '" ' +
      'style="display:block;width:' + bn.breite + 'px;height:' + bn.hoehe + 'px;border:0;outline:none;border-radius:12px;"></a></td></tr>';
  }

  function line(kind) {
    if (kind === 'holo') {
      return '<tr><td style="padding:16px 0 0;"><img src="' + esc(D.base_url + '/assets/holo-linie.png') + '" width="440" height="2" alt="" ' +
        'style="display:block;width:440px;height:2px;border:0;"></td></tr>';
    }
    return '<tr><td style="padding:16px 0 0;">' + tbl('<tr><td style="border-top:1px solid ' + GOLD + ';font-size:1px;line-height:1px;height:1px;">&nbsp;</td></tr>', 'width:440px;') + '</td></tr>';
  }

  /* Pflichtangaben (§ 35a GmbHG, § 37a HGB) – in jeder Variante */
  function footer() {
    var F = D.firma;
    var small = FONT + 'font-size:10px;line-height:15px;color:' + GREY + ';padding:0;';
    var a = 'color:' + GREY + ';text-decoration:none;';
    return '<tr><td style="' + small + 'padding-top:8px;">' + esc(F.name) + ' · ' + esc(F.strasse) + ' · ' + esc(F.ort) + '</td></tr>' +
      '<tr><td style="' + small + '">' +
        '<a href="mailto:' + esc(F.email) + '" style="' + a + '">' + esc(F.email) + '</a> · ' +
        '<a href="' + esc(tel(F.telefon)) + '" style="' + a + '">' + esc(F.telefon) + '</a> · ' +
        '<a href="' + esc(withUtm(F.web_url, 'footer')) + '" style="' + a + '">' + esc(F.web) + '</a></td></tr>' +
      '<tr><td style="' + small + '">Geschäftsführer: ' + esc(F.geschaeftsfuehrer) + '</td></tr>' +
      '<tr><td style="' + small + '">' + esc(F.register) + '</td></tr>';
  }

  var LAYOUTS = {
    // A · Klassisch: alles untereinander, Goldlinie
    A: function (p, variant, today) {
      return nameBlock(p, GREEN) + logo(14) + banner(variant, today) + line('gold') + footer();
    },
    // B · Zweispaltig: Kontakt links, grüne Trennlinie, Logo + Claim rechts
    B: function (p, variant, today) {
      var right = logo(0) +
        '<tr><td style="' + FONT + 'font-size:11px;line-height:16px;color:' + GREEN + ';font-weight:bold;padding:8px 0 0;">' + esc(D.claim || '') + '</td></tr>' +
        '<tr><td style="' + FONT + 'font-size:11px;line-height:16px;padding:2px 0 0;"><a href="' + esc(withUtm(D.firma.web_url, 'web')) + '" style="color:' + GREY + ';text-decoration:none;">' + esc(D.firma.web) + '</a></td></tr>';
      var two = '<tr>' +
        '<td valign="top" style="padding:0 18px 0 0;">' + tbl(nameBlock(p, GREEN)) + '</td>' +
        '<td valign="middle" style="padding:2px 0 2px 18px;border-left:2px solid ' + GREEN + ';">' + tbl(right) + '</td>' +
        '</tr>';
      return '<tr><td style="padding:0;">' + tbl(two) + '</td></tr>' + banner(variant, today) + line('gold') + footer();
    },
    // C · Neon-Akzent: wie A, Titel in Violett, Holo-Linie wie auf der Dome-Seite
    C: function (p, variant, today) {
      return nameBlock(p, VIO) + logo(14) + banner(variant, today) + line('holo') + footer();
    }
  };

  /* variant: 'neu' (neue Mail, mit Banner) oder 'antwort' (Antwort/Weiterleitung, ohne Banner) */
  function render(p, variant, today, layout) {
    var fn = LAYOUTS[layout || D.layout] || LAYOUTS.A;
    return '<div style="margin:0;padding:0;"><br></div>' + tbl(fn(p, variant, today), FONT);
  }

  return { render: render, person: person, bannerActive: bannerActive, layouts: ['A', 'B', 'C'], data: D };
})();

/* ---------- Outlook-Anbindung ---------- */

function b53Done(event) { try { event.completed(); } catch (e) { /* nichts */ } }

function b53Insert(event) {
  var mb = Office.context.mailbox, item = mb.item;
  var profile = mb.userProfile || {};

  function apply(fromAddr, fromName, composeType) {
    var variant = (composeType === 'reply' || composeType === 'forward') ? 'antwort' : 'neu';
    var addr = fromAddr || profile.emailAddress;
    var name = (addr && addr.toLowerCase() === String(profile.emailAddress || '').toLowerCase())
      ? profile.displayName : (fromName || profile.displayName);
    var html = B53Sig.render(B53Sig.person(addr, name), variant, new Date());
    // Outlooks eigene Signatur abschalten, sonst stehen zwei untereinander
    if (item.disableClientSignatureAsync) { item.disableClientSignatureAsync(function () {}); }
    item.body.setSignatureAsync(html, { coercionType: Office.CoercionType.Html }, function () { b53Done(event); });
  }

  function withComposeType(fromAddr, fromName) {
    if (item.getComposeTypeAsync) {
      item.getComposeTypeAsync(function (r) {
        apply(fromAddr, fromName, r.status === 'succeeded' && r.value ? r.value.composeType : 'newMail');
      });
    } else {
      apply(fromAddr, fromName, 'newMail');
    }
  }

  try {
    if (item.from && item.from.getAsync) {
      item.from.getAsync(function (r) {
        var v = r.status === 'succeeded' ? r.value : null;
        withComposeType(v && v.emailAddress, v && v.displayName);
      });
    } else {
      withComposeType(null, null);
    }
  } catch (e) {
    b53Done(event);
  }
}

function onNewMessageComposeHandler(event) { b53Insert(event); }
function onMessageFromChangedHandler(event) { b53Insert(event); }
function insertSignature(event) { b53Insert(event); }

if (typeof Office !== 'undefined' && Office.actions && Office.actions.associate) {
  Office.actions.associate('onNewMessageComposeHandler', onNewMessageComposeHandler);
  Office.actions.associate('onMessageFromChangedHandler', onMessageFromChangedHandler);
  Office.actions.associate('insertSignature', insertSignature);
}
