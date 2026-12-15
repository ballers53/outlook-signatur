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
  "firma": {
    "name": "BALLERS53 GmbH",
    "strasse": "Röttgener Straße 192",
    "ort": "53127 Bonn",
    "email": "hello@ballers53.com",
    "telefon": "+49 228 97168653",
    "geschaeftsfuehrer": "Francisco Lahora Chulian, Frederic Groß"
  },
  "utm": "utm_source=email&utm_medium=signatur&utm_campaign=signatur",
  "banner": {
    "aktiv": true,
    "von": "2026-12-15",
    "bis": "2027-03-19",
    "breite": 440,
    "hoehe": 110,
    "nur_neue_mails": true
  },
  "sprachen": {
    "de": {
      "mobil": "Mobil",
      "telefon": "Telefon",
      "email": "E-Mail",
      "geschaeftsfuehrer": "Geschäftsführer",
      "register": "Amtsgericht Bonn · HRB 30717",
      "land": "",
      "banner": {
        "bild": "banner.png",
        "zeile": "Jugendturnier U12–U18 · Barcelona",
        "datum": "20. bis 26. März 2027",
        "knopf": "Infos für euer Team →",
        "alt": "LIGHT UP THE COURT. · BALLERS CUP 2027 · 20. bis 26. März 2027 in Barcelona · Infos für euer Team"
      }
    },
    "es": {
      "mobil": "Móvil",
      "telefon": "Teléfono",
      "email": "Correo",
      "geschaeftsfuehrer": "Dirección general",
      "register": "Registro mercantil: Amtsgericht Bonn · HRB 30717",
      "land": "Alemania",
      "banner": {
        "bild": "banner-es.png",
        "zeile": "Torneo juvenil U12–U18 · Barcelona",
        "datum": "del 20 al 26 de marzo de 2027",
        "knopf": "Info para vuestro equipo →",
        "alt": "LIGHT UP THE COURT. · BALLERS CUP 2027 · del 20 al 26 de marzo de 2027 en Barcelona · Info para vuestro equipo"
      }
    },
    "en": {
      "mobil": "Mobile",
      "telefon": "Phone",
      "email": "Email",
      "geschaeftsfuehrer": "Managing Directors",
      "register": "Commercial register: Amtsgericht Bonn · HRB 30717",
      "land": "Germany",
      "banner": {
        "bild": "banner-en.png",
        "zeile": "Youth tournament U12–U18 · Barcelona",
        "datum": "20 to 26 March 2027",
        "knopf": "Info for your team →",
        "alt": "LIGHT UP THE COURT. · BALLERS CUP 2027 · 20 to 26 March 2027 in Barcelona · Info for your team"
      }
    }
  },
  "marken": {
    "ballers53": {
      "logo": "logo.png",
      "logo_breite": 200,
      "logo_hoehe": 20,
      "logo_alt": "BALLERS53",
      "farbe": "#0F4837",
      "linie": "#C9A84C",
      "web": "ballers53.com",
      "web_url": "https://ballers53.com",
      "claim": "7 Tage. Dein Team. Barcelona.",
      "sprachen": {
        "es": {
          "web_url": "https://www.ballers53.com/es",
          "claim": "7 días. Un equipo. Barcelona."
        },
        "en": {
          "web_url": "https://www.ballers53.com/en",
          "claim": "7 days. Your team. Barcelona."
        }
      }
    },
    "padel53": {
      "logo": "logo-padel53.png",
      "logo_breite": 200,
      "logo_hoehe": 31,
      "logo_alt": "PADEL53",
      "farbe": "#1B48D1",
      "linie": "#C9A84C",
      "web": "padel.ballers53.com",
      "web_url": "https://padel.ballers53.com",
      "claim": "Spielen. Gewinnen. Feiern.",
      "banner": false,
      "email": "padel@ballers53.com",
      "markenhinweis": "PADEL53 ist eine Marke der BALLERS53 GmbH",
      "sprachen": {
        "es": {
          "markenhinweis": "PADEL53 es una marca de BALLERS53 GmbH"
        },
        "en": {
          "markenhinweis": "PADEL53 is a brand of BALLERS53 GmbH"
        }
      }
    }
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
    "till@ballers53.com": {
      "name": "Till Pape",
      "titel": "Gesellschafter",
      "telefon": "+49 228 97168653"
    },
    "jupp@ballers53.com": {
      "name": "Jupp Heumann",
      "titel": "Sales & Operations",
      "telefon": "+49 228 97168653"
    },
    "alex@ballers53.com": {
      "name": "Alex Dohr",
      "titel": "Sales & Operations",
      "telefon": "+49 228 97168653"
    },
    "janos@ballers53.com": {
      "name": "János Zsombor Bokodi",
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
    "alberto@ballers53.com": {
      "name": "Alberto Peña Gómez",
      "titel": "Ventas y Asesoramiento a Clubes",
      "telefon": "+49 228 97168653",
      "sprache": "es"
    },
    "hello@ballers53.com": {
      "name": "Team BALLERS53",
      "titel": "BALLERS CUP 2027 · Barcelona",
      "telefon": "+49 228 97168653"
    },
    "contact@ballers53.com": {
      "name": "Team BALLERS53",
      "titel": "BALLERS CUP 2027 · Barcelona",
      "telefon": "+49 228 97168653",
      "sprache": "en"
    },
    "media@ballers53.com": {
      "name": "BALLERS53 Media",
      "titel": "BALLERS CUP 2027 · Barcelona",
      "telefon": "+49 228 97168653",
      "sprache": "en"
    },
    "padel@ballers53.com": {
      "name": "Team PADEL53",
      "titel": "Padel-Turnierreisen für 2er-Teams",
      "telefon": "+49 228 97168653",
      "marke": "padel53"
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
  function merge(a, b) {
    var o = {}, k;
    for (k in a) { if (a.hasOwnProperty(k)) o[k] = a[k]; }
    for (k in b || {}) { if (b.hasOwnProperty(k)) o[k] = b[k]; }
    return o;
  }

  /* Person zur Absenderadresse; Unbekannte bekommen Name + Adresse aus dem Konto. */
  function person(email, displayName) {
    var key = String(email || '').toLowerCase().trim();
    // Anzeigenamen in Microsoft 365 heißen „Vorname Nachname | BALLERS53“ → Zusatz weg
    var clean = String(displayName || '').replace(/\s*[|·–-]\s*BALLERS53\s*$/i, '').trim();
    var out = merge({ email: key, name: clean || key, titel: '', mobil: '', telefon: '', sprache: 'de', marke: 'ballers53' }, D.personen[key]);
    if (!D.sprachen[out.sprache]) out.sprache = 'de';
    if (!D.marken[out.marke]) out.marke = 'ballers53';
    return out;
  }

  /* Texte der Sprache + Angaben der Marke (Logo, Farben, Website, Banner) */
  function ctx(p) {
    var L = D.sprachen[p.sprache];
    var M = merge(D.marken[p.marke], (D.marken[p.marke].sprachen || {})[p.sprache]);
    return { L: L, M: M, lang: p.sprache };
  }

  function bannerActive(variant, today, p) {
    var b = D.banner;
    if (!b || !b.aktiv) return false;
    if (p && ctx(p).M.banner === false) return false;
    if (b.nur_neue_mails && variant !== 'neu') return false;
    var t = isoDate(today || new Date());
    if (b.von && t < b.von) return false;
    if (b.bis && t > b.bis) return false;
    return true;
  }

  var FONT = 'font-family:Arial,Helvetica,sans-serif;';
  var GOLD = '#C9A84C', INK = '#1A1A1A', GREY = '#8A8A85', VIO = '#5B32D6';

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

  function nameBlock(p, c, titleColor) {
    var h = '<tr><td style="' + FONT + 'font-size:15px;line-height:20px;font-weight:bold;color:' + INK + ';padding:0;">' + esc(p.name) + '</td></tr>';
    if (p.titel) h += '<tr><td style="' + FONT + 'font-size:12px;line-height:17px;font-weight:bold;color:' + (titleColor || c.M.farbe) + ';padding:1px 0 0;">' + esc(p.titel) + '</td></tr>';
    var rows = '';
    if (p.mobil) rows += row(c.L.mobil, p.mobil, tel(p.mobil));
    if (p.telefon) rows += row(c.L.telefon, p.telefon, tel(p.telefon));
    if (p.email) rows += row(c.L.email, p.email, 'mailto:' + p.email);
    if (rows) h += '<tr><td style="padding:10px 0 0;">' + tbl(rows) + '</td></tr>';
    return h;
  }

  function logo(c, padTop) {
    var M = c.M;
    return '<tr><td style="padding:' + padTop + 'px 0 0;">' +
      '<a href="' + esc(withUtm(M.web_url, 'logo')) + '" style="text-decoration:none;">' +
      '<img src="' + esc(D.base_url + '/assets/' + M.logo) + '" width="' + M.logo_breite + '" height="' + M.logo_hoehe + '" alt="' + esc(M.logo_alt) + '" ' +
      'style="display:block;width:' + M.logo_breite + 'px;height:' + M.logo_hoehe + 'px;border:0;outline:none;"></a></td></tr>';
  }

  function banner(p, c, variant, today) {
    if (!bannerActive(variant, today, p)) return '';
    var bn = D.banner, B = c.L.banner;
    return '<tr><td style="padding:16px 0 0;">' +
      '<a href="' + esc(withUtm(c.M.web_url, 'banner')) + '" style="text-decoration:none;">' +
      '<img src="' + esc(D.base_url + '/assets/' + B.bild) + '" width="' + bn.breite + '" height="' + bn.hoehe + '" alt="' + esc(B.alt) + '" ' +
      'style="display:block;width:' + bn.breite + 'px;height:' + bn.hoehe + 'px;border:0;outline:none;border-radius:12px;"></a></td></tr>';
  }

  function line(kind, c) {
    if (kind === 'holo') {
      return '<tr><td style="padding:16px 0 0;"><img src="' + esc(D.base_url + '/assets/holo-linie.png') + '" width="440" height="2" alt="" ' +
        'style="display:block;width:440px;height:2px;border:0;"></td></tr>';
    }
    return '<tr><td style="padding:16px 0 0;">' + tbl('<tr><td style="border-top:1px solid ' + (c.M.linie || GOLD) + ';font-size:1px;line-height:1px;height:1px;">&nbsp;</td></tr>', 'width:440px;') + '</td></tr>';
  }

  /* Pflichtangaben (§ 35a GmbHG, § 37a HGB) – in jeder Variante und Sprache */
  function footer(c) {
    var F = D.firma, L = c.L, M = c.M;
    var small = FONT + 'font-size:10px;line-height:15px;color:' + GREY + ';padding:0;';
    var a = 'color:' + GREY + ';text-decoration:none;';
    var first = (M.markenhinweis ? esc(M.markenhinweis) : esc(F.name)) + ' · ' + esc(F.strasse) + ' · ' + esc(F.ort) + (L.land ? ' · ' + esc(L.land) : '');
    var email = M.email || F.email;
    return '<tr><td style="' + small + 'padding-top:8px;">' + first + '</td></tr>' +
      '<tr><td style="' + small + '">' +
        '<a href="mailto:' + esc(email) + '" style="' + a + '">' + esc(email) + '</a> · ' +
        '<a href="' + esc(tel(F.telefon)) + '" style="' + a + '">' + esc(F.telefon) + '</a> · ' +
        '<a href="' + esc(withUtm(M.web_url, 'footer')) + '" style="' + a + '">' + esc(M.web) + '</a></td></tr>' +
      '<tr><td style="' + small + '">' + esc(L.geschaeftsfuehrer) + ': ' + esc(F.geschaeftsfuehrer) + '</td></tr>' +
      '<tr><td style="' + small + '">' + esc(L.register) + '</td></tr>';
  }

  var LAYOUTS = {
    // A · Klassisch: alles untereinander, Linie in Markenfarbe
    A: function (p, c, variant, today) {
      return nameBlock(p, c) + logo(c, 14) + banner(p, c, variant, today) + line('gold', c) + footer(c);
    },
    // B · Zweispaltig: Kontakt links, Trennlinie, Logo + Claim rechts
    B: function (p, c, variant, today) {
      var right = logo(c, 0) +
        '<tr><td style="' + FONT + 'font-size:11px;line-height:16px;color:' + c.M.farbe + ';font-weight:bold;padding:8px 0 0;">' + esc(c.M.claim || '') + '</td></tr>' +
        '<tr><td style="' + FONT + 'font-size:11px;line-height:16px;padding:2px 0 0;"><a href="' + esc(withUtm(c.M.web_url, 'web')) + '" style="color:' + GREY + ';text-decoration:none;">' + esc(c.M.web) + '</a></td></tr>';
      var two = '<tr>' +
        '<td valign="top" style="padding:0 18px 0 0;">' + tbl(nameBlock(p, c)) + '</td>' +
        '<td valign="middle" style="padding:2px 0 2px 18px;border-left:2px solid ' + c.M.farbe + ';">' + tbl(right) + '</td>' +
        '</tr>';
      return '<tr><td style="padding:0;">' + tbl(two) + '</td></tr>' + banner(p, c, variant, today) + line('gold', c) + footer(c);
    },
    // C · Neon-Akzent: wie A, Titel in Violett, Holo-Linie wie auf der Dome-Seite
    C: function (p, c, variant, today) {
      return nameBlock(p, c, VIO) + logo(c, 14) + banner(p, c, variant, today) + line('holo', c) + footer(c);
    }
  };

  /* variant: 'neu' (neue Mail, mit Banner) oder 'antwort' (Antwort/Weiterleitung, ohne Banner) */
  function render(p, variant, today, layout) {
    var fn = LAYOUTS[layout || D.layout] || LAYOUTS.A;
    return '<div style="margin:0;padding:0;"><br></div>' + tbl(fn(p, ctx(p), variant, today), FONT);
  }

  return { render: render, person: person, bannerActive: bannerActive, layouts: ['A', 'B', 'C'], data: D };
})();

/* ---------- Outlook-Anbindung ---------- */

/* Fehler sichtbar machen: kleine Info-Leiste in der Mail (statt stillem Hängen) */
function b53Notify(item, text) {
  try {
    if (item && item.notificationMessages) {
      item.notificationMessages.replaceAsync('b53sig', {
        type: Office.MailboxEnums.ItemNotificationMessageType.InformationalMessage,
        message: String(text).slice(0, 150), icon: 'Icon.16x16', persistent: false
      }, function () {});
    }
  } catch (e) { /* nichts */ }
}

function b53Insert(event) {
  var finished = false, item = null;
  function done(err) {
    if (finished) return;
    finished = true;
    if (err) b53Notify(item, 'BALLERS53 Signatur: ' + err);
    try { event.completed(); } catch (e) { /* nichts */ }
  }
  // Sicherung: Outlook darf nie hängen bleiben
  if (typeof setTimeout === 'function') { setTimeout(function () { done('Zeitüberschreitung'); }, 10000); }

  try {
    var mb = Office.context.mailbox;
    item = mb.item;
    var profile = mb.userProfile || {};

    var apply = function (fromAddr, fromName, composeType) {
      try {
        var variant = (composeType === 'reply' || composeType === 'forward') ? 'antwort' : 'neu';
        var addr = fromAddr || profile.emailAddress;
        var name = (addr && addr.toLowerCase() === String(profile.emailAddress || '').toLowerCase())
          ? profile.displayName : (fromName || profile.displayName);
        var html = B53Sig.render(B53Sig.person(addr, name), variant, new Date());
        item.body.setSignatureAsync(html, { coercionType: Office.CoercionType.Html }, function (r) {
          if (r && r.status === 'failed') { done('Signatur nicht gesetzt (' + (r.error && r.error.message) + ')'); return; }
          // Outlooks eigene Signatur abschalten, sonst stehen zwei untereinander
          if (item.disableClientSignatureAsync) {
            item.disableClientSignatureAsync(function () { done(); });
          } else {
            done();
          }
        });
      } catch (e) { done(e && e.message ? e.message : String(e)); }
    };

    var withComposeType = function (fromAddr, fromName) {
      if (item.getComposeTypeAsync) {
        item.getComposeTypeAsync(function (r) {
          apply(fromAddr, fromName, r && r.status === 'succeeded' && r.value ? r.value.composeType : 'newMail');
        });
      } else {
        apply(fromAddr, fromName, 'newMail');
      }
    };

    if (item.from && item.from.getAsync) {
      item.from.getAsync(function (r) {
        var v = r && r.status === 'succeeded' ? r.value : null;
        withComposeType(v && v.emailAddress, v && v.displayName);
      });
    } else {
      withComposeType(null, null);
    }
  } catch (e) {
    done(e && e.message ? e.message : String(e));
  }
}

function onNewMessageComposeHandler(event) { b53Insert(event); }
function onMessageFromChangedHandler(event) { b53Insert(event); }
function insertSignature(event) { b53Insert(event); }

if (typeof Office !== 'undefined') {
  // Wie in Microsofts Vorlagen: Office.js in der Funktionsdatei fertig initialisieren
  if (Office.onReady) { Office.onReady(function () {}); }
  if (Office.actions && Office.actions.associate) {
    Office.actions.associate('onNewMessageComposeHandler', onNewMessageComposeHandler);
    Office.actions.associate('onMessageFromChangedHandler', onMessageFromChangedHandler);
    Office.actions.associate('insertSignature', insertSignature);
  }
}
