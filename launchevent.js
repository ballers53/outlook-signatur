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
      "register": "Sitz: Bonn · Handelsregister: Amtsgericht Bonn, HRB 30717",
      "land": "",
      "banner": {
        "bild": "banner-bc27-dome-de.jpg",
        "zeile": "Jugendturnier U12–U18 · Barcelona",
        "datum": "20. bis 26. März 2027",
        "knopf": "Infos für euer Team →",
        "alt": "LIGHT UP THE COURT. · BALLERS CUP 2027 · 20. bis 26. März 2027 in Barcelona · Infos für euer Team"
      },
      "unionsmarke": "BALLERS53® ist eine eingetragene Unionsmarke der BALLERS53 GmbH."
    },
    "es": {
      "mobil": "Móvil",
      "telefon": "Teléfono",
      "email": "Correo",
      "geschaeftsfuehrer": "Gerentes",
      "register": "Domicilio social: Bonn · Registro Mercantil: Amtsgericht Bonn, HRB 30717",
      "land": "Alemania",
      "banner": {
        "bild": "banner-bc27-dome-es.jpg",
        "zeile": "Torneo de base U12–U18 · Barcelona",
        "datum": "del 20 al 26 de marzo",
        "knopf": "Info para vuestro equipo →",
        "alt": "LIGHT UP THE COURT. · BALLERS CUP 2027 · del 20 al 26 de marzo de 2027 en Barcelona · Info para vuestro equipo"
      },
      "unionsmarke": "BALLERS53® es una marca de la Unión Europea registrada a nombre de BALLERS53 GmbH."
    },
    "en": {
      "mobil": "Mobile",
      "telefon": "Phone",
      "email": "Email",
      "geschaeftsfuehrer": "Managing Directors",
      "register": "Registered office: Bonn · Commercial register: Amtsgericht Bonn, HRB 30717",
      "land": "Germany",
      "banner": {
        "bild": "banner-bc27-dome-en.jpg",
        "zeile": "U12–U18 youth tournament · Barcelona",
        "datum": "20 to 26 March 2027",
        "knopf": "Info for your team →",
        "alt": "LIGHT UP THE COURT. · BALLERS CUP 2027 · 20 to 26 March 2027 in Barcelona · Info for your team"
      },
      "unionsmarke": "BALLERS53® is a registered EU trade mark of BALLERS53 GmbH."
    }
  },
  "marken": {
    "ballers53": {
      "logo": "logo.png",
      "logo_breite": 212,
      "logo_hoehe": 20,
      "logo_alt": "BALLERS53®",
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
      "logo_breite": 168,
      "logo_hoehe": 26,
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
      },
      "unionsmarke": false
    }
  },
  "personen": {
    "fran@ballers53.com": {
      "name": "Francisco Lahora",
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
      "titel": "Werkstudent · Assistenz der Geschäftsführung",
      "telefon": "+49 228 97168653"
    },
    "alberto@ballers53.com": {
      "name": "Alberto Peña Gómez",
      "titel": "Ventas y asesoramiento a clubes",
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

  // mso-line-height-rule: Outlook für Windows (Word-Engine) hält sonst die Zeilenhöhen nicht
  var FONT = 'font-family:Arial,Helvetica,sans-serif;mso-line-height-rule:exactly;';
  // GREY #6B6B66 auf Weiß ≈ 5,3:1 (WCAG AA), vorher #8A8A85 ≈ 3,5:1
  var GOLD = '#C9A84C', INK = '#1A1A1A', GREY = '#6B6B66', VIO = '#5B32D6';
  var W = 440; // Gesamtbreite; auf schmalen Bildschirmen schrumpfen Banner und Linie mit

  function row(label, value, href) {
    return '<tr>' +
      '<td style="' + FONT + 'font-size:12px;line-height:20px;color:' + GREY + ';padding:0 14px 0 0;white-space:nowrap;">' + esc(label) + '</td>' +
      '<td style="' + FONT + 'font-size:12px;line-height:20px;color:' + INK + ';padding:0;white-space:nowrap;">' +
        '<a href="' + esc(href) + '" style="color:' + INK + ';text-decoration:none;">' + esc(value) + '</a></td>' +
      '</tr>';
  }

  function tbl(inner, extra, attrs) {
    return '<table cellpadding="0" cellspacing="0" border="0" role="presentation"' + (attrs || '') + ' style="border-collapse:collapse;' + (extra || '') + '">' + inner + '</table>';
  }

  function nameBlock(p, c, titleColor) {
    var h = '<tr><td style="' + FONT + 'font-size:16px;line-height:21px;font-weight:bold;color:' + INK + ';padding:0;">' + esc(p.name) + '</td></tr>';
    if (p.titel) h += '<tr><td style="' + FONT + 'font-size:12px;line-height:17px;font-weight:bold;color:' + (titleColor || c.M.farbe) + ';padding:2px 0 0;">' + esc(p.titel) + '</td></tr>';
    var rows = '';
    if (p.mobil) rows += row(c.L.mobil, p.mobil, tel(p.mobil));
    if (p.telefon) rows += row(c.L.telefon, p.telefon, tel(p.telefon));
    if (p.email) rows += row(c.L.email, p.email, 'mailto:' + p.email);
    if (rows) h += '<tr><td style="padding:10px 0 0;">' + tbl(rows) + '</td></tr>';
    return h;
  }

  function logo(c, padTop) {
    var M = c.M;
    // Alt-Text so gestaltet, dass er bei blockierten Bildern wie die Wortmarke wirkt
    return '<tr><td style="padding:' + padTop + 'px 0 0;">' +
      '<a href="' + esc(withUtm(M.web_url, 'logo')) + '" style="text-decoration:none;">' +
      '<img src="' + esc(D.base_url + '/assets/' + M.logo) + '" width="' + M.logo_breite + '" height="' + M.logo_hoehe + '" alt="' + esc(M.logo_alt) + '" ' +
      'style="display:block;width:' + M.logo_breite + 'px;height:' + M.logo_hoehe + 'px;border:0;outline:none;' +
      'font-family:Arial,Helvetica,sans-serif;font-size:16px;line-height:' + M.logo_hoehe + 'px;font-weight:bold;letter-spacing:3px;color:' + M.farbe + ';"></a></td></tr>';
  }

  function banner(p, c, variant, today) {
    if (!bannerActive(variant, today, p)) return '';
    var bn = D.banner, B = c.L.banner;
    // width/height als Attribut für Outlook; im Style 100 % mit max-width, damit Handys nicht die ganze Mail verkleinern
    return '<tr><td style="padding:16px 0 0;">' +
      '<a href="' + esc(withUtm(c.M.web_url, 'banner')) + '" style="text-decoration:none;">' +
      '<img src="' + esc(D.base_url + '/assets/' + B.bild) + '" width="' + bn.breite + '" height="' + bn.hoehe + '" alt="' + esc(B.alt) + '" ' +
      'style="display:block;width:100%;max-width:' + bn.breite + 'px;height:auto;border:0;outline:none;' +
      'font-family:Arial,Helvetica,sans-serif;font-size:13px;line-height:18px;font-weight:bold;color:#0F4837;"></a></td></tr>';
  }

  function line(kind, c) {
    if (kind === 'holo') {
      return '<tr><td style="padding:18px 0 0;"><img src="' + esc(D.base_url + '/assets/holo-linie.png') + '" width="' + W + '" height="2" alt="" ' +
        'style="display:block;width:100%;max-width:' + W + 'px;height:2px;border:0;"></td></tr>';
    }
    return '<tr><td style="padding:18px 0 0;">' +
      tbl('<tr><td style="border-top:1px solid ' + (c.M.linie || GOLD) + ';font-size:1px;line-height:1px;height:1px;mso-line-height-rule:exactly;">&nbsp;</td></tr>',
          'width:100%;max-width:' + W + 'px;', ' width="' + W + '"') + '</td></tr>';
  }

  /* Pflichtangaben nach § 35a GmbHG – in jeder Variante und Sprache.
     4 Zeilen: Firma · Anschrift · Website / Geschäftsführer / Sitz + Register / Unionsmarke */
  function footer(c) {
    var F = D.firma, L = c.L, M = c.M;
    var small = FONT + 'font-size:11px;line-height:16px;color:' + GREY + ';padding:0;';
    var a = 'color:' + GREY + ';text-decoration:none;';
    var adresse = esc(F.strasse) + ' · ' + esc(F.ort) + (L.land ? ' · ' + esc(L.land) : '');
    // Adresse selbst verlinken, sonst färben iOS und Gmail sie automatisch blau
    var maps = 'https://maps.google.com/?q=' + encodeURIComponent(F.strasse + ', ' + F.ort);
    var first = (M.markenhinweis ? esc(M.markenhinweis) : esc(F.name)) + ' · ' +
      '<a href="' + esc(maps) + '" style="' + a + '">' + adresse + '</a> · ' +
      '<a href="' + esc(withUtm(M.web_url, 'footer')) + '" style="' + a + '">' + esc(M.web) + '</a>';
    return '<tr><td style="' + small + 'padding-top:10px;">' + first + '</td></tr>' +
      '<tr><td style="' + small + '">' + esc(L.geschaeftsfuehrer) + ': ' + esc(F.geschaeftsfuehrer) + '</td></tr>' +
      '<tr><td style="' + small + '">' + esc(L.register) + '</td></tr>' +
      (L.unionsmarke && M.unionsmarke !== false ? '<tr><td style="' + small + '">' + esc(L.unionsmarke) + '</td></tr>' : '');
  }

  /* Nur-Text-Fassung für Mails im Textformat (setSignatureAsync mit Html scheitert dort) */
  function renderText(p, variant) {
    var c = ctx(p), F = D.firma, L = c.L, M = c.M, out = ['', '--', p.name];
    if (p.titel) out.push(p.titel);
    if (p.mobil) out.push(L.mobil + ': ' + p.mobil);
    if (p.telefon) out.push(L.telefon + ': ' + p.telefon);
    if (p.email) out.push(L.email + ': ' + p.email);
    out.push('', (M.markenhinweis || F.name) + ' · ' + F.strasse + ' · ' + F.ort + (L.land ? ' · ' + L.land : '') + ' · ' + M.web);
    out.push(L.geschaeftsfuehrer + ': ' + F.geschaeftsfuehrer, L.register);
    if (L.unionsmarke && M.unionsmarke !== false) out.push(L.unionsmarke);
    return out.join('\n');
  }

  var LAYOUTS = {
    // A · Klassisch: alles untereinander, Linie in Markenfarbe
    A: function (p, c, variant, today) {
      return nameBlock(p, c) + logo(c, 18) + banner(p, c, variant, today) + line('gold', c) + footer(c);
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
      return nameBlock(p, c, VIO) + logo(c, 18) + banner(p, c, variant, today) + line('holo', c) + footer(c);
    }
  };

  /* variant: 'neu' (neue Mail, mit Banner) oder 'antwort' (Antwort/Weiterleitung, ohne Banner) */
  function render(p, variant, today, layout) {
    var fn = LAYOUTS[layout || D.layout] || LAYOUTS.A;
    return '<div style="margin:0;padding:0;"><br></div>' + tbl(fn(p, ctx(p), variant, today), FONT);
  }

  return { render: render, renderText: renderText, person: person, bannerActive: bannerActive, layouts: ['A', 'B', 'C'], data: D };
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

function b53Insert(event, manual) {
  var finished = false, item = null, timedOut = false;
  function done(err) {
    if (finished) return;
    finished = true;
    if (err) b53Notify(item, 'BALLERS53 Signatur: ' + err);
    try { event.completed(); } catch (e) { /* nichts */ }
  }
  // Sicherung: Outlook darf nie hängen bleiben
  if (typeof setTimeout === 'function') {
    setTimeout(function () { if (!finished) { timedOut = true; done('Zeitüberschreitung'); } }, 10000);
  }

  try {
    var mb = Office.context.mailbox;
    item = mb.item;
    var profile = mb.userProfile || {};
    var platform = Office.context.platform;
    var mobile = Office.PlatformType && (platform === Office.PlatformType.Android || platform === Office.PlatformType.iOS);

    var apply = function (fromAddr, fromName, composeType, bodyType, subject) {
      try {
        var variant = (composeType === 'reply' || composeType === 'forward') ? 'antwort' : 'neu';
        // Knopf in einem wieder geöffneten Antwort-Entwurf: Outlook meldet dort „newMail“
        if (manual && variant === 'neu' && /^\s*(AW|RE|WG|FW|FWD|RV|RES|R|TR|VS)\s*:/i.test(subject || '')) variant = 'antwort';
        var addr = fromAddr || profile.emailAddress;
        var name = (addr && addr.toLowerCase() === String(profile.emailAddress || '').toLowerCase())
          ? profile.displayName : (fromName || profile.displayName);
        var person = B53Sig.person(addr, name);
        var isText = bodyType === 'text' || bodyType === Office.CoercionType.Text;
        var sig = isText ? B53Sig.renderText(person, variant) : B53Sig.render(person, variant, new Date());
        var coercion = isText ? Office.CoercionType.Text : Office.CoercionType.Html;
        item.body.setSignatureAsync(sig, { coercionType: coercion }, function (r) {
          if (r && r.status === 'failed') { done('Signatur nicht gesetzt (' + (r.error && r.error.message) + ')'); return; }
          // Kam die Signatur nach der Zeitüberschreitung doch noch an: Hinweis wieder entfernen
          if (timedOut && item.notificationMessages) { try { item.notificationMessages.removeAsync('b53sig', function () {}); } catch (e) { /* nichts */ } }
          // Outlooks eigene Signatur abschalten, sonst stehen zwei untereinander.
          // Nicht auf Android/iOS: dort löscht der Aufruf die auf dem Gerät gespeicherte Signatur.
          if (item.disableClientSignatureAsync && !mobile) {
            item.disableClientSignatureAsync(function () { done(); });
          } else {
            done();
          }
        });
      } catch (e) { done(e && e.message ? e.message : String(e)); }
    };

    // Absender, Art der Mail (+ Format) und ggf. Betreff parallel abfragen
    var pending = manual ? 3 : 2, fromAddr = null, fromName = null, composeType = 'newMail', bodyType = 'html', subject = '';
    var ready = function () { if (--pending === 0) apply(fromAddr, fromName, composeType, bodyType, subject); };

    if (item.from && item.from.getAsync) {
      item.from.getAsync(function (r) {
        var v = r && r.status === 'succeeded' ? r.value : null;
        if (v) { fromAddr = v.emailAddress; fromName = v.displayName; }
        ready();
      });
    } else { ready(); }

    if (item.getComposeTypeAsync) {
      item.getComposeTypeAsync(function (r) {
        if (r && r.status === 'succeeded' && r.value) {
          composeType = r.value.composeType;
          if (r.value.coercionType) bodyType = r.value.coercionType;
        }
        ready();
      });
    } else { ready(); }

    if (manual) {
      if (item.subject && item.subject.getAsync) {
        item.subject.getAsync(function (r) { if (r && r.status === 'succeeded') subject = r.value; ready(); });
      } else { ready(); }
    }
  } catch (e) {
    done(e && e.message ? e.message : String(e));
  }
}

function onNewMessageComposeHandler(event) { b53Insert(event); }
function onMessageFromChangedHandler(event) { b53Insert(event); }
function insertSignature(event) { b53Insert(event, true); }

if (typeof Office !== 'undefined') {
  // Wie in Microsofts Vorlagen: Office.js in der Funktionsdatei fertig initialisieren
  if (Office.onReady) { Office.onReady(function () {}); }
  if (Office.actions && Office.actions.associate) {
    Office.actions.associate('onNewMessageComposeHandler', onNewMessageComposeHandler);
    Office.actions.associate('onMessageFromChangedHandler', onMessageFromChangedHandler);
    Office.actions.associate('insertSignature', insertSignature);
  }
}
