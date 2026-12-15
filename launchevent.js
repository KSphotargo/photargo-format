/*
 * Photargo-Format – Outlook-Add-in
 * Setzt den NEUEN Text einer Mail auf den Photargo-Standard
 * (Aptos 11 pt, #3D3C3F). Zitierter Verlauf, Signatur und alles,
 * was bereits eine eigene Schrift hat, bleiben unverändert.
 *
 * Läuft in drei Umgebungen:
 *  - neues Outlook / Outlook im Web (Browser-Laufzeit über commands.html)
 *  - klassisches Outlook für Windows (reine JS-Laufzeit, kein DOM!)
 *  - Node.js (nur für die Tests)
 * Deshalb arbeitet die Logik ausschließlich mit Zeichenketten.
 */

// Automatik beim Senden: erst nach erfolgreichem Verlaufstest einschalten.
var ENABLE_ON_SEND = false;

var PHOTARGO = {
  fontFamily: "Aptos, Calibri, Arial, Helvetica, sans-serif",
  fontSize: "11pt",
  color: "#3D3C3F",
};

/* ------------------------------------------------------------------ */
/* 1. Wo beginnt der Teil, der NICHT angefasst werden darf?            */
/* ------------------------------------------------------------------ */

// Muster, die den Beginn von Signatur oder zitiertem Verlauf markieren.
// Es zählt immer der früheste Treffer.
var PROTECTED_START_PATTERNS = [
  // Neues Outlook / Outlook im Web
  /<div[^>]*\bid\s*=\s*["']?(x_)*appendonsend\b/i,
  /<div[^>]*\bid\s*=\s*["']?(x_)*mail-editor-reference-message-container\b/i,
  /<div[^>]*\bid\s*=\s*["']?(x_)*divRplyFwdMsg\b/i,
  /<div[^>]*\bid\s*=\s*["']?(x_)*Signature\b/i,
  // Klassisches Outlook (Word-Editor): Trennlinie über "Von:/From:"
  /<div[^>]*border-top\s*:\s*solid\s+#(E1E1E1|B5C4DF)/i,
  /<a\s+name\s*=\s*["']?_MailAutoSig/i,
  /<a\s+name\s*=\s*["']?_MailOriginal/i,
  // Outlook für Mac
  /<div[^>]*\bid\s*=\s*["']?(x_)*OLK_SRC_BODY_SECTION/i,
  // Gmail, Apple Mail, Thunderbird u. a.
  /<div[^>]*class\s*=\s*["']?[^"'>]*\bgmail_quote\b/i,
  /<div[^>]*class\s*=\s*["']?[^"'>]*\bmoz-cite-prefix\b/i,
  /<blockquote\b/i,
];

// Kopfzeilen eines zitierten Verlaufs, falls keines der Muster greift.
var REPLY_HEADER_PATTERN =
  /(Von|From)\s*:[\s\S]{0,400}?(Gesendet|Sent|Datum|Date)\s*:/i;

function findProtectedStart(content) {
  var earliest = -1;
  for (var i = 0; i < PROTECTED_START_PATTERNS.length; i++) {
    var m = PROTECTED_START_PATTERNS[i].exec(content);
    if (m && (earliest === -1 || m.index < earliest)) earliest = m.index;
  }
  if (earliest === -1) return -1;

  // Steht direkt vor der Markierung eine Trennlinie <hr>, gehört sie dazu.
  var before = content.substring(Math.max(0, earliest - 300), earliest);
  var hrMatch = /<hr\b[^>]*>\s*(<\/?(div|p|span)\b[^>]*>\s*)*$/i.exec(before);
  if (hrMatch) earliest = earliest - before.length + hrMatch.index;
  return earliest;
}

/* ------------------------------------------------------------------ */
/* 2. Neuen Text formatieren                                            */
/* ------------------------------------------------------------------ */

var BLOCK_TAGS = /<(p|div|li|ul|ol|td|th|span|font|h[1-6])(\s[^>]*)?>/gi;

function hasProp(style, prop) {
  return new RegExp("(^|;)\\s*" + prop + "\\s*:", "i").test(style);
}

function addMissingStyles(tag, attrs) {
  attrs = attrs || "";
  var isHeading = /^h[1-6]$/i.test(tag);
  var styleMatch = /\sstyle\s*=\s*("([^"]*)"|'([^']*)')/i.exec(attrs);
  var style = styleMatch ? (styleMatch[2] !== undefined ? styleMatch[2] : styleMatch[3]) : "";

  // <font face="..."> zählt als eigene Schrift
  var hasFace = /\sface\s*=/i.test(attrs);
  var hasColorAttr = /\scolor\s*=/i.test(attrs);
  var hasSizeAttr = /\ssize\s*=/i.test(attrs);

  var additions = [];
  if (!hasProp(style, "font-family") && !hasFace)
    additions.push("font-family:" + PHOTARGO.fontFamily);
  if (!isHeading && !hasProp(style, "font-size") && !hasSizeAttr)
    additions.push("font-size:" + PHOTARGO.fontSize);
  if (!hasProp(style, "color") && !hasColorAttr)
    additions.push("color:" + PHOTARGO.color);

  if (additions.length === 0) return "<" + tag + attrs + ">";

  if (styleMatch) {
    var trimmed = style.replace(/\s*;?\s*$/, "");
    var newStyle = (trimmed ? trimmed + ";" : "") + additions.join(";");
    var newAttrs = attrs.replace(styleMatch[0], ' style="' + newStyle.replace(/"/g, "'") + '"');
    return "<" + tag + newAttrs + ">";
  }
  return "<" + tag + attrs + ' style="' + additions.join(";").replace(/"/g, "'") + '">';
}

var VOID_TAGS = /^(br|hr|img|meta|link|input|col|wbr|area|base|source)$/i;

/**
 * Findet Elemente, die im neuen Teil geöffnet, aber dort nicht geschlossen
 * werden. Solche Container umschließen auch Verlauf/Signatur und dürfen
 * NICHT formatiert werden, sonst würde der Verlauf die Schrift erben.
 */
function findOpenContainers(part) {
  var stack = [];
  var re = /<(\/?)([a-zA-Z][a-zA-Z0-9:]*)\b[^>]*?(\/?)>/g;
  var m;
  while ((m = re.exec(part)) !== null) {
    var closing = m[1] === "/";
    var name = m[2].toLowerCase();
    var selfClosing = m[3] === "/";
    if (VOID_TAGS.test(name) || selfClosing) continue;
    if (!closing) {
      stack.push({ name: name, index: m.index });
    } else {
      for (var i = stack.length - 1; i >= 0; i--) {
        if (stack[i].name === name) { stack.splice(i); break; }
      }
    }
  }
  var open = {};
  for (var j = 0; j < stack.length; j++) open[stack[j].index] = true;
  return { openAt: open, balanced: stack.length === 0 };
}

function formatNewPart(part) {
  var containers = findOpenContainers(part);
  var styled = part.replace(BLOCK_TAGS, function (full, tag, attrs, offset) {
    if (containers.openAt[offset]) return full; // umschließt geschützten Teil
    return addMissingStyles(tag, attrs);
  });
  // Äußerer Rahmen für Text, der direkt im <body> steht (ohne <p>/<div>).
  // Nur wenn der neue Teil in sich geschlossen ist – sonst würde der Rahmen
  // den Verlauf mit einschließen.
  if (!containers.balanced) return styled;
  return (
    '<div style="font-family:' + PHOTARGO.fontFamily +
    ";font-size:" + PHOTARGO.fontSize +
    ";color:" + PHOTARGO.color + '">' + styled + "</div>"
  );
}

/* ------------------------------------------------------------------ */
/* 3. Gesamte Mail verarbeiten                                          */
/* ------------------------------------------------------------------ */

/**
 * Gibt { html, changed, reason } zurück.
 * Alles ab dem geschützten Teil bleibt Zeichen für Zeichen gleich.
 */
function photargoFormatHtml(html) {
  if (!html || typeof html !== "string") return { html: html, changed: false, reason: "leer" };

  // Nur den Inhalt von <body> bearbeiten
  var bodyOpen = /<body\b[^>]*>/i.exec(html);
  var start = bodyOpen ? bodyOpen.index + bodyOpen[0].length : 0;
  var bodyCloseIdx = html.search(/<\/body\s*>/i);
  var end = bodyCloseIdx >= 0 ? bodyCloseIdx : html.length;

  var prefix = html.substring(0, start);
  var content = html.substring(start, end);
  var suffix = html.substring(end);

  var cut = findProtectedStart(content);

  if (cut === -1 && REPLY_HEADER_PATTERN.test(content)) {
    // Sieht nach Verlauf aus, aber wir finden die Grenze nicht sicher:
    // lieber gar nichts ändern.
    return { html: html, changed: false, reason: "Verlauf erkannt, Grenze unklar – nichts geändert" };
  }

  var newPart = cut === -1 ? content : content.substring(0, cut);
  var protectedPart = cut === -1 ? "" : content.substring(cut);

  if (!/\S/.test(newPart.replace(/<[^>]*>/g, "").replace(/&nbsp;/g, ""))) {
    return { html: html, changed: false, reason: "kein neuer Text" };
  }

  // Schon einmal formatiert? Dann keinen zweiten Rahmen, nur Lücken füllen.
  var alreadyWrapped = /^\s*<div[^>]*font-family\s*:\s*Aptos[^>]*>/i.test(newPart);
  var formatted;
  if (alreadyWrapped) {
    var oc = findOpenContainers(newPart).openAt;
    formatted = newPart.replace(BLOCK_TAGS, function (f, t, a, off) {
      return oc[off] ? f : addMissingStyles(t, a);
    });
  } else {
    formatted = formatNewPart(newPart);
  }

  if (formatted === newPart) {
    return { html: html, changed: false, reason: "bereits formatiert" };
  }

  return {
    html: prefix + formatted + protectedPart + suffix,
    changed: true,
    protectedStart: cut === -1 ? -1 : prefix.length + formatted.length,
    reason: cut === -1 ? "ganze Mail (kein Verlauf)" : "nur neuer Text oberhalb von Verlauf/Signatur",
  };
}

/* ------------------------------------------------------------------ */
/* 3b. Signatur und Verlauf gegen Outlooks "Normalisierung" schützen    */
/* ------------------------------------------------------------------ */
/*
 * Schreibt ein Add-in den Mailtext zurück, gibt das neue Outlook jedem
 * Absatz ohne eigene Farbe/Schrift/Größe die Standardformatierung –
 * geerbte Farben (z. B. graue Signaturzeilen) gehen dadurch verloren.
 * Deshalb wird hier für jedes Element im geschützten Teil die aktuell
 * SICHTBARE Formatierung berechnet und fest eingetragen. Optisch ändert
 * sich dadurch nichts, Outlook findet aber nichts mehr zum Überschreiben.
 * Benötigt einen Browser (neues Outlook / Web). Ohne Browser: unverändert.
 */
var STAMP_TAGS = { DIV: 1, P: 1, LI: 1, SPAN: 1, FONT: 1, H1: 1, H2: 1, H3: 1, H4: 1, H5: 1, H6: 1, BLOCKQUOTE: 1, PRE: 1 };
var SENTINEL = { family: "ptg-sentinel-font", sizePx: "17.13px", color: "rgb(1, 2, 3)" };
var CUT_MARKER_ID = "ptg-cut-marker-7f3a";

function pxToPt(px) {
  var n = parseFloat(px);
  if (isNaN(n)) return null;
  return (Math.round(n * 0.75 * 2) / 2) + "pt";
}

function stabilizeProtected(html, protectedStart) {
  if (typeof document === "undefined" || protectedStart < 0) return html;
  var frame = null;
  try {
    var marked = html.substring(0, protectedStart) + '<span id="' + CUT_MARKER_ID + '"></span>' + html.substring(protectedStart);
    // Keine Bilder/Skripte laden, Grundwerte als "Erkennungszeichen" setzen
    var guard =
      '<meta id="ptg-csp" http-equiv="Content-Security-Policy" content="default-src \'none\'; style-src \'unsafe-inline\'">' +
      '<style id="ptg-sentinel">html{font-family:"' + SENTINEL.family + '";font-size:' + SENTINEL.sizePx + ';color:' + SENTINEL.color + '}</style>';
    if (/<head\b[^>]*>/i.test(marked)) marked = marked.replace(/<head\b[^>]*>/i, function (m) { return m + guard; });
    else marked = guard + marked;

    frame = document.createElement("iframe");
    frame.setAttribute("sandbox", "allow-same-origin");
    frame.style.cssText = "position:absolute;left:-10000px;top:0;width:900px;height:700px;visibility:hidden;";
    document.body.appendChild(frame);
    var doc = frame.contentDocument;
    doc.open(); doc.write(marked); doc.close();

    var marker = doc.getElementById(CUT_MARKER_ID);
    if (!marker) { frame.remove(); return html; }
    var win = frame.contentWindow;
    var all = doc.body ? doc.body.getElementsByTagName("*") : [];
    var targets = [];
    for (var i = 0; i < all.length; i++) {
      var el = all[i];
      if (!STAMP_TAGS[el.tagName]) continue;
      // nur Elemente NACH der Markierung, keine umschließenden Container
      if (!(marker.compareDocumentPosition(el) & 4)) continue; // 4 = FOLLOWING
      if (el.contains(marker)) continue;
      targets.push(el);
    }
    // erst alle Werte berechnen, dann schreiben (sonst beeinflussen sich die Elemente)
    var computed = targets.map(function (el) {
      var cs = win.getComputedStyle(el);
      return { family: cs.fontFamily, size: cs.fontSize, color: cs.color };
    });
    for (var j = 0; j < targets.length; j++) {
      var t = targets[j], c = computed[j];
      // Ohne jede Formatierung ("Erkennungszeichen" geerbt): als "inherit" markieren,
      // damit Outlook keine Standardschrift aufdrückt und der Empfänger weiter
      // seine eigene Ersatzschrift sieht.
      if (!t.style.fontFamily && c.family) t.style.fontFamily = c.family.indexOf(SENTINEL.family) === -1 ? c.family : "inherit";
      if (!t.style.fontSize && c.size) {
        if (c.size === SENTINEL.sizePx) t.style.fontSize = "inherit";
        else { var pt = pxToPt(c.size); if (pt) t.style.fontSize = pt; }
      }
      if (!t.style.color && c.color) t.style.color = c.color !== SENTINEL.color ? c.color : "inherit";
    }
    marker.parentNode.removeChild(marker);
    var g1 = doc.getElementById("ptg-csp"); if (g1) g1.parentNode.removeChild(g1);
    var g2 = doc.getElementById("ptg-sentinel"); if (g2) g2.parentNode.removeChild(g2);
    var out = doc.documentElement.outerHTML;
    frame.remove();
    return out;
  } catch (e) {
    if (frame) try { frame.remove(); } catch (e2) {}
    return null; // Fehler: lieber gar nicht zurückschreiben
  }
}

/* ------------------------------------------------------------------ */
/* 4. Anbindung an Outlook                                              */
/* ------------------------------------------------------------------ */

function applyToCurrentItem(done) {
  var item = Office.context.mailbox.item;
  item.body.getTypeAsync(function (typeResult) {
    if (typeResult.status !== Office.AsyncResultStatus.Succeeded ||
        typeResult.value !== Office.CoercionType.Html) {
      done(false, "Nur-Text-Mail – nichts geändert");
      return;
    }
    item.body.getAsync(Office.CoercionType.Html, function (getResult) {
      if (getResult.status !== Office.AsyncResultStatus.Succeeded) {
        done(false, "Text konnte nicht gelesen werden");
        return;
      }
      var result = photargoFormatHtml(getResult.value);
      if (!result.changed) {
        done(false, result.reason);
        return;
      }
      var newHtml = result.html;
      if (result.protectedStart >= 0) {
        newHtml = stabilizeProtected(result.html, result.protectedStart);
        if (newHtml === null) {
          done(false, "Schutz von Signatur/Verlauf fehlgeschlagen – nichts geändert");
          return;
        }
      }
      item.body.setAsync(newHtml, { coercionType: Office.CoercionType.Html }, function (setResult) {
        if (setResult.status !== Office.AsyncResultStatus.Succeeded) {
          done(false, "Text konnte nicht gesetzt werden");
          return;
        }
        done(true, result.reason);
      });
    });
  });
}

// Automatisch beim Senden
function onMessageSendHandler(event) {
  // Senden immer erlauben – das Add-in soll nie eine Mail blockieren.
  var finished = false;
  function finish() { if (!finished) { finished = true; event.completed({ allowEvent: true }); } }
  setTimeout(finish, 8000); // Absicherung: nie länger als 8 Sekunden warten
  if (!ENABLE_ON_SEND) { finish(); return; }
  try {
    applyToCurrentItem(finish);
  } catch (e) {
    finish();
  }
}

// Button "Photargo-Format" (zum Testen oder als Plan B)
function formatNow(event) {
  var finished = false;
  function finish() { if (!finished) { finished = true; event.completed(); } }
  setTimeout(finish, 10000); // Absicherung gegen Hängen
  try {
    applyToCurrentItem(function (changed, reason) {
      var item = Office.context.mailbox.item;
      var msg = changed ? "Photargo-Format angewendet (" + reason + ")" : "Photargo-Format: " + reason;
      item.notificationMessages.replaceAsync("photargoFormat", {
        type: Office.MailboxEnums.ItemNotificationMessageType.InformationalMessage,
        message: msg.substring(0, 150),
        icon: "Icon.16x16",
        persistent: false,
      }, finish);
    });
  } catch (e) {
    finish();
  }
}

if (typeof Office !== "undefined") {
  // Neues Outlook / Web: ohne onReady startet das Add-in nicht.
  if (Office.onReady) Office.onReady(function () {});
  if (Office.actions) {
    Office.actions.associate("onMessageSendHandler", onMessageSendHandler);
    Office.actions.associate("formatNow", formatNow);
  }
}

if (typeof module !== "undefined" && module.exports) {
  module.exports = { photargoFormatHtml: photargoFormatHtml, findProtectedStart: findProtectedStart, stabilizeProtected: stabilizeProtected };
}
