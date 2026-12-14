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
  /<div[^>]*\bid\s*=\s*["']?appendonsend\b/i,
  /<div[^>]*\bid\s*=\s*["']?mail-editor-reference-message-container\b/i,
  /<div[^>]*\bid\s*=\s*["']?divRplyFwdMsg\b/i,
  /<div[^>]*\bid\s*=\s*["']?(x_)?Signature\b/i,
  // Klassisches Outlook (Word-Editor): Trennlinie über "Von:/From:"
  /<div[^>]*border-top\s*:\s*solid\s+#(E1E1E1|B5C4DF)/i,
  /<a\s+name\s*=\s*["']?_MailAutoSig/i,
  /<a\s+name\s*=\s*["']?_MailOriginal/i,
  // Outlook für Mac
  /<div[^>]*\bid\s*=\s*["']?OLK_SRC_BODY_SECTION/i,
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
    reason: cut === -1 ? "ganze Mail (kein Verlauf)" : "nur neuer Text oberhalb von Verlauf/Signatur",
  };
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
      item.body.setAsync(result.html, { coercionType: Office.CoercionType.Html }, function (setResult) {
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
  // VORLAEUFIG DEAKTIVIERT (14.12.2026): Outlook veraendert beim Zurueckschreiben die Signaturfarben.
  finish();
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
  module.exports = { photargoFormatHtml: photargoFormatHtml, findProtectedStart: findProtectedStart };
}
