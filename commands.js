/*
 * Tagra Mail Tracker - send handler (runs on every Send, no UI)
 *
 * On Send it:
 *   1. checks the email is from ohad@tagra.com and HTML (plain-text emails can't carry a pixel)
 *   2. removes tracking pixels from earlier emails quoted in a reply/forward
 *   3. appends one invisible 1x1 image with a unique tracking id
 *   4. tags the email with an X-Tagra-Track-Id header
 *   5. registers the email (recipients, subject, time) with tagracrm.com
 * If anything fails, the email is still sent (SendMode="PromptUser" + allowEvent:true).
 *
 * No imports: classic Outlook on Windows runs this file in a JavaScript-only runtime.
 */

var TAGRA_TRACKER_CONFIG = {
  // Base44 backend functions of tagracrm.com - set after the functions are created (see SETUP.md)
  REGISTER_URL: "https://tagracrm.base44.app/functions/registerEmail",
  PIXEL_URL: "https://tagracrm.base44.app/functions/trackOpen",
  // Shared key checked by registerEmail. Not a strong secret (this file is public); the
  // function also only accepts sender ohad@tagra.com.
  TRACKER_KEY: "jAgKnR0x9A_PGiR5fdWFwsN6NpzdPJSB",
  TRACKED_SENDERS: ["ohad@tagra.com"],
  REGISTER_TIMEOUT_MS: 3000
};

function tagraUuid() {
  try {
    if (typeof crypto !== "undefined" && crypto.randomUUID) return crypto.randomUUID();
  } catch (e) { /* fall through */ }
  return "xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx".replace(/[xy]/g, function (c) {
    var r = (Math.random() * 16) | 0;
    return (c === "x" ? r : (r & 0x3) | 0x8).toString(16);
  });
}

function tagraEscapeRegex(s) {
  return s.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

// Promise wrappers around Office's callback API
function tagraAsync(fn) {
  return new Promise(function (resolve, reject) {
    fn(function (result) {
      if (result.status === Office.AsyncResultStatus.Succeeded) resolve(result.value);
      else reject(result.error || new Error("Office call failed"));
    });
  });
}

function tagraGetRecipients(field) {
  if (!field || !field.getAsync) return Promise.resolve([]);
  return tagraAsync(function (cb) { field.getAsync(cb); })
    .then(function (list) {
      return (list || []).map(function (r) {
        return { email: (r.emailAddress || "").toLowerCase(), name: r.displayName || "" };
      });
    })
    .catch(function () { return []; });
}

function tagraGetSender(item) {
  // item.from works for shared/delegate sends; fall back to the signed-in user
  var fallback = (Office.context.mailbox.userProfile.emailAddress || "").toLowerCase();
  if (!item.from || !item.from.getAsync) return Promise.resolve(fallback);
  return tagraAsync(function (cb) { item.from.getAsync(cb); })
    .then(function (f) { return ((f && f.emailAddress) || fallback).toLowerCase(); })
    .catch(function () { return fallback; });
}

function tagraSkipRequested(item) {
  if (!item.sessionData || !item.sessionData.getAsync) return Promise.resolve(false);
  return tagraAsync(function (cb) { item.sessionData.getAsync("tagraNoTrack", cb); })
    .then(function (v) { return v === "1"; })
    .catch(function () { return false; });
}

// Pure function: strip old Tagra pixels, append a new one. Exported for tests.
function tagraInjectPixel(html, pixelBaseUrl, trackingId) {
  var pixelPath = pixelBaseUrl.replace(/^https?:\/\//, "");
  var oldPixel = new RegExp("<img[^>]*" + tagraEscapeRegex(pixelPath) + "[^>]*>", "gi");
  var cleaned = html.replace(oldPixel, "");
  var src = pixelBaseUrl + "?t=" + encodeURIComponent(trackingId);
  var pixel = '<img src="' + src + '" width="1" height="1" alt="" border="0" ' +
    'style="display:block;width:1px;height:1px;border:0;margin:0;padding:0;opacity:0;" />';
  if (/<\/body>/i.test(cleaned)) return cleaned.replace(/<\/body>/i, pixel + "</body>");
  return cleaned + pixel;
}

function tagraRegister(payload) {
  var controller = typeof AbortController !== "undefined" ? new AbortController() : null;
  var timer = setTimeout(function () { if (controller) controller.abort(); }, TAGRA_TRACKER_CONFIG.REGISTER_TIMEOUT_MS);
  return fetch(TAGRA_TRACKER_CONFIG.REGISTER_URL, {
    method: "POST",
    headers: { "Content-Type": "application/json", "X-Tagra-Key": TAGRA_TRACKER_CONFIG.TRACKER_KEY },
    body: JSON.stringify(payload),
    keepalive: true,
    signal: controller ? controller.signal : undefined
  }).then(function () { clearTimeout(timer); })
    .catch(function () { clearTimeout(timer); /* never block sending */ });
}

function onMessageSendHandler(event) {
  var item = Office.context.mailbox.item;
  var done = false;
  function finish() {
    if (done) return;
    done = true;
    event.completed({ allowEvent: true });
  }
  // Hard stop well before Outlook's own timeout so sending is never delayed much
  var safety = setTimeout(finish, 8000);

  Promise.all([tagraGetSender(item), tagraSkipRequested(item)])
    .then(function (r) {
      var sender = r[0], skip = r[1];
      if (skip || TAGRA_TRACKER_CONFIG.TRACKED_SENDERS.indexOf(sender) === -1) return null;
      return tagraAsync(function (cb) { item.body.getTypeAsync(cb); }).then(function (bodyType) {
        if (bodyType !== Office.CoercionType.Html) return null; // plain text: can't track opens
        var trackingId = tagraUuid();
        return tagraAsync(function (cb) { item.body.getAsync(Office.CoercionType.Html, cb); })
          .then(function (html) {
            var newHtml = tagraInjectPixel(html, TAGRA_TRACKER_CONFIG.PIXEL_URL, trackingId);
            return tagraAsync(function (cb) {
              item.body.setAsync(newHtml, { coercionType: Office.CoercionType.Html }, cb);
            });
          })
          .then(function () {
            if (!item.internetHeaders || !item.internetHeaders.setAsync) return null;
            return tagraAsync(function (cb) {
              item.internetHeaders.setAsync({ "X-Tagra-Track-Id": trackingId }, cb);
            }).catch(function () { return null; });
          })
          .then(function () {
            var subjectP = tagraAsync(function (cb) { item.subject.getAsync(cb); }).catch(function () { return ""; });
            var convId = item.conversationId || null;
            return Promise.all([
              subjectP,
              tagraGetRecipients(item.to),
              tagraGetRecipients(item.cc),
              tagraGetRecipients(item.bcc)
            ]).then(function (v) {
              return tagraRegister({
                tracking_id: trackingId,
                sender: sender,
                subject: v[0] || "",
                to: v[1], cc: v[2], bcc: v[3],
                sent_at: new Date().toISOString(),
                conversation_id: convId,
                client: (Office.context.diagnostics && Office.context.diagnostics.platform) || "unknown"
              });
            });
          });
      });
    })
    .catch(function () { /* swallow: tracking must never stop an email */ })
    .then(function () { clearTimeout(safety); finish(); });
}

if (typeof Office !== "undefined" && Office.actions) {
  Office.actions.associate("onMessageSendHandler", onMessageSendHandler);
}

if (typeof module !== "undefined") {
  module.exports = { tagraInjectPixel: tagraInjectPixel, onMessageSendHandler: onMessageSendHandler, TAGRA_TRACKER_CONFIG: TAGRA_TRACKER_CONFIG };
}
