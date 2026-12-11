/* PSC Auto Signature
 * Runs when a new message, reply or forward is opened for compose.
 * Looks up the signed-in user's display name and inserts their signature,
 * even when the From address is the shared mailbox (office@pagespecialty.com).
 */

// Keys must match each person's display name in Microsoft 365 exactly (case-insensitive).
const PEOPLE = {
  "jill page":     { name: "Jill Page",     title: "Owner",           phone: "303-770-2842" },
  "michael page":  { name: "Michael Page",  title: "Owner",           phone: "303-770-2842" },
  "bryan garvin":   { name: "Bryan Garvin",   title: "Project Manager", phone: "303-770-2842" },
  "tom morris":    { name: "Tom Morris",    title: "Vice President",  phone: "303-770-2842", cell: "303-475-3056", email: "tom.morris@pagespecialty.com" },
  "scott dolezal": { name: "Scott Dolezal", title: "Project Manager", phone: "303-770-2842" },
  "john bredehoeft":      { name: "John Bredehoeft", title: "Senior Technician", phone: "303-770-2842" },
  "john f. bredehoeft":   { name: "John Bredehoeft", title: "Senior Technician", phone: "303-770-2842" },
  "john f bredehoeft":    { name: "John Bredehoeft", title: "Senior Technician", phone: "303-770-2842" }
};

// Used if the signed-in user isn't in the list above.
const FALLBACK = { name: "Page Specialty Company", title: "", phone: "303-770-2842" };

const COMPANY = "Page Specialty Company";
const SHARED_EMAIL = "office@pagespecialty.com";
const WEBSITE = "www.pagespecialty.com";
const ADDRESS = "7073 Winter Ridge PL, Castle Rock, CO 80108";

function buildSignature(p) {
  const titleLine = p.title ? `<div style="color:#555;">${p.title}</div>` : "";
  // Optional per-person extras: cell number, and a personal email shown instead of the shared one.
  const cellLine = p.cell ? `<div>Cell: ${p.cell}</div>` : "";
  const emailAddr = p.email || SHARED_EMAIL;
  return `
<div style="font-family:Calibri,Arial,sans-serif;font-size:13pt;color:#222;">
  <div style="font-weight:bold;">${p.name}</div>
  ${titleLine}
  <div>${COMPANY} &nbsp;|&nbsp; ${p.phone}</div>
  ${cellLine}
  <div>${ADDRESS}</div>
  <div><a href="mailto:${emailAddr}">${emailAddr}</a></div>
  <div><a href="https://${WEBSITE}">${WEBSITE}</a></div>
</div>`;
}

// Temporary debugging: shows a bar at the top of the message window. Set to false when done.
const DEBUG = false;

function debugNote(msg) {
  if (!DEBUG) return;
  try {
    Office.context.mailbox.item.notificationMessages.addAsync(
      "pscsig",
      { type: "errorMessage", message: msg },
      function () {}
    );
  } catch (e) {}
}

function applySignature(event) {
  console.log("PSC handler started");
  debugNote("PSC handler started");
  try {
    const displayName = (Office.context.mailbox.userProfile.displayName || "").trim();
    const person = PEOPLE[displayName.toLowerCase()];
    const chosen = person || FALLBACK;
    Office.context.mailbox.item.body.setSignatureAsync(
      buildSignature(chosen),
      { coercionType: Office.CoercionType.Html },
      function (result) {
        if (result.status === Office.AsyncResultStatus.Succeeded) {
          debugNote("PSC signature OK for '" + displayName + "' (" + (person ? "matched" : "fallback") + ")");
        } else {
          debugNote("PSC signature FAILED: " + (result.error ? result.error.message : "unknown"));
        }
        event.completed();
      }
    );
  } catch (e) {
    debugNote("PSC signature ERROR: " + e.message);
    event.completed();
  }
}

// Also expose the handlers globally (some Outlook clients look them up by name).
globalThis.onNewMessageCompose = applySignature;
globalThis.insertSignature = applySignature;

function registerHandlers() {
  Office.actions.associate("onNewMessageCompose", applySignature);
  Office.actions.associate("insertSignature", applySignature);
  console.log("PSC handlers registered");
}

console.log("PSC commands.js loaded");

// Outlook only wires up event dispatch once the page calls Office.onReady().
Office.onReady(function (info) {
  console.log("PSC Office ready: " + (info && info.host));
});

try {
  registerHandlers();
} catch (e) {
  console.log("PSC register failed, retrying after Office.onReady: " + e.message);
  Office.onReady(function () { registerHandlers(); });
}
