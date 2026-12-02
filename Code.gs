/**
 * Hogwatch prototype email receipt endpoint.
 * Deploy this as an Apps Script web app, execute as the owner, and authorize
 * Gmail access. This sends a receipt only; it does not receive or store the
 * landowner's full report and does not notify a task force.
 */
function doPost(e) {
  let nonce = "";
  let result = { ok: false, message: "We could not send the confirmation email." };
  try {
    const raw = (e && e.parameter && e.parameter.payload) || "{}";
    const payload = JSON.parse(raw);
    nonce = clean_(payload.nonce, 100);
    if (payload.website) return response_({ ok: true, message: "" }, nonce);

    const email = clean_(payload.email, 160);
    const county = clean_(payload.county, 60);
    const reportType = clean_(payload.reportType, 70);
    const reference = clean_(payload.reference, 32);
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw new Error("Invalid email address.");
    if (!county || !reportType || !/^HW-[A-Z0-9-]{8,32}$/.test(reference)) throw new Error("Invalid receipt information.");

    // Basic abuse controls for a classroom prototype endpoint.
    const cache = CacheService.getScriptCache();
    const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, email.toLowerCase());
    const recipientKey = "recipient_" + Utilities.base64EncodeWebSafe(digest).slice(0, 32);
    if (cache.get(recipientKey)) throw new Error("Please wait before requesting another confirmation.");
    const lock = LockService.getScriptLock();
    lock.waitLock(5000);
    try {
      const props = PropertiesService.getScriptProperties();
      const lastSent = Number(props.getProperty("lastSent") || 0);
      if (Date.now() - lastSent < 10000) throw new Error("Please wait a moment and try again.");
      props.setProperty("lastSent", String(Date.now()));
    } finally {
      lock.releaseLock();
    }
    if (MailApp.getRemainingDailyQuota() < 1) throw new Error("Email quota is unavailable.");

    const body = [
      "Your Hogwatch prototype form submission has a confirmation receipt.",
      "",
      "Reference: " + reference,
      "Request type: " + reportType,
      "County: " + county,
      "",
      "This is a class prototype. The project team and any government agency did not receive your report, and this email does not mean a response has been approved or scheduled.",
      "For privacy, this receipt does not include your property address, phone number, photos, or access instructions."
    ].join("\n");
    MailApp.sendEmail({
      to: email,
      subject: "Hogwatch prototype submission receipt " + reference,
      body: body,
      name: "Hogwatch Prototype"
    });
    cache.put(recipientKey, "1", 600);
    result = { ok: true, message: "A confirmation email was sent. Check your inbox and spam folder." };
  } catch (err) {
    console.error(err);
    result = {
      ok: false,
      message: /Please wait|quota/i.test(String(err)) ? String(err).slice(0, 140) : "We could not send the confirmation email. Try again later."
    };
  }
  return response_(result, nonce);
}

function response_(result, nonce) {
  // The random nonce and the iframe source are checked by the Hogwatch page.
  const message = JSON.stringify({ type: "hogwatch-email-result", nonce: nonce, ...result })
    .replace(/</g, "\\u003c");
  const html = "<!doctype html><meta charset=\"utf-8\"><script>window.parent.postMessage(" + message + ", '*');<\/script>";
  return HtmlService.createHtmlOutput(html)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function clean_(value, maxLength) {
  return String(value || "").replace(/[\u0000-\u001f\u007f]/g, " ").trim().slice(0, maxLength);
}
