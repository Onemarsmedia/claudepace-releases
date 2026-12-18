// Google Apps Script web app that receives the sign-up forms from onemarsmedia.com/claudepace and /ai-os
// and appends a row to the "ClaudePace — download sign-ups" sheet (hello@marekmars.com's Drive).
// For /ai-os (source "ai-os-guide") it also emails the PDF to the subscriber and a notice to the owner.
// Deployed as: Web app, execute as me, access: anyone. Copy kept here for reference — edit in Apps Script.
const SHEET_ID = '14gRuqQxV9_ol5b7oQF1DZelS76_W_Igrzc5DeQjF8Gs';
const AIOS_PDF = 'https://onemarsmedia.com/wp-content/uploads/2026/12/AI_Operating_System_OneMarsMedia.pdf';
const REPLY_TO = 'hello@onemarsmedia.com';

function doPost(e) {
  const p = (e && e.parameter) || {};
  if (p.website) return reply({ ok: true });  // honeypot: bots fill the hidden field
  const email = String(p.email || '').trim().slice(0, 200);
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email) || !p.first || !p.last || p.terms !== 'yes') {
    return reply({ ok: false });
  }
  const source = clean(p.source || 'website');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  let repeat = false;
  try {
    const sheet = SpreadsheetApp.openById(SHEET_ID).getSheets()[0];
    // ponytail: full-column scan per sign-up, fine for thousands of rows
    repeat = sheet.getDataRange().getValues().some(r => String(r[3]).toLowerCase() === email.toLowerCase() && r[6] === source);
    sheet.appendRow([
      new Date(), clean(p.first), clean(p.last), clean(email), 'yes', p.news === 'yes' ? 'yes' : 'no', source,
    ]);
  } finally {
    lock.releaseLock();
  }
  // One guide email per address: the endpoint is public, so it must not become a way to mail anyone repeatedly.
  if (source === 'ai-os-guide' && !repeat) {
    try { sendGuide(clean(p.first), email); } catch (err) { console.error(err); }
    try { notifyOwner(p, email); } catch (err) { console.error(err); }
  }
  return reply({ ok: true });
}

function sendGuide(first, email) {
  const pdf = UrlFetchApp.fetch(AIOS_PDF).getBlob().setName('AI_Operating_System_OneMarsMedia.pdf');
  const name = esc(first);
  MailApp.sendEmail({
    to: email,
    name: 'Marek Mars · One Mars Media',
    replyTo: REPLY_TO,
    subject: 'Your free guide: The AI Operating System',
    attachments: [pdf],
    htmlBody:
      `<div style="font-family:-apple-system,Helvetica,Arial,sans-serif;font-size:16px;line-height:1.6;color:#1a1410;max-width:560px">` +
      `<p>Hi ${name},</p>` +
      `<p>Thanks for signing up! Your guide <b>The AI Operating System</b> is attached to this email as a PDF.</p>` +
      `<p>Inside: how I run my whole business from one screen, the 5 steps to build your own, and copy-paste prompts to start today.</p>` +
      `<p>If you'd like an AI OS, a lead engine or AI content set up for your business, just reply to this email or <a href="https://onemarsmedia.com/contact/">book a free 20-minute call</a>.</p>` +
      `<p>Marek Mars<br>One Mars Media · <a href="https://onemarsmedia.com/">onemarsmedia.com</a></p>` +
      `<p style="font-size:12px;color:#8a7f73">You're getting this because you asked for the guide on onemarsmedia.com/ai-os. ` +
      `Your details: <a href="https://onemarsmedia.com/privacy-policy/#ai-os">privacy policy</a>. To be removed, reply "unsubscribe".</p></div>`,
  });
}

function notifyOwner(p, email) {
  MailApp.sendEmail({
    to: Session.getEffectiveUser().getEmail(),
    subject: `New AI OS guide sign-up: ${clean(p.first)} ${clean(p.last)}`,
    body: `Name: ${clean(p.first)} ${clean(p.last)}\nEmail: ${email}\nNewsletter: ${p.news === 'yes' ? 'yes' : 'no'}\n\n` +
      `All sign-ups: https://docs.google.com/spreadsheets/d/${SHEET_ID}/edit`,
  });
}

// Run once from the editor to grant the mail and fetch permissions (sends nothing).
function authorize() {
  MailApp.getRemainingDailyQuota();
  UrlFetchApp.fetch(AIOS_PDF, { method: 'head' });
}

// Short plain text; a leading = + - @ would run as a formula when the sheet is opened in Excel.
function clean(s) {
  s = String(s).trim().slice(0, 100);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function esc(s) {
  return String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]);
}

function reply(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
