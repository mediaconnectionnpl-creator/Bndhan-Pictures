/**
 * Bandhan Pictures: send the quotation email to the client.
 *
 * 1) In your Apps Script project, paste this function.
 * 2) In doPost, inside the same admin-token check you use for the other admin
 *    actions (for example 'replace'), add:
 *        if (d.a === 'quote') return json_(sendQuote_(d));
 *    (use whatever helper you already use to return JSON).
 * 3) Deploy a NEW VERSION of the web app (Deploy > Manage deployments > Edit > New version).
 * The first time you deploy, Google asks you to allow sending email.
 */
function sendQuote_(d) {
  try {
    if (!d.to || !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(d.to)) return { ok: false, err: 'bad email' };
    var opts = { htmlBody: d.html, name: 'Bandhan Pictures' };
    try { // also attach a PDF copy
      var pdf = Utilities.newBlob(d.html, 'text/html', 'q.html').getAs('application/pdf');
      pdf.setName('Quotation-' + (d.ref || '') + '.pdf');
      opts.attachments = [pdf];
    } catch (e) {}
    MailApp.sendEmail(d.to, d.subject || 'Your quotation from Bandhan Pictures', d.text || '', opts);
    return { ok: true };
  } catch (e) {
    return { ok: false, err: String(e) };
  }
}
