const RECIPIENT = 'nitinmaurya9452@gmail.com';
const ALLOWED_SERVICES = ['Website Design', 'AI Automation', 'App Development', 'ChatGPT Bots', 'Meta Ads & Google Ads', 'QR & Digital Menu'];

function doPost(e) {
  try {
    const data = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const fullName = clean(data.fullName, 120);
    const phone = clean(data.phone, 30);
    const email = clean(data.email, 254);
    const service = clean(data.service, 80);
    const description = clean(data.description, 5000);
    const digits = phone.replace(/\D/g, '');
    if (!fullName || digits.length < 7 || digits.length > 15 || !/^[+0-9() .-]{7,20}$/.test(phone)) throw new Error('Please provide a valid name and phone number.');
    if (email && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw new Error('Please provide a valid email address.');
    if (!ALLOWED_SERVICES.includes(service) || !description) throw new Error('Please complete all required fields.');

    const timestamp = new Date();
    const subject = 'New Project Inquiry: ' + service;
    const body = [
      'New project inquiry', '',
      'Received: ' + Utilities.formatDate(timestamp, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss z'),
      'Full name: ' + fullName,
      'Phone / WhatsApp: ' + phone,
      'Email: ' + (email || 'Not provided'),
      'Service: ' + service,
      'WhatsApp follow-up requested: ' + (data.whatsappFollowup === true || data.whatsappFollowup === 'true'),
      '', 'Project description:', description
    ].join('\n');
    const mailOptions = { name: 'IRA Web Studio Inquiries' };
    if (email) mailOptions.replyTo = email;
    MailApp.sendEmail(RECIPIENT, subject, body, mailOptions);
    return json({ success: true });
  } catch (error) {
    return json({ success: false, message: error.message || 'Unable to process inquiry.' });
  }
}

function clean(value, max) {
  return String(value || '').trim().replace(/[\u0000-\u001F\u007F]/g, ' ').slice(0, max);
}

function json(value) {
  return ContentService.createTextOutput(JSON.stringify(value)).setMimeType(ContentService.MimeType.JSON);
}


// Run once from the Apps Script editor to request/refresh mail permission.
function authorizeMail() {
  return MailApp.getRemainingDailyQuota();
}

