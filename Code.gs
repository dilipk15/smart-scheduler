/**
 * Smart Scheduler — Simple Edition (2 files: Code.gs + Index.html)
 *
 * Container-bound to a Google Sheet. Visitors pick a date, see times available
 * for that weekday (as listed in the Availability tab), pick a time, fill name +
 * email, submit → booking saved to sheet + confirmation email sent.
 *
 * THE OWNER'S MENTAL MODEL:
 *   Availability tab — one row per weekday, times comma-separated:
 *     Monday    | 09:00, 10:00, 11:00, 14:00, 15:00
 *     Tuesday   | 09:00, 10:00, 11:00, 14:00, 15:00
 *   Bookings tab — auto-populated when someone books
 *   Settings tab — your business name, email template, brand color
 *
 * INSTALL:
 *   1. Create a new blank Google Sheet
 *   2. Extensions → Apps Script
 *   3. Paste this whole file into Code.gs
 *   4. Project Settings (⚙) → tick "Show appsscript.json manifest" →
 *      paste the appsscript.json content
 *   5. Files → + → HTML → name it "Index" (no extension) → paste Index.html
 *   6. Back to Sheet, refresh (F5)
 *   7. Menu "📅 Smart Scheduler" → "▶ Run Setup" → authorize
 *   8. Deploy → New deployment → Web app
 *      (Execute as: Me · Access: Anyone) → copy the URL
 *   9. Open Settings tab → paste the URL into web_app_url (for reference)
 *   10. Share the URL with anyone — they can book.
 */

// ============================================================================
// CONSTANTS
// ============================================================================

const SETUP_VERSION = '2.0.0';

const PROP_KEYS = {
  SETUP_COMPLETED_AT: 'SS_SETUP_COMPLETED_AT'
};

const TAB_NAMES = {
  AVAILABILITY: 'Availability',
  BOOKINGS:     'Bookings',
  SETTINGS:     'Settings'
};

const BOOKING_HEADERS = [
  'booking_id', 'created_at', 'date', 'time',
  'name', 'email', 'phone', 'notes', 'meet_link', 'status'
];

// ============================================================================
// SEED DATA
// ============================================================================

function seedAvailability_() {
  return [
    ['weekday', 'times (comma-separated, HH:MM)'],
    ['Monday',    '09:00, 10:00, 11:00, 14:00, 15:00, 16:00'],
    ['Tuesday',   '09:00, 10:00, 11:00, 14:00, 15:00, 16:00'],
    ['Wednesday', '09:00, 10:00, 11:00, 14:00, 15:00, 16:00'],
    ['Thursday',  '09:00, 10:00, 11:00, 14:00, 15:00, 16:00'],
    ['Friday',    '09:00, 10:00, 11:00, 14:00, 15:00, 16:00']
  ];
}

function seedSettings_() {
  const email = Session.getActiveUser().getEmail() || 'you@example.com';
  return [
    ['setting', 'value', 'what it does'],
    ['business_name',           'Dilip Kashyap',                                                            'Your business name (header + emails)'],
    ['appointment_label',       'Consultation',                                                             'What you call a booking (e.g., "Discovery Call", "Consultation")'],
    ['owner_name',              'Dilip Kashyap',                                                            'Who emails are signed from'],
    ['owner_email',             email,                                                                      'Where booking notifications are sent (auto-detected)'],
    ['brand_color',             '#0F766E',                                                                  'Accent color on the booking page + email header (hex)'],
    ['days_ahead',              30,                                                                          'How many days into the future visitors can book'],
    ['appointment_duration_min', 60,                                                                         'Length of each appointment in minutes (used to size the Calendar event)'],
    ['notify_owner',            true,                                                                        'Email YOU when someone books'],
    ['confirmation_subject',    'Your {{appointment_label}} is confirmed for {{date}} at {{time}}',         'Visitor confirmation email subject. Placeholders: {{name}}, {{date}}, {{time}}, {{appointment_label}}, {{business_name}}'],
    ['confirmation_message',    'Thank you for booking. Your appointment is confirmed and we look forward to meeting you. The details and Google Meet link are below.',  'Short personal message shown in the confirmation email. The booking details + Meet button are added automatically below this message.'],
    ['web_app_url',             '',                                                                          'Paste your deployed Web App URL here for reference (Deploy → Manage deployments → copy /exec URL)']
  ];
}

// ============================================================================
// onOpen — adaptive menu
// ============================================================================

function onOpen() {
  const ui = SpreadsheetApp.getUi();
  const installed = !!getProp_(PROP_KEYS.SETUP_COMPLETED_AT);
  const menu = ui.createMenu('📅 Smart Scheduler');
  if (!installed) {
    menu.addItem('▶ Run Setup (install)', 'setup')
        .addSeparator()
        .addItem('About', 'showAbout');
  } else {
    menu.addItem('🔗 Show booking URL',      'showBookingUrl')
        .addItem('View bookings',           'jumpToBookings')
        .addSeparator()
        .addItem('Show install status',     'showStatus')
        .addItem('⚠️ Reset everything',      'resetWithConfirm');
  }
  menu.addToUi();
}

// ============================================================================
// SETUP / RESET
// ============================================================================

function setup() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Open this from inside a Google Sheet (Extensions → Apps Script).');

  if (getProp_(PROP_KEYS.SETUP_COMPLETED_AT)) {
    try { ui.alert('Already installed', 'Smart Scheduler is already set up. Use the menu.', ui.ButtonSet.OK); } catch (e) {}
    return;
  }

  try {
    // Build the 3 tabs
    ensureTab_(ss, TAB_NAMES.AVAILABILITY, seedAvailability_());
    ensureTab_(ss, TAB_NAMES.BOOKINGS,     [BOOKING_HEADERS]);
    ensureTab_(ss, TAB_NAMES.SETTINGS,     seedSettings_());

    // Format headers, set column widths, dropdowns
    formatTabs_(ss);

    // Delete the default empty Sheet1
    const def = ss.getSheetByName('Sheet1');
    if (def && def.getLastRow() === 0) { try { ss.deleteSheet(def); } catch (e) {} }

    setProp_(PROP_KEYS.SETUP_COMPLETED_AT, new Date().toISOString());
    onOpen();

    const summary =
      '✅ Smart Scheduler installed!\n\n' +
      'NEXT STEPS:\n' +
      '1. Deploy: Apps Script editor → Deploy → New deployment → Web app\n' +
      '   (Execute as: Me · Access: Anyone) → copy URL\n' +
      '2. Paste the URL into the Settings tab → web_app_url cell (for your reference)\n' +
      '3. Share the URL with anyone — they can book\n\n' +
      'CUSTOMIZE:\n' +
      '• Availability tab — edit times per weekday (comma-separated HH:MM)\n' +
      '• Settings tab — business name, brand color, email template\n' +
      '• Bookings tab — auto-populates as people book';
    try { ui.alert('✅ Setup complete', summary, ui.ButtonSet.OK); } catch (e) {}

    try { ss.setActiveSheet(ss.getSheetByName(TAB_NAMES.SETTINGS)); } catch (e) {}
  } catch (err) {
    try { ui.alert('❌ Setup failed', err.message, ui.ButtonSet.OK); } catch (e) {}
    throw err;
  }
}

function reset() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss.getSheetByName('_tmp') === null) ss.insertSheet('_tmp');
  Object.values(TAB_NAMES).forEach(function (name) {
    const t = ss.getSheetByName(name);
    if (t) ss.deleteSheet(t);
  });
  const tmp = ss.getSheetByName('_tmp');
  if (tmp) tmp.setName('Sheet1').clear();
  Object.keys(PROP_KEYS).forEach(function (k) { deleteProp_(PROP_KEYS[k]); });
  try { onOpen(); } catch (e) {}
}

function resetWithConfirm() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.alert('⚠️ Delete everything?',
    'This wipes all Smart Scheduler tabs. Run setup() again to reinstall.\n\nContinue?',
    ui.ButtonSet.YES_NO);
  if (r === ui.Button.YES) reset();
}

// ============================================================================
// MENU HANDLERS
// ============================================================================

function showAbout() {
  const html = '<div style="font-family:Helvetica,Arial,sans-serif;padding:16px;line-height:1.6">' +
    '<h2 style="color:#0F766E;margin-top:0">Smart Scheduler</h2>' +
    '<p>A free booking page that lives in this Google Sheet.</p>' +
    '<p><b>How it works:</b></p>' +
    '<ul>' +
      '<li>You list your available times per weekday in the <b>Availability</b> tab (comma-separated HH:MM)</li>' +
      '<li>You deploy a web app URL once</li>' +
      '<li>You share that URL — visitors pick a date + time, fill name + email</li>' +
      '<li>Their booking auto-saves to the <b>Bookings</b> tab</li>' +
      '<li>Both they and you receive a confirmation email</li>' +
    '</ul>' +
    '<p style="margin-top:18px"><em>Click 📅 Smart Scheduler → "▶ Run Setup" to begin.</em></p></div>';
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(html).setWidth(420).setHeight(360), 'About Smart Scheduler');
}

function showBookingUrl() {
  const settings = getSettings_();
  let url = String(settings.web_app_url || '').trim().replace(/[?#].*$/, '');
  url = stripUserSelector_(url);

  if (!url || url.indexOf('/exec') < 0) {
    // No URL saved → show paste dialog
    showPasteUrlDialog_();
    return;
  }

  const html =
    '<div style="font-family:Helvetica,Arial,sans-serif;padding:22px;line-height:1.5">' +
    '<h3 style="margin-top:0;color:#0F766E">📱 Your Booking URL</h3>' +
    '<p style="font-size:13px;color:#666">Share this with anyone — they can book a time with you:</p>' +
    '<p style="background:#f6f9f8;padding:14px;border-radius:8px;word-break:break-all;font-size:13px">' +
      '<a href="' + url + '" target="_blank" style="color:#0F766E">' + url + '</a>' +
    '</p>' +
    '<p style="font-size:12px;color:#aaa;margin-top:14px">Tip: Use TinyURL or Bitly for a nicer link in emails &amp; bios.</p>' +
    '<p style="font-size:13px;margin-top:16px"><a href="#" onclick="google.script.run.showPasteUrlDialog_();google.script.host.close();return false" style="color:#0F766E">↻ Change saved URL</a></p>' +
    '</div>';
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(html).setWidth(560).setHeight(300), 'Booking URL');
}

function showPasteUrlDialog_() {
  const settings = getSettings_();
  const existing = String(settings.web_app_url || '').trim();
  const html =
    '<div style="font-family:Helvetica,Arial,sans-serif;padding:22px;line-height:1.5">' +
    '<h3 style="margin-top:0;color:#0F766E">📱 Save your booking URL</h3>' +
    '<p style="font-size:13px;color:#666">After deploying the web app, paste the URL here:</p>' +
    '<ol style="font-size:13px;color:#666;padding-left:20px;margin:12px 0">' +
      '<li>Apps Script → <b>Deploy → Manage deployments</b></li>' +
      '<li>Copy the active <b>Web app</b> URL (ends in <code>/exec</code>)</li>' +
      '<li>Paste below ↓</li>' +
    '</ol>' +
    '<input type="url" id="urlInput" value="' + escapeHtml_(existing) + '" placeholder="https://script.google.com/macros/s/XXXXX/exec" ' +
      'style="width:100%;padding:10px;border:1px solid #ccc;border-radius:6px;font-size:13px;box-sizing:border-box;margin:8px 0 14px">' +
    '<button onclick="save()" style="background:#0F766E;color:#fff;border:0;padding:10px 18px;border-radius:6px;cursor:pointer;font-weight:600">Save</button>' +
    '<span id="msg" style="margin-left:10px;font-size:13px"></span>' +
    '<script>' +
      'function save(){var u=document.getElementById("urlInput").value.trim();if(!u){show("Paste a URL.","#c0392b");return;}show("Saving…","#0F766E");' +
      'google.script.run.withSuccessHandler(function(){show("✓ Saved","#15803d");setTimeout(function(){google.script.host.close();},700);}).withFailureHandler(function(e){show("✗ "+e.message,"#c0392b");}).saveWebAppUrl(u);}' +
      'function show(t,c){var m=document.getElementById("msg");m.textContent=t;m.style.color=c;}' +
      'document.getElementById("urlInput").focus();' +
    '</script>' +
    '</div>';
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(html).setWidth(560).setHeight(340), 'Save URL');
}

function saveWebAppUrl(url) {
  url = String(url || '').trim().replace(/[?#].*$/, '');
  if (!url) throw new Error('Please paste a URL.');
  if (url.indexOf('script.google.com') < 0) throw new Error('That\'s not an Apps Script URL.');
  if (url.indexOf('/exec') < 0) throw new Error('URL must end with /exec.');
  url = stripUserSelector_(url);
  setSetting_('web_app_url', url);
}

function jumpToBookings() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tab = ss.getSheetByName(TAB_NAMES.BOOKINGS);
  if (tab) ss.setActiveSheet(tab);
}

function showStatus() {
  const url = (function () { try { return ScriptApp.getService().getUrl(); } catch (e) { return ''; } })();
  SpreadsheetApp.getUi().alert(
    '— Smart Scheduler status —\n' +
    'Version:      ' + SETUP_VERSION + '\n' +
    'Installed at: ' + (getProp_(PROP_KEYS.SETUP_COMPLETED_AT) || 'never') + '\n' +
    'Web app:      ' + (url || 'NOT DEPLOYED')
  );
}

// ============================================================================
// WEB APP (doGet) — serves the Index template
// ============================================================================

function doGet(e) {
  try {
    const settings = getSettings_();
    const tpl = HtmlService.createTemplateFromFile('Index');
    tpl.businessName     = settings.business_name     || 'Book an appointment';
    tpl.brand            = settings.brand_color       || '#0F766E';
    tpl.appointmentLabel = settings.appointment_label || 'appointment';
    tpl.config = JSON.stringify({
      availableWeekdays: loadAvailability_().map(function (a) { return String(a.weekday); }),
      daysAhead:         Number(settings.days_ahead) || 30,
      todayStr:          Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd')
    });
    return tpl.evaluate()
      .setTitle(tpl.businessName)
      .addMetaTag('viewport', 'width=device-width,initial-scale=1');
  } catch (err) {
    return HtmlService.createHtmlOutput(
      '<div style="font-family:sans-serif;padding:24px;color:#c0392b">' +
      '<h3>Smart Scheduler error</h3><p>' + escapeHtml_(err.message) + '</p>' +
      '<p style="font-size:12px;color:#888">Make sure setup has been run and the Index HTML file exists.</p>' +
      '</div>'
    );
  }
}

// ============================================================================
// PUBLIC APIS — callable from Index.html via google.script.run
// ============================================================================

/**
 * Returns the available time strings (e.g., ["09:00","10:00"]) for the given date.
 * Filters out times that are already booked.
 *
 * dateStr: "YYYY-MM-DD"
 */
function getAvailableTimes(dateStr) {
  try {
    const m = String(dateStr).match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if (!m) return [];
    const tz = Session.getScriptTimeZone();
    const date = new Date(parseInt(m[1]), parseInt(m[2]) - 1, parseInt(m[3]));
    const weekday = Utilities.formatDate(date, tz, 'EEEE');

    // All times for that weekday (from Availability sheet)
    const availability = loadAvailability_();
    const row = availability.find(function (a) {
      return String(a.weekday).toLowerCase() === weekday.toLowerCase();
    });
    if (!row) return [];
    const allTimes = String(row.times)
      .split(',')
      .map(function (t) { return t.trim(); })
      .filter(Boolean);

    // Filter out already-booked times
    const booked = getBookedTimesForDate_(dateStr);
    return allTimes.filter(function (t) { return booked.indexOf(t) < 0; });
  } catch (err) {
    Logger.log('getAvailableTimes error: ' + err.message);
    return [];
  }
}

/**
 * Creates a booking. Inputs: { date, time, name, email, phone, notes }.
 * Returns { booking_id, date, time, email } on success or { error } on failure.
 *
 * Lock-protected — two simultaneous bookings for the same slot will fail safely.
 */
function createBooking(input) {
  if (!input || !input.date || !input.time) return { error: 'Date and time are required.' };
  if (!input.name) return { error: 'Name is required.' };
  if (!input.email || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(input.email)) {
    return { error: 'Please enter a valid email.' };
  }

  const lock = LockService.getDocumentLock();
  try { lock.waitLock(10000); }
  catch (e) { return { error: 'Server busy, please try again.' }; }

  try {
    // Re-check availability inside the lock (anti-double-book)
    const stillAvailable = getAvailableTimes(input.date).indexOf(input.time) >= 0;
    if (!stillAvailable) {
      return { error: 'Sorry, that time was just taken. Please pick another.' };
    }

    const settings = getSettings_();
    const bookingId = 'B' + Date.now() + Math.floor(Math.random() * 1000);

    // Create the Google Calendar event (with auto Meet link)
    const tz = Session.getScriptTimeZone();
    const durationMin = Number(settings.appointment_duration_min) || 60;
    const startDate = combineDateAndTime_(input.date, input.time, tz);
    const endDate = new Date(startDate.getTime() + durationMin * 60000);

    let meetLink = '';
    try {
      const event = Calendar.Events.insert({
        summary: (settings.appointment_label || 'Appointment') + ' with ' + input.name,
        description:
          'Booked via ' + (settings.business_name || 'Smart Scheduler') + '\n\n' +
          'Booking ID: ' + bookingId + '\n' +
          'Name: ' + input.name + '\n' +
          'Email: ' + input.email + '\n' +
          (input.phone ? 'Phone: ' + input.phone + '\n' : '') +
          (input.notes ? '\nNotes from ' + input.name + ':\n' + input.notes : ''),
        start: { dateTime: startDate.toISOString(), timeZone: tz },
        end:   { dateTime: endDate.toISOString(),   timeZone: tz },
        attendees: [{ email: input.email, displayName: input.name }],
        conferenceData: {
          createRequest: {
            requestId: bookingId,
            conferenceSolutionKey: { type: 'hangoutsMeet' }
          }
        }
      }, 'primary', { conferenceDataVersion: 1, sendUpdates: 'all' });

      if (event && event.conferenceData && event.conferenceData.entryPoints) {
        const meet = event.conferenceData.entryPoints.find(function (e) { return e.entryPointType === 'video'; });
        if (meet) meetLink = meet.uri;
      }
    } catch (err) {
      Logger.log('Calendar event creation failed (Meet link unavailable): ' + err.message);
      // Fallback: create a simple Calendar event without Meet
      try {
        CalendarApp.getDefaultCalendar().createEvent(
          (settings.appointment_label || 'Appointment') + ' with ' + input.name,
          startDate, endDate,
          {
            description: 'Booking ID: ' + bookingId,
            guests: input.email, sendInvites: true
          }
        );
      } catch (e2) { Logger.log('Plain calendar event also failed: ' + e2.message); }
    }

    // Save to Bookings sheet (date + time stored as strings to avoid TZ issues)
    const tab = getTab_(TAB_NAMES.BOOKINGS);
    tab.appendRow([
      bookingId,
      new Date(),
      input.date,
      input.time,
      input.name,
      input.email,
      input.phone || '',
      input.notes || '',
      meetLink || '',
      'confirmed'
    ]);

    // Send confirmation to visitor
    try { sendConfirmation_(input, settings, meetLink); }
    catch (e) { Logger.log('confirmation email failed: ' + e.message); }

    // Notify owner
    if (String(settings.notify_owner).toLowerCase() === 'true') {
      try { sendOwnerNotification_(input, settings, bookingId, meetLink); }
      catch (e) { Logger.log('owner notification failed: ' + e.message); }
    }

    return {
      booking_id: bookingId,
      date: input.date,
      time: input.time,
      email: input.email,
      meet_link: meetLink
    };
  } catch (err) {
    Logger.log('createBooking error: ' + err.message);
    return { error: err.message };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

// ============================================================================
// EMAIL HELPERS (clean, professional HTML — no emoji)
// ============================================================================

function sendConfirmation_(input, settings, meetLink) {
  const vars = buildEmailVars_(input, settings);
  const subject = fillTemplate_(settings.confirmation_subject || 'Your appointment is confirmed', vars);
  const message = fillTemplate_(settings.confirmation_message || 'Your appointment is confirmed.', vars);

  const html = buildConfirmationHtml_({
    businessName:  vars.business_name,
    visitorName:   vars.name,
    message:       message,
    dateLabel:     vars.date,
    timeLabel:     vars.time,
    meetLink:      meetLink || '',
    ownerName:     vars.owner_name,
    appointmentLabel: vars.appointment_label,
    brand:         settings.brand_color || '#0F766E'
  });
  const plainText = buildConfirmationPlainText_({
    visitorName:  vars.name,
    message:      message,
    dateLabel:    vars.date,
    timeLabel:    vars.time,
    meetLink:     meetLink || '',
    ownerName:    vars.owner_name,
    businessName: vars.business_name
  });

  GmailApp.sendEmail(input.email, subject, plainText, {
    htmlBody: html,
    name:     vars.business_name,
    replyTo:  settings.owner_email || Session.getActiveUser().getEmail()
  });
}

function sendOwnerNotification_(input, settings, bookingId, meetLink) {
  const vars = buildEmailVars_(input, settings);
  const subject = 'New booking: ' + input.name + ' on ' + vars.date + ' at ' + vars.time;

  const html = buildOwnerNotificationHtml_({
    businessName:  vars.business_name,
    visitorName:   input.name,
    visitorEmail:  input.email,
    visitorPhone:  input.phone || '',
    notes:         input.notes || '',
    dateLabel:     vars.date,
    timeLabel:     vars.time,
    meetLink:      meetLink || '',
    bookingId:     bookingId,
    brand:         settings.brand_color || '#0F766E'
  });
  const plainText =
    'New booking received\n\n' +
    'Name: ' + input.name + '\n' +
    'Email: ' + input.email + '\n' +
    'Phone: ' + (input.phone || '(not provided)') + '\n' +
    'Date: ' + vars.date + '\n' +
    'Time: ' + vars.time + '\n' +
    (meetLink ? 'Meeting: ' + meetLink + '\n' : '') +
    'Notes: ' + (input.notes || '(none)') + '\n\n' +
    'Booking ID: ' + bookingId;

  GmailApp.sendEmail(
    settings.owner_email || Session.getActiveUser().getEmail(),
    subject, plainText,
    { htmlBody: html, name: vars.business_name }
  );
}

function buildEmailVars_(input, settings) {
  return {
    name:               input.name,
    email:              input.email,
    date:               formatDateNice_(input.date),
    time:               input.time,
    owner_name:         settings.owner_name        || '',
    business_name:      settings.business_name     || 'Smart Scheduler',
    appointment_label:  settings.appointment_label || 'Appointment'
  };
}

// ---- HTML builders (inline-styled for max email-client compatibility) ----

function buildConfirmationHtml_(d) {
  const brand = d.brand;
  const meetBlock = d.meetLink ? (
    '<tr><td style="padding:14px 0 0 0;border-top:1px solid #e3e8e7;">' +
      '<div style="font-size:11px;color:#5b6b69;text-transform:uppercase;letter-spacing:1px;font-weight:600;margin-bottom:4px;">Google Meet</div>' +
      '<a href="' + escapeAttr_(d.meetLink) + '" style="color:' + brand + ';font-size:14px;text-decoration:none;word-break:break-all;">' + escapeHtml_(d.meetLink) + '</a>' +
    '</td></tr>'
  ) : '';
  const meetButton = d.meetLink ? (
    '<tr><td align="center" style="padding:8px 0 0 0;">' +
      '<a href="' + escapeAttr_(d.meetLink) + '" style="display:inline-block;background:' + brand + ';color:#ffffff;padding:14px 32px;border-radius:8px;text-decoration:none;font-weight:600;font-size:15px;font-family:Helvetica,Arial,sans-serif;">Join Google Meet</a>' +
    '</td></tr>'
  ) : '';

  return (
    '<!DOCTYPE html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"></head>' +
    '<body style="margin:0;padding:0;background:#f5f7f6;font-family:-apple-system,BlinkMacSystemFont,Helvetica,Arial,sans-serif;">' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="background:#f5f7f6;padding:24px 12px;">' +
      '<tr><td align="center">' +
        '<table role="presentation" width="100%" style="max-width:580px;background:#ffffff;border-radius:12px;overflow:hidden;box-shadow:0 4px 18px rgba(0,0,0,0.05);" cellpadding="0" cellspacing="0" border="0">' +
          // Header
          '<tr><td style="background:' + brand + ';padding:22px 28px;text-align:center;">' +
            '<div style="color:#ffffff;font-size:18px;font-weight:600;letter-spacing:0.3px;font-family:Helvetica,Arial,sans-serif;">' + escapeHtml_(d.businessName) + '</div>' +
          '</td></tr>' +
          // Content
          '<tr><td style="padding:32px 30px;color:#1a2b29;font-size:15px;line-height:1.6;font-family:Helvetica,Arial,sans-serif;">' +
            '<p style="margin:0 0 8px;font-size:16px;color:#1a2b29;">Hi ' + escapeHtml_(d.visitorName) + ',</p>' +
            '<p style="margin:0 0 24px;color:#5b6b69;">' + escapeHtml_(d.message) + '</p>' +
            // Details card
            '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="background:#f7faf9;border:1px solid #e3e8e7;border-radius:10px;margin-bottom:20px;">' +
              '<tr><td style="padding:20px 22px;">' +
                '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0">' +
                  '<tr><td style="padding:0 0 14px 0;">' +
                    '<div style="font-size:11px;color:#5b6b69;text-transform:uppercase;letter-spacing:1px;font-weight:600;margin-bottom:4px;">Date</div>' +
                    '<div style="font-size:16px;color:#1a2b29;font-weight:500;">' + escapeHtml_(d.dateLabel) + '</div>' +
                  '</td></tr>' +
                  '<tr><td style="padding:0 0 ' + (d.meetLink ? '14px' : '0') + ' 0;">' +
                    '<div style="font-size:11px;color:#5b6b69;text-transform:uppercase;letter-spacing:1px;font-weight:600;margin-bottom:4px;">Time</div>' +
                    '<div style="font-size:16px;color:#1a2b29;font-weight:500;">' + escapeHtml_(d.timeLabel) + '</div>' +
                  '</td></tr>' +
                  meetBlock +
                '</table>' +
              '</td></tr>' +
            '</table>' +
            // Meet button
            '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0">' +
              meetButton +
            '</table>' +
            // Signature
            '<div style="margin-top:28px;padding-top:18px;border-top:1px solid #e3e8e7;color:#5b6b69;font-size:14px;">' +
              'Looking forward to it,<br>' +
              '<span style="color:#1a2b29;font-weight:600;">' + escapeHtml_(d.ownerName) + '</span><br>' +
              escapeHtml_(d.businessName) +
            '</div>' +
          '</td></tr>' +
          // Footer
          '<tr><td style="background:#f5f7f6;padding:16px;text-align:center;color:#9aa8a6;font-size:12px;font-family:Helvetica,Arial,sans-serif;">' +
            'This is an automated confirmation from ' + escapeHtml_(d.businessName) + '.' +
          '</td></tr>' +
        '</table>' +
      '</td></tr>' +
    '</table>' +
    '</body></html>'
  );
}

function buildOwnerNotificationHtml_(d) {
  const brand = d.brand;
  const meetBlock = d.meetLink ? (
    '<tr><td style="padding:6px 0;"><span style="display:inline-block;width:100px;color:#5b6b69;font-size:13px;">Meeting</span><a href="' + escapeAttr_(d.meetLink) + '" style="color:' + brand + ';font-size:13px;text-decoration:none;word-break:break-all;">' + escapeHtml_(d.meetLink) + '</a></td></tr>'
  ) : '';
  const notesBlock = d.notes ? (
    '<tr><td style="padding:14px 0 0 0;border-top:1px solid #e3e8e7;margin-top:14px;">' +
      '<div style="font-size:11px;color:#5b6b69;text-transform:uppercase;letter-spacing:1px;font-weight:600;margin-bottom:6px;">Notes from ' + escapeHtml_(d.visitorName) + '</div>' +
      '<div style="color:#1a2b29;font-size:14px;line-height:1.5;white-space:pre-wrap;">' + escapeHtml_(d.notes) + '</div>' +
    '</td></tr>'
  ) : '';

  return (
    '<!DOCTYPE html><html><head><meta charset="utf-8"></head>' +
    '<body style="margin:0;padding:0;background:#f5f7f6;font-family:-apple-system,BlinkMacSystemFont,Helvetica,Arial,sans-serif;">' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="background:#f5f7f6;padding:24px 12px;">' +
      '<tr><td align="center">' +
        '<table role="presentation" width="100%" style="max-width:580px;background:#ffffff;border-radius:12px;overflow:hidden;box-shadow:0 4px 18px rgba(0,0,0,0.05);" cellpadding="0" cellspacing="0" border="0">' +
          '<tr><td style="background:' + brand + ';padding:18px 28px;">' +
            '<div style="color:#ffffff;font-size:14px;letter-spacing:1px;text-transform:uppercase;font-weight:600;">New Booking Received</div>' +
          '</td></tr>' +
          '<tr><td style="padding:28px 30px;color:#1a2b29;font-size:14px;line-height:1.6;font-family:Helvetica,Arial,sans-serif;">' +
            '<p style="margin:0 0 18px;font-size:16px;font-weight:600;color:#1a2b29;">' + escapeHtml_(d.visitorName) + ' just booked.</p>' +
            '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="background:#f7faf9;border:1px solid #e3e8e7;border-radius:10px;">' +
              '<tr><td style="padding:18px 22px;">' +
                '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0">' +
                  '<tr><td style="padding:6px 0;"><span style="display:inline-block;width:100px;color:#5b6b69;font-size:13px;">Date</span><span style="color:#1a2b29;font-weight:500;">' + escapeHtml_(d.dateLabel) + '</span></td></tr>' +
                  '<tr><td style="padding:6px 0;"><span style="display:inline-block;width:100px;color:#5b6b69;font-size:13px;">Time</span><span style="color:#1a2b29;font-weight:500;">' + escapeHtml_(d.timeLabel) + '</span></td></tr>' +
                  '<tr><td style="padding:6px 0;"><span style="display:inline-block;width:100px;color:#5b6b69;font-size:13px;">Email</span><a href="mailto:' + escapeAttr_(d.visitorEmail) + '" style="color:' + brand + ';text-decoration:none;">' + escapeHtml_(d.visitorEmail) + '</a></td></tr>' +
                  '<tr><td style="padding:6px 0;"><span style="display:inline-block;width:100px;color:#5b6b69;font-size:13px;">Phone</span><span style="color:#1a2b29;">' + escapeHtml_(d.visitorPhone || '(not provided)') + '</span></td></tr>' +
                  meetBlock +
                  notesBlock +
                '</table>' +
              '</td></tr>' +
            '</table>' +
            '<p style="margin:20px 0 0;color:#9aa8a6;font-size:12px;">Booking ID: ' + escapeHtml_(d.bookingId) + '</p>' +
          '</td></tr>' +
        '</table>' +
      '</td></tr>' +
    '</table>' +
    '</body></html>'
  );
}

function buildConfirmationPlainText_(d) {
  return (
    'Hi ' + d.visitorName + ',\n\n' +
    d.message + '\n\n' +
    '----------------------------------------\n' +
    'Date: ' + d.dateLabel + '\n' +
    'Time: ' + d.timeLabel + '\n' +
    (d.meetLink ? 'Google Meet: ' + d.meetLink + '\n' : '') +
    '----------------------------------------\n\n' +
    'Looking forward to it,\n' +
    d.ownerName + '\n' +
    d.businessName
  );
}

// Combine "2026-06-23" + "14:00" → a Date object representing that wall-clock
// time in the given owner timezone. Used for Calendar event creation.
function combineDateAndTime_(dateStr, timeStr, tz) {
  const iso = String(dateStr) + 'T' + String(timeStr) + ':00';
  try {
    return Utilities.parseDate(iso, tz, "yyyy-MM-dd'T'HH:mm:ss");
  } catch (e) {
    return new Date(iso);
  }
}

// ============================================================================
// SHEET HELPERS
// ============================================================================

function ensureTab_(ss, name, rows) {
  let tab = ss.getSheetByName(name);
  if (!tab) tab = ss.insertSheet(name);
  if (tab.getLastRow() === 0 && rows && rows.length) {
    tab.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
  }
  tab.setFrozenRows(1);
  return tab;
}

function formatTabs_(ss) {
  Object.values(TAB_NAMES).forEach(function (name) {
    const t = ss.getSheetByName(name);
    if (t && t.getLastColumn() > 0) {
      t.getRange(1, 1, 1, t.getLastColumn())
        .setFontWeight('bold').setBackground('#0F766E').setFontColor('#ffffff');
    }
  });
  // Tab-specific widths
  const a = ss.getSheetByName(TAB_NAMES.AVAILABILITY);
  if (a) { a.setColumnWidth(1, 130); a.setColumnWidth(2, 480); }
  const s = ss.getSheetByName(TAB_NAMES.SETTINGS);
  if (s) { s.setColumnWidth(1, 200); s.setColumnWidth(2, 360); s.setColumnWidth(3, 460);
           s.getRange(2, 2, Math.max(s.getLastRow() - 1, 1), 1).setWrap(true);
           s.getRange(2, 3, Math.max(s.getLastRow() - 1, 1), 1).setWrap(true); }
  const b = ss.getSheetByName(TAB_NAMES.BOOKINGS);
  if (b) {
    // Color-code confirmed (green) vs cancelled (red)
    const statusCol = BOOKING_HEADERS.indexOf('status') + 1;
    const statusL   = String.fromCharCode(64 + statusCol);
    const range = b.getRange(2, 1, 1000, BOOKING_HEADERS.length);
    const ok = SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=$' + statusL + '2="confirmed"').setBackground('#E6F4EA').setRanges([range]).build();
    const no = SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=$' + statusL + '2="cancelled"').setBackground('#FCE8E6').setRanges([range]).build();
    b.setConditionalFormatRules([ok, no]);
  }
}

function loadAvailability_() {
  const tab = getTab_(TAB_NAMES.AVAILABILITY);
  const lastRow = tab.getLastRow();
  if (lastRow < 2) return [];
  const vals = tab.getRange(2, 1, lastRow - 1, 2).getValues();
  return vals
    .filter(function (r) { return r[0] && r[1]; })
    .map(function (r) { return { weekday: r[0], times: r[1] }; });
}

function getSettings_() {
  const tab = getTab_(TAB_NAMES.SETTINGS);
  const lastRow = tab.getLastRow();
  if (lastRow < 2) return {};
  const vals = tab.getRange(2, 1, lastRow - 1, 2).getValues();
  const out = {};
  vals.forEach(function (r) { if (r[0]) out[String(r[0])] = r[1]; });
  return out;
}

// Public wrapper (for the dialog's google.script.run.getSettings_())
function getSettings() { return getSettings_(); }

function setSetting_(key, value) {
  const tab = getTab_(TAB_NAMES.SETTINGS);
  const lastRow = Math.max(tab.getLastRow() - 1, 1);
  const data = tab.getRange(2, 1, lastRow, 1).getValues();
  for (var i = 0; i < data.length; i++) {
    if (String(data[i][0]) === key) { tab.getRange(i + 2, 2).setValue(value); return; }
  }
  tab.appendRow([key, value, '']);
}

function getBookedTimesForDate_(dateStr) {
  const tab = getTab_(TAB_NAMES.BOOKINGS);
  const lastRow = tab.getLastRow();
  if (lastRow < 2) return [];
  const data = tab.getRange(2, 1, lastRow - 1, BOOKING_HEADERS.length).getValues();
  const col = {}; BOOKING_HEADERS.forEach(function (h, i) { col[h] = i; });
  return data
    .filter(function (r) {
      return String(r[col.status]).toLowerCase() === 'confirmed' &&
             formatDateCell_(r[col.date]) === dateStr;
    })
    .map(function (r) { return String(r[col.time]).trim(); });
}

function formatDateCell_(d) {
  // Stored as YYYY-MM-DD string when we write it, but Sheets might auto-cast
  // to a Date object on read. Handle both.
  if (d instanceof Date) {
    return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return String(d).trim();
}

function getTab_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('No active spreadsheet.');
  const t = ss.getSheetByName(name);
  if (!t) throw new Error('Tab not found: ' + name + '. Run setup() first.');
  return t;
}

// ============================================================================
// UTILITIES
// ============================================================================

function getProp_(k) { return PropertiesService.getScriptProperties().getProperty(k); }
function setProp_(k, v) { PropertiesService.getScriptProperties().setProperty(k, String(v)); }
function deleteProp_(k) { PropertiesService.getScriptProperties().deleteProperty(k); }

function fillTemplate_(t, vars) {
  return String(t).replace(/\{\{\s*([\w_]+)\s*\}\}/g, function (_, k) {
    return vars[k] != null ? String(vars[k]) : '';
  });
}

function formatDateNice_(dateStr) {
  const m = String(dateStr).match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return String(dateStr);
  const date = new Date(parseInt(m[1]), parseInt(m[2]) - 1, parseInt(m[3]));
  return Utilities.formatDate(date, Session.getScriptTimeZone(), 'EEEE, MMMM d, yyyy');
}

function stripUserSelector_(url) {
  // Strip /u/N/ that Chrome injects when signed into multiple Google accounts
  return String(url).replace(/\/macros\/u\/\d+\/s\//, '/macros/s/');
}

function escapeHtml_(s) {
  return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) {
    return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
  });
}
