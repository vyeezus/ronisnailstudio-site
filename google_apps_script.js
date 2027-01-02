/**
 * --- Roni's Nail Studio: Google Apps Script V8 ---
 * Full merged version with:
 * - faster owner accept flow
 * - shorter lock waits on web actions
 * - cached public availability feed
 * - optional archiving of past appointments
 */

const CALENDAR_ID = 'f9c38dc209bf435115238aba24b24be51b7e4e2f05f3e3f9c08b9077a78c33b3@group.calendar.google.com';
const PERSONAL_CALENDAR_ID = 'nguyenveronica0108@gmail.com';
const SHEET_NAME = 'Bookings';
const ARCHIVE_SHEET_NAME = 'BookingsArchive';
const HOURS_SHEET_NAME = 'StudioHours';
/**
 * Owner-only notes about a client, for Roni's own reference — never shown to
 * clients and never emailed. This CRM stores client info per-BOOKING row, so
 * there's no client record to hang a note on; this tab is that record, keyed by
 * the same identity the admin app derives (phone digits, else name|email, else
 * name — see clientKeyForBooking in the app).
 *
 * That key is derived, not stable: editing a client's phone changes it. The app
 * re-keys the note when it saves such an edit, which is also why the key lives
 * in column A rather than being implied by row order.
 */
const CLIENT_NOTES_SHEET_NAME = 'ClientNotes';
/**
 * Cancellation list. Clients join from the website when they can't find a time;
 * when a slot frees up everyone matching is emailed the SAME booking link at
 * once and the first to fill it in gets it (handleClaimInvite re-checks status
 * inside a lock, so the race resolves to exactly one winner).
 */
const WAITLIST_SHEET_NAME = 'Waitlist';
/**
 * Clients barred from booking themselves. Matched on phone digits OR email —
 * either alone is enough, since someone turned away often comes back with one
 * of the two changed.
 */
const BLOCKED_SHEET_NAME = 'BlockedClients';
const PENDING_COLOR = '5';
/**
 * Calendar that owner time blocks are created on — deliberately NOT CALENDAR_ID.
 *
 * Roni colour-codes by CALENDAR in Google Calendar (bookings calendar =
 * Wisteria "work", her blocked/personal time = Cherry Blossom). Those two shades
 * exist only in GC's 24-colour *calendar* palette, not the 11 event colours an
 * API can set on an event — so the ONLY way a block comes out Cherry Blossom is
 * to live on its own calendar that is coloured Cherry Blossom. Anything created
 * on CALENDAR_ID inherits Wisteria and reads as client work.
 *
 * This is the studio account's own calendar, so blocks stay inside the business
 * account rather than landing on her personal one. Every place that reads or
 * mutates app events has to know about it — see appCalendarIds_ (lookups),
 * buildPublicBusyArray_ (public availability) and
 * slotOverlapsExistingCalendarEvents_ (double-booking), or blocks would stop
 * protecting her time.
 */
const BLOCKS_CALENDAR_ID = 'ronisnailstudio@gmail.com';
const CLIENT_CONFIRMED_CAL_PREFIX = '\u2727 ';
const MY_EMAIL = 'ronisnailstudio@gmail.com';
const TWO_DAY_REMINDER_EMAIL_SUBJECT = "Please confirm your appointment — Roni's Nail Studio";
const SPREADSHEET_ID = '16IJ_aJlAXWrF6UpM_g4Oia8rGGyAcmeR898STRX_5tc';
const PROP_DISABLE_CALENDAR_SYNC = 'DISABLE_CALENDAR_SYNC';
const SCRIPT_URL = 'https://script.google.com/macros/s/AKfycbzdT_rV3dR7Th4VHeLE3uJcyTPr4bI-6uy-_Im6xz-nZ0rGPToj85zy7Is7LmpNVS0Wwg/exec';
const BOOKING_ACTION_HTML_BASE = 'https://ronisnailstudio.com/api/booking';
const RESCHEDULE_PAGE_BASE = 'https://ronisnailstudio.com/reschedule.html';
/** Landing page for a curated booking link (see handleOwnerCreateInvite). */
const INVITE_PAGE_BASE = 'https://ronisnailstudio.com/invite.html';
const OWNER_MODIFY_PAGE_BASE = 'https://ronisnailstudio.com/owner-modify-request.html';
const OWNER_REJECT_PAGE_BASE = 'https://ronisnailstudio.com/reject-booking.html';
const STUDIO_ADDRESS = '150 Wood Rd, Braintree, MA, Suite 304-E';
const SHEET_COL_OWNER_DECLINE_REASON = 16;
/**
 * Roni's own note about ONE appointment ("chrome", "bring inspo pics") — set
 * when she books it and editable after. Distinct from column 15, which is what
 * the CLIENT typed when requesting, and from the per-client note log in the
 * ClientNotes tab. Columns 12-14 are the alternate-time flow, so 17 is the
 * first free one.
 */
const SHEET_COL_APPT_NOTE = 17;
/** Comma-separated ids into the InspoPhotos tab: pics the client attached when requesting. */
const SHEET_COL_INSPO_PHOTOS = 18;
/**
 * Inspo pics live in their own tab as base64 split across cells (a cell holds at
 * most 50k characters): id, createdAt, chunk, chunk, ... Kept here instead of
 * Drive on purpose: Drive needs a new OAuth scope, and adding one takes the live
 * booking site down until the studio account re-authorizes the script.
 */
const INSPO_SHEET_NAME = 'InspoPhotos';
const INSPO_MAX_PER_BOOKING = 3;
/** Raised limit when Roni attaches client-sent pics herself in the Admin app. */
const INSPO_OWNER_MAX_PER_BOOKING = 10;
const INSPO_MAX_BASE64_CHARS = 900000;
const INSPO_CHUNK_CHARS = 45000;
const INSPO_MAX_UPLOADS_PER_HOUR = 60;
const INSPO_KEEP_UNLINKED_DAYS = 30;
/** Swapped for the inline images when the queued owner email is actually sent. */
const INSPO_EMAIL_PLACEHOLDER = '<!--INSPO_PHOTOS-->';
const ARCHIVE_AFTER_PAST_DAYS = 1;

function clientConfirmedCalendarEventTitle_(clientName) {
  const n = String(clientName == null ? '' : clientName).trim() || 'Client';
  return CLIENT_CONFIRMED_CAL_PREFIX + n;
}

function generateActionToken() {
  return Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
}

function escapeHtml(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function sanitizeClientNotes_(raw) {
  let t = String(raw == null ? '' : raw).replace(/\r\n/g, '\n').replace(/\r/g, '\n');
  t = t.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g, '');
  t = t.trim();
  if (t.length > 2000) t = t.substring(0, 2000);
  return t;
}

function sanitizeInspoPhotoIds_(raw, max) {
  const limit = typeof max === 'number' && max > 0 ? max : INSPO_OWNER_MAX_PER_BOOKING;
  const out = [];
  (Array.isArray(raw) ? raw : String(raw == null ? '' : raw).split(',')).forEach(function (v) {
    const id = String(v == null ? '' : v).trim();
    if (/^[a-f0-9]{32}$/.test(id) && out.indexOf(id) < 0 && out.length < limit) out.push(id);
  });
  return out;
}

/** Validate and persist one re-encoded JPEG base64 string into InspoPhotos. */
function storeInspoPhotoBase64_(rawBase64) {
  const b64 = String(rawBase64 || '');
  // Both the website and the admin app re-encode to JPEG before uploading.
  if (!b64 || b64.length > INSPO_MAX_BASE64_CHARS) return { error: 'bad_photo_size' };
  if (b64.indexOf('/9j/') !== 0 || !/^[A-Za-z0-9+\/]+={0,2}$/.test(b64)) {
    return { error: 'bad_photo' };
  }
  const id = Utilities.getUuid().replace(/-/g, '').toLowerCase();
  const row = [id, new Date()];
  // The "~" keeps Sheets from reading a chunk that starts with "+" as a formula.
  for (let i = 0; i < b64.length; i += INSPO_CHUNK_CHARS) row.push('~' + b64.substring(i, i + INSPO_CHUNK_CHARS));
  const ss = getCRMSpreadsheet();
  let sh = ss.getSheetByName(INSPO_SHEET_NAME);
  if (!sh) {
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(WEB_ACTION_LOCK_TIMEOUT_MS)) return { error: 'server_busy' };
    try {
      sh = ss.getSheetByName(INSPO_SHEET_NAME);
      if (!sh) {
        // Placed last: other code falls back to getSheets()[0] for bookings.
        sh = ss.insertSheet(INSPO_SHEET_NAME, ss.getSheets().length);
        sh.appendRow(['photoId', 'createdAt', 'data']);
        SpreadsheetApp.flush();
      }
    } finally {
      lock.releaseLock();
    }
  }
  sh.appendRow(row);
  return { photoId: id };
}

/**
 * Public: store one inspo pic and return its id. Uploaded separately from the
 * booking so a slow photo can never slow down or fail the booking itself.
 */
function handlePublicUploadInspo_(d) {
  const b64 = String(d.imageBase64 || '');
  if (!b64 || b64.length > INSPO_MAX_BASE64_CHARS) return jsonResponse_({ status: 'error', message: 'bad_photo_size' });
  if (b64.indexOf('/9j/') !== 0 || !/^[A-Za-z0-9+\/]+={0,2}$/.test(b64)) {
    return jsonResponse_({ status: 'error', message: 'bad_photo' });
  }
  const cache = CacheService.getScriptCache();
  const hourKey = 'inspo_uploads_' + Math.floor(Date.now() / 3600000);
  const used = Number(cache.get(hourKey) || 0);
  if (used >= INSPO_MAX_UPLOADS_PER_HOUR) return jsonResponse_({ status: 'error', message: 'too_many_uploads' });
  cache.put(hourKey, String(used + 1), 3700);

  const saved = storeInspoPhotoBase64_(b64);
  if (saved.error) return jsonResponse_({ status: 'error', message: saved.error });
  return jsonResponse_({ status: 'success', photoId: saved.photoId });
}

/**
 * Owner: store one inspo pic sent directly to Roni (e.g. via DM/text when the
 * client forgot to attach it on the booking form). Admin-secret gated, so it
 * isn't subject to the public anonymous hourly upload cap.
 */
function handleOwnerUploadInspo(d) {
  const secret = PropertiesService.getScriptProperties().getProperty('BOOKING_ADMIN_SECRET');
  if (!secret || String(d.adminSecret || '').trim() !== String(secret).trim()) {
    return jsonResponse_({ status: 'error', message: 'unauthorized' });
  }
  const saved = storeInspoPhotoBase64_(d.imageBase64);
  if (saved.error) return jsonResponse_({ status: 'error', message: saved.error });
  return jsonResponse_({ status: 'success', photoId: saved.photoId });
}

/** Base64 JPEG for one photo id, or '' if it isn't there. */
function getInspoPhotoBase64_(photoId) {
  const sh = getCRMSpreadsheet().getSheetByName(INSPO_SHEET_NAME);
  if (!sh || sh.getLastRow() < 2) return '';
  const hit = sh.getRange(2, 1, sh.getLastRow() - 1, 1).createTextFinder(photoId).matchEntireCell(true).findNext();
  if (!hit) return '';
  return sh
    .getRange(hit.getRow(), 3, 1, Math.max(sh.getLastColumn() - 2, 1))
    .getValues()[0]
    .map(function (c) { return String(c || '').replace(/^~/, ''); })
    .join('');
}

function handleOwnerGetInspoPhoto(d) {
  const secret = PropertiesService.getScriptProperties().getProperty('BOOKING_ADMIN_SECRET');
  if (!secret || String(d.adminSecret || '').trim() !== String(secret).trim()) {
    return jsonResponse_({ status: 'error', message: 'unauthorized' });
  }
  const id = sanitizeInspoPhotoIds_([d.photoId])[0];
  const b64 = id ? getInspoPhotoBase64_(id) : '';
  if (!b64) return jsonResponse_({ status: 'error', message: 'not_found' });
  return jsonResponse_({ status: 'success', imageBase64: b64 });
}

/** Put the photos into an outgoing owner email. The email still sends if a photo can't be read. */
function attachInspoPhotosToEmail_(msg, photoIds) {
  const images = {};
  let html = '';
  sanitizeInspoPhotoIds_(photoIds).forEach(function (id, i) {
    try {
      const b64 = getInspoPhotoBase64_(id);
      if (!b64) return;
      const key = 'inspo' + (i + 1);
      images[key] = Utilities.newBlob(Utilities.base64Decode(b64), 'image/jpeg', key + '.jpg');
      html += '<img src="cid:' + key + '" alt="Inspo pic ' + (i + 1) + '" style="display:block;width:100%;max-width:400px;height:auto;border-radius:8px;margin-top:8px;">';
    } catch (e) {
      Logger.log('attachInspoPhotosToEmail_ skipped ' + id + ': ' + e);
    }
  });
  const block = html
    ? '<div style="margin:12px 0 0 0;padding-top:12px;border-top:1px solid #e8e8e8;"><strong>Inspo:</strong>' + html + '</div>'
    : '<p style="margin:12px 0 0 0;"><strong>Inspo:</strong> photo attached, open the app to see it.</p>';
  msg.htmlBody = String(msg.htmlBody).split(INSPO_EMAIL_PLACEHOLDER).join(block);
  if (html) msg.inlineImages = images;
}

/** Daily: drop photos no live booking points to (appointment archived, or never submitted). */
function purgeOldInspoPhotos_() {
  const ss = getCRMSpreadsheet();
  const sh = ss.getSheetByName(INSPO_SHEET_NAME);
  if (!sh || sh.getLastRow() < 2) return;
  const live = ss.getSheetByName(SHEET_NAME);
  if (!live) return;
  const inUse = Object.create(null);
  if (live.getLastRow() >= 2 && live.getMaxColumns() >= SHEET_COL_INSPO_PHOTOS) {
    live.getRange(2, SHEET_COL_INSPO_PHOTOS, live.getLastRow() - 1, 1).getValues().forEach(function (r) {
      sanitizeInspoPhotoIds_(r[0]).forEach(function (id) { inUse[id] = true; });
    });
  }
  const cutoff = Date.now() - INSPO_KEEP_UNLINKED_DAYS * 86400000;
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues();
  for (let i = rows.length - 1; i >= 0; i--) {
    const created = rows[i][1] instanceof Date ? rows[i][1].getTime() : NaN;
    if (!inUse[String(rows[i][0])] && created < cutoff) sh.deleteRow(i + 2);
  }
}

function sanitizeOwnerDeclineReason_(raw) {
  let t = String(raw == null ? '' : raw).replace(/\r\n/g, '\n').replace(/\r/g, '\n');
  t = t.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g, '');
  t = t.trim();
  if (t.length > 1500) t = t.substring(0, 1500);
  return t;
}

function formatSheetDateForEmail(value) {
  if (value === null || value === undefined || value === '') return '';
  if (value instanceof Date) {
    return Utilities.formatDate(value, Session.getScriptTimeZone(), 'EEEE, MMMM d, yyyy');
  }
  const s = String(value).trim().split('T')[0].split(' ')[0];
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) {
    const noon = parseYmdAndTimeLocal_(s, '12:00:00');
    if (!isNaN(noon.getTime())) {
      return Utilities.formatDate(noon, Session.getScriptTimeZone(), 'EEEE, MMMM d, yyyy');
    }
  }
  return String(value).trim();
}

function formatSheetTimeForEmail(value) {
  if (value === null || value === undefined || value === '') return '';
  if (value instanceof Date) {
    return Utilities.formatDate(value, Session.getScriptTimeZone(), 'h:mm a');
  }
  return String(value).trim();
}

function normalizeBulletSeparators_(serviceBlob) {
  return String(serviceBlob == null ? '' : serviceBlob)
    .replace(/\u2022/g, '\u00B7')
    .replace(/\r\n/g, '\n')
    .replace(/\s*\|\s*/g, ' \u00B7 ');
}

function splitServiceSegments_(serviceBlob) {
  const s = normalizeBulletSeparators_(serviceBlob).trim();
  if (!s) return [];
  return s
    .split(/\s*[,，]\s*|\s*·\s*/)
    .map(function (p) {
      return String(p).trim();
    })
    .filter(function (p) {
      return p.length > 0;
    });
}

function isDesignTierOrSoakoffSegment_(segment) {
  const t = String(segment || '').trim();
  if (!t) return true;
  const low = t.toLowerCase();
  if (low.indexOf('foreign soak-off') >= 0 || low.indexOf('foreign removal') >= 0) return true;
  if (low.indexOf('gel x removal') >= 0) return true;
  if (/^tier\s*\d+/i.test(t)) return true;
  return false;
}

function baseServiceLabelForCalendar_(serviceBlob) {
  const segments = splitServiceSegments_(serviceBlob);
  const bases = segments.filter(function (p) {
    return !isDesignTierOrSoakoffSegment_(p);
  });
  if (bases.length > 0) return bases.join(' + ');
  if (segments.length > 0) return segments.join(' + ');
  return '';
}

function humanizeCalendarServiceWords_(s) {
  const t = String(s == null ? '' : s).trim();
  if (!t) return '';
  return t
    .split(/\s*\+\s*/)
    .map(function (seg) {
      return seg
        .trim()
        .split(/\s+/)
        .map(function (w) {
          if (!w) return w;
          return w.charAt(0).toUpperCase() + w.slice(1).toLowerCase();
        })
        .join(' ');
    })
    .filter(function (x) {
      return x.length > 0;
    })
    .join(' + ');
}

function calendarLocationFromTimeAndService_(timeDisplay, serviceBlob) {
  const time = String(timeDisplay == null ? '' : timeDisplay).trim();
  const base = humanizeCalendarServiceWords_(baseServiceLabelForCalendar_(serviceBlob));
  if (time && base) return time + ' ' + base;
  if (time) return time;
  return base;
}

function applyBookingLocationToEvent_(ev, timeDisplay, serviceBlob) {
  if (!ev || typeof ev.setLocation !== 'function') return;
  const svcNorm = normalizeBulletSeparators_(serviceBlob);
  let loc = calendarLocationFromTimeAndService_(timeDisplay, svcNorm);
  const t = String(timeDisplay == null ? '' : timeDisplay).trim();
  const raw = String(svcNorm || '').trim();
  if (!loc) {
    if (t && raw) loc = t + ' ' + raw.substring(0, 140);
    else if (raw) loc = raw.substring(0, 200);
    else if (t) loc = t;
  }
  if (loc) ev.setLocation(String(loc).substring(0, 200));
  if (typeof ev.getLocation === 'function' && raw) {
    const check = String(ev.getLocation() || '').trim();
    if (!check || /^studio$/i.test(check)) {
      let rescue = calendarLocationFromTimeAndService_(t, svcNorm);
      if (!rescue || /^studio$/i.test(String(rescue).trim())) {
        rescue = (t ? t + ' ' : '') + raw.substring(0, 140);
      }
      if (String(rescue).trim() && !/^studio$/i.test(String(rescue).trim())) {
        ev.setLocation(String(rescue).trim().substring(0, 200));
      }
    }
  }
}

function emailDetailRow(label, value) {
  const v = escapeHtml(value || '—');
  const l = escapeHtml(label);
  return '<tr><td style="padding:10px 0;border-bottom:1px solid #eee;vertical-align:top;width:100px;"><span style="color:#666;font-size:12px;text-transform:uppercase;letter-spacing:0.06em;">' + l + '</span></td><td style="padding:10px 0;border-bottom:1px solid #eee;color:#1a1a1a;font-size:17px;font-weight:500;">' + v + '</td></tr>';
}

function htmlPage(title, bodyHtml) {
  const html = '<!DOCTYPE html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>' + escapeHtml(title) + '</title></head><body style="font-family:system-ui,sans-serif;text-align:center;padding:2rem;line-height:1.5;">' + bodyHtml + '</body></html>';
  return ContentService.createTextOutput(html).setMimeType(ContentService.MimeType.HTML);
}

function buildBookingActionUrl(queryString) {
  const base = BOOKING_ACTION_HTML_BASE || SCRIPT_URL;
  if (base.indexOf('?') >= 0) return base + '&' + queryString;
  return base + '?' + queryString;
}

function getCRMSpreadsheet() {
  try {
    return SpreadsheetApp.openById(SPREADSHEET_ID);
  } catch (e) {
    return SpreadsheetApp.getActiveSpreadsheet();
  }
}

function clampDurationMinutes_(n) {
  const x = Number(n);
  if (isNaN(x)) return 60;
  return Math.max(15, Math.min(480, Math.round(x)));
}

/**
 * Rewrite the duration tokens in a calendar event description so the effective
 * duration (max of calendar length and the DurationMinutes token) reflects a new
 * value — required when SHORTENING, or effectiveDurationMinutesFromEvent_ would
 * keep returning the larger old token. Updates both the human "Duration: N
 * minutes" line and the machine "DurationMinutes: N" token (appending the latter
 * if absent).
 */
function withDurationInDescription_(description, durMin) {
  var d = String(description == null ? '' : description);
  if (/DurationMinutes:\s*\d+/i.test(d)) {
    d = d.replace(/DurationMinutes:\s*\d+/i, 'DurationMinutes: ' + durMin);
  } else {
    d = d + '\nDurationMinutes: ' + durMin;
  }
  if (/Duration:\s*\d+\s*minutes/i.test(d)) {
    d = d.replace(/Duration:\s*\d+\s*minutes/i, 'Duration: ' + durMin + ' minutes');
  }
  return d;
}

function maxPublicBookingDateYmd_() {
  const tz = Session.getScriptTimeZone();
  const todayStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const p = todayStr.split('-');
  var cal = new Date(parseInt(p[0], 10), parseInt(p[1], 10) - 1, parseInt(p[2], 10), 12, 0, 0);
  cal.setMonth(cal.getMonth() + 1);
  return Utilities.formatDate(cal, tz, 'yyyy-MM-dd');
}

function isDateInPublicBookingWindow_(yyyyMmDd) {
  const raw = String(yyyyMmDd == null ? '' : yyyyMmDd).trim().split('T')[0].split(' ')[0];
  const m = raw.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return false;
  const maxD = maxPublicBookingDateYmd_();
  return raw <= maxD;
}

function minPublicBookingLeadDateYmd_() {
  const tz = Session.getScriptTimeZone();
  const todayStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const p = todayStr.split('-');
  var cal = new Date(parseInt(p[0], 10), parseInt(p[1], 10) - 1, parseInt(p[2], 10), 12, 0, 0);
  cal.setDate(cal.getDate() + 2);
  return Utilities.formatDate(cal, tz, 'yyyy-MM-dd');
}

function isDateMeetingBookingLeadTime_(yyyyMmDd) {
  const s = String(yyyyMmDd == null ? '' : yyyyMmDd).trim().split('T')[0].split(' ')[0];
  if (!/^\d{4}-\d{2}-\d{2}$/.test(s)) return false;
  return s >= minPublicBookingLeadDateYmd_();
}

function parseDurationMinutesFromDescription_(description) {
  if (!description) return 0;
  const m = String(description).match(/DurationMinutes:\s*(\d+)/i);
  if (!m) return 0;
  const v = parseInt(m[1], 10);
  return isNaN(v) ? 0 : v;
}

function effectiveDurationMinutesFromEvent_(ev) {
  const durMs = ev.getEndTime().getTime() - ev.getStartTime().getTime();
  const fromCal = Math.round(durMs / 60000);
  const fromDesc = parseDurationMinutesFromDescription_(ev.getDescription());
  return Math.max(30, Math.max(fromCal, fromDesc));
}

function syncSheetDateToYyyyMmDd_(value) {
  const tz = Session.getScriptTimeZone();
  if (value instanceof Date) return Utilities.formatDate(value, tz, 'yyyy-MM-dd');
  const s = String(value == null ? '' : value).trim();
  if (!s) return '';
  const parsed = new Date(s);
  if (!isNaN(parsed.getTime())) return Utilities.formatDate(parsed, tz, 'yyyy-MM-dd');
  return s.split('T')[0].split(' ')[0];
}

function normalizeTimeToken_(t) {
  return String(t == null ? '' : t).trim().replace(/\u00a0/g, ' ').replace(/\s+/g, '').toLowerCase();
}

function normalizeSheetStatus_(raw) {
  return String(raw == null ? '' : raw).trim().replace(/\s+/g, ' ').toUpperCase();
}

function calendarApiEventStatus_(eventId) {
  const want = String(eventId || '').trim();
  if (!want) return 'gone';
  try {
    if (typeof Calendar === 'undefined' || !Calendar.Events || typeof Calendar.Events.get !== 'function') return 'unknown';
  } catch (e) {
    return 'unknown';
  }
  try {
    const apiEv = Calendar.Events.get(CALENDAR_ID, want);
    if (!apiEv) return 'gone';
    if (apiEv.status === 'cancelled') return 'gone';
    return 'active';
  } catch (err) {
    const msg = String(err.message || err).toLowerCase();
    if (msg.indexOf('not found') >= 0 || msg.indexOf('404') >= 0 || msg.indexOf('requested entity was not found') >= 0) {
      return 'gone';
    }
    return 'unknown';
  }
}

function normalizeCalendarEventIdForCompare_(rawId) {
  var s = '';
  if (rawId != null) s = String(rawId);
  s = s.trim().toLowerCase();
  if (s.endsWith('@google.com')) s = s.slice(0, -'@google.com'.length);
  return s;
}

function calendarEventIdsMatch_(idA, idB) {
  const a = normalizeCalendarEventIdForCompare_(idA);
  const b = normalizeCalendarEventIdForCompare_(idB);
  if (!a || !b) return false;
  if (a === b) return true;
  if (b.length > a.length && b.slice(0, a.length + 1) === a + '_') return true;
  if (a.length > b.length && a.slice(0, b.length + 1) === b + '_') return true;
  return false;
}

/** Calendars the admin app creates events on: client work, then owner blocks. */
function appCalendarIds_() {
  return [CALENDAR_ID, BLOCKS_CALENDAR_ID];
}

/**
 * Find an event by id across every calendar the app writes to. Client
 * appointments live on CALENDAR_ID; owner time blocks live on
 * BLOCKS_CALENDAR_ID (see that constant for why they're separate). Returns the
 * event, or null if it isn't on either.
 */
function getEventByIdAnyCalendar_(eventId) {
  const want = String(eventId || '').trim();
  if (!want) return null;
  const ids = appCalendarIds_();
  for (var i = 0; i < ids.length; i++) {
    const cid = String(ids[i] == null ? '' : ids[i]).trim();
    if (!cid) continue;
    try {
      const cal = CalendarApp.getCalendarById(cid);
      if (!cal) continue;
      const ev = cal.getEventById(want);
      if (ev) return ev;
    } catch (err) {
      // Not on this calendar (or unreadable) — try the next one.
    }
  }
  return null;
}

function getActiveBookingEvent_(calendar, eventId, sheetStartHint) {
  const want = String(eventId || '').trim();
  if (!want) return null;
  let ev = null;
  try {
    ev = calendar.getEventById(want);
  } catch (err) {
    ev = null;
  }
  const api = calendarApiEventStatus_(want);
  if (api === 'active') {
    if (ev) return ev;
    Logger.log('getActiveBookingEvent_: Calendar API active but CalendarApp.getEventById returned null; id=' + String(want).substring(0, 56));
    return null;
  }
  if (api === 'gone' && !ev) return null;
  if (!ev) return null;
  if (api === 'unknown') {
    Logger.log(
      'getActiveBookingEvent_: API unknown - trusting getEventById (skip expensive listing verification). id=' +
        String(want).substring(0, 48)
    );
    return ev;
  }
  if (api === 'gone') {
    Logger.log('getActiveBookingEvent_: API reports gone/not found but CalendarApp has event; verifying with getEvents. id=' + String(want).substring(0, 56));
  }

  function listedInRange_(from, to) {
    try {
      const listed = calendar.getEvents(from, to);
      for (let i = 0; i < listed.length; i++) {
        if (calendarEventIdsMatch_(listed[i].getId(), want)) return true;
      }
    } catch (err2) {
      return false;
    }
    return false;
  }

  const center = ev.getStartTime();
  const hints = [];
  if (center && !isNaN(center.getTime())) hints.push(center);
  if (sheetStartHint && !isNaN(sheetStartHint.getTime())) hints.push(sheetStartHint);
  for (let hi = 0; hi < hints.length; hi++) {
    const c = hints[hi];
    let from = new Date(c.getTime() - 120 * 86400000);
    let to = new Date(c.getTime() + 120 * 86400000);
    if (listedInRange_(from, to)) return ev;
  }
  if (center && !isNaN(center.getTime())) {
    const from = new Date(center.getTime() - 400 * 86400000);
    const to = new Date(center.getTime() + 400 * 86400000);
    if (listedInRange_(from, to)) return ev;
  }
  Logger.log('getActiveBookingEvent_: getEventById ok but ID not found in getEvents listing. id=' + String(want).substring(0, 56));
  return null;
}

function appointmentRowStartMs_(dateVal, timeVal) {
  const ymd = syncSheetDateToYyyyMmDd_(dateVal);
  if (!ymd || !/^\d{4}-\d{2}-\d{2}$/.test(ymd)) return NaN;
  const timeDisp = formatSheetTimeForEmail(timeVal);
  if (!timeDisp) return NaN;
  const d = parseYmdAndTimeLocal_(ymd, convertTo24Hour(timeDisp));
  if (isNaN(d.getTime())) return NaN;
  return d.getTime();
}

/**
 * True when an appointment's start has already passed. Client-facing emails are
 * suppressed for actions on such "old" appointments — the owner often tidies up
 * past bookings (cancel / reschedule / edit) and the client shouldn't be emailed
 * about an appointment that's already over. Unknown/invalid start -> false (don't
 * suppress, so legitimate future emails always send). Matches the existing
 * `apptAlreadyPassed` check used by the calendar sync.
 */
function appointmentStartPassed_(startMs) {
  return startMs != null && !isNaN(startMs) && startMs < Date.now();
}
function appointmentRowPassed_(dateVal, timeVal) {
  return appointmentStartPassed_(appointmentRowStartMs_(dateVal, timeVal));
}

function isCalendarToSheetSyncPaused_() {
  var v = String(PropertiesService.getScriptProperties().getProperty(PROP_DISABLE_CALENDAR_SYNC) || '').trim().toLowerCase();
  return v === '1' || v === 'true' || v === 'yes';
}

function pauseCalendarToSheetSync() {
  PropertiesService.getScriptProperties().setProperty(PROP_DISABLE_CALENDAR_SYNC, '1');
  Logger.log('Calendar->sheet LIVE sync is PAUSED. Triggers will no-op until resumeCalendarToSheetSync(). Dry run still runs.');
}

function resumeCalendarToSheetSync() {
  PropertiesService.getScriptProperties().deleteProperty(PROP_DISABLE_CALENDAR_SYNC);
  Logger.log('Calendar->sheet live sync RESUMED.');
}

function tokenMatches(stored, provided) {
  if (stored === undefined || stored === null || provided === undefined || provided === null) return false;
  return String(stored).trim() === String(provided).trim();
}

function defaultWorkHoursObject_() {
  return { '1': { start: 11, end: 18 }, '2': { start: 11, end: 18 }, '3': { start: 9, end: 16 }, '5': { start: 9, end: 16 } };
}

function sheetCellToScheduleKey_(raw) {
  if (raw instanceof Date && !isNaN(raw.getTime())) {
    // Column A holds BOTH day-of-week numbers (0-6) and yyyy-MM-dd override keys,
    // so a cell that once held a date keeps date formatting. A day-of-week
    // written into such a cell is stored as a Sheets serial and reads back as a
    // Date near the 1899-12-30 epoch — Saturday (6) becomes 1900-01-05. Recover
    // the day number instead of inventing a bogus 1900 "date override", which is
    // what silently dropped whole weekdays from the weekly schedule.
    if (raw.getFullYear() < 1910) {
      const serial = Math.round(
        (new Date(raw.getFullYear(), raw.getMonth(), raw.getDate()).getTime() - new Date(1899, 11, 30).getTime()) / 86400000
      );
      if (serial >= 0 && serial <= 6) return { kind: 'dow', dow: serial };
    }
    return { kind: 'date', ymd: Utilities.formatDate(raw, Session.getScriptTimeZone(), 'yyyy-MM-dd') };
  }
  const s = String(raw == null ? '' : raw).trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return { kind: 'date', ymd: s };
  const d = parseInt(s, 10);
  if (!isNaN(d) && d >= 0 && d <= 6) return { kind: 'dow', dow: d };
  return { kind: 'skip' };
}

function getWorkHoursFromSheet_() {
  try {
    const ss = getCRMSpreadsheet();
    const sh = ss.getSheetByName(HOURS_SHEET_NAME);
    if (!sh) return null;
    const data = sh.getDataRange().getValues();
    if (data.length < 2) return null;
    const weekly = {};
    const dateOverrides = {};
    for (let i = 1; i < data.length; i++) {
      const rawD = data[i][0];
      if (rawD === '' || rawD === null || rawD === undefined) continue;
      const st = Number(data[i][1]);
      const en = Number(data[i][2]);
      // Quarter-hour decimals (9.25 = 9:15) since 2026-11; whole hours before.
      if (!isFinite(st) || !isFinite(en) || !isQuarterHour_(st) || !isQuarterHour_(en)) continue;
      const key = sheetCellToScheduleKey_(rawD);
      if (key.kind === 'date' && st === 0 && en === 0) {
        dateOverrides[key.ymd] = { open: false };
        continue;
      }
      if (st < 0 || st > 23 || en < 1 || en > 24 || st >= en) continue;
      if (key.kind === 'dow') {
        const entry = { start: st, end: en };
        // Column D: anchor for a weekday that only runs every other week.
        const anchor = waitlistCellToYmd_(data[i][3]);
        if (anchor) {
          entry.everyOther = true;
          entry.biweeklyAnchor = anchor;
        }
        weekly[String(key.dow)] = entry;
      } else if (key.kind === 'date') dateOverrides[key.ymd] = { open: true, start: st, end: en };
    }
    if (!Object.keys(weekly).length && !Object.keys(dateOverrides).length) return null;
    return { weekly: weekly, dateOverrides: dateOverrides };
  } catch (err) {
    return null;
  }
}

/** How far ahead a biweekly rule is expanded into concrete closed dates. The
 *  public booking window is ~1 month, so a year is ample headroom. */
const BIWEEKLY_EXPAND_DAYS = 365;

/** Whole days between two yyyy-MM-dd, via local noon so DST can't shift it. */
function daysBetweenYmd_(aYmd, bYmd) {
  const a = parseYmdAndTimeLocal_(aYmd, '12:00:00');
  const b = parseYmdAndTimeLocal_(bYmd, '12:00:00');
  if (isNaN(a.getTime()) || isNaN(b.getTime())) return NaN;
  return Math.round((b.getTime() - a.getTime()) / 86400000);
}

/** Is `ymd` on an OPEN week for a biweekly day anchored at `anchorYmd`? */
function biweeklyDateIsOpen_(anchorYmd, ymd) {
  const days = daysBetweenYmd_(anchorYmd, ymd);
  if (isNaN(days)) return true; // unreadable anchor: fail open rather than shut her week
  const weeks = Math.round(days / 7);
  return (((weeks % 2) + 2) % 2) === 0;
}

/**
 * Studio hours as the app and website consume them.
 *
 * Biweekly weekdays are stored as a single rule (a day + an anchor week) but
 * EXPANDED here into ordinary `{open:false}` date overrides for the closed
 * weeks. That's deliberate: every consumer — the website calendar,
 * isBookingWithinStudioHours_, the app grid — already honours date overrides,
 * so an alternating schedule needs no changes anywhere downstream. Expanding on
 * every read (rather than storing the dates) means it never silently expires.
 *
 * Explicit overrides she set by hand always win over generated ones.
 */
function getWorkHoursPayload_() {
  const fromSheet = getWorkHoursFromSheet_();
  const weekly = fromSheet ? fromSheet.weekly : defaultWorkHoursObject_();
  const dateOverrides = fromSheet && fromSheet.dateOverrides ? fromSheet.dateOverrides : {};

  const tz = Session.getScriptTimeZone();
  const todayYmd = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  for (const dowKey of Object.keys(weekly)) {
    const entry = weekly[dowKey];
    if (!entry || !entry.everyOther || !entry.biweeklyAnchor) continue;
    const dow = parseInt(dowKey, 10);
    if (isNaN(dow)) continue;
    // Walk from today to the horizon, stamping the closed weeks of this weekday.
    const cursor = parseYmdAndTimeLocal_(todayYmd, '12:00:00');
    for (var step = 0; step <= BIWEEKLY_EXPAND_DAYS; step++) {
      const day = new Date(cursor.getFullYear(), cursor.getMonth(), cursor.getDate() + step, 12, 0, 0);
      if (day.getDay() !== dow) continue;
      const ymd = Utilities.formatDate(day, tz, 'yyyy-MM-dd');
      if (biweeklyDateIsOpen_(entry.biweeklyAnchor, ymd)) continue;
      const existing = dateOverrides[ymd];
      // Special hours she deliberately set on a closed week still win.
      if (existing && existing.open !== false) continue;
      // `auto` marks a closure the alternating rule already implies, so the app
      // can keep it out of her "closed dates" list — those are a given, and
      // listing 26 of them buries the handful she actually chose. Crucially it
      // also stops the app saving them back as hand-set rows, which would bake
      // the pattern in and leave stale closures behind if she ever shifts it.
      // Applied to matching rows already in the sheet too, so any that were
      // baked in before this existed get cleaned up on the next save.
      dateOverrides[ymd] = { open: false, auto: true };
    }
  }
  return { weekly: weekly, dateOverrides: dateOverrides };
}
/**
 * Merge guide
 * 1. Add the new constants and helper functions from this file near the top of your Apps Script.
 * 2. Replace the matching functions in your existing script with the versions in this file.
 * 3. Deploy a new /exec version after pasting.
 *
 * Goals of this patch:
 * - Keep the normal sheet / calendar / email behavior.
 * - Stop web requests from waiting 15s-120s on script locks.
 * - Make owner "Accept" use a fast GET page plus a retried POST action.
 * - Cache the public availability feeds briefly and only scan the real booking window.
 */

const WEB_ACTION_LOCK_TIMEOUT_MS = 5000;
const OWNER_ACCEPT_LOCK_TIMEOUT_MS = 8000;
const SYNC_LOCK_TIMEOUT_MS = 5000;
const PUBLIC_BUSY_CACHE_TTL_SECONDS = 30;
const WORK_HOURS_CACHE_TTL_SECONDS = 60;
const SYNC_PAST_CONFIRMED_LOOKBACK_DAYS = 1;
const PROP_SYNC_SUPPRESS_UNTIL_MS = 'SYNC_SUPPRESS_UNTIL_MS';
const INTERNAL_CALENDAR_SYNC_SUPPRESS_MS = 15000;
const SYNC_TIME_BUDGET_MS = 12000;
const SYNC_DRY_RUN_TIME_BUDGET_MS = 20000;

function jsonResponse_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function markInternalCalendarMutation_() {
  try {
    const untilMs = Date.now() + INTERNAL_CALENDAR_SYNC_SUPPRESS_MS;
    PropertiesService.getScriptProperties().setProperty(PROP_SYNC_SUPPRESS_UNTIL_MS, String(untilMs));
  } catch (err) {
    Logger.log('markInternalCalendarMutation_: ' + err);
  }
}

function isInternalCalendarSyncSuppressedNow_() {
  try {
    const raw = String(PropertiesService.getScriptProperties().getProperty(PROP_SYNC_SUPPRESS_UNTIL_MS) || '').trim();
    if (!raw) return false;
    const untilMs = parseInt(raw, 10);
    if (!isFinite(untilMs) || untilMs <= 0) {
      PropertiesService.getScriptProperties().deleteProperty(PROP_SYNC_SUPPRESS_UNTIL_MS);
      return false;
    }
    if (Date.now() >= untilMs) {
      PropertiesService.getScriptProperties().deleteProperty(PROP_SYNC_SUPPRESS_UNTIL_MS);
      return false;
    }
    return true;
  } catch (err) {
    Logger.log('isInternalCalendarSyncSuppressedNow_: ' + err);
    return false;
  }
}

function clearBookingEndpointCaches_() {
  try {
    CacheService.getScriptCache().removeAll([
      'booking:workHours:v1',
      'booking:busy:v2:-',
    ]);
  } catch (err) {
    Logger.log('clearBookingEndpointCaches_: ' + err);
  }
}

function cachedWorkHoursPayloadJson_() {
  const cache = CacheService.getScriptCache();
  const key = 'booking:workHours:v1';
  const hit = cache.get(key);
  if (hit) return hit;
  const json = JSON.stringify(getWorkHoursPayload_());
  cache.put(key, json, WORK_HOURS_CACHE_TTL_SECONDS);
  return json;
}

function publicBusyRangeEnd_() {
  const maxYmd = maxPublicBookingDateYmd_();
  const lastBookable = parseYmdAndTimeLocal_(maxYmd, '12:00:00');
  if (isNaN(lastBookable.getTime())) {
    const fallback = new Date();
    fallback.setMonth(fallback.getMonth() + 1);
    return fallback;
  }
  return new Date(
    lastBookable.getFullYear(),
    lastBookable.getMonth(),
    lastBookable.getDate() + 1,
    0,
    0,
    0
  );
}

function buildPublicBusyArray_(ignoreEventId) {
  const busCal = CalendarApp.getCalendarById(CALENDAR_ID);
  const perCal = CalendarApp.getCalendarById(PERSONAL_CALENDAR_ID);
  // Owner time blocks live here, so this MUST be part of the public busy feed
  // or clients could book straight over her blocked time.
  const blkCal = CalendarApp.getCalendarById(BLOCKS_CALENDAR_ID);
  const now = new Date();
  const rangeEnd = publicBusyRangeEnd_();
  const ignore = String(ignoreEventId || '').trim();
  const allBusy = [];

  function pushBusy_(cal) {
    if (!cal) return;
    cal.getEvents(now, rangeEnd).forEach(function (v) {
      if (ignore && String(v.getId()) === ignore) return;
      if (v.isAllDayEvent()) return; // all-day reminders/holidays don't block bookings (greys out the whole day otherwise)
      allBusy.push({
        start: v.getStartTime().toISOString(),
        end: v.getEndTime().toISOString(),
      });
    });
  }

  pushBusy_(busCal);
  pushBusy_(perCal);
  pushBusy_(blkCal);
  return allBusy;
}

function cachedPublicBusyJson_(ignoreEventId) {
  const ignore = String(ignoreEventId || '').trim();
  if (ignore) {
    return JSON.stringify(buildPublicBusyArray_(ignore));
  }
  const cache = CacheService.getScriptCache();
  const key = 'booking:busy:v2:-';
  const hit = cache.get(key);
  if (hit) return hit;
  const json = JSON.stringify(buildPublicBusyArray_(''));
  cache.put(key, json, PUBLIC_BUSY_CACHE_TTL_SECONDS);
  return json;
}

function handleWorkHoursGet_(e) {
  const callback = e.parameter.callback;
  const json = cachedWorkHoursPayloadJson_();
  if (callback) {
    return ContentService.createTextOutput(callback + '(' + json + ')').setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

function handlePublicBusyFeedGet_(e) {
  const callback = e.parameter.callback;
  const ignoreEventId = e.parameter.ignoreEventId ? String(e.parameter.ignoreEventId) : '';
  const json = cachedPublicBusyJson_(ignoreEventId);
  return ContentService.createTextOutput(callback ? callback + '(' + json + ')' : json).setMimeType(
    callback ? ContentService.MimeType.JAVASCRIPT : ContentService.MimeType.JSON
  );
}

function ownerAcceptProcessingPage_(eventId, token) {
  const eventIdJson = JSON.stringify(String(eventId || ''));
  const tokenJson = JSON.stringify(String(token || ''));
  const bodyHtml = `
    <div style="max-width:480px;margin:0 auto;">
      <h2 style="font-weight:600;margin:0 0 12px 0;">Approving request</h2>
      <p style="color:#555;margin:0 0 20px 0;">Please keep this page open while we update the booking, calendar, and client email.</p>
      <div id="msg" style="padding:16px;border:1px solid #eee;border-radius:12px;background:#fafafa;">Working...</div>
    </div>
    <script>
      (function () {
        var eventId = ${eventIdJson};
        var token = ${tokenJson};
        var msg = document.getElementById('msg');

        function setBox(kind, text) {
          var styles = {
            info: 'background:#fafafa;border:1px solid #eee;color:#222;',
            ok: 'background:rgba(100,140,100,0.12);border:1px solid rgba(100,140,100,0.25);color:#2d5a2d;',
            err: 'background:rgba(183,94,122,0.10);border:1px solid rgba(183,94,122,0.25);color:#8b3a52;'
          };
          msg.style.cssText = 'padding:16px;border-radius:12px;' + (styles[kind] || styles.info);
          msg.textContent = text;
        }

        function friendly(code, warning) {
          if (warning === 'email_failed') {
            return 'The request was accepted and the calendar was updated, but the confirmation email could not be sent automatically. Please contact the client manually.';
          }
          if (code === 'already_proposed') {
            return 'You already suggested a different time for this request. Wait for the client to respond, or decline the request instead.';
          }
          if (code === 'already_handled') {
            return 'This request was already approved or declined.';
          }
          if (code === 'invalid_token') {
            return 'This approval link is invalid or expired. Open the latest booking request email and try again.';
          }
          if (code === 'not_found') {
            return 'We could not find this request. It may already have been removed.';
          }
          if (code === 'event_missing') {
            return 'Google Calendar no longer has this pending hold. Refresh your booking sheet before trying again.';
          }
          if (code === 'server_busy') {
            return 'The booking system is busy right now. Retrying automatically in 8 seconds...';
          }
          return 'Something went wrong. Please try again in a moment.';
        }

        function submitOwnerAccept(attempt) {
          var n = typeof attempt === 'number' ? attempt : 0;
          setBox('info', n > 0 ? 'Retrying approval... (attempt ' + (n + 1) + ' of 6)' : 'Approving request...');
          fetch(window.location.origin + '/api/booking', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({
              ownerAcceptBooking: true,
              eventId: eventId,
              ownerToken: token
            })
          })
            .then(function (r) {
              return r.text().then(function (t) {
                var j = {};
                try {
                  j = JSON.parse(String(t || '').trim().replace(/^\\uFEFF/, ''));
                } catch (e) {
                  j = { _parseError: true, _raw: t };
                }
                return { ok: r.ok, status: r.status, j: j };
              });
            })
            .then(function (x) {
              var status = x.j && x.j.status;
              var warning = x.j && x.j.warning;
              if (x.ok && status === 'success') {
                setBox('ok', friendly('', warning) || 'Request accepted. The client has been notified.');
                if (warning !== 'email_failed') {
                  setBox('ok', 'Request accepted. The client has been notified.');
                }
                return;
              }
              var code = (x.j && x.j.message) || '';
              if (code === 'server_busy' && n < 5) {
                setBox('info', friendly(code) + ' (attempt ' + (n + 1) + ' of 6)');
                window.setTimeout(function () {
                  submitOwnerAccept(n + 1);
                }, 8000);
                return;
              }
              setBox('err', friendly(code));
            })
            .catch(function () {
              if (n < 2) {
                setBox('info', 'Connection was interrupted. Retrying automatically...');
                window.setTimeout(function () {
                  submitOwnerAccept(n + 1);
                }, 5000);
                return;
              }
              setBox(
                'err',
                'We could not reach the booking server. If the client still received the confirmation email, the approval may already have succeeded, so please check the sheet before trying again.'
              );
            });
        }

        submitOwnerAccept(0);
      })();
    </script>
  `;
  return htmlPage('Approve request', bodyHtml);
}

function handleOwnerActionGet_(e) {
  const action = String(e.parameter.action || '').trim();
  const eventId = String(e.parameter.eventId || '').trim();
  const token = String(e.parameter.token || '').trim();

  if (!eventId || !token) {
    return htmlPage(
      'Invalid link',
      '<h2>Invalid link</h2><p>This approval link is incomplete. Open the message from your latest booking email.</p>'
    );
  }

  if (action === 'reject') {
    const rb = String(OWNER_REJECT_PAGE_BASE || '').trim();
    if (rb) {
      const sep = rb.indexOf('?') >= 0 ? '&' : '?';
      const target =
        rb +
        sep +
        'eventId=' +
        encodeURIComponent(eventId) +
        '&token=' +
        encodeURIComponent(token);
      const html =
        '<!DOCTYPE html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Decline request</title></head><body><p>Loading...</p><script>location.replace(' +
        JSON.stringify(target) +
        ');</script><p style="font-family:system-ui,sans-serif;text-align:center;padding:2rem"><a href=' +
        JSON.stringify(target) +
        '>Continue</a></p></body></html>';
      return ContentService.createTextOutput(html).setMimeType(ContentService.MimeType.HTML);
    }
    return htmlPage(
      'Decline unavailable',
      '<h2>Decline page not configured</h2><p>Please use the latest reject link from your booking email.</p>'
    );
  }

  if (action === 'accept') {
    return ownerAcceptProcessingPage_(eventId, token);
  }

  return htmlPage('Not supported', '<h2>Unsupported action</h2>');
}

function findBookingRowIndexByEventId_(sheet, eventId) {
  const want = String(eventId || '').trim();
  if (!sheet || !want) return -1;
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;

  try {
    const finder = sheet.getRange(2, 9, lastRow - 1, 1).createTextFinder(want).matchEntireCell(true);
    const match = finder.findNext();
    if (match) return match.getRow();
  } catch (err) {
    Logger.log('findBookingRowIndexByEventId_: text finder failed: ' + err);
  }

  try {
    const values = sheet.getRange(2, 9, lastRow - 1, 1).getValues();
    for (let i = 0; i < values.length; i++) {
      if (String(values[i][0] || '').trim() === want) return i + 2;
    }
  } catch (fallbackErr) {
    Logger.log('findBookingRowIndexByEventId_: fallback scan failed: ' + fallbackErr);
  }
  return -1;
}

function getBookingRowSnapshot_(sheet, rowIndex) {
  if (!sheet || rowIndex < 2) return null;
  const width = Math.max(SHEET_COL_OWNER_DECLINE_REASON, 15);
  const row = sheet.getRange(rowIndex, 1, 1, width).getValues()[0];
  return {
    rowIndex: rowIndex,
    clientName: row[1],
    phone: row[2],
    service: row[3],
    dateVal: row[4],
    timeStr: row[5],
    clientEmail: row[6],
    rowStatus: normalizeSheetStatus_(row[7]),
    eventId: String(row[8] || '').trim(),
    actionToken: String(row[9] || '').trim(),
  };
}

function handleOwnerAcceptBooking(d) {
  const eventId = String(d.eventId || '').trim();
  const token = String(d.ownerToken != null && d.ownerToken !== '' ? d.ownerToken : d.token || '').trim();
  if (!eventId || !token) {
    return jsonResponse_({ status: 'error', message: 'missing_fields' });
  }

  const ss = getCRMSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
  const rowIndex = findBookingRowIndexByEventId_(sheet, eventId);
  if (rowIndex < 0) {
    return jsonResponse_({ status: 'error', message: 'not_found' });
  }
  const snapshot = getBookingRowSnapshot_(sheet, rowIndex);
  if (!snapshot) {
    return jsonResponse_({ status: 'error', message: 'not_found' });
  }
  if (!tokenMatches(snapshot.actionToken, token)) {
    return jsonResponse_({ status: 'error', message: 'invalid_token' });
  }
  const clientName = String(snapshot.clientName || '').trim() || 'Client';
  const clientEmail = String(snapshot.clientEmail || '').trim();
  const service = snapshot.service;
  const dateVal = snapshot.dateVal;
  const timeStr = snapshot.timeStr;
  const rowStatus = snapshot.rowStatus;

  if (rowStatus === 'MOD_PROPOSED') {
    return jsonResponse_({ status: 'error', message: 'already_proposed' });
  }
  if (rowStatus !== 'PENDING') {
    return jsonResponse_({ status: 'error', message: 'already_handled' });
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(OWNER_ACCEPT_LOCK_TIMEOUT_MS)) {
    return jsonResponse_({ status: 'error', message: 'server_busy' });
  }

  try {
    const statusFresh = normalizeSheetStatus_(sheet.getRange(rowIndex, 8).getValue());
    if (statusFresh === 'MOD_PROPOSED') {
      return jsonResponse_({ status: 'error', message: 'already_proposed' });
    }
    if (statusFresh !== 'PENDING') {
      return jsonResponse_({ status: 'error', message: 'already_handled' });
    }

    const currentEventId = String(sheet.getRange(rowIndex, 9).getValue() || eventId).trim() || eventId;
    const cal = CalendarApp.getCalendarById(CALENDAR_ID);
    const ev = cal.getEventById(currentEventId);
    if (!ev) {
      Logger.log('owner accept: pending calendar event not found; not marking CONFIRMED (eventId=' + currentEventId + ')');
      return jsonResponse_({ status: 'error', message: 'event_missing' });
    }

    markInternalCalendarMutation_();
    const nEv = cal.createEvent(clientName, ev.getStartTime(), ev.getEndTime(), {
      description: ev.getDescription(),
    });
    applyBookingLocationToEvent_(
      nEv,
      Utilities.formatDate(nEv.getStartTime(), Session.getScriptTimeZone(), 'h:mm a'),
      service
    );

    sheet.getRange(rowIndex, 9).setValue(nEv.getId());
    sheet.getRange(rowIndex, 8).setValue('CONFIRMED');
    SpreadsheetApp.flush();

    try {
      ev.deleteEvent();
    } catch (deleteErr) {
      Logger.log('owner accept: could not delete pending hold after confirm: ' + deleteErr);
    }
  } finally {
    lock.releaseLock();
  }

  let warning = '';
  if (clientEmail && !appointmentRowPassed_(dateVal, timeStr)) {
    try {
      const neatD = formatSheetDateForEmail(dateVal);
      const neatTime = formatSheetTimeForEmail(timeStr);
      const acceptEmailHtml = getConfirmedEmailHtml(clientName, neatD, neatTime, service);
      MailApp.sendEmail({
        to: clientEmail,
        name: "Roni's Nail Studio",
        subject: "Appointment Confirmed: Roni's Nail Studio",
        htmlBody: acceptEmailHtml,
      });
    } catch (mailErr) {
      warning = 'email_failed';
      Logger.log('owner accept: confirmation email failed: ' + mailErr);
    }
  }

  return jsonResponse_({ status: 'success', warning: warning });
}

function handlePublicBookingPost_(d) {
  // Checked first so a blocked client gets the same reply whatever else is
  // wrong with the request, and never learns anything about the calendar.
  if (isClientBlocked_(d.phone, d.email)) {
    return jsonResponse_({ status: 'error', message: 'blocked' });
  }
  const formattedPhone = formatDashedPhone_(d.phone);
  if (!formattedPhone) {
    return jsonResponse_({ status: 'error', message: 'bad_phone' });
  }
  const pubDateStr = d.date ? String(d.date).split('T')[0].trim() : '';
  if (!pubDateStr || !/^\d{4}-\d{2}-\d{2}$/.test(pubDateStr)) {
    return jsonResponse_({ status: 'error', message: 'bad_date' });
  }
  if (!isDateInPublicBookingWindow_(pubDateStr)) {
    return jsonResponse_({ status: 'error', message: 'date_outside_booking_window' });
  }
  if (!isDateMeetingBookingLeadTime_(pubDateStr)) {
    return jsonResponse_({ status: 'error', message: 'date_too_soon' });
  }

  // Saturday hours are limited and held by a $50 deposit. The booking form makes
  // the client tick the acknowledgement before Submit unlocks, but this is money,
  // so it's enforced here too — a request that skips the form can't slip a
  // Saturday through unacknowledged.
  const isSaturdayBooking = isSaturdayYmd_(pubDateStr);
  if (isSaturdayBooking && d.saturdayDepositAck !== true) {
    return jsonResponse_({ status: 'error', message: 'saturday_deposit_ack_required' });
  }

  const timeTrim = String(d.time || '').trim();
  if (!timeTrim) {
    return jsonResponse_({ status: 'error', message: 'bad_time' });
  }

  const start = parseYmdAndTimeLocal_(pubDateStr, convertTo24Hour(timeTrim));
  if (isNaN(start.getTime())) {
    return jsonResponse_({ status: 'error', message: 'bad_datetime' });
  }

  const durMin = clampDurationMinutes_(d.durationMinutes);
  if (!isBookingWithinStudioHours_(start, durMin)) {
    return jsonResponse_({ status: 'error', message: 'invalid_day_or_time' });
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(WEB_ACTION_LOCK_TIMEOUT_MS)) {
    return jsonResponse_({ status: 'error', message: 'server_busy' });
  }

  try {
    const end = new Date(start.getTime() + durMin * 60000);
    if (slotOverlapsExistingCalendarEvents_(start, end, [])) {
      // Idempotent retry: if the only thing in the way is THIS client's own hold
      // from a submit that went through but timed out at the proxy, the booking
      // already exists — report success instead of bumping them to another time.
      if (findOwnPendingHold_(start, end, d.email, formattedPhone)) {
        return jsonResponse_({ status: 'success', deduped: true });
      }
      return jsonResponse_({ status: 'error', message: 'slot_unavailable' });
    }

    const actionToken = generateActionToken();
    const clientNotes = sanitizeClientNotes_(d.clientNotes);
    const inspoPhotoIds = sanitizeInspoPhotoIds_(d.inspoPhotoIds, INSPO_MAX_PER_BOOKING);
    const ss = getCRMSpreadsheet();
    const s = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
    const row = s.getLastRow() + 1;

    s.appendRow([
      new Date(),
      d.clientName,
      formattedPhone,
      d.service,
      pubDateStr,
      timeTrim,
      d.email,
      'PENDING',
      '',
      actionToken,
      '',
      '',
      '',
      '',
      clientNotes,
      '',
      '',
      inspoPhotoIds.join(','),
    ]);
    SpreadsheetApp.flush();

    const c = CalendarApp.getCalendarById(CALENDAR_ID);
    const desc =
      'Phone: ' +
      formattedPhone +
      '\nEmail: ' +
      d.email +
      '\nService: ' +
      d.service +
      '\nDurationMinutes: ' +
      durMin +
      (clientNotes ? '\nClient notes: ' + clientNotes : '') +
      (isSaturdayBooking ? '\nSaturday: $50 deposit required (acknowledged at booking)' : '');
    markInternalCalendarMutation_();
    const ev = c.createEvent('PENDING: ' + d.clientName, start, end, { description: desc });
    ev.setColor(PENDING_COLOR);

    const tz = Session.getScriptTimeZone();
    const neatTimeEmail = Utilities.formatDate(start, tz, 'h:mm a');
    applyBookingLocationToEvent_(ev, neatTimeEmail, d.service);
    s.getRange(row, 9).setValue(ev.getId());
    SpreadsheetApp.flush();
    clearBookingEndpointCaches_();

    const neatDate = Utilities.formatDate(start, tz, 'EEEE, MMMM d, yyyy');
    const requestHtml = getRequestEmailHtml(
      d.clientName,
      d.service,
      formattedPhone,
      d.email,
      neatDate,
      neatTimeEmail,
      ev.getId(),
      actionToken,
      clientNotes,
      isSaturdayBooking,
      inspoPhotoIds.length > 0
    );
    // The owner email + phone push are notifications, not part of securing the
    // slot — and MailApp plus the Expo HTTP call are the slowest steps here.
    // Running them inline pushed the response past the Netlify proxy's ~10s
    // ceiling, so the client got a 502 even though the booking was already saved.
    // Hand them to the one-time drain trigger (lands within ~a minute) and return
    // now that the sheet row + calendar hold are committed. The push carries the
    // request token so drainDeferredTasks_ can skip it if the 5-min backstop poll
    // already notified, and mark it notified so the poll won't double-send.
    enqueueDeferredTask_({
      kind: 'email',
      to: MY_EMAIL,
      subject: 'New Booking Request: ' + d.clientName,
      htmlBody: requestHtml,
      inspoPhotoIds: inspoPhotoIds,
    });
    enqueueDeferredTask_({
      kind: 'push',
      token: actionToken,
      title: 'New booking request',
      body: d.clientName + ' — ' + Utilities.formatDate(start, tz, 'EEE, MMM d') + ' at ' + neatTimeEmail,
    });
    ensureDeferredTrigger_();

    return jsonResponse_({ status: 'success' });
  } finally {
    lock.releaseLock();
  }
}

function syncCalendarToSpreadsheet() {
  drainOverdueDeferredTasks_(); // backstop for a deferred-email trigger that never fired
  if (isCalendarToSheetSyncPaused_()) {
    Logger.log(
      'syncCalendarToSpreadsheet: skipped (pause is ON - run resumeCalendarToSheetSync when safe, or was left on after restore)'
    );
    return;
  }
  if (isInternalCalendarSyncSuppressedNow_()) {
    Logger.log('syncCalendarToSpreadsheet: skipped (recent internal calendar mutation - avoiding self-trigger storm)');
    return;
  }
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(SYNC_LOCK_TIMEOUT_MS)) {
    Logger.log('syncCalendarToSpreadsheet: skipped (another action is running - avoids web timeouts and duplicate emails)');
    return;
  }
  try {
    syncCalendarToSpreadsheetBody_(false);
  } finally {
    lock.releaseLock();
  }
}

function syncCalendarToSpreadsheetDryRun() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(SYNC_LOCK_TIMEOUT_MS)) {
    Logger.log('syncCalendarToSpreadsheetDryRun: skipped (another sync or web action is running)');
    return;
  }
  try {
    syncCalendarToSpreadsheetBody_(true);
  } finally {
    lock.releaseLock();
  }
}

function syncCalendarToSpreadsheetBody_(dryRun) {
  dryRun = dryRun === true;
  const startedAtMs = Date.now();
  const timeBudgetMs = dryRun ? SYNC_DRY_RUN_TIME_BUDGET_MS : SYNC_TIME_BUDGET_MS;
  const tz = Session.getScriptTimeZone();
  const ss = getCRMSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
  const data = sheet.getDataRange().getValues();
  const calendar = CalendarApp.getCalendarById(CALENDAR_ID);
  const pastConfirmedCutoffMs = Date.now() - SYNC_PAST_CONFIRMED_LOOKBACK_DAYS * 86400000;
  let qualifying = 0;
  let stillOnCalendar = 0;
  let markedCancelled = 0;
  let timeUpdated = 0;
  let dryRunWouldEmailCancel = 0;
  let dryRunWouldEmailTimeUpdate = 0;
  let changedAvailability = false;

  Logger.log(
    'syncCalendarToSpreadsheet: START ' +
      (dryRun ? '[DRY RUN - no sheet/email/calendar edits] ' : '') +
      'sheet=' +
      SHEET_NAME +
      ' dataRows=' +
      (data.length - 1) +
      ' calendarId=' +
      CALENDAR_ID
  );

  for (let i = 1; i < data.length; i++) {
    if (Date.now() - startedAtMs > timeBudgetMs) {
      Logger.log(
        'syncCalendarToSpreadsheet: stopping early after ' +
          (Date.now() - startedAtMs) +
          ' ms to avoid long lock contention; rowsProcessed=' +
          (i - 1)
      );
      break;
    }
    try {
      const status = normalizeSheetStatus_(data[i][7]);
      const eventId = data[i][8];
      if (
        (status === 'CONFIRMED' || status === 'CLIENT_CONFIRMED' || status === 'PENDING' || status === 'MOD_PROPOSED') &&
        eventId &&
        String(eventId).indexOf('pending') < 0
      ) {
        qualifying++;
        const sheetStartMs = appointmentRowStartMs_(data[i][4], data[i][5]);
        if (
          (status === 'CONFIRMED' || status === 'CLIENT_CONFIRMED') &&
          !isNaN(sheetStartMs) &&
          sheetStartMs < pastConfirmedCutoffMs
        ) {
          continue;
        }

        const sheetStartHint = isNaN(sheetStartMs) ? null : new Date(sheetStartMs);
        let event = getActiveBookingEvent_(calendar, eventId, sheetStartHint);
        if (!event) {
          const statusFresh = normalizeSheetStatus_(sheet.getRange(i + 1, 8).getValue());
          if (statusFresh === 'CANCELLED') {
            Logger.log('syncCalendarToSpreadsheet: row ' + (i + 1) + ' already CANCELLED - skip (no duplicate email)');
            continue;
          }
          if (
            (status === 'PENDING' || status === 'MOD_PROPOSED') &&
            (statusFresh === 'CONFIRMED' || statusFresh === 'CLIENT_CONFIRMED')
          ) {
            Logger.log(
              'syncCalendarToSpreadsheet: row ' +
                (i + 1) +
                ' skip cancel - sheet moved to ' +
                statusFresh +
                ' during sync (snapshot was ' +
                status +
                ')'
            );
            continue;
          }
          const eventIdFresh = String(sheet.getRange(i + 1, 9).getValue() || '').trim();
          if (eventIdFresh && eventIdFresh !== String(eventId).trim()) {
            event = getActiveBookingEvent_(calendar, eventIdFresh, sheetStartHint);
            if (event) {
              Logger.log(
                'syncCalendarToSpreadsheet: row ' +
                  (i + 1) +
                  ' skip cancel - event id was updated mid-sync (new id still on calendar)'
              );
            }
          }
        }

        if (!event) {
          const apiStillActive = calendarApiEventStatus_(String(eventId).trim());
          if (apiStillActive === 'active') {
            Logger.log(
              'syncCalendarToSpreadsheet: row ' +
                (i + 1) +
                ' skip cancel - Calendar API still shows event active (CalendarApp lookup failed; avoid false mass-cancel)'
            );
            stillOnCalendar++;
            continue;
          }

          markedCancelled++;
          changedAvailability = true;
          const clientName = data[i][1];
          const clientEmail = data[i][6];
          const service = data[i][3];
          const neatD = formatSheetDateForEmail(data[i][4]);
          const neatTime = formatSheetTimeForEmail(data[i][5]);
          const startMs = sheetStartMs;
          const apptAlreadyPassed = !isNaN(startMs) && startMs < Date.now();

          Logger.log(
            (dryRun ? '[DRY RUN] ' : '') +
              'syncCalendarToSpreadsheet: row ' +
              (i + 1) +
              ' no active event -> ' +
              (dryRun ? 'WOULD set CANCELLED' : 'CANCELLED') +
              ' (status was ' +
              status +
              ') eventId=' +
              String(eventId).substring(0, 40) +
              '...'
          );

          if (dryRun) {
            if (clientEmail && !apptAlreadyPassed) {
              dryRunWouldEmailCancel++;
              Logger.log(
                '[DRY RUN] row ' +
                  (i + 1) +
                  ' WOULD send cancellation email to ' +
                  String(clientEmail) +
                  ' (not sent)'
              );
            } else if (clientEmail && apptAlreadyPassed) {
              Logger.log('[DRY RUN] row ' + (i + 1) + ' would set CANCELLED only; no email (appointment in the past)');
            } else {
              Logger.log('[DRY RUN] row ' + (i + 1) + ' would set CANCELLED; no client email on row');
            }
            continue;
          }

          sheet.getRange(i + 1, 8).setValue('CANCELLED');
          sheet.getRange(i + 1, 11).setValue('');
          SpreadsheetApp.flush();
          if (clientEmail && !apptAlreadyPassed) {
            const html = getCalendarDeletedClientEmailHtml(clientName, neatD, neatTime, service);
            MailApp.sendEmail({
              to: clientEmail,
              name: "Roni's Nail Studio",
              subject: 'Appointment Cancelled: Roni\'s Nail Studio',
              htmlBody: html,
            });
            Logger.log('syncCalendarToSpreadsheet: cancellation email sent for row ' + (i + 1) + ' eventId=' + eventId);
          } else if (clientEmail && apptAlreadyPassed) {
            Logger.log(
              'syncCalendarToSpreadsheet: row ' +
                (i + 1) +
                ' marked CANCELLED; no client email (appointment start already in the past)'
            );
          } else {
            Logger.log('syncCalendarToSpreadsheet: row ' + (i + 1) + ' event missing but no client email - no email sent');
          }
          continue;
        }

        stillOnCalendar++;
        const sheetDateYmd = syncSheetDateToYyyyMmDd_(data[i][4]);
        const sheetTimeNorm = normalizeTimeToken_(formatSheetTimeForEmail(data[i][5]));
        const calStart = event.getStartTime();
        const calDateYmd = Utilities.formatDate(calStart, tz, 'yyyy-MM-dd');
        const calTimeNorm = normalizeTimeToken_(Utilities.formatDate(calStart, tz, 'h:mm a'));

        if (calDateYmd !== sheetDateYmd || calTimeNorm !== sheetTimeNorm) {
          timeUpdated++;
          changedAvailability = true;
          const calTimeDisplay = Utilities.formatDate(calStart, tz, 'h:mm a');
          if (dryRun) {
            const clientEmailUp = data[i][6];
            if (clientEmailUp) dryRunWouldEmailTimeUpdate++;
            Logger.log(
              '[DRY RUN] row ' +
                (i + 1) +
                ' WOULD update sheet date/time from calendar to ' +
                calDateYmd +
                ' ' +
                calTimeDisplay +
                '; ' +
                (clientEmailUp ? 'WOULD email time-updated to ' + String(clientEmailUp) : 'no client email') +
                '; WOULD applyBookingLocationToEvent_ (not run)'
            );
            continue;
          }

          sheet.getRange(i + 1, 5).setValue(calStart);
          sheet.getRange(i + 1, 6).setValue(calTimeDisplay);
          sheet.getRange(i + 1, 11).setValue('');
          SpreadsheetApp.flush();
          const neatDate = Utilities.formatDate(calStart, tz, 'EEEE, MMMM d, yyyy');
          const clientEmail = data[i][6];
          const service = data[i][3];
          markInternalCalendarMutation_();
          applyBookingLocationToEvent_(event, calTimeDisplay, service);
          if (clientEmail && !appointmentRowPassed_(data[i][4], data[i][5])) {
            const html = getCalendarUpdatedClientEmailHtml(data[i][1], neatDate, calTimeDisplay, service);
            MailApp.sendEmail({
              to: clientEmail,
              name: "Roni's Nail Studio",
              subject: 'Appointment time updated - Roni\'s Nail Studio',
              htmlBody: html,
            });
          }
        }
      }
    } catch (rowErr) {
      Logger.log('syncCalendarToSpreadsheet row ' + (i + 1) + ' skipped: ' + rowErr);
    }
  }

  if (!dryRun && changedAvailability) {
    clearBookingEndpointCaches_();
  }

  Logger.log(
    'syncCalendarToSpreadsheet: DONE ' +
      (dryRun ? '[DRY RUN - no changes applied] ' : '') +
      'qualifying=' +
      qualifying +
      ' stillOnCalendar=' +
      stillOnCalendar +
      ' markedCancelled=' +
      markedCancelled +
      ' timeUpdated=' +
      timeUpdated +
      (dryRun
        ? ' dryRunWouldEmailCancel=' + dryRunWouldEmailCancel + ' dryRunWouldEmailTimeUpdate=' + dryRunWouldEmailTimeUpdate
        : '')
  );
}

/** Studio hours are decimal hours on a 15-minute grid (9.25 = 9:15 AM). */
function roundToQuarterHour_(v) {
  const n = Number(v);
  return isFinite(n) ? Math.round(n * 4) / 4 : NaN;
}

function isQuarterHour_(n) {
  return isFinite(n) && Math.round(n * 4) === n * 4;
}

function handleAdminSetWorkHours(d) {
  const secret = PropertiesService.getScriptProperties().getProperty('BOOKING_ADMIN_SECRET');
  if (!secret || String(d.adminSecret || '').trim() !== String(secret).trim()) {
    return jsonResponse_({ status: 'error', message: 'unauthorized' });
  }
  if (!d.hours || typeof d.hours !== 'object' || Array.isArray(d.hours)) {
    return jsonResponse_({ status: 'error', message: 'bad_hours' });
  }

  const overrideObj =
    d.dateOverrides && typeof d.dateOverrides === 'object' && !Array.isArray(d.dateOverrides) ? d.dateOverrides : {};
  const ss = getCRMSpreadsheet();
  let sh = ss.getSheetByName(HOURS_SHEET_NAME);
  if (!sh) sh = ss.insertSheet(HOURS_SHEET_NAME);
  sh.clear();
  // Column D carries an anchor date for weekdays that run every OTHER week
  // (blank otherwise): open on the anchor's week, closed the next, repeat.
  sh.appendRow(['day', 'start', 'end', 'biweeklyAnchor']);
  // Columns A and D mix day-of-week numbers (0-6) with yyyy-MM-dd keys. Pin
  // both to plain text so Sheets can't auto-convert either kind into a date
  // serial: a bare 6 landing in a date-formatted cell was being stored as
  // 1900-01-05, which quietly turned "open Saturdays" into a junk 1900 override
  // and dropped Saturday from the weekly schedule entirely.
  sh.getRange(1, 1, sh.getMaxRows(), 1).setNumberFormat('@');
  sh.getRange(1, 4, sh.getMaxRows(), 1).setNumberFormat('@');

  const rows = [];
  let anyOpen = false;
  for (let day = 0; day <= 6; day++) {
    const h = d.hours[day] !== undefined && d.hours[day] !== null ? d.hours[day] : d.hours[String(day)];
    if (!h || h.open !== true) continue;
    const st = roundToQuarterHour_(h.start);
    const en = roundToQuarterHour_(h.end);
    if (!isFinite(st) || !isFinite(en) || st < 0 || st > 23 || en < 1 || en > 24 || st >= en) continue;
    const anchor = /^\d{4}-\d{2}-\d{2}$/.test(String(h.biweeklyAnchor || '').trim())
      ? String(h.biweeklyAnchor).trim()
      : '';
    // String, to match the plain-text column and stay un-coercible to a date.
    rows.push([String(day), st, en, anchor]);
    anyOpen = true;
  }

  const overrideKeys = Object.keys(overrideObj).sort();
  for (let i = 0; i < overrideKeys.length; i++) {
    const ymd = overrideKeys[i];
    if (!/^\d{4}-\d{2}-\d{2}$/.test(ymd)) continue;
    const oh = overrideObj[ymd];
    if (!oh) continue;
    if (oh.open === false) {
      rows.push([ymd, 0, 0, '']);
      anyOpen = true;
      continue;
    }
    const ost = roundToQuarterHour_(oh.start);
    const oen = roundToQuarterHour_(oh.end);
    if (!isFinite(ost) || !isFinite(oen) || ost < 0 || ost > 23 || oen < 1 || oen > 24 || ost >= oen) continue;
    rows.push([ymd, ost, oen, '']);
    anyOpen = true;
  }

  if (!anyOpen) {
    return jsonResponse_({ status: 'error', message: 'nothing_open' });
  }
  if (rows.length > 0) {
    sh.getRange(2, 1, rows.length, 4).setValues(rows);
  }
  SpreadsheetApp.flush();
  clearBookingEndpointCaches_();
  return jsonResponse_({ status: 'success' });
}

function handleOwnerRejectBooking(d) {
  const eventId = String(d.eventId || '').trim();
  const token = String(d.ownerToken != null && d.ownerToken !== '' ? d.ownerToken : d.token || '').trim();
  const reason = sanitizeOwnerDeclineReason_(d.declineReason);
  if (!eventId || !token) {
    return jsonResponse_({ status: 'error', message: 'missing_fields' });
  }

  const ss = getCRMSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
  const data = sheet.getDataRange().getValues();
  let rowIndex = -1;
  let clientName = 'Client';
  let clientEmail = '';
  let service = '';
  let dateVal = '';
  let timeStr = '';
  let rowStatus = '';

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][8]) !== eventId) continue;
    if (!tokenMatches(data[i][9], token)) {
      return jsonResponse_({ status: 'error', message: 'invalid_token' });
    }
    rowIndex = i + 1;
    rowStatus = normalizeSheetStatus_(data[i][7]);
    clientName = data[i][1];
    clientEmail = data[i][6];
    service = data[i][3];
    dateVal = data[i][4];
    timeStr = data[i][5];
    break;
  }

  if (rowIndex < 0) {
    return jsonResponse_({ status: 'error', message: 'not_found' });
  }
  if (rowStatus !== 'PENDING' && rowStatus !== 'MOD_PROPOSED') {
    return jsonResponse_({ status: 'error', message: 'already_handled' });
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(WEB_ACTION_LOCK_TIMEOUT_MS)) {
    return jsonResponse_({ status: 'error', message: 'server_busy' });
  }

  try {
    const statusFresh = normalizeSheetStatus_(sheet.getRange(rowIndex, 8).getValue());
    if (statusFresh !== 'PENDING' && statusFresh !== 'MOD_PROPOSED') {
      return jsonResponse_({ status: 'error', message: 'already_handled' });
    }
    sheet.getRange(rowIndex, 8).setValue('REJECTED');
    sheet.getRange(rowIndex, 12).setValue('');
    sheet.getRange(rowIndex, 13).setValue('');
    sheet.getRange(rowIndex, 14).setValue('');
    sheet.getRange(rowIndex, SHEET_COL_OWNER_DECLINE_REASON).setValue(reason);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }

  const cal = CalendarApp.getCalendarById(CALENDAR_ID);
  const ev = cal.getEventById(eventId);
  if (ev) markInternalCalendarMutation_();
  if (ev) ev.deleteEvent();
  clearBookingEndpointCaches_();

  const neatD = formatSheetDateForEmail(dateVal);
  const neatTime = formatSheetTimeForEmail(timeStr);
  const declinedHtml = getDeclinedEmailHtml(clientName, neatD, neatTime, service, reason);
  if (clientEmail && !appointmentRowPassed_(dateVal, timeStr)) {
    MailApp.sendEmail({
      to: clientEmail,
      name: "Roni's Nail Studio",
      subject: "Update on your booking request: Roni's Nail Studio",
      htmlBody: declinedHtml,
    });
  }
  SpreadsheetApp.flush();
  return jsonResponse_({ status: 'success' });
}

function handleReschedulePost(d) {
  if (!d.eventId || !d.token || !d.date || !d.time) {
    return jsonResponse_({ status: 'error', message: 'missing_fields' });
  }

  const rs = d.date ? String(d.date).split('T')[0].trim() : '';
  if (!rs || !/^\d{4}-\d{2}-\d{2}$/.test(rs)) {
    return jsonResponse_({ status: 'error', message: 'bad_date' });
  }
  if (!isDateInPublicBookingWindow_(rs)) {
    return jsonResponse_({ status: 'error', message: 'date_outside_booking_window' });
  }
  if (!isDateMeetingBookingLeadTime_(rs)) {
    return jsonResponse_({ status: 'error', message: 'date_too_soon' });
  }

  const ss = getCRMSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
  const data = sheet.getDataRange().getValues();
  let rowIndex = -1;
  let clientName = '';
  let clientEmail = '';
  let phone = '';
  let service = '';
  let rowStatus = '';
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][8]) !== String(d.eventId)) continue;
    if (!tokenMatches(data[i][9], d.token)) {
      return jsonResponse_({ status: 'error', message: 'invalid_token' });
    }
    rowIndex = i + 1;
    clientName = data[i][1];
    phone = data[i][2];
    service = data[i][3];
    clientEmail = data[i][6];
    rowStatus = normalizeSheetStatus_(data[i][7]);
    break;
  }

  if (rowIndex < 0) {
    return jsonResponse_({ status: 'error', message: 'not_found' });
  }
  if (rowStatus !== 'CONFIRMED' && rowStatus !== 'CLIENT_CONFIRMED') {
    return jsonResponse_({ status: 'error', message: 'not_confirmed' });
  }

  const start = parseYmdAndTimeLocal_(rs, convertTo24Hour(d.time));
  if (isNaN(start.getTime())) {
    return jsonResponse_({ status: 'error', message: 'bad_datetime' });
  }
  if (!isBookingWithinStudioHours_(start, 1)) {
    return jsonResponse_({ status: 'error', message: 'invalid_day_or_time' });
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(WEB_ACTION_LOCK_TIMEOUT_MS)) {
    return jsonResponse_({ status: 'error', message: 'server_busy' });
  }

  let neatTimeStr = '';
  let neatDate = '';
  try {
    const statusFresh = normalizeSheetStatus_(sheet.getRange(rowIndex, 8).getValue());
    if (statusFresh !== 'CONFIRMED' && statusFresh !== 'CLIENT_CONFIRMED') {
      return jsonResponse_({ status: 'error', message: 'not_confirmed' });
    }

    const currentEventId = String(sheet.getRange(rowIndex, 9).getValue() || d.eventId).trim() || String(d.eventId);
    const cal = CalendarApp.getCalendarById(CALENDAR_ID);
    const ev = cal.getEventById(currentEventId);
    if (!ev) {
      return jsonResponse_({ status: 'error', message: 'event_missing' });
    }

    const durMin = effectiveDurationMinutesFromEvent_(ev);
    if (!isBookingWithinStudioHours_(start, durMin)) {
      return jsonResponse_({ status: 'error', message: 'invalid_day_or_time' });
    }
    const newEnd = new Date(start.getTime() + durMin * 60000);
    if (slotOverlapsExistingCalendarEvents_(start, newEnd, [currentEventId])) {
      return jsonResponse_({ status: 'error', message: 'slot_unavailable' });
    }

    markInternalCalendarMutation_();
    ev.setTime(start, newEnd);
    // Same prefix bug as handleOwnerUpdateBooking had: this path accepts
    // CLIENT_CONFIRMED and never resets the status, so a bare setTitle(clientName)
    // silently dropped the "✧ " off a client-confirmed booking whenever the
    // client rescheduled from their email link.
    ev.setTitle(bookingCalendarTitleFor_(statusFresh, clientName));
    neatTimeStr = Utilities.formatDate(start, Session.getScriptTimeZone(), 'h:mm a');
    applyBookingLocationToEvent_(ev, neatTimeStr, service);
    sheet.getRange(rowIndex, 5).setValue(start);
    sheet.getRange(rowIndex, 6).setValue(neatTimeStr);
    sheet.getRange(rowIndex, 11).setValue('');
    SpreadsheetApp.flush();
    clearBookingEndpointCaches_();
    neatDate = Utilities.formatDate(start, Session.getScriptTimeZone(), 'EEEE, MMMM d, yyyy');
  } finally {
    lock.releaseLock();
  }

  const clientHtml = getRescheduledClientEmailHtml(clientName, neatDate, neatTimeStr, service);
  if (clientEmail) {
    MailApp.sendEmail({
      to: clientEmail,
      name: "Roni's Nail Studio",
      subject: 'Appointment rescheduled - Roni\'s Nail Studio',
      htmlBody: clientHtml,
    });
  }
  const ownerRows =
    emailDetailRow('Client', clientName) +
    emailDetailRow('Date', neatDate) +
    emailDetailRow('Time', neatTimeStr) +
    emailDetailRow('Service', service);
  const ownerBody =
    '<div style="font-family:sans-serif;padding:24px;max-width:480px;margin:auto;"><h2 style="font-weight:500;">Appointment rescheduled</h2><table style="width:100%;border-collapse:collapse;margin-top:16px;background:#fafafa;border-radius:8px;"><tbody>' +
    ownerRows +
    '</tbody></table><p style="margin-top:16px;color:#666;">' +
    escapeHtml(clientEmail || '') +
    '</p></div>';
  MailApp.sendEmail({
    to: MY_EMAIL,
    subject: 'Rescheduled: ' + clientName,
    htmlBody: ownerBody,
  });
  return jsonResponse_({ status: 'success' });
}

/**
 * --- Deferred side-effects for client email-link pages ---
 * The client-facing confirm / cancel / accept-or-decline-alternate pages used to
 * send the owner + client emails (and rewrite the calendar title) synchronously,
 * so the visitor waited ~5s for "You're all set!". Those slow Calendar/Gmail
 * calls are now queued and run by a one-time trigger moments later, so the page
 * renders as soon as the essential sheet/calendar state is saved. Best-effort by
 * design: a queued email/title-update lands within ~a minute, not instantly.
 */
var PROP_DEFERRED_TASKS = 'DEFERRED_CLIENT_TASKS'; // legacy single-array queue (pre 2026-11-18)
var PROP_DEFERRED_TASK_PREFIX = 'DEFERRED_TASK_';
var PROP_DEFERRED_TRIGGER_SET_AT = 'DEFERRED_TRIGGER_SET_AT';
/** A drain trigger older than this never fired: replace it rather than trust it. */
var DEFERRED_TRIGGER_STALE_MS = 3 * 60 * 1000;
/** The 5/10-min polls drain anything that has waited longer than this. */
var DEFERRED_TASK_OVERDUE_MS = 3 * 60 * 1000;
/**
 * Owner notifications (emails to MY_EMAIL, pushes) older than this are dropped
 * instead of sent. Their whole value is "this just happened"; she sees the
 * booking itself in the app either way. Client emails and calendar retitles are
 * still delivered however late.
 */
var DEFERRED_OWNER_NOTICE_MAX_AGE_MS = 6 * 60 * 60 * 1000;

/*
 * Why this changed (2026-11-18): Roni got a burst of days-old "Client confirmed"
 * / "New Booking Request" emails all at once. Two weaknesses combined:
 *  1. ensureDeferredTrigger_ returned early whenever ANY drain trigger existed.
 *     A one-time trigger that never fired (or died before deleting itself)
 *     therefore blocked every future one, and the queue just grew until
 *     something finally drained it — sending everything in one burst.
 *  2. The whole queue lived in ONE script property, which Apps Script caps at
 *     9KB. A few queued HTML emails overflow it, and setProperty then threw
 *     inside the booking request itself.
 * Now: one property per task, stale triggers are replaced, the recurring polls
 * drain overdue tasks as a backstop, and stale owner notices are dropped.
 */
function enqueueDeferredTask_(task) {
  task.queuedAt = Date.now();
  var key = PROP_DEFERRED_TASK_PREFIX + task.queuedAt + '_' + Math.floor(Math.random() * 1e6);
  try {
    PropertiesService.getScriptProperties().setProperty(key, JSON.stringify(task));
  } catch (e) {
    // Too large for a property, or the store is unavailable: send it now rather
    // than drop it or fail the caller's request.
    Logger.log('enqueueDeferredTask_ storing failed, running inline: ' + e);
    try { processDeferredTask_(task); } catch (e2) { Logger.log('inline deferred task failed: ' + e2); }
  }
}

function ensureDeferredTrigger_() {
  try {
    var props = PropertiesService.getScriptProperties();
    var setAt = Number(props.getProperty(PROP_DEFERRED_TRIGGER_SET_AT) || 0);
    var trigs = ScriptApp.getProjectTriggers();
    var existing = trigs.filter(function (t) { return t.getHandlerFunction() === 'drainDeferredTasks_'; });
    if (existing.length && setAt && Date.now() - setAt < DEFERRED_TRIGGER_STALE_MS) return;
    // None, or one that should have fired minutes ago and didn't: replace it.
    existing.forEach(function (t) { try { ScriptApp.deleteTrigger(t); } catch (e) {} });
    ScriptApp.newTrigger('drainDeferredTasks_').timeBased().after(1).create();
    props.setProperty(PROP_DEFERRED_TRIGGER_SET_AT, String(Date.now()));
  } catch (e) {
    Logger.log('ensureDeferredTrigger_ failed: ' + e);
  }
}

/** Claim every queued task (removing it from the store) under the script lock. */
function takeDeferredTasks_() {
  var props = PropertiesService.getScriptProperties();
  var lock = LockService.getScriptLock();
  var tasks = [];
  if (!lock.tryLock(20000)) return null;
  try {
    var all = props.getProperties();
    var keys = Object.keys(all).filter(function (k) { return k.indexOf(PROP_DEFERRED_TASK_PREFIX) === 0; }).sort();
    for (var i = 0; i < keys.length; i++) {
      try { tasks.push(JSON.parse(all[keys[i]])); } catch (e) {}
      props.deleteProperty(keys[i]);
    }
    if (all[PROP_DEFERRED_TASKS]) {
      try { tasks = tasks.concat(JSON.parse(all[PROP_DEFERRED_TASKS]) || []); } catch (e) {}
      props.deleteProperty(PROP_DEFERRED_TASKS);
    }
  } finally {
    lock.releaseLock();
  }
  return tasks;
}

function runDeferredTasks_(tasks) {
  var now = Date.now();
  for (var j = 0; j < tasks.length; j++) {
    var task = tasks[j];
    var age = task && task.queuedAt ? now - task.queuedAt : Infinity; // legacy tasks carry no stamp
    var ownerNotice = task && (task.kind === 'push' || (task.kind === 'email' && task.to === MY_EMAIL));
    if (ownerNotice && age > DEFERRED_OWNER_NOTICE_MAX_AGE_MS) {
      Logger.log('dropping stale owner notice: ' + (task.subject || task.title || task.kind));
      continue;
    }
    try { processDeferredTask_(task); } catch (e) { Logger.log('deferred task failed: ' + e); }
  }
}

function hasDeferredTasks_(olderThanMs) {
  var all = PropertiesService.getScriptProperties().getProperties();
  if (all[PROP_DEFERRED_TASKS]) return true;
  var cutoff = Date.now() - (olderThanMs || 0);
  for (var k in all) {
    if (k.indexOf(PROP_DEFERRED_TASK_PREFIX) !== 0) continue;
    var ts = Number(k.slice(PROP_DEFERRED_TASK_PREFIX.length).split('_')[0]);
    if (!olderThanMs || !(ts > cutoff)) return true;
  }
  return false;
}

function drainDeferredTasks_() {
  var tasks = takeDeferredTasks_() || [];
  // One-time trigger: remove it (and any duplicates) now that we've drained.
  try {
    var trigs = ScriptApp.getProjectTriggers();
    for (var t = 0; t < trigs.length; t++) {
      if (trigs[t].getHandlerFunction() === 'drainDeferredTasks_') ScriptApp.deleteTrigger(trigs[t]);
    }
    PropertiesService.getScriptProperties().deleteProperty(PROP_DEFERRED_TRIGGER_SET_AT);
  } catch (e) { Logger.log('drain trigger cleanup failed: ' + e); }
  runDeferredTasks_(tasks);
  // If new tasks were queued while draining (or the lock was busy), go again.
  try { if (hasDeferredTasks_(0)) ensureDeferredTrigger_(); } catch (e) {}
}

/**
 * Backstop, called from the recurring polls: if anything has sat in the queue
 * past DEFERRED_TASK_OVERDUE_MS, the one-time trigger didn't do its job, so
 * drain right here instead of waiting on it.
 */
function drainOverdueDeferredTasks_() {
  try {
    if (!hasDeferredTasks_(DEFERRED_TASK_OVERDUE_MS)) return;
    var tasks = takeDeferredTasks_();
    if (tasks && tasks.length) runDeferredTasks_(tasks);
  } catch (e) {
    Logger.log('drainOverdueDeferredTasks_ failed: ' + e);
  }
}

function processDeferredTask_(task) {
  if (!task || !task.kind) return;
  if (task.kind === 'email') {
    var msg = { to: task.to, subject: task.subject, htmlBody: task.htmlBody };
    if (task.name) msg.name = task.name;
    if (task.inspoPhotoIds && task.inspoPhotoIds.length) attachInspoPhotosToEmail_(msg, task.inspoPhotoIds);
    MailApp.sendEmail(msg);
  } else if (task.kind === 'push') {
    // Deferred owner push for a new booking request. Mirrors the old inline path:
    // skip if the 5-min backstop poll already notified this token, otherwise send
    // and mark it notified so the poll won't double-send. Only marks when the
    // notified set has been seeded (poll has run), matching the poll's first-run
    // suppression of pre-existing requests.
    try {
      var pushProps = PropertiesService.getScriptProperties();
      var pnRaw = pushProps.getProperty(PROP_PUSH_NOTIFIED);
      var pnArr = [];
      if (pnRaw !== null && pnRaw !== undefined) {
        try { pnArr = JSON.parse(pnRaw) || []; } catch (e) { pnArr = []; }
      }
      if (task.token && pnArr.indexOf(task.token) >= 0) return; // poll beat us to it
      var pushToks = [];
      try { var ptraw = pushProps.getProperty(PROP_PUSH_TOKENS); pushToks = ptraw ? JSON.parse(ptraw) : []; } catch (e) { pushToks = []; }
      if (!pushToks.length) return;
      sendExpoPush_(pushToks, task.title || 'New booking request', task.body || '', { type: 'pending' });
      if (task.token && pnRaw !== null && pnRaw !== undefined) {
        if (pnArr.indexOf(task.token) < 0) pnArr.push(task.token);
        pushProps.setProperty(PROP_PUSH_NOTIFIED, JSON.stringify(capArray_(pnArr, 500)));
      }
    } catch (pushErr) {
      Logger.log('processDeferredTask_ push failed: ' + pushErr);
    }
  } else if (task.kind === 'retitle') {
    var ev = CalendarApp.getCalendarById(CALENDAR_ID).getEventById(task.eventId);
    if (ev) {
      markInternalCalendarMutation_();
      if (task.title) ev.setTitle(task.title);
      if (task.service !== undefined && task.service !== null && task.service !== '') {
        var td = Utilities.formatDate(ev.getStartTime(), Session.getScriptTimeZone(), 'h:mm a');
        applyBookingLocationToEvent_(ev, td, task.service);
      }
    }
  }
}

function doGet(e) {
  armScheduledAnnouncement_();
  backfillPhoneNumberDashes_();
  if (arguments[0] && arguments[0].parameter && arguments[0].parameter.schedAnnStatus) return jsonResponse_(schedAnnStatus_());
  if (arguments[0] && arguments[0].parameter && arguments[0].parameter.phoneDashBackfillStatus) return jsonResponse_(phoneDashBackfillStatus_());
  const action = e.parameter.action;
  const eventId = e.parameter.eventId;
  const token = e.parameter.token;

  if (action === 'work_hours') {
    return handleWorkHoursGet_(e);
  }

  if (action === 'accept' || action === 'reject') {
    return handleOwnerActionGet_(e);
  }

  if (action === 'client_accept_mod' || action === 'client_decline_mod') {
    if (!eventId || !token) {
      return htmlPage('Invalid link', '<h2>Invalid link</h2><p>This link is incomplete.</p>');
    }
    const ss = getCRMSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
    const data = sheet.getDataRange().getValues();
    let rowIndex = -1;
    let clientName = 'Client';
    let clientEmail = '';
    let service = '';
    let dateVal = '';
    let timeStr = '';
    let rowStatus = '';
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][8]) !== String(eventId)) continue;
      if (!tokenMatches(data[i][13], token)) {
        return htmlPage('Invalid link', '<h2>Invalid or expired link</h2><p>Use the buttons in the alternate-time email.</p>');
      }
      rowIndex = i + 1;
      rowStatus = data[i][7];
      clientName = data[i][1];
      service = data[i][3];
      dateVal = data[i][4];
      timeStr = data[i][5];
      clientEmail = data[i][6];
      break;
    }
    if (rowIndex < 0) {
      return htmlPage('Not found', '<h2>Booking not found</h2>');
    }
    if (rowStatus !== 'MOD_PROPOSED') {
      return htmlPage('Not available', '<h2>Link not valid</h2><p>This alternate-time request is no longer active.</p>');
    }
    const proposedDateVal = data[rowIndex - 1][11];
    const proposedTimeRaw = data[rowIndex - 1][12];
    if (proposedTimeRaw === '' || proposedTimeRaw === null || proposedTimeRaw === undefined) {
      return htmlPage('Error', '<h2>Something went wrong</h2><p>Missing proposed time. Please contact the studio.</p>');
    }
    const tz = Session.getScriptTimeZone();
    const datePart = syncSheetDateToYyyyMmDd_(proposedDateVal);
    const propTimeStr = formatSheetTimeForEmail(proposedTimeRaw);
    if (!propTimeStr) {
      return htmlPage('Error', '<h2>Something went wrong</h2><p>Missing proposed time. Please contact the studio.</p>');
    }
    if (!datePart || !/^\d{4}-\d{2}-\d{2}$/.test(datePart)) {
      return htmlPage('Error', '<h2>Invalid date</h2><p>Please contact the studio.</p>');
    }
    if (action === 'client_decline_mod') {
      const lock = LockService.getScriptLock();
      if (!lock.tryLock(20000)) {
        return htmlPage('Busy', '<h2>Please try again</h2><p>Another update is in progress.</p>');
      }
      try {
        sheet.getRange(rowIndex, 8).setValue('MOD_DECLINED');
        sheet.getRange(rowIndex, 12).setValue('');
        sheet.getRange(rowIndex, 13).setValue('');
        sheet.getRange(rowIndex, 14).setValue('');
        SpreadsheetApp.flush();
        const cal = CalendarApp.getCalendarById(CALENDAR_ID);
        const ev = cal.getEventById(eventId);
        if (ev) markInternalCalendarMutation_();
        if (ev) ev.deleteEvent();
      } finally {
        lock.releaseLock();
      }
      clearBookingEndpointCaches_();
      const neatD = formatSheetDateForEmail(dateVal);
      const neatTime = formatSheetTimeForEmail(timeStr);
      if (clientEmail) {
        const declineHtml = getAlternateDeclinedClientEmailHtml(clientName, neatD, neatTime, service);
        enqueueDeferredTask_({
          kind: 'email',
          to: clientEmail,
          name: "Roni's Nail Studio",
          subject: 'Alternate time - Roni\'s Nail Studio',
          htmlBody: declineHtml,
        });
      }
      enqueueDeferredTask_({
        kind: 'email',
        to: MY_EMAIL,
        subject: 'Client declined alternate time: ' + clientName,
        htmlBody:
          '<p style="font-family:sans-serif;">' +
          escapeHtml(clientName) +
          ' declined the proposed alternate time. Original request was ' +
          escapeHtml(neatD) +
          ' at ' +
          escapeHtml(neatTime) +
          '.</p>',
      });
      ensureDeferredTrigger_();
      return htmlPage('Recorded', '<h2>Thanks for letting us know</h2><p>You can book another time on our website whenever you like.</p>');
    }
    const start = parseYmdAndTimeLocal_(datePart, convertTo24Hour(propTimeStr));
    if (isNaN(start.getTime())) {
      return htmlPage('Error', '<h2>Invalid time</h2><p>Please contact the studio.</p>');
    }
    const cal = CalendarApp.getCalendarById(CALENDAR_ID);
    const ev = cal.getEventById(eventId);
    if (!ev) {
      return htmlPage('Error', '<h2>Calendar error</h2><p>Please contact the studio.</p>');
    }
    const durMin = effectiveDurationMinutesFromEvent_(ev);
    const newEnd = new Date(start.getTime() + durMin * 60000);
    if (slotOverlapsExistingCalendarEvents_(start, newEnd, [eventId])) {
      return htmlPage(
        'Error',
        '<h2>Time no longer available</h2><p>That slot was filled before your confirmation. Please contact the studio to choose another time.</p>'
      );
    }
    const neatTimeDisplay = Utilities.formatDate(start, tz, 'h:mm a');
    markInternalCalendarMutation_();
    const nEv = cal.createEvent(clientConfirmedCalendarEventTitle_(clientName), start, newEnd, { description: ev.getDescription() });
    applyBookingLocationToEvent_(nEv, neatTimeDisplay, service);
    const lockAlt = LockService.getScriptLock();
    if (!lockAlt.tryLock(20000)) {
      nEv.deleteEvent();
      return htmlPage('Busy', '<h2>Please try again</h2><p>Another update is in progress.</p>');
    }
    try {
      sheet.getRange(rowIndex, 9).setValue(nEv.getId());
      sheet.getRange(rowIndex, 5).setValue(start);
      sheet.getRange(rowIndex, 6).setValue(neatTimeDisplay);
      sheet.getRange(rowIndex, 8).setValue('CONFIRMED');
      sheet.getRange(rowIndex, 12).setValue('');
      sheet.getRange(rowIndex, 13).setValue('');
      sheet.getRange(rowIndex, 14).setValue('');
      SpreadsheetApp.flush();
      ev.deleteEvent();
    } finally {
      lockAlt.releaseLock();
    }
    clearBookingEndpointCaches_();
    const neatDate = Utilities.formatDate(start, tz, 'EEEE, MMMM d, yyyy');
    const acceptHtml = getConfirmedEmailHtml(clientName, neatDate, neatTimeDisplay, service);
    if (clientEmail) {
      enqueueDeferredTask_({ kind: 'email', to: clientEmail, name: "Roni's Nail Studio", subject: "Appointment Confirmed: Roni's Nail Studio", htmlBody: acceptHtml });
    }
    enqueueDeferredTask_({
      kind: 'email',
      to: MY_EMAIL,
      subject: 'Client accepted alternate time: ' + clientName,
      htmlBody:
        '<p style="font-family:sans-serif;"><strong>' +
        escapeHtml(clientName) +
        '</strong> accepted the proposed time: <strong>' +
        escapeHtml(neatDate) +
        '</strong> at <strong>' +
        escapeHtml(neatTimeDisplay) +
        '</strong>.</p>',
    });
    ensureDeferredTrigger_();
    return htmlPage('Confirmed', '<h2>You\'re all set!</h2><p>Your appointment is confirmed. We\'ll see you then.</p>');
  }

  if (action === 'client_confirm' || action === 'client_cancel') {
    if (!eventId || !token) {
      return htmlPage('Invalid link', '<h2>Invalid link</h2><p>This link is incomplete.</p>');
    }
    const ss = getCRMSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
    const data = sheet.getDataRange().getValues();
    let rowIndex = -1;
    let clientName = 'Client', clientEmail = '', service = '', dateVal = '', timeStr = '';
    let rowStatus = '';
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][8]) === String(eventId)) {
        if (!tokenMatches(data[i][9], token)) {
          return htmlPage('Invalid link', '<h2>Invalid or expired link</h2><p>Use the buttons in your reminder email.</p>');
        }
        rowIndex = i + 1;
        rowStatus = data[i][7];
        clientName = data[i][1];
        service = data[i][3];
        dateVal = data[i][4];
        timeStr = data[i][5];
        clientEmail = data[i][6];
        break;
      }
    }
    if (rowIndex < 0) {
      return htmlPage('Not found', '<h2>Booking not found</h2>');
    }
    if (rowStatus !== 'CONFIRMED') {
      if (rowStatus === 'CLIENT_CONFIRMED') {
        return htmlPage('Confirmed', '<h2>Already confirmed</h2><p>We already have your confirmation. See you soon!</p>');
      }
      if (rowStatus === 'CANCELLED' || rowStatus === 'REJECTED') {
        return htmlPage('Cancelled', '<h2>Cancelled</h2><p>This appointment has been cancelled.</p>');
      }
      return htmlPage('Invalid', '<h2>Link not valid</h2><p>This reminder link only applies to confirmed appointments.</p>');
    }
    if (action === 'client_confirm') {
      const lock = LockService.getScriptLock();
      if (!lock.tryLock(15000)) {
        return htmlPage('Busy', '<h2>Please try again</h2><p>Another update is in progress.</p>');
      }
      try {
        const statusNow = normalizeSheetStatus_(sheet.getRange(rowIndex, 8).getValue());
        if (statusNow === 'CLIENT_CONFIRMED') {
          return htmlPage('Confirmed', '<h2>Already confirmed</h2><p>We already have your confirmation. See you soon!</p>');
        }
        if (statusNow !== 'CONFIRMED') {
          if (statusNow === 'CANCELLED' || statusNow === 'REJECTED') {
            return htmlPage('Cancelled', '<h2>Cancelled</h2><p>This appointment has been cancelled.</p>');
          }
          return htmlPage('Invalid', '<h2>Link not valid</h2><p>This reminder link only applies to confirmed appointments.</p>');
        }
        sheet.getRange(rowIndex, 8).setValue('CLIENT_CONFIRMED');
        SpreadsheetApp.flush();
        // Defer the calendar star/title + owner notification so the client's page
        // renders immediately instead of waiting on Calendar + Gmail.
        const neatD = formatSheetDateForEmail(dateVal);
        const neatTime = formatSheetTimeForEmail(timeStr);
        const ownerRows = emailDetailRow('Date', neatD) + emailDetailRow('Time', neatTime) + emailDetailRow('Service', service);
        const ownerBody =
          '<div style="font-family:sans-serif;padding:24px;max-width:480px;margin:auto;"><h2 style="font-weight:500;">Client confirmed (2-day reminder)</h2><p><strong>' +
          escapeHtml(clientName) +
          '</strong> tapped <strong>Confirm</strong> on their reminder email.</p><table style="width:100%;border-collapse:collapse;margin-top:16px;background:#fafafa;border-radius:8px;"><tbody>' +
          ownerRows +
          '</tbody></table><p style="margin-top:16px;color:#666;">Client email: ' +
          escapeHtml(clientEmail || '—') +
          '</p></div>';
        enqueueDeferredTask_({ kind: 'retitle', eventId: eventId, title: clientConfirmedCalendarEventTitle_(clientName), service: service });
        enqueueDeferredTask_({ kind: 'email', to: MY_EMAIL, subject: 'Client confirmed appointment: ' + clientName, htmlBody: ownerBody });
        ensureDeferredTrigger_();
        return htmlPage('Thank you', '<h2>Thank you!</h2><p>Your appointment is confirmed. We\'ll see you soon.</p>');
      } finally {
        lock.releaseLock();
      }
    }
    if (action === 'client_cancel') {
      const lock = LockService.getScriptLock();
      if (!lock.tryLock(15000)) {
        return htmlPage('Busy', '<h2>Please try again</h2><p>Another update is in progress.</p>');
      }
      try {
        const statusNow = normalizeSheetStatus_(sheet.getRange(rowIndex, 8).getValue());
        if (statusNow === 'CANCELLED') {
          return htmlPage('Cancelled', '<h2>Appointment cancelled</h2><p>We\'ve sent a confirmation to your email.</p>');
        }
        const cal = CalendarApp.getCalendarById(CALENDAR_ID);
        const ev = cal.getEventById(eventId);
        if (ev) markInternalCalendarMutation_();
        if (ev) ev.deleteEvent();
        sheet.getRange(rowIndex, 8).setValue('CANCELLED');
        SpreadsheetApp.flush();
        clearBookingEndpointCaches_();
        const neatD = formatSheetDateForEmail(dateVal);
        const neatTime = formatSheetTimeForEmail(timeStr);
        const ownerRows = emailDetailRow('Date', neatD) + emailDetailRow('Time', neatTime) + emailDetailRow('Service', service);
        const ownerBody = '<div style="font-family:sans-serif;padding:24px;max-width:480px;margin:auto;"><h2 style="font-weight:500;">Client cancelled (2-day reminder)</h2><p><strong>' + escapeHtml(clientName) + '</strong> cancelled their upcoming appointment.</p><table style="width:100%;border-collapse:collapse;margin-top:16px;background:#fafafa;border-radius:8px;"><tbody>' + ownerRows + '</tbody></table><p style="margin-top:16px;color:#666;">Client email: ' + escapeHtml(clientEmail || '—') + '</p></div>';
        enqueueDeferredTask_({ kind: 'email', to: MY_EMAIL, subject: 'Client cancelled appointment: ' + clientName, htmlBody: ownerBody });
        if (clientEmail) {
          const clientNote = '<div style="font-family:sans-serif;padding:32px;max-width:480px;margin:auto;"><p>Hi ' + escapeHtml(clientName) + ',</p><p>Your appointment on <strong>' + escapeHtml(neatD) + '</strong> at <strong>' + escapeHtml(neatTime) + '</strong> has been cancelled as requested.</p><p>If you\'d like to book again, you can do so on our website anytime.</p><p style="margin-top:24px;color:#999;font-size:13px;">Roni\'s Nail Studio</p></div>';
          enqueueDeferredTask_({ kind: 'email', to: clientEmail, name: "Roni's Nail Studio", subject: 'Appointment cancelled: Roni\'s Nail Studio', htmlBody: clientNote });
        }
        ensureDeferredTrigger_();
        return htmlPage('Cancelled', '<h2>Appointment cancelled</h2><p>We\'ve sent a confirmation to your email.</p>');
      } finally {
        lock.releaseLock();
      }
    }
  }

  if (action === 'invite_details') {
    return handleInviteDetailsGet_(e);
  }

  if (action === 'reschedule_meta') {
    const callback = e.parameter.callback;
    function wrapRescheduleMeta_(obj) {
      const json = JSON.stringify(obj);
      if (callback) {
        return ContentService.createTextOutput(callback + '(' + json + ')').setMimeType(ContentService.MimeType.JAVASCRIPT);
      }
      return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
    }
    if (!eventId || !token) {
      return wrapRescheduleMeta_({ ok: false, error: 'missing_params' });
    }
    const ss = getCRMSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
    const data = sheet.getDataRange().getValues();
    let found = null;
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][8]) !== String(eventId)) continue;
      if (!tokenMatches(data[i][9], token)) {
        return wrapRescheduleMeta_({ ok: false, error: 'invalid_token' });
      }
      found = { row: i + 1, status: data[i][7], service: data[i][3], clientName: data[i][1], phone: data[i][2], email: data[i][6] };
      break;
    }
    if (!found) {
      return wrapRescheduleMeta_({ ok: false, error: 'not_found' });
    }
    if (found.status !== 'CONFIRMED' && found.status !== 'CLIENT_CONFIRMED') {
      return wrapRescheduleMeta_({ ok: false, error: 'not_confirmed' });
    }
    const calendar = CalendarApp.getCalendarById(CALENDAR_ID);
    let ev;
    try {
      ev = calendar.getEventById(eventId);
    } catch (err) {
      ev = null;
    }
    if (!ev) {
      return wrapRescheduleMeta_({ ok: false, error: 'event_missing' });
    }
    const durationMinutes = effectiveDurationMinutesFromEvent_(ev);
    return wrapRescheduleMeta_({
      ok: true,
      service: found.service,
      clientName: found.clientName,
      phone: found.phone,
      email: found.email,
      durationMinutes: durationMinutes,
    });
  }

  if (!action) {
    return handlePublicBusyFeedGet_(e);
  }
  return htmlPage('Bad request', '<h2>Bad request</h2>');
}

/** Free-text fields that end up in spreadsheet cells. */
const SHEET_TEXT_FIELDS = [
  'clientName', 'phone', 'email', 'service', 'clientNotes', 'notes', 'note', 'apptNote', 'label', 'reason', 'declineReason', 'time',
];

/**
 * Sheets runs a cell that starts with "=" or "+" as a formula, so typed text
 * loses those leading characters (a phone's "+1" keeps its digits).
 */
function stripFormulaStarts_(d) {
  if (!d || typeof d !== 'object') return d;
  SHEET_TEXT_FIELDS.forEach(function (k) {
    if (typeof d[k] === 'string') d[k] = d[k].replace(/^[\s=+]+/, '');
  });
  return d;
}

function doPost(e) {
  try {
    const d = stripFormulaStarts_(JSON.parse(e.postData.contents));
    if (isJsonBoolTrue_(d.lookupClient)) {
      return handlePublicClientLookup_(d);
    }
    // Public: a client attaching an inspo pic on the booking form.
    if (isJsonBoolTrue_(d.uploadInspo)) {
      return handlePublicUploadInspo_(d);
    }
    if (isJsonBoolTrue_(d.ownerGetInspoPhoto)) {
      return handleOwnerGetInspoPhoto(d);
    }
    if (isJsonBoolTrue_(d.ownerUploadInspo)) {
      return handleOwnerUploadInspo(d);
    }
    if (isJsonBoolTrue_(d.ownerCalendarWeek)) {
      return handleOwnerCalendarWeek(d);
    }
    if (isJsonBoolTrue_(d.ownerListBookings)) {
      return handleOwnerListBookings(d);
    }
    if (isJsonBoolTrue_(d.ownerRegisterPushToken)) {
      return handleOwnerRegisterPushToken(d);
    }
    if (isJsonBoolTrue_(d.ownerCancelBooking)) {
      return handleOwnerCancelBooking(d);
    }
    if (isJsonBoolTrue_(d.ownerRescheduleBooking)) {
      return handleOwnerRescheduleBooking(d);
    }
    if (isJsonBoolTrue_(d.ownerUpdateBooking)) {
      return handleOwnerUpdateBooking(d);
    }
    if (isJsonBoolTrue_(d.ownerResendConfirmation)) {
      return handleOwnerResendConfirmation(d);
    }
    if (isJsonBoolTrue_(d.ownerCreateBlock)) {
      return handleOwnerCreateBlock(d);
    }
    if (isJsonBoolTrue_(d.ownerListClientNotes)) {
      return handleOwnerListClientNotes(d);
    }
    if (isJsonBoolTrue_(d.ownerSetClientNote)) {
      return handleOwnerSetClientNote(d);
    }
    if (isJsonBoolTrue_(d.ownerAddClientNote)) {
      return handleOwnerAddClientNote(d);
    }
    if (isJsonBoolTrue_(d.ownerDeleteClientNote)) {
      return handleOwnerDeleteClientNote(d);
    }
    if (isJsonBoolTrue_(d.ownerRekeyClientNotes)) {
      return handleOwnerRekeyClientNotes(d);
    }
    if (isJsonBoolTrue_(d.ownerMergeClients)) {
      return handleOwnerMergeClients(d);
    }
    if (isJsonBoolTrue_(d.ownerCreateInvite)) {
      return handleOwnerCreateInvite(d);
    }
    // Token-gated, not admin-gated: this is the client claiming a link.
    if (isJsonBoolTrue_(d.claimInvite)) {
      return handleClaimInvite(d);
    }
    // Public: a client adding themselves to the cancellation list.
    if (isJsonBoolTrue_(d.joinWaitlist)) {
      return handlePublicJoinWaitlist_(d);
    }
    if (isJsonBoolTrue_(d.ownerListWaitlist)) {
      return handleOwnerListWaitlist(d);
    }
    if (isJsonBoolTrue_(d.ownerRemoveWaitlist)) {
      return handleOwnerRemoveWaitlist(d);
    }
    if (isJsonBoolTrue_(d.ownerNotifyWaitlist)) {
      return handleOwnerNotifyWaitlist(d);
    }
    if (isJsonBoolTrue_(d.ownerListAnnouncements)) {
      return handleOwnerListAnnouncements(d);
    }
    if (isJsonBoolTrue_(d.ownerSaveAnnouncement)) {
      return handleOwnerSaveAnnouncement(d);
    }
    if (isJsonBoolTrue_(d.ownerDeleteAnnouncement)) {
      return handleOwnerDeleteAnnouncement(d);
    }
    if (isJsonBoolTrue_(d.ownerAnnouncementStatus)) {
      return handleOwnerAnnouncementStatus(d);
    }
    if (isJsonBoolTrue_(d.ownerSendAnnouncement)) {
      return handleOwnerSendAnnouncement(d);
    }
    if (isJsonBoolTrue_(d.ownerListBlocked)) {
      return handleOwnerListBlocked(d);
    }
    if (isJsonBoolTrue_(d.ownerBlockClient)) {
      return handleOwnerBlockClient(d);
    }
    if (isJsonBoolTrue_(d.ownerUnblockClient)) {
      return handleOwnerUnblockClient(d);
    }
    if (isJsonBoolTrue_(d.adminSetWorkHours)) {
      return handleAdminSetWorkHours(d);
    }
    if (isJsonBoolTrue_(d.ownerLookupClient)) {
      return handleOwnerClientLookup(d);
    }
    if (isJsonBoolTrue_(d.ownerDirectBooking)) {
      return handleOwnerDirectBooking(d);
    }
    if (isJsonBoolTrue_(d.ownerAcceptBooking)) {
      return handleOwnerAcceptBooking(d);
    }
    if (isJsonBoolTrue_(d.ownerProposeAlternate)) {
      return handleOwnerProposeAlternate(d);
    }
    if (isJsonBoolTrue_(d.ownerRejectBooking)) {
      return handleOwnerRejectBooking(d);
    }
    if (isJsonBoolTrue_(d.reschedule)) {
      return handleReschedulePost(d);
    }
    return handlePublicBookingPost_(d);
  } catch (err) {
    const msg = err && err.message ? String(err.message) : 'server_error';
    return jsonResponse_({ status: 'error', message: msg });
  }
}

function installCalendarSyncTrigger() {
  const fn = 'syncCalendarToSpreadsheet';
  const triggers = ScriptApp.getProjectTriggers();
  for (let i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() !== fn) continue;
    if (triggers[i].getEventType() === ScriptApp.EventType.CLOCK) {
      Logger.log('Time-based trigger already exists for ' + fn);
      return;
    }
  }
  try {
    ScriptApp.newTrigger(fn).timeBased().everyMinutes(10).create();
    Logger.log('Installed time trigger: ' + fn + ' every 10 minutes');
  } catch (e) {
    ScriptApp.newTrigger(fn).timeBased().everyHours(1).create();
    Logger.log('10-minute trigger not allowed for this account; installed hourly instead. Reason: ' + e);
  }
}

function installStudioCalendarOnChangeTrigger() {
  const fn = 'syncCalendarToSpreadsheet';
  const wantId = String(CALENDAR_ID).toLowerCase().replace(/\s/g, '');
  const triggers = ScriptApp.getProjectTriggers();
  for (let i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() !== fn) continue;
    if (triggers[i].getEventType() !== ScriptApp.EventType.ON_EVENT_UPDATED) continue;
    const src = String(triggers[i].getTriggerSourceId() || '').toLowerCase().replace(/\s/g, '');
    if (src === wantId) {
      Logger.log('Studio calendar on-change trigger already present (source ' + triggers[i].getTriggerSourceId() + ')');
      return;
    }
  }
  ScriptApp.newTrigger(fn).forUserCalendar(CALENDAR_ID).onEventUpdated().create();
  Logger.log('Installed onEventUpdated trigger on studio calendar: ' + CALENDAR_ID);
}

function reinstallStudioCalendarOnChangeTrigger() {
  const fn = 'syncCalendarToSpreadsheet';
  const triggers = ScriptApp.getProjectTriggers();
  for (let i = triggers.length - 1; i >= 0; i--) {
    if (triggers[i].getHandlerFunction() !== fn) continue;
    if (triggers[i].getEventType() === ScriptApp.EventType.ON_EVENT_UPDATED) ScriptApp.deleteTrigger(triggers[i]);
  }
  ScriptApp.newTrigger(fn).forUserCalendar(CALENDAR_ID).onEventUpdated().create();
  Logger.log('Reinstalled onEventUpdated on studio calendar: ' + CALENDAR_ID);
}

function reinstallCalendarSyncTrigger() {
  const fn = 'syncCalendarToSpreadsheet';
  const triggers = ScriptApp.getProjectTriggers();
  for (let i = triggers.length - 1; i >= 0; i--) {
    if (triggers[i].getHandlerFunction() !== fn) continue;
    if (triggers[i].getEventType() === ScriptApp.EventType.CLOCK) ScriptApp.deleteTrigger(triggers[i]);
  }
  try {
    ScriptApp.newTrigger(fn).timeBased().everyMinutes(10).create();
    Logger.log('Reinstalled CLOCK: ' + fn + ' every 10 minutes');
  } catch (e) {
    ScriptApp.newTrigger(fn).timeBased().everyHours(1).create();
    Logger.log('Reinstalled CLOCK: ' + fn + ' every 1 hour (10 min not allowed). Reason: ' + e);
  }
}

function installTwoDayReminderTrigger() {
  const fn = 'sendTwoDayReminders';
  const triggers = ScriptApp.getProjectTriggers();
  for (let i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === fn) {
      Logger.log('Trigger already exists for ' + fn);
      return;
    }
  }
  ScriptApp.newTrigger(fn).timeBased().everyDays(1).atHour(8).create();
  Logger.log('Installed daily trigger: ' + fn + ' at 8:00 AM (project time zone)');
}

function installArchiveOldBookingsTrigger() {
  const fn = 'archiveEligibleBookings';
  const triggers = ScriptApp.getProjectTriggers();
  for (let i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === fn) {
      Logger.log('Trigger already exists for ' + fn);
      return;
    }
  }
  ScriptApp.newTrigger(fn).timeBased().everyDays(1).atHour(3).create();
  Logger.log('Installed daily trigger: ' + fn + ' at 3:00 AM (project time zone)');
}

function reinstallArchiveOldBookingsTrigger() {
  const fn = 'archiveEligibleBookings';
  const triggers = ScriptApp.getProjectTriggers();
  for (let i = triggers.length - 1; i >= 0; i--) {
    if (triggers[i].getHandlerFunction() === fn) ScriptApp.deleteTrigger(triggers[i]);
  }
  ScriptApp.newTrigger(fn).timeBased().everyDays(1).atHour(3).create();
  Logger.log('Reinstalled daily trigger: ' + fn + ' at 3:00 AM');
}

function installAllBookingAutomationTriggers() {
  installStudioCalendarOnChangeTrigger();
  installCalendarSyncTrigger();
  installTwoDayReminderTrigger();
  installArchiveOldBookingsTrigger();
}

function validateCalendarSyncSetup() {
  const lines = [];
  lines.push('--- validateCalendarSyncSetup ---');
  try {
    const cal = CalendarApp.getCalendarById(CALENDAR_ID);
    lines.push('Calendar OK: ' + cal.getName() + ' (' + CALENDAR_ID + ')');
  } catch (e) {
    lines.push('Calendar ERROR (check CALENDAR_ID + script owner access): ' + e);
  }
  try {
    const ss = getCRMSpreadsheet();
    const sh = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
    lines.push('Sheet OK: ' + ss.getName() + ' tab=' + sh.getName() + ' rows=' + sh.getLastRow());
    const arch = ss.getSheetByName(ARCHIVE_SHEET_NAME);
    lines.push('Archive sheet: ' + (arch ? 'present rows=' + arch.getLastRow() : 'not created yet'));
  } catch (e2) {
    lines.push('Sheet ERROR: ' + e2);
  }
  try {
    if (typeof Calendar !== 'undefined' && Calendar.Events && typeof Calendar.Events.get === 'function') {
      lines.push('Advanced Calendar API: ENABLED');
    } else {
      lines.push('Advanced Calendar API: NOT enabled -> Editor -> Services -> add Google Calendar API');
    }
  } catch (e3) {
    lines.push('Advanced Calendar API: NOT enabled');
  }

  const triggers = ScriptApp.getProjectTriggers();
  let hasClock = false;
  let hasCal = false;
  let hasReminder = false;
  let hasArchive = false;
  const wantCalNorm = String(CALENDAR_ID).toLowerCase().replace(/\s/g, '');
  let calendarTriggerMatchesStudio = false;
  for (let i = 0; i < triggers.length; i++) {
    const fn = triggers[i].getHandlerFunction();
    const et = triggers[i].getEventType();
    if (fn === 'syncCalendarToSpreadsheet') {
      if (et === ScriptApp.EventType.CLOCK) hasClock = true;
      if (et === ScriptApp.EventType.ON_EVENT_UPDATED) {
        hasCal = true;
        let src = '';
        try {
          src = triggers[i].getTriggerSourceId();
        } catch (e) {
          src = '';
        }
        if (String(src).toLowerCase().replace(/\s/g, '') === wantCalNorm) calendarTriggerMatchesStudio = true;
        lines.push('Trigger: ' + fn + ' | eventType=' + et + (src ? ' | calendarSourceId=' + src : ''));
      } else {
        lines.push('Trigger: ' + fn + ' | eventType=' + et);
      }
    }
    if (fn === 'sendTwoDayReminders') hasReminder = true;
    if (fn === 'archiveEligibleBookings') hasArchive = true;
  }
  if (!hasCal) lines.push('TIP: no ON_EVENT_UPDATED -> run installStudioCalendarOnChangeTrigger()');
  else if (!calendarTriggerMatchesStudio) lines.push('FIX: Calendar trigger is on the wrong calendar. Run reinstallStudioCalendarOnChangeTrigger().');
  if (!hasClock) lines.push('TIP: no CLOCK backup -> run installCalendarSyncTrigger()');
  if (!hasReminder) lines.push('TIP: no daily reminder trigger -> run installTwoDayReminderTrigger()');
  if (!hasArchive) lines.push('TIP: no archive trigger -> run installArchiveOldBookingsTrigger()');
  const out = lines.join('\n');
  Logger.log(out);
  return out;
}

function setBookingAdminSecret() {
  PropertiesService.getScriptProperties().setProperty('BOOKING_ADMIN_SECRET', 'REPLACE_WITH_LONG_RANDOM_SECRET');
}

function seedStudioHoursSheet() {
  const ss = getCRMSpreadsheet();
  let sh = ss.getSheetByName(HOURS_SHEET_NAME);
  if (!sh) sh = ss.insertSheet(HOURS_SHEET_NAME);
  sh.clear();
  sh.appendRow(['day', 'start', 'end']);
  const def = defaultWorkHoursObject_();
  const rows = [];
  Object.keys(def).forEach(function (k) {
    rows.push([parseInt(k, 10), def[k].start, def[k].end]);
  });
  rows.sort(function (a, b) { return a[0] - b[0]; });
  if (rows.length) sh.getRange(2, 1, rows.length, 3).setValues(rows);
}

function ensureArchiveSheet_() {
  const ss = getCRMSpreadsheet();
  let arch = ss.getSheetByName(ARCHIVE_SHEET_NAME);
  const source = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
  if (!arch) arch = ss.insertSheet(ARCHIVE_SHEET_NAME);
  const sourceHeader = source.getRange(1, 1, 1, Math.max(source.getLastColumn(), 1)).getValues()[0];
  const width = Math.max(sourceHeader.length, arch.getLastColumn(), 1);
  if (arch.getLastRow() === 0) {
    const header = sourceHeader.slice();
    while (header.length < width) header.push('');
    arch.getRange(1, 1, 1, width).setValues([header]);
  } else if (arch.getLastColumn() < width) {
    arch.insertColumnsAfter(arch.getLastColumn(), width - arch.getLastColumn());
  }
  return arch;
}

function padRowToWidth_(row, width) {
  const out = row.slice();
  while (out.length < width) out.push('');
  return out;
}

function isAppointmentRowArchiveEligible_(row, nowMs) {
  const status = normalizeSheetStatus_(row[7]);
  if (!status) return false;
  const startMs = appointmentRowStartMs_(row[4], row[5]);
  if (isNaN(startMs)) return false;
  const cutoffMs = nowMs - ARCHIVE_AFTER_PAST_DAYS * 86400000;
  if (startMs >= cutoffMs) return false;
  return true;
}

function archiveEligibleBookings() {
  try { purgeOldInspoPhotos_(); } catch (e) { Logger.log('purgeOldInspoPhotos_ failed: ' + e); }
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) {
    Logger.log('archiveEligibleBookings: skipped (another action is running)');
    return;
  }
  try {
    const ss = getCRMSpreadsheet();
    const live = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
    if (live.getLastRow() < 2) {
      Logger.log('archiveEligibleBookings: no data rows');
      return;
    }
    const arch = ensureArchiveSheet_();
    const data = live.getDataRange().getValues();
    const nowMs = Date.now();
    const moveRows = [];
    const deleteRowNums = [];
    const width = Math.max(live.getLastColumn(), arch.getLastColumn(), data[0].length, 16);
    for (let i = 1; i < data.length; i++) {
      if (!isAppointmentRowArchiveEligible_(data[i], nowMs)) continue;
      moveRows.push(padRowToWidth_(data[i], width));
      deleteRowNums.push(i + 1);
    }
    if (!moveRows.length) {
      Logger.log('archiveEligibleBookings: nothing to archive');
      return;
    }
    arch.getRange(arch.getLastRow() + 1, 1, moveRows.length, width).setValues(moveRows);
    for (let j = deleteRowNums.length - 1; j >= 0; j--) {
      live.deleteRow(deleteRowNums[j]);
    }
    SpreadsheetApp.flush();
    Logger.log('archiveEligibleBookings: moved ' + moveRows.length + ' rows to ' + ARCHIVE_SHEET_NAME);
  } finally {
    lock.releaseLock();
  }
}

function ownerLookupDedupeKeys_(email, phone) {
  const keys = [];
  const em = String(email == null ? '' : email).trim().toLowerCase();
  if (em && em.indexOf('@') > 0) keys.push('e:' + em);
  let dig = String(phone == null ? '' : phone).replace(/\D/g, '');
  if (dig.length === 11 && dig.charAt(0) === '1') dig = dig.slice(1);
  if (dig.length >= 10) keys.push('p:' + dig.slice(-10));
  return keys;
}

function getBookingSheetsForLookup_() {
  const ss = getCRMSpreadsheet();
  const sheets = [];
  const live = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
  if (live) sheets.push(live);
  const arch = ss.getSheetByName(ARCHIVE_SHEET_NAME);
  if (arch) sheets.push(arch);
  return sheets;
}

/**
 * Public "do we recognize this client?" lookup for the booking form. Matches a
 * returning client by phone OR email across current + archived bookings.
 * Privacy-safe: returns ONLY whether we recognize them (plus visit count / last
 * visit) — never echoes a name, phone, or email back. "Last visit" only counts
 * an appointment they actually KEPT (confirmed AND in the past) — never a
 * cancelled/rejected/declined or still-upcoming booking.
 */
function handlePublicClientLookup_(d) {
  // A blocked client is never "recognized": greeting them warmly and then
  // refusing the booking a moment later would be worse than not greeting them
  // at all. Same reply shape as an unknown visitor, so it gives nothing away.
  if (isClientBlocked_(d.phone, d.email)) {
    return jsonResponse_({ status: 'success', recognized: false });
  }
  const inputKeys = ownerLookupDedupeKeys_(d.email, d.phone);
  if (inputKeys.length === 0) {
    return jsonResponse_({ status: 'success', recognized: false });
  }
  const want = Object.create(null);
  for (let i = 0; i < inputKeys.length; i++) want[inputKeys[i]] = true;

  const nowMs = Date.now();
  let recognized = false;
  let visits = 0;
  let lastVisitMs = 0;
  const sheets = getBookingSheetsForLookup_();
  for (let s = 0; s < sheets.length; s++) {
    const data = sheets[s].getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      const rowKeys = ownerLookupDedupeKeys_(data[i][6], data[i][2]); // email col 6, phone col 2
      let hit = false;
      for (let k = 0; k < rowKeys.length; k++) { if (want[rowKeys[k]]) { hit = true; break; } }
      if (!hit) continue;
      recognized = true;
      const status = normalizeSheetStatus_(data[i][7]);
      if (status === 'CONFIRMED' || status === 'CLIENT_CONFIRMED') {
        const apptMs = appointmentRowStartMs_(data[i][4], data[i][5]);
        if (!isNaN(apptMs) && apptMs <= nowMs) {
          visits++;
          if (apptMs > lastVisitMs) lastVisitMs = apptMs;
        }
      }
    }
  }
  return jsonResponse_({
    status: 'success',
    recognized: recognized,
    visits: visits,
    lastBooked: lastVisitMs ? Utilities.formatDate(new Date(lastVisitMs), Session.getScriptTimeZone(), 'MMM d, yyyy') : '',
  });
}

function handleOwnerClientLookup(d) {
  const secret = PropertiesService.getScriptProperties().getProperty('BOOKING_ADMIN_SECRET');
  if (!secret || String(d.adminSecret || '').trim() !== String(secret).trim()) {
    return jsonResponse_({ status: 'error', message: 'unauthorized' });
  }
  const q = String(d.query || '').trim().toLowerCase();
  if (q.length < 2) return jsonResponse_({ status: 'success', matches: [] });

  const rows = [];
  getBookingSheetsForLookup_().forEach(function (sheet) {
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      const name = data[i][1];
      if (name == null || String(name).trim() === '') continue;
      if (String(name).toLowerCase().indexOf(q) < 0) continue;
      const ts = data[i][0];
      let tsMs = 0;
      if (ts instanceof Date && !isNaN(ts.getTime())) tsMs = ts.getTime();
      else {
        const startMs = appointmentRowStartMs_(data[i][4], data[i][5]);
        if (!isNaN(startMs)) tsMs = startMs;
      }
      rows.push({
        name: String(name).trim(),
        phone: String(data[i][2] || '').trim(),
        email: String(data[i][6] || '').trim(),
        tsMs: tsMs,
      });
    }
  });

  // Group rows that share ANY contact key (email or phone) so the same person
  // entered under different names ("Vy", "Vy Be", "Vy Nguyen") collapses into one
  // result. Union-find merges transitive matches (A shares email with B, B shares
  // phone with C => all one person) regardless of row order.
  const parent = Object.create(null);
  function findRoot_(x) {
    while (parent[x] !== x) {
      parent[x] = parent[parent[x]];
      x = parent[x];
    }
    return x;
  }
  function unionKeys_(a, b) {
    parent[findRoot_(a)] = findRoot_(b);
  }

  const candidates = [];
  for (let i = 0; i < rows.length; i++) {
    const keys = ownerLookupDedupeKeys_(rows[i].email, rows[i].phone);
    if (keys.length === 0) continue; // no email/phone to merge or book on
    for (let k = 0; k < keys.length; k++) if (parent[keys[k]] === undefined) parent[keys[k]] = keys[k];
    for (let k = 1; k < keys.length; k++) unionKeys_(keys[0], keys[k]);
    candidates.push({ row: rows[i], keys: keys });
  }

  const groups = Object.create(null);
  for (let i = 0; i < candidates.length; i++) {
    const root = findRoot_(candidates[i].keys[0]);
    (groups[root] = groups[root] || []).push(candidates[i].row);
  }

  const merged = Object.keys(groups).map(function (root) {
    const g = groups[root].slice().sort(function (a, b) { return b.tsMs - a.tsMs; });
    // Canonical name = the one used on the MOST bookings; ties break toward the
    // most recent (g is sorted newest-first). So someone with two "Vy Be"
    // bookings and one "Vy" / one archived "Vy Nguyen" shows as "Vy Be".
    const counts = Object.create(null);
    for (let j = 0; j < g.length; j++) {
      const rn = String(g[j].name || '').trim();
      if (rn) counts[rn] = (counts[rn] || 0) + 1;
    }
    let name = '';
    let bestCount = 0;
    let phone = '';
    let email = '';
    let tsMs = 0;
    for (let j = 0; j < g.length; j++) {
      const r = g[j];
      const rn = String(r.name || '').trim();
      if (rn && counts[rn] > bestCount) {
        bestCount = counts[rn];
        name = rn;
      }
      if (!phone && r.phone) phone = r.phone;
      if (!email && r.email) email = r.email;
      if (r.tsMs > tsMs) tsMs = r.tsMs;
    }
    return { name: name, phone: phone, email: email, tsMs: tsMs };
  });

  merged.sort(function (a, b) { return b.tsMs - a.tsMs; });
  const matches = merged.slice(0, 15).map(function (m) {
    return {
      name: m.name,
      phone: m.phone,
      email: m.email,
      lastBooked: m.tsMs ? Utilities.formatDate(new Date(m.tsMs), Session.getScriptTimeZone(), 'MMM d, yyyy') : '',
    };
  });
  return jsonResponse_({ status: 'success', matches: matches });
}

function handleOwnerProposeAlternate(d) {
  if (!d.eventId || !d.ownerToken || !d.proposedDate || !d.proposedTime) {
    return jsonResponse_({ status: 'error', message: 'missing_fields' });
  }
  const ss = getCRMSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
  const data = sheet.getDataRange().getValues();
  let rowIndex = -1;
  let clientEmail = '';
  let clientName = '';
  let service = '';
  let origDateVal = '';
  let origTimeStr = '';
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][8]) !== String(d.eventId)) continue;
    if (!tokenMatches(data[i][9], d.ownerToken)) return jsonResponse_({ status: 'error', message: 'invalid_token' });
    rowIndex = i + 1;
    const st = data[i][7];
    if (st !== 'PENDING') {
      if (st === 'MOD_PROPOSED') return jsonResponse_({ status: 'error', message: 'already_proposed' });
      return jsonResponse_({ status: 'error', message: 'not_pending' });
    }
    clientName = data[i][1];
    clientEmail = data[i][6];
    service = data[i][3];
    origDateVal = data[i][4];
    origTimeStr = data[i][5];
    break;
  }
  if (rowIndex < 0) return jsonResponse_({ status: 'error', message: 'not_found' });
  const pds = d.proposedDate.toString().split('T')[0];
  const propTimeTrim = String(d.proposedTime).trim();
  const testStart = parseYmdAndTimeLocal_(pds, convertTo24Hour(propTimeTrim));
  if (isNaN(testStart.getTime())) return jsonResponse_({ status: 'error', message: 'bad_datetime' });
  const calPropose = CalendarApp.getCalendarById(CALENDAR_ID);
  const pendingEvPropose = calPropose.getEventById(d.eventId);
  const proposeDurMin = pendingEvPropose ? effectiveDurationMinutesFromEvent_(pendingEvPropose) : 60;
  const proposeSlotEnd = new Date(testStart.getTime() + proposeDurMin * 60000);
  if (slotOverlapsExistingCalendarEvents_(testStart, proposeSlotEnd, [d.eventId])) {
    return jsonResponse_({ status: 'error', message: 'slot_unavailable' });
  }
  const tz = Session.getScriptTimeZone();
  const pdate = new Date(pds + 'T12:00:00');
  const modTok = generateActionToken();
  sheet.getRange(rowIndex, 12).setValue(pdate);
  sheet.getRange(rowIndex, 13).setValue(propTimeTrim);
  sheet.getRange(rowIndex, 14).setValue(modTok);
  sheet.getRange(rowIndex, 8).setValue('MOD_PROPOSED');
  SpreadsheetApp.flush();
  const origNeatD = formatSheetDateForEmail(origDateVal);
  const origNeatT = formatSheetTimeForEmail(origTimeStr);
  const newNeatD = Utilities.formatDate(pdate, tz, 'EEEE, MMMM d, yyyy');
  if (clientEmail && !appointmentRowPassed_(origDateVal, origTimeStr)) {
    const html = getAlternateProposalClientEmailHtml(clientName, origNeatD, origNeatT, newNeatD, propTimeTrim, service, d.eventId, modTok);
    MailApp.sendEmail({ to: clientEmail, name: "Roni's Nail Studio", subject: "Suggested appointment time — Roni's Nail Studio", htmlBody: html });
  }
  MailApp.sendEmail({
    to: MY_EMAIL,
    subject: 'Alternate time proposed to client: ' + clientName,
    htmlBody:
      '<p style="font-family:sans-serif;">Proposed <strong>' +
      escapeHtml(newNeatD) +
      ' at ' +
      escapeHtml(propTimeTrim) +
      '</strong> to ' +
      escapeHtml(clientName) +
      ' (was ' +
      escapeHtml(origNeatD) +
      ' at ' +
      escapeHtml(origNeatT) +
      ').</p>',
  });
  return jsonResponse_({ status: 'success' });
}

function handleOwnerDirectBooking(d) {
  const secret = PropertiesService.getScriptProperties().getProperty('BOOKING_ADMIN_SECRET');
  if (!secret || String(d.adminSecret || '').trim() !== String(secret).trim()) {
    return jsonResponse_({ status: 'error', message: 'unauthorized' });
  }
  const clientName = String(d.clientName || '').trim();
  const phone = normalizeStoredPhone_(d.phone);
  const email = String(d.email || '').trim();
  const service = String(d.service || '').trim();
  if (!clientName || !email || !service) return jsonResponse_({ status: 'error', message: 'missing_fields' });
  const dateStr = d.date ? String(d.date).split('T')[0].trim() : '';
  const timeStr = String(d.time || '').trim();
  if (!dateStr || !/^\d{4}-\d{2}-\d{2}$/.test(dateStr) || !timeStr) return jsonResponse_({ status: 'error', message: 'bad_datetime' });
  const start = parseYmdAndTimeLocal_(dateStr, convertTo24Hour(timeStr));
  if (isNaN(start.getTime())) return jsonResponse_({ status: 'error', message: 'bad_datetime' });
  const durMin = clampDurationMinutes_(d.durationMinutes);
  const end = new Date(start.getTime() + durMin * 60000);
  const actionToken = generateActionToken();
  const ss = getCRMSpreadsheet();
  const s = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
  const row = s.getLastRow() + 1;
  const apptNote = String(d.apptNote || '').trim();
  s.appendRow([new Date(), clientName, phone, service, start, timeStr, email, 'CONFIRMED', '', actionToken, '', '', '', '', '']);
  if (apptNote) s.getRange(row, SHEET_COL_APPT_NOTE).setValue(apptNote);
  const c = CalendarApp.getCalendarById(CALENDAR_ID);
  const desc =
    'Client: ' + clientName +
    '\nPhone: ' + phone +
    '\nEmail: ' + email +
    '\nService: ' + service +
    '\nDuration: ' + durMin + ' minutes' +
    (apptNote ? '\nNote: ' + apptNote : '') +
    '\n\nBooked via Roni\'s Nail Studio website (admin booking page).' +
    '\n(Google Calendar may list the Google account that runs this script as the creator; that is normal for studio automation.)' +
    '\nDurationMinutes: ' + durMin;
  markInternalCalendarMutation_();
  const ev = c.createEvent(clientName, start, end, { description: desc });
  if (ev && typeof ev.setDescription === 'function') ev.setDescription(desc);
  const tz = Session.getScriptTimeZone();
  const neatTime = Utilities.formatDate(start, tz, 'h:mm a');
  applyBookingLocationToEvent_(ev, neatTime, service);
  s.getRange(row, 9).setValue(ev.getId());
  SpreadsheetApp.flush();
  clearBookingEndpointCaches_();
  const neatD = Utilities.formatDate(start, tz, 'EEEE, MMMM d, yyyy');
  // No client email when logging a past-dated appointment (backfilling a record).
  if (!appointmentStartPassed_(start.getTime())) {
    const acceptEmailHtml = getConfirmedEmailHtml(clientName, neatD, neatTime, service);
    MailApp.sendEmail({ to: email, name: "Roni's Nail Studio", subject: "Appointment Confirmed: Roni's Nail Studio", htmlBody: acceptEmailHtml });
  }
  const ownerRows = emailDetailRow('Client', clientName) + emailDetailRow('When', neatD + ' · ' + neatTime) + emailDetailRow('Service', service) + emailDetailRow('Email', email);
  MailApp.sendEmail({
    to: MY_EMAIL,
    subject: 'Studio booked (admin): ' + clientName,
    htmlBody: '<p style="font-family:sans-serif;">You added a confirmed appointment from the admin page.</p><table style="width:100%;border-collapse:collapse;margin-top:12px;background:#fafafa;border-radius:8px;"><tbody>' + ownerRows + '</tbody></table>',
  });
  return jsonResponse_({ status: 'success' });
}

/**
 * Create a time block (admin app). Writes a BLOCKED sheet row + a real calendar
 * event, so the website's busy feed automatically hides those slots from
 * clients (the feed is built from calendar events). No emails — it's the owner
 * blocking out her own time. BLOCKED rows are invisible to the calendar sync,
 * the 2-day reminder job, and all client-facing flows (their status checks all
 * enumerate specific statuses). Deliberately no studio-hours or overlap
 * validation: blocking time over/outside anything is the owner's call.
 * Admin-secret gated.
 */
function handleOwnerCreateBlock(d) {
  const secret = PropertiesService.getScriptProperties().getProperty('BOOKING_ADMIN_SECRET');
  if (!secret || String(d.adminSecret || '').trim() !== String(secret).trim()) {
    return jsonResponse_({ status: 'error', message: 'unauthorized' });
  }
  const label = String(d.label || '').trim() || 'Blocked';
  const dateStr = d.date ? String(d.date).split('T')[0].trim() : '';
  const timeStr = String(d.time || '').trim();
  if (!dateStr || !/^\d{4}-\d{2}-\d{2}$/.test(dateStr) || !timeStr) {
    return jsonResponse_({ status: 'error', message: 'bad_datetime' });
  }
  const start = parseYmdAndTimeLocal_(dateStr, convertTo24Hour(timeStr));
  if (isNaN(start.getTime())) return jsonResponse_({ status: 'error', message: 'bad_datetime' });
  const durMin = clampDurationMinutes_(d.durationMinutes);
  const end = new Date(start.getTime() + durMin * 60000);

  const ss = getCRMSpreadsheet();
  const s = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
  const row = s.getLastRow() + 1;
  s.appendRow([new Date(), label, '', '', start, timeStr, '', 'BLOCKED', '', '', '', '', '', '', '']);
  // Blocks go on the blocks calendar, not the bookings calendar, so Google
  // Calendar paints them in that calendar's colour (Cherry Blossom) instead of
  // the bookings calendar's Wisteria. See BLOCKS_CALENDAR_ID.
  const c = CalendarApp.getCalendarById(BLOCKS_CALENDAR_ID);
  if (!c) return jsonResponse_({ status: 'error', message: 'blocks_calendar_missing' });
  const desc = 'Time block created from the admin app.\nDurationMinutes: ' + durMin;
  markInternalCalendarMutation_();
  const ev = c.createEvent(label, start, end, { description: desc });
  s.getRange(row, 9).setValue(ev.getId());
  SpreadsheetApp.flush();
  clearBookingEndpointCaches_();
  return jsonResponse_({ status: 'success', eventId: ev.getId() });
}

/** The BlockedClients tab, created on first use so no manual sheet setup is needed. */
function getBlockedSheet_() {
  const ss = getCRMSpreadsheet();
  let sh = ss.getSheetByName(BLOCKED_SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(BLOCKED_SHEET_NAME);
    sh.appendRow(['phone', 'email', 'name', 'reason', 'blockedAt']);
    sh.setFrozenRows(1);
    // Phone is digits-only text; left as a number Sheets would strip leading
    // zeros and mangle long numbers into scientific notation.
    sh.getRange(1, 1, sh.getMaxRows(), 1).setNumberFormat('@');
  }
  return sh;
}

/**
 * Digits only, with the US country code stripped, so every way the same number
 * gets typed collapses to one value: "(339) 237-8537", "3392378537",
 * "+1 339-237-8537" and "13392378537" all become "3392378537".
 *
 * Only the leading 1 on an 11-digit number is dropped — a bare 10-digit number
 * starting with 1 isn't a country code, and other countries' numbers are left
 * alone rather than mangled.
 */
function normalizePhoneDigits_(raw) {
  var digits = String(raw == null ? '' : raw).replace(/\D/g, '');
  if (digits.length === 11 && digits.charAt(0) === '1') digits = digits.slice(1);
  return digits;
}

/**
 * Formats a 10-digit US phone number (or 11 digits starting with 1) as
 * XXX-XXX-XXXX. Returns '' if the input is not a valid 10-digit US number.
 */
function formatDashedPhone_(raw) {
  var digits = normalizePhoneDigits_(raw);
  if (digits.length !== 10) return '';
  return digits.slice(0, 3) + '-' + digits.slice(3, 6) + '-' + digits.slice(6);
}

/**
 * For owner/admin edits: converts any 10-digit (or 1+10-digit) phone to
 * XXX-XXX-XXXX; leaves blank or non-standard values trimmed as-is so an owner
 * note/international number is never silently dropped.
 */
function normalizeStoredPhone_(raw) {
  var s = String(raw == null ? '' : raw).trim();
  if (!s) return '';
  return formatDashedPhone_(s) || s;
}

const PHONE_DASH_BACKFILL_PROP = 'PHONE_DASH_BACKFILL_V1';

function backfillSheetPhoneCol_(sheet, colOneBased) {
  if (!sheet || sheet.getLastRow() < 2) return { updated: 0, skipped: 0 };
  var range = sheet.getRange(2, colOneBased, sheet.getLastRow() - 1, 1);
  var vals = range.getValues();
  var updated = 0;
  var skipped = 0;
  var dirty = false;
  for (var i = 0; i < vals.length; i++) {
    var raw = String(vals[i][0] == null ? '' : vals[i][0]).trim();
    if (!raw || /^\d{3}-\d{3}-\d{4}$/.test(raw)) continue;
    var formatted = formatDashedPhone_(raw);
    if (formatted) {
      vals[i][0] = formatted;
      dirty = true;
      updated++;
    } else {
      skipped++;
    }
  }
  if (dirty) {
    range.setNumberFormat('@');
    range.setValues(vals);
  }
  return { updated: updated, skipped: skipped };
}

/**
 * One-time automatic migration: updates any existing client phone numbers in
 * Bookings, BookingsArchive, and Waitlist that don't yet have dashes into
 * XXX-XXX-XXXX format. Guarded by ScriptProperties + LockService so it runs
 * exactly once under the studio account.
 */
function backfillPhoneNumberDashes_(forceRun) {
  try {
    var props = PropertiesService.getScriptProperties();
    if (!forceRun && props.getProperty(PHONE_DASH_BACKFILL_PROP)) return null;
    if (!forceRun && Session.getEffectiveUser().getEmail().toLowerCase() !== 'ronisnailstudio@gmail.com') return null;
    var lock = LockService.getScriptLock();
    if (!lock.tryLock(5000)) return null;
    try {
      if (!forceRun && props.getProperty(PHONE_DASH_BACKFILL_PROP)) return null;
      var ss = getCRMSpreadsheet();
      var bookingsRes = backfillSheetPhoneCol_(ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0], 3);
      var archiveRes = backfillSheetPhoneCol_(ss.getSheetByName(ARCHIVE_SHEET_NAME), 3);
      var waitlistRes = backfillSheetPhoneCol_(ss.getSheetByName(WAITLIST_SHEET_NAME), 4);
      var totalUpdated = bookingsRes.updated + archiveRes.updated + waitlistRes.updated;
      if (totalUpdated > 0) {
        SpreadsheetApp.flush();
        clearBookingEndpointCaches_();
      }
      var summary = {
        ranAt: new Date().toISOString(),
        bookingsUpdated: bookingsRes.updated,
        archiveUpdated: archiveRes.updated,
        waitlistUpdated: waitlistRes.updated,
        skipped: bookingsRes.skipped + archiveRes.skipped + waitlistRes.skipped,
      };
      props.setProperty(PHONE_DASH_BACKFILL_PROP, JSON.stringify(summary));
      return summary;
    } finally {
      lock.releaseLock();
    }
  } catch (e) {
    Logger.log('backfillPhoneNumberDashes_ failed: ' + e);
    return null;
  }
}

/** Non-PII status of the one-time phone-dash backfill. */
function phoneDashBackfillStatus_() {
  var raw = PropertiesService.getScriptProperties().getProperty(PHONE_DASH_BACKFILL_PROP);
  if (!raw) return { state: 'pending' };
  try {
    var parsed = JSON.parse(raw);
    parsed.state = 'done';
    return parsed;
  } catch (_) {
    return { state: 'done', raw: raw };
  }
}

/**
 * Is this person barred from booking? Either a matching phone or a matching
 * email is enough. Fails OPEN on any error — a spreadsheet hiccup must never
 * turn into "nobody can book".
 */
function isClientBlocked_(phone, email) {
  try {
    const wantPhone = normalizePhoneDigits_(phone);
    const wantEmail = String(email == null ? '' : email).trim().toLowerCase();
    if (!wantPhone && !wantEmail) return false;
    const data = getBlockedSheet_().getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      const p = normalizePhoneDigits_(data[i][0]);
      const e = String(data[i][1] == null ? '' : data[i][1]).trim().toLowerCase();
      if (wantPhone && p && p === wantPhone) return true;
      if (wantEmail && e && e === wantEmail) return true;
    }
  } catch (err) {
    Logger.log('isClientBlocked_ error (allowing booking): ' + err);
  }
  return false;
}

function handleOwnerListBlocked(d) {
  const secret = PropertiesService.getScriptProperties().getProperty('BOOKING_ADMIN_SECRET');
  if (!secret || String(d.adminSecret || '').trim() !== String(secret).trim()) {
    return jsonResponse_({ status: 'error', message: 'unauthorized' });
  }
  const data = getBlockedSheet_().getDataRange().getValues();
  const out = [];
  for (var i = 1; i < data.length; i++) {
    const phone = normalizePhoneDigits_(data[i][0]);
    const email = String(data[i][1] == null ? '' : data[i][1]).trim();
    if (!phone && !email) continue;
    const at = data[i][4];
    out.push({
      phone: phone,
      email: email,
      name: String(data[i][2] || '').trim(),
      reason: String(data[i][3] || '').trim(),
      blockedAtMs: at instanceof Date && !isNaN(at.getTime()) ? at.getTime() : null,
    });
  }
  out.sort(function (a, b) { return (b.blockedAtMs || 0) - (a.blockedAtMs || 0); });
  return jsonResponse_({ status: 'success', blocked: out });
}

/**
 * Block someone from booking themselves. Also drops them off the cancellation
 * list — otherwise the next opening would email an invite to someone who then
 * can't use it.
 */
function handleOwnerBlockClient(d) {
  const secret = PropertiesService.getScriptProperties().getProperty('BOOKING_ADMIN_SECRET');
  if (!secret || String(d.adminSecret || '').trim() !== String(secret).trim()) {
    return jsonResponse_({ status: 'error', message: 'unauthorized' });
  }
  const phone = normalizePhoneDigits_(d.phone);
  const email = String(d.email || '').trim();
  if (!phone && !email) return jsonResponse_({ status: 'error', message: 'missing_fields' });

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(WEB_ACTION_LOCK_TIMEOUT_MS)) {
    return jsonResponse_({ status: 'error', message: 'server_busy' });
  }
  try {
    const sh = getBlockedSheet_();
    const data = sh.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      const p = normalizePhoneDigits_(data[i][0]);
      const e = String(data[i][1] == null ? '' : data[i][1]).trim().toLowerCase();
      if ((phone && p === phone) || (email && e === email.toLowerCase())) {
        return jsonResponse_({ status: 'success', already: true });
      }
    }
    sh.appendRow([phone, email, String(d.clientName || '').trim(), String(d.reason || '').trim(), new Date()]);
    SpreadsheetApp.flush();

    // Take them off the cancellation list too.
    try {
      const wl = getWaitlistSheet_();
      const wdata = wl.getDataRange().getValues();
      for (var w = wdata.length - 1; w >= 1; w--) {
        const we = String(wdata[w][2] || '').trim().toLowerCase();
        const wp = normalizePhoneDigits_(wdata[w][3]);
        if ((email && we === email.toLowerCase()) || (phone && wp && wp === phone)) wl.deleteRow(w + 1);
      }
      SpreadsheetApp.flush();
    } catch (wlErr) {
      Logger.log('handleOwnerBlockClient: waitlist cleanup skipped: ' + wlErr);
    }
  } finally {
    lock.releaseLock();
  }
  return jsonResponse_({ status: 'success' });
}

function handleOwnerUnblockClient(d) {
  const secret = PropertiesService.getScriptProperties().getProperty('BOOKING_ADMIN_SECRET');
  if (!secret || String(d.adminSecret || '').trim() !== String(secret).trim()) {
    return jsonResponse_({ status: 'error', message: 'unauthorized' });
  }
  const phone = normalizePhoneDigits_(d.phone);
  const email = String(d.email || '').trim().toLowerCase();
  if (!phone && !email) return jsonResponse_({ status: 'error', message: 'missing_fields' });

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(WEB_ACTION_LOCK_TIMEOUT_MS)) {
    return jsonResponse_({ status: 'error', message: 'server_busy' });
  }
  try {
    const sh = getBlockedSheet_();
    const data = sh.getDataRange().getValues();
    for (var i = data.length - 1; i >= 1; i--) {
      const p = normalizePhoneDigits_(data[i][0]);
      const e = String(data[i][1] == null ? '' : data[i][1]).trim().toLowerCase();
      // Both must match when both were recorded, so unblocking one person can't
      // silently clear someone else who shares a phone (family members do).
      const phoneHit = phone && p === phone;
      const emailHit = email && e === email;
      if (phoneHit || emailHit) sh.deleteRow(i + 1);
    }
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return jsonResponse_({ status: 'success' });
}

/** The Waitlist tab, created on first use so no manual sheet setup is needed. */
function getWaitlistSheet_() {
  const ss = getCRMSpreadsheet();
  let sh = ss.getSheetByName(WAITLIST_SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(WAITLIST_SHEET_NAME);
    sh.appendRow(['joined', 'name', 'email', 'phone', 'service', 'fromDate', 'toDate', 'notes', 'status']);
    sh.setFrozenRows(1);
    // fromDate/toDate are yyyy-MM-dd strings; keep them text so Sheets can't
    // turn them into serials (see sheetCellToScheduleKey_ for that same trap).
    sh.getRange(1, 6, sh.getMaxRows(), 2).setNumberFormat('@');
  }
  return sh;
}

/**
 * Normalize a waitlist date cell to yyyy-MM-dd. Sheets re-parses date-looking
 * strings into real Date values, and blindly stringifying one gives
 * "Fri Aug 14 2026 00:00:00 GMT-0400 (…)" — which is what leaked into the app.
 * Returns '' for anything unusable, which the UI reads as "any date".
 */
function waitlistCellToYmd_(raw) {
  if (raw instanceof Date && !isNaN(raw.getTime())) {
    return Utilities.formatDate(raw, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  const s = String(raw == null ? '' : raw).trim();
  if (!s) return '';
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
  const parsed = new Date(s);
  if (!isNaN(parsed.getTime())) return Utilities.formatDate(parsed, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return '';
}

function waitlistRowToEntry_(row, rowIndex) {
  return {
    rowIndex: rowIndex,
    joinedMs: row[0] instanceof Date ? row[0].getTime() : null,
    name: String(row[1] || '').trim(),
    email: String(row[2] || '').trim(),
    phone: String(row[3] || '').trim(),
    service: String(row[4] || '').trim(),
    fromDate: waitlistCellToYmd_(row[5]),
    toDate: waitlistCellToYmd_(row[6]),
    notes: String(row[7] || '').trim(),
    status: normalizeSheetStatus_(row[8]) || 'ACTIVE',
  };
}

/** Does a waitlist entry want a slot on `ymd`? Blank dates mean "any time". */
function waitlistEntryWantsDate_(entry, ymd) {
  if (entry.fromDate && ymd < entry.fromDate) return false;
  if (entry.toDate && ymd > entry.toDate) return false;
  return true;
}

/**
 * Client joins the cancellation list from the website. Public (no token): it
 * only ever appends a request, and the reply reveals nothing about the calendar.
 */
function handlePublicJoinWaitlist_(d) {
  const name = String(d.clientName || '').trim();
  const email = String(d.email || '').trim();
  if (!name || !email || email.indexOf('@') < 0) {
    return jsonResponse_({ status: 'error', message: 'missing_fields' });
  }
  const rawPhone = String(d.phone || '').trim();
  const formattedPhone = rawPhone ? formatDashedPhone_(rawPhone) : '';
  if (rawPhone && !formattedPhone) {
    return jsonResponse_({ status: 'error', message: 'bad_phone' });
  }
  // Blocked clients can't slip in the side door — a waitlist blast would
  // otherwise hand them a booking link.
  if (isClientBlocked_(formattedPhone, email)) {
    return jsonResponse_({ status: 'error', message: 'blocked' });
  }
  const ymdOk = function (s) { return /^\d{4}-\d{2}-\d{2}$/.test(s); };
  const fromDate = ymdOk(String(d.fromDate || '').trim()) ? String(d.fromDate).trim() : '';
  const toDate = ymdOk(String(d.toDate || '').trim()) ? String(d.toDate).trim() : '';

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(WEB_ACTION_LOCK_TIMEOUT_MS)) {
    return jsonResponse_({ status: 'error', message: 'server_busy' });
  }
  try {
    const sh = getWaitlistSheet_();
    const data = sh.getDataRange().getValues();
    // Re-joining just refreshes the existing entry rather than stacking
    // duplicates that would each get their own copy of every blast.
    for (var i = 1; i < data.length; i++) {
      const e = waitlistRowToEntry_(data[i], i + 1);
      if (e.email.toLowerCase() === email.toLowerCase() && e.status === 'ACTIVE') {
        sh.getRange(i + 1, 1, 1, 9).setValues([[
          new Date(), name, email, formattedPhone, String(d.service || '').trim(),
          fromDate, toDate, String(d.notes || '').trim(), 'ACTIVE',
        ]]);
        SpreadsheetApp.flush();
        return jsonResponse_({ status: 'success', updated: true });
      }
    }
    sh.appendRow([
      new Date(), name, email, formattedPhone, String(d.service || '').trim(),
      fromDate, toDate, String(d.notes || '').trim(), 'ACTIVE',
    ]);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  MailApp.sendEmail({
    to: MY_EMAIL,
    subject: 'Cancellation list: ' + name,
    htmlBody:
      '<p style="font-family:sans-serif;">Someone joined your cancellation list.</p>' +
      '<table style="width:100%;border-collapse:collapse;margin-top:12px;background:#fafafa;border-radius:8px;"><tbody>' +
      emailDetailRow('Name', name) +
      emailDetailRow('Email', email) +
      emailDetailRow('Phone', formattedPhone || '—') +
      emailDetailRow('Service', String(d.service || '').trim() || 'Any') +
      emailDetailRow('Dates', (fromDate || 'any') + ' → ' + (toDate || 'any')) +
      '</tbody></table>' +
      (String(d.notes || '').trim()
        ? '<p style="font-family:sans-serif;"><strong>Note:</strong> ' + escapeHtml(String(d.notes).trim()) + '</p>'
        : ''),
  });
  pushToOwner_(
    'New on your cancellation list',
    name + ' is waiting' + (fromDate || toDate ? ' for ' + (fromDate || 'any') + ' → ' + (toDate || 'any') : ' for any opening') + '.',
    { type: 'waitlist' }
  );
  return jsonResponse_({ status: 'success' });
}

function handleOwnerListWaitlist(d) {
  const secret = PropertiesService.getScriptProperties().getProperty('BOOKING_ADMIN_SECRET');
  if (!secret || String(d.adminSecret || '').trim() !== String(secret).trim()) {
    return jsonResponse_({ status: 'error', message: 'unauthorized' });
  }
  const sh = getWaitlistSheet_();
  const data = sh.getDataRange().getValues();
  const out = [];
  for (var i = 1; i < data.length; i++) {
    const e = waitlistRowToEntry_(data[i], i + 1);
    if (!e.email || e.status !== 'ACTIVE') continue;
    out.push(e);
  }
  return jsonResponse_({ status: 'success', waitlist: out });
}

function handleOwnerRemoveWaitlist(d) {
  const secret = PropertiesService.getScriptProperties().getProperty('BOOKING_ADMIN_SECRET');
  if (!secret || String(d.adminSecret || '').trim() !== String(secret).trim()) {
    return jsonResponse_({ status: 'error', message: 'unauthorized' });
  }
  const email = String(d.email || '').trim().toLowerCase();
  if (!email) return jsonResponse_({ status: 'error', message: 'missing_fields' });
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(WEB_ACTION_LOCK_TIMEOUT_MS)) {
    return jsonResponse_({ status: 'error', message: 'server_busy' });
  }
  try {
    const sh = getWaitlistSheet_();
    const data = sh.getDataRange().getValues();
    for (var i = data.length - 1; i >= 1; i--) {
      if (String(data[i][2] || '').trim().toLowerCase() === email) sh.deleteRow(i + 1);
    }
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return jsonResponse_({ status: 'success' });
}

/**
 * Blast a freed-up slot to everyone on the cancellation list who wants that date.
 *
 * Creates ONE held invite and emails the SAME link to every match — first to
 * fill in their details wins, and handleClaimInvite's in-lock status re-check
 * means the losers get a clean "already claimed" page rather than a double
 * booking. Returns how many were emailed so the app can say so.
 */
function handleOwnerNotifyWaitlist(d) {
  const secret = PropertiesService.getScriptProperties().getProperty('BOOKING_ADMIN_SECRET');
  if (!secret || String(d.adminSecret || '').trim() !== String(secret).trim()) {
    return jsonResponse_({ status: 'error', message: 'unauthorized' });
  }
  const dateStr = d.date ? String(d.date).split('T')[0].trim() : '';
  const timeStr = String(d.time || '').trim();
  const service = String(d.service || '').trim() || 'Your appointment';
  if (!dateStr || !/^\d{4}-\d{2}-\d{2}$/.test(dateStr) || !timeStr) {
    return jsonResponse_({ status: 'error', message: 'bad_datetime' });
  }

  const sh = getWaitlistSheet_();
  const data = sh.getDataRange().getValues();
  const targets = [];
  for (var i = 1; i < data.length; i++) {
    const e = waitlistRowToEntry_(data[i], i + 1);
    if (!e.email || e.status !== 'ACTIVE') continue;
    if (!waitlistEntryWantsDate_(e, dateStr)) continue;
    targets.push(e);
  }
  if (!targets.length) return jsonResponse_({ status: 'success', notified: 0 });

  // Reuse the curated-link machinery so the slot is genuinely held while the
  // list races for it — otherwise the website could sell it out from under them.
  const created = handleOwnerCreateInvite({
    adminSecret: d.adminSecret,
    service: service,
    date: dateStr,
    time: timeStr,
    durationMinutes: d.durationMinutes,
    label: 'Cancellation list',
  });
  const createdObj = JSON.parse(created.getContent());
  if (createdObj.status !== 'success') return created;

  const tz = Session.getScriptTimeZone();
  const start = parseYmdAndTimeLocal_(dateStr, convertTo24Hour(timeStr));
  const neatD = Utilities.formatDate(start, tz, 'EEEE, MMMM d, yyyy');
  const neatTime = Utilities.formatDate(start, tz, 'h:mm a');
  let sent = 0;
  for (var t = 0; t < targets.length; t++) {
    try {
      MailApp.sendEmail({
        to: targets[t].email,
        name: "Roni's Nail Studio",
        subject: 'A spot just opened — ' + neatD,
        htmlBody: getWaitlistOpeningEmailHtml(targets[t].name, neatD, neatTime, service, createdObj.url),
      });
      sent++;
    } catch (mailErr) {
      Logger.log('handleOwnerNotifyWaitlist: email failed for ' + targets[t].email + ': ' + mailErr);
    }
  }
  return jsonResponse_({ status: 'success', notified: sent, url: createdObj.url, eventId: createdObj.eventId });
}

function getWaitlistOpeningEmailHtml(name, date, time, service, url) {
  const n = escapeHtml(String(name || '').trim() || 'there');
  const rows = emailDetailRow('Date', date) + emailDetailRow('Time', time) + emailDetailRow('Service', service) + emailDetailRow('Location', STUDIO_ADDRESS);
  return '<div style="font-family:sans-serif;padding:32px;max-width:450px;margin:auto;border:1px solid #eaeaea;border-radius:12px;">' +
    '<h2 style="color:#111;font-weight:600;font-size:20px;text-align:center;line-height:1.35;margin-bottom:20px;">A spot just opened up</h2>' +
    '<p style="font-size:16px;color:#1a1a1a;line-height:1.6;">Hi ' + n + ',</p>' +
    '<p style="font-size:16px;color:#1a1a1a;line-height:1.6;">You asked to hear about cancellations — this time just became available. ' +
    'It\'s <strong>first come, first served</strong>, so grab it now if it works for you.</p>' +
    '<table style="width:100%;border-collapse:collapse;background:#fafafa;border-radius:8px;margin:20px 0;" cellpadding="0" cellspacing="0" role="presentation"><tbody>' + rows + '</tbody></table>' +
    '<div style="text-align:center;"><a href="' + url + '" style="background-color:#111;color:white;padding:14px;text-decoration:none;border-radius:8px;font-weight:600;display:block;">Claim this appointment</a></div>' +
    '<p style="font-size:13px;color:#999;text-align:center;margin-top:24px;">If someone books it first you\'ll see a note on that page — you\'ll stay on the list for the next opening.</p>' +
    '<p style="font-size:13px;color:#999;text-align:center;">Roni\'s Nail Studio</p></div>';
}

function buildInviteUrl_(eventId, token) {
  const qs = 'eventId=' + encodeURIComponent(eventId) + '&token=' + encodeURIComponent(token);
  return INVITE_PAGE_BASE.indexOf('?') >= 0 ? INVITE_PAGE_BASE + '&' + qs : INVITE_PAGE_BASE + '?' + qs;
}

/**
 * Create a curated booking link (admin app).
 *
 * Roni picks the date/time/service herself, and this returns a one-off URL she
 * sends the client; they only fill in their own details to claim it. Lets her
 * offer a slot that isn't publicly bookable (outside the booking window, or a
 * waitlist slot that just freed up) without handing over her whole calendar.
 *
 * The slot is HELD immediately — a real calendar event plus an INVITED row —
 * so nothing else can take it while she waits for a reply, and so the hold is
 * visible on her calendar and cancellable like any other booking. Status
 * INVITED is deliberately absent from every other flow's status list (sync,
 * reminders, public availability by status), so a hold can't be emailed about
 * or reminded on. No email is sent here; she shares the link herself.
 */
function handleOwnerCreateInvite(d) {
  const secret = PropertiesService.getScriptProperties().getProperty('BOOKING_ADMIN_SECRET');
  if (!secret || String(d.adminSecret || '').trim() !== String(secret).trim()) {
    return jsonResponse_({ status: 'error', message: 'unauthorized' });
  }
  const service = String(d.service || '').trim();
  if (!service) return jsonResponse_({ status: 'error', message: 'missing_fields' });
  const dateStr = d.date ? String(d.date).split('T')[0].trim() : '';
  const timeStr = String(d.time || '').trim();
  if (!dateStr || !/^\d{4}-\d{2}-\d{2}$/.test(dateStr) || !timeStr) {
    return jsonResponse_({ status: 'error', message: 'bad_datetime' });
  }
  const start = parseYmdAndTimeLocal_(dateStr, convertTo24Hour(timeStr));
  if (isNaN(start.getTime())) return jsonResponse_({ status: 'error', message: 'bad_datetime' });
  const durMin = clampDurationMinutes_(d.durationMinutes);
  const end = new Date(start.getTime() + durMin * 60000);
  // A label purely for her own calendar/list while the invite is outstanding.
  const label = String(d.label || '').trim();

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(WEB_ACTION_LOCK_TIMEOUT_MS)) {
    return jsonResponse_({ status: 'error', message: 'server_busy' });
  }
  let url, token, eventId;
  try {
    if (slotOverlapsExistingCalendarEvents_(start, end, [])) {
      return jsonResponse_({ status: 'error', message: 'slot_unavailable' });
    }
    token = generateActionToken();
    const ss = getCRMSpreadsheet();
    const s = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
    const row = s.getLastRow() + 1;
    s.appendRow([new Date(), label || 'Booking link', '', service, start, timeStr, '', 'INVITED', '', token, '', '', '', '', '']);

    const c = CalendarApp.getCalendarById(CALENDAR_ID);
    const desc =
      'Held for a curated booking link sent from the admin app.' +
      '\nService: ' + service +
      (label ? '\nFor: ' + label : '') +
      '\nAwaiting the client to fill in their details.' +
      '\nDurationMinutes: ' + durMin;
    markInternalCalendarMutation_();
    const ev = c.createEvent('HOLD: ' + (label || 'booking link'), start, end, { description: desc });
    try {
      ev.setColor(PENDING_COLOR);
    } catch (colErr) {
      Logger.log('handleOwnerCreateInvite: setColor skipped: ' + colErr);
    }
    eventId = ev.getId();
    s.getRange(row, 9).setValue(eventId);
    SpreadsheetApp.flush();
    clearBookingEndpointCaches_();
    url = buildInviteUrl_(eventId, token);
  } finally {
    lock.releaseLock();
  }
  const tz = Session.getScriptTimeZone();
  return jsonResponse_({
    status: 'success',
    url: url,
    eventId: eventId,
    token: token,
    dateLabel: Utilities.formatDate(start, tz, 'EEEE, MMMM d, yyyy'),
    timeLabel: Utilities.formatDate(start, tz, 'h:mm a'),
  });
}

/**
 * Public read of one invite, for the invite.html landing page. Token-gated and
 * deliberately thin: it exposes only what the page must render (when, what,
 * how long) and never the client details of a claimed booking.
 */
function handleInviteDetailsGet_(e) {
  const eventId = String(e.parameter.eventId || '').trim();
  const token = String(e.parameter.token || '').trim();
  const callback = e.parameter.callback;
  function out(obj) {
    const json = JSON.stringify(obj);
    return ContentService.createTextOutput(callback ? callback + '(' + json + ')' : json).setMimeType(
      callback ? ContentService.MimeType.JAVASCRIPT : ContentService.MimeType.JSON
    );
  }
  if (!eventId || !token) return out({ ok: false, error: 'bad_link' });

  const ss = getCRMSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
  const data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][8]).trim() !== eventId) continue;
    if (!tokenMatches(data[i][9], token)) return out({ ok: false, error: 'bad_link' });
    const status = normalizeSheetStatus_(data[i][7]);
    if (status === 'CANCELLED' || status === 'REJECTED') return out({ ok: false, error: 'cancelled' });
    if (status !== 'INVITED') return out({ ok: false, error: 'already_claimed' });
    const startMs = appointmentRowStartMs_(data[i][4], data[i][5]);
    if (!isNaN(startMs) && startMs < Date.now()) return out({ ok: false, error: 'expired' });
    const tz = Session.getScriptTimeZone();
    var durMin = 0;
    var dateLabel = '';
    var timeLabel = '';
    var weekday = '';
    // The CALENDAR EVENT is the source of truth for when the appointment is —
    // same precedence sendTwoDayReminders and resendConfirmationEmail use. The
    // sheet's time cell is a round-tripped string Sheets may have re-parsed
    // (it was showing clients 11:30 PM for an 11:30 AM slot), so only fall back
    // to it if the event is genuinely gone.
    try {
      const ev = getEventByIdAnyCalendar_(eventId);
      if (ev) {
        durMin = effectiveDurationMinutesFromEvent_(ev);
        const st = ev.getStartTime();
        dateLabel = Utilities.formatDate(st, tz, 'EEEE, MMMM d, yyyy');
        timeLabel = Utilities.formatDate(st, tz, 'h:mm a');
        weekday = Utilities.formatDate(st, tz, 'EEEE');
      }
    } catch (err) {
      durMin = 0;
    }
    if (!dateLabel) dateLabel = formatSheetDateForEmail(data[i][4]);
    if (!timeLabel) timeLabel = formatSheetTimeForEmail(data[i][5]);
    // Weekday comes from the calendar event where we have it, and is formatted in
    // the script timezone either way — never read off the sheet's date text, which
    // can come back re-typed.
    if (!weekday && !isNaN(startMs)) weekday = Utilities.formatDate(new Date(startMs), tz, 'EEEE');
    return out({
      ok: true,
      service: String(data[i][3] || '').trim(),
      dateLabel: dateLabel,
      timeLabel: timeLabel,
      durationMinutes: durMin,
      studioAddress: STUDIO_ADDRESS,
      isSaturday: weekday === 'Saturday',
    });
  }
  return out({ ok: false, error: 'bad_link' });
}

/**
 * Client claims a curated booking link: they supply their own details, the held
 * INVITED row becomes a real CONFIRMED booking, and they get the same
 * confirmation email a website booking sends. Token-gated — no admin secret,
 * since this is the client acting on a link.
 */
/**
 * Saturday check for a held invite row. The calendar event is the source of
 * truth for when an appointment is — a sheet date cell can come back re-typed —
 * so prefer it and only fall back to the row's own date/time.
 */
function inviteRowIsSaturday_(eventId, row) {
  const tz = Session.getScriptTimeZone();
  try {
    const ev = getEventByIdAnyCalendar_(eventId);
    if (ev) return Utilities.formatDate(ev.getStartTime(), tz, 'EEEE') === 'Saturday';
  } catch (err) {
    Logger.log('inviteRowIsSaturday_: calendar lookup failed, using the sheet row: ' + err);
  }
  const ms = appointmentRowStartMs_(row[4], row[5]);
  if (isNaN(ms)) return false;
  return Utilities.formatDate(new Date(ms), tz, 'EEEE') === 'Saturday';
}

function handleClaimInvite(d) {
  const eventId = String(d.eventId || '').trim();
  const token = String(d.token || '').trim();
  if (!eventId || !token) return jsonResponse_({ status: 'error', message: 'bad_link' });
  const clientName = String(d.clientName || '').trim();
  const email = String(d.email || '').trim();
  const phone = formatDashedPhone_(d.phone);
  const clientNotes = String(d.clientNotes || '').trim();
  if (!clientName || !email) return jsonResponse_({ status: 'error', message: 'missing_fields' });
  if (!phone) return jsonResponse_({ status: 'error', message: 'bad_phone' });

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(WEB_ACTION_LOCK_TIMEOUT_MS)) {
    return jsonResponse_({ status: 'error', message: 'server_busy' });
  }
  let service = '';
  let neatD = '';
  let neatTime = '';
  try {
    const ss = getCRMSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
    const data = sheet.getDataRange().getValues();
    let rowIndex = -1;
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][8]).trim() !== eventId) continue;
      rowIndex = i + 1;
      break;
    }
    if (rowIndex < 0) return jsonResponse_({ status: 'error', message: 'bad_link' });
    if (!tokenMatches(data[rowIndex - 1][9], token)) return jsonResponse_({ status: 'error', message: 'bad_link' });
    // Re-read status inside the lock so two people opening the same link can't
    // both claim it.
    const status = normalizeSheetStatus_(sheet.getRange(rowIndex, 8).getValue());
    if (status === 'CANCELLED' || status === 'REJECTED') return jsonResponse_({ status: 'error', message: 'cancelled' });
    if (status !== 'INVITED') return jsonResponse_({ status: 'error', message: 'already_claimed' });

    // A Saturday link carries the same $50 deposit rule as a Saturday request from
    // the booking form. Checked before the row is touched, so a refused claim
    // leaves the INVITED hold exactly as it was for the next attempt.
    if (inviteRowIsSaturday_(eventId, data[rowIndex - 1]) && d.saturdayDepositAck !== true) {
      return jsonResponse_({ status: 'error', message: 'saturday_deposit_ack_required' });
    }

    service = String(data[rowIndex - 1][3] || '').trim();
    sheet.getRange(rowIndex, 2).setValue(clientName);
    sheet.getRange(rowIndex, 3).setValue(phone);
    sheet.getRange(rowIndex, 7).setValue(email);
    sheet.getRange(rowIndex, 8).setValue('CONFIRMED');
    if (clientNotes) sheet.getRange(rowIndex, 15).setValue(clientNotes);
    SpreadsheetApp.flush();

    const tz = Session.getScriptTimeZone();
    try {
      const ev = getEventByIdAnyCalendar_(eventId);
      if (ev) {
        markInternalCalendarMutation_();
        ev.setTitle(bookingCalendarTitleFor_('CONFIRMED', clientName));
        const st = ev.getStartTime();
        neatD = Utilities.formatDate(st, tz, 'EEEE, MMMM d, yyyy');
        neatTime = Utilities.formatDate(st, tz, 'h:mm a');
        applyBookingLocationToEvent_(ev, neatTime, service);
        ev.setDescription(
          'Client: ' + clientName +
          '\nPhone: ' + phone +
          '\nEmail: ' + email +
          '\nService: ' + service +
          (clientNotes ? '\nClient notes: ' + clientNotes : '') +
          (Utilities.formatDate(st, tz, 'EEEE') === 'Saturday'
            ? '\nSaturday: $50 deposit required (acknowledged at booking)'
            : '') +
          '\n\nBooked via a curated booking link.'
        );
      }
    } catch (calErr) {
      Logger.log('handleClaimInvite: calendar update skipped: ' + calErr);
    }
    if (!neatD) neatD = formatSheetDateForEmail(data[rowIndex - 1][4]);
    if (!neatTime) neatTime = formatSheetTimeForEmail(data[rowIndex - 1][5]);
    clearBookingEndpointCaches_();
  } finally {
    lock.releaseLock();
  }

  MailApp.sendEmail({
    to: email,
    name: "Roni's Nail Studio",
    subject: "Appointment Confirmed: Roni's Nail Studio",
    htmlBody: getConfirmedEmailHtml(clientName, neatD, neatTime, service),
  });
  const ownerRows =
    emailDetailRow('Client', clientName) +
    emailDetailRow('When', neatD + ' · ' + neatTime) +
    emailDetailRow('Service', service) +
    emailDetailRow('Email', email) +
    emailDetailRow('Phone', phone || '—');
  MailApp.sendEmail({
    to: MY_EMAIL,
    subject: 'Booking link claimed: ' + clientName,
    htmlBody:
      '<p style="font-family:sans-serif;">A booking link you sent was just claimed and is now confirmed.</p>' +
      '<table style="width:100%;border-collapse:collapse;margin-top:12px;background:#fafafa;border-radius:8px;"><tbody>' +
      ownerRows +
      '</tbody></table>' +
      (clientNotes ? '<p style="font-family:sans-serif;"><strong>Their note:</strong> ' + escapeHtml(clientNotes) + '</p>' : ''),
  });
  pushToOwner_(
    'Booking link claimed',
    clientName + ' confirmed ' + neatD + ' at ' + neatTime + '.',
    { type: 'claimed' }
  );
  return jsonResponse_({ status: 'success', dateLabel: neatD, timeLabel: neatTime, service: service });
}

/** The ClientNotes tab, created on first use so no manual sheet setup is needed. */
function getClientNotesSheet_() {
  const ss = getCRMSpreadsheet();
  let sh = ss.getSheetByName(CLIENT_NOTES_SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(CLIENT_NOTES_SHEET_NAME);
    sh.appendRow(['clientKey', 'note', 'clientName', 'updatedAt']);
    sh.setFrozenRows(1);
  }
  return sh;
}

/**
 * All owner notes in one call. The admin app derives its whole client list
 * locally from booking history, so it only needs the notes to join onto that —
 * one fetch beats a request per client.
 */
/**
 * Every client note, newest first. One ROW PER NOTE — the tab is an append-only
 * log so each entry keeps the timestamp it was written at, rather than one
 * blob per client that silently loses its history on edit. Rows written under
 * the old one-note-per-client scheme are already valid entries, so they simply
 * become the first note in that client's log.
 */
function handleOwnerListClientNotes(d) {
  const secret = PropertiesService.getScriptProperties().getProperty('BOOKING_ADMIN_SECRET');
  if (!secret || String(d.adminSecret || '').trim() !== String(secret).trim()) {
    return jsonResponse_({ status: 'error', message: 'unauthorized' });
  }
  const sh = getClientNotesSheet_();
  const data = sh.getDataRange().getValues();
  const out = [];
  for (var i = 1; i < data.length; i++) {
    const key = String(data[i][0] == null ? '' : data[i][0]).trim();
    const note = String(data[i][1] == null ? '' : data[i][1]);
    if (!key || !note.trim()) continue;
    const at = data[i][3];
    out.push({
      clientKey: key,
      note: note,
      clientName: String(data[i][2] || '').trim(),
      // Doubles as the entry's identity for deletes — see handleOwnerDeleteClientNote.
      createdAtMs: at instanceof Date && !isNaN(at.getTime()) ? at.getTime() : null,
    });
  }
  out.sort(function (a, b) { return (b.createdAtMs || 0) - (a.createdAtMs || 0); });
  return jsonResponse_({ status: 'success', notes: out });
}

/** Append one timestamped note to a client's log. */
function handleOwnerAddClientNote(d) {
  const secret = PropertiesService.getScriptProperties().getProperty('BOOKING_ADMIN_SECRET');
  if (!secret || String(d.adminSecret || '').trim() !== String(secret).trim()) {
    return jsonResponse_({ status: 'error', message: 'unauthorized' });
  }
  const key = String(d.clientKey || '').trim();
  const note = String(d.note == null ? '' : d.note).trim();
  if (!key || !note) return jsonResponse_({ status: 'error', message: 'missing_fields' });

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(WEB_ACTION_LOCK_TIMEOUT_MS)) {
    return jsonResponse_({ status: 'error', message: 'server_busy' });
  }
  let createdAt;
  try {
    createdAt = new Date();
    getClientNotesSheet_().appendRow([key, note, String(d.clientName || '').trim(), createdAt]);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return jsonResponse_({ status: 'success', createdAtMs: createdAt.getTime() });
}

/**
 * Delete one note. Identified by clientKey + its timestamp rather than a row
 * number: row indices shift as other notes are deleted, so a stale one would
 * quietly delete the wrong entry.
 */
function handleOwnerDeleteClientNote(d) {
  const secret = PropertiesService.getScriptProperties().getProperty('BOOKING_ADMIN_SECRET');
  if (!secret || String(d.adminSecret || '').trim() !== String(secret).trim()) {
    return jsonResponse_({ status: 'error', message: 'unauthorized' });
  }
  const key = String(d.clientKey || '').trim();
  const at = Math.floor(Number(d.createdAtMs));
  if (!key || !isFinite(at)) return jsonResponse_({ status: 'error', message: 'missing_fields' });

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(WEB_ACTION_LOCK_TIMEOUT_MS)) {
    return jsonResponse_({ status: 'error', message: 'server_busy' });
  }
  try {
    const sh = getClientNotesSheet_();
    const data = sh.getDataRange().getValues();
    for (var i = data.length - 1; i >= 1; i--) {
      if (String(data[i][0] || '').trim() !== key) continue;
      const rowAt = data[i][3];
      if (!(rowAt instanceof Date) || isNaN(rowAt.getTime())) continue;
      if (Math.abs(rowAt.getTime() - at) > 1000) continue; // same second = same note
      sh.deleteRow(i + 1);
      break;
    }
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return jsonResponse_({ status: 'success' });
}

/**
 * Move every note from one derived client key to another — used when editing a
 * client's phone changes their key, and when merging duplicates.
 */
function handleOwnerRekeyClientNotes(d) {
  const secret = PropertiesService.getScriptProperties().getProperty('BOOKING_ADMIN_SECRET');
  if (!secret || String(d.adminSecret || '').trim() !== String(secret).trim()) {
    return jsonResponse_({ status: 'error', message: 'unauthorized' });
  }
  const fromKeys = (Array.isArray(d.fromKeys) ? d.fromKeys : [d.fromKey])
    .map(function (k) { return String(k || '').trim(); })
    .filter(Boolean);
  const toKey = String(d.toKey || '').trim();
  if (!fromKeys.length || !toKey) return jsonResponse_({ status: 'error', message: 'missing_fields' });

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(WEB_ACTION_LOCK_TIMEOUT_MS)) {
    return jsonResponse_({ status: 'error', message: 'server_busy' });
  }
  let moved = 0;
  try {
    const sh = getClientNotesSheet_();
    const data = sh.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      const k = String(data[i][0] || '').trim();
      if (!k || k === toKey || fromKeys.indexOf(k) < 0) continue;
      sh.getRange(i + 1, 1).setValue(toKey);
      if (d.clientName) sh.getRange(i + 1, 3).setValue(String(d.clientName).trim());
      moved++;
    }
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return jsonResponse_({ status: 'success', moved: moved });
}

/**
 * Upsert one client's note. An empty/blank note deletes the record rather than
 * leaving a hollow row — "no note" and "note cleared" should look identical.
 * Owner-only: nothing here is ever surfaced to a client or put in an email.
 */
function handleOwnerSetClientNote(d) {
  const secret = PropertiesService.getScriptProperties().getProperty('BOOKING_ADMIN_SECRET');
  if (!secret || String(d.adminSecret || '').trim() !== String(secret).trim()) {
    return jsonResponse_({ status: 'error', message: 'unauthorized' });
  }
  const key = String(d.clientKey || '').trim();
  if (!key) return jsonResponse_({ status: 'error', message: 'missing_fields' });
  const note = String(d.note == null ? '' : d.note);
  const clientName = String(d.clientName || '').trim();

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(WEB_ACTION_LOCK_TIMEOUT_MS)) {
    return jsonResponse_({ status: 'error', message: 'server_busy' });
  }
  try {
    const sh = getClientNotesSheet_();
    const data = sh.getDataRange().getValues();
    let row = -1;
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0] == null ? '' : data[i][0]).trim() === key) {
        row = i + 1;
        break;
      }
    }
    if (!note.trim()) {
      if (row > 0) sh.deleteRow(row);
      return jsonResponse_({ status: 'success', cleared: true });
    }
    if (row > 0) {
      sh.getRange(row, 2).setValue(note);
      if (clientName) sh.getRange(row, 3).setValue(clientName);
      sh.getRange(row, 4).setValue(new Date());
    } else {
      sh.appendRow([key, note, clientName, new Date()]);
    }
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return jsonResponse_({ status: 'success' });
}

/** Calendar title for a booking, honouring the per-status prefixes. */
function bookingCalendarTitleFor_(status, clientName) {
  const n = String(clientName == null ? '' : clientName).trim() || 'Client';
  if (status === 'CLIENT_CONFIRMED') return clientConfirmedCalendarEventTitle_(n);
  if (status === 'PENDING' || status === 'MOD_PROPOSED') return 'PENDING: ' + n;
  return n;
}

/**
 * Merge duplicate client profiles (admin app).
 *
 * This CRM has no client records — the admin app derives its client list from
 * booking rows, keyed on phone digits / name+email. So two "profiles" are just
 * two groups of rows whose details disagree, and merging them means stamping one
 * agreed set of details onto every row in both groups: they then derive to the
 * same key and collapse into a single client.
 *
 * Takes explicit eventIds rather than a client key so the app decides exactly
 * which bookings move — the keys themselves are what's unreliable here.
 * Batched into one lock + one sheet pass; the per-booking alternative was a
 * POST per row. Calendar titles follow best-effort. No client is emailed: this
 * is an internal records tidy-up.
 */
function handleOwnerMergeClients(d) {
  const secret = PropertiesService.getScriptProperties().getProperty('BOOKING_ADMIN_SECRET');
  if (!secret || String(d.adminSecret || '').trim() !== String(secret).trim()) {
    return jsonResponse_({ status: 'error', message: 'unauthorized' });
  }
  const rawIds = Array.isArray(d.eventIds) ? d.eventIds : [];
  const wanted = Object.create(null);
  for (var r = 0; r < rawIds.length; r++) {
    const norm = normalizeCalendarEventIdForCompare_(rawIds[r]);
    if (norm) wanted[norm] = true;
  }
  if (!Object.keys(wanted).length) return jsonResponse_({ status: 'error', message: 'missing_fields' });

  const newName = String(d.clientName || '').trim();
  if (!newName) return jsonResponse_({ status: 'error', message: 'missing_fields' });
  const phone = normalizeStoredPhone_(d.phone);
  const email = String(d.email == null ? '' : d.email).trim();

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(WEB_ACTION_LOCK_TIMEOUT_MS)) {
    return jsonResponse_({ status: 'error', message: 'server_busy' });
  }
  let updated = 0;
  try {
    const ss = getCRMSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
    const data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      const evId = String(data[i][8] == null ? '' : data[i][8]).trim();
      if (!evId || !wanted[normalizeCalendarEventIdForCompare_(evId)]) continue;
      const rowIndex = i + 1;
      sheet.getRange(rowIndex, 2).setValue(newName);
      sheet.getRange(rowIndex, 3).setValue(phone);
      sheet.getRange(rowIndex, 7).setValue(email);
      updated++;

      // Keep the calendar readable, but never let it fail the merge — the sheet
      // is the source of truth for who a booking belongs to.
      try {
        const status = normalizeSheetStatus_(data[i][7]);
        const ev = getEventByIdAnyCalendar_(evId);
        if (ev) {
          markInternalCalendarMutation_();
          ev.setTitle(bookingCalendarTitleFor_(status, newName));
        }
      } catch (calErr) {
        Logger.log('handleOwnerMergeClients: calendar title skipped for ' + evId + ': ' + calErr);
      }
    }
    SpreadsheetApp.flush();
    clearBookingEndpointCaches_();
  } finally {
    lock.releaseLock();
  }
  if (!updated) return jsonResponse_({ status: 'error', message: 'not_found' });
  return jsonResponse_({ status: 'success', updated: updated });
}

function handleOwnerCalendarWeek(d) {
  const secret = PropertiesService.getScriptProperties().getProperty('BOOKING_ADMIN_SECRET');
  if (!secret || String(d.adminSecret || '').trim() !== String(secret).trim()) {
    return jsonResponse_({ status: 'error', message: 'unauthorized' });
  }
  const tz = Session.getScriptTimeZone();
  const viewRaw = String(d.calView == null ? 'week' : d.calView).trim().toLowerCase();
  if (viewRaw === 'month') {
    let year;
    let month0;
    const mk = d.month ? String(d.month).trim() : '';
    if (/^\d{4}-\d{2}$/.test(mk)) {
      const pp = mk.split('-');
      year = parseInt(pp[0], 10);
      month0 = parseInt(pp[1], 10) - 1;
    } else {
      const now = new Date();
      year = now.getFullYear();
      month0 = now.getMonth();
    }
    if (isNaN(year) || month0 < 0 || month0 > 11) {
      const now2 = new Date();
      year = now2.getFullYear();
      month0 = now2.getMonth();
    }
    const monthStart = new Date(year, month0, 1, 0, 0, 0);
    const monthEndExclusive = new Date(year, month0 + 1, 1, 0, 0, 0);
    const events = collectCalendarWeekEvents_(monthStart, monthEndExclusive);
    const built = buildMonthDaysPayload_(year, month0, tz);
    return jsonResponse_({
      status: 'success',
      timeZone: tz,
      calView: 'month',
      month: built.monthKey,
      leadingBlankDays: built.leadingBlankDays,
      days: built.days,
      events: events,
    });
  }
  let weekStart;
  const ws = d.weekStart ? String(d.weekStart).split('T')[0].trim() : '';
  if (ws && /^\d{4}-\d{2}-\d{2}$/.test(ws)) {
    const anchor = parseYmdAndTimeLocal_(ws, '12:00:00');
    if (!isNaN(anchor.getTime())) {
      const dow = anchor.getDay();
      weekStart = new Date(anchor.getFullYear(), anchor.getMonth(), anchor.getDate() - dow, 0, 0, 0);
    }
  }
  if (!weekStart || isNaN(weekStart.getTime())) {
    const todayYmd = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
    const anchor = parseYmdAndTimeLocal_(todayYmd, '12:00:00');
    const dow = anchor.getDay();
    weekStart = new Date(anchor.getFullYear(), anchor.getMonth(), anchor.getDate() - dow, 0, 0, 0);
  }
  const weekEndExclusive = new Date(weekStart.getFullYear(), weekStart.getMonth(), weekStart.getDate() + 7, 0, 0, 0);
  const events = collectCalendarWeekEvents_(weekStart, weekEndExclusive);
  const days = buildWeekDaysPayload_(weekStart, tz);
  return jsonResponse_({ status: 'success', timeZone: tz, calView: 'week', days: days, events: events });
}

function buildMonthDaysPayload_(year, month0, tz) {
  const leadingBlankDays = new Date(year, month0, 1, 0, 0, 0).getDay();
  const lastDayNum = new Date(year, month0 + 1, 0).getDate();
  const days = [];
  for (var dom = 1; dom <= lastDayNum; dom++) {
    const ymd = Utilities.formatDate(new Date(year, month0, dom), tz, 'yyyy-MM-dd');
    const dayStart = parseYmdAndTimeLocal_(ymd, '00:00:00');
    const nextDay = new Date(year, month0, dom + 1, 0, 0, 0);
    const label = Utilities.formatDate(new Date(year, month0, dom), tz, 'EEE, MMM d');
    days.push({ ymd: ymd, startMs: dayStart.getTime(), endMs: nextDay.getTime(), label: label, dayOfMonth: dom });
  }
  const monthKey = Utilities.formatDate(new Date(year, month0, 1), tz, 'yyyy-MM');
  return { leadingBlankDays: leadingBlankDays, days: days, monthKey: monthKey };
}

function buildWeekDaysPayload_(weekStart, tz) {
  const days = [];
  var cursor = new Date(weekStart.getTime());
  for (var i = 0; i < 7; i++) {
    const ymd = Utilities.formatDate(cursor, tz, 'yyyy-MM-dd');
    const dayStart = parseYmdAndTimeLocal_(ymd, '00:00:00');
    const next = new Date(cursor.getFullYear(), cursor.getMonth(), cursor.getDate() + 1, 0, 0, 0);
    const label = Utilities.formatDate(cursor, tz, 'EEE, MMM d');
    days.push({ ymd: ymd, startMs: dayStart.getTime(), endMs: next.getTime(), label: label });
    cursor = next;
  }
  return days;
}

/**
 * --- Admin app push notifications ---
 * Owner devices register an Expo push token (stored in Script Properties). A
 * time-based trigger (checkNewBookingsAndPush) polls for new PENDING bookings
 * and sends a push. Polling is used because new public bookings are handled by
 * the website's separate Apps Script deployment, which this code can't hook
 * into directly — but a time trigger runs the latest project code regardless.
 */
var PROP_PUSH_TOKENS = 'OWNER_PUSH_TOKENS';
var PROP_PUSH_NOTIFIED = 'PUSH_NOTIFIED_TOKENS';

function handleOwnerRegisterPushToken(d) {
  var secret = PropertiesService.getScriptProperties().getProperty('BOOKING_ADMIN_SECRET');
  if (!secret || String(d.adminSecret || '').trim() !== String(secret).trim()) {
    return jsonResponse_({ status: 'error', message: 'unauthorized' });
  }
  var token = String(d.pushToken || '').trim();
  // Expo push tokens come as "ExponentPushToken[...]" (classic) or
  // "ExpoPushToken[...]" (newer). Accept either.
  if (!token || !/^Expo(nent)?PushToken\[/.test(token)) {
    return jsonResponse_({ status: 'error', message: 'bad_token' });
  }
  var props = PropertiesService.getScriptProperties();
  var tokens = [];
  try {
    var raw = props.getProperty(PROP_PUSH_TOKENS);
    tokens = raw ? JSON.parse(raw) : [];
  } catch (e) {
    tokens = [];
  }
  if (tokens.indexOf(token) < 0) tokens.push(token);
  if (tokens.length > 10) tokens = tokens.slice(tokens.length - 10);
  props.setProperty(PROP_PUSH_TOKENS, JSON.stringify(tokens));
  return jsonResponse_({ status: 'success' });
}

function sendExpoPush_(tokens, title, body, data) {
  if (!tokens || !tokens.length) return;
  var messages = tokens.map(function (t) {
    return { to: t, title: title, body: body, sound: 'default', priority: 'high', data: data || {} };
  });
  try {
    UrlFetchApp.fetch('https://exp.host/--/api/v2/push/send', {
      method: 'post',
      contentType: 'application/json',
      muteHttpExceptions: true,
      headers: { Accept: 'application/json' },
      payload: JSON.stringify(messages),
    });
  } catch (err) {
    Logger.log('sendExpoPush_ error: ' + err);
  }
}

/**
 * Push to every registered owner device. Unlike checkNewBookingsAndPush — which
 * has to POLL because public website bookings land via a different deployment —
 * the events using this happen inside a request we're already handling, so the
 * notification can fire immediately. Never throws: a failed push must not fail
 * the booking or waitlist write that triggered it.
 */
function pushToOwner_(title, body, data) {
  try {
    var raw = PropertiesService.getScriptProperties().getProperty(PROP_PUSH_TOKENS);
    var tokens = raw ? JSON.parse(raw) : [];
    if (tokens && tokens.length) sendExpoPush_(tokens, title, body, data || {});
  } catch (err) {
    Logger.log('pushToOwner_ error: ' + err);
  }
}

function capArray_(arr, max) {
  return arr.length > max ? arr.slice(arr.length - max) : arr;
}

/**
 * Polled by a time trigger. Sends a push for each new PENDING booking that
 * hasn't been notified yet (deduped by the row's action token). On the very
 * first run after a device registers, it seeds the "already notified" set
 * WITHOUT pushing, so the owner isn't blasted for pre-existing requests.
 */
function checkNewBookingsAndPush() {
  drainOverdueDeferredTasks_();
  var props = PropertiesService.getScriptProperties();
  var tokens = [];
  try {
    var traw = props.getProperty(PROP_PUSH_TOKENS);
    tokens = traw ? JSON.parse(traw) : [];
  } catch (e) {
    tokens = [];
  }
  if (!tokens.length) return;

  var ss = getCRMSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
  var data = sheet.getDataRange().getValues();

  var notifiedRaw = props.getProperty(PROP_PUSH_NOTIFIED);
  var firstRun = notifiedRaw === null || notifiedRaw === undefined;
  var notified = [];
  try {
    notified = notifiedRaw ? JSON.parse(notifiedRaw) : [];
  } catch (e) {
    notified = [];
  }
  var seen = {};
  for (var n = 0; n < notified.length; n++) seen[notified[n]] = true;

  var fresh = [];
  for (var i = 1; i < data.length; i++) {
    if (normalizeSheetStatus_(data[i][7]) !== 'PENDING') continue;
    var tok = String(data[i][9] || '').trim();
    if (!tok || seen[tok]) continue;
    fresh.push({
      tok: tok,
      name: String(data[i][1] || '').trim() || 'Someone',
      dateLabel: formatSheetDateForEmail(data[i][4]),
      timeLabel: formatSheetTimeForEmail(data[i][5]),
    });
  }

  if (firstRun) {
    for (var s = 0; s < fresh.length; s++) notified.push(fresh[s].tok);
    props.setProperty(PROP_PUSH_NOTIFIED, JSON.stringify(capArray_(notified, 500)));
    return;
  }

  for (var k = 0; k < fresh.length; k++) {
    var b = fresh[k];
    sendExpoPush_(tokens, 'New booking request', b.name + ' — ' + b.dateLabel + ' at ' + b.timeLabel, { type: 'pending' });
    notified.push(b.tok);
  }
  if (fresh.length) {
    props.setProperty(PROP_PUSH_NOTIFIED, JSON.stringify(capArray_(notified, 500)));
  }
}

function installPushPollingTrigger() {
  var fn = 'checkNewBookingsAndPush';
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === fn) {
      Logger.log('Push polling trigger already installed.');
      return;
    }
  }
  ScriptApp.newTrigger(fn).timeBased().everyMinutes(5).create();
  Logger.log('Installed push polling trigger (every 5 minutes).');
}

/** Manual helper: send a test push to all registered devices. */
function sendTestPush() {
  var props = PropertiesService.getScriptProperties();
  var tokens = [];
  try {
    var raw = props.getProperty(PROP_PUSH_TOKENS);
    tokens = raw ? JSON.parse(raw) : [];
  } catch (e) {
    tokens = [];
  }
  Logger.log('Registered push tokens: ' + tokens.length);
  sendExpoPush_(tokens, 'Test alert', 'Push notifications are working 🎉', { type: 'pending' });
}

/**
 * Owner cancel (admin app). Cancels a booking in any active state
 * (CONFIRMED / CLIENT_CONFIRMED / PENDING / MOD_PROPOSED): deletes the calendar
 * event, marks the row CANCELLED, and emails the client the SAME cancellation
 * email the website's sync flow sends. Admin-secret gated; additive (does not
 * touch any existing handler).
 *
 * d.silent = true skips every email (client and owner). Used to quietly delete
 * a stale alternate-time proposal that's no longer valid; the client's old
 * accept/decline links then show "no longer active" since the row isn't
 * MOD_PROPOSED anymore.
 */
function handleOwnerCancelBooking(d) {
  const secret = PropertiesService.getScriptProperties().getProperty('BOOKING_ADMIN_SECRET');
  if (!secret || String(d.adminSecret || '').trim() !== String(secret).trim()) {
    return jsonResponse_({ status: 'error', message: 'unauthorized' });
  }
  const eventId = String(d.eventId || '').trim();
  if (!eventId) return jsonResponse_({ status: 'error', message: 'missing_fields' });

  const ss = getCRMSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
  const data = sheet.getDataRange().getValues();
  let rowIndex = -1;
  let clientName = '';
  let clientEmail = '';
  let service = '';
  let dateVal = '';
  let timeStr = '';
  let rowStatus = '';
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][8]) !== eventId) continue;
    rowIndex = i + 1;
    clientName = data[i][1];
    service = data[i][3];
    dateVal = data[i][4];
    timeStr = data[i][5];
    clientEmail = data[i][6];
    rowStatus = normalizeSheetStatus_(data[i][7]);
    break;
  }
  if (rowIndex < 0) return jsonResponse_({ status: 'error', message: 'not_found' });
  if (rowStatus === 'CANCELLED' || rowStatus === 'REJECTED') {
    return jsonResponse_({ status: 'success', alreadyCancelled: true });
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(WEB_ACTION_LOCK_TIMEOUT_MS)) {
    return jsonResponse_({ status: 'error', message: 'server_busy' });
  }
  try {
    const currentEventId = String(sheet.getRange(rowIndex, 9).getValue() || eventId).trim() || eventId;
    // Across both calendars: appointments sit on the bookings calendar, owner
    // time blocks on the blocks calendar.
    const ev = getEventByIdAnyCalendar_(currentEventId);
    if (ev) {
      markInternalCalendarMutation_();
      try {
        ev.deleteEvent();
      } catch (err) {
        // getEventById still returns events already deleted in Google Calendar
        // (e.g. she removed it there by hand), and deleting those throws. The
        // event being gone is exactly what we wanted, so carry on and mark the
        // row; anything else is a real failure.
        if (!/does not exist|already been deleted/i.test(String(err && err.message))) throw err;
      }
    }
    sheet.getRange(rowIndex, 8).setValue('CANCELLED');
    sheet.getRange(rowIndex, 11).setValue('');
    SpreadsheetApp.flush();
    clearBookingEndpointCaches_();
  } finally {
    lock.releaseLock();
  }

  const neatD = formatSheetDateForEmail(dateVal);
  const neatTime = formatSheetTimeForEmail(timeStr);
  // BLOCKED = owner time block; removing it is silent (no client, and the owner
  // doesn't need an email about deleting her own block).
  const wasBlock = rowStatus === 'BLOCKED';
  if (d.silent === true || d.silent === 'true') {
    return jsonResponse_({ status: 'success', silent: true });
  }
  if (!wasBlock && clientEmail && !appointmentRowPassed_(dateVal, timeStr)) {
    const html = getCalendarDeletedClientEmailHtml(clientName, neatD, neatTime, service);
    MailApp.sendEmail({
      to: clientEmail,
      name: "Roni's Nail Studio",
      subject: 'Appointment Cancelled: Roni\'s Nail Studio',
      htmlBody: html,
    });
  }
  if (!wasBlock) {
    MailApp.sendEmail({
      to: MY_EMAIL,
      subject: 'Cancelled (via app): ' + clientName,
      htmlBody:
        '<p style="font-family:sans-serif;"><strong>' +
        escapeHtml(clientName) +
        '</strong> — ' +
        escapeHtml(neatD) +
        ' at ' +
        escapeHtml(neatTime) +
        ' was cancelled from the admin app.</p>',
    });
  }
  return jsonResponse_({ status: 'success' });
}

/**
 * Owner edit details (admin app). Updates client name / phone / email / service
 * on a booking (this CRM stores client info per-booking, so this also serves as
 * "manage client info"). Best-effort syncs the calendar event title + location.
 * Does NOT email the client (it's an internal record edit). Admin-secret gated.
 */
function handleOwnerUpdateBooking(d) {
  var secret = PropertiesService.getScriptProperties().getProperty('BOOKING_ADMIN_SECRET');
  if (!secret || String(d.adminSecret || '').trim() !== String(secret).trim()) {
    return jsonResponse_({ status: 'error', message: 'unauthorized' });
  }
  var eventId = String(d.eventId || '').trim();
  if (!eventId) return jsonResponse_({ status: 'error', message: 'missing_fields' });

  var hasAny =
    d.clientName !== undefined || d.phone !== undefined || d.email !== undefined ||
    d.service !== undefined || d.durationMinutes !== undefined || d.apptNote !== undefined ||
    d.inspoPhotoIds !== undefined;
  if (!hasAny) return jsonResponse_({ status: 'error', message: 'nothing_to_update' });

  var ss = getCRMSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
  var data = sheet.getDataRange().getValues();
  var rowIndex = -1;
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][8]) === eventId) {
      rowIndex = i + 1;
      break;
    }
  }
  if (rowIndex < 0) return jsonResponse_({ status: 'error', message: 'not_found' });

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(WEB_ACTION_LOCK_TIMEOUT_MS)) {
    return jsonResponse_({ status: 'error', message: 'server_busy' });
  }
  var newName, newService;
  try {
    if (d.clientName !== undefined) {
      newName = String(d.clientName).trim() || 'Client';
      sheet.getRange(rowIndex, 2).setValue(newName);
    }
    if (d.phone !== undefined) sheet.getRange(rowIndex, 3).setValue(normalizeStoredPhone_(d.phone));
    if (d.service !== undefined) {
      newService = String(d.service).trim();
      sheet.getRange(rowIndex, 4).setValue(newService);
    }
    if (d.email !== undefined) sheet.getRange(rowIndex, 7).setValue(String(d.email).trim());
    if (d.apptNote !== undefined) sheet.getRange(rowIndex, SHEET_COL_APPT_NOTE).setValue(String(d.apptNote).trim());
    if (d.inspoPhotoIds !== undefined) {
      var cleanInspoIds = sanitizeInspoPhotoIds_(d.inspoPhotoIds, INSPO_OWNER_MAX_PER_BOOKING);
      sheet.getRange(rowIndex, SHEET_COL_INSPO_PHOTOS).setValue(cleanInspoIds.join(','));
    }
    SpreadsheetApp.flush();

    // Best-effort: keep the calendar event in sync with name/service/duration.
    if (newName !== undefined || newService !== undefined || d.durationMinutes !== undefined) {
      var status = normalizeSheetStatus_(sheet.getRange(rowIndex, 8).getValue());
      var currentEventId = String(sheet.getRange(rowIndex, 9).getValue() || eventId).trim() || eventId;
      try {
        var ev = getEventByIdAnyCalendar_(currentEventId);
        if (ev) {
          markInternalCalendarMutation_();
          if (newName !== undefined) {
            // Via bookingCalendarTitleFor_ so the status prefix survives: this used
            // to special-case only CLIENT_CONFIRMED's "✧ ", which silently dropped
            // a pending hold's "PENDING: " prefix on any details edit.
            ev.setTitle(bookingCalendarTitleFor_(status, newName));
          }
          if (newService !== undefined) {
            var tdisp = Utilities.formatDate(ev.getStartTime(), Session.getScriptTimeZone(), 'h:mm a');
            applyBookingLocationToEvent_(ev, tdisp, newService);
          }
          // Duration edit (admin-only, no client email): resize the event end and
          // rewrite the description's duration tokens so the new length sticks even
          // when shortening. Start time is unchanged.
          if (d.durationMinutes !== undefined) {
            var durMin = clampDurationMinutes_(d.durationMinutes);
            var st = ev.getStartTime();
            ev.setTime(st, new Date(st.getTime() + durMin * 60000));
            ev.setDescription(withDurationInDescription_(ev.getDescription(), durMin));
          }
        }
      } catch (calErr) {
        Logger.log('handleOwnerUpdateBooking: calendar sync skipped: ' + calErr);
      }
    }
    clearBookingEndpointCaches_();
  } finally {
    lock.releaseLock();
  }
  return jsonResponse_({ status: 'success' });
}

/**
 * Resend the client-actionable "Please confirm your appointment" email (Confirm /
 * Reschedule / Cancel buttons — the same email `sendTwoDayReminders` sends
 * automatically 2 days out) for a CONFIRMED / CLIENT_CONFIRMED booking (admin
 * app). Uses whatever client email is on the row right now, so fixing a bad
 * email via handleOwnerUpdateBooking then resending sends to the corrected
 * address. Reuses the row's existing action token (col J) — the same token
 * already embedded in owner accept/reject links — so the Confirm/Reschedule/
 * Cancel buttons work exactly like the automatic reminder's. Does not change
 * sheet status or the calendar, but DOES stamp the "reminder already sent for
 * this start time" marker (col K) so the automatic 2-day job doesn't also
 * re-send it for the same appointment time. Admin-secret gated.
 */
function handleOwnerResendConfirmation(d) {
  var secret = PropertiesService.getScriptProperties().getProperty('BOOKING_ADMIN_SECRET');
  if (!secret || String(d.adminSecret || '').trim() !== String(secret).trim()) {
    return jsonResponse_({ status: 'error', message: 'unauthorized' });
  }
  var eventId = String(d.eventId || '').trim();
  if (!eventId) return jsonResponse_({ status: 'error', message: 'missing_fields' });

  var ss = getCRMSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
  var data = sheet.getDataRange().getValues();
  var rowIndex = -1;
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][8]) === eventId) {
      rowIndex = i + 1;
      break;
    }
  }
  if (rowIndex < 0) return jsonResponse_({ status: 'error', message: 'not_found' });

  var row = data[rowIndex - 1];
  var status = normalizeSheetStatus_(row[7]);
  if (status !== 'CONFIRMED' && status !== 'CLIENT_CONFIRMED') {
    return jsonResponse_({ status: 'error', message: 'not_confirmed' });
  }

  var clientEmail = String(row[6] || '').trim();
  if (!clientEmail) return jsonResponse_({ status: 'error', message: 'no_email' });

  var tok = String(row[9] || '').trim();
  if (!tok) return jsonResponse_({ status: 'error', message: 'no_token' });

  var clientName = String(row[1] || '').trim() || 'Client';
  var service = row[3];
  var tz = Session.getScriptTimeZone();
  var neatD, neatTime;
  var start = null;
  var ev = null;
  try {
    var hintMs = appointmentRowStartMs_(row[4], row[5]);
    var hint = isNaN(hintMs) ? null : new Date(hintMs);
    ev = getActiveBookingEvent_(CalendarApp.getCalendarById(CALENDAR_ID), eventId, hint);
  } catch (evErr) {
    ev = null;
  }
  if (ev) {
    start = ev.getStartTime();
    neatD = Utilities.formatDate(start, tz, 'EEEE, MMMM d, yyyy');
    neatTime = Utilities.formatDate(start, tz, 'h:mm a');
  } else {
    neatD = formatSheetDateForEmail(row[4]);
    neatTime = formatSheetTimeForEmail(row[5]);
  }

  var html = getTwoDayReminderEmailHtml(clientName, neatD, neatTime, service, eventId, tok);
  MailApp.sendEmail({
    to: clientEmail,
    name: "Roni's Nail Studio",
    subject: TWO_DAY_REMINDER_EMAIL_SUBJECT,
    htmlBody: html,
  });
  if (start) {
    sheet.getRange(rowIndex, 11).setValue(reminderSentKeyForStart_(start, tz));
    SpreadsheetApp.flush();
  }
  Logger.log('handleOwnerResendConfirmation: sent to ' + clientEmail + ' for row ' + rowIndex + ' (' + clientName + ')');
  return jsonResponse_({ status: 'success' });
}

/**
 * Owner reschedule (admin app). Moves a CONFIRMED / CLIENT_CONFIRMED booking to
 * a new date/time, keeping the existing duration. Unlike the client-facing
 * `reschedule` action, this does NOT enforce the public booking window, lead
 * time, or studio hours — the owner may move an appointment to any time,
 * same as handleOwnerDirectBooking lets them create one at any time. Still
 * blocks landing on top of another existing appointment. Emails the client
 * the same "rescheduled" email the website sends. Admin-secret gated.
 */
function handleOwnerRescheduleBooking(d) {
  const secret = PropertiesService.getScriptProperties().getProperty('BOOKING_ADMIN_SECRET');
  if (!secret || String(d.adminSecret || '').trim() !== String(secret).trim()) {
    return jsonResponse_({ status: 'error', message: 'unauthorized' });
  }
  const eventId = String(d.eventId || '').trim();
  if (!eventId || !d.date || !d.time) {
    return jsonResponse_({ status: 'error', message: 'missing_fields' });
  }
  const rs = String(d.date).split('T')[0].trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(rs)) {
    return jsonResponse_({ status: 'error', message: 'bad_date' });
  }
  const start = parseYmdAndTimeLocal_(rs, convertTo24Hour(String(d.time).trim()));
  if (isNaN(start.getTime())) {
    return jsonResponse_({ status: 'error', message: 'bad_datetime' });
  }

  const ss = getCRMSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
  const data = sheet.getDataRange().getValues();
  let rowIndex = -1;
  let clientName = '';
  let clientEmail = '';
  let service = '';
  let rowStatus = '';
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][8]) !== eventId) continue;
    rowIndex = i + 1;
    clientName = data[i][1];
    service = data[i][3];
    clientEmail = data[i][6];
    rowStatus = normalizeSheetStatus_(data[i][7]);
    break;
  }
  if (rowIndex < 0) return jsonResponse_({ status: 'error', message: 'not_found' });
  // BLOCKED = owner time block; movable like an appointment but with no client
  // to email (blocks have no client email anyway — belt and braces below).
  const isBlock = rowStatus === 'BLOCKED';
  if (rowStatus !== 'CONFIRMED' && rowStatus !== 'CLIENT_CONFIRMED' && !isBlock) {
    return jsonResponse_({ status: 'error', message: 'not_confirmed' });
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(WEB_ACTION_LOCK_TIMEOUT_MS)) {
    return jsonResponse_({ status: 'error', message: 'server_busy' });
  }
  let neatTimeStr = '';
  let neatDate = '';
  let origStartMs = NaN; // the appointment's start BEFORE this move (decides "old")
  try {
    const currentEventId = String(sheet.getRange(rowIndex, 9).getValue() || eventId).trim() || eventId;
    // Across both calendars — a time block lives on the blocks calendar.
    const ev = getEventByIdAnyCalendar_(currentEventId);
    if (!ev) return jsonResponse_({ status: 'error', message: 'event_missing' });
    origStartMs = ev.getStartTime().getTime();
    const durMin = effectiveDurationMinutesFromEvent_(ev);
    const newEnd = new Date(start.getTime() + durMin * 60000);
    if (slotOverlapsExistingCalendarEvents_(start, newEnd, [currentEventId])) {
      return jsonResponse_({ status: 'error', message: 'slot_unavailable' });
    }
    markInternalCalendarMutation_();
    ev.setTime(start, newEnd);
    neatTimeStr = Utilities.formatDate(start, Session.getScriptTimeZone(), 'h:mm a');
    // Preserve the event title (keeps the ✧ prefix on client-confirmed events).
    // Blocks skip this — no service/location decoration on personal time.
    if (!isBlock) applyBookingLocationToEvent_(ev, neatTimeStr, service);
    sheet.getRange(rowIndex, 5).setValue(start);
    sheet.getRange(rowIndex, 6).setValue(neatTimeStr);
    sheet.getRange(rowIndex, 11).setValue('');
    SpreadsheetApp.flush();
    clearBookingEndpointCaches_();
    neatDate = Utilities.formatDate(start, Session.getScriptTimeZone(), 'EEEE, MMMM d, yyyy');
  } finally {
    lock.releaseLock();
  }

  if (!isBlock && clientEmail && !appointmentStartPassed_(origStartMs)) {
    const clientHtml = getRescheduledClientEmailHtml(clientName, neatDate, neatTimeStr, service);
    MailApp.sendEmail({
      to: clientEmail,
      name: "Roni's Nail Studio",
      subject: 'Appointment rescheduled - Roni\'s Nail Studio',
      htmlBody: clientHtml,
    });
  }
  // Moving your own time block doesn't warrant a notification email either.
  if (!isBlock) {
    MailApp.sendEmail({
      to: MY_EMAIL,
      subject: 'Rescheduled (via app): ' + clientName,
      htmlBody:
        '<p style="font-family:sans-serif;"><strong>' +
        escapeHtml(clientName) +
        '</strong> moved to ' +
        escapeHtml(neatDate) +
        ' at ' +
        escapeHtml(neatTimeStr) +
        '.</p>',
    });
  }
  return jsonResponse_({ status: 'success', dateLabel: neatDate, timeLabel: neatTimeStr });
}

/**
 * Read-only listing of bookings from the sheet for the admin mobile app.
 * Filters: { from: 'yyyy-MM-dd', to: 'yyyy-MM-dd' (inclusive), statuses: [..] }
 * Returns rows with full client + appointment detail. Does NOT mutate anything.
 */
function handleOwnerListBookings(d) {
  const secret = PropertiesService.getScriptProperties().getProperty('BOOKING_ADMIN_SECRET');
  if (!secret || String(d.adminSecret || '').trim() !== String(secret).trim()) {
    return jsonResponse_({ status: 'error', message: 'unauthorized' });
  }
  const tz = Session.getScriptTimeZone();
  const fromYmd = d.from ? String(d.from).split('T')[0].trim() : '';
  const toYmd = d.to ? String(d.to).split('T')[0].trim() : '';
  const fromMs = /^\d{4}-\d{2}-\d{2}$/.test(fromYmd)
    ? parseYmdAndTimeLocal_(fromYmd, '00:00:00').getTime()
    : NaN;
  const toMs = /^\d{4}-\d{2}-\d{2}$/.test(toYmd)
    ? parseYmdAndTimeLocal_(toYmd, '23:59:59').getTime()
    : NaN;
  const allowed = Array.isArray(d.statuses) && d.statuses.length
    ? d.statuses.map(function (s) { return String(s || '').trim().toUpperCase(); })
    : null;

  const ss = getCRMSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
  const data = sheet.getDataRange().getValues();
  const out = [];
  for (var i = 1; i < data.length; i++) {
    const row = data[i];
    const status = normalizeSheetStatus_(row[7]);
    if (allowed && allowed.indexOf(status) < 0) continue;
    const startMs = appointmentRowStartMs_(row[4], row[5]);
    if (!isNaN(fromMs) && !isNaN(startMs) && startMs < fromMs) continue;
    if (!isNaN(toMs) && !isNaN(startMs) && startMs > toMs) continue;
    out.push({
      rowIndex: i + 1,
      clientName: String(row[1] || '').trim(),
      phone: String(row[2] || '').trim(),
      service: String(row[3] || '').trim(),
      dateLabel: formatSheetDateForEmail(row[4]),
      timeLabel: formatSheetTimeForEmail(row[5]),
      startMs: isNaN(startMs) ? null : startMs,
      clientEmail: String(row[6] || '').trim(),
      status: status,
      eventId: String(row[8] || '').trim(),
      // ownerToken authorizes accept/reject/propose mutations. The same token is
      // already embedded in the owner email links, so exposing it through this
      // admin-secret-gated endpoint adds no additional attack surface.
      ownerToken: String(row[9] || '').trim(),
      // Notes the client typed when requesting (column 15 / index 14).
      clientNotes: String(row[14] || '').trim(),
      // Roni's own note about this appointment (column 17 / index 16).
      apptNote: String(row[SHEET_COL_APPT_NOTE - 1] || '').trim(),
      // Pics the client attached; the app fetches each via ownerGetInspoPhoto.
      inspoPhotoIds: sanitizeInspoPhotoIds_(row[SHEET_COL_INSPO_PHOTOS - 1]),
    });
  }
  out.sort(function (a, b) {
    const av = a.startMs == null ? Infinity : a.startMs;
    const bv = b.startMs == null ? Infinity : b.startMs;
    return av - bv;
  });

  // When a date range is given (e.g. the calendar grid asks for one week), attach
  // each booking's real END time from the calendar in a SINGLE getEvents call, so
  // the app can draw blocks at the correct length. Best-effort: if the calendar
  // read fails, endMs stays null and the app falls back to a default block height.
  if (!isNaN(fromMs) && !isNaN(toMs)) {
    try {
      // Scan every calendar the app writes to, not just the bookings one —
      // owner time blocks live on the blocks calendar, and if they weren't
      // found here they'd come back onCalendar:false and the app would hide them.
      const endById = Object.create(null);
      const calIds = appCalendarIds_();
      for (var c = 0; c < calIds.length; c++) {
        try {
          const cal = CalendarApp.getCalendarById(calIds[c]);
          if (!cal) continue;
          const evs = cal.getEvents(new Date(fromMs), new Date(toMs + 86400000));
          for (var e = 0; e < evs.length; e++) {
            endById[String(evs[e].getId()).split('@')[0]] = evs[e].getEndTime().getTime();
          }
        } catch (oneCalErr) {
          Logger.log('handleOwnerListBookings: calendar ' + calIds[c] + ' skipped: ' + oneCalErr);
        }
      }
      // onCalendar = whether the booking's event still exists on the calendar.
      // If the owner deleted the event (cancelled it) but the sheet status hasn't
      // caught up yet, onCalendar is false so the app can hide it.
      for (var o = 0; o < out.length; o++) {
        const idKey = String(out[o].eventId || '').split('@')[0];
        const found = !!(idKey && endById[idKey] !== undefined);
        out[o].onCalendar = found;
        if (found) out[o].endMs = endById[idKey];
      }
    } catch (calErr) {
      Logger.log('handleOwnerListBookings: endMs enrichment skipped: ' + calErr);
    }
  }

  return jsonResponse_({ status: 'success', timeZone: tz, bookings: out });
}

function collectCalendarWeekEvents_(rangeStart, rangeEndExclusive) {
  const out = [];
  function addCal(calId, key) {
    const id = String(calId == null ? '' : calId).trim();
    if (!id) return;
    try {
      const cal = CalendarApp.getCalendarById(id);
      if (!cal) return;
      const evs = cal.getEvents(rangeStart, rangeEndExclusive);
      for (var i = 0; i < evs.length; i++) {
        const ev = evs[i];
        // eventId is normalized the same way handleOwnerListBookings normalizes
        // booking event ids, so the admin app can drop the calendar events that
        // are already drawn from the sheet and keep only the extra ones.
        out.push({
          eventId: String(ev.getId() || '').split('@')[0],
          start: ev.getStartTime().getTime(),
          end: ev.getEndTime().getTime(),
          title: String(ev.getTitle() || '').trim() || '(No title)',
          allDay: ev.isAllDayEvent(),
          calendar: key,
        });
      }
    } catch (err) {
      Logger.log('collectCalendarWeekEvents_ ' + key + ' ' + err);
    }
  }
  addCal(CALENDAR_ID, 'studio');
  addCal(PERSONAL_CALENDAR_ID, 'personal');
  addCal(BLOCKS_CALENDAR_ID, 'blocks');
  out.sort(function (a, b) { return a.start - b.start; });
  return out;
}

function isJsonBoolTrue_(v) {
  return v === true || v === 'true' || v === 1 || v === '1';
}

function getConfirmedEmailHtml(name, date, time, service) {
  const n = escapeHtml(name);
  const rows = emailDetailRow('Date', date) + emailDetailRow('Time', time) + emailDetailRow('Service', service) + emailDetailRow('Location', STUDIO_ADDRESS);
  return '<div style="font-family:sans-serif;padding:40px;max-width:500px;margin:auto;border:1px solid #f0f0f0;border-radius:12px;background-color:#ffffff;"><p style="font-size:16px;color:#1a1a1a;line-height:1.6;">Hi ' + n + ',</p><p style="font-size:16px;color:#1a1a1a;line-height:1.6;margin-bottom:20px;">Your appointment at Roni\'s Nail Studio is <strong>confirmed</strong>. Here are the details:</p><table style="width:100%;border-collapse:collapse;background:#fafafa;border-radius:8px;margin:0 0 24px 0;" cellpadding="0" cellspacing="0" role="presentation"><tbody>' + rows + '</tbody></table><p style="font-size:16px;color:#1a1a1a;line-height:1.6;">Thank you for booking with me &lt;3</p><hr style="border:none;border-top:1px solid #f0f0f0;margin:40px 0;"><p style="font-size:13px;color:#999;text-align:center;">Roni\'s Nail Studio</p></div>';
}

function getRescheduledClientEmailHtml(name, date, time, service) {
  const n = escapeHtml(name);
  const rows = emailDetailRow('Date', date) + emailDetailRow('Time', time) + emailDetailRow('Service', service);
  return '<div style="font-family:sans-serif;padding:40px;max-width:500px;margin:auto;border:1px solid #f0f0f0;border-radius:12px;background-color:#ffffff;"><p style="font-size:16px;color:#1a1a1a;line-height:1.6;">Hi ' + n + ',</p><p style="font-size:16px;color:#1a1a1a;line-height:1.6;margin-bottom:20px;">Your appointment has been <strong>rescheduled</strong>. Here are your updated details:</p><table style="width:100%;border-collapse:collapse;background:#fafafa;border-radius:8px;margin:0 0 24px 0;" cellpadding="0" cellspacing="0" role="presentation"><tbody>' + rows + '</tbody></table><p style="font-size:16px;color:#1a1a1a;line-height:1.6;">We look forward to seeing you.</p><hr style="border:none;border-top:1px solid #f0f0f0;margin:40px 0;"><p style="font-size:13px;color:#999;text-align:center;">Roni\'s Nail Studio</p></div>';
}

function getCalendarUpdatedClientEmailHtml(name, date, time, service) {
  const n = escapeHtml(name);
  const rows = emailDetailRow('Date', date) + emailDetailRow('Time', time) + emailDetailRow('Service', service);
  return '<div style="font-family:sans-serif;padding:40px;max-width:500px;margin:auto;border:1px solid #f0f0f0;border-radius:12px;background-color:#ffffff;"><p style="font-size:16px;color:#1a1a1a;line-height:1.6;">Hi ' + n + ',</p><p style="font-size:16px;color:#1a1a1a;line-height:1.6;margin-bottom:20px;">Your appointment time has been <strong>updated</strong>. Here are your current details:</p><table style="width:100%;border-collapse:collapse;background:#fafafa;border-radius:8px;margin:0 0 24px 0;" cellpadding="0" cellspacing="0" role="presentation"><tbody>' + rows + '</tbody></table><p style="font-size:15px;color:#555;line-height:1.6;">If this doesn\'t work for you, reply to this email or use the reschedule link in your reminder when you receive it.</p><hr style="border:none;border-top:1px solid #f0f0f0;margin:40px 0;"><p style="font-size:13px;color:#999;text-align:center;">Roni\'s Nail Studio</p></div>';
}

function getCalendarDeletedClientEmailHtml(name, date, time, service) {
  const n = escapeHtml(name);
  const rows = emailDetailRow('Date', date) + emailDetailRow('Time', time) + emailDetailRow('Service', service);
  return '<div style="font-family:sans-serif;padding:40px;max-width:500px;margin:auto;border:1px solid #f0f0f0;border-radius:12px;background-color:#ffffff;"><p style="font-size:16px;color:#1a1a1a;line-height:1.6;">Hi ' + n + ',</p><p style="font-size:16px;color:#1a1a1a;line-height:1.6;margin-bottom:20px;">Your appointment below has been <strong>cancelled</strong>.</p><table style="width:100%;border-collapse:collapse;background:#fafafa;border-radius:8px;margin:0 0 24px 0;" cellpadding="0" cellspacing="0" role="presentation"><tbody>' + rows + '</tbody></table><p style="font-size:16px;color:#1a1a1a;line-height:1.6;">If you have questions or would like to book another time, please reach out or use our website.</p><hr style="border:none;border-top:1px solid #f0f0f0;margin:40px 0;"><p style="font-size:13px;color:#999;text-align:center;">Roni\'s Nail Studio</p></div>';
}

function getDeclinedEmailHtml(name, date, time, service, declineReasonNote) {
  const n = escapeHtml(name);
  const rows = emailDetailRow('Date', date) + emailDetailRow('Time', time) + emailDetailRow('Service', service);
  const noteTrim = String(declineReasonNote == null ? '' : declineReasonNote).trim();
  const reasonBlock = noteTrim ? '<p style="font-size:15px;color:#1a1a1a;line-height:1.65;margin:0 0 20px 0;padding:16px;background:#fafafa;border-radius:8px;border-left:3px solid #b76e7a;"><strong>Note from the studio:</strong><br><span style="white-space:pre-wrap;">' + escapeHtml(noteTrim) + '</span></p>' : '';
  return '<div style="font-family:sans-serif;padding:40px;max-width:500px;margin:auto;border:1px solid #f0f0f0;border-radius:12px;background-color:#ffffff;"><p style="font-size:16px;color:#1a1a1a;line-height:1.6;">Hi ' + n + ',</p><p style="font-size:16px;color:#1a1a1a;line-height:1.6;margin-bottom:20px;">Thank you for your interest in booking with Roni\'s Nail Studio. Unfortunately, we\'re unable to accommodate this request. Details below:</p>' + reasonBlock + '<table style="width:100%;border-collapse:collapse;background:#fafafa;border-radius:8px;margin:0 0 24px 0;" cellpadding="0" cellspacing="0" role="presentation"><tbody>' + rows + '</tbody></table><p style="font-size:16px;color:#1a1a1a;line-height:1.6;">You\'re welcome to book another time on our website when it works for you.</p><p style="font-size:16px;color:#1a1a1a;line-height:1.6;margin-top:16px;">If you have any questions, please feel free to reach out to me directly.</p><hr style="border:none;border-top:1px solid #f0f0f0;margin:40px 0;"><p style="font-size:13px;color:#999;text-align:center;">Roni\'s Nail Studio</p></div>';
}

function buildRescheduleUrl(eventId, token) {
  if (!RESCHEDULE_PAGE_BASE) return '';
  const qs = 'eventId=' + encodeURIComponent(eventId) + '&token=' + encodeURIComponent(token);
  return RESCHEDULE_PAGE_BASE.indexOf('?') >= 0 ? RESCHEDULE_PAGE_BASE + '&' + qs : RESCHEDULE_PAGE_BASE + '?' + qs;
}

function getTwoDayReminderEmailHtml(name, date, time, service, eventId, token) {
  const n = escapeHtml(name);
  const qConfirm = 'action=client_confirm&eventId=' + encodeURIComponent(eventId) + '&token=' + encodeURIComponent(token);
  const qCancel = 'action=client_cancel&eventId=' + encodeURIComponent(eventId) + '&token=' + encodeURIComponent(token);
  const urlConfirm = buildBookingActionUrl(qConfirm);
  const urlCancel = buildBookingActionUrl(qCancel);
  const urlReschedule = buildRescheduleUrl(eventId, token);
  const rescheduleBlock = urlReschedule ? '<a href="' + urlReschedule + '" style="background-color:#fff;color:#111;border:1px solid #111;padding:12px;text-decoration:none;border-radius:8px;font-weight:500;display:block;margin-bottom:12px;">Reschedule</a>' : '<p style="font-size:14px;color:#666;">To reschedule, visit our website and book a new appointment time.</p>';
  return '<div style="font-family:sans-serif;padding:32px;max-width:450px;margin:auto;border:1px solid #eaeaea;border-radius:12px;"><h2 style="color:#111;font-weight:600;font-size:20px;text-align:center;line-height:1.35;margin-bottom:20px;">Please confirm your appointment</h2><p style="font-size:16px;color:#1a1a1a;line-height:1.6;">Hi ' + n + ',</p><p style="font-size:16px;color:#1a1a1a;line-height:1.6;">Please tap <strong>Confirm</strong> if you&rsquo;re all set. If you need to change plans, use <strong>Reschedule</strong> or <strong>Cancel</strong>.</p><table style="width:100%;border-collapse:collapse;background:#fafafa;border-radius:8px;margin:20px 0;" cellpadding="0" cellspacing="0" role="presentation"><tbody>' + (emailDetailRow('Date', date) + emailDetailRow('Time', time) + emailDetailRow('Service', service) + emailDetailRow('Location', STUDIO_ADDRESS)) + '</tbody></table><div style="text-align:center;"><a href="' + urlConfirm + '" style="background-color:#111;color:white;padding:14px;text-decoration:none;border-radius:8px;font-weight:600;display:block;margin-bottom:12px;">Confirm</a>' + rescheduleBlock + '<a href="' + urlCancel + '" style="background-color:#fff;color:#dc3545;border:1px solid #dc3545;padding:12px;text-decoration:none;border-radius:8px;display:block;">Cancel</a></div><p style="font-size:13px;color:#999;text-align:center;margin-top:24px;">Roni\'s Nail Studio</p></div>';
}

function getAlternateProposalClientEmailHtml(name, origDate, origTime, newDate, newTime, service, eventId, modToken) {
  const n = escapeHtml(name);
  const qOk = 'action=client_accept_mod&eventId=' + encodeURIComponent(eventId) + '&token=' + encodeURIComponent(modToken);
  const qNo = 'action=client_decline_mod&eventId=' + encodeURIComponent(eventId) + '&token=' + encodeURIComponent(modToken);
  const urlOk = buildBookingActionUrl(qOk);
  const urlNo = buildBookingActionUrl(qNo);
  const rows = emailDetailRow('Service', service) + emailDetailRow('You requested', origDate + ' · ' + origTime) + emailDetailRow('Suggested time', newDate + ' · ' + newTime);
  return '<div style="font-family:sans-serif;padding:40px;max-width:500px;margin:auto;border:1px solid #f0f0f0;border-radius:12px;background:#fff;"><p style="font-size:16px;color:#1a1a1a;">Hi ' + n + ',</p><p style="font-size:16px;color:#1a1a1a;line-height:1.6;">Roni suggested a different time that may work better. If it works for you, confirm below. If not, you can always pick another slot on our website.</p><table style="width:100%;border-collapse:collapse;background:#fafafa;border-radius:8px;margin:20px 0;" cellpadding="0" cellspacing="0" role="presentation"><tbody>' + rows + '</tbody></table><div style="text-align:center;"><a href="' + urlOk + '" style="background-color:#111;color:#fff;padding:14px;text-decoration:none;border-radius:8px;font-weight:500;display:block;margin-bottom:12px;">Yes, that works</a><a href="' + urlNo + '" style="background-color:#fff;color:#666;border:1px solid #ccc;padding:12px;text-decoration:none;border-radius:8px;display:block;">No thanks</a></div><p style="font-size:13px;color:#999;text-align:center;margin-top:24px;">Roni\'s Nail Studio</p></div>';
}

function getAlternateDeclinedClientEmailHtml(name, origDate, origTime, service) {
  const n = escapeHtml(name);
  const rows = emailDetailRow('Your original request', origDate + ' · ' + origTime) + emailDetailRow('Service', service);
  return '<div style="font-family:sans-serif;padding:40px;max-width:500px;margin:auto;border:1px solid #f0f0f0;border-radius:12px;"><p style="font-size:16px;color:#1a1a1a;">Hi ' + n + ',</p><p style="font-size:16px;color:#1a1a1a;line-height:1.6;">No problem — we won\'t hold that alternate time. Whenever you\'re ready, you can submit a new booking on our website.</p><table style="width:100%;border-collapse:collapse;background:#fafafa;border-radius:8px;margin:20px 0;" cellpadding="0" cellspacing="0" role="presentation"><tbody>' + rows + '</tbody></table><p style="font-size:13px;color:#999;text-align:center;margin-top:24px;">Roni\'s Nail Studio</p></div>';
}

function getRequestEmailHtml(name, service, phone, email, date, time, eventId, actionToken, clientNotes, isSaturday, hasInspo) {
  const q = 'action=accept&eventId=' + encodeURIComponent(eventId) + '&token=' + encodeURIComponent(actionToken);
  const qr = 'action=reject&eventId=' + encodeURIComponent(eventId) + '&token=' + encodeURIComponent(actionToken);
  const acc = buildBookingActionUrl(q);
  const rejBase = String(OWNER_REJECT_PAGE_BASE || '').trim();
  const rej = rejBase ? rejBase + (rejBase.indexOf('?') >= 0 ? '&' : '?') + 'eventId=' + encodeURIComponent(eventId) + '&token=' + encodeURIComponent(actionToken) : buildBookingActionUrl(qr);
  const modUrl = OWNER_MODIFY_PAGE_BASE + '?eventId=' + encodeURIComponent(eventId) + '&token=' + encodeURIComponent(actionToken);
  const notesTrim = String(clientNotes == null ? '' : clientNotes).trim();
  const notesBlock = notesTrim ? '<p style="margin:12px 0 0 0;padding-top:12px;border-top:1px solid #e8e8e8;"><strong>Notes / requests:</strong><br><span style="white-space:pre-wrap;color:#333;">' + escapeHtml(notesTrim) + '</span></p>' : '';
  const saturdayBlock = isSaturday ? '<div style="background:#fdf4f8;border:1px solid #e3c4d5;border-radius:8px;padding:14px 16px;margin:20px 0;font-size:14px;line-height:1.5;color:#111;"><strong>Saturday appointment &mdash; $50 deposit required.</strong><br>The client agreed on the booking form that this appointment isn\'t accepted until the deposit is received.</div>' : '';
  return '<div style="font-family:sans-serif;padding:32px;max-width:450px;margin:auto;border:1px solid #eaeaea;border-radius:12px;"><h2 style="color:#111;font-weight:500;font-size:20px;text-align:center;">New Booking Request</h2>' + saturdayBlock + '<div style="background:#fafafa;padding:20px;border-radius:8px;margin:20px 0;font-size:15px;line-height:1.6;"><strong>Client:</strong> ' + name + '<br><strong>Service:</strong> ' + service + '<br><strong>Phone:</strong> ' + phone + '<br><strong>Email:</strong> ' + email + '<br><strong>Date:</strong> ' + date + '<br><strong>Time:</strong> ' + time + notesBlock + (hasInspo ? INSPO_EMAIL_PLACEHOLDER : '') + '</div><div style="text-align:center;"><a href="' + acc + '" style="background-color:#111;color:white;padding:14px;text-decoration:none;border-radius:8px;font-weight:500;display:block;margin-bottom:12px;">Approve Request</a><a href="' + modUrl + '" style="background-color:#fff;color:#111;border:1px solid #111;padding:12px;text-decoration:none;border-radius:8px;font-weight:500;display:block;margin-bottom:12px;">Suggest a different time</a><a href="' + rej + '" style="background-color:#fff;color:#dc3545;border:1px solid #dc3545;padding:12px;text-decoration:none;border-radius:8px;display:block;">Decline Request</a></div></div>';
}

/**
 * 2-day reminder: use calendar start for "is it 2 days away?" AND for the email body.
 * Sheet columns E/F can lag after you move an event in Google Calendar (stale Tuesday in email, Monday on calendar).
 *
 * The "already sent" flag in column K stores the exact appointment time the reminder
 * was sent for (e.g. "SENT:2026-06-05T09:00"), not a bare "SENT". That way, if an
 * appointment is rescheduled AFTER its reminder already went out, the stored time no
 * longer matches the calendar, so a fresh, correctly-dated reminder is sent when the
 * new date is 2 days away. This no longer depends on the calendar sync clearing the flag.
 */
function reminderSentKeyForStart_(start, tz) {
  return 'SENT:' + Utilities.formatDate(start, tz, "yyyy-MM-dd'T'HH:mm");
}

function sendTwoDayReminders() {
  const ss = getCRMSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
  const data = sheet.getDataRange().getValues();
  const calendar = CalendarApp.getCalendarById(CALENDAR_ID);
  const tz = Session.getScriptTimeZone();
  const today = new Date();
  const todayStart = new Date(today.getFullYear(), today.getMonth(), today.getDate());
  let failed = 0;
  for (let i = 1; i < data.length; i++) {
    const status = normalizeSheetStatus_(data[i][7]);
    if (status !== 'CONFIRMED' && status !== 'CLIENT_CONFIRMED') continue;
    const eventId = data[i][8];
    const tok = data[i][9];
    if (!eventId || !tok) continue;
    const rowStartMs = appointmentRowStartMs_(data[i][4], data[i][5]);
    const rowStartHint = isNaN(rowStartMs) ? null : new Date(rowStartMs);
    let ev;
    try {
      ev = getActiveBookingEvent_(calendar, eventId, rowStartHint);
    } catch (err) {
      continue;
    }
    if (!ev) continue;
    const start = ev.getStartTime();
    const apptDay = new Date(start.getFullYear(), start.getMonth(), start.getDate());
    const daysUntil = Math.round((apptDay - todayStart) / 86400000);
    // Normally 2 days out. A reminder that failed to send is marked RETRY and
    // still goes out the day before.
    const reminderMark = String(data[i][10] || '').trim();
    const retryDue = daysUntil === 1 && reminderMark === 'RETRY:' + reminderSentKeyForStart_(start, tz);
    if (daysUntil !== 2 && !retryDue) continue;

    // AUTHORITATIVE existence check (prevents reminders for cancelled/deleted
    // appointments). getActiveBookingEvent_ above can hand back a STALE copy of
    // an event that was just removed from the calendar, because the advanced
    // Calendar status check is unavailable and it falls back to trusting
    // getEventById. getEvents() reflects the real current calendar state, so an
    // event you deleted will not appear here.
    // We also re-read the row's status fresh, in case the calendar->sheet sync
    // marked it CANCELLED after this run's data snapshot was taken.
    const statusFresh = normalizeSheetStatus_(sheet.getRange(i + 1, 8).getValue());
    if (statusFresh !== 'CONFIRMED' && statusFresh !== 'CLIENT_CONFIRMED') {
      Logger.log('sendTwoDayReminders: row ' + (i + 1) + ' status is now ' + statusFresh + ' — skipping reminder');
      continue;
    }
    let stillOnCalendar = true;
    try {
      const around = calendar.getEvents(new Date(start.getTime() - 60000), new Date(start.getTime() + 60000));
      stillOnCalendar = false;
      for (let li = 0; li < around.length; li++) {
        if (calendarEventIdsMatch_(around[li].getId(), eventId)) {
          stillOnCalendar = true;
          break;
        }
      }
    } catch (verifyErr) {
      // Fail open: don't suppress a legitimate reminder because of a transient
      // calendar read error.
      stillOnCalendar = true;
      Logger.log('sendTwoDayReminders: row ' + (i + 1) + ' calendar verify error (sending anyway): ' + verifyErr);
    }
    if (!stillOnCalendar) {
      Logger.log('sendTwoDayReminders: row ' + (i + 1) + ' event no longer on calendar — skipping reminder');
      continue;
    }

    // Skip only if a reminder was already sent for THIS appointment time. If the
    // appointment was rescheduled since, the stored key won't match and we re-send.
    const reminderKey = reminderSentKeyForStart_(start, tz);
    if (String(data[i][10] || '').trim() === reminderKey) continue;
    const clientName = data[i][1];
    const service = data[i][3];
    const clientEmail = data[i][6];
    if (!clientEmail) continue;
    const neatD = Utilities.formatDate(start, tz, 'EEEE, MMMM d, yyyy');
    const neatTime = Utilities.formatDate(start, tz, 'h:mm a');
    const sheetDateYmd = syncSheetDateToYyyyMmDd_(data[i][4]);
    const sheetTimeNorm = normalizeTimeToken_(formatSheetTimeForEmail(data[i][5]));
    const calDateYmd = Utilities.formatDate(start, tz, 'yyyy-MM-dd');
    const calTimeNorm = normalizeTimeToken_(Utilities.formatDate(start, tz, 'h:mm a'));
    if (calDateYmd !== sheetDateYmd || calTimeNorm !== sheetTimeNorm) {
      sheet.getRange(i + 1, 5).setValue(start);
      sheet.getRange(i + 1, 6).setValue(neatTime);
      SpreadsheetApp.flush();
      Logger.log(
        'sendTwoDayReminders: row ' + (i + 1) + ' sheet date/time synced from calendar before reminder email'
      );
    }
    const html = getTwoDayReminderEmailHtml(clientName, neatD, neatTime, service, eventId, tok);
    // One failure (Gmail's daily cap, a mistyped address) must not cost everyone
    // after it their reminder.
    try {
      MailApp.sendEmail({ to: clientEmail, name: "Roni's Nail Studio", subject: TWO_DAY_REMINDER_EMAIL_SUBJECT, htmlBody: html });
      sheet.getRange(i + 1, 11).setValue(reminderKey);
    } catch (mailErr) {
      failed++;
      sheet.getRange(i + 1, 11).setValue('RETRY:' + reminderKey);
      Logger.log('sendTwoDayReminders: row ' + (i + 1) + ' failed, will retry: ' + mailErr);
    }
    SpreadsheetApp.flush();
  }
  // Try again in 2 hours, up to early evening. After that the next morning's
  // run picks up anything still marked RETRY.
  if (failed > 0 && Number(Utilities.formatDate(today, tz, 'H')) < 18) {
    try {
      ScriptApp.newTrigger('retryTwoDayReminders_').timeBased().after(2 * 3600000).create();
    } catch (trigErr) {
      Logger.log('sendTwoDayReminders: could not schedule retry: ' + trigErr);
    }
  }
}

/** One-time follow-up for reminders that failed; already-sent ones are skipped. */
function retryTwoDayReminders_() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'retryTwoDayReminders_') ScriptApp.deleteTrigger(t);
  });
  sendTwoDayReminders();
}

/**
 * Resend "Appointment Confirmed" email for one booking (sheet row, client email, or calendar eventId).
 * In Apps Script: edit the CONFIG block below, choose Run → resendConfirmationEmail, check Execution log.
 * SHEET_ROW = the row number on the left edge of the Bookings tab (not "row 67 of visible list").
 * Does not change sheet status or calendar. Set SEND_TO_CLIENT false to preview in studio inbox only.
 */
function resendConfirmationEmail() {
  const CONFIG = {
    SHEET_ROW: 0,
    CLIENT_EMAIL: '',
    EVENT_ID: '',
    SEND_TO_CLIENT: true,
  };

  const sheetRow = Math.floor(Number(CONFIG.SHEET_ROW));
  const emailQ = String(CONFIG.CLIENT_EMAIL || '')
    .trim()
    .toLowerCase();
  const eventIdQ = String(CONFIG.EVENT_ID || '').trim();

  if (sheetRow < 2 && !emailQ && !eventIdQ) {
    throw new Error('Set CONFIG.SHEET_ROW (≥2), CLIENT_EMAIL, or EVENT_ID before running.');
  }

  const ss = getCRMSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
  const lastRow = sheet.getLastRow();
  const cal = CalendarApp.getCalendarById(CALENDAR_ID);
  const tz = Session.getScriptTimeZone();
  const width = Math.max(SHEET_COL_OWNER_DECLINE_REASON, 15);

  function readBookingRow_(rowIndex) {
    if (rowIndex < 2 || rowIndex > lastRow) return null;
    return sheet.getRange(rowIndex, 1, 1, width).getValues()[0];
  }

  function rowMatches_(rowIndex, row) {
    if (!row) return false;
    const st = normalizeSheetStatus_(row[7]);
    if (st !== 'CONFIRMED' && st !== 'CLIENT_CONFIRMED') return false;
    if (sheetRow >= 2 && rowIndex !== sheetRow) return false;
    if (emailQ && String(row[6] || '').trim().toLowerCase() !== emailQ) return false;
    if (eventIdQ && String(row[8] || '').trim() !== eventIdQ) return false;
    return true;
  }

  let hitRow = -1;
  let row = null;
  if (sheetRow >= 2) {
    if (sheetRow > lastRow) {
      throw new Error(
        'SHEET_ROW ' +
          sheetRow +
          ' is past the last row on "' +
          sheet.getName() +
          '" (' +
          lastRow +
          '). Use the number on the left in that tab (e.g. Stephanie may be 70, not 67).'
      );
    }
    row = readBookingRow_(sheetRow);
    if (!row || !String(row[1] || '').trim()) {
      throw new Error('Row ' + sheetRow + ' is empty on the Bookings tab.');
    }
    if (!rowMatches_(sheetRow, row)) {
      const st = normalizeSheetStatus_(row[7]);
      throw new Error('Row ' + sheetRow + ' status is "' + st + '" — need CONFIRMED or CLIENT_CONFIRMED.');
    }
    hitRow = sheetRow;
  } else {
    for (let r = lastRow; r >= 2; r--) {
      const candidate = readBookingRow_(r);
      if (rowMatches_(r, candidate)) {
        hitRow = r;
        row = candidate;
        break;
      }
    }
  }

  if (hitRow < 0 || !row) {
    throw new Error('No matching CONFIRMED booking on "' + sheet.getName() + '". Check email/eventId or SHEET_ROW.');
  }

  const clientName = String(row[1] || '').trim() || 'Client';
  const clientEmail = String(row[6] || '').trim();
  const service = row[3];
  const eventId = String(row[8] || '').trim();
  let neatD;
  let neatTime;
  let ev = null;
  if (eventId) {
    try {
      const hintMs = appointmentRowStartMs_(row[4], row[5]);
      const hint = isNaN(hintMs) ? null : new Date(hintMs);
      ev = getActiveBookingEvent_(cal, eventId, hint);
    } catch (evErr) {
      ev = null;
    }
  }
  if (ev) {
    const stEv = ev.getStartTime();
    neatD = Utilities.formatDate(stEv, tz, 'EEEE, MMMM d, yyyy');
    neatTime = Utilities.formatDate(stEv, tz, 'h:mm a');
  } else {
    neatD = formatSheetDateForEmail(row[4]);
    neatTime = formatSheetTimeForEmail(row[5]);
  }

  const html = getConfirmedEmailHtml(clientName, neatD, neatTime, service);
  const subject = "Appointment Confirmed: Roni's Nail Studio";

  if (!CONFIG.SEND_TO_CLIENT) {
    MailApp.sendEmail({
      to: MY_EMAIL,
      subject: 'PREVIEW (resend): ' + subject,
      htmlBody:
        '<p style="font-family:sans-serif;font-size:14px;color:#b45309;background:#fffbeb;padding:12px;border-radius:8px;border:1px solid #fcd34d;"><strong>Preview only.</strong> Would send to: ' +
        escapeHtml(clientEmail || '(no email on row)') +
        '</p>' +
        html,
    });
    Logger.log('resendConfirmationEmail: preview sent to ' + MY_EMAIL + ' for sheet row ' + hitRow);
    return;
  }

  if (!clientEmail) throw new Error('Row ' + hitRow + ' has no client email in column G.');
  MailApp.sendEmail({ to: clientEmail, name: "Roni's Nail Studio", subject: subject, htmlBody: html });
  Logger.log(
    'resendConfirmationEmail: sent to ' +
      clientEmail +
      ' for row ' +
      hitRow +
      ' (' +
      clientName +
      ', ' +
      neatD +
      ' ' +
      neatTime +
      ')'
  );
}

function testTwoDayReminderPreview() {
  const html = getTwoDayReminderEmailHtml('Vy (Preview)', 'Monday, April 7, 2026', '2:00 PM', 'Gel Manicure', 'PREVIEW_NO_REAL_EVENT', 'preview_invalid_token');
  MailApp.sendEmail({
    to: MY_EMAIL,
    name: "Roni's Nail Studio",
    subject: TWO_DAY_REMINDER_EMAIL_SUBJECT,
    htmlBody: html + '<p style="font-size:11px;color:#b0b0b0;text-align:center;margin-top:28px;line-height:1.5;">Preview to your studio inbox — button links are placeholders (safe to click). For real links, run <strong>testTwoDayReminderLiveToStudio</strong>.</p>',
  });
  Logger.log('Sent 2-day reminder PREVIEW to ' + MY_EMAIL + ' (same subject line as clients)');
}

function testTwoDayReminderLiveToStudio() {
  const ss = getCRMSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
  const data = sheet.getDataRange().getValues();
  const cal = CalendarApp.getCalendarById(CALENDAR_ID);
  const tz = Session.getScriptTimeZone();
  for (let i = data.length - 1; i >= 1; i--) {
    const st = normalizeSheetStatus_(data[i][7]);
    if (st !== 'CONFIRMED' && st !== 'CLIENT_CONFIRMED') continue;
    const eventId = data[i][8];
    const tok = data[i][9];
    if (!eventId || !tok) continue;
    const clientName = data[i][1];
    const service = data[i][3];
    let neatD;
    let neatTime;
    let evTest = null;
    try {
      const hintMs = appointmentRowStartMs_(data[i][4], data[i][5]);
      const hint = isNaN(hintMs) ? null : new Date(hintMs);
      evTest = getActiveBookingEvent_(cal, eventId, hint);
    } catch (eTest) {
      evTest = null;
    }
    if (evTest) {
      const stEv = evTest.getStartTime();
      neatD = Utilities.formatDate(stEv, tz, 'EEEE, MMMM d, yyyy');
      neatTime = Utilities.formatDate(stEv, tz, 'h:mm a');
    } else {
      neatD = formatSheetDateForEmail(data[i][4]);
      neatTime = formatSheetTimeForEmail(data[i][5]);
    }
    const html = getTwoDayReminderEmailHtml(clientName, neatD, neatTime, service, eventId, tok);
    MailApp.sendEmail({
      to: MY_EMAIL,
      name: "Roni's Nail Studio",
      subject: TWO_DAY_REMINDER_EMAIL_SUBJECT,
      htmlBody: '<p style="font-family:sans-serif;font-size:14px;color:#b45309;background:#fffbeb;padding:12px;border-radius:8px;border:1px solid #fcd34d;"><strong>Test only — sent to studio inbox.</strong> Subject line matches what clients see. Buttons use real data: <strong>Cancel</strong> cancels this appointment.</p>' + html,
    });
    Logger.log('Sent LIVE test 2-day reminder for sheet row ' + (i + 1) + ' to ' + MY_EMAIL);
    return;
  }
  throw new Error('No CONFIRMED row with eventId and token. Approve a booking first.');
}

function testEmailPreview() {
  const mockName = 'Vy Nguyen (Test)';
  const mockService = 'Structured Gel New Set + Tier 2 Art';
  const mockDate = 'Monday, April 6, 2026';
  const mockTime = '11:30 AM';
  const mockPhone = '555-0199';
  const mockEmail = 'test@example.com';
  const reqHtml = getRequestEmailHtml(mockName, mockService, mockPhone, mockEmail, mockDate, mockTime, 'test_event_id', 'preview_only_invalid_token', 'Sample client note (preview only).');
  MailApp.sendEmail({ to: MY_EMAIL, subject: 'PREVIEW: New Booking Request', htmlBody: reqHtml });
  const confHtml = getConfirmedEmailHtml(mockName, mockDate, mockTime, mockService);
  MailApp.sendEmail({ to: MY_EMAIL, subject: 'PREVIEW: Appointment Confirmed', htmlBody: confHtml });
  const twoDayHtml = getTwoDayReminderEmailHtml(mockName, mockDate, mockTime, mockService, 'PREVIEW_NO_REAL_EVENT', 'preview_invalid_token');
  MailApp.sendEmail({ to: MY_EMAIL, name: "Roni's Nail Studio", subject: TWO_DAY_REMINDER_EMAIL_SUBJECT, htmlBody: twoDayHtml + '<p style="font-size:11px;color:#b0b0b0;text-align:center;margin-top:28px;">Preview — dummy links only.</p>' });
  Logger.log('Sent 3 preview emails to: ' + MY_EMAIL);
}

function parseYmdAndTimeLocal_(yyyyMmDd, hhMmSs) {
  const dp = String(yyyyMmDd).split('-');
  const tp = String(hhMmSs || '0:0:0').split(':');
  const y = parseInt(dp[0], 10);
  const mo = parseInt(dp[1], 10) - 1;
  const d = parseInt(dp[2], 10);
  const h = parseInt(tp[0], 10);
  const mi = parseInt(tp[1], 10) || 0;
  if (isNaN(y) || isNaN(mo) || isNaN(d) || isNaN(h) || isNaN(mi)) return new Date(NaN);
  return new Date(y, mo, d, h, mi, 0);
}

/** True when a YYYY-MM-DD string lands on a Saturday, read as a local wall date. */
function isSaturdayYmd_(yyyyMmDd) {
  const d = parseYmdAndTimeLocal_(yyyyMmDd, '12:00');
  return !isNaN(d.getTime()) && d.getDay() === 6;
}

function isBookingWithinStudioHours_(start, durationMinutes) {
  if (!(start instanceof Date) || isNaN(start.getTime())) return false;
  const dm = Number(durationMinutes);
  if (!isFinite(dm) || dm <= 0) return false;
  const whAll = getWorkHoursPayload_();
  const ymd = Utilities.formatDate(start, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const ov = whAll.dateOverrides && whAll.dateOverrides[ymd] ? whAll.dateOverrides[ymd] : null;
  if (ov && ov.open === false) return false;
  let wh = null;
  if (ov && typeof ov.start === 'number' && typeof ov.end === 'number') {
    wh = { start: ov.start, end: ov.end };
  }
  if (!wh && whAll.weekly) {
    const dow = start.getDay();
    wh = whAll.weekly[String(dow)];
  }
  if (!wh) return false;
  const y = start.getFullYear();
  const mo = start.getMonth();
  const day = start.getDate();
  // Hours can be quarter-hour decimals; Date() truncates a fractional hour
  // argument, so go through minutes or 9:30 opening would read as 9:00.
  const workStart = new Date(y, mo, day, 0, Math.round(wh.start * 60), 0);
  const workEnd = new Date(y, mo, day, 0, Math.round(wh.end * 60), 0);
  const slotEnd = new Date(start.getTime() + dm * 60000);
  return start >= workStart && slotEnd <= workEnd;
}

function slotOverlapsExistingCalendarEvents_(slotStart, slotEnd, ignoreEventIds) {
  const skip = Object.create(null);
  const ids = ignoreEventIds || [];
  for (var i = 0; i < ids.length; i++) {
    const id = String(ids[i] == null ? '' : ids[i]).trim();
    if (id) skip[id] = true;
  }
  if (!(slotStart instanceof Date) || !(slotEnd instanceof Date) || isNaN(slotStart.getTime()) || isNaN(slotEnd.getTime())) return true;
  if (slotEnd <= slotStart) return true;
  function overlapsOnCalendar(calId) {
    const cid = String(calId == null ? '' : calId).trim();
    if (!cid) return false;
    try {
      const cal = CalendarApp.getCalendarById(cid);
      if (!cal) return false;
      const evs = cal.getEvents(slotStart, slotEnd);
      for (var j = 0; j < evs.length; j++) {
        const ev = evs[j];
        if (skip[String(ev.getId())]) continue;
        if (ev.isAllDayEvent()) continue; // all-day reminders/holidays must NOT block timed appointments (use the hours "block date" tool for real days off)
        const es = ev.getStartTime();
        const ee = ev.getEndTime();
        if (es < slotEnd && ee > slotStart) return true;
      }
    } catch (err) {
      Logger.log('slotOverlapsExistingCalendarEvents_ ' + cid + ' ' + err);
    }
    return false;
  }
  if (overlapsOnCalendar(CALENDAR_ID)) return true;
  if (overlapsOnCalendar(PERSONAL_CALENDAR_ID)) return true;
  if (overlapsOnCalendar(BLOCKS_CALENDAR_ID)) return true; // owner time blocks
  return false;
}

/**
 * Idempotency for the "it went through but the client saw an error" case: a
 * public booking POST can succeed on Google while the Netlify proxy times out
 * (its sync function is killed near 10s, long before Google finishes), so the
 * client gets a 502 and re-submits the SAME slot. That re-submit now overlaps
 * the client's OWN just-created hold, and a naive check answers "slot taken" —
 * which is what pushed a client off her 9:30 onto a later time.
 *
 * Detect that self-collision so the retry can be reported as the success it
 * already is. Match is deliberately tight: the booking calendar only, a timed
 * event at the exact same start (±1 min), belonging to the same client (email,
 * or the Phone: line as a fallback). Anyone else's overlap stays a real
 * conflict. Returns the matching event, or null.
 */
function findOwnPendingHold_(slotStart, slotEnd, email, phone) {
  try {
    const cal = CalendarApp.getCalendarById(CALENDAR_ID);
    if (!cal) return null;
    const wantEmail = String(email == null ? '' : email).trim().toLowerCase();
    const wantPhone = String(phone == null ? '' : phone).replace(/\D/g, '');
    const evs = cal.getEvents(slotStart, slotEnd);
    for (var i = 0; i < evs.length; i++) {
      const ev = evs[i];
      if (ev.isAllDayEvent()) continue;
      if (Math.abs(ev.getStartTime().getTime() - slotStart.getTime()) > 60000) continue;
      const desc = String(ev.getDescription() || '');
      const emailMatch = wantEmail && desc.toLowerCase().indexOf('email: ' + wantEmail) >= 0;
      const phoneLine = (desc.match(/Phone:\s*([^\n]*)/i) || [])[1] || '';
      const phoneMatch = wantPhone && wantPhone.length >= 10 && phoneLine.replace(/\D/g, '') === wantPhone;
      if (emailMatch || phoneMatch) return ev;
    }
  } catch (err) {
    Logger.log('findOwnPendingHold_: ' + err);
  }
  return null;
}

function convertTo24Hour(timeStr) {
  const s = String(timeStr == null ? '' : timeStr).trim().replace(/\s+/g, ' ');
  if (!s) return '00:00:00';
  const bits = s.split(' ');
  const modifier = bits.length > 1 ? bits[bits.length - 1].toUpperCase() : '';
  const timePart = bits.length > 1 ? bits.slice(0, -1).join(' ') : bits[0];
  let parts = timePart.split(':');
  let hours = parts[0];
  let minutes = parts[1];
  if (minutes === undefined) minutes = '00';
  else minutes = String(minutes).replace(/\D/g, '').slice(0, 2) || '00';
  hours = parseInt(hours, 10);
  minutes = parseInt(minutes, 10);
  if (isNaN(hours) || isNaN(minutes)) return '00:00:00';
  let h = hours;
  if (modifier === 'PM' && hours !== 12) h = hours + 12;
  if (modifier === 'AM' && hours === 12) h = 0;
  if (modifier !== 'AM' && modifier !== 'PM') h = hours;
  return String(h).padStart(2, '0') + ':' + String(minutes).padStart(2, '0') + ':00';
}

/** Subject line for the January 2027 studio-updates announcement. */
/* ===========================================================================
 * Announcements — one-off emails to the whole client list.
 *
 * She writes these in the app; nothing here is hard-coded. Each announcement is
 * a row in the Announcements tab (subject + plain-text body), converted to the
 * studio's house email styling at send time so she never touches HTML.
 *
 * Recipients mirror the admin app's CLIENTS tab, not the raw Bookings rows:
 * deduped on the same derived key the app uses (phone digits, else
 * name|email, else name), so a regular who has booked twenty times is one
 * person, not twenty emails. Blocks, unclaimed links and blocked clients are
 * excluded.
 *
 * Sends are logged per announcement so a run can be repeated safely: Gmail
 * caps a consumer account at ~100 recipients a day, so a large list goes out
 * over several days and a re-run picks up where it stopped.
 * ======================================================================== */

const ANNOUNCEMENT_LOG_SHEET_NAME = 'AnnouncementLog';
const ANNOUNCEMENTS_SHEET_NAME = 'Announcements';
const ANNOUNCEMENT_EMAIL_RESERVE = 35;

function getAnnouncementLogSheet_() {
  const ss = getCRMSpreadsheet();
  let sh = ss.getSheetByName(ANNOUNCEMENT_LOG_SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(ANNOUNCEMENT_LOG_SHEET_NAME);
    sh.appendRow(['announcementId', 'email', 'name', 'sentAt']);
    sh.setFrozenRows(1);
  }
  return sh;
}

function getAnnouncementsSheet_() {
  const ss = getCRMSpreadsheet();
  let sh = ss.getSheetByName(ANNOUNCEMENTS_SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(ANNOUNCEMENTS_SHEET_NAME);
    sh.appendRow(['id', 'subject', 'body', 'createdAt', 'updatedAt']);
    sh.setFrozenRows(1);
    // Ids are text; left as numbers Sheets would reformat them.
    sh.getRange(1, 1, sh.getMaxRows(), 1).setNumberFormat('@');
    // Seed the January announcement that was drafted before announcements
    // became editable, so it survives as an ordinary editable row.
    const now = new Date();
    sh.appendRow(['a' + String(now.getTime()), JAN_2027_SEED_SUBJECT, janSeedBody_(), now, now]);
    SpreadsheetApp.flush();
  }
  return sh;
}

const JAN_2027_SEED_SUBJECT = 'a few updates coming january 1st \u2661';

function janSeedBody_() {
  return [
    'hi loves! \u2661',
    '',
    'with the new year approaching, i wanted to share a few updates coming to the studio **january 1st, 2027**!',
    '',
    '## natural nails only \u22c6\u02da\u2661',
    '',
    'i\u2019ve decided to officially discontinue gel-x services and focus entirely on natural nails moving forward! i\u2019m excited to continue growing and specializing in what i love most.',
    '',
    '## structured gel pricing & booking',
    '',
    'structured gel manicures will have a new base price of **$85** (previously $75 for refills and $80 for new sets).',
    '',
    'the separate \u201crefill\u201d option will be removed to simplify booking, as both appointments require essentially the same time and care. the service itself isn\u2019t changing, just the pricing and booking options!',
    '',
    '## a little extra love for you \u2661',
    '',
    'as a thank you for your continued support, i\u2019ll also be increasing a couple of discounts:',
    '',
    'cash \u2014 **$10 off** (previously $5)',
    'refer a friend \u2014 **$15 off for both of you**: new clients get $15 off their first appointment, and you get $15 off your next one once they\u2019ve come in.',
    '',
    'these changes are part of my continued growth as a nail artist, and i\u2019m so grateful to have you all along for the journey.',
    '',
    'thank you for trusting me with your nails and supporting my little business. i can\u2019t wait to see what 2027 brings! \u208a\u02da\u2661',
    '',
    'with love,',
    'your nail tech \u2661',
  ].join('\n');
}

function announcementRowToObj_(row) {
  const created = row[3];
  const updated = row[4];
  return {
    id: String(row[0] == null ? '' : row[0]).trim(),
    subject: String(row[1] == null ? '' : row[1]),
    body: String(row[2] == null ? '' : row[2]),
    createdAtMs: created instanceof Date && !isNaN(created.getTime()) ? created.getTime() : null,
    updatedAtMs: updated instanceof Date && !isNaN(updated.getTime()) ? updated.getTime() : null,
  };
}

/** Emails already mailed for this announcement, lowercased. */
function announcementAlreadySent_(announcementId) {
  const want = String(announcementId || '').trim();
  const out = Object.create(null);
  const data = getAnnouncementLogSheet_().getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0] || '').trim() !== want) continue;
    const e = String(data[i][1] || '').trim().toLowerCase();
    if (e) out[e] = true;
  }
  return out;
}

/**
 * The block list loaded ONCE, as lookup maps.
 *
 * isClientBlocked_ re-reads the whole sheet on every call, which is fine for a
 * single booking but was being called per client while deduping the list —
 * hundreds of spreadsheet reads, so the status call never returned inside the
 * app's timeout and the send button stayed disabled.
 */
function blockedIndex_() {
  const phones = Object.create(null);
  const emails = Object.create(null);
  try {
    const data = getBlockedSheet_().getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      const p = normalizePhoneDigits_(data[i][0]);
      const e = String(data[i][1] == null ? '' : data[i][1]).trim().toLowerCase();
      if (p) phones[p] = true;
      if (e) emails[e] = true;
    }
  } catch (err) {
    // Fail open: a spreadsheet hiccup must not silently empty the list.
    Logger.log('blockedIndex_ error (treating nobody as blocked): ' + err);
  }
  return { phones: phones, emails: emails };
}

/**
 * The client list as the admin app shows it: one entry per PERSON, newest
 * booking's details winning, with an email, not blocked.
 */
function announcementRecipients_() {
  const ss = getCRMSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
  const data = sheet.getDataRange().getValues();
  const blocked = blockedIndex_();

  const rows = [];
  for (var i = 1; i < data.length; i++) {
    const status = normalizeSheetStatus_(data[i][7]);
    // Time blocks and unclaimed booking links are not people.
    if (status === 'BLOCKED' || status === 'INVITED') continue;
    const name = String(data[i][1] || '').trim();
    const email = String(data[i][6] || '').trim();
    if (!name || !email || email.indexOf('@') < 0) continue;
    rows.push({
      name: name,
      phone: String(data[i][2] || '').trim(),
      email: email,
      startMs: appointmentRowStartMs_(data[i][4], data[i][5]),
    });
  }
  // Newest first so the freshest contact details win, exactly as
  // deduplicateClients does in the app.
  rows.sort(function (a, b) {
    const av = isNaN(a.startMs) ? 0 : a.startMs;
    const bv = isNaN(b.startMs) ? 0 : b.startMs;
    return bv - av;
  });

  const seen = Object.create(null);
  const out = [];
  for (var r = 0; r < rows.length; r++) {
    const row = rows[r];
    // Same derived identity as clientKeyForBooking in the app.
    const phoneDigits = row.phone.replace(/\D/g, '');
    const key = phoneDigits
      ? phoneDigits
      : (row.name && row.email ? row.name.toLowerCase() + '|' + row.email.toLowerCase() : row.name.toLowerCase());
    if (!key || seen[key]) continue;
    if (blocked.phones[normalizePhoneDigits_(row.phone)] || blocked.emails[row.email.toLowerCase()]) continue;
    seen[key] = true;
    out.push({ name: row.name, email: row.email, phone: row.phone });
  }
  return out;
}

/** Escape, then turn **this** into bold. Escaping first keeps the tags ours. */
function announcementInline_(text) {
  return escapeHtml(text).replace(/\*\*([^*]+)\*\*/g, '<strong>$1</strong>');
}

/**
 * Strip anything dangerous from rich HTML composed or pasted in the Admin app's
 * editor while keeping safe formatting (bold, italic, underline, font, size,
 * headings, lists, links).
 */
function sanitizeAnnouncementRichHtml_(html) {
  return String(html || '')
    .replace(/<(?:script|iframe|object|embed|style|meta|link)\b[^>]*>[\s\S]*?<\/(?:script|iframe|object|embed|style|meta|link)>/gi, '')
    .replace(/<(?:script|iframe|object|embed|style|meta|link)\b[^>]*\/?>/gi, '')
    .replace(/\son[a-z]+\s*=\s*(?:"[^"]*"|'[^']*'|[^\s>]+)/gi, '')
    .replace(/href\s*=\s*(?:"javascript:[^"]*"|'javascript:[^']*')/gi, 'href="#"');
}

/**
 * Wrap her body in the studio's house email card.
 *
 * Accepts either:
 *   1. Rich HTML from the Admin app's formatting editor (or pasted from Notes /
 *      Mail / Docs), sanitized and wrapped in the house card; or
 *   2. Legacy plain text (`## ` pink headings, `**bold**`, blank-line
 *      paragraphs).
 */
function announcementBodyToHtml_(body) {
  const raw = String(body == null ? '' : body).replace(/\r\n/g, '\n').trim();
  const isRich = /<(?:p|div|br|strong|b|em|i|u|s|span|h[1-6]|ul|ol|li|font)\b/i.test(raw);
  var html = '';
  if (isRich) {
    html =
      '<div style="font-size:16px;color:#1a1a1a;line-height:1.7;">' +
      sanitizeAnnouncementRichHtml_(raw) +
      '</div>';
  } else {
    const blocks = raw.split(/\n\s*\n/);
    for (var i = 0; i < blocks.length; i++) {
      const block = blocks[i].trim();
      if (!block) continue;
      if (block.indexOf('## ') === 0) {
        html +=
          '<p style="font-size:15px;color:#b2739a;line-height:1.6;margin:0 0 8px 0;font-weight:600;letter-spacing:0.02em;">' +
          announcementInline_(block.slice(3).trim()) +
          '</p>';
        continue;
      }
      const lines = block.split('\n').map(function (l) { return announcementInline_(l.trim()); });
      html +=
        '<p style="font-size:16px;color:#1a1a1a;line-height:1.7;margin:0 0 20px 0;">' +
        lines.join('<br>') +
        '</p>';
    }
  }
  return (
    '<div style="font-family:sans-serif;padding:40px;max-width:500px;margin:auto;border:1px solid #f0f0f0;border-radius:12px;background-color:#ffffff;">' +
    html +
    '<hr style="border:none;border-top:1px solid #f0f0f0;margin:36px 0 20px 0;">' +
    '<p style="font-size:13px;color:#999;text-align:center;margin:0;">Roni\'s Nail Studio &middot; ' +
    escapeHtml(STUDIO_ADDRESS) +
    '</p></div>'
  );
}

function handleOwnerListAnnouncements(d) {
  const secret = PropertiesService.getScriptProperties().getProperty('BOOKING_ADMIN_SECRET');
  if (!secret || String(d.adminSecret || '').trim() !== String(secret).trim()) {
    return jsonResponse_({ status: 'error', message: 'unauthorized' });
  }
  const data = getAnnouncementsSheet_().getDataRange().getValues();
  const out = [];
  for (var i = 1; i < data.length; i++) {
    const a = announcementRowToObj_(data[i]);
    if (a.id) out.push(a);
  }
  out.sort(function (a, b) { return (b.updatedAtMs || 0) - (a.updatedAtMs || 0); });
  return jsonResponse_({ status: 'success', announcements: out });
}

/** Create or update one announcement. Returns its id. */
function handleOwnerSaveAnnouncement(d) {
  const secret = PropertiesService.getScriptProperties().getProperty('BOOKING_ADMIN_SECRET');
  if (!secret || String(d.adminSecret || '').trim() !== String(secret).trim()) {
    return jsonResponse_({ status: 'error', message: 'unauthorized' });
  }
  const subject = String(d.subject || '').trim();
  const body = String(d.body == null ? '' : d.body);
  if (!subject || !body.trim()) return jsonResponse_({ status: 'error', message: 'missing_fields' });
  var id = String(d.id || '').trim();

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(WEB_ACTION_LOCK_TIMEOUT_MS)) {
    return jsonResponse_({ status: 'error', message: 'server_busy' });
  }
  try {
    const sh = getAnnouncementsSheet_();
    const data = sh.getDataRange().getValues();
    if (id) {
      for (var i = 1; i < data.length; i++) {
        if (String(data[i][0] || '').trim() !== id) continue;
        sh.getRange(i + 1, 2).setValue(subject);
        sh.getRange(i + 1, 3).setValue(body);
        sh.getRange(i + 1, 5).setValue(new Date());
        SpreadsheetApp.flush();
        return jsonResponse_({ status: 'success', id: id });
      }
    }
    id = 'a' + String(Date.now());
    const now = new Date();
    sh.appendRow([id, subject, body, now, now]);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return jsonResponse_({ status: 'success', id: id });
}

/**
 * Delete an announcement. Its send log is kept: if she recreates something
 * similar it gets a new id anyway, and the log is the only record of who was
 * actually emailed.
 */
function handleOwnerDeleteAnnouncement(d) {
  const secret = PropertiesService.getScriptProperties().getProperty('BOOKING_ADMIN_SECRET');
  if (!secret || String(d.adminSecret || '').trim() !== String(secret).trim()) {
    return jsonResponse_({ status: 'error', message: 'unauthorized' });
  }
  const id = String(d.id || '').trim();
  if (!id) return jsonResponse_({ status: 'error', message: 'missing_fields' });
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(WEB_ACTION_LOCK_TIMEOUT_MS)) {
    return jsonResponse_({ status: 'error', message: 'server_busy' });
  }
  try {
    const sh = getAnnouncementsSheet_();
    const data = sh.getDataRange().getValues();
    for (var i = data.length - 1; i >= 1; i--) {
      if (String(data[i][0] || '').trim() === id) sh.deleteRow(i + 1);
    }
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return jsonResponse_({ status: 'success' });
}

/** Recipient count, how many already went out, and today's remaining quota. */
function handleOwnerAnnouncementStatus(d) {
  const secret = PropertiesService.getScriptProperties().getProperty('BOOKING_ADMIN_SECRET');
  if (!secret || String(d.adminSecret || '').trim() !== String(secret).trim()) {
    return jsonResponse_({ status: 'error', message: 'unauthorized' });
  }
  const id = String(d.id || '').trim();
  const recipients = announcementRecipients_();
  const sent = id ? announcementAlreadySent_(id) : Object.create(null);
  var remaining = 0;
  for (var i = 0; i < recipients.length; i++) {
    if (!sent[recipients[i].email.toLowerCase()]) remaining++;
  }
  var quota = 0;
  try {
    quota = MailApp.getRemainingDailyQuota();
  } catch (err) {
    quota = 0;
  }
  return jsonResponse_({
    status: 'success',
    total: recipients.length,
    sent: recipients.length - remaining,
    remaining: remaining,
    quotaToday: quota,
  });
}

/**
 * Send an announcement.
 *
 * `testTo` sends ONE copy to that address and logs nothing, so it can be run
 * as often as she likes. Otherwise it mails unsent recipients, capped by
 * `limit` and by the account's remaining Gmail quota, logging each as it goes
 * so the next run continues rather than repeats.
 */
function handleOwnerSendAnnouncement(d) {
  const secret = PropertiesService.getScriptProperties().getProperty('BOOKING_ADMIN_SECRET');
  if (!secret || String(d.adminSecret || '').trim() !== String(secret).trim()) {
    return jsonResponse_({ status: 'error', message: 'unauthorized' });
  }
  const id = String(d.id || '').trim();
  if (!id) return jsonResponse_({ status: 'error', message: 'missing_fields' });

  var subject = '';
  var body = '';
  const adata = getAnnouncementsSheet_().getDataRange().getValues();
  for (var a = 1; a < adata.length; a++) {
    if (String(adata[a][0] || '').trim() !== id) continue;
    subject = String(adata[a][1] || '').trim();
    body = String(adata[a][2] || '');
    break;
  }
  if (!subject || !body.trim()) return jsonResponse_({ status: 'error', message: 'not_found' });
  const html = announcementBodyToHtml_(body);

  const testTo = String(d.testTo || '').trim();
  if (testTo) {
    // Stamp the time into the test subject so each test is its own thread.
    // Gmail groups same-subject messages into one conversation and COLLAPSES
    // the text repeated from an earlier one behind a "..." — which made a
    // re-sent test look like the email was being cut off halfway.
    const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'MMM d h:mm a');
    MailApp.sendEmail({
      to: testTo,
      name: "Roni's Nail Studio",
      subject: '[TEST ' + stamp + '] ' + subject,
      htmlBody:
        '<p style="font-family:sans-serif;font-size:14px;color:#b45309;background:#fffbeb;padding:12px;border-radius:8px;border:1px solid #fcd34d;max-width:500px;margin:0 auto 16px;">' +
        '<strong>Test copy.</strong> Clients have NOT been emailed. Their version has no banner and no [TEST] in the subject.</p>' +
        html,
    });
    return jsonResponse_({ status: 'success', test: true, sentTo: testTo });
  }

  const recipients = announcementRecipients_();
  const already = announcementAlreadySent_(id);
  var quota = 0;
  try {
    quota = MailApp.getRemainingDailyQuota();
  } catch (err) {
    quota = 0;
  }
  // Leave headroom for tomorrow morning's reminders and today's confirmations:
  // Gmail's cap is a rolling day, so a 10am blast still counts at 8am.
  var budget = Math.max(0, quota - ANNOUNCEMENT_EMAIL_RESERVE);
  const askedLimit = Math.floor(Number(d.limit));
  if (isFinite(askedLimit) && askedLimit > 0) budget = Math.min(budget, askedLimit);
  if (budget <= 0) return jsonResponse_({ status: 'error', message: 'quota_exhausted' });

  const log = getAnnouncementLogSheet_();
  var sent = 0;
  const failed = [];
  for (var i = 0; i < recipients.length && sent < budget; i++) {
    const rcp = recipients[i];
    if (already[rcp.email.toLowerCase()]) continue;
    try {
      MailApp.sendEmail({ to: rcp.email, name: "Roni's Nail Studio", subject: subject, htmlBody: html });
      // Logged one at a time: if this run dies partway, the next must not
      // re-mail whoever already got it.
      log.appendRow([id, rcp.email, rcp.name, new Date()]);
      SpreadsheetApp.flush();
      already[rcp.email.toLowerCase()] = true;
      sent++;
    } catch (mailErr) {
      failed.push(rcp.email);
      Logger.log('handleOwnerSendAnnouncement: failed for ' + rcp.email + ': ' + mailErr);
    }
  }
  var remaining = 0;
  for (var k = 0; k < recipients.length; k++) {
    if (!already[recipients[k].email.toLowerCase()]) remaining++;
  }
  return jsonResponse_({
    status: 'success',
    sent: sent,
    remaining: remaining,
    total: recipients.length,
    failed: failed.length,
  });
}


/* ---- Scheduled announcement (10am, Dec 30 2026) ----
 * Armed by the first web request the studio-owned deployment handles, so the
 * one-time trigger belongs to the studio account and mails from it. The text is
 * an ordinary row in Announcements: Roni can edit it, or delete it to cancel. */
const SCHED_ANN_ID = 'sched-2026-12-30';
const SCHED_ANN_PROP = 'SCHED_ANN_2026_12_30';
const SCHED_ANN_AT_MS = Date.parse('2026-12-30T10:00:00-05:00');
const SCHED_ANN_STOP_MS = Date.parse('2027-01-04T00:00:00-05:00');
const SCHED_ANN_SUBJECT = "A little reminder for the new year ♡";
const SCHED_ANN_BODY = "Hi all! ♡\n\nWith the new year right around the corner, I wanted to send out a little reminder regarding the upcoming pricing changes and updated referral program.\n\n## ⋆˚♡ Updated pricing\n\nEffective January 1st, 2027:\n\n• Structured Gel Manicure: $85\n• Cash discount: $10 off (previously $5 off)\n• Separate refill pricing will no longer be offered.\n\nAll updated pricing will be reflected on my booking site.\n\n## ⋆˚♡ A little update on Gel-X\n\nWhile my main focus moving forward will be natural nails, I’ve decided to continue offering Gel X services while my current supplies last!\n\nI’m not completely closing the door on Gel X just yet. If there’s enough interest and demand from you guys, I’d be more than happy to reconsider keeping it as a permanent service.\n\n## ⋆˚♡ Updated referral program\n\nA little something for you and your besties!\n\n• Your friend will receive $15 off their first appointment.\n• You’ll receive $15 off your next appointment once your friend has completed their first appointment with me.\n\nIt’s my little way of giving back to those of you who continue to recommend my studio and support my small business.\n\nThank you all for another year of endless yap sessions and trusting me with your nails. I’m so so grateful from the bottom of my heart for the little community we’ve built together. Not only are you my clients, but most of you have become much more to me. Thank you so much, I can’t wait to see what 2027 brings us!\n\nHappy New Year! ₊˚⋆♡\n\nWith love,\nRoni\nRoni’s Nail Studio";

function armScheduledAnnouncement_() {
  try {
    const props = PropertiesService.getScriptProperties();
    if (props.getProperty(SCHED_ANN_PROP) || Date.now() > SCHED_ANN_AT_MS) return;
    if (Session.getEffectiveUser().getEmail().toLowerCase() !== 'ronisnailstudio@gmail.com') return;
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(1000)) return;
    try {
      if (props.getProperty(SCHED_ANN_PROP)) return;
      ScriptApp.newTrigger('sendScheduledAnnouncement_').timeBased().at(new Date(SCHED_ANN_AT_MS)).create();
      const now = new Date();
      getAnnouncementsSheet_().appendRow([SCHED_ANN_ID, SCHED_ANN_SUBJECT, SCHED_ANN_BODY, now, now]);
      SpreadsheetApp.flush();
      props.setProperty(SCHED_ANN_PROP, 'armed');
    } finally { lock.releaseLock(); }
  } catch (e) { Logger.log('armScheduledAnnouncement_ failed: ' + e); }
}

/** No client data: only whether the timer is set. */
function schedAnnStatus_() {
  const st = String(PropertiesService.getScriptProperties().getProperty(SCHED_ANN_PROP) || 'not_armed');
  return {
    state: st === 'armed' || st === 'not_armed' ? st : 'ran',
    studioAccount: Session.getEffectiveUser().getEmail().toLowerCase() === 'ronisnailstudio@gmail.com',
    timers: ScriptApp.getProjectTriggers().filter(function (t) { return t.getHandlerFunction() === 'sendScheduledAnnouncement_'; }).length,
  };
}

function sendScheduledAnnouncement_() {
  const now = Date.now();
  if (now < SCHED_ANN_AT_MS - 20 * 60000 || now > SCHED_ANN_STOP_MS) return;
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'sendScheduledAnnouncement_') ScriptApp.deleteTrigger(t);
  });
  const props = PropertiesService.getScriptProperties();
  const r = JSON.parse(handleOwnerSendAnnouncement({
    adminSecret: props.getProperty('BOOKING_ADMIN_SECRET'), id: SCHED_ANN_ID,
  }).getContent());
  props.setProperty(SCHED_ANN_PROP, JSON.stringify(r));
  // Over Gmail's daily cap: the rest goes out a day later. A deleted row
  // returns not_found, which ends it.
  if (r.remaining > 0 || r.message === 'quota_exhausted') {
    ScriptApp.newTrigger('sendScheduledAnnouncement_').timeBased().at(new Date(now + 24 * 3600000 + 10 * 60000)).create();
  }
}
