/**
 * PHUC LONG BOWLING LEAGUE BOT
 * Stage 5 + Custom image replies
 *
 * Built-in commands:
 *   /bowl  /bowl saturday
 *   /newsession [YYYY-MM-DD] | /score ... | /session | /endsession | /results | /leaderboard
 *   @Bot score ... | /ping | /help
 *
 * Custom commands: add rows to the "Replies" tab (Command | User | Message | Image).
 *   - Match by @username; leave User blank for the default reply.
 *   - Image = a Telegram file_id (blank = text only).
 *   - To get a file_id: send the photo to the bot in a DM; it replies with the code.
 *
 * Run by hand: initSheets, setCommands, selfTest, installTriggers, resetBot, checkBot, webhookInfo
 */

/* ============ SETTINGS ============ */
function props_()    { return PropertiesService.getScriptProperties(); }
function token_()    { return props_().getProperty('BOT_TOKEN'); }
function sheetId_()  { return props_().getProperty('SHEET_ID'); }
function ss_()       { return SpreadsheetApp.openById(sheetId_()); }
function api_(method){ return 'https://api.telegram.org/bot' + token_() + '/' + method; }

/* ============================================================
 *  EDITABLE MESSAGES  — change the wording here anytime
 * ============================================================ */
function helpText_() {
  return [
    '<b>🎳 Phuc Long Bowling League Bot</b>', '',
    '<b>Bowling now?</b>',
    '• /bowl — alleys open right now',
    '• /bowl saturday — hours for that day', '',
    '<b>Scores</b>',
    '• /newsession — start a session (today)',
    '• /newsession 2026-09-01 — backdate a session',
    '• /score 150 — log a game for yourself',
    '• /score 150 165 180 — several games at once',
    '• /score 150 @name — log for someone else',
    '• /score @john 150 @mary 170 — several people at once',
    '• /session — see the open session\'s scores',
    '• /endsession — close it &amp; crown the winner/loser',
    '• /results — winner/loser of the latest session',
    '• /leaderboard — all-time standings by average',
    '• /spend — how much each player has spent bowling', '',
    '<b>Sessions &amp; reminders</b>',
    '• /schedule 2026-09-13 7pm SuperBowl — plan an outing',
    '• /in — you\'re coming (or /in @name @name to add others)',
    '• /out — withdraw (or /out @name to remove others)',
    '• /who — see who\'s coming',
    '• /cancelnext — cancel the next outing', '',
    '/ping — check I\'m awake   •   /help — this message'
  ].join('\n');
}
function invalidText_()    { return '🤔 Sorry, I didn\'t get that. Type /help to see what I can do.'; }
function scoreUsageText_() { return '⚠️ I need a score. Examples: <code>/score 150</code>  •  <code>/score 150 165 180</code>  •  <code>/score 150 @name</code>  •  <code>/score @john 150 @mary 170</code>'; }
function noSessionText_()  { return '⚠️ No active session yet. Start one with <b>/newsession</b>, then log scores.'; }
function badDateText_()    { return '⚠️ I couldn\'t read that date. Use <b>YYYY-MM-DD</b>, e.g. <code>/newsession 2026-09-01</code>.'; }

function winnerLines_() {
  return [
    'absolutely smashed it. someone check his youtube watch history 🎳🔥',
    'is tonight\'s strike machine. Call him KING. 👑',
    'carried the whole league. Bro REALLY does not want to meet Tris 💪',
    'winner again? buy bowling ball lor 😎',
    ' - our brother cooked today. Congrats u stupid slut 🏆',
    'is on fire — definitely gonna be horny tonight. 🚒🔥'
  ];
}
function loserLines_() {
  return [
    'gutter-ball connoisseur today. Better luck next round! 😅',
    'REALLY wants to meet Tris 🙈',
    'today is legit not interested. 🎳💀',
    '- tmr go SOLO practice srs 😬',
    'last place, u dirty slut. 🫶',
    'the pins were perfectly safe tonight. 🛡️😂'
  ];
}
// 9am reminder. Attendees listed one per line, then the @fatleb call-out line.
// EDIT the @fatleb line below freely — it's the tag + your message on one line.
function reminderText_(date, time, alley, attendeeLines) {
  return [
    '🎳 <b>BOWLING TODAY!</b>',
    '📍 ' + esc_(alley),
    '🕐 ' + esc_(time),
    '',
    '<b>Confirmed Attendees:</b>',
    (attendeeLines || 'nobody RSVP\'d yet 👀'),
    '',
    '@fatleb FAGYU cinnamon u horny bitch. if u ghost or late 100 pushup srs👻'
  ].join('\n');
}
/* ============================================================ */

/* ============ TABS & HEADERS ============ */
var TABS = {
  Players:  ['Name','Username','UserID','DateAdded','Active'],
  Alleys:   ['Alley','Contact','MonOpen','MonClose','TueOpen','TueClose','WedOpen','WedClose',
             'ThuOpen','ThuClose','FriOpen','FriClose','SatOpen','SatClose','SunOpen','SunClose'],
  Sessions: ['SessionID','Date','Time','Alley','Players','Status','ReminderSent'],
  Scores:   ['Timestamp','SessionID','Date','Player','UserID','Game','Score','Status'],
  Replies:  ['Command','User','Message','Image'],
  Schedule: ['Date','Time','Alley','Attendees','ReminderSent'],
  Config:   ['Key','Value']
};

/* ============ ONE-TIME SHEET BUILDER — safe to re-run ============ */
function initSheets() {
  var ss = ss_();
  Object.keys(TABS).forEach(function(name) {
    var sh = ss.getSheetByName(name) || ss.insertSheet(name);
    var headers = TABS[name];
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
      sh.setFrozenRows(1);
    }
  });
  ss.getSheetByName('Alleys').getRange(1, 3, ss.getSheetByName('Alleys').getMaxRows(), 14).setNumberFormat('@');
  ss.getSheetByName('Sessions').getRange(1, 2, ss.getSheetByName('Sessions').getMaxRows(), 1).setNumberFormat('@');
  ss.getSheetByName('Scores').getRange(1, 3, ss.getSheetByName('Scores').getMaxRows(), 1).setNumberFormat('@');
  ss.getSheetByName('Schedule').getRange(1, 1, ss.getSheetByName('Schedule').getMaxRows(), 3).setNumberFormat('@');
  var cfg = ss.getSheetByName('Config');
  if (cfg.getLastRow() < 2) cfg.getRange(2, 1, 2, 2).setValues([['TZ','Asia/Singapore'],['LeagueName','Phuc Long Bowling League']]);
  var def = ss.getSheetByName('Sheet1');
  if (def && def.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(def);
  SpreadsheetApp.flush();
}

/* ============ TELEGRAM SEND ============ */
function send_(chatId, text) {
  UrlFetchApp.fetch(api_('sendMessage'), {
    method: 'post', contentType: 'application/json',
    payload: JSON.stringify({ chat_id: chatId, text: text, parse_mode: 'HTML', disable_web_page_preview: true }),
    muteHttpExceptions: true
  });
}
function sendPhoto_(chatId, fileId, caption) {
  var resp = UrlFetchApp.fetch(api_('sendPhoto'), {
    method: 'post', contentType: 'application/json',
    payload: JSON.stringify({ chat_id: chatId, photo: fileId, caption: caption || '', parse_mode: 'HTML' }),
    muteHttpExceptions: true
  });
  var data; try { data = JSON.parse(resp.getContentText()); } catch (e) { data = { ok: false }; }
  if (!data.ok && caption) send_(chatId, caption); // if the image fails, at least send the text
  return data.ok;
}
function esc_(s) { return String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;'); }
function mention_(name, userId) {
  return userId ? '<a href="tg://user?id=' + userId + '">' + esc_(name) + '</a>' : '<b>' + esc_(name) + '</b>';
}
function pick_(arr) { return arr[Math.floor(Math.random() * arr.length)]; }

/* ============ DUPLICATE GUARD ============ */
function alreadySeen_(updateId) {
  var cache = CacheService.getScriptCache();
  var key = 'u' + updateId;
  if (cache.get(key)) return true;
  var p = props_();
  var hwm = Number(p.getProperty('HWM') || '0');
  if (updateId <= hwm) return true;
  cache.put(key, '1', 600);
  p.setProperty('HWM', String(updateId));
  return false;
}

/* ============ SWEEP ============ */
function sweep() {
  var p = props_();
  var offset = Number(p.getProperty('OFFSET') || '0');
  try {
    var resp = UrlFetchApp.fetch(api_('getUpdates') + '?timeout=0&offset=' + offset, { muteHttpExceptions: true });
    var data = JSON.parse(resp.getContentText());
    if (data.ok && data.result && data.result.length) {
      data.result.forEach(function(update) {
        try { handleUpdate_(update); }
        catch (err) { Logger.log('handleUpdate error: ' + err); }
        offset = update.update_id + 1;
      });
      p.setProperty('OFFSET', String(offset));
    }
  } catch (err) { Logger.log('sweep error: ' + err); }
  try { maybeSendReminders_(); } catch (e) { Logger.log('reminder error: ' + e); }
}

function botUsername_() {
  var cache = CacheService.getScriptCache();
  var u = cache.get('botuser');
  if (u) return u;
  try {
    var me = JSON.parse(UrlFetchApp.fetch(api_('getMe'), { muteHttpExceptions: true }).getContentText());
    if (me.ok) { u = me.result.username; cache.put('botuser', u, 21600); return u; }
  } catch (e) {}
  return '';
}

/* ============ THE BRAIN ============ */
function handleUpdate_(update) {
  if (!update || update.update_id == null) return;
  if (alreadySeen_(update.update_id)) return;
  var msg = update.message;
  if (!msg) return;
  var chatId = msg.chat.id;
  try {
    captureUser_(msg.from);
    if (msg.chat.type === 'group' || msg.chat.type === 'supergroup') props_().setProperty('GROUP_CHAT_ID', String(chatId));

    // Photo sent in a DM -> reply with its file_id (for the Replies tab). Ignored in groups.
    if (msg.photo && msg.photo.length) {
      if (msg.chat.type === 'private') {
        var fid = msg.photo[msg.photo.length - 1].file_id;
        send_(chatId, '🖼 <b>file_id</b>\n<code>' + esc_(fid) + '</code>\n\nPaste this into the <b>Image</b> column of the Replies tab.');
      }
      return;
    }

    if (!msg.text) return;

    var text = msg.text.trim();
    var isPrivate = msg.chat.type === 'private';
    var uname = botUsername_();
    var mentioned = uname && text.toLowerCase().indexOf('@' + uname.toLowerCase()) !== -1;
    var firstTok = text.split(/\s+/)[0];

    if (firstTok.charAt(0) === '/') {
      var at = firstTok.indexOf('@');
      var cmdName = (at === -1 ? firstTok : firstTok.slice(0, at)).toLowerCase();
      var cmdBot  = at === -1 ? '' : firstTok.slice(at + 1).toLowerCase();
      if (cmdBot && uname && cmdBot !== uname.toLowerCase()) return;
      var argText = text.slice(firstTok.length).trim();

      if (cmdName === '/start' || cmdName === '/help') send_(chatId, helpText_());
      else if (cmdName === '/ping')        send_(chatId, 'pong 🎳');
      else if (cmdName === '/bowl')        handleBowl_(chatId, text);
      else if (cmdName === '/newsession')  handleNewSession_(chatId, argText);
      else if (cmdName === '/score')       handleScore_(chatId, argText, msg.from);
      else if (cmdName === '/session')     handleSessionStatus_(chatId);
      else if (cmdName === '/endsession')  handleEndSession_(chatId);
      else if (cmdName === '/results')     handleResults_(chatId);
      else if (cmdName === '/leaderboard') handleLeaderboard_(chatId);
      else if (cmdName === '/spend')       handleSpend_(chatId);
      else if (cmdName === '/schedule')    handleSchedule_(chatId, argText, msg.from);
      else if (cmdName === '/in')          handleIn_(chatId, argText, msg.from);
      else if (cmdName === '/out')         handleOut_(chatId, argText, msg.from);
      else if (cmdName === '/who')         handleWho_(chatId);
      else if (cmdName === '/cancelnext')  handleCancelNext_(chatId);
      else if (cmdName === '/someoneishorny') handleSomeoneIsHorny_(chatId, argText);
      else if (!handleCustomReply_(chatId, cmdName, msg.from)) send_(chatId, invalidText_());
      return;
    }

    var addressed = isPrivate || mentioned;
    if (!addressed) return;

    if (/\bbowl\b/i.test(text)) { handleBowl_(chatId, text); return; }
    if (/\bscore\b/i.test(text)) {
      var stripped = text;
      if (uname) stripped = stripped.replace(new RegExp('@' + uname, 'ig'), '');
      handleScore_(chatId, stripped.replace(/\bscore\b/i, '').trim(), msg.from);
      return;
    }
    send_(chatId, invalidText_());
  } catch (err) {
    send_(chatId, '⚠️ Error: ' + esc_(String((err && err.message) || err)));
  }
}

/* ============ CUSTOM IMAGE REPLIES (from the Replies tab) ============ */
// Look up a command's row for a given username. Returns {exists, row, personal}.
function customReplyRow_(command, username) {
  var sh = ss_().getSheetByName('Replies');
  if (!sh) return { exists: false };
  var last = sh.getLastRow();
  if (last < 2) return { exists: false };
  var vals = sh.getRange(2, 1, last - 1, 4).getValues(); // Command, User, Message, Image
  var u = String(username || '').toLowerCase().replace(/^@/, '');
  var personal = null, def = null, exists = false;
  vals.forEach(function(r) {
    if (String(r[0]).replace(/^\//, '').toLowerCase() !== command) return;
    exists = true;
    var ru = String(r[1] || '').trim().toLowerCase().replace(/^@/, '');
    if (!ru) { if (!def) def = r; }
    else if (u && ru === u) personal = r;
  });
  return { exists: exists, row: personal || def, personal: !!personal };
}

function sendReplyRow_(chatId, row) {
  var message = String(row[2] || '');
  var image = String(row[3] || '').trim();
  if (image) sendPhoto_(chatId, image, message);
  else send_(chatId, message || '(no message set)');
}

// /horny etc. — reply based on the SENDER's username
function handleCustomReply_(chatId, cmdName, from) {
  var cmd = String(cmdName).replace(/^\//, '').toLowerCase();
  if (!cmd) return false;
  var senderU = (from && from.username) ? String(from.username) : '';
  var res = customReplyRow_(cmd, senderU);
  if (!res.exists) return false;               // unknown command -> caller shows "invalid"
  if (res.row) sendReplyRow_(chatId, res.row);
  return true;
}

// /someoneishorny @username — reply based on the NAMED username's "horny" row
function handleSomeoneIsHorny_(chatId, argText) {
  var target = String(argText || '').trim().split(/\s+/)[0].replace(/^@/, '');
  if (!target) { send_(chatId, 'Usage: <code>/someoneishorny @username</code>'); return; }
  var res = customReplyRow_('horny', target);
  if (res.row && res.personal) { sendReplyRow_(chatId, res.row); return; }
  send_(chatId, '😴 No horny message set for @' + esc_(target) + ' yet.');
}

/* ================= SCHEDULING & 9AM REMINDERS ================= */
function getUpcomingSchedule_() {
  var sh = ss_().getSheetByName('Schedule');
  if (!sh) return null;
  var last = sh.getLastRow();
  if (last < 2) return null;
  var vals = sh.getRange(2, 1, last - 1, 5).getValues(); // Date,Time,Alley,Attendees,ReminderSent
  var today = todayStr_();
  var best = null;
  for (var i = 0; i < vals.length; i++) {
    var d = dateStr_(vals[i][0]);
    if (d >= today && !String(vals[i][4]).trim()) {
      if (!best || d < best.date) best = { row: i + 2, date: d, time: timeStr_(vals[i][1]), alley: String(vals[i][2]), attendees: String(vals[i][3] || '') };
    }
  }
  return best;
}

function buildAttendeeTags_(attendeesStr) {
  var toks = String(attendeesStr || '').split(',').map(function(s){ return s.trim(); }).filter(Boolean);
  if (!toks.length) return '';
  var byId = {};
  getPlayers_().forEach(function(p){ byId[String(p.userId)] = p; });
  return toks.map(function(tok){
    if (tok.charAt(0) === '@') return tok;              // @username — displays and pings
    if (/^\d+$/.test(tok)) {                            // legacy userId (person had no username)
      var p = byId[tok];
      if (p && p.username) { var u = String(p.username); return u.charAt(0) === '@' ? u : '@' + u; }
      return mention_(p ? p.name : 'bowler', tok);      // tappable, still pings
    }
    return '@' + tok;
  }).join('\n');
}

function handleSchedule_(chatId, argText, from) {
  var toks = String(argText || '').trim().split(/\s+/).filter(Boolean);
  if (toks.length < 3) {
    send_(chatId, 'Usage: <code>/schedule YYYY-MM-DD &lt;time&gt; &lt;alley&gt;</code>\nExample: <code>/schedule 2026-09-13 7pm SuperBowl Toa Payoh</code>');
    return;
  }
  var date = toks[0];
  if (!validDateStr_(date)) { send_(chatId, badDateText_()); return; }
  var time = toks[1];
  var alley = toks.slice(2).join(' ');
  var attendees = (from && from.id) ? String(from.id) : '';
  ss_().getSheetByName('Schedule').appendRow([date, time, alley, attendees, '']);
  SpreadsheetApp.flush();
  send_(chatId, '🗓 <b>Bowling scheduled!</b>\n📍 ' + esc_(alley) + '\n📅 ' + esc_(date) + '\n🕐 ' + esc_(time) +
    '\n\nSay <b>/in</b> to join. I\'ll remind everyone at 9am on the day.');
}

// Store attendees as @username (displays and pings without any lookup).
function attendeeToken_(target) { return '@' + String(target).replace(/^@/, ''); }
function selfToken_(from) { return (from && from.username) ? ('@' + from.username) : String((from && from.id) || ''); }
function parseTargets_(argText) {
  var toks = String(argText || '').trim().split(/\s+/).filter(Boolean);
  var atToks = toks.filter(function(t){ return t.charAt(0) === '@'; });
  if (atToks.length) return atToks.map(function(t){ return t.slice(1); });
  if (toks.length) return [toks.join(' ')]; // a single bare name
  return [];
}

function handleIn_(chatId, argText, from) {
  var s = getUpcomingSchedule_();
  if (!s) { send_(chatId, 'No outing scheduled yet. Use /schedule first.'); return; }
  var ids = String(s.attendees).split(',').map(function(x){ return x.trim(); }).filter(Boolean);
  var targets = parseTargets_(argText);
  var tokens = targets.length ? targets.map(attendeeToken_) : [selfToken_(from)];
  tokens.forEach(function(tok){
    if (!tok) return;
    var dup = ids.some(function(x){ return x.toLowerCase() === tok.toLowerCase(); });
    if (!dup) ids.push(tok);
  });
  ss_().getSheetByName('Schedule').getRange(s.row, 4).setValue(ids.join(','));
  SpreadsheetApp.flush();
  send_(chatId, '✅ Added for ' + esc_(s.date) + '! (' + ids.length + ' going)\n\n<b>Confirmed Attendees:</b>\n' + (buildAttendeeTags_(ids.join(',')) || '—'));
}

function handleOut_(chatId, argText, from) {
  var s = getUpcomingSchedule_();
  if (!s) { send_(chatId, 'No outing scheduled.'); return; }
  var ids = String(s.attendees).split(',').map(function(x){ return x.trim(); }).filter(Boolean);
  var targets = parseTargets_(argText);
  var remove = (targets.length ? targets.map(attendeeToken_) : [selfToken_(from)]).map(function(x){ return x.toLowerCase(); });
  ids = ids.filter(function(x){ return remove.indexOf(x.toLowerCase()) === -1; });
  ss_().getSheetByName('Schedule').getRange(s.row, 4).setValue(ids.join(','));
  SpreadsheetApp.flush();
  send_(chatId, '👋 Updated for ' + esc_(s.date) + '. (' + ids.length + ' going)\n\n<b>Confirmed Attendees:</b>\n' + (buildAttendeeTags_(ids.join(',')) || '—'));
}

function handleWho_(chatId) {
  var s = getUpcomingSchedule_();
  if (!s) { send_(chatId, 'No outing scheduled. Use /schedule.'); return; }
  var tags = buildAttendeeTags_(s.attendees);
  send_(chatId, '🗓 <b>Next outing</b>\n📍 ' + esc_(s.alley) + '\n📅 ' + esc_(s.date) + '\n🕐 ' + esc_(s.time) +
    '\n\n<b>Confirmed Attendees:</b>\n' + (tags || 'nobody yet — say /in!'));
}

function handleCancelNext_(chatId) {
  var s = getUpcomingSchedule_();
  if (!s) { send_(chatId, 'No upcoming outing to cancel.'); return; }
  ss_().getSheetByName('Schedule').getRange(s.row, 5).setValue('CANCELLED');
  SpreadsheetApp.flush();
  send_(chatId, '❌ Cancelled the outing on ' + esc_(s.date) + ' at ' + esc_(s.alley) + '. No 9am reminder will go out.');
}

// Runs every minute (called by sweep). Fires only during the 9 o'clock hour, SGT.
function maybeSendReminders_() {
  if (Utilities.formatDate(new Date(), tz_(), 'HH') !== '09') return;
  var gid = props_().getProperty('GROUP_CHAT_ID');
  if (!gid) return;
  var sh = ss_().getSheetByName('Schedule');
  if (!sh) return;
  var last = sh.getLastRow();
  if (last < 2) return;
  var today = todayStr_();
  var vals = sh.getRange(2, 1, last - 1, 5).getValues();
  for (var i = 0; i < vals.length; i++) {
    if (dateStr_(vals[i][0]) === today && !String(vals[i][4]).trim()) {
      send_(gid, reminderText_(today, timeStr_(vals[i][1]), String(vals[i][2]), buildAttendeeTags_(vals[i][3])));
      sh.getRange(i + 2, 5).setValue('Y');
      SpreadsheetApp.flush();
    }
  }
}

/* ============ CAPTURE USERS ============ */
function captureUser_(from) {
  if (!from || from.is_bot) return;
  var sh = ss_().getSheetByName('Players');
  var ids = sh.getRange(2, 3, Math.max(sh.getLastRow() - 1, 1), 1).getValues().flat().map(String);
  if (ids.indexOf(String(from.id)) !== -1) return;
  var name = [from.first_name, from.last_name].filter(Boolean).join(' ');
  sh.appendRow([ name, from.username ? '@' + from.username : '', from.id, new Date(), 'Y' ]);
  SpreadsheetApp.flush();
}

function getPlayers_() {
  var sh = ss_().getSheetByName('Players');
  var last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, 3).getValues()
    .filter(function(r){ return r[0] || r[2]; })
    .map(function(r){ return { name: String(r[0]), username: String(r[1] || ''), userId: r[2] }; });
}

/* ================= SESSIONS ================= */
function tz_() { return cfg_('TZ') || 'Asia/Singapore'; }
function leagueName_() { return cfg_('LeagueName') || 'Phuc Long Bowling League'; }
function todayStr_() { return Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd'); }
function dateStr_(v) {
  if (Object.prototype.toString.call(v) === '[object Date]') return Utilities.formatDate(v, tz_(), 'yyyy-MM-dd');
  return String(v);
}
function timeStr_(v) {
  if (Object.prototype.toString.call(v) === '[object Date]') return Utilities.formatDate(v, tz_(), 'HH:mm');
  return String(v);
}
function validDateStr_(s) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(s)) return false;
  var p = s.split('-').map(Number);
  var d = new Date(p[0], p[1] - 1, p[2]);
  return d.getFullYear() === p[0] && (d.getMonth() + 1) === p[1] && d.getDate() === p[2];
}

function getActiveSession_() {
  var sh = ss_().getSheetByName('Sessions');
  var last = sh.getLastRow();
  if (last < 2) return null;
  var vals = sh.getRange(2, 1, last - 1, 7).getValues();
  for (var i = vals.length - 1; i >= 0; i--) {
    if (String(vals[i][5]).toUpperCase() === 'OPEN') return { row: i + 2, id: vals[i][0], date: dateStr_(vals[i][1]) };
  }
  return null;
}
function getSessionInfo_(id) {
  var sh = ss_().getSheetByName('Sessions');
  var last = sh.getLastRow();
  if (last < 2) return null;
  var vals = sh.getRange(2, 1, last - 1, 7).getValues();
  for (var i = vals.length - 1; i >= 0; i--) {
    if (String(vals[i][0]) === String(id)) return { id: vals[i][0], date: dateStr_(vals[i][1]), status: String(vals[i][5]) };
  }
  return null;
}
function latestSessionId_() {
  var sh = ss_().getSheetByName('Sessions');
  var last = sh.getLastRow();
  if (last < 2) return null;
  var ids = sh.getRange(2, 1, last - 1, 1).getValues().flat().map(Number).filter(function(n){ return !isNaN(n); });
  return ids.length ? Math.max.apply(null, ids) : null;
}
function nextSessionId_() { var id = latestSessionId_(); return id ? id + 1 : 1; }

function handleNewSession_(chatId, argText) {
  var arg = String(argText || '').trim().split(/\s+/)[0];
  var date;
  if (arg) { if (!validDateStr_(arg)) { send_(chatId, badDateText_()); return; } date = arg; }
  else date = todayStr_();
  var sh = ss_().getSheetByName('Sessions');
  var last = sh.getLastRow();
  if (last >= 2) {
    var st = sh.getRange(2, 6, last - 1, 1).getValues();
    for (var i = 0; i < st.length; i++) if (String(st[i][0]).toUpperCase() === 'OPEN') sh.getRange(i + 2, 6).setValue('CLOSED');
  }
  var id = nextSessionId_();
  sh.appendRow([id, date, '', '', '', 'OPEN', '']);
  SpreadsheetApp.flush();
  send_(chatId, '🎳 <b>Session ' + id + '</b> started for ' + esc_(date) +
    '.\nLog scores with <code>/score 150</code> (add <code>@name</code> for someone else).');
}

function sessionTallies_(sessionId) {
  var sh = ss_().getSheetByName('Scores');
  var last = sh.getLastRow();
  if (last < 2) return [];
  var vals = sh.getRange(2, 2, last - 1, 7).getValues(); // B..H
  var map = {};
  vals.forEach(function(r) {
    if (String(r[0]) === String(sessionId) && String(r[6]).toUpperCase() === 'ACTIVE') {
      var nm = String(r[2]);
      if (!map[nm]) map[nm] = { name: nm, total: 0, games: 0, userId: '' };
      map[nm].total += Number(r[5]) || 0; map[nm].games++;
      if (!map[nm].userId && r[3]) map[nm].userId = r[3];
    }
  });
  return Object.keys(map).map(function(k){ return map[k]; });
}
function playerSessionGames_(sessionId, name) {
  var t = sessionTallies_(sessionId);
  for (var i = 0; i < t.length; i++) if (t[i].name.toLowerCase() === String(name).toLowerCase()) return t[i];
  return { total: 0, games: 0 };
}

function resultLines_(tallies) {
  if (!tallies.length) return [];
  if (tallies.length === 1) return ['', '🏆 Only one bowler this session — ' + mention_(tallies[0].name, tallies[0].userId) + ' wins by default!'];
  var totals = tallies.map(function(t){ return t.total; });
  var max = Math.max.apply(null, totals), min = Math.min.apply(null, totals);
  if (max === min) return ['', '🤝 Dead heat — everyone tied on ' + max + '. No winner, no loser today.'];
  var winners = tallies.filter(function(t){ return t.total === max; });
  var losers  = tallies.filter(function(t){ return t.total === min; });
  var out = [''];
  out.push('🏆 <b>Winner' + (winners.length > 1 ? 's' : '') + ':</b> ' +
    winners.map(function(w){ return mention_(w.name, w.userId); }).join(', ') + ' (' + max + ') — ' + pick_(winnerLines_()));
  out.push('💩 <b>Wooden spoon:</b> ' +
    losers.map(function(l){ return mention_(l.name, l.userId); }).join(', ') + ' (' + min + ') — ' + pick_(loserLines_()));
  return out;
}

function handleSessionStatus_(chatId) {
  var active = getActiveSession_();
  if (!active) { send_(chatId, 'No session is open right now. Start one with <b>/newsession</b>.'); return; }
  var tallies = sessionTallies_(active.id).sort(function(a,b){ return b.total - a.total; });
  var lines = ['<b>🎳 Session ' + active.id + '</b> (' + esc_(active.date) + ') — <b>OPEN</b>', ''];
  if (!tallies.length) lines.push('No scores logged yet.');
  else tallies.forEach(function(t,i){ lines.push((i+1) + '. <b>' + esc_(t.name) + '</b>: ' + t.total + ' (' + t.games + ' game' + (t.games === 1 ? '' : 's') + ')'); });
  lines.push('', 'Close it with /endsession when you\'re done.');
  send_(chatId, lines.join('\n'));
}

function handleEndSession_(chatId) {
  var active = getActiveSession_();
  if (!active) { send_(chatId, 'No session is open right now.'); return; }
  ss_().getSheetByName('Sessions').getRange(active.row, 6).setValue('CLOSED');
  SpreadsheetApp.flush();
  var tallies = sessionTallies_(active.id).sort(function(a,b){ return b.total - a.total; });
  var lines = ['🏁 <b>Session ' + active.id + ' closed</b> (' + esc_(active.date) + ')', ''];
  if (!tallies.length) { lines.push('No scores were logged.'); send_(chatId, lines.join('\n')); return; }
  lines.push('<b>Final standings</b>');
  tallies.forEach(function(t,i){ lines.push((i+1) + '. <b>' + esc_(t.name) + '</b> — ' + t.total + ' (' + t.games + ' game' + (t.games === 1 ? '' : 's') + ')'); });
  lines = lines.concat(resultLines_(tallies));
  send_(chatId, lines.join('\n'));
}

function handleResults_(chatId) {
  var id = latestSessionId_();
  if (!id) { send_(chatId, 'No sessions yet. Start one with /newsession.'); return; }
  var info = getSessionInfo_(id);
  var tallies = sessionTallies_(id).sort(function(a,b){ return b.total - a.total; });
  var lines = ['<b>🎳 Session ' + info.id + '</b> (' + esc_(info.date) + ')', ''];
  if (!tallies.length) { lines.push('No scores were logged.'); send_(chatId, lines.join('\n')); return; }
  lines.push('<b>Standings</b>');
  tallies.forEach(function(t,i){ lines.push((i+1) + '. <b>' + esc_(t.name) + '</b> — ' + t.total + ' (' + t.games + ')'); });
  lines = lines.concat(resultLines_(tallies));
  send_(chatId, lines.join('\n'));
}

/* ================= LEADERBOARD (ALL TIME) ================= */
function handleLeaderboard_(chatId) {
  var sh = ss_().getSheetByName('Scores');
  var last = sh.getLastRow();
  if (last < 2) { send_(chatId, 'No scores logged yet. Start with /newsession then /score.'); return; }
  var vals = sh.getRange(2, 2, last - 1, 7).getValues(); // B..H
  var players = {}, hi = null, lo = null;
  vals.forEach(function(r) {
    if (String(r[6]).toUpperCase() !== 'ACTIVE') return;
    var nm = String(r[2]); if (!nm) return;
    var sc = Number(r[5]); if (isNaN(sc)) return;
    if (!players[nm]) players[nm] = { name: nm, total: 0, games: 0, userId: '' };
    players[nm].total += sc; players[nm].games++;
    if (!players[nm].userId && r[3]) players[nm].userId = r[3];
    if (hi === null || sc > hi.score) hi = { score: sc, name: nm, session: r[0] };
    if (lo === null || sc < lo.score) lo = { score: sc, name: nm, session: r[0] };
  });
  var arr = Object.keys(players).map(function(k){ var p = players[k]; p.avg = p.total / p.games; return p; });
  if (!arr.length) { send_(chatId, 'No scores logged yet. Start with /newsession then /score.'); return; }
  arr.sort(function(a, b){ return b.avg - a.avg; });

  var lines = ['<b>🏆 ' + esc_(leagueName_()) + ' — Leaderboard (All Time)</b>', ''];
  lines.push('🥇 <b>Top score:</b> ' + hi.score + ' — ' + esc_(hi.name) + ' (Session ' + hi.session + ')');
  lines.push('💀 <b>Lowest score:</b> ' + lo.score + ' — ' + esc_(lo.name) + ' (Session ' + lo.session + ')');
  lines.push('', '<b>Averages (per game)</b>');
  arr.forEach(function(p, i) {
    lines.push((i + 1) + '. <b>' + esc_(p.name) + '</b> — ' + p.avg.toFixed(1) + ' avg over ' + p.games + ' game' + (p.games === 1 ? '' : 's'));
  });
  send_(chatId, lines.join('\n'));
}

/* ================= SPEND ($2 shoes/session + $4/game) ================= */
var SHOE_COST = 2;   // per session a player bowled in
var GAME_COST = 4;   // per game played

function handleSpend_(chatId) {
  var sh = ss_().getSheetByName('Scores');
  var last = sh.getLastRow();
  if (last < 2) { send_(chatId, 'No scores logged yet, so nobody\'s spent anything. Start with /newsession then /score.'); return; }
  var vals = sh.getRange(2, 2, last - 1, 7).getValues(); // B..H: SessionID,Date,Player,UserID,Game,Score,Status
  var players = {};
  vals.forEach(function(r) {
    if (String(r[6]).toUpperCase() !== 'ACTIVE') return;
    var nm = String(r[2]); if (!nm) return;
    if (!players[nm]) players[nm] = { name: nm, games: 0, sessions: {} };
    players[nm].games++;
    players[nm].sessions[String(r[0])] = true;   // unique sessions this player bowled in
  });
  var arr = Object.keys(players).map(function(k) {
    var p = players[k];
    p.sessionCount = Object.keys(p.sessions).length;
    p.spend = p.sessionCount * SHOE_COST + p.games * GAME_COST;
    return p;
  });
  if (!arr.length) { send_(chatId, 'No scores logged yet. Start with /newsession then /score.'); return; }
  arr.sort(function(a, b){ return b.spend - a.spend; });

  var lines = ['<b>💸 Bowling Spend (All Time)</b>', '<i>$' + SHOE_COST + ' shoes per session + $' + GAME_COST + ' per game</i>', ''];
  arr.forEach(function(p, i) {
    lines.push((i + 1) + '. <b>' + esc_(p.name) + '</b> — $' + p.spend +
      '  <i>(' + p.sessionCount + ' session' + (p.sessionCount === 1 ? '' : 's') + ', ' + p.games + ' game' + (p.games === 1 ? '' : 's') + ')</i>');
  });

  var maxSpend = arr[0].spend;
  var highest = arr.filter(function(p){ return p.spend === maxSpend; }).map(function(p){ return esc_(p.name); });
  lines.push('');
  lines.push('🤑 <b>Highest spender:</b> ' + highest.join(', ') + ' ($' + maxSpend + ') — I think you need to buy bowling shoe 👟');
  if (arr.length > 1) {
    var minSpend = arr[arr.length - 1].spend;
    if (minSpend !== maxSpend) {
      var lowest = arr.filter(function(p){ return p.spend === minSpend; }).map(function(p){ return esc_(p.name); });
      lines.push('🪙 <b>Lowest spender:</b> ' + lowest.join(', ') + ' ($' + minSpend + ')');
    }
  }
  send_(chatId, lines.join('\n'));
}

/* ================= SCORING ================= */
function parseScoreBatches_(argText) {
  var toks = String(argText).trim().split(/\s+/).filter(Boolean);
  if (!toks.length) return { batches: [], bad: null };
  var isNum = function(t){ return /^\d+$/.test(t); };
  var bad = null;
  var pushScore = function(arr, t){ var n = Number(t); if (n < 0 || n > 300) { bad = t; return; } arr.push(n); };

  if (isNum(toks[0])) {
    var scores = [], atTok = null, words = [];
    toks.forEach(function(t){
      if (isNum(t)) pushScore(scores, t);
      else if (t.charAt(0) === '@') { if (!atTok) atTok = t.slice(1); }
      else words.push(t);
    });
    return { batches: [{ target: atTok || words.join(' '), scores: scores }], bad: bad };
  }

  var batches = [], curName = [], curScores = [];
  var flush = function(){ if (curName.length) batches.push({ target: curName.join(' ').replace(/^@/, ''), scores: curScores }); curName = []; curScores = []; };
  toks.forEach(function(t){
    if (isNum(t)) pushScore(curScores, t);
    else { if (curScores.length) flush(); curName.push(t); }
  });
  flush();
  return { batches: batches, bad: bad };
}

function resolvePlayer_(target, from) {
  var players = getPlayers_();
  if (!target) {
    var meName = null, meId = from && from.id;
    if (meId) players.forEach(function(p){ if (String(p.userId) === String(meId)) meName = p.name; });
    if (!meName) meName = from ? [from.first_name, from.last_name].filter(Boolean).join(' ') : 'Unknown';
    return { name: meName, userId: meId || '' };
  }
  var t = String(target).replace(/^@/, '').toLowerCase();
  var hit = null;
  players.forEach(function(p) {
    var uname = String(p.username || '').replace(/^@/, '').toLowerCase();
    var nm = String(p.name || '').toLowerCase();
    if (uname && uname === t) hit = p;
    else if (!hit && nm === t) hit = p;
    else if (!hit && nm && nm.indexOf(t) === 0) hit = p;
  });
  if (hit) return { name: hit.name, userId: hit.userId };
  return { name: String(target).replace(/^@/, ''), userId: '' };
}

function handleScore_(chatId, argText, from) {
  var active = getActiveSession_();
  if (!active) { send_(chatId, noSessionText_()); return; }
  var parsed = parseScoreBatches_(argText);
  if (parsed.bad !== null) { send_(chatId, '⚠️ "' + esc_(parsed.bad) + '" isn\'t a valid score. Scores must be 0–300.'); return; }
  var batches = parsed.batches.filter(function(b){ return b.scores.length; });
  if (!batches.length) { send_(chatId, scoreUsageText_()); return; }

  var sh = ss_().getSheetByName('Scores');
  var blocks = [];
  batches.forEach(function(b) {
    var player = resolvePlayer_(b.target, from);
    var startGames = playerSessionGames_(active.id, player.name).games;
    var lines = [];
    b.scores.forEach(function(sc, idx) {
      var g = startGames + idx + 1;
      sh.appendRow([ new Date(), active.id, active.date, player.name, player.userId, g, sc, 'ACTIVE' ]);
      lines.push('  Game ' + g + ': ' + sc);
    });
    SpreadsheetApp.flush();
    var sub = playerSessionGames_(active.id, player.name);
    blocks.push({ name: player.name, lines: lines, sub: sub });
  });

  var msg = ['✅ <b>Logged</b> — Session ' + active.id + ' (' + esc_(active.date) + ')', ''];
  blocks.forEach(function(bl) {
    msg.push('<b>' + esc_(bl.name) + '</b>:');
    bl.lines.forEach(function(l){ msg.push(l); });
    msg.push('  Session total: ' + bl.sub.total + ' (' + bl.sub.games + ' game' + (bl.sub.games === 1 ? '' : 's') + ')');
  });
  send_(chatId, msg.join('\n'));
}

/* ================= ALLEY INFO ================= */
function cfg_(key) {
  var cache = CacheService.getScriptCache();
  var raw = cache.get('cfg'), map;
  if (raw) { map = JSON.parse(raw); }
  else {
    map = {};
    var sh = ss_().getSheetByName('Config');
    if (sh) { var vals = sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), 2).getValues(); vals.forEach(function(r){ if (r[0] !== '') map[String(r[0])] = String(r[1]); }); }
    cache.put('cfg', JSON.stringify(map), 21600);
  }
  return map[key];
}
function alleyRows_() {
  var sh = ss_().getSheetByName('Alleys');
  if (!sh) return [];
  var last = sh.getLastRow();
  if (last < 2) return [];
  var vals = sh.getRange(2, 1, last - 1, 16).getValues();
  var out = [];
  vals.forEach(function(r) {
    if (!r[0]) return;
    var hours = [];
    for (var d = 0; d < 7; d++) hours.push({ open: cellTime_(r[2 + d * 2]), close: cellTime_(r[3 + d * 2]) });
    out.push({ name: String(r[0]), contact: String(r[1] || ''), hours: hours });
  });
  return out;
}
function cellTime_(v) {
  if (v === '' || v == null) return '';
  if (Object.prototype.toString.call(v) === '[object Date]') return Utilities.formatDate(v, tz_(), 'HH:mm');
  var s = String(v).trim().replace('.', ':');
  if (s.indexOf(':') === -1) {
    if (/^\d{3,4}$/.test(s)) { if (s.length === 3) s = '0' + s; return s.slice(0, 2) + ':' + s.slice(2); }
    return s;
  }
  var p = s.split(':');
  return ('0' + p[0]).slice(-2) + ':' + ('0' + (p[1] || '0')).slice(-2);
}
function hhmmToMin_(s) { var p = String(s).split(':'); return Number(p[0]) * 60 + Number(p[1] || 0); }
function isOpenNow_(om, cm, now) { return cm > om ? (now >= om && now < cm) : (now >= om || now < cm); }
function dayName_(d) { return ['Monday','Tuesday','Wednesday','Thursday','Friday','Saturday','Sunday'][d]; }
function parseDay_(text) {
  var t = text.toLowerCase();
  var map = [['tomorrow',-2],['today',-1],['monday',0],['mon',0],['tuesday',1],['tues',1],['tue',1],
    ['wednesday',2],['wed',2],['thursday',3],['thurs',3],['thur',3],['thu',3],
    ['friday',4],['fri',4],['saturday',5],['sat',5],['sunday',6],['sun',6]];
  for (var i = 0; i < map.length; i++) {
    if (t.indexOf(map[i][0]) !== -1) {
      var code = map[i][1];
      if (code === -1) return { isNow: true };
      if (code === -2) { var d = Number(Utilities.formatDate(new Date(), tz_(), 'u')) % 7; return { d: d, label: dayName_(d) }; }
      return { d: code, label: dayName_(code) };
    }
  }
  return null;
}
function handleBowl_(chatId, text) {
  var rows = alleyRows_();
  if (!rows.length) { send_(chatId, 'No alleys saved yet — add rows in the <b>Alleys</b> tab.'); return; }
  var day = parseDay_(text);
  if (day && !day.isNow) {
    var lines = ['<b>🎳 ' + esc_(day.label) + ' hours</b>', ''];
    rows.forEach(function(a) {
      var o = a.hours[day.d].open, c = a.hours[day.d].close;
      lines.push('<b>' + esc_(a.name) + '</b> — ' + ((o && c) ? (o + '–' + c) : 'Closed') + (a.contact ? (' • 📞 ' + esc_(a.contact)) : ''));
    });
    send_(chatId, lines.join('\n'));
    return;
  }
  var nowMin = hhmmToMin_(Utilities.formatDate(new Date(), tz_(), 'HH:mm'));
  var dow = Number(Utilities.formatDate(new Date(), tz_(), 'u')) - 1;
  var open = [];
  rows.forEach(function(a) {
    var o = a.hours[dow].open, c = a.hours[dow].close;
    if (o && c && isOpenNow_(hhmmToMin_(o), hhmmToMin_(c), nowMin)) open.push({ name: a.name, close: c, contact: a.contact });
  });
  if (!open.length) { send_(chatId, '😴 No alleys open right now. Try "/bowl saturday" for a specific day.'); return; }
  var out = ['<b>🎳 Open right now</b>', ''];
  open.forEach(function(a) { out.push('<b>' + esc_(a.name) + '</b> — open until ' + esc_(a.close) + (a.contact ? (' • 📞 ' + esc_(a.contact)) : '')); });
  send_(chatId, out.join('\n'));
}

/* ================= MAINTENANCE ================= */
function setCommands() {
  var cmds = [
    { command: 'bowl',        description: 'Alleys open now — or "/bowl saturday" for a day' },
    { command: 'newsession',  description: 'Start a session (add YYYY-MM-DD to backdate)' },
    { command: 'score',       description: 'Log games: /score 150 (or @john 150 @mary 170)' },
    { command: 'session',     description: 'Show the open session\'s scores' },
    { command: 'endsession',  description: 'Close the session & crown winner/loser' },
    { command: 'results',     description: 'Winner/loser of the latest session' },
    { command: 'leaderboard', description: 'All-time averages, top & lowest scores' },
    { command: 'spend',       description: 'How much each player has spent bowling' },
    { command: 'schedule',    description: 'Plan an outing — /schedule YYYY-MM-DD 7pm Alley' },
    { command: 'in',          description: 'Coming — or /in @name to add others' },
    { command: 'out',         description: 'Withdraw — or /out @name to remove others' },
    { command: 'who',         description: 'See who\'s coming to the next outing' },
    { command: 'cancelnext',  description: 'Cancel the next scheduled outing' },
    { command: 'horny',       description: 'click if you\'re horny (at ur own risk btw)' },
    { command: 'someoneishorny', description: 'call out a friend — /someoneishorny @name' },
    { command: 'help',        description: 'How to use the bot' },
    { command: 'ping',        description: 'Check the bot is awake' }
  ];
  var resp = UrlFetchApp.fetch(api_('setMyCommands'), {
    method: 'post', contentType: 'application/json',
    payload: JSON.stringify({ commands: cmds }), muteHttpExceptions: true
  });
  Logger.log(resp.getContentText());
}
function selfTest() {
  var out = ['=== SELF TEST ==='];
  var p = props_();
  ['BOT_TOKEN','SHEET_ID'].forEach(function(k){ out.push(k + ': ' + (p.getProperty(k) ? 'set' : '*** MISSING ***')); });
  try {
    var ss = ss_();
    out.push('Sheet: OK (' + ss.getName() + ')');
    Object.keys(TABS).forEach(function(name){ out.push('  tab ' + name + ': ' + (ss.getSheetByName(name) ? 'OK' : '*** MISSING ***')); });
    var active = getActiveSession_();
    out.push('  Active session: ' + (active ? (active.id + ' (' + active.date + ')') : 'none'));
  } catch (e) { out.push('Sheet: *** FAILED *** ' + e); }
  try {
    var me = JSON.parse(UrlFetchApp.fetch(api_('getMe'), { muteHttpExceptions: true }).getContentText());
    out.push('getMe: ' + (me.ok ? ('OK @' + me.result.username) : ('*** FAILED *** ' + me.description)));
  } catch (e) { out.push('getMe: *** FAILED *** ' + e); }
  Logger.log(out.join('\n'));
}
function resetBot() {
  var p = props_();
  UrlFetchApp.fetch(api_('deleteWebhook') + '?drop_pending_updates=true', { muteHttpExceptions: true });
  p.deleteProperty('OFFSET'); p.deleteProperty('HWM');
  Logger.log('Webhook off, counters cleared. Polling mode.');
}
function installTriggers() {
  UrlFetchApp.fetch(api_('deleteWebhook'), { muteHttpExceptions: true });
  ScriptApp.getProjectTriggers().forEach(function(t){ if (t.getHandlerFunction() === 'sweep') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('sweep').timeBased().everyMinutes(1).create();
  Logger.log('Sweep trigger installed (every 1 minute).');
}
function checkBot() { Logger.log(UrlFetchApp.fetch(api_('getMe'), { muteHttpExceptions: true }).getContentText()); }
function webhookInfo() { Logger.log(UrlFetchApp.fetch(api_('getWebhookInfo'), { muteHttpExceptions: true }).getContentText()); }

// Preview the next outing's 9am reminder in the group right now (does NOT mark it as sent).
function testReminder() {
  var gid = props_().getProperty('GROUP_CHAT_ID');
  if (!gid) { Logger.log('No GROUP_CHAT_ID yet — send a message in the group first.'); return; }
  var s = getUpcomingSchedule_();
  if (!s) { Logger.log('No upcoming outing to preview. Use /schedule first.'); return; }
  send_(gid, reminderText_(s.date, s.time, s.alley, buildAttendeeTags_(s.attendees)));
  Logger.log('Test reminder sent to the group.');
}

/* ================================================================
 *  WEB APP JSON API  — for the Phuc Long web app (GitHub Pages)
 *  GET  ?action=all   -> everything the app reads (no passcode)
 *  POST {action, token, ...} -> writes; require WEBAPP_PASSCODE if set
 *  Front-end sends POST as a plain-string body (no custom headers)
 *  so the browser treats it as a simple request (no CORS preflight).
 *  The Telegram bot above is untouched and keeps working.
 * ================================================================ */

function jsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  var action = (e && e.parameter && e.parameter.action) || 'all';
  try {
    if (action === 'all')  return jsonOut_({ ok: true, data: apiAll_() });
    if (action === 'ping') return jsonOut_({ ok: true, pong: true });
    return jsonOut_({ ok: false, error: 'Unknown action: ' + action });
  } catch (err) {
    return jsonOut_({ ok: false, error: String((err && err.message) || err) });
  }
}

function doPost(e) {
  var body = {};
  try { body = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (x) {}
  try {
    var need = props_().getProperty('WEBAPP_PASSCODE') || '';
    if (need && String(body.token || '') !== need) {
      return jsonOut_({ ok: false, error: 'Wrong passcode' });
    }
    var a = body.action;
    if (a === 'newsession') return jsonOut_(apiNewSession_(body));
    if (a === 'score')      return jsonOut_(apiScore_(body));
    if (a === 'endsession') return jsonOut_(apiEndSession_());
    if (a === 'void')       return jsonOut_(apiVoidLast_(body));
    if (a === 'voidscore')  return jsonOut_(apiVoidScore_(body));
    return jsonOut_({ ok: false, error: 'Unknown action: ' + String(a) });
  } catch (err) {
    return jsonOut_({ ok: false, error: String((err && err.message) || err) });
  }
}

/* -------- READ: the full bundle the app needs in one call -------- */
function apiAll_() {
  var sh = ss_().getSheetByName('Scores');
  var last = sh.getLastRow();
  var rows = (last >= 2) ? sh.getRange(2, 1, last - 1, 8).getValues() : []; // A..H

  var byPlayer = {}, bySession = {}, hi = null, lo = null;
  rows.forEach(function(r) {
    if (String(r[7]).toUpperCase() !== 'ACTIVE') return;         // skip VOIDED
    var sid = String(r[1]), nm = String(r[3]); if (!nm) return;
    var sc = Number(r[6]); if (isNaN(sc)) return;
    var uid = r[4] ? String(r[4]) : '';
    if (!byPlayer[nm]) byPlayer[nm] = { name: nm, userId: uid, total: 0, games: 0, high: null, low: null, sessions: {} };
    var p = byPlayer[nm];
    p.total += sc; p.games++; p.sessions[sid] = true;
    if (!p.userId && uid) p.userId = uid;
    if (p.high === null || sc > p.high) p.high = sc;
    if (p.low === null || sc < p.low) p.low = sc;
    if (!bySession[sid]) bySession[sid] = {};
    if (!bySession[sid][nm]) bySession[sid][nm] = { name: nm, userId: uid, total: 0, games: 0 };
    bySession[sid][nm].total += sc; bySession[sid][nm].games++;
    if (hi === null || sc > hi.score) hi = { score: sc, name: nm, session: sid };
    if (lo === null || sc < lo.score) lo = { score: sc, name: nm, session: sid };
  });

  var leaderboard = Object.keys(byPlayer).map(function(k) {
    var p = byPlayer[k];
    return { name: p.name, userId: p.userId, total: p.total, games: p.games,
             avg: p.games ? +(p.total / p.games).toFixed(1) : 0,
             high: p.high, low: p.low, sessions: Object.keys(p.sessions).length };
  }).sort(function(a, b) { return b.avg - a.avg; });

  var spend = leaderboard.map(function(p) {
    return { name: p.name, sessions: p.sessions, games: p.games,
             spend: p.sessions * SHOE_COST + p.games * GAME_COST };
  }).sort(function(a, b) { return b.spend - a.spend; });

  var ssh = ss_().getSheetByName('Sessions');
  var slast = ssh.getLastRow();
  var smeta = (slast >= 2) ? ssh.getRange(2, 1, slast - 1, 6).getValues() : [];
  var sessions = smeta.map(function(r) {
    var sid = String(r[0]);
    var tallyMap = bySession[sid] || {};
    var standings = Object.keys(tallyMap).map(function(k) { return tallyMap[k]; })
      .sort(function(a, b) { return b.total - a.total; });
    var winner = null, loser = null;
    if (standings.length) {
      var max = standings[0].total, min = standings[standings.length - 1].total;
      if (max !== min) {
        winner = standings.filter(function(x) { return x.total === max; }).map(function(x) { return x.name; });
        loser  = standings.filter(function(x) { return x.total === min; }).map(function(x) { return x.name; });
      }
    }
    return { id: r[0], date: dateStr_(r[1]), status: String(r[5] || ''),
             standings: standings, winner: winner, loser: loser };
  }).reverse(); // latest first

  var recent = [];
  for (var ri = rows.length - 1; ri >= 0 && recent.length < 20; ri--) {
    var rr = rows[ri];
    if (String(rr[7]).toUpperCase() !== 'ACTIVE') continue;
    recent.push({ session: rr[1], date: dateStr_(rr[2]), player: String(rr[3]), game: rr[5], score: rr[6] });
  }

  var active = getActiveSession_();
  return {
    meta: { league: leagueName_(), shoeCost: SHOE_COST, gameCost: GAME_COST, updated: new Date().toISOString() },
    players: getPlayers_().map(function(p) { return { name: p.name, username: p.username, userId: String(p.userId || '') }; }),
    leaderboard: leaderboard,
    topScore: hi, lowScore: lo,
    spend: spend,
    sessions: sessions,
    recent: recent,
    activeSession: active ? { id: active.id, date: active.date } : null
  };
}

/* -------- WRITES -------- */
function apiNewSession_(body) {
  var date = (body.date && String(body.date).trim()) || todayStr_();
  if (!validDateStr_(date)) return { ok: false, error: 'Bad date — use YYYY-MM-DD' };
  var sh = ss_().getSheetByName('Sessions');
  var last = sh.getLastRow();
  if (last >= 2) {
    var st = sh.getRange(2, 6, last - 1, 1).getValues();
    for (var i = 0; i < st.length; i++) if (String(st[i][0]).toUpperCase() === 'OPEN') sh.getRange(i + 2, 6).setValue('CLOSED');
  }
  var id = nextSessionId_();
  sh.appendRow([id, date, '', '', '', 'OPEN', '']);
  SpreadsheetApp.flush();
  return { ok: true, session: { id: id, date: date }, data: apiAll_() };
}

function apiScore_(body) {
  var active = getActiveSession_();
  if (!active) return { ok: false, error: 'No active session — start one first.' };
  var entries = body.entries;
  if (!entries && body.player) entries = [{ player: body.player, scores: body.scores || [] }];
  if (!entries || !entries.length) return { ok: false, error: 'No scores provided' };
  var sh = ss_().getSheetByName('Scores');
  var logged = [];
  entries.forEach(function(en) {
    var scores = (en.scores || []).map(Number).filter(function(n) { return !isNaN(n) && n >= 0 && n <= 300; });
    if (!scores.length) return;
    var player = resolvePlayer_(String(en.player || ''), null);
    var startGames = playerSessionGames_(active.id, player.name).games;
    scores.forEach(function(sc, idx) {
      sh.appendRow([ new Date(), active.id, active.date, player.name, player.userId, startGames + idx + 1, sc, 'ACTIVE' ]);
    });
    logged.push({ player: player.name, scores: scores });
  });
  SpreadsheetApp.flush();
  return { ok: true, session: { id: active.id, date: active.date }, logged: logged, data: apiAll_() };
}

function apiEndSession_() {
  var active = getActiveSession_();
  if (!active) return { ok: false, error: 'No active session' };
  ss_().getSheetByName('Sessions').getRange(active.row, 6).setValue('CLOSED');
  SpreadsheetApp.flush();
  return { ok: true, closed: active.id, data: apiAll_() };
}

function apiVoidLast_(body) {
  var sh = ss_().getSheetByName('Scores');
  var last = sh.getLastRow();
  if (last < 2) return { ok: false, error: 'Nothing to undo' };
  var vals = sh.getRange(2, 1, last - 1, 8).getValues();
  var wantPlayer = body.player ? String(body.player).toLowerCase() : null;
  for (var i = vals.length - 1; i >= 0; i--) {
    if (String(vals[i][7]).toUpperCase() !== 'ACTIVE') continue;
    if (wantPlayer && String(vals[i][3]).toLowerCase() !== wantPlayer) continue;
    sh.getRange(i + 2, 8).setValue('VOIDED');
    SpreadsheetApp.flush();
    return { ok: true, voided: { player: vals[i][3], game: vals[i][5], score: vals[i][6], session: vals[i][1] }, data: apiAll_() };
  }
  return { ok: false, error: 'Nothing to undo' };
}

// Undo ONE specific score, identified by session + player + game.
function apiVoidScore_(body) {
  var sh = ss_().getSheetByName('Scores');
  var last = sh.getLastRow();
  if (last < 2) return { ok: false, error: 'Nothing to undo' };
  var sess = String(body.session), player = String(body.player || '').toLowerCase(), game = String(body.game);
  var vals = sh.getRange(2, 1, last - 1, 8).getValues();
  for (var i = vals.length - 1; i >= 0; i--) {
    if (String(vals[i][7]).toUpperCase() !== 'ACTIVE') continue;
    if (String(vals[i][1]) !== sess) continue;
    if (String(vals[i][3]).toLowerCase() !== player) continue;
    if (String(vals[i][5]) !== game) continue;
    sh.getRange(i + 2, 8).setValue('VOIDED');
    SpreadsheetApp.flush();
    return { ok: true, voided: { player: vals[i][3], game: vals[i][5], score: vals[i][6], session: vals[i][1] }, data: apiAll_() };
  }
  return { ok: false, error: 'That score was already removed.' };
}
