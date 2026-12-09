/**
 * MCQ Review - অর্ডার সংরক্ষণ (Google Apps Script)
 * ওয়েবসাইটের অর্ডার ফর্ম থেকে আসা তথ্য এই Google Sheet-এ জমা হবে।
 *
 * ব্যবহারের নিয়ম: README-র ধাপগুলো (চ্যাটের উত্তরে দেওয়া) অনুসরণ করুন।
 */

// ====== আপনার সেটিংস (শুধু এই অংশ বদলাবেন) ======
var UNIT_PRICE   = 395;   // বইয়ের বর্তমান মূল্য (ওয়েবসাইটের CONFIG.price-এর সাথে মিল রাখুন)
var DELIVERY     = 0;     // ডেলিভারি চার্জ (ফ্রী হলে 0)
var MAX_QTY      = 50;
var SHEET_NAME   = 'Orders';
var NOTIFY_EMAIL = '';    // নতুন অর্ডারে ইমেইল পেতে ইমেইল ঠিকানা লিখুন (ফাঁকা রাখলে ইমেইল যাবে না)
// =================================================

var HEADERS = [
  'সময়', 'অর্ডার আইডি', 'নাম', 'মোবাইল', 'বিভাগ', 'জেলা', 'উপজেলা/থানা', 'ঠিকানা',
  'পরিমাণ', 'একক মূল্য', 'ডেলিভারি', 'সর্বমোট', 'পেমেন্ট মাধ্যম', 'টাকা পাঠানোর নম্বর',
  'TrxID', 'বিশেষ নির্দেশনা', 'স্ট্যাটাস', 'নোট'
];

function doGet(e) {
  if (e && e.parameter && e.parameter.action === 'reviews') {
    try {
      var cache = CacheService.getScriptCache();
      var hit = cache.get('reviews_v1');
      if (hit) return ContentService.createTextOutput(hit).setMimeType(ContentService.MimeType.JSON);
      var out = JSON.stringify(reviewsSummary_());
      cache.put('reviews_v1', out, 120);
      return ContentService.createTextOutput(out).setMimeType(ContentService.MimeType.JSON);
    } catch (err) {
      return json_({ ok: false, error: 'server' });
    }
  }
  return ContentService.createTextOutput('MCQ Review order endpoint is running.');
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
  } catch (err) {
    return json_({ ok: false, error: 'busy' });
  }

  try {
    var raw = e && e.postData && e.postData.contents ? e.postData.contents : '';
    if (!raw || raw.length > 20000) return json_({ ok: false, error: 'bad_request' });

    var d = JSON.parse(raw);

    // ---- রিভিউ জমা ----
    if (d && d.type === 'review') return handleReview_(d);

    // ---- যাচাই (সার্ভারেও, যেন কেউ ফর্ম এড়িয়ে ভুয়া তথ্য পাঠাতে না পারে) ----
    var name     = clean_(d.name, 100);
    var phone    = normPhone_(d.phone);
    var payFrom  = normPhone_(d.payFrom);
    var division = clean_(d.division, 50);
    var district = clean_(d.district, 50);
    var upazila  = clean_(d.upazila, 100);
    var address  = clean_(d.address, 400);
    var note     = clean_(d.note, 400);
    var qty      = parseInt(d.qty, 10);
    var method   = clean_(d.payMethod, 30);
    var trx      = String(d.trx || '').toUpperCase().replace(/\s+/g, '');
    var orderId  = clean_(d.orderId, 40);

    if (name.length < 3 || !phone || !division || !district || upazila.length < 2 ||
        address.length < 10 || !(qty >= 1 && qty <= MAX_QTY) ||
        !method || !payFrom || !/^[A-Z0-9]{6,20}$/.test(trx) || !orderId) {
      return json_({ ok: false, error: 'invalid' });
    }

    var sh = sheet_();

    // ---- একই অর্ডার আইডি আগে এসেছে কি না (ডুপ্লিকেট সাবমিট আটকানো) ----
    var last = sh.getLastRow();
    var ids = last > 1 ? sh.getRange(2, 2, last - 1, 1).getValues() : [];
    for (var i = 0; i < ids.length; i++) {
      if (String(ids[i][0]) === orderId) return json_({ ok: true, orderId: orderId, duplicate: true });
    }

    // ---- TrxID আগে ব্যবহার হয়েছে কি না ----
    var status = 'নতুন (পেমেন্ট যাচাই বাকি)';
    var notes = '';
    if (last > 1) {
      var trxs = sh.getRange(2, 15, last - 1, 1).getValues();
      for (var j = 0; j < trxs.length; j++) {
        if (String(trxs[j][0]).toUpperCase() === trx) {
          status = 'সন্দেহজনক';
          notes = 'এই TrxID আগেও ব্যবহৃত হয়েছে';
          break;
        }
      }
    }

    // মোট টাকা সার্ভারেই হিসাব হয় (ব্রাউজারের পাঠানো সংখ্যা বিশ্বাস করা হয় না)
    var total = qty * UNIT_PRICE + DELIVERY;
    if (Number(d.total) !== total) {
      notes += (notes ? '; ' : '') + 'ফর্মের মোট (' + d.total + ') সার্ভারের হিসাবের (' + total + ') সাথে মেলেনি';
    }

    sh.appendRow([
      new Date(), orderId, safe_(name), "'" + phone, safe_(division), safe_(district), safe_(upazila),
      safe_(address), qty, UNIT_PRICE, DELIVERY, total, safe_(method), "'" + payFrom,
      trx, safe_(note), status, notes
    ]);

    if (NOTIFY_EMAIL) {
      try {
        MailApp.sendEmail(
          NOTIFY_EMAIL,
          'নতুন অর্ডার: ' + orderId,
          'নাম: ' + name + '\nমোবাইল: ' + phone + '\nঠিকানা: ' + address + ', ' + upazila + ', ' + district +
          '\nপরিমাণ: ' + qty + '\nসর্বমোট: ' + total + ' টাকা\nপেমেন্ট: ' + method + ' (' + payFrom + ')\nTrxID: ' + trx +
          '\nস্ট্যাটাস: ' + status
        );
      } catch (mailErr) { /* ইমেইল না গেলেও অর্ডার সংরক্ষিত থাকবে */ }
    }

    return json_({ ok: true, orderId: orderId });
  } catch (err) {
    return json_({ ok: false, error: 'server' });
  } finally {
    lock.releaseLock();
  }
}

// ---------- রেটিং ও রিভিউ ----------
var REVIEW_SHEET = 'Reviews';
var REVIEW_HEADERS = ['সময়', 'রিভিউ আইডি', 'নাম', 'রেটিং', 'মন্তব্য', 'স্ট্যাটাস'];
var APPROVED = 'প্রকাশিত';     // এই স্ট্যাটাসের রিভিউ ওয়েবসাইটে দেখায়
var HIDDEN   = 'লুকানো';       // কোনো রিভিউ সরাতে চাইলে স্ট্যাটাস ঘরে এই শব্দ লিখুন
var PENDING  = 'যাচাই বাকি';   // সন্দেহজনক (লিংকসহ) রিভিউ এখানে থাকে, চাইলে "প্রকাশিত" লিখে দেখাতে পারেন
var MAX_REVIEWS_PER_HOUR = 20; // স্প্যাম ঠেকাতে ঘণ্টায় সর্বোচ্চ রিভিউ

function reviewSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(REVIEW_SHEET);
  if (!sh) sh = ss.insertSheet(REVIEW_SHEET);
  if (sh.getLastRow() === 0) {
    sh.appendRow(REVIEW_HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, REVIEW_HEADERS.length).setFontWeight('bold').setBackground('#fff6dc');
  }
  return sh;
}

function handleReview_(d) {
  var name = clean_(d.name, 60);
  var comment = clean_(d.comment, 500);
  var rating = parseInt(d.rating, 10);
  var id = clean_(d.reviewId, 40);
  if (name.length < 2 || comment.length < 10 || !(rating >= 1 && rating <= 5) || !id) {
    return json_({ ok: false, error: 'invalid' });
  }
  // স্প্যাম ঠেকাতে ঘণ্টায় সীমা
  var cache = CacheService.getScriptCache();
  var n = parseInt(cache.get('rv_count') || '0', 10);
  if (n >= MAX_REVIEWS_PER_HOUR) return json_({ ok: false, error: 'busy' });
  var sh = reviewSheet_();
  var last = sh.getLastRow();
  if (last > 1) {
    var rows = sh.getRange(2, 2, last - 1, 4).getValues(); // আইডি, নাম, রেটিং, মন্তব্য
    for (var i = 0; i < rows.length; i++) {
      if (String(rows[i][0]) === id) return json_({ ok: true, duplicate: true });
      if (String(rows[i][1]) === name && String(rows[i][3]) === comment) return json_({ ok: true, duplicate: true });
    }
  }
  // সরাসরি প্রকাশ হবে; তবে লিংক/ইমেইল থাকলে স্প্যাম ধরে নিয়ে "যাচাই বাকি" রাখা হয়
  var spam = /(https?:|www\.|\.com|\.net|\.xyz|\.info|@)/i.test(name + ' ' + comment);
  var status = spam ? PENDING : APPROVED;
  sh.appendRow([new Date(), id, safe_(name), rating, safe_(comment), status]);
  cache.put('rv_count', String(n + 1), 3600);
  cache.remove('reviews_v1');
  if (NOTIFY_EMAIL) {
    try {
      MailApp.sendEmail(NOTIFY_EMAIL, 'নতুন রিভিউ (' + status + ')',
        'নাম: ' + name + '\nরেটিং: ' + rating + '/5\nমন্তব্য: ' + comment +
        '\n\nসরাতে চাইলে Sheet-এর "Reviews" ট্যাবে স্ট্যাটাস ঘরে "' + HIDDEN + '" লিখুন।');
    } catch (mailErr) {}
  }
  return json_({ ok: true, published: !spam });
}

function reviewsSummary_() {
  var sh = reviewSheet_();
  var last = sh.getLastRow();
  var dist = [0, 0, 0, 0, 0], sum = 0, count = 0, list = [];
  if (last > 1) {
    var rows = sh.getRange(2, 1, last - 1, 6).getValues();
    for (var i = 0; i < rows.length; i++) {
      if (String(rows[i][5]).trim() !== APPROVED) continue;
      var r = parseInt(rows[i][3], 10);
      if (!(r >= 1 && r <= 5)) continue;
      dist[r - 1]++; sum += r; count++;
      list.push({
        name: String(rows[i][2]),
        rating: r,
        comment: String(rows[i][4]),
        date: Utilities.formatDate(new Date(rows[i][0]), 'Asia/Dhaka', 'yyyy-MM-dd')
      });
    }
  }
  list.reverse(); // নতুন আগে
  return { ok: true, count: count, avg: count ? Math.round(sum / count * 10) / 10 : 0, dist: dist, reviews: list.slice(0, 30) };
}

// ---------- সহায়ক ফাংশন ----------
function sheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold').setBackground('#e9f4e6');
  }
  return sh;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function clean_(v, max) {
  return String(v == null ? '' : v).replace(/[\u0000-\u001F\u007F]+/g, ' ').trim().slice(0, max);
}

// = + - @ দিয়ে শুরু হলে Sheet-এ ফর্মুলা চালানো আটকানো
function safe_(v) {
  v = String(v);
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}

function normPhone_(s) {
  s = String(s || '').replace(/[\s\-]/g, '').replace(/^\+?88/, '');
  return /^01[3-9]\d{8}$/.test(s) ? s : '';
}

// ---------- পরীক্ষা: এডিটর থেকে একবার চালিয়ে দেখতে পারেন ----------
function testReview() {
  var res = doPost({ postData: { contents: JSON.stringify({
    type: 'review', reviewId: 'RTEST' + Date.now(), name: 'পরীক্ষা পাঠক', rating: 5,
    comment: 'এটি একটি পরীক্ষামূলক রিভিউ, যাচাই শেষে মুছে দিন।'
  }) } });
  Logger.log(res.getContent());
}

function testOrder() {
  var res = doPost({ postData: { contents: JSON.stringify({
    orderId: 'TEST' + Date.now(), name: 'পরীক্ষা ক্রেতা', phone: '01712345678', division: 'চট্টগ্রাম',
    district: 'চট্টগ্রাম', upazila: 'হাজীগঞ্জ', address: 'পরীক্ষামূলক ঠিকানা, রোড ১, বাড়ি ২',
    qty: 1, total: UNIT_PRICE + DELIVERY, payMethod: 'বিকাশ', payFrom: '01712345678', trx: 'TEST' + String(Date.now()).slice(-6)
  }) } });
  Logger.log(res.getContent());
}
