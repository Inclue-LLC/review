/**
 * 店頭・イベント購入者向け 商品レビュー受付
 * ふにゅ / スタジオハヌル / Lovely MongMong
 *
 * Googleスプレッドシートに紐づく Apps Script です。
 * ・Webアプリ（doGet）でブランド別のレビューページを表示
 * ・レビューは「レビュー」シートへ、画像・動画は Google ドライブへ保存
 * ・掲載OKのレビューを Ali Reviews 取り込み用CSVとして書き出し
 *
 * 初回は スプレッドシートのメニュー「レビュー管理 > 初期設定」を実行してください。
 */

// ───────────────────────── 定数 ─────────────────────────

var SHEET = {
  BRANDS: 'ブランド',
  PRODUCTS: '商品',
  REVIEWS: 'レビュー',
  SETTINGS: '設定'
};

var BRAND_HEADERS = ['ブランドID', 'ブランド名', 'テーマカラー', 'ロゴ画像URL', 'ひとこと説明', 'オンラインショップURL', '公開'];
var PRODUCT_HEADERS = ['ブランドID', '商品ID', '商品名', '商品画像URL', 'Shopifyハンドル', '表示順', '公開'];
var REVIEW_HEADERS = [
  '受付ID', '受付日時', 'ブランドID', 'ブランド名', '商品ID', '商品名', 'Shopifyハンドル',
  '評価', 'コメント', 'ニックネーム', 'メールアドレス', '購入場所',
  '画像・動画', 'メディアファイルID', 'ショップ掲載OK', '対応状況', '対応メモ'
];
// レビューシートの列番号（1始まり）
var RCOL = {};
REVIEW_HEADERS.forEach(function (h, i) { RCOL[h] = i + 1; });

var STATUS = {
  NEW: '未対応',
  CSV: 'CSV出力済み',
  DONE: 'Ali登録済み',
  SKIP: '掲載しない'
};

var DEFAULT_SETTINGS = [
  ['レビューページURL', '', 'デプロイ画面のウェブアプリURL（…/exec）を貼り付け。QRコードやブランド選択のリンクに使います'],
  ['メディア保存フォルダID', '', '初期設定で自動作成されます'],
  ['CSV出力フォルダID', '', '初期設定で自動作成されます'],
  ['通知メールアドレス', '', '新しいレビューが届いたら通知（空欄なら通知しない／カンマ区切りで複数可）'],
  ['1商品あたりの最大ファイル数', '4', ''],
  ['動画の最大サイズ(MB)', '100', ''],
  ['プライバシーポリシーURL', '', 'フォーム下部にリンクを表示（空欄なら非表示）'],
  ['CSV列: 商品ハンドル', 'product_handle', 'Ali Reviewsのテンプレートの列名に合わせて変更してください'],
  ['CSV列: 評価', 'rating', ''],
  ['CSV列: 投稿者名', 'author', ''],
  ['CSV列: 国コード', 'country_code', '空欄にするとその列は出力しません'],
  ['CSV列: 本文', 'content', ''],
  ['CSV列: 画像URL', 'photo_url', '複数枚は下の区切り文字でつなぎます'],
  ['CSV列: 投稿日', 'created_at', ''],
  ['CSV 国コードの値', 'JP', ''],
  ['CSV 画像URLの区切り文字', ',', ''],
  ['CSV 日付の書式', 'yyyy-MM-dd', 'Utilities.formatDate の書式']
];

var MAX_COMMENT = 2000;
var MAX_NAME = 40;
var CHUNK_ALIGN = 256 * 1024; // Drive の再開可能アップロードは 256KB 単位

// ──────────────────────── メニュー ────────────────────────

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('レビュー管理')
    .addItem('初期設定（最初に1回）', 'setup')
    .addSeparator()
    .addItem('レビューページのURL・QRコードを表示', 'showLinks')
    .addItem('Ali Reviews用CSVを作成（掲載OK・未対応分）', 'exportAliCsv')
    .addSeparator()
    .addItem('ドライブの商品画像・ロゴを表示できるようにする', 'shareDriveImages')
    .addItem('通知メールのテスト送信', 'testNotify')
    .addToUi();
}

// ──────────────────────── 初期設定 ────────────────────────

function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  PropertiesService.getScriptProperties().setProperty('SPREADSHEET_ID', ss.getId());

  var brands = ensureSheet_(ss, SHEET.BRANDS, BRAND_HEADERS);
  if (brands.getLastRow() < 2) {
    brands.getRange(2, 1, 3, BRAND_HEADERS.length).setValues([
      ['funyu', 'ふにゅ', '#F08FA8', '', 'ご購入ありがとうございます！\n商品の感想を教えてください。', '', true],
      ['haneul', 'スタジオハヌル', '#C3A07A', '', 'ご購入ありがとうございます！\n商品の感想を教えてください。', '', true],
      ['mongmong', 'Lovely MongMong', '#9D7FCB', '', 'ご購入ありがとうございます！\n商品の感想を教えてください。', '', true]
    ]);
    brands.getRange(2, 7, 3, 1).insertCheckboxes();
  }

  var products = ensureSheet_(ss, SHEET.PRODUCTS, PRODUCT_HEADERS);
  if (products.getLastRow() < 2) {
    products.getRange(2, 1, 3, PRODUCT_HEADERS.length).setValues([
      ['funyu', 'funyu-sample-1', '（サンプル）ふにゅ 商品A', '', 'funyu-sample-a', 1, true],
      ['haneul', 'haneul-sample-1', '（サンプル）ハヌル 商品A', '', 'haneul-sample-a', 1, true],
      ['mongmong', 'mongmong-sample-1', '（サンプル）MongMong 商品A', '', 'mongmong-sample-a', 1, true]
    ]);
    products.getRange(2, 7, 3, 1).insertCheckboxes();
  }

  var reviews = ensureSheet_(ss, SHEET.REVIEWS, REVIEW_HEADERS);
  var statusRule = SpreadsheetApp.newDataValidation()
    .requireValueInList([STATUS.NEW, STATUS.CSV, STATUS.DONE, STATUS.SKIP], true)
    .build();
  reviews.getRange(2, RCOL['対応状況'], reviews.getMaxRows() - 1, 1).setDataValidation(statusRule);
  reviews.setColumnWidth(RCOL['コメント'], 320);
  reviews.setColumnWidth(RCOL['画像・動画'], 260);

  var settings = ensureSheet_(ss, SHEET.SETTINGS, ['項目', '値', 'メモ']);
  var existing = readSettings_(ss);
  DEFAULT_SETTINGS.forEach(function (row) {
    if (!(row[0] in existing)) settings.appendRow(row);
  });
  settings.setColumnWidth(1, 220);
  settings.setColumnWidth(2, 260);
  settings.setColumnWidth(3, 420);

  // ドライブのフォルダ
  var s = readSettings_(ss);
  if (!s['メディア保存フォルダID']) {
    var root = DriveApp.createFolder('商品レビュー_画像動画');
    setSetting_(ss, 'メディア保存フォルダID', root.getId());
  }
  if (!s['CSV出力フォルダID']) {
    var out = DriveApp.createFolder('商品レビュー_AliReviews用CSV');
    setSetting_(ss, 'CSV出力フォルダID', out.getId());
  }

  var sample = ss.getSheetByName('シート1') || ss.getSheetByName('Sheet1');
  if (sample && sample.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(sample);

  SpreadsheetApp.getUi().alert(
    '初期設定が完了しました。\n\n' +
    '1.「ブランド」「商品」シートに情報を入力\n' +
    '2. 拡張機能 > Apps Script > デプロイ > 新しいデプロイ（ウェブアプリ / 全員）\n' +
    '3. メニュー「レビューページのURL・QRコードを表示」でURLを確認'
  );
}

function ensureSheet_(ss, name, headers) {
  var sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers])
      .setFontWeight('bold').setBackground('#f3f3f3');
    sh.setFrozenRows(1);
  }
  return sh;
}

// ──────────────────────── 共通 ────────────────────────

function getSs_() {
  var id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
}

function readSettings_(ss) {
  var sh = ss.getSheetByName(SHEET.SETTINGS);
  var out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r) {
    if (r[0] !== '') out[String(r[0]).trim()] = String(r[1]).trim();
  });
  return out;
}

function setSetting_(ss, key, value) {
  var sh = ss.getSheetByName(SHEET.SETTINGS);
  var vals = sh.getRange(1, 1, sh.getLastRow(), 1).getValues();
  for (var i = 1; i < vals.length; i++) {
    if (String(vals[i][0]).trim() === key) {
      sh.getRange(i + 1, 2).setValue(value);
      return;
    }
  }
  sh.appendRow([key, value, '']);
}

function isOn_(v) {
  return v === true || String(v).toUpperCase() === 'TRUE' || v === 1 || v === '1' || v === '○';
}

function rows_(ss, name) {
  var sh = ss.getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues();
}

function getBrands_(ss) {
  return rows_(ss, SHEET.BRANDS)
    .filter(function (r) { return r[0] !== '' && isOn_(r[6]); })
    .map(function (r) {
      return {
        id: String(r[0]).trim(),
        name: String(r[1]),
        color: /^#[0-9a-fA-F]{6}$/.test(String(r[2]).trim()) ? String(r[2]).trim() : '#6B7280',
        logo: imageUrl_(r[3], 400),
        intro: String(r[4]),
        shopUrl: safeUrl_(r[5])
      };
    });
}

function getProducts_(ss, brandId) {
  return rows_(ss, SHEET.PRODUCTS)
    .filter(function (r) { return String(r[0]).trim() === brandId && r[1] !== '' && isOn_(r[6]); })
    .map(function (r) {
      return {
        id: String(r[1]).trim(),
        name: String(r[2]),
        image: imageUrl_(r[3], 600),
        handle: String(r[4]).trim(),
        order: Number(r[5]) || 9999
      };
    })
    .sort(function (a, b) { return a.order - b.order; });
}

function maxFiles_(settings) {
  var n = parseInt(settings['1商品あたりの最大ファイル数'], 10);
  return isNaN(n) ? 4 : Math.max(0, Math.min(10, n));
}

/**
 * Googleドライブの共有リンクからファイルIDを取り出す。ドライブのリンクでなければ空文字。
 * 対応: /file/d/ID/…, open?id=ID, uc?id=ID, thumbnail?id=ID, lh3.googleusercontent.com/d/ID
 */
function driveFileId_(v) {
  var s = String(v || '').trim();
  if (!/^https:\/\/(drive|docs)\.google\.com\/|^https:\/\/lh3\.googleusercontent\.com\/d\//i.test(s)) return '';
  var m = s.match(/\/(?:file\/d|d)\/([\w-]{10,})/) || s.match(/[?&]id=([\w-]{10,})/);
  return m ? m[1] : '';
}

/** 画像URL。ドライブの共有リンクは、そのまま表示できる画像URLに変換する */
function imageUrl_(v, width) {
  var id = driveFileId_(v);
  if (id) return 'https://lh3.googleusercontent.com/d/' + id + '=w' + (width || 600);
  return safeUrl_(v);
}

function safeUrl_(v) {
  var s = String(v || '').trim();
  return /^https:\/\//i.test(s) ? s : '';
}

/**
 * WebアプリのURL。
 * Google Workspace のアカウントで公開すると「/a/会社ドメイン/」入りのURLになり、
 * ログインしていないお客様は開けないため、ドメインなしの一般向けURLに直す。
 */
function webAppUrl_(settings) {
  var fixed = settings && safeUrl_(settings['レビューページURL']);
  if (fixed) return fixed.replace(/\?.*$/, '');
  var url = '';
  try { url = ScriptApp.getService().getUrl() || ''; } catch (e) { return ''; }
  return url
    .replace(/^https:\/\/script\.google\.com\/a\/macros\/[^\/]+\/s\//, 'https://script.google.com/macros/s/')
    .replace(/^https:\/\/script\.google\.com\/a\/[^\/]+\/macros\/s\//, 'https://script.google.com/macros/s/');
}

// ──────────────────────── Webアプリ ────────────────────────

function doGet(e) {
  var ss = getSs_();
  var settings = readSettings_(ss);
  var brands = getBrands_(ss);
  var brandId = (e && e.parameter && e.parameter.brand) ? String(e.parameter.brand).trim() : '';
  var brand = brands.filter(function (b) { return b.id === brandId; })[0] || null;

  var boot = {
    baseUrl: webAppUrl_(settings),
    brands: brands.map(function (b) { return { id: b.id, name: b.name, color: b.color, logo: b.logo }; }),
    brand: brand,
    products: brand ? getProducts_(ss, brand.id).map(function (p) { return { id: p.id, name: p.name, image: p.image }; }) : [],
    maxFiles: maxFiles_(settings),
    maxVideoMb: Math.max(1, parseInt(settings['動画の最大サイズ(MB)'], 10) || 100),
    privacyUrl: safeUrl_(settings['プライバシーポリシーURL']),
    chunkBytes: CHUNK_ALIGN * 16 // 4MB
  };

  var t = HtmlService.createTemplateFromFile('Index');
  // </script> 対策で < をエスケープ
  t.bootJson = JSON.stringify(boot).replace(/</g, '\\u003c');
  return t.evaluate()
    .setTitle(brand ? brand.name + ' レビュー' : '商品レビュー')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ───────────────────── アップロード（分割） ─────────────────────

/**
 * Drive の再開可能アップロードを開始し、アップロードIDを返す。
 * セッションURLはサーバー側（キャッシュ）にのみ保持する。
 */
function startUpload(info) {
  var ss = getSs_();
  var settings = readSettings_(ss);
  var name = String(info && info.name || 'file').replace(/[\\\/:*?"<>|\u0000-\u001f]/g, '_').slice(0, 80);
  var mime = String(info && info.mimeType || '').toLowerCase();
  var size = Number(info && info.size) || 0;

  var isImage = /^image\//.test(mime);
  var isVideo = /^video\//.test(mime);
  if (!isImage && !isVideo) throw new Error('画像または動画ファイルを選んでください。');
  var maxMb = isVideo ? (parseInt(settings['動画の最大サイズ(MB)'], 10) || 100) : 20;
  if (size <= 0 || size > maxMb * 1024 * 1024) throw new Error('ファイルサイズは ' + maxMb + 'MB までです。');

  var folderId = settings['メディア保存フォルダID'];
  if (!folderId) throw new Error('サーバーの初期設定が完了していません。');

  var res = UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=resumable&supportsAllDrives=true', {
    method: 'post',
    contentType: 'application/json; charset=UTF-8',
    headers: {
      Authorization: 'Bearer ' + ScriptApp.getOAuthToken(),
      'X-Upload-Content-Type': mime,
      'X-Upload-Content-Length': String(size)
    },
    payload: JSON.stringify({
      name: 'pending_' + Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyyMMdd-HHmmss') + '_' + name,
      parents: [folderId],
      appProperties: { reviewPending: '1' }
    }),
    muteHttpExceptions: true
  });
  if (res.getResponseCode() !== 200) {
    console.error('startUpload failed', res.getResponseCode(), res.getContentText());
    throw new Error('アップロードを開始できませんでした。');
  }
  var headers = res.getAllHeaders();
  var location = headers.Location || headers.location;
  var uploadId = Utilities.getUuid();
  CacheService.getScriptCache().put('up_' + uploadId, JSON.stringify({ url: location, size: size, mime: mime }), 21600);
  return { uploadId: uploadId };
}

/**
 * 分割データを1つ送る。base64 で受け取る。
 * 最後のチャンクで Drive のファイルIDを返す。
 */
function uploadChunk(uploadId, offset, base64) {
  var cache = CacheService.getScriptCache();
  var raw = cache.get('up_' + uploadId);
  if (!raw) throw new Error('アップロードの有効期限が切れました。もう一度お試しください。');
  var session = JSON.parse(raw);

  var bytes = Utilities.base64Decode(base64);
  offset = Number(offset);
  if (!(offset >= 0) || bytes.length === 0 || offset + bytes.length > session.size) {
    throw new Error('アップロードデータが不正です。');
  }
  var end = offset + bytes.length - 1;
  var res = UrlFetchApp.fetch(session.url, {
    method: 'put',
    contentType: session.mime,
    headers: { 'Content-Range': 'bytes ' + offset + '-' + end + '/' + session.size },
    payload: bytes,
    muteHttpExceptions: true
  });
  var code = res.getResponseCode();
  if (code === 308) return { done: false };
  if (code === 200 || code === 201) {
    var file = JSON.parse(res.getContentText());
    cache.remove('up_' + uploadId);
    // 送信前に完了したファイルを記録（submit時の検証用）
    cache.put('file_' + file.id, '1', 21600);
    return { done: true, fileId: file.id };
  }
  console.error('uploadChunk failed', code, res.getContentText());
  throw new Error('アップロードに失敗しました。');
}

// ───────────────────────── 送信 ─────────────────────────

function submitReviews(payload) {
  if (!payload || typeof payload !== 'object') throw new Error('送信内容が不正です。');
  // スパム対策（人には見えない入力欄に値が入っていたら破棄）
  if (payload.website) return { ok: true, receiptId: 'R-' + Date.now() };

  var ss = getSs_();
  var settings = readSettings_(ss);
  var brand = getBrands_(ss).filter(function (b) { return b.id === String(payload.brandId); })[0];
  if (!brand) throw new Error('ブランドが見つかりません。');
  var products = {};
  getProducts_(ss, brand.id).forEach(function (p) { products[p.id] = p; });

  var nickname = clean_(payload.nickname, MAX_NAME);
  var email = clean_(payload.email, 120);
  if (email && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw new Error('メールアドレスの形式を確認してください。');
  var place = clean_(payload.place, 60);
  var consent = payload.consent === true;

  var items = Array.isArray(payload.items) ? payload.items : [];
  if (items.length === 0) throw new Error('評価する商品を1つ以上選んでください。');
  if (items.length > 100) throw new Error('一度に送信できる件数を超えています。');

  var maxFiles = maxFiles_(settings);
  var cache = CacheService.getScriptCache();
  var root = DriveApp.getFolderById(settings['メディア保存フォルダID']);
  var brandFolder = getOrCreateFolder_(root, brand.name);

  var now = new Date();
  var receiptId = 'R' + Utilities.formatDate(now, 'Asia/Tokyo', 'yyMMddHHmmss') + '-' +
    Math.random().toString(36).slice(2, 6).toUpperCase();

  var rows = [];
  items.forEach(function (it, idx) {
    var p = products[String(it.productId)];
    if (!p) throw new Error('商品が見つかりません。ページを再読み込みしてください。');
    var rating = parseInt(it.rating, 10);
    if (!(rating >= 1 && rating <= 5)) throw new Error('評価は星1〜5で選んでください。');
    var comment = clean_(it.comment, MAX_COMMENT, true);

    var ids = (Array.isArray(it.fileIds) ? it.fileIds : []).slice(0, maxFiles);
    var links = [];
    var keptIds = [];
    ids.forEach(function (fid, n) {
      fid = String(fid);
      if (!/^[\w-]{10,}$/.test(fid) || !cache.get('file_' + fid)) return; // このフォームで上げたものだけ
      try {
        var f = DriveApp.getFileById(fid);
        var ext = (f.getName().match(/\.[A-Za-z0-9]{1,5}$/) || [''])[0];
        f.setName(receiptId + '_' + p.id + '_' + (n + 1) + ext);
        f.moveTo(brandFolder);
        links.push(f.getUrl());
        keptIds.push(fid);
        cache.remove('file_' + fid);
      } catch (err) {
        console.error('file move failed', fid, err);
      }
    });

    rows.push([
      receiptId + (items.length > 1 ? '-' + (idx + 1) : ''), now, brand.id, brand.name, p.id, p.name, p.handle,
      rating, comment, nickname, email, place,
      links.join('\n'), keptIds.join(','), consent, consent ? STATUS.NEW : STATUS.SKIP, ''
    ]);
  });

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = ss.getSheetByName(SHEET.REVIEWS);
    var start = sh.getLastRow() + 1;
    sh.getRange(start, 1, rows.length, REVIEW_HEADERS.length).setValues(rows);
    sh.getRange(start, RCOL['ショップ掲載OK'], rows.length, 1).insertCheckboxes();
  } finally {
    lock.releaseLock();
  }

  notify_(settings, brand, rows, consent);
  return { ok: true, receiptId: receiptId };
}

function clean_(v, max, multiline) {
  var s = String(v == null ? '' : v);
  s = multiline ? s.replace(/\r\n?/g, '\n') : s.replace(/[\r\n\t]+/g, ' ');
  s = s.replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\u007f]/g, '').trim();
  // スプレッドシートの数式として解釈されないように
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s.slice(0, max);
}

function getOrCreateFolder_(parent, name) {
  var it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}

function notify_(settings, brand, rows, consent) {
  var to = notifyTo_(settings);
  if (!to) {
    console.log('通知メール: 「設定」シートの通知メールアドレスが空のため送信しませんでした');
    return;
  }
  try {
    var body = rows.map(function (r) {
      return '・' + r[5] + '　★' + r[7] + (r[8] ? '\n　' + String(r[8]).slice(0, 200) : '') +
        (r[12] ? '\n　メディア ' + String(r[12]).split('\n').length + '件' : '');
    }).join('\n');
    MailApp.sendEmail({
      to: to,
      subject: '【' + brand.name + '】新しいレビューが届きました（' + rows.length + '件' + (consent ? '・ショップ掲載OK' : '') + '）',
      body: body + '\n\nニックネーム: ' + (rows[0][9] || '（なし）') +
        '\nショップ掲載: ' + (consent ? 'OK' : '不可') +
        '\n\n' + getSs_().getUrl()
    });
    console.log('通知メールを送信しました: ' + to);
  } catch (e) {
    console.error('通知メールの送信に失敗しました: ' + to, e);
  }
}

/** 通知先。全角カンマ・読点・改行・空白区切りも受け付け、カンマ区切りに整える */
function notifyTo_(settings) {
  return String(settings['通知メールアドレス'] || '')
    .split(/[,，、;；\s]+/)
    .filter(function (a) { return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(a); })
    .join(',');
}

/** メニュー: 通知メールのテスト送信 */
function testNotify() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var s = readSettings_(ss);
  if (!('通知メールアドレス' in s)) {
    ui.alert('「設定」シートに「通知メールアドレス」の行が見つかりません。\nA列の項目名が「通知メールアドレス」になっているか確認してください。');
    return;
  }
  var to = notifyTo_(s);
  if (!to) {
    ui.alert('「通知メールアドレス」の値（B列）が空か、メールアドレスとして読み取れません。\n\n今の値：' + (s['通知メールアドレス'] || '（空）'));
    return;
  }
  try {
    MailApp.sendEmail({
      to: to,
      subject: '【テスト】商品レビューの通知メール',
      body: 'これは商品レビューの通知メールのテストです。\nこのメールが届いていれば、レビューが届いたときにも通知されます。\n\n' + ss.getUrl()
    });
    ui.alert('テストメールを送信しました。\n\n宛先：' + to.split(',').join('\n') +
      '\n\n届かない場合は迷惑メールフォルダも確認してください。\n（自分宛てのメールは「送信済み」にだけ表示されることがあります）\n\n今日あと送れる通数：' + MailApp.getRemainingDailyQuota());
  } catch (e) {
    ui.alert('送信に失敗しました。\n\n' + e.message);
  }
}

// ──────────────── 管理: ドライブ画像の共有設定 ────────────────

/**
 * 「商品」シートの商品画像URL・「ブランド」シートのロゴ画像URLのうち、
 * ドライブのリンクになっている画像を「リンクを知っている全員が閲覧可」にする。
 * （お客様のスマホで画像を表示するために必要）
 */
function shareDriveImages() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var urls = [];
  rows_(ss, SHEET.PRODUCTS).forEach(function (r) { urls.push({ url: r[3], label: r[2] || r[1] }); });
  rows_(ss, SHEET.BRANDS).forEach(function (r) { urls.push({ url: r[3], label: (r[1] || r[0]) + '（ロゴ）' }); });

  var ok = 0, already = 0, failed = [];
  var seen = {};
  urls.forEach(function (u) {
    var id = driveFileId_(u.url);
    if (!id || seen[id]) return;
    seen[id] = true;
    try {
      var f = DriveApp.getFileById(id);
      if (f.getSharingAccess() === DriveApp.Access.ANYONE_WITH_LINK || f.getSharingAccess() === DriveApp.Access.ANYONE) {
        already++;
      } else {
        f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
        ok++;
      }
    } catch (e) {
      failed.push('・' + u.label);
    }
  });

  if (ok + already + failed.length === 0) {
    ui.alert('ドライブのリンクになっている画像はありませんでした。');
    return;
  }
  ui.alert(
    '画像の共有設定\n\n' +
    '表示できるように変更：' + ok + '件\n' +
    'もともと表示できる：' + already + '件' +
    (failed.length
      ? '\n\n変更できなかった画像（' + failed.length + '件）：\n' + failed.join('\n') +
        '\n\nこのスプレッドシートの持ち主がその画像を編集できるか、組織の設定で外部共有が禁止されていないか確認してください。'
      : '')
  );
}

// ──────────────────── 管理: URL・QRコード ────────────────────

function showLinks() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var url = webAppUrl_(readSettings_(ss));
  var brands = getBrands_(ss);
  var html;
  if (!url) {
    html = '<p style="font-family:sans-serif">まだWebアプリとしてデプロイされていません。<br>' +
      '拡張機能 &gt; Apps Script &gt; デプロイ &gt; 新しいデプロイ から「ウェブアプリ」を作成してください。</p>';
  } else {
    html = '<div style="font-family:sans-serif;font-size:13px">' +
      '<p>店頭POP・同梱カードなどに印刷してお使いください（QR画像は右クリックで保存できます）。</p>' +
      brands.map(function (b) {
        var link = url + '?brand=' + encodeURIComponent(b.id);
        return '<div style="display:flex;gap:12px;align-items:center;margin:12px 0;padding:10px;border:1px solid #ddd;border-radius:8px">' +
          '<img width="120" height="120" alt="QR" src="https://api.qrserver.com/v1/create-qr-code/?size=240x240&margin=8&data=' + encodeURIComponent(link) + '">' +
          '<div><b style="color:' + b.color + '">' + escapeHtml_(b.name) + '</b><br>' +
          '<input style="width:330px;margin-top:6px" readonly onclick="this.select()" value="' + escapeHtml_(link) + '"></div></div>';
      }).join('') + '</div>';
  }
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(html).setWidth(520).setHeight(520), 'レビューページのURL');
}

function escapeHtml_(s) {
  return String(s).replace(/[&<>"']/g, function (c) {
    return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
  });
}

// ──────────────────── 管理: Ali Reviews 用CSV ────────────────────

/**
 * 「ショップ掲載OK」かつ「未対応」のレビューをブランドごとにCSVへ書き出し、
 * 対応状況を「CSV出力済み」に変更する。
 * 掲載OKの画像は「リンクを知っている全員が閲覧可」にして画像URLを入れる（動画はCSVに含めない）。
 */
function exportAliCsv() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var s = readSettings_(ss);
  var sh = ss.getSheetByName(SHEET.REVIEWS);
  if (!sh || sh.getLastRow() < 2) { ui.alert('レビューがまだありません。'); return; }

  var data = sh.getRange(2, 1, sh.getLastRow() - 1, REVIEW_HEADERS.length).getValues();
  var targets = [];
  data.forEach(function (r, i) {
    if (isOn_(r[RCOL['ショップ掲載OK'] - 1]) && String(r[RCOL['対応状況'] - 1]) === STATUS.NEW) {
      targets.push({ row: i + 2, r: r });
    }
  });
  if (targets.length === 0) { ui.alert('出力対象（ショップ掲載OK・未対応）のレビューはありません。'); return; }

  var cols = [
    { key: 'handle', name: s['CSV列: 商品ハンドル'] },
    { key: 'rating', name: s['CSV列: 評価'] },
    { key: 'author', name: s['CSV列: 投稿者名'] },
    { key: 'country', name: s['CSV列: 国コード'] },
    { key: 'content', name: s['CSV列: 本文'] },
    { key: 'photos', name: s['CSV列: 画像URL'] },
    { key: 'date', name: s['CSV列: 投稿日'] }
  ].filter(function (c) { return c.name; });
  var sep = s['CSV 画像URLの区切り文字'] || ',';
  var dateFmt = s['CSV 日付の書式'] || 'yyyy-MM-dd';
  var country = s['CSV 国コードの値'] || 'JP';

  var byBrand = {};
  var noHandle = 0;
  targets.forEach(function (t) {
    var r = t.r;
    var handle = String(r[RCOL['Shopifyハンドル'] - 1]).trim();
    if (!handle) { noHandle++; return; }

    var photos = [];
    var memo = [];
    String(r[RCOL['メディアファイルID'] - 1]).split(',').filter(String).forEach(function (id) {
      try {
        var f = DriveApp.getFileById(id);
        if (/^image\//.test(f.getMimeType())) {
          f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
          photos.push('https://lh3.googleusercontent.com/d/' + id);
        } else {
          memo.push('動画は手動で追加: ' + f.getUrl());
        }
      } catch (e) {
        memo.push('ファイル取得失敗: ' + id);
      }
    });

    var rec = {
      handle: handle,
      rating: r[RCOL['評価'] - 1],
      author: r[RCOL['ニックネーム'] - 1] || 'ゲスト',
      country: country,
      content: String(r[RCOL['コメント'] - 1]).replace(/^'/, ''),
      photos: photos.join(sep),
      date: Utilities.formatDate(new Date(r[RCOL['受付日時'] - 1]), 'Asia/Tokyo', dateFmt)
    };
    var b = r[RCOL['ブランド名'] - 1];
    (byBrand[b] = byBrand[b] || []).push({ rec: rec, row: t.row, memo: memo });
  });

  var folder = DriveApp.getFolderById(s['CSV出力フォルダID']);
  var stamp = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyyMMdd-HHmm');
  var created = [];
  Object.keys(byBrand).forEach(function (b) {
    var lines = [cols.map(function (c) { return csvCell_(c.name); }).join(',')];
    byBrand[b].forEach(function (x) {
      lines.push(cols.map(function (c) { return csvCell_(x.rec[c.key]); }).join(','));
    });
    // Excel でも文字化けしないよう BOM 付き UTF-8
    var file = folder.createFile(Utilities.newBlob('﻿' + lines.join('\r\n'), 'text/csv', 'AliReviews_' + b + '_' + stamp + '.csv'));
    created.push(b + '：' + byBrand[b].length + '件\n' + file.getUrl());
    byBrand[b].forEach(function (x) {
      sh.getRange(x.row, RCOL['対応状況']).setValue(STATUS.CSV);
      if (x.memo.length) sh.getRange(x.row, RCOL['対応メモ']).setValue(x.memo.join('\n'));
    });
  });

  ui.alert(
    'CSVを作成しました。\n\n' + created.join('\n\n') +
    (noHandle ? '\n\n※ Shopifyハンドルが空の ' + noHandle + ' 件は出力していません（「商品」シートに入力してください）。' : '') +
    '\n\nAli Reviews の「Import reviews」から取り込み、完了したら対応状況を「Ali登録済み」にしてください。'
  );
}

function csvCell_(v) {
  var s = String(v == null ? '' : v);
  return /[",\r\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
}
