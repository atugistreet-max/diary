/**
 * はるの交換絵日記 GAS（Google Apps Script）側コード
 *
 * 役割:
 *  - 日記・お返事の保存（スプレッドシート）
 *  - AI画像生成（Gemini API、参照画像つき）と生成画像の保存（Google Drive）
 *  - 家族LINEへのお知らせ（任意。設定がある場合のみ）
 *
 * 秘密情報（合言葉・APIキーなど）はコードに書かず、
 * スクリプトプロパティに保存します。設定方法は README.md を見てください。
 *
 * このファイルは GitHub リポジトリに置いてありますが、GitHub Pages では
 * 実行されません。Google Apps Script のプロジェクトに貼り付けて使います。
 */

// ---- スクリプトプロパティのキー名 ----
var PROP = {
  PASSCODE: 'APP_PASSCODE',                 // 家族の合言葉（必須）
  GEMINI_API_KEY: 'GEMINI_API_KEY',         // Gemini APIキー（画像生成に必須）
  GEMINI_MODEL: 'GEMINI_MODEL',             // 任意。既定 gemini-2.5-flash-image
  REFERENCE_BASE_URL: 'REFERENCE_BASE_URL', // GitHub Pages の assets 公開URL
  DAILY_IMAGE_LIMIT: 'DAILY_IMAGE_LIMIT',   // 任意。1日の生成上限（既定20）
  SHEET_ID: 'SHEET_ID',                     // setup() が自動保存
  FOLDER_ID: 'FOLDER_ID',                   // setup() が自動保存
  LINE_TOKEN: 'LINE_CHANNEL_ACCESS_TOKEN',  // 任意（LINE通知）
  LINE_GROUP_ID: 'LINE_GROUP_ID'            // 任意（LINE通知）
};

var WRITER_NAMES = { nobu: 'Nobuさん', haruya: '晴也くん' };

// 登場人物の説明（画像生成プロンプト用）。参照画像ファイル名もここで対応付けます。
var CHARACTERS = {
  shizuku: {
    name: 'しずく2号',
    refFile: 'ref-shizuku.jpg',
    description: 'しずく2号：ミントグリーンのショートボブ、星のヘアピン、' +
      'オレンジ×ティールのジャケットを着た大人の女性デジタルナビゲーター。' +
      '実写写真のような姿で描くこと。'
  },
  nobu: {
    name: 'Nobuさん',
    refFile: 'ref-nobu.jpg',
    description: 'Nobuさん：70歳だが若々しく元気な男性。キャップと眼鏡、' +
      'オリーブ色のパーカー。軽い自然なしわと肌の質感はあってよいが、' +
      '頬はふっくら健康的で、背筋が伸びて体つきはしっかりしている。' +
      '深いしわ・痩せた頬・弱々しい老人像には絶対にしないこと。' +
      '若作りしすぎて青年にもしないこと。実年齢相応に元気な姿で描くこと。'
  },
  haruya: {
    name: '晴也くん',
    refFile: 'ref-haruya.jpg',
    description: '晴也くん：小学5年生の男の子。短い黒髪、白いTシャツとグレーのズボンが基本の姿。' +
      '元気で自然な笑顔で描くこと。'
  }
};

/* ============================================================
 * セットアップ（最初に1回だけ実行）
 * スプレッドシートとDriveフォルダを作り、IDをスクリプトプロパティに保存します。
 * ============================================================ */
function setup() {
  var props = PropertiesService.getScriptProperties();

  var sheetId = props.getProperty(PROP.SHEET_ID);
  var ss;
  if (sheetId) {
    ss = SpreadsheetApp.openById(sheetId);
    Logger.log('既存のスプレッドシートを使います: ' + ss.getUrl());
  } else {
    ss = SpreadsheetApp.create('はるの交換絵日記 データ');
    props.setProperty(PROP.SHEET_ID, ss.getId());
    Logger.log('スプレッドシートを作成しました: ' + ss.getUrl());
  }
  ensureSheet_(ss, 'diaries',
    ['id', 'createdAt', 'date', 'writer', 'title', 'weather', 'body',
     'characters', 'imageId', 'imageUrl']);
  ensureSheet_(ss, 'replies',
    ['id', 'diaryId', 'createdAt', 'writer', 'body']);
  // 既定の「シート1」が残っていたら削除
  var first = ss.getSheetByName('シート1') || ss.getSheetByName('Sheet1');
  if (first && ss.getSheets().length > 2) ss.deleteSheet(first);

  var folderId = props.getProperty(PROP.FOLDER_ID);
  if (folderId) {
    Logger.log('既存のDriveフォルダを使います: ' +
      DriveApp.getFolderById(folderId).getUrl());
  } else {
    var folder = DriveApp.createFolder('はるの交換絵日記 画像');
    props.setProperty(PROP.FOLDER_ID, folder.getId());
    Logger.log('Driveフォルダを作成しました: ' + folder.getUrl());
  }

  Logger.log('--- 次の手順 ---');
  Logger.log('1. プロジェクトの設定 → スクリプトプロパティに ' +
    'APP_PASSCODE（家族の合言葉）と GEMINI_API_KEY を追加してください。');
  Logger.log('2. REFERENCE_BASE_URL に GitHub Pages の assets のURL' +
    '（例: https://ユーザー名.github.io/リポジトリ名/assets）を追加してください。');
  Logger.log('3. デプロイ → 新しいデプロイ → ウェブアプリ' +
    '（実行ユーザー: 自分 / アクセスできるユーザー: 全員）で公開し、' +
    'URLをアプリの設定画面に入れてください。');
}

function ensureSheet_(ss, name, headers) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) sheet = ss.insertSheet(name);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

/* ============================================================
 * Webアプリ入口
 * フロントからは CORS 回避のため text/plain で JSON を POST します。
 * ============================================================ */
function doGet() {
  return json_({ ok: true, message: 'はるの交換絵日記 GAS は動いています。' });
}

function doPost(e) {
  try {
    var req = JSON.parse(e.postData.contents);
    checkPasscode_(req.passcode);
    var result;
    switch (req.action) {
      case 'ping':          result = { ok: true }; break;
      case 'list':          result = listAll_(); break;
      case 'saveDiary':     result = saveDiary_(req.diary || {}); break;
      case 'saveReply':     result = saveReply_(req.reply || {}); break;
      case 'generateImage': result = generateImage_(req.diary || {}); break;
      default: throw new Error('不明な操作です: ' + req.action);
    }
    return json_(result);
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

function json_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function checkPasscode_(given) {
  var expected = PropertiesService.getScriptProperties()
    .getProperty(PROP.PASSCODE);
  if (!expected) {
    throw new Error('GAS側に合言葉（APP_PASSCODE）が未設定です。READMEの手順で設定してください。');
  }
  if (!given || given !== expected) {
    throw new Error('合言葉が違います。設定画面の合言葉を確認してください。');
  }
}

function getSheet_(name) {
  var id = PropertiesService.getScriptProperties().getProperty(PROP.SHEET_ID);
  if (!id) throw new Error('setup() がまだ実行されていません。GASの画面で setup を1回実行してください。');
  var sheet = SpreadsheetApp.openById(id).getSheetByName(name);
  if (!sheet) throw new Error('シート「' + name + '」がありません。setup() をもう一度実行してください。');
  return sheet;
}

function readRows_(sheet) {
  var values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  var headers = values[0];
  return values.slice(1).filter(function (row) {
    return row[0] !== '' && row[0] != null;
  }).map(function (row) {
    var obj = {};
    headers.forEach(function (h, i) {
      var v = row[i];
      if (v instanceof Date) v = Utilities.formatDate(v, 'Asia/Tokyo', "yyyy-MM-dd'T'HH:mm:ss");
      obj[h] = v;
    });
    return obj;
  });
}

/* ============================================================
 * 一覧取得
 * 画像は Drive のサムネイルURLで返します（一覧を軽くするため）。
 * 生成時に「リンクを知っている全員が閲覧可」に設定するので、
 * 合言葉なしでも画像だけはリンクを知る人が見られます（README参照）。
 * ============================================================ */
function listAll_() {
  var diaries = readRows_(getSheet_('diaries')).map(function (d) {
    try { d.characters = JSON.parse(d.characters || '[]'); }
    catch (e) { d.characters = []; }
    return d;
  });
  diaries.sort(function (a, b) {
    return String(b.date).localeCompare(String(a.date)) ||
           String(b.createdAt).localeCompare(String(a.createdAt));
  });
  var replies = readRows_(getSheet_('replies'));
  replies.sort(function (a, b) {
    return String(a.createdAt).localeCompare(String(b.createdAt));
  });
  return { ok: true, diaries: diaries, replies: replies };
}

function saveDiary_(diary) {
  if (!diary.title || !diary.body) throw new Error('題名と本文が必要です。');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var id = Utilities.getUuid();
    var createdAt = Utilities.formatDate(new Date(), 'Asia/Tokyo', "yyyy-MM-dd'T'HH:mm:ss");
    var imageId = diary.imageId || '';
    var imageUrl = imageId ? thumbnailUrl_(imageId) : '';
    getSheet_('diaries').appendRow([
      id, createdAt, diary.date || '', diary.writer || '', diary.title,
      diary.weather || '', diary.body,
      JSON.stringify(diary.characters || []), imageId, imageUrl
    ]);
    notifyLine_('📔 新しい絵日記が届きました\n' +
      (WRITER_NAMES[diary.writer] || diary.writer) + '「' + diary.title + '」');
    return { ok: true, diary: {
      id: id, createdAt: createdAt, date: diary.date, writer: diary.writer,
      title: diary.title, weather: diary.weather, body: diary.body,
      characters: diary.characters || [], imageId: imageId, imageUrl: imageUrl
    }};
  } finally {
    lock.releaseLock();
  }
}

function saveReply_(reply) {
  if (!reply.diaryId || !reply.body) throw new Error('お返事の本文が必要です。');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var id = Utilities.getUuid();
    var createdAt = Utilities.formatDate(new Date(), 'Asia/Tokyo', "yyyy-MM-dd'T'HH:mm:ss");
    getSheet_('replies').appendRow(
      [id, reply.diaryId, createdAt, reply.writer || '', reply.body]);
    notifyLine_('💬 絵日記にお返事が付きました\n' +
      (WRITER_NAMES[reply.writer] || reply.writer) + '：' + reply.body);
    return { ok: true, reply: {
      id: id, diaryId: reply.diaryId, createdAt: createdAt,
      writer: reply.writer, body: reply.body
    }};
  } finally {
    lock.releaseLock();
  }
}

function thumbnailUrl_(fileId) {
  return 'https://drive.google.com/thumbnail?id=' + fileId + '&sz=w1200';
}

/* ============================================================
 * AI画像生成（Gemini API）
 * - APIキーは x-goog-api-key ヘッダーで送る（URLに入れない）
 * - 参照画像は REFERENCE_BASE_URL（GitHub Pagesのassets）から取得し
 *   inline_data で渡す
 * - 1日の生成上限をスクリプトプロパティで数える
 * ============================================================ */
function generateImage_(diary) {
  var props = PropertiesService.getScriptProperties();
  var apiKey = props.getProperty(PROP.GEMINI_API_KEY);
  if (!apiKey) {
    throw new Error('GAS側に GEMINI_API_KEY が未設定です。READMEの手順で設定してください。');
  }
  var model = props.getProperty(PROP.GEMINI_MODEL) || 'gemini-2.5-flash-image';
  var limit = parseInt(props.getProperty(PROP.DAILY_IMAGE_LIMIT) || '20', 10);

  // 1日の上限チェック（試みた回数を数える）
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var todayKey = 'GEN_COUNT_' +
      Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyyMMdd');
    var count = parseInt(props.getProperty(todayKey) || '0', 10);
    if (count >= limit) {
      throw new Error('今日の画像生成の上限（' + limit + '回）に達しました。明日また試してください。');
    }
    props.setProperty(todayKey, String(count + 1));
  } finally {
    lock.releaseLock();
  }

  var characters = (diary.characters || []).filter(function (c) {
    return CHARACTERS[c];
  });
  var prompt = buildPrompt_(diary, characters);

  var parts = [{ text: prompt }];
  var refBase = (props.getProperty(PROP.REFERENCE_BASE_URL) || '')
    .replace(/\/+$/, '');
  var refWarnings = [];
  if (refBase) {
    characters.forEach(function (c) {
      try {
        var res = UrlFetchApp.fetch(refBase + '/' + CHARACTERS[c].refFile,
          { muteHttpExceptions: true });
        if (res.getResponseCode() === 200) {
          parts.push({ inline_data: {
            mime_type: 'image/jpeg',
            data: Utilities.base64Encode(res.getContent())
          }});
        } else {
          refWarnings.push(CHARACTERS[c].name + 'の参照画像が取得できませんでした（HTTP ' +
            res.getResponseCode() + '）');
        }
      } catch (e) {
        refWarnings.push(CHARACTERS[c].name + 'の参照画像取得でエラー: ' + e.message);
      }
    });
  } else {
    refWarnings.push('REFERENCE_BASE_URL が未設定のため、参照画像なしで生成します。');
  }

  var url = 'https://generativelanguage.googleapis.com/v1beta/models/' +
    encodeURIComponent(model) + ':generateContent';
  var response = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    headers: { 'x-goog-api-key': apiKey },
    payload: JSON.stringify({
      contents: [{ parts: parts }],
      generationConfig: { responseModalities: ['TEXT', 'IMAGE'] }
    }),
    muteHttpExceptions: true
  });
  var code = response.getResponseCode();
  var text = response.getContentText();
  if (code !== 200) {
    throw new Error('Gemini APIエラー（HTTP ' + code + '）: ' +
      text.slice(0, 400));
  }
  var json = JSON.parse(text);
  var imageData = extractImageData_(json);
  if (!imageData) {
    var reason = '';
    try {
      reason = json.candidates[0].content.parts
        .filter(function (p) { return p.text; })
        .map(function (p) { return p.text; }).join(' ');
    } catch (e) { /* ignore */ }
    throw new Error('画像が返ってきませんでした。' +
      (reason ? '（' + reason.slice(0, 200) + '）' : '') +
      '本文の表現を少し変えて、もう一度試してみてください。');
  }

  // Driveに保存し、リンクを知っている人が見られる設定にする
  var folderId = props.getProperty(PROP.FOLDER_ID);
  if (!folderId) throw new Error('setup() がまだ実行されていません。');
  var blob = Utilities.newBlob(
    Utilities.base64Decode(imageData.data),
    imageData.mimeType,
    'diary-' + Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyyMMdd-HHmmss') +
      '.' + (imageData.mimeType === 'image/jpeg' ? 'jpg' : 'png'));
  var file = DriveApp.getFolderById(folderId).createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

  return {
    ok: true,
    imageId: file.getId(),
    imageUrl: thumbnailUrl_(file.getId()),
    imageDataUrl: 'data:' + imageData.mimeType + ';base64,' + imageData.data,
    warnings: refWarnings
  };
}

function extractImageData_(json) {
  try {
    var parts = json.candidates[0].content.parts;
    for (var i = 0; i < parts.length; i++) {
      var inline = parts[i].inlineData || parts[i].inline_data;
      if (inline && inline.data) {
        return {
          data: inline.data,
          mimeType: inline.mimeType || inline.mime_type || 'image/png'
        };
      }
    }
  } catch (e) { /* ignore */ }
  return null;
}

function buildPrompt_(diary, characters) {
  var lines = [
    '次の絵日記の場面を、実写写真のようにリアルで高精細な1枚の画像として描いてください。',
    '横長（16:9に近い構図）、自然な光、温かい雰囲気。文字やロゴは入れないでください。',
    '',
    '【題名】' + (diary.title || '（題名なし）'),
    '【天気】' + (diary.weather || ''),
    '【本文】' + (diary.body || ''),
    ''
  ];
  if (characters.length) {
    lines.push('【登場人物】添付した参照画像の人物の顔立ち・髪型・服装の特徴を活かして、同じ人物として描いてください。');
    characters.forEach(function (c) {
      lines.push('- ' + CHARACTERS[c].description);
    });
  }
  lines.push('');
  lines.push('イラスト風・漫画風にはせず、実写写真の質感で描いてください。');
  return lines.join('\n');
}

/* ============================================================
 * 家族LINEへのお知らせ（任意）
 * LINE_CHANNEL_ACCESS_TOKEN と LINE_GROUP_ID の両方が
 * 設定されている場合のみ送信します。未設定なら何もしません。
 * ============================================================ */
function notifyLine_(message) {
  var props = PropertiesService.getScriptProperties();
  var token = props.getProperty(PROP.LINE_TOKEN);
  var groupId = props.getProperty(PROP.LINE_GROUP_ID);
  if (!token || !groupId) return;
  try {
    UrlFetchApp.fetch('https://api.line.me/v2/bot/message/push', {
      method: 'post',
      contentType: 'application/json',
      headers: { Authorization: 'Bearer ' + token },
      payload: JSON.stringify({
        to: groupId,
        messages: [{ type: 'text', text: message }]
      }),
      muteHttpExceptions: true
    });
  } catch (e) {
    // LINE通知の失敗で日記の保存まで失敗させない
    Logger.log('LINE通知に失敗: ' + e.message);
  }
}
