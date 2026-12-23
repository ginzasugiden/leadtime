/**
 * Web API エントリポイント（認証機能内蔵・GasAuthライブラリ不要）
 * GitHub Pages から doGet (JSONP) で呼び出す
 */

// ────────────────────────────────────────
// 認証・セッション管理
// ────────────────────────────────────────

/**
 * BASE64値を安全にデコードする
 * "BASE64:" プレフィックスがあれば除去してからデコード
 * デコード失敗時は元の値をそのまま返す
 */
function safeBase64Decode_(value) {
  if (!value) return '';
  var raw = String(value);
  if (raw.indexOf('BASE64:') === 0) {
    raw = raw.substring(7);
  }
  try {
    return Utilities.newBlob(Utilities.base64Decode(raw)).getDataAsString();
  } catch (e) {
    Logger.log('[safeBase64Decode_] failed: ' + e.message + ' raw prefix=' + raw.substring(0, 10));
    return raw;
  }
}

/**
 * スプレッドシートの api_key タブからユーザー情報を取得
 * @param {string} userId - A列のid
 * @param {string} password - 平文パスワード
 * @returns {object|null} ユーザー情報 or null
 */
function getUserFromSheet_(userId, password) {
  var SHEET_ID = '1iYeV2SbOVoRH8Qjm2d1w5tWmhlE_zcc-yO1tDSLN7Rk';
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName('api_key');
  var data = sheet.getDataRange().getValues();

  Logger.log('[getUserFromSheet_] rows=' + data.length);

  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    var rowId = String(row[0]).trim(); // A列: id

    if (rowId !== userId) continue;

    Logger.log('[getUserFromSheet_] found userId at row ' + (i + 1));

    // flag チェック（J列 = index 9）
    var flag = row[9];
    Logger.log('[getUserFromSheet_] flag=' + flag);
    if (flag == 1) return null;

    // expiry チェック（K列 = index 10）
    var expiry = row[10];
    if (expiry) {
      var expiryDate = new Date(expiry);
      if (expiryDate < new Date()) {
        Logger.log('[getUserFromSheet_] expired: ' + expiryDate);
        return null;
      }
    }

    // パスワード照合（F列 = index 5）
    var storedPw = safeBase64Decode_(row[5]);
    Logger.log('[getUserFromSheet_] pw match=' + (storedPw === password));

    if (storedPw !== password) return null;

    // ユーザー情報を返却（licenseKey / serviceSecret は RAW のまま返す）
    var result = {
      id: rowId,
      licenseKey: String(row[2]),      // C列: BASE64のまま
      serviceSecret: String(row[3]),   // D列: BASE64のまま
      sid: String(row[6]),             // G列: 店舗ID
      sname: String(row[7]),           // H列: 店舗名
      email: String(row[8]),           // I列
      role: String(row[11])            // L列
    };

    Logger.log('[getUserFromSheet_] success: sname=' + result.sname);
    return result;
  }

  Logger.log('[getUserFromSheet_] user not found: ' + userId);
  return null;
}

/**
 * セッション作成
 * @returns {string} token
 */
function createSession_(userId, userData) {
  var token = Utilities.getUuid();
  var cache = CacheService.getScriptCache();
  var sessionData = JSON.stringify({
    userId: userId,
    licenseKey: userData.licenseKey,       // BASE64のまま保存
    serviceSecret: userData.serviceSecret, // BASE64のまま保存
    sid: userData.sid,
    sname: userData.sname,
    email: userData.email,
    role: userData.role,
    created: new Date().toISOString()
  });
  cache.put('session_' + token, sessionData, 3600);
  Logger.log('[createSession_] userId=' + userId + ' token=' + token);
  return token;
}

/**
 * セッション検証
 * @returns {object|null} セッションデータ or null
 */
function validateSession_(token) {
  if (!token) return null;
  Logger.log('[validateSession_] token=' + token.substring(0, 8) + '...');
  var cache = CacheService.getScriptCache();
  var data = cache.get('session_' + token);
  if (!data) {
    Logger.log('[validateSession_] not found');
    return null;
  }
  var session = JSON.parse(data);
  Logger.log('[validateSession_] userId=' + session.userId);
  return session;
}

/**
 * セッション削除
 */
function deleteSession_(token) {
  if (!token) return;
  var cache = CacheService.getScriptCache();
  cache.remove('session_' + token);
  Logger.log('[deleteSession_] removed');
}

/**
 * 楽天RMS API用の ESA 認証ヘッダーを生成
 * セッションから licenseKey / serviceSecret を取得し、デコードしてヘッダーを作る
 * @param {object} session - validateSession_ の戻り値
 * @returns {string} "ESA xxxx" 形式のヘッダー値
 */
function buildEsaAuthHeader_(session) {
  var lk = safeBase64Decode_(session.licenseKey);
  var ss = safeBase64Decode_(session.serviceSecret);
  Logger.log('[buildEsaAuthHeader_] lk length=' + lk.length + ' ss length=' + ss.length);
  Logger.log('[buildEsaAuthHeader_] lk prefix=' + lk.substring(0, 4) + '...');
  Logger.log('[buildEsaAuthHeader_] ss prefix=' + ss.substring(0, 4) + '...');
  var authHeader = 'ESA ' + Utilities.base64Encode(ss + ':' + lk);
  Logger.log('[buildEsaAuthHeader_] header prefix=' + authHeader.substring(0, 15) + '...');
  return authHeader;
}

// ────────────────────────────────────────
// エントリポイント
// ────────────────────────────────────────

/**
 * JSONP / JSON レスポンスを返すヘルパー
 */
function createJsonResponse_(data, callback) {
  if (callback) {
    return ContentService
      .createTextOutput(callback + '(' + JSON.stringify(data) + ')')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * GETリクエスト（JSONP対応）
 */
function doGet(e) {
  var params = (e && e.parameter) || {};
  var action = params.action || '';
  var callback = params.callback || '';
  Logger.log('[doGet] action=' + action + ' callback=' + (callback ? 'yes' : 'no'));

  if (params.items) {
    try { params.items = JSON.parse(params.items); } catch (_) { params.items = []; }
  }

  return handleAction_(action, params, callback);
}

/**
 * POSTリクエスト（フォールバック用）
 */
function doPost(e) {
  var params = JSON.parse(e.postData.contents || '{}');
  var action = params.action || '';
  Logger.log('[doPost] action=' + action);
  return handleAction_(action, params, '');
}

/**
 * アクション振り分け
 */
function handleAction_(action, params, callback) {
  function resp_(data) {
    Logger.log('[handleAction_] response: ' + JSON.stringify(data).substring(0, 200));
    return createJsonResponse_(data, callback);
  }

  try {
    Logger.log('[handleAction_] action=' + action);

    // ── 認証不要: ログイン ──
    if (action === 'login') {
      var userId   = (params && params.userId) || '';
      var password = (params && params.password) || '';
      Logger.log('[handleAction_] login: userId=' + userId);
      if (!userId || !password) {
        return resp_({ error: 'userId と password は必須です' });
      }
      var user = getUserFromSheet_(userId, password);
      if (!user) {
        Logger.log('[handleAction_] login failed');
        return resp_({ error: 'ログインIDまたはパスワードが違います' });
      }
      var token = createSession_(userId, user);
      return resp_({ token: token, sname: user.sname });
    }

    // ── 認証不要: ログアウト ──
    if (action === 'logout') {
      var logoutToken = (params && params.token) || '';
      Logger.log('[handleAction_] logout');
      deleteSession_(logoutToken);
      return resp_({ message: 'ログアウトしました' });
    }

    // ── 認証必要なアクション ──
    var token = (params && params.token) || '';
    var session = validateSession_(token);
    if (!session) {
      Logger.log('[handleAction_] auth failed: token=' + (token ? token.substring(0, 8) + '...' : 'empty'));
      return resp_({ error: 'セッションが無効です。再ログインしてください。', status: 401 });
    }
    Logger.log('[handleAction_] authenticated: userId=' + session.userId);

    Logger.log('[handleAction_] calling buildEsaAuthHeader_...');
    var authHeader = buildEsaAuthHeader_(session);
    Logger.log('[handleAction_] authHeader generated, length=' + authHeader.length);

    switch (action) {

      case 'getLeadTimeList':
        Logger.log('[handleAction_] getLeadTimeList');
        return resp_(getLeadTimeListJson_(authHeader));

      case 'searchItems':
        var keyword = (params && params.keyword) || '';
        Logger.log('[handleAction_] searchItems: keyword=' + keyword);
        if (!keyword) {
          return resp_({ error: 'keyword は必須です' });
        }
        return resp_(searchItemsJson_(keyword, authHeader));

      case 'searchItemsWithLT':
        var kwLT = (params && params.keyword) || '';
        Logger.log('[handleAction_] searchItemsWithLT: keyword=' + kwLT);
        if (!kwLT) {
          return resp_({ error: 'keyword は必須です' });
        }
        return resp_(searchItemsWithLTJson_(kwLT, authHeader));

      case 'updateLeadTime':
        var items = (params && params.items) || [];
        Logger.log('[handleAction_] updateLeadTime: items=' + items.length);
        if (!items.length) {
          return resp_({ error: 'items 配列は必須です' });
        }
        return resp_(updateLeadTimeJson_(items, authHeader));

      case 'getSchedules': {
        return resp_(getSchedules_(session));
      }

      case 'saveSchedule': {
        // params.schedule = { index, sid, manageNumber, timing, weekday, month, date, hour, ltName }
        var sched = params.schedule ? (typeof params.schedule === 'string' ? JSON.parse(params.schedule) : params.schedule) : null;
        if (!sched) return resp_({ error: 'schedule は必須です' });
        return resp_(saveSchedule_(session, sched));
      }

      case 'deleteSchedule': {
        var delIndex = params.index != null ? Number(params.index) : -1;
        if (delIndex < 0) return resp_({ error: 'index は必須です' });
        return resp_(deleteSchedule_(session, delIndex));
      }

      case 'getGroups': {
        return resp_(getGroups_(session));
      }

      case 'saveGroup': {
        var grp = params.group ? (typeof params.group === 'string' ? JSON.parse(params.group) : params.group) : null;
        if (!grp) return resp_({ error: 'group は必須です' });
        return resp_(saveGroup_(session, grp));
      }

      case 'deleteGroup': {
        var grpIndex = params.index != null ? Number(params.index) : -1;
        if (grpIndex < 0) return resp_({ error: 'index は必須です' });
        return resp_(deleteGroup_(session, grpIndex));
      }

      default:
        return resp_({ error: '不明な action: ' + action });
    }
  } catch (err) {
    Logger.log('[handleAction_] ERROR: ' + err.message + '\n' + err.stack);
    return resp_({ error: err.message, stack: err.stack });
  }
}

// ────────────────────────────────────────
// 楽天API Wrapper
// ────────────────────────────────────────

/**
 * リードタイム一覧を配列で返す
 */
function getLeadTimeListJson_(authHeader) {
  var endpoint = 'https://api.rms.rakuten.co.jp/es/1.0/shop/operationLeadTime';

  Logger.log('[getLeadTimeListJson_] endpoint=' + endpoint);
  var response = UrlFetchApp.fetch(endpoint, {
    method: 'get',
    headers: {
      'Authorization': authHeader,
      'Content-Type': 'application/xml; charset=UTF-8'
    },
    muteHttpExceptions: true
  });

  var respCode = response.getResponseCode();
  Logger.log('[getLeadTimeListJson_] status=' + respCode);
  if (respCode !== 200) {
    Logger.log('[getLeadTimeListJson_] body=' + response.getContentText());
    return { error: 'API失敗: ' + respCode, detail: response.getContentText() };
  }

  var rawText = response.getContentText();
  Logger.log('[getLeadTimeListJson_] raw response=' + rawText.substring(0, 500));

  var root = XmlService.parse(rawText).getRootElement();
  var list = root.getChild('result')
                 .getChild('operationLeadTimeList')
                 .getChildren('operationLeadTime');

  // 最初の要素の全子要素名をログ出力（フィールド特定用）
  if (list.length > 0) {
    var children = list[0].getChildren();
    var childNames = [];
    for (var c = 0; c < children.length; c++) {
      childNames.push(children[c].getName() + '=' + children[c].getText());
    }
    Logger.log('[getLeadTimeListJson_] first item children: ' + childNames.join(', '));
  }

  var results = [];
  for (var i = 0; i < list.length; i++) {
    var item = list[i];
    results.push({
      id: item.getChildText('operationLeadTimeId'),
      name: item.getChildText('name'),
      days: item.getChildText('numberOfDays'),
      inStockFlag: item.getChildText('inStockDefaultFlag'),
      outOfStockFlag: item.getChildText('outOfStockDefaultFlag')
    });
  }

  Logger.log('[getLeadTimeListJson_] results: ' + JSON.stringify(results));
  return { leadTimeList: results };
}

/**
 * inventories API で商品のリードタイム情報を取得
 * Sheet版の fetchLeadTime() と同じAPI
 *
 * @param {string} manageNumber - 商品管理番号
 * @param {string} variantId - バリエーションID
 * @param {string} authHeader - ESA認証ヘッダー
 * @returns {object} { ok, status, normalDeliveryTimeId, backOrderDeliveryTimeId, quantity }
 *   ok=false の場合、LT・在庫数は「取得できなかった」だけなので更新の元データに使わないこと
 */
function fetchInventoryLT_(manageNumber, variantId, authHeader) {
  var url = 'https://api.rms.rakuten.co.jp/es/2.1/inventories/manage-numbers/' +
    encodeURIComponent(manageNumber) + '/variants/' + encodeURIComponent(variantId);

  Logger.log('[fetchInventoryLT_] url=' + url);

  var options = {
    'method': 'get',
    'headers': {
      'Authorization': authHeader
    },
    'muteHttpExceptions': true
  };

  try {
    var response = UrlFetchApp.fetch(url, options);
    var status = response.getResponseCode();
    Logger.log('[fetchInventoryLT_] status=' + status);

    if (status === 200) {
      var json = JSON.parse(response.getContentText());
      var result = {
        ok: true,
        status: status,
        quantity: json.quantity || 0,
        normalDeliveryTimeId: null,
        backOrderDeliveryTimeId: null
      };

      if (json.operationLeadTime) {
        result.normalDeliveryTimeId = json.operationLeadTime.normalDeliveryTimeId || null;
        result.backOrderDeliveryTimeId = json.operationLeadTime.backOrderDeliveryTimeId || null;
      }

      Logger.log('[fetchInventoryLT_] normalDeliveryTimeId=' + result.normalDeliveryTimeId +
        ' backOrderDeliveryTimeId=' + result.backOrderDeliveryTimeId);
      return result;
    } else {
      Logger.log('[fetchInventoryLT_] error: ' + response.getContentText().substring(0, 200));
      return { ok: false, status: status, quantity: 0, normalDeliveryTimeId: null, backOrderDeliveryTimeId: null };
    }
  } catch (e) {
    Logger.log('[fetchInventoryLT_] exception: ' + e.message);
    return { ok: false, status: e.message, quantity: 0, normalDeliveryTimeId: null, backOrderDeliveryTimeId: null };
  }
}

/**
 * 商品検索 + 各商品の現在のLT設定を inventories API で取得して返す
 */
function searchItemsWithLTJson_(keyword, authHeader) {
  var searchResult = searchItemsJson_(keyword, authHeader);
  var items = searchResult.items || [];

  // 各商品のLT設定を inventories API で取得
  var itemsWithLT = [];
  for (var i = 0; i < items.length; i++) {
    var item = items[i];

    // fetchInventoryLT_ で在庫・LT情報取得
    var ltInfo = fetchInventoryLT_(item.manageNumber, item.variantId, authHeader);

    itemsWithLT.push({
      manageNumber: item.manageNumber,
      title: item.title,
      variantId: item.variantId,
      normalDeliveryTimeId: ltInfo.normalDeliveryTimeId,
      backOrderDeliveryTimeId: ltInfo.backOrderDeliveryTimeId,
      quantity: ltInfo.quantity
    });

    // レート制限対策: 800ms待機（Sheet版と同じ）
    if (i < items.length - 1) {
      Utilities.sleep(800);
    }
  }

  Logger.log('[searchItemsWithLTJson_] total items with LT=' + itemsWithLT.length);
  return { items: itemsWithLT };
}

/**
 * 管理番号で検索し、結果を配列で返す
 */
function searchItemsJson_(keyword, authHeader) {
  Logger.log('[searchItemsJson_] authHeader length=' + (authHeader ? authHeader.length : 'null'));
  var endpoint = 'https://api.rms.rakuten.co.jp/es/2.0/items/search';
  var results = [];
  var cursorMark = '';

  do {
    var url = endpoint + '?manageNumber=' + encodeURIComponent(keyword) + '&hits=100';
    if (cursorMark) {
      url += '&cursorMark=' + encodeURIComponent(cursorMark);
    }
    Logger.log('[searchItemsJson_] url=' + url);

    var response = UrlFetchApp.fetch(url, {
      method: 'get',
      headers: {
        'Authorization': authHeader
      },
      muteHttpExceptions: true
    });

    var status = response.getResponseCode();
    Logger.log('[searchItemsJson_] status=' + status);

    if (status !== 200) {
      Logger.log('[searchItemsJson_] error body=' + response.getContentText().substring(0, 500));
      break;
    }

    var responseText = response.getContentText();
    Logger.log('[searchItemsJson_] raw response (first 500)=' + responseText.substring(0, 500));

    var json = JSON.parse(responseText);
    var numFound = json.numFound || 0;
    Logger.log('[searchItemsJson_] numFound=' + numFound);

    // ★ パース: results[].item からデータを取得
    Logger.log('[searchItemsJson_] json.results exists=' + !!json.results);
    Logger.log('[searchItemsJson_] json.results.length=' + (json.results ? json.results.length : 0));
    if (json.results && json.results.length > 0) {
      Logger.log('[searchItemsJson_] first result keys=' + Object.keys(json.results[0]).join(','));
      Logger.log('[searchItemsJson_] first result.item exists=' + !!json.results[0].item);
      if (json.results[0].item) {
        Logger.log('[searchItemsJson_] first item keys=' + Object.keys(json.results[0].item).join(','));
        Logger.log('[searchItemsJson_] first item.manageNumber=' + json.results[0].item.manageNumber);
        Logger.log('[searchItemsJson_] first item.variants type=' + typeof json.results[0].item.variants);
        Logger.log('[searchItemsJson_] first item.variants=' + JSON.stringify(json.results[0].item.variants).substring(0, 200));
      }
      for (var i = 0; i < json.results.length; i++) {
        var item = json.results[i].item;
        if (!item) { Logger.log('[searchItemsJson_] result[' + i + '].item is null/undefined'); continue; }
        var variants = item.variants || {};
        var variantKeys = Object.keys(variants);
        Logger.log('[searchItemsJson_] item[' + i + '] manageNumber=' + item.manageNumber + ' variantKeys=' + variantKeys.length);
        if (variantKeys.length > 0) {
          for (var j = 0; j < variantKeys.length; j++) {
            var vid = variantKeys[j];
            var vdata = variants[vid] || {};
            results.push({
              manageNumber: item.manageNumber || '',
              itemNumber: item.itemNumber || '',
              variantId: vid,
              skuId: vdata.merchantDefinedSkuId || '',
              title: item.title || '',
              tagline: item.tagline || ''
            });
          }
        } else {
          // variants がない商品もそのまま追加
          results.push({
            manageNumber: item.manageNumber || '',
            itemNumber: item.itemNumber || '',
            variantId: '',
            skuId: '',
            title: item.title || '',
            tagline: item.tagline || ''
          });
        }
      }
      Logger.log('[searchItemsJson_] parsed ' + json.results.length + ' items, total=' + results.length);
    }

    // ページネーション: cursorMark
    var nextCursorMark = json.nextCursorMark || '';
    if (nextCursorMark && nextCursorMark !== cursorMark) {
      cursorMark = nextCursorMark;
    } else {
      cursorMark = '';
    }

  } while (cursorMark && results.length < 1000);

  Logger.log('[searchItemsJson_] total results=' + results.length);
  return { items: results, numFound: results.length };
}

/**
 * items配列の各要素を inventories API (ES 2.1) で更新
 * Sheet版 updateInventoryAndLeadTime() と同じAPI
 * { manageNumber, variantId, normalDeliveryTimeId, backOrderDeliveryTimeId }
 *
 * PUT は operationLeadTime を丸ごと置き換えるため、送らなかった項目は未設定になる。
 * 1. GET で現在の在庫数・LTを取得（失敗時は PUT しない）
 * 2. 項目なし(undefined)=現在値を維持 / null=未設定にする / 値あり=変更
 * 3. PUT で在庫数を維持しつつ operationLeadTime を更新
 */
function updateLeadTimeJson_(items, authHeader) {
  var results = [];

  for (var i = 0; i < items.length; i++) {
    var item = items[i];
    var manageNumber = item.manageNumber;
    var variantId = item.variantId;

    Logger.log('[updateLeadTimeJson_] processing ' + manageNumber + ' variant=' + variantId);

    // Step 1: 現在の在庫情報を取得（在庫数と未変更のLTを維持するため）
    var current = fetchInventoryLT_(manageNumber, variantId, authHeader);
    if (!current.ok) {
      // 現在値が不明なまま PUT すると在庫0・LT未設定で上書きしてしまうため中止
      Logger.log('[updateLeadTimeJson_] skip PUT: 現在値の取得失敗 status=' + current.status);
      results.push({
        manageNumber: manageNumber,
        variantId: variantId,
        success: false,
        status: '現在値の取得失敗(' + current.status + ')'
      });
      Utilities.sleep(1500);
      continue;
    }

    // Step 2: operationLeadTime を組み立て
    var newNormal = item.normalDeliveryTimeId !== undefined ? item.normalDeliveryTimeId : current.normalDeliveryTimeId;
    var newBackOrder = item.backOrderDeliveryTimeId !== undefined ? item.backOrderDeliveryTimeId : current.backOrderDeliveryTimeId;

    var operationLeadTime = {};
    if (newNormal != null) operationLeadTime.normalDeliveryTimeId = Number(newNormal);
    if (newBackOrder != null) operationLeadTime.backOrderDeliveryTimeId = Number(newBackOrder);

    Logger.log('[updateLeadTimeJson_] normalDeliveryTimeId=' + (newNormal || '未設定') +
      ' backOrderDeliveryTimeId=' + (newBackOrder || '未設定'));

    // Step 3: inventories API に PUT
    var url = 'https://api.rms.rakuten.co.jp/es/2.1/inventories/manage-numbers/' +
      encodeURIComponent(manageNumber) + '/variants/' + encodeURIComponent(variantId);

    var payload = {
      mode: 'ABSOLUTE',
      quantity: current.quantity || 0,
      operationLeadTime: operationLeadTime
    };

    Logger.log('[updateLeadTimeJson_] PUT url=' + url);
    Logger.log('[updateLeadTimeJson_] payload=' + JSON.stringify(payload));

    try {
      var response = UrlFetchApp.fetch(url, {
        method: 'put',
        headers: {
          'Authorization': authHeader,
          'Content-Type': 'application/json'
        },
        payload: JSON.stringify(payload),
        muteHttpExceptions: true
      });

      var code = response.getResponseCode();
      var body = response.getContentText();
      Logger.log('[updateLeadTimeJson_] status=' + code + ' body=' + body.substring(0, 200));

      results.push({
        manageNumber: manageNumber,
        variantId: variantId,
        success: (code === 200 || code === 204),
        status: code
      });
    } catch (e) {
      Logger.log('[updateLeadTimeJson_] exception: ' + e.message);
      results.push({
        manageNumber: manageNumber,
        variantId: variantId,
        success: false,
        status: e.message
      });
    }

    Utilities.sleep(1500);
  }

  return { results: results };
}

// ────────────────────────────────────────
// スケジュール CRUD
// スケジュール設定シート列構成:
// A=sid B=管理番号 C=timing(weekly/yearly) D=曜日(0-6) E=月 F=日 G=時刻(0-23) H=LT名称
// ────────────────────────────────────────

var SCHED_SHEET_ID_ = '1JICZkk2GzcGIt3VWAZHzI1wMKQMXhWLw5qQNVIgamAQ';
var SCHED_SHEET_NAME_ = 'スケジュール設定';

function getScheduleSheet_() {
  var ss = SpreadsheetApp.openById(SCHED_SHEET_ID_);
  return ss.getSheetByName(SCHED_SHEET_NAME_);
}

function getSchedules_(session) {
  var sheet = getScheduleSheet_();
  if (!sheet) return { schedules: [] };
  var data = sheet.getDataRange().getValues();
  var schedules = [];
  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    if (String(row[0]).trim() !== session.sid) continue;
    schedules.push({
      index:        i,           // 1-based行番号（削除・更新用）
      sid:          String(row[0]),
      manageNumber: String(row[1]),
      timing:       String(row[2]),
      weekday:      row[3] !== '' ? Number(row[3]) : '',
      month:        row[4] !== '' ? Number(row[4]) : '',
      date:         row[5] !== '' ? Number(row[5]) : '',
      hour:         Number(row[6]),
      ltName:       String(row[7])
    });
  }
  Logger.log('[getSchedules_] sid=' + session.sid + ' count=' + schedules.length);
  return { schedules: schedules };
}

function saveSchedule_(session, sched) {
  var sheet = getScheduleSheet_();
  if (!sheet) return { error: 'スケジュール設定シートが見つかりません' };

  var row = [
    session.sid,
    sched.manageNumber || '',
    sched.timing || 'weekly',
    sched.weekday !== undefined && sched.weekday !== '' ? Number(sched.weekday) : '',
    sched.month   !== undefined && sched.month   !== '' ? Number(sched.month)   : '',
    sched.date    !== undefined && sched.date    !== '' ? Number(sched.date)    : '',
    sched.hour    !== undefined ? Number(sched.hour) : 0,
    sched.ltName  || ''
  ];

  if (sched.index && sched.index > 0) {
    // 更新: 既存行を上書き（sidが一致することを確認）
    var existing = sheet.getRange(sched.index + 1, 1, 1, 1).getValue();
    if (String(existing).trim() !== session.sid) {
      return { error: '他店舗のスケジュールは編集できません' };
    }
    sheet.getRange(sched.index + 1, 1, 1, 8).setValues([row]);
    Logger.log('[saveSchedule_] updated row=' + (sched.index + 1));
  } else {
    // 新規追加
    sheet.appendRow(row);
    Logger.log('[saveSchedule_] appended');
  }
  return { success: true };
}

function deleteSchedule_(session, index) {
  var sheet = getScheduleSheet_();
  if (!sheet) return { error: 'スケジュール設定シートが見つかりません' };
  var existing = sheet.getRange(index + 1, 1, 1, 1).getValue();
  if (String(existing).trim() !== session.sid) {
    return { error: '他店舗のスケジュールは削除できません' };
  }
  sheet.deleteRow(index + 1);
  Logger.log('[deleteSchedule_] deleted row=' + (index + 1));
  return { success: true };
}

// ────────────────────────────────────────
// 商品グループ CRUD
// 商品グループシート列: A=groupName B=sid C=manageNumbers(カンマ区切り)
// ────────────────────────────────────────

var GROUP_SHEET_NAME_ = '商品グループ';

function getGroupSheet_() {
  var ss = SpreadsheetApp.openById(SCHED_SHEET_ID_);
  return ss.getSheetByName(GROUP_SHEET_NAME_);
}

function getGroups_(session) {
  var sheet = getGroupSheet_();
  if (!sheet) return { groups: [] };
  var data = sheet.getDataRange().getValues();
  var groups = [];
  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    if (String(row[1]).trim() !== session.sid) continue;
    var nums = String(row[2]).split(',').map(function(s) { return s.trim(); }).filter(Boolean);
    groups.push({
      index:         i,
      groupName:     String(row[0]).trim(),
      sid:           String(row[1]).trim(),
      manageNumbers: nums
    });
  }
  Logger.log('[getGroups_] sid=' + session.sid + ' count=' + groups.length);
  return { groups: groups };
}

function saveGroup_(session, grp) {
  var sheet = getGroupSheet_();
  if (!sheet) return { error: '商品グループシートが見つかりません' };
  if (!grp.groupName) return { error: 'groupName は必須です' };

  var nums = Array.isArray(grp.manageNumbers)
    ? grp.manageNumbers
    : String(grp.manageNumbers || '').split(/[,\s\n]+/).map(function(s){ return s.trim(); }).filter(Boolean);

  var row = [grp.groupName, session.sid, nums.join(',')];

  if (grp.index && grp.index > 0) {
    var existing = sheet.getRange(grp.index + 1, 2, 1, 1).getValue();
    if (String(existing).trim() !== session.sid) {
      return { error: '他店舗のグループは編集できません' };
    }
    sheet.getRange(grp.index + 1, 1, 1, 3).setValues([row]);
    Logger.log('[saveGroup_] updated row=' + (grp.index + 1));
  } else {
    sheet.appendRow(row);
    Logger.log('[saveGroup_] appended: ' + grp.groupName);
  }
  return { success: true };
}

function deleteGroup_(session, index) {
  var sheet = getGroupSheet_();
  if (!sheet) return { error: '商品グループシートが見つかりません' };
  var existing = sheet.getRange(index + 1, 2, 1, 1).getValue();
  if (String(existing).trim() !== session.sid) {
    return { error: '他店舗のグループは削除できません' };
  }
  sheet.deleteRow(index + 1);
  Logger.log('[deleteGroup_] deleted row=' + (index + 1));
  return { success: true };
}
