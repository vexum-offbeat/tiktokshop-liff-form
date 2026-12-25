/**
 * TikToker商品サンプル発送依頼 & リマインド自動化システム
 * Google Apps Script (GAS) バックエンド
 * v2.1 - 承認制ワークフロー / 配送シート廃止 / リマインド予定日を承認待ちシートで管理
 */

// ====================================================================
// スクリプトプロパティ一覧（GASの「プロジェクトの設定」から確認・編集）
//
// プロパティ名               説明                           デフォルト値
// SPREADSHEET_ID          スプレッドシートのID             （必須）
// LINE_CHANNEL_TOKEN      LINEチャネルアクセストークン      （必須）
// LIFF_ID                 LINE DevelopersのLIFF ID         （必須）
// AFFILIATE_URL           アフィリエイトリンク              （任意）
// SHEET_NAME_PENDING      承認待ちシートのタブ名            承認待ちシート
// SHEET_NAME_ADDRESS      住所一覧シートのタブ名            クリエイター・代理店サンプルリスト
// SHEET_NAME_SHOP_MASTER  店舗マスタのタブ名               店舗発送依頼先情報
// REMINDER_DAYS           承認から初回リマインドまでの日数  5
// AFFILIATE_REMINDER_INTERVAL_DAYS  2回目以降の間隔（日）    7
// AFFILIATE_REMINDER_MAX_SENDS      初回を含む送信上限       1（2・3回目はいったん停止）
// ====================================================================

function getConfig_() {
  const props = PropertiesService.getScriptProperties();
  return {
    SPREADSHEET_ID:            props.getProperty("SPREADSHEET_ID")         || "10v-c76tg20i5sSzIM6T7-QQ7kTNLPiNOZhvF0A8NDVg",
    SHEET_NAME_PENDING:        props.getProperty("SHEET_NAME_PENDING")     || "\u627f\u8a8d\u5f85\u3061\u30b7\u30fc\u30c8",
    SHEET_NAME_ADDRESS:        props.getProperty("SHEET_NAME_ADDRESS")     || "\u30af\u30ea\u30a8\u30a4\u30bf\u30fc\u30fb\u4ee3\u7406\u5e97\u30b5\u30f3\u30d7\u30eb\u30ea\u30b9\u30c8",
    SHEET_NAME_SHOP_MASTER:    props.getProperty("SHEET_NAME_SHOP_MASTER") || "\u5e97\u8217\u767a\u9001\u4f9d\u983c\u5148\u60c5\u5831",
    AFFILIATE_INFO_TEXT:       props.getProperty("AFFILIATE_URL")          || "",
    REMINDER_DAYS:             positiveReminderSetting_(props.getProperty("REMINDER_DAYS"), 5),
    AFFILIATE_REMINDER_INTERVAL_DAYS: positiveReminderSetting_(props.getProperty("AFFILIATE_REMINDER_INTERVAL_DAYS"), 7),
    AFFILIATE_REMINDER_MAX_SENDS: positiveReminderSetting_(props.getProperty("AFFILIATE_REMINDER_MAX_SENDS"), 1)
  };
}

/**
 * スクリプトプロパティに初期値を一括登録する
 * GASエディタで「initializeScriptProperties」を1回だけ実行すればOK
 * すでに設定済みのプロパティは上書きしません
 */
function initializeScriptProperties() {
  requireManagementSheet_();
  const props   = PropertiesService.getScriptProperties();
  const current = props.getProperties();

  const defaults = {
    "SPREADSHEET_ID":        "10v-c76tg20i5sSzIM6T7-QQ7kTNLPiNOZhvF0A8NDVg",
    "LINE_CHANNEL_TOKEN":    "",
    "LIFF_ID":               "",
    "AFFILIATE_URL":         "",
    "SHEET_NAME_PENDING":    "\u627f\u8a8d\u5f85\u3061\u30b7\u30fc\u30c8",
    "SHEET_NAME_ADDRESS":    "\u30af\u30ea\u30a8\u30a4\u30bf\u30fc\u30fb\u4ee3\u7406\u5e97\u30b5\u30f3\u30d7\u30eb\u30ea\u30b9\u30c8",
    "SHEET_NAME_SHOP_MASTER":"\u5e97\u8217\u767a\u9001\u4f9d\u983c\u5148\u60c5\u5831",
    "REMINDER_DAYS":         "5",
    "AFFILIATE_REMINDER_INTERVAL_DAYS": "7",
    "AFFILIATE_REMINDER_MAX_SENDS": "1"
  };

  const toSet = {}, skipped = [], added = [];
  Object.keys(defaults).forEach(key => {
    if (current[key] !== undefined && current[key] !== "") {
      skipped.push(key + " = " + current[key]);
    } else {
      toSet[key] = defaults[key];
      added.push(key + " = " + defaults[key]);
    }
  });

  if (Object.keys(toSet).length > 0) props.setProperties(toSet);

  Logger.log("=== initializeScriptProperties ===");
  Logger.log("[\u767b\u9332\u6e08\u30fb\u30b9\u30ad\u30c3\u30d7]\n" + (skipped.length ? skipped.join("\n") : "\u306a\u3057"));
  Logger.log("[\u65b0\u898f\u8ffd\u52a0]\n" + (added.length ? added.join("\n") : "\u306a\u3057"));
  Logger.log("\u5b8c\u4e86\uff01GAS\u306e\u300c\u30d7\u30ed\u30b8\u30a7\u30af\u30c8\u306e\u8a2d\u5b9a > \u30b9\u30af\u30ea\u30d7\u30c8\u30d7\u30ed\u30d1\u30c6\u30a3\u300d\u3067\u5185\u5bb9\u3092\u78ba\u8a8d\u30fb\u7de8\u96c6\u3067\u304d\u307e\u3059\u3002");
}

// 管理シートに紐づくメニュー・ダイアログ専用。WebアプリではUIを取得できない。
// 実行者をメール一覧で管理せず、コンテナの編集権限を使う。openByIdで代用しない。
function requireManagementSheet_() {
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (!active || active.getId() !== getConfig_().SPREADSHEET_ID.trim() || !SpreadsheetApp.getUi()) {
    throw new Error("管理用スプレッドシートから操作してください。");
  }
  return active;
}

function getSpreadsheet_() {
  const cfg = getConfig_();
  if (cfg.SPREADSHEET_ID && cfg.SPREADSHEET_ID.trim()) {
    try { return SpreadsheetApp.openById(cfg.SPREADSHEET_ID.trim()); }
    catch (e) { Logger.log("openById failed: " + e.toString()); }
  }
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;
  throw new Error(
    "\u30b9\u30d7\u30ec\u30c3\u30c9\u30b7\u30fc\u30c8\u3092\u958b\u3051\u307e\u305b\u3093\u3067\u3057\u305f\u3002" +
    "GAS\u306e\u300c\u30d7\u30ed\u30b8\u30a7\u30af\u30c8\u306e\u8a2d\u5b9a > \u30b9\u30af\u30ea\u30d7\u30c8\u30d7\u30ed\u30d1\u30c6\u30a3\u300d\u3067" +
    "SPREADSHEET_ID\u3092\u8a2d\u5b9a\u3057\u3066\u304f\u3060\u3055\u3044\u3002" +
    "\u73fe\u5728\u306eID: " + (getConfig_().SPREADSHEET_ID || "\u672a\u8a2d\u5b9a")
  );
}

// =============================================
// LIFF\u30d5\u30a9\u30fc\u30e0\u8868\u793a\u30fb\u9001\u4fe1\u51e6\u7406
// =============================================

function doGet(e) {
  if (e && e.parameter && e.parameter.action === "brands") {
    return createJsonResponse_(getBrandList_());
  }
  const liffId = PropertiesService.getScriptProperties().getProperty("LIFF_ID") || "";
  const brandList = getBrandList_();
  const html = HtmlService.createHtmlOutputFromFile("index")
    .setTitle("\u5546\u54c1\u30b5\u30f3\u30d7\u30eb\u767a\u9001\u30fb\u7d39\u4ecb\u53d7\u4ed8\u30d5\u30a9\u30fc\u30e0")
    .addMetaTag("viewport", "width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  html.setContent(html.getContent()
    .replace("__LIFF_ID__", liffId)
    .replace("__BRAND_LIST_JSON__", JSON.stringify(brandList))
  );
  return html;
}

function canonicalTikTokProductUrl_(value) {
  const text = String(value || "").trim();
  if (/[\s\\]/.test(text)) return "";
  const standard = text.match(/^https:\/\/(?:www\.|shop\.)?tiktok\.com\/view\/product\/(\d{10,25})\/?(?:[?#].*)?$/i);
  const pdp = text.match(/^https:\/\/shop\.tiktok\.com\/(?:jp\/)?pdp\/(?:[^/?#]+\/)?(\d{10,25})\/?(?:[?#].*)?$/i);
  const match = standard || pdp;
  return match ? "https://shop.tiktok.com/view/product/" + match[1] + "?region=JP" : "";
}

function affiliateTikTokUrl_(value) {
  const text = String(value || "").trim();
  if (text.length > 2000 || /[\s\\]/.test(text)) return "";
  const sharedUrl = /^https:\/\/(?:(?:affiliate(?:-[a-z]{2})?\.tiktok\.com\/api\/v1\/share\/)|(?:(?:vt|vm)\.tiktok\.com\/)|(?:(?:www\.)?tiktok\.com\/t\/))[a-z0-9_-]+\/?(?:[?#].*)?$/i;
  return sharedUrl.test(text) ? text : "";
}

function resolveTikTokProductLink_(value) {
  const url = canonicalTikTokProductUrl_(value);
  const affiliateUrl = affiliateTikTokUrl_(value);
  if (url || !affiliateUrl) return { url, affiliateUrl };

  const visited = new Set();
  let current = affiliateUrl.split("#")[0];
  try {
    while (current && !visited.has(current) && visited.size < 5) {
      visited.add(current);
      const response = UrlFetchApp.fetch(current, {
        followRedirects: false,
        muteHttpExceptions: true,
        timeoutSeconds: 8
      });
      const status = response.getResponseCode();
      if (![301, 302, 303, 307, 308].includes(status)) break;
      const headers = response.getAllHeaders();
      const locationKey = Object.keys(headers).find(key => key.toLowerCase() === "location");
      const header = headers[locationKey];
      let location = String(Array.isArray(header) ? header[0] : header || "").trim();
      if (location.startsWith("//")) {
        location = "https:" + location;
      } else if (location.startsWith("/")) {
        location = current.match(/^https:\/\/[^/]+/i)[0] + location;
      }
      if (/^snssdk\d+:\/\/lynxview\?/i.test(location)) {
        const match = location.match(/[?&]product_url=([^&#]+)/i);
        location = match ? decodeURIComponent(match[1]) : "";
      }
      const productUrl = canonicalTikTokProductUrl_(location);
      if (productUrl) return { url: productUrl, affiliateUrl };
      current = affiliateTikTokUrl_(location).split("#")[0];
    }
  } catch (err) {
    Logger.log("TikTokの商品リンク変換に失敗しました。");
  }
  return { url: "", affiliateUrl };
}

function manufacturerText_(value) {
  // 商品リンクは別欄から設定するため、共有URLを貼り付けられる自由入力欄はテキストだけにする。
  return String(value || "")
    .replace(/(?:https?:\/\/|(?:[a-z0-9-]+\.)*tiktok\.com(?=[/:?#]|$))[^\s<>"'、。！？（）]*/gi, "")
    .trim();
}

function sheetLiteral_(value) {
  return typeof value === "string" && /^\s*=/.test(value) ? "'" + value : value;
}

function submitShippingRequest(data) { return processRequestData_(data); }

// LINEの発行元と有効期限を検証し、本人のユーザーIDだけを使う。
function verifiedLineUserId_(token) {
  if (typeof token !== "string" || !token) return null;
  const verified = UrlFetchApp.fetch("https://api.line.me/oauth2/v2.1/verify?access_token=" +
    encodeURIComponent(token), { muteHttpExceptions: true });
  if (verified.getResponseCode() !== 200) return null;
  const info = JSON.parse(verified.getContentText());
  if (String(info.client_id) !== "2013216767" || !(info.expires_in > 0)) return null;
  const profile = UrlFetchApp.fetch("https://api.line.me/v2/profile", {
    headers: { Authorization: "Bearer " + token }, muteHttpExceptions: true
  });
  if (profile.getResponseCode() !== 200) return null;
  const userId = JSON.parse(profile.getContentText()).userId;
  if (!/^U[0-9a-f]{32}$/i.test(userId)) return null;
  return userId;
}

function checkDeliveryStatus(data) {
  try {
    const token = data.accessToken;
    if (!normalizeCreatorIdKey_(data.creatorId) ||
        !normalizeCreatorNameKey_(data.realName)) return { success: false };
    const userId = verifiedLineUserId_(token);
    if (!userId) return { success: false };
    const identity = { creatorId: data.creatorId, realName: data.realName, userId };
    const record = readDeliveryRecord_(getSpreadsheet_(), identity);
    return { success: true, registered: resolveDeliveryStatus_(record, identity).success };
  } catch (error) {
    return { success: false };
  }
}

function readDeliveryRecord_(ss, data) {
  const sheet = getAddressSheet_(ss);
  if (!sheet) throw new Error("住所管理シートが見つかりません。担当者にご連絡ください。");

  const values = sheet.getDataRange().getDisplayValues();
  const cols = readAddressSheetColumns_(values[0] || []);
  const requiredColumns = [cols.idCol, cols.nameCol, cols.postalCol, cols.addressCol, cols.phoneCol, cols.lineIdCol];
  if (requiredColumns.some(column => column < 0)) {
    throw new Error("住所管理シートの見出し（ID・氏名・郵便番号・住所・電話番号・LINEID）を確認してください。");
  }

  const matches = findLinkedAddressRows_(values, cols, data.creatorId, data.userId);
  if (matches.length > 1) {
    throw new Error("同じLINEアカウントとクリエイターIDで住所の登録が重複しています。担当者にご連絡ください。");
  }
  const existingRow = matches.length ? values[matches[0] - 1] : null;

  return { sheet, values, cols, matches, existingRow };
}

function resolveDeliveryStatus_({ values, cols, existingRow }, data) {
  if (existingRow && String(existingRow[cols.addressCol] || "").trim()) {
    return { success: true, status: "変更なし（LINE確認済）" };
  }
  if (!existingRow) {
    // 新しいLINE IDに未紐付けの既存住所は、IDと氏名が一意に一致する場合だけ参照する。
    // 住所変更やLINE IDの上書きは行わない。
    const existingMatches = findExistingAddressRows_(values, cols, data.creatorId, data.realName);
    if (existingMatches.length === 1 && String(values[existingMatches[0] - 1][cols.addressCol] || "").trim()) {
      return { success: true, status: "変更なし（既存住所）" };
    }
  }
  return {
    success: false,
    code: "ADDRESS_REQUIRED",
    message: "登録済みのお届け先を一意に確認できませんでした。今回のお届け先を入力してください。"
  };
}

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    if (data?.action === "checkDeliveryStatus") return createJsonResponse_(checkDeliveryStatus(data));
    return createJsonResponse_(processRequestData_(data));
  } catch (err) {
    Logger.log("doPost: invalid request");
    return createJsonResponse_({ success: false, message: "申請データを読み取れませんでした。フォームを開き直してください。" });
  }
}

// =============================================
// \u30d5\u30a9\u30fc\u30e0\u9001\u4fe1\u51e6\u7406\uff08\u30af\u30ea\u30a8\u30a4\u30bf\u30fcDB + \u627f\u8a8d\u5f85\u3061\u30b7\u30fc\u30c8\u306b\u66f8\u304f\u3060\u3051\uff09
// =============================================

function processRequestData_(data) {
  try {
    if (!data || typeof data !== "object" || Array.isArray(data)) {
      throw new Error("申請データの形式が正しくありません。");
    }
    data.userId = typeof data.userId === "string" ? data.userId.trim() : "";
    if (!/^U[0-9a-f]{32}$/i.test(data.userId)) {
      throw new Error("LINEのユーザー情報を確認できませんでした。フォームを開き直して再度お試しください。");
    }

    data.creatorId = typeof data.creatorId === "string" ? data.creatorId.trim() : "";
    data.realName = typeof data.realName === "string" ? data.realName.trim() : "";
    if (!normalizeCreatorIdKey_(data.creatorId) || !data.realName) {
      throw new Error("クリエイターIDと氏名を入力してください。");
    }
    if (typeof data.addressConfirmed !== "boolean") {
      throw new Error("お届け先を選んでください。");
    }
    const addressFields = ["postalCode", "address", "phone"];
    for (const field of addressFields) {
      data[field] = !data.addressConfirmed && typeof data[field] === "string" ? data[field].trim() : "";
    }
    const suppliedAddress = addressFields.filter(field => data[field]);
    if (suppliedAddress.length > 0 && suppliedAddress.length !== addressFields.length) {
      throw new Error("郵便番号・住所・電話番号をすべて入力してください。");
    }

    // 旧フォームの住所確認通知は、確認したLINE本人にだけ送る。
    const needsAddressMessage = !data.addressConfirmed && !data.address;
    if (needsAddressMessage) {
      try {
        if (verifiedLineUserId_(data.accessToken) !== data.userId) return { success: false, message: "LINEの本人確認ができませんでした。フォームを開き直してください。" };
      } catch (error) {
        return { success: false, message: "LINEの本人確認に失敗しました。時間をおいて再度お試しください。" };
      }
    }
    const ss = getSpreadsheet_();

    const shopInfo = resolveShopInfo_(ss, data.groupId);
    data.shopName          = shopInfo.shopName;
    data.groupName         = shopInfo.groupName || "";
    data.shopNotifyGroupId = shopInfo.notifyGroupId;
    data.shopSheetUrl      = shopInfo.shopSheetUrl;

    const requestId = "REQ-" + Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyyMMdd-HHmmss")
                      + "-" + Math.floor(Math.random() * 1000);
    data.requestId = requestId;

    const submittedProducts = Array.isArray(data.products) && data.products.length ? data.products : [{
      name: data.productName || "指定なし",
      url: data.productUrl || "",
      brand: data.shopName,
      variation: data.productVariation || data.productColor,
      details: data.productDetails
    }];
    const resolvedLinks = new Map();
    data.products = submittedProducts.map(product => {
      const suppliedUrl = String(product.url || "").trim();
      if (!resolvedLinks.has(suppliedUrl)) resolvedLinks.set(suppliedUrl, resolveTikTokProductLink_(suppliedUrl));
      return { ...product, ...resolvedLinks.get(suppliedUrl) };
    });

    const pendingLock = LockService.getScriptLock();
    pendingLock.waitLock(10000);
    try {
      const addressResult = syncCreatorAddressSheet_(ss, data);
      if (!addressResult.success) return addressResult;
      appendPendingRecords_(ss, data, addressResult.status);
      SpreadsheetApp.flush();
    } finally {
      pendingLock.releaseLock();
    }

    // フォームに住所入力がない未確認案件のみ、フォーム送信直後にクリエイターへLINE自動送信
    if (needsAddressMessage) {
      const targetId = String(data.userId || "").trim();
      if (/^U[0-9a-f]{32}$/i.test(targetId)) {
        const addrRequestMsg =
          "\u4f4f\u6240\u5909\u66f4\u306e\u3054\u9023\u7d61\u3042\u308a\u304c\u3068\u3046\u3054\u3056\u3044\u307e\u3059\u3002\n" +
          "\u6050\u308c\u5165\u308a\u307e\u3059\u304c\u3001\u304a\u5c4a\u3051\u5148\u306e\u3054\u4f4f\u6240\u3092\u3053\u3061\u3089\u306e\u30c1\u30e3\u30c3\u30c8\u306b\u3054\u8a18\u5165\u304f\u3060\u3055\u3044\u3002";
        pushLineMessage_(targetId, addrRequestMsg);
        Logger.log("Address request sent to: " + targetId);
      } else {
        Logger.log("Address request skipped: No valid individual LINE user ID");
      }
    }

    return {
      success: true,
      shopName: data.shopName,
      action: "pending_approval",
      message: "\u7533\u8acb\u3092\u53d7\u3051\u4ed8\u3051\u307e\u3057\u305f\uff01\u62c5\u5f53\u8005\u304c\u78ba\u8a8d\u5f8c\u3001\u767a\u9001\u624b\u914d\u3044\u3044\u305f\u3057\u307e\u3059\u3002"
    };

  } catch (err) {
    Logger.log("Process Error: " + err.toString());
    return { success: false, message: err.toString() };
  }
}

// =============================================
// \u627f\u8a8d\u30c1\u30a7\u30c3\u30af\u6642\u306b\u5373\u6642\u8d77\u52d5\uff08\u30a4\u30f3\u30b9\u30c8\u30fc\u30eb\u53ef\u80fd\u30c8\u30ea\u30ac\u30fc\uff09
// =============================================

/**
 * onApprovalEdit は廃止しました。
 * 承認は「発送システム」メニューから行ってください。
 */
function onApprovalEdit(e) {
  // 旧チェックボックストリガー方式は廃止。何もしない。
}

// 受付日時、確認項目、承認、処理結果、内部管理項目の順。値は見出しと列幅。
const PENDING_FIELDS = {
  recvAt: ["受付日時", 140],
  shopName: ["店舗名", 130],
  creatorId: ["クリエイターID", 130],
  realName: ["氏名", 110],
  addrCheck: ["住所確認", 100],
  prodName: ["商品名", 190],
  prodVar: ["希望バリエーション", 130],
  prodDetail: ["商品詳細・ご要望", 180],
  approval: ["✅承認", 70],
  status: ["ステータス", 110],
  approvedAt: ["承認日時", 140],
  shopUrl: ["発送シートURL", 150],
  prodUrl: ["商品リンク", 160],
  remindDate: ["次回リマインド予定日", 120],
  remindSent: ["リマインド状態", 140],
  affiliateUrl: ["アフィリエイトリンク（社内用）", 240],
  remindCount: ["リマインド送信回数", 140],
  remindAttempt: ["LINE送信試行", 120],
  userId: ["LINE_USER_ID", 100],
  groupId: ["LINE_GROUP_ID", 100],
  reqId: ["管理番号", 190]
};
const PENDING_ORDER = Object.keys(PENDING_FIELDS);
const PENDING_TEXT_FIELDS = [
  "shopName", "creatorId", "realName", "addrCheck", "prodName", "prodVar", "prodDetail",
  "status", "shopUrl", "prodUrl", "remindSent", "affiliateUrl", "remindAttempt",
  "userId", "groupId", "reqId"
];
const PREVIOUS_PENDING_ORDER = PENDING_ORDER.filter(key => key !== "prodUrl")
  .flatMap(key => key === "prodName" ? [key, "prodUrl"] : [key]);
const PENDING_RECEIPT_DATE_FORMAT = "MM/dd";
const LEGACY_PENDING_ORDER = [
  "recvAt", "reqId", "shopName", "creatorId", "realName", "addrCheck", "prodName",
  "prodUrl", "prodVar", "prodDetail", "userId", "groupId", "approval", "approvedAt",
  "status", "shopUrl", "remindDate", "remindSent", "affiliateUrl", "remindCount", "remindAttempt"
];
const PENDING_FIELDS_BY_HEADER = new Map(PENDING_ORDER.map(key => [PENDING_FIELDS[key][0], key]));

function readPendingLayout_(sheet, allowPartialMigration = false) {
  const width = PENDING_ORDER.length;
  const values = sheet.getRange(1, 1, 1, Math.min(width, sheet.getMaxColumns())).getValues()[0];
  const headers = Array.from({ length: width }, (_, index) => String(values[index] ?? "").trim());
  const keys = headers.map(header => PENDING_FIELDS_BY_HEADER.get(header));
  let order = [PENDING_ORDER, PREVIOUS_PENDING_ORDER, LEGACY_PENDING_ORDER].find(candidate =>
    headers.every((header, index) => !header || keys[index] === candidate[index])
  );
  if (!order && allowPartialMigration && keys.every(Boolean) && new Set(keys).size === width) {
    order = keys;
  }
  if (!order) {
    throw new Error("承認待ちシートの見出しが想定と異なります。既存の列を確認してください。");
  }
  return { order, headers, columns: Object.fromEntries(order.map((key, index) => [key, index + 1])) };
}

function ensurePendingHeaders_(sheet, order, headers = []) {
  const existing = sheet.getMaxColumns();
  if (existing < order.length) sheet.insertColumnsAfter(existing, order.length - existing);
  if (order.some((key, index) => !headers[index])) {
    sheet.getRange(1, 1, 1, order.length).setValues([order.map(key => PENDING_FIELDS[key][0])]);
  }
}

/** 入力文字列を数値や日付へ自動変換させないよう、書き込む行だけ先に書式設定する。 */
function formatPendingTextFields_(sheet, columns, startRow, rowCount) {
  const ranges = PENDING_TEXT_FIELDS.map(key =>
    sheet.getRange(startRow, columns[key], rowCount, 1).getA1Notation()
  );
  sheet.getRangeList(ranges).setNumberFormat("@");
}

/** 公開中の受付を更新した後に実行する、既存シートの列移行。 */
function migratePendingColumns() {
  requireManagementSheet_();
  const sheet = getSpreadsheet_().getSheetByName(getConfig_().SHEET_NAME_PENDING);
  if (!sheet) throw new Error("承認待ちシートが見つかりません。");
  migratePendingSheet_(sheet);
}

function migratePendingSheet_(sheet) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const layout = readPendingLayout_(sheet, true);
    ensurePendingHeaders_(sheet, layout.order, layout.headers);
    const currentOrder = layout.order.slice();
    PENDING_ORDER.forEach((key, index) => {
      const source = currentOrder.indexOf(key);
      if (source === index) return;
      sheet.moveColumns(sheet.getRange(1, source + 1), index + 1);
      currentOrder.splice(source, 1);
      currentOrder.splice(index, 0, key);
    });
    formatPendingReceiptDates_(sheet, PENDING_ORDER.indexOf("recvAt") + 1);
  } finally {
    try {
      SpreadsheetApp.flush();
    } finally {
      lock.releaseLock();
    }
  }
}

/** 旧形式の受付日時も、年月日と時刻を保持したまま日付の書式を適用する。 */
function formatPendingReceiptDates_(sheet, column) {
  const count = sheet.getLastRow() - 1;
  if (count < 1) return;

  const range = sheet.getRange(2, column, count, 1);
  const values = range.getValues();
  const formulas = range.getFormulas();
  let start = 0;
  let dates = [];
  const dateTimeFormat = "yyyy/MM/dd HH:mm";

  values.concat([[""]]).forEach(([value], index) => {
    const legacy = !formulas[index]?.[0] && typeof value === "string"
      ? /^(\d{4})\/(\d{2})\/(\d{2}) (\d{2}:\d{2})$/.exec(value)
      : null;
    const date = legacy ? new Date(legacy[1] + "-" + legacy[2] + "-" + legacy[3] + "T" + legacy[4] + ":00+09:00") : null;
    if (date && !isNaN(date.getTime()) && Utilities.formatDate(date, "Asia/Tokyo", dateTimeFormat) === value) {
      if (!dates.length) start = index + 2;
      dates.push([date]);
    } else if (dates.length) {
      sheet.getRange(start, column, dates.length, 1).setValues(dates);
      dates = [];
    }
  });

  range.setNumberFormat(PENDING_RECEIPT_DATE_FORMAT);
}

/**
 * 承認処理の本体。住所が確定した後に呼ばれる。
 * 各行の店舗名を「店舗発送依頼先情報」タブで照合し、
 * G列の直接入力URLを優先して、外部スプレッドシートへ転記する。
 * @param {Spreadsheet} ss
 * @param {Sheet} pendingSheet
 * @param {string} requestId
 * @param {{address: string, postalCode?: string, phone?: string}|string} selectedAddress 確定した発送先
 * @returns {{ success: boolean, message: string }}
 */
function executeApproval_(ss, pendingSheet, requestId, selectedAddress, selectedRows) {
  const cfg  = getConfig_();
  const destination = typeof selectedAddress === "string" ? { address: selectedAddress } : selectedAddress || {};
  const lock = LockService.getScriptLock();
  try { lock.waitLock(10000); }
  catch (e) { return { success: false, message: "ロック取得に失敗しました。もう一度試してください。" }; }

  try {
    const layout = readPendingLayout_(pendingSheet);
    ensurePendingHeaders_(pendingSheet, layout.order, layout.headers);
    const columns = layout.columns;
    const allData = pendingSheet.getDataRange().getValues();

    // 確認画面の対象をロック取得後に照合し、完了済みや処理中の行は転記しない。
    const selection = selectedRows && new Map(selectedRows.map(row => [row.rowIndex, row]));
    const targetRows = [];
    const skippedRows = [];
    for (let i = 1; i < allData.length; i++) {
      const row = allData[i];
      if (String(row[columns.reqId - 1] || "") !== requestId) continue;
      const selected = selection?.get(i + 1);
      if (selection && selected?.key !== approvalRowKey_(row, columns)) continue;

      const status = String(row[columns.status - 1] || "").trim();
      if (isApprovedPendingStatus_(status) || status === "処理中...") {
        if (selection) skippedRows.push((i + 1) + "行目　" + status);
        continue;
      }
      if (selected?.requiresCheck && row[columns.approval - 1] !== true) continue;
      targetRows.push({ rowIndex: i + 1, rowData: row });
    }

    if (selection && targetRows.length + skippedRows.length !== selection.size) {
      return { success: false, message: "確認画面の表示後に対象行が更新されました。チェックと行の内容を確認し、もう一度承認してください。" };
    }

    const skippedMessage = skippedRows.length ? "\n\n今回の転記対象外\n" + skippedRows.join("\n") : "";
    if (!targetRows.length) {
      return { success: false, message: "新たに転記する行がありません。" + skippedMessage };
    }

    const unresolvedRows = [];
    targetRows.forEach(row => {
      const suppliedUrl = String(row.rowData[columns.prodUrl - 1] || "").trim();
      const storedAffiliate = affiliateTikTokUrl_(row.rowData[columns.affiliateUrl - 1]);
      const existingProductUrl = canonicalTikTokProductUrl_(suppliedUrl);
      const resolved = existingProductUrl
        ? { url: existingProductUrl, affiliateUrl: storedAffiliate }
        : resolveTikTokProductLink_(affiliateTikTokUrl_(suppliedUrl) || storedAffiliate);

      row.productUrl = resolved.url;
      if (resolved.affiliateUrl && resolved.affiliateUrl !== storedAffiliate) {
        pendingSheet.getRange(row.rowIndex, columns.affiliateUrl).setValue(resolved.affiliateUrl);
      }
      if (resolved.url || affiliateTikTokUrl_(suppliedUrl)) {
        pendingSheet.getRange(row.rowIndex, columns.prodUrl).setValue(resolved.url);
      }
      if (!row.productUrl) {
        updatePendingStatus_(pendingSheet, columns.status, row.rowIndex, "《要対応》商品リンク要確認");
        unresolvedRows.push(row.rowIndex);
      }
    });
    if (unresolvedRows.length) {
      return { success: false, message: "商品リンクを確認できないため転記を保留しました。承認待ちシートの「商品リンク」列にTikTok Shopの商品URLを入力して再承認してください。対象行: " + unresolvedRows.join(", ") };
    }

    // 転記前に、対象行の店舗名をマスタで照合して発送先を検証する。
    const missingBrands = [];
    const resolvedItems = targetRows.map(r => {
      const brandName = String(r.rowData[columns.shopName - 1] || "").trim();
      const shopInfo = resolveShopInfoByName_(ss, brandName);
      const url = shopInfo.shopSheetUrl || "";
      if (!shopInfo.found) {
        missingBrands.push({ rowIndex: r.rowIndex, brandName: brandName || "（未入力）", issue: shopInfo.issue });
      }
      return {
        row: r,
        brandName: brandName,
        sheetShopName: shopInfo.sheetShopName || brandName,
        shopSheetUrl: url
      };
    });

    if (missingBrands.length > 0) {
      missingBrands.forEach(m => updatePendingStatus_(pendingSheet, columns.status, m.rowIndex, "《要対応》" + m.issue));
      return {
        success: false,
        message: "発送先の店舗を特定できませんでした。\n" + missingBrands.map(m => m.rowIndex + "行目 " + m.brandName + "（" + m.issue + "）").join("\n")
      };
    }

    // 二重実行防止
    targetRows.forEach(r => updatePendingStatus_(pendingSheet, columns.status, r.rowIndex, "処理中..."));
    SpreadsheetApp.flush();

    // 同じ発送シートURL（シートなしの店舗はマスタ店舗名）ごとにグループ化
    const groupsMap = {};
    resolvedItems.forEach(item => {
      const key = item.shopSheetUrl ? "sheet:" + item.shopSheetUrl : "chat:" + (item.sheetShopName || item.brandName);
      if (!groupsMap[key]) groupsMap[key] = [];
      groupsMap[key].push(item);
    });

    const approvedAt      = Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyy/MM/dd HH:mm");
    const reminderDate    = new Date();
    reminderDate.setDate(reminderDate.getDate() + cfg.REMINDER_DAYS);
    const reminderDateStr = Utilities.formatDate(reminderDate, "Asia/Tokyo", "yyyy/MM/dd");

    const resultsSummary = [];
    const failedMessages = [];
    const shopNotifications = [];

    Object.keys(groupsMap).forEach(groupKey => {
      const groupItems = groupsMap[groupKey];
      const shopSheetUrl = groupItems[0].shopSheetUrl;
      const firstRow   = groupItems[0].row.rowData;

      const shopName  = manufacturerText_([...new Set(groupItems.map(it => it.brandName).filter(Boolean))].join(" / "));
      const creatorId = manufacturerText_(firstRow[columns.creatorId - 1]);
      const realName  = manufacturerText_(firstRow[columns.realName - 1]);

      const products = groupItems.map(it => ({
        name:      manufacturerText_(it.row.rowData[columns.prodName - 1]),
        url:       it.row.productUrl,
        variation: manufacturerText_(it.row.rowData[columns.prodVar - 1]),
        details:   manufacturerText_(it.row.rowData[columns.prodDetail - 1])
      }));

      const data = {
        creatorId, realName, address: manufacturerText_(destination.address),
        postalCode: manufacturerText_(destination.postalCode),
        phone: manufacturerText_(destination.phone),
        products,
        approvedAt: approvedAt  // 承認日時（yyyy/MM/dd HH:mm）
      };

      if (!shopSheetUrl) {
        groupItems.forEach(it => {
          const idx = it.row.rowIndex;
          pendingSheet.getRange(idx, columns.approvedAt).setValue(approvedAt);
          pendingSheet.getRange(idx, columns.shopUrl).setValue("");
          pendingSheet.getRange(idx, columns.remindDate).setValue(reminderDateStr);
          pendingSheet.getRange(idx, columns.remindSent).setValue("未");
          pendingSheet.getRange(idx, columns.approval).setValue(true);
          updatePendingStatus_(pendingSheet, columns.status, idx, "チャット依頼済");
        });
        SpreadsheetApp.flush();

        shopNotifications.push({
          shopName,
          shopSheetUrl: "",
          sheetTitle: "発送シートなし（チャット送信用）",
          directMessage: buildDirectShopRequestMessage_(data)
        });

        const approvedProducts = products.map(product => "商品　" + (product.name || "商品名未入力"));
        resultsSummary.push([
          "【" + shopName + "】",
          "発送シートなし（チャット送信用文面を作成）",
          ...approvedProducts
        ].join("\n"));
        Logger.log("executeApproval_: " + requestId + " / brand: " + shopName + " / chat-only / remind: " + reminderDateStr);
        return;
      }

      // 店舗外部発送シートへ転記
      const shopWriteRes = appendToShopExternalSheet_(shopSheetUrl, data);
      if (!shopWriteRes || !shopWriteRes.success) {
        const errMsg = shopWriteRes?.pendingStatus || "《要対応》店舗シート書き込み失敗（権限/URL確認）";
        groupItems.forEach(it => updatePendingStatus_(pendingSheet, columns.status, it.row.rowIndex, errMsg));
        const productNames = products.map(product => product.name || "商品名未入力");
        failedMessages.push([
          "【" + shopName + "】",
          productNames.join("、"),
          shopWriteRes ? shopWriteRes.error : "書き込み失敗"
        ].join("\n"));
        return;
      }

      // 承認日時・リマインド予定日・取得した発送シートURLを記録して「転記済」に更新
      groupItems.forEach(it => {
        const idx = it.row.rowIndex;
        pendingSheet.getRange(idx, columns.approvedAt).setValue(approvedAt);
        pendingSheet.getRange(idx, columns.shopUrl).setValue(shopSheetUrl);
        pendingSheet.getRange(idx, columns.remindDate).setValue(reminderDateStr);
        pendingSheet.getRange(idx, columns.remindSent).setValue("未");
        pendingSheet.getRange(idx, columns.approval).setValue(true);
        updatePendingStatus_(pendingSheet, columns.status, idx, "転記済");
      });
      SpreadsheetApp.flush();

      // 転記が完了した行だけ、店舗への手動送信用文面の対象にする。
      shopNotifications.push({
        shopName,
        shopSheetUrl: shopWriteRes.targetSheetUrl || shopSheetUrl,
        sheetTitle: shopWriteRes.sheetTitle,
        rowText: shopWriteRes.rowText,
        summaries: shopWriteRes.summaries
      });

      const writtenProducts = products.map((product, index) =>
        (shopWriteRes.startRow + index) + "行目　" + (product.name || "商品名未入力")
      );
      resultsSummary.push([
        "【" + shopName + "】",
        "ファイル　" + shopWriteRes.spreadsheetTitle,
        "タブ　" + shopWriteRes.sheetTitle,
        ...writtenProducts,
        "記入項目　" + shopWriteRes.writtenHeaders.join("、")
      ].join("\n"));
      Logger.log("executeApproval_: " + requestId + " / brand: " + shopName + " / shop: " + shopWriteRes.rowText + " / remind: " + reminderDateStr);
    });

    if (failedMessages.length > 0) {
      return {
        success: false,
        shopNotifications,
        message: "発送シートに書き込めなかった商品があります。\n\n" +
                 failedMessages.join("\n\n") +
                 (resultsSummary.length > 0 ? "\n\n処理できた内容\n" + resultsSummary.join("\n\n") : "") + skippedMessage
      };
    }

    return {
      success: true,
      shopNotifications,
      message: "承認処理が完了しました。\n\n" + resultsSummary.join("\n\n") +
               "\n\nお届け先　" + formatDeliveryAddress_(destination) + skippedMessage
    };

  } finally {
    try {
      SpreadsheetApp.flush();
    } finally {
      lock.releaseLock();
    }
  }
}

// processApprovedRequest_ は executeApproval_ に統合しました（後方互換のためエイリアスを残す）
function processApprovedRequest_(ss, pendingSheet, requestId) {
  Logger.log("processApprovedRequest_: このメソッドは廃止予定です。executeApproval_ を使ってください。");
}

// =============================================
// 承認待ちシートに書き込み（1商品1行）
// =============================================

function appendPendingRecords_(ss, data, addressStatus) {
  const cfg = getConfig_();
  let sheet = ss.getSheetByName(cfg.SHEET_NAME_PENDING);
  if (!sheet) {
    formatPendingSheet_();
    sheet = ss.getSheetByName(cfg.SHEET_NAME_PENDING);
  }

  const now = new Date();
  const layout = readPendingLayout_(sheet);
  ensurePendingHeaders_(sheet, layout.order, layout.headers);
  const columns = layout.columns;

  data.products.forEach(p => {
    let rowShopName = p.brand || data.shopName;
    let rowShopUrl  = data.shopSheetUrl || "";
    let rowGroupId  = data.shopNotifyGroupId || data.groupId || "";

    if (p.brand) {
      rowShopName = p.brand;
      const info = resolveShopInfoByName_(ss, p.brand);
      if (info) {
        if (info.shopSheetUrl)  rowShopUrl = info.shopSheetUrl;
        if (info.notifyGroupId) rowGroupId = info.notifyGroupId;
      }
    }

    const fields = {
      shopName: rowShopName,
      creatorId: data.creatorId,
      realName: data.realName,
      addrCheck: addressStatus,
      prodName: p.name,
      prodUrl: p.url || "",
      prodVar: p.variation || "-",
      prodDetail: p.details || "-",
      approval: false,
      status: p.url ? "受付中" : "《要対応》商品リンク要確認",
      shopUrl: rowShopUrl,
      affiliateUrl: p.affiliateUrl || "",
      recvAt: now,
      userId: data.userId || "",
      groupId: rowGroupId,
      reqId: data.requestId
    };
    const rowData = layout.order.map(key => sheetLiteral_(fields[key] ?? ""));
    const targetRow = findFirstEmptyRowInPending_(sheet, columns);
    if (targetRow > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), 1);
    formatPendingTextFields_(sheet, columns, targetRow, 1);
    // データ行削除後に見出しの白文字や背景が継承されても、通常のデータ行の書式に戻す。
    sheet.getRange(targetRow, 1, 1, rowData.length)
      .setBackground(null)
      .setFontColor("#1e293b")
      .setFontWeight("normal")
      .setValues([rowData]);
    sheet.getRange(targetRow, columns.recvAt).setNumberFormat(PENDING_RECEIPT_DATE_FORMAT);
    if (!p.url) updatePendingStatus_(sheet, columns.status, targetRow, fields.status);
    // 承認列のチェックボックスと書式を保証
    sheet.getRange(targetRow, columns.approval).setDataValidation(
      SpreadsheetApp.newDataValidation().requireCheckbox().build()
    );
  });
}

function findFirstEmptyRowInPending_(sheet, columns) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return 2;
  const times = sheet.getRange(1, columns.recvAt, lastRow, 1).getValues();
  const ids = sheet.getRange(1, columns.reqId, lastRow, 1).getValues();
  for (let index = 1; index < lastRow; index++) {
    if (!String(times[index][0] ?? "").trim() && !String(ids[index][0] ?? "").trim()) return index + 1;
  }
  return lastRow + 1;
}

function isApprovedPendingStatus_(statusText) {
  return statusText === "\u8ee2\u8a18\u6e08" || statusText === "\u30c1\u30e3\u30c3\u30c8\u4f9d\u983c\u6e08";
}

function updatePendingStatus_(sheet, statusColumn, rowIndex, statusText) {
  const cell = sheet.getRange(rowIndex, statusColumn);
  cell.setValue(statusText);
  if      (isApprovedPendingStatus_(statusText))                              cell.setBackground("#dcfce7").setFontColor("#166534").setFontWeight("bold");
  else if (statusText.includes("\u8981\u5bfe\u5fdc") || statusText.includes("\u5931\u6557")) cell.setBackground("#fef08a").setFontColor("#854d0e").setFontWeight("bold");
  else if (statusText === "\u51e6\u7406\u4e2d...")                           cell.setBackground("#e0f2fe").setFontColor("#0369a1").setFontWeight("normal");
  else                                                                        cell.setBackground("").setFontColor("").setFontWeight("normal");
}

/**
 * 承認待ちシートのデザイン・レイアウトを一括整形する関数
 * GASエディタで「formatPendingSheet」を実行すると、ヘッダー・列幅・交互の背景色などが即時適用されます
 */
function formatPendingSheet() {
  requireManagementSheet_();
  formatPendingSheet_();
}

function formatPendingSheet_() {
  const cfg = getConfig_();
  const ss  = getSpreadsheet_();
  let sheet = ss.getSheetByName(cfg.SHEET_NAME_PENDING);
  if (!sheet) {
    sheet = ss.insertSheet(cfg.SHEET_NAME_PENDING);
    ensurePendingHeaders_(sheet, PENDING_ORDER);
  }

  const layout = readPendingLayout_(sheet);
  ensurePendingHeaders_(sheet, layout.order, layout.headers);
  const columns = layout.columns;
  const headers = layout.order.map(key => PENDING_FIELDS[key][0]);
  // 1. 既存の有効データを行番号に関係なく救出（下のほうに飛んだデータも救済）
  const dataRangeBeforeFormatting = sheet.getDataRange();
  const allValues = dataRangeBeforeFormatting.getValues();
  const allDisplayValues = dataRangeBeforeFormatting.getDisplayValues();
  const validDataRows = [];
  for (let i = 1; i < allValues.length; i++) {
    const row = allValues[i];
    // 受付日時または管理番号が入っていれば有効データとみなす
    if (String(row[columns.recvAt - 1] ?? "").trim() || String(row[columns.reqId - 1] ?? "").trim()) {
      validDataRows.push(layout.order.map((key, col) => {
        const value = row[col] ?? "";
        // 以前に数値・日付へ変換された文字列項目は、現在の表示内容を残す。
        const text = PENDING_TEXT_FIELDS.includes(key) && typeof value !== "string"
          ? allDisplayValues[i][col] : value;
        return sheetLiteral_(text);
      }));
    }
  }

  // 2. 2行目以降をクリア（余計な空白行や飛び地を初期化）
  if (sheet.getMaxRows() > 1) {
    sheet.getRange(2, 1, sheet.getMaxRows() - 1, headers.length).clearContent().clearDataValidations();
  }

  // 3. 救出した有効データを2行目から隙間なくきれいに配置！
  if (validDataRows.length > 0) {
    formatPendingTextFields_(sheet, columns, 2, validDataRows.length);
    sheet.getRange(2, 1, validDataRows.length, headers.length).setValues(validDataRows);
    formatPendingReceiptDates_(sheet, columns.recvAt);
  }

  // 4. ヘッダー設定
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.setFrozenRows(1);
  sheet.setRowHeight(1, 38);

  const headerRange = sheet.getRange(1, 1, 1, headers.length);
  headerRange
    .setBackground("#1e293b")
    .setFontColor("#ffffff")
    .setFontWeight("bold")
    .setFontSize(10)
    .setHorizontalAlignment("center")
    .setVerticalAlignment("middle");

  // 5. 各列の幅（文字が見切れないよう最適化）
  layout.order.forEach(key => {
    sheet.setColumnWidth(columns[key], PENDING_FIELDS[key][1]);
  });

  // 6. データ行の高さと書式
  const targetRowCount = Math.max(validDataRows.length, 30);
  sheet.setRowHeights(2, targetRowCount, 32);
  sheet.getRange(2, 1, targetRowCount, headers.length).setVerticalAlignment("middle").setFontSize(10);

  ["recvAt", "reqId", "addrCheck", "userId", "groupId", "approval", "approvedAt",
    "status", "remindDate", "remindSent", "remindCount"].forEach(key => {
    sheet.getRange(2, columns[key], targetRowCount, 1).setHorizontalAlignment("center");
  });
  ["shopName", "creatorId", "realName", "prodName", "prodUrl", "prodVar", "prodDetail",
    "shopUrl", "affiliateUrl"].forEach(key => {
    sheet.getRange(2, columns[key], targetRowCount, 1).setHorizontalAlignment("left");
  });

  // 7. 有効データが存在する行にチェックボックスを設定
  if (validDataRows.length > 0) {
    sheet.getRange(2, columns.approval, validDataRows.length, 1).setDataValidation(
      SpreadsheetApp.newDataValidation().requireCheckbox().build()
    );
  }

  // 8. 交互の背景色（ゼブラストライプ）の適用
  sheet.getBandings().forEach(b => b.remove());
  const dataRange = sheet.getRange(1, 1, Math.max(validDataRows.length + 1, 10), headers.length);
  const banding = dataRange.applyRowBanding(SpreadsheetApp.BandingTheme.LIGHT_GREY);
  banding.setHeaderRowColor("#1e293b");
  banding.setFirstRowColor("#ffffff");
  banding.setSecondRowColor("#f8fafc");

  Logger.log("formatPendingSheet: 承認待ちシートの整形とデータ復元が完了しました！ 有効件数: " + validDataRows.length);
}

// =============================================
// \u30c8\u30ea\u30ac\u30fc\u767b\u9332\uff081\u56de\u3060\u3051\u5b9f\u884c\uff09
// =============================================

function setupApprovalTrigger() {
  requireManagementSheet_();
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === "onApprovalEdit") ScriptApp.deleteTrigger(t);
  });

  ScriptApp.newTrigger("onApprovalEdit")
    .forSpreadsheet(getSpreadsheet_())
    .onEdit()
    .create();

  Logger.log("setupApprovalTrigger: onApprovalEdit trigger registered successfully");
}

// =============================================
// \u767a\u9001\u4f9d\u983c\u304b\u30895\u65e5\u5f8c\u30ea\u30de\u30a4\u30f3\u30c9\uff08\u6bce\u65e5\u5b9a\u671f\u30c8\u30ea\u30ac\u30fc\uff09
// =============================================

/**
 * 承認待ちシートをスキャンし、リマインド予定日を過ぎた行のクリエイターへLINEリマインドを送信
 * GASのトリガーで毎日9〜10時に自動実行するよう設定する
 */
function positiveReminderSetting_(value, fallback) {
  const number = Number(value);
  return Number.isInteger(number) && number > 0 ? number : fallback;
}

function checkAndSendReminders(e) {
  // 既存の時間主導トリガー名を維持。外部から渡されたイベントの形だけでは許可しない。
  if (e && e.triggerUid) {
    const installed = ScriptApp.getProjectTriggers().some(trigger =>
      trigger.getHandlerFunction() === "checkAndSendReminders" &&
      trigger.getTriggerSource() === ScriptApp.TriggerSource.CLOCK &&
      trigger.getUniqueId() === String(e.triggerUid)
    );
    if (!installed) throw new Error("リマインドの実行元を確認できません。");
  } else {
    requireManagementSheet_();
  }
  return sendScheduledReminders_();
}

function sendScheduledReminders_() {
  const cfg = getConfig_();
  const sheet = getSpreadsheet_().getSheetByName(cfg.SHEET_NAME_PENDING);
  if (!sheet) return;

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return;
  try {
    const layout = readPendingLayout_(sheet);
    ensurePendingHeaders_(sheet, layout.order, layout.headers);
    const columns = layout.columns;
    const rows = sheet.getDataRange().getValues();
    const now = new Date();
    const today = Utilities.formatDate(now, "Asia/Tokyo", "yyyy/MM/dd");

    for (let index = 1; index < rows.length; index++) {
      const row = rows[index];
      const state = String(row[columns.remindSent - 1] || "");
      // 旧表示の括弧内も前回送信日であることを明示する。
      const oldScheduledState = /^次回送信予定 \((\d{2}\/\d{2})\)$/.exec(state);
      if (oldScheduledState) {
        sheet.getRange(index + 1, columns.remindSent).setValue("次回送信予定（前回送信：" + oldScheduledState[1] + "）");
      }
      const status = row[columns.status - 1];
      const due = row[columns.remindDate - 1];
      const userId = String(row[columns.userId - 1] || "").trim();
      if (!isApprovedPendingStatus_(status) || !due || !/^U[0-9a-f]{32}$/i.test(userId) ||
          state === "停止" || state === "送信結果要確認" || state.startsWith("送信済")) continue;

      const date = due instanceof Date ? due : new Date(due);
      if (Number.isNaN(date.getTime()) || today < Utilities.formatDate(date, "Asia/Tokyo", "yyyy/MM/dd")) continue;

      const productName = String(row[columns.prodName - 1] || "サンプル");
      const affiliateUrl = affiliateTikTokUrl_(row[columns.affiliateUrl - 1]) ||
        affiliateTikTokUrl_(row[columns.prodUrl - 1]);
      const count = Number(row[columns.remindCount - 1]) || 0;
      // 紹介後の重複送信を防ぐため、いったん初回リマインド（1回）のみ送信する。
      const maxSends = 1;
      if (count >= maxSends) continue;

      const link = affiliateUrl || cfg.AFFILIATE_INFO_TEXT;
      const introduction = count === 0
        ? "先日発送を手配したサンプル「" + productName + "」はお手元に届きましたでしょうか？"
        : "「" + productName + "」のご紹介について、リマインドです。";
      const remindText = "お世話になっております！\n" + introduction +
        "\n\nTikTokライブでのご紹介日程が決まりましたら、このチャットで教えていただけますと幸いです。" +
        (link ? "\n\nご紹介用のアフィリエイトリンク\n" + link : "");

      const rowIndex = index + 1;
      const attemptCell = sheet.getRange(rowIndex, columns.remindAttempt);
      const stateCell = sheet.getRange(rowIndex, columns.remindSent);
      const attempt = String(row[columns.remindAttempt - 1] || "");
      let [startedAt, retryKey] = attempt.split("|");
      if (retryKey && now.getTime() - Number(startedAt) >= 86400000) {
        stateCell.setValue("送信結果要確認");
        continue;
      }
      if (!retryKey) {
        retryKey = Utilities.getUuid();
        attemptCell.setValue(now.getTime() + "|" + retryKey);
        SpreadsheetApp.flush();
      }
      const statusCode = pushLineMessage_(userId, remindText, retryKey);
      if (statusCode < 200 || statusCode >= 300) {
        if (statusCode !== 0 && statusCode < 500) attemptCell.clearContent();
        stateCell.setValue("送信失敗（次回確認）");
        continue;
      }

      const sentCount = count + 1;
      const nextDate = new Date(now.getTime() + cfg.AFFILIATE_REMINDER_INTERVAL_DAYS * 86400000);
      const nextDue = sentCount < maxSends ? Utilities.formatDate(nextDate, "Asia/Tokyo", "yyyy/MM/dd") : "";
      const sentDate = Utilities.formatDate(now, "Asia/Tokyo", "MM/dd");
      const sentState = nextDue ? "次回送信予定（前回送信：" + sentDate + "）" : "送信済 (" + sentDate + ")";
      sheet.getRange(rowIndex, columns.remindDate, 1, 5).setValues([[nextDue, sentState, affiliateUrl, sentCount, ""]]);
      SpreadsheetApp.flush();
    }
  } finally {
    try {
      SpreadsheetApp.flush();
    } finally {
      lock.releaseLock();
    }
  }
}

// =============================================
// \u4f4f\u6240\u30b7\u30fc\u30c8\u3092\u691c\u7d22\uff08\u52d5\u7684\u30d8\u30c3\u30c0\u30fc\u691c\u7d22\uff09
// =============================================

function getAddressSheet_(ss) {
  const cfg = getConfig_();
  return ss.getSheetByName(cfg.SHEET_NAME_ADDRESS) || ss.getSheetByName("住所管理シート");
}

function readAddressSheetColumns_(headerRow) {
  const headers = headerRow.map(normalizeShippingHeader_);
  let idCol = headers.indexOf("id");
  if (idCol === -1) {
    idCol = headers.findIndex(header => /^(?:tiktok|クリエイター|アカウント|ユーザー)id$/.test(header));
  }
  if (idCol === -1) idCol = headers.indexOf("アカウント名");
  return {
    groupNameCol: headers.findIndex(header => /^(?:チャット)?グループ名$/.test(header)),
    accountCol: headers.indexOf("アカウント名"),
    idCol,
    nameCol: headers.findIndex(header => /^(?:お?名前|氏名|宛名|クリエイター名)$/.test(header)),
    postalCol: headers.findIndex(isPostalCodeHeader_),
    addressCol: headers.findIndex(header => /^(?:(?:お?届け先|発送先|配送先)(?:住所)?|住所)$/.test(header)),
    phoneCol: headers.findIndex(isPhoneHeader_),
    lineIdCol: headers.findIndex(header => /^line_?(?:(?:user|ユーザー)_?)?id$/.test(header))
  };
}

function normalizeCreatorIdKey_(value) {
  return String(value || "").trim().toLowerCase().replace(/^@/, "");
}

function normalizeCreatorNameKey_(value) {
  return String(value || "").trim().replace(/[\s\u3000]/g, "");
}

/** LINE IDとクリエイターIDの両方が一致する行だけを検索する。 */
function findLinkedAddressRows_(values, cols, creatorId, userId) {
  const targetId = normalizeCreatorIdKey_(creatorId);
  const targetLineId = String(userId || "").trim().toLowerCase();
  if (cols.idCol < 0 || cols.lineIdCol < 0 || !targetId || !/^u[0-9a-f]{32}$/.test(targetLineId)) return [];

  const matches = [];
  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    if (normalizeCreatorIdKey_(row[cols.idCol]) === targetId &&
        String(row[cols.lineIdCol] || "").trim().toLowerCase() === targetLineId) {
      matches.push(i + 1);
    }
  }
  return matches;
}

/** 既存台帳の住所を参照するときは、クリエイターIDと氏名の両方が一致する行に限る。 */
function findExistingAddressRows_(values, cols, creatorId, realName) {
  const targetId = normalizeCreatorIdKey_(creatorId);
  const targetName = normalizeCreatorNameKey_(realName);
  if (cols.idCol < 0 || cols.nameCol < 0 || !targetId || !targetName) return [];

  const matches = [];
  for (let i = 1; i < values.length; i++) {
    if (normalizeCreatorIdKey_(values[i][cols.idCol]) === targetId &&
        normalizeCreatorNameKey_(values[i][cols.nameCol]) === targetName) {
      matches.push(i + 1);
    }
  }
  return matches;
}

/** 必要なセルをまとめて保存し、APIの応答から保存結果を確認する。 */
function writeAddressCells_(ss, sheet, rowNumber, fields) {
  if (rowNumber > sheet.getMaxRows()) {
    sheet.insertRowsAfter(sheet.getMaxRows(), rowNumber - sheet.getMaxRows());
  }
  const sheetName = "'" + sheet.getName().replace(/'/g, "''") + "'";
  const data = fields.map(([column, value]) => ({
    range: sheetName + "!" + sheet.getRange(rowNumber, column + 1).getA1Notation(),
    values: [[value]]
  }));
  // RAWで先頭の0や文字列をそのまま保持する。各セルを1回のリクエストで更新する。
  SpreadsheetApp.flush();
  const result = Sheets.Spreadsheets.Values.batchUpdate({
    valueInputOption: "RAW",
    includeValuesInResponse: true,
    responseValueRenderOption: "UNFORMATTED_VALUE",
    data
  }, ss.getId());
  return result.responses?.length === fields.length && result.responses.every((update, i) =>
    update.updatedData?.values?.[0]?.[0] === fields[i][1]);
}

/** A列の既定プルダウン等が入った空行を飛ばし、実データ最終行の次の行番号を返す。 */
function findNextAddressInsertRow_(values, cols) {
  const dataCols = [
    cols.idCol,
    cols.nameCol,
    cols.postalCol,
    cols.addressCol,
    cols.phoneCol,
    cols.lineIdCol
  ].filter(column => column >= 0);

  for (let i = values.length - 1; i >= 1; i--) {
    const row = values[i];
    if (dataCols.some(column => String(row[column] || "").trim() !== "")) {
      return i + 2;
    }
  }
  return 2;
}

/** 確認済みのLINE IDに紐づく住所を登録・更新する。 */
function syncCreatorAddressSheet_(ss, data) {
  if (!data.addressConfirmed && !data.address) {
    // 住所未入力の旧フォームでは、従来どおり個別LINEで確認する。
    return { success: true, status: "変更あり/初回" };
  }

  const record = readDeliveryRecord_(ss, data);
  if (data.addressConfirmed) return resolveDeliveryStatus_(record, data);

  const { sheet, values, cols, matches, existingRow } = record;
  // LINE IDが未登録・異なる既存行は保持し、確認済みのIDで新たに登録する。
  const targetRow = matches[0] || findNextAddressInsertRow_(values, cols);
  const fields = [
    [cols.idCol, data.creatorId],
    [cols.nameCol, data.realName],
    [cols.postalCol, data.postalCode],
    [cols.addressCol, data.address],
    [cols.phoneCol, data.phone],
    [cols.lineIdCol, data.userId]
  ];
  if (!existingRow) {
    const groupName = String(data.groupName || "").trim();
    if (cols.groupNameCol >= 0 && groupName) {
      fields.push([cols.groupNameCol, groupName]);
    }
    const mediumHeader = normalizeShippingHeader_(values[0]?.[0]);
    if (!fields.some(([column]) => column === 0) && (!mediumHeader || /^媒体(?:名)?$/.test(mediumHeader))) {
      fields.push([0, "LINE"]);
    }
  }

  try {
    if (!writeAddressCells_(ss, sheet, targetRow, fields)) throw new Error("住所保存結果を確認できませんでした。");
  } catch (error) {
    // 住所や電話番号、LINE認証情報をエラーログに残さない。
    throw new Error("お届け先を保存できませんでした。時間をおいて再度お試しください。");
  }
  return { success: true, status: "変更/初回（登録済）" };
}

/**
 * 住所シートから一致する住所を「全件」収集して返す
 * @returns {{isFound: boolean, address?: string, postalCode?: string, phone?: string, multiple?: boolean, candidates?: Object[]}}
 */
function lookupAddress_(ss, creatorId, realName, addressConfirmed, userId, allowExistingAddress = false) {
  if (!addressConfirmed) {
    return { isFound: false, address: "住所変更の申し出あり（個別チャット対応）" };
  }

  const sheet = getAddressSheet_(ss);
  if (!sheet) return { isFound: false, address: "住所シートが見つかりません" };

  const values = sheet.getDataRange().getDisplayValues();
  if (values.length <= 1) return { isFound: false, address: "住所データなし" };

  const cols = readAddressSheetColumns_(values[0]);
  if (cols.addressCol < 0 || cols.idCol < 0 || cols.lineIdCol < 0) {
    return { isFound: false, address: "住所シートの1行目に「住所」「ID」「LINEID」の見出しが必要です。" };
  }

  let matches = findLinkedAddressRows_(values, cols, creatorId, userId);
  if (!matches.length && allowExistingAddress && /^U[0-9a-f]{32}$/i.test(String(userId || "").trim())) {
    const existingMatches = findExistingAddressRows_(values, cols, creatorId, realName);
    if (existingMatches.length === 1) matches = existingMatches;
  }

  const candidates = [];
  for (const rowNumber of matches) {
    const row = values[rowNumber - 1];
    const address = String(row[cols.addressCol] || "").trim();
    if (!address) continue;
    const displayName = (cols.nameCol >= 0 ? String(row[cols.nameCol] || "").trim() : "") || realName || creatorId || "不明";
    candidates.push({
      label: displayName + "（" + rowNumber + "行目）",
      address,
      postalCode: cols.postalCol >= 0 ? String(row[cols.postalCol] || "").trim() : "",
      phone: cols.phoneCol >= 0 ? String(row[cols.phoneCol] || "").trim() : ""
    });
  }

  if (candidates.length === 0) {
    return { isFound: false, address: "申請内容に一致する住所を確認できません。申請者に住所入力を依頼してください。" };
  }
  if (candidates.length === 1) {
    return { isFound: true, ...candidates[0] };
  }
  // 複数ヒット → 選択が必要
  return { isFound: true, multiple: true, candidates: candidates };
}

function formatDeliveryAddress_(destination) {
  const address = destination.address || "";
  const postalCode = destination.postalCode || "";
  if (!postalCode || address.includes(postalCode)) return address;
  return (postalCode.startsWith("〒") ? postalCode : "〒" + postalCode) + " " + address;
}

function normalizeShippingHeader_(value) {
  return String(value || "").normalize("NFKC").replace(/\s/g, "").toLowerCase();
}

function isPostalCodeHeader_(header) {
  return /^(?:お?届け先|発送先|配送先)?(?:〒|郵便番号|郵便|zip(?:code)?|postalcode|postcode)$/.test(header);
}

function isPhoneHeader_(header) {
  return /^(?:お?届け先|発送先|配送先|連絡先)?(?:電話(?:番号)?|携帯(?:電話)?番号|tel\.?|phone(?:number)?)$/.test(header);
}

// =============================================
// 店舗マスタから店舗情報を取得
// =============================================

function readShopMasterColumns_(headerRow) {
  const headers = headerRow.map(value => String(value || "").normalize("NFKC").replace(/\s/g, "").toLowerCase());
  const shop = headers.indexOf("ショップ");
  const alias = headers.findIndex(header => ["ブランド名", "別名"].includes(header));
  const insertedUrlColumn = headers[6] !== "備考" && headers[7] === "備考";
  const shipping = headers.indexOf("発送シート");
  const similarShipping = headers.findIndex(header => header.includes("発送シート"));
  const dropdown = headers.findIndex(header => ["プルダウン表示", "フォーム表示"].includes(header));
  return {
    shop: shop >= 0 ? shop : 0,
    alias: alias >= 0 ? alias : insertedUrlColumn ? 10 : 9,
    shipping: shipping >= 0 ? shipping : similarShipping >= 0 ? similarShipping : 5,
    directUrl: headers[6] === "備考" ? -1 : 6,
    namedUrl: headers.indexOf("発送先url"),
    dropdown
  };
}

function readShopMasterShippingUrl_(sheet, row, rowNumber, columns) {
  for (const column of [columns.directUrl, columns.namedUrl]) {
    const url = String(row[column] || "").trim();
    if (/^https:\/\/docs\.google\.com\/spreadsheets\/(?:u\/\d+\/)?d\/[\w-]+(?:[/?#][^\s]*)?$/i.test(url)) {
      return url;
    }
  }
  return extractUrlFromCell_(sheet.getRange(rowNumber, columns.shipping + 1));
}

/** 店舗名と別名を照合し、該当する一行から発送先を取得する。 */
function resolveShopInfoByName_(ss, brandName) {
  const target = String(brandName || "").trim();
  if (!target) return { issue: "店舗名が空欄" };

  const cfg = getConfig_();
  const master = ss.getSheetByName(cfg.SHEET_NAME_SHOP_MASTER) || ss.getSheetByName("店舗マスタ");
  if (!master) return { issue: "店舗マスタが見つかりません" };

  const lastRow = master.getLastRow();
  if (lastRow < 2) return { issue: "店舗マスタに一致する店名がありません" };

  const values = master.getRange(1, 1, lastRow, Math.max(master.getLastColumn(), 10)).getValues();
  const normalize = value => String(value || "").replace(/[\s\u3000]/g, "").toLowerCase();
  const columns = readShopMasterColumns_(values[0]);
  const targetName = normalize(target);
  const matches = [];

  values.slice(1).forEach((row, index) => {
    const aliases = String(row[columns.alias] || "").split(/[\\￥＼]+/).map(normalize);
    if (normalize(row[columns.shop]) === targetName || aliases.includes(targetName)) {
      matches.push(index + 2);
    }
  });

  if (!matches.length) return { issue: "店舗マスタに一致する店名がありません" };
  if (matches.length > 1) {
    return { issue: "店舗マスタで店名が重複しています（" + matches.join("、") + "行目）" };
  }

  const rowNumber = matches[0];
  const row = values[rowNumber - 1];
  const shopSheetUrl = readShopMasterShippingUrl_(master, row, rowNumber, columns);

  const rawGroup = String(row[1] || "").trim();
  return {
    found: true,
    shopName: target,
    sheetShopName: String(row[columns.shop] || "").trim(),
    shopSheetUrl,
    notifyGroupId: /^[CR][0-9a-f]{32}$/i.test(rawGroup) ? rawGroup : "",
    issue: shopSheetUrl ? "" : "店舗マスタ" + rowNumber + "行目のG列と「発送シート」からURLを取得できません"
  };
}

function isDropdownEnabled_(value) {
  if (value === true) return true;
  const normalized = String(value || "").normalize("NFKC").trim().toLowerCase();
  return ["true", "1", "yes", "on", "ok", "表示", "有効", "〇", "○", "◯", "✔", "☑"].includes(normalized);
}

/**
 * 登録されているブランド（店舗名）一覧を取得
 */
function getBrandList_() {
  const cleanFallback = [
    "\u6728\u6751\u6d77\u7523", "\u4e00\u67f3", "\u30a2\u30ec\u30b0\u30ec\u30c3\u30c8", "welleg",
    "\u6176\u6d0b\u30a8\u30f3\u30b8\u30cb\u30a2", "\u30e9\u30c7\u30a3\u30a2\u30f3\u30cc",
    "\u3061\u306c\u3084", "\u3057\u304a\u305d\u3046", "\u5e3d\u5b50\u5c4b", "vitaeflice"
  ];

  try {
    const ss = getSpreadsheet_();
    const cfg = getConfig_();
    const masterSheet = ss.getSheetByName(cfg.SHEET_NAME_SHOP_MASTER) || ss.getSheetByName("\u5e97\u8217\u30de\u30b9\u30bf");
    if (!masterSheet) return cleanFallback;

    const lastRow = masterSheet.getLastRow();
    if (lastRow <= 1) return cleanFallback;

    const lastCol = Math.max(masterSheet.getLastColumn(), 1);
    const values = masterSheet.getRange(1, 1, lastRow, lastCol).getValues();
    const columns = readShopMasterColumns_(values[0]);
    const allList = [];
    const checkedList = [];

    values.slice(1).forEach(r => {
      const name = String(r[columns.shop] || "").trim();
      if (!name) return;
      if (!allList.includes(name)) allList.push(name);
      if (columns.dropdown >= 0 && isDropdownEnabled_(r[columns.dropdown]) && !checkedList.includes(name)) {
        checkedList.push(name);
      }
    });

    if (columns.dropdown >= 0 && checkedList.length > 0) return checkedList;
    return allList.length > 0 ? allList : cleanFallback;
  } catch (e) {
    Logger.log("getBrandList_ error: " + e.toString());
    return cleanFallback;
  }
}

function resolveShopInfo_(ss, groupId) {
  let shopName = "\u5e97\u8217\uff08\u672a\u7279\u5b9a\uff09", notifyGroupId = groupId || "", shopSheetUrl = null;

  const groupName = groupId ? fetchLineGroupName_(groupId) : null;
  if (groupName) shopName = groupName;

  const cfg = getConfig_();
  let masterSheet = ss.getSheetByName(cfg.SHEET_NAME_SHOP_MASTER) || ss.getSheetByName("\u5e97\u8217\u30de\u30b9\u30bf");

  if (masterSheet) {
    const lastRow = masterSheet.getLastRow();
    if (lastRow > 1) {
      const values = masterSheet.getRange(1, 1, lastRow, Math.max(masterSheet.getLastColumn(), 7)).getValues();
      const columns = readShopMasterColumns_(values[0]);
      for (let i = 1; i < values.length; i++) {
        const rowShop      = String(values[i][0] || "").trim();
        const rowGroupName = String(values[i][2] || "").trim();
        const isMatch = groupName && (rowGroupName === groupName || groupName.includes(rowGroupName) || (rowShop && groupName.includes(rowShop)))
                        || values[i][0] === groupId;
        if (isMatch) {
          if (rowShop) shopName = rowShop;
          shopSheetUrl = readShopMasterShippingUrl_(masterSheet, values[i], i + 1, columns);
          break;
        }
      }
    }
  }

  return { shopName, groupName: groupName || "", notifyGroupId, shopSheetUrl };
}

function extractUrlFromCell_(cellRange) {
  if (!cellRange) return null;
  try {
    const richTextUrl = cellRange.getRichTextValue()?.getLinkUrl();
    if (richTextUrl) return richTextUrl;
  } catch (error) {
    // Continue with the formula, cell value, or Sheets API.
  }

  const formula = cellRange.getFormula();
  const literalUrl = formula.match(/^=\s*HYPERLINK\(\s*"([^"]+)"\s*[,;)]/i)?.[1];
  if (literalUrl) return literalUrl;

  const value = String(cellRange.getValue() || "").trim();
  const plainUrl = /^https?:\/\//i.test(value) ? value : null;
  if (!formula && plainUrl) return plainUrl;
  if (!formula && !value && cellRange.isBlank()) return null;

  try {
    const sheet = cellRange.getSheet();
    const quotedName = "'" + sheet.getName().replace(/'/g, "''") + "'";
    const response = Sheets.Spreadsheets.get(sheet.getParent().getId(), {
      ranges: [quotedName + "!" + cellRange.getA1Notation()],
      fields: "sheets(data(rowData(values(hyperlink,chipRuns(chip(richLinkProperties(uri))))))"
    });
    const cell = response.sheets?.[0]?.data?.[0]?.rowData?.[0]?.values?.[0];
    const urls = new Set((cell?.chipRuns || []).map(run => run.chip?.richLinkProperties?.uri).filter(Boolean));
    if (cell?.hyperlink) urls.add(cell.hyperlink);
    if (urls.size > 1) return null;
    if (urls.size === 1) return urls.values().next().value;
  } catch (error) {
    console.warn("Could not read the shipping link from the Sheets API.");
  }

  // A HYPERLINK label can contain a URL different from the link target.
  return /\bHYPERLINK\s*\(/i.test(formula) ? null : plainUrl;
}

// =============================================
// 店舗外部発送シートへ転記
// =============================================

/**
 * 日時（Date または "yyyy/MM/dd HH:mm(:ss)" 等）を "M/d"（例: "10/10"）に変換する。
 * 文字列に含まれる月・日を直接抽出し、タイムゾーンによる日付ずれを防ぐ。
 */
function formatShortDateMD_(dateInput) {
  if (dateInput instanceof Date && !isNaN(dateInput.getTime())) {
    if (typeof Utilities !== "undefined" && Utilities.formatDate) {
      return Utilities.formatDate(dateInput, "Asia/Tokyo", "M/d");
    }
    return (dateInput.getMonth() + 1) + "/" + dateInput.getDate();
  }

  const str = String(dateInput || "").trim();
  if (str) {
    const ymd = str.match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})(?:[\sT]|$)/);
    if (ymd) {
      return Number(ymd[2]) + "/" + Number(ymd[3]);
    }
    const md = str.match(/^(\d{1,2})[\/\-](\d{1,2})(?:[\sT]|$)/);
    if (md) {
      return Number(md[1]) + "/" + Number(md[2]);
    }
    const parsed = new Date(str);
    if (!isNaN(parsed.getTime())) {
      if (typeof Utilities !== "undefined" && Utilities.formatDate) {
        return Utilities.formatDate(parsed, "Asia/Tokyo", "M/d");
      }
      return (parsed.getMonth() + 1) + "/" + parsed.getDate();
    }
  }

  const fallback = new Date();
  if (typeof Utilities !== "undefined" && Utilities.formatDate) {
    return Utilities.formatDate(fallback, "Asia/Tokyo", "M/d");
  }
  return (fallback.getMonth() + 1) + "/" + fallback.getDate();
}

/**
 * 転記先シートの見出しから各項目に対応する列インデックス（0始まり）を判定する。
 * 判定順を明確にし、「商品URL」が「商品名」に、「お届け先氏名」が「住所」に誤マッチするのを防ぐ。
 */
function detectShopSheetColumns_(headerRow) {
  const cols = {
    dateCol: -1, creatorCol: -1, nameCol: -1, addrCol: -1, postalCol: -1, phoneCol: -1,
    prodCol: -1, urlCol: -1, varCol: -1, detailCol: -1
  };
  if (!headerRow || !headerRow.length) return cols;

  let fallbackDateCol = -1;
  let fallbackUrlCol = -1;
  headerRow.forEach((h, c) => {
    const hh = normalizeShippingHeader_(h);
    if (!hh) return;
    if (isPostalCodeHeader_(hh)) {
      if (cols.postalCol === -1) cols.postalCol = c;
      return;
    }
    if (isPhoneHeader_(hh)) {
      if (cols.phoneCol === -1) cols.phoneCol = c;
      return;
    }

    // 具体的な依頼・承認・受付系の日付列を優先し、単独の「日」は「発送日」等に奪われないよう後順位にする
    if (cols.dateCol === -1 && (
      hh.includes("依頼日") || hh.includes("申請日") || hh.includes("承認日") ||
      hh.includes("受付日") || hh.includes("日付") || hh.includes("date")
    )) {
      cols.dateCol = c;
      return;
    }
    if (hh.includes("url") || hh.includes("リンク")) {
      if (/アフィ|affiliate|紹介|宣伝/.test(hh)) return;
      if (cols.urlCol === -1 && /商品|product/.test(hh)) cols.urlCol = c;
      if (fallbackUrlCol === -1 && /^(?:url|リンク)$/.test(hh)) fallbackUrlCol = c;
      return;
    }
    if (cols.detailCol === -1 && (hh.includes("備考") || hh.includes("詳細") || hh.includes("要望"))) {
      cols.detailCol = c;
      return;
    }
    if (cols.varCol === -1 && (hh.includes("バリエ") || hh.includes("カラー") || hh.includes("サイズ") || hh.includes("規格"))) {
      cols.varCol = c;
      return;
    }
    if (cols.prodCol === -1 && (hh.includes("商品名") || hh.includes("商品"))) {
      cols.prodCol = c;
      return;
    }
    if (cols.creatorCol === -1 &&
        !hh.includes("氏名") && !hh.includes("名前") && !hh.includes("宛名") &&
        (hh.includes("クリエイター") || hh.includes("アカウント") || hh.includes("tiktok") || hh === "id")) {
      cols.creatorCol = c;
      return;
    }
    if (cols.nameCol === -1 && (hh.includes("氏名") || hh.includes("名前") || hh.includes("宛名"))) {
      cols.nameCol = c;
      return;
    }
    if (cols.addrCol === -1 && (hh.includes("住所") || hh.includes("お届け先") || hh.includes("届け先"))) {
      cols.addrCol = c;
      return;
    }
    if (fallbackDateCol === -1 && hh.includes("日")) {
      fallbackDateCol = c;
    }
  });

  if (cols.dateCol === -1 && fallbackDateCol !== -1) {
    cols.dateCol = fallbackDateCol;
  }
  if (cols.urlCol === -1) cols.urlCol = fallbackUrlCol;
  return cols;
}

/** 説明文や既存データより、既知の見出し語がそろう行を優先する。 */
function findShippingHeader_(rows) {
  const commonLabels = /^(?:発送依頼日|依頼日|申請日|承認日|受付日|日付|日|date|商品名|商品|商品url|商品リンク|producturl|url|リンク|バリエーション|カラー|サイズ|規格|備考|詳細|要望|ご要望|詳細・ご要望|クリエイター(?:名|id)?|(?:tiktok)?アカウント(?:名|id)?|tiktok(?:名|id)?|id|(?:お?届け先|発送先|配送先)?(?:氏名|お?名前|宛名|ご?住所|お?届け先))$/;
  let best = null;
  rows.forEach((headers, index) => {
    const columns = detectShopSheetColumns_(headers);
    const matched = Object.values(columns).filter(column => column >= 0);
    if (!matched.length) return;

    const labelCount = matched.filter(column => {
      const label = normalizeShippingHeader_(headers[column]).replace(/\*+$/, "").replace(/\([^()]*\)$|※.*$/, "");
      return commonLabels.test(label) || isPostalCodeHeader_(label) || isPhoneHeader_(label);
    }).length;
    if (!labelCount && index > 0) return;

    if (!best || labelCount > best.labelCount || (labelCount === best.labelCount && matched.length > best.matchedCount)) {
      best = { headers, columns, row: index + 1, labelCount, matchedCount: matched.length };
    }
  });
  return best;
}

/** 「2・3月」と「2〜4月」のような月別タブが対象とする月を取り出す。 */
function parseShippingSheetMonths_(monthLabel) {
  const months = [];
  for (const part of monthLabel.split(/[・、,/.·&]/)) {
    const match = /^(\d{1,2})(?:月?[~〜-](\d{1,2}))?月?$/.exec(part);
    if (!match) return [];

    const first = Number(match[1]);
    const last = Number(match[2] || match[1]);
    if (first < 1 || last > 12 || last < first) return [];
    for (let month = first; month <= last; month++) months.push(month);
  }
  return months;
}

/** 月別タブから承認月以前の直近を探す。年のないタブは承認年として扱う。 */
function findMonthlyShippingSheet_(sheets, approvedAt) {
  const approvalDate = /^(\d{4})\/(\d{1,2})\//.exec(approvedAt) ||
    /^(\d{4})\/(\d{1,2})\//.exec(Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyy/MM/dd"));
  const approvalYear = Number(approvalDate[1]);
  const approvalMonth = approvalYear * 12 + Number(approvalDate[2]);
  let hasMonthlySheets = false;
  let bestSheet = null;
  let bestMonth = -Infinity;
  let bestIsSingle = false;

  for (const sheet of sheets) {
    const name = sheet.getName().normalize("NFKC").replace(/\s/g, "");
    const match = /^(?:(\d{4})年)?(.+月)(?:分)?$/.exec(name);
    if (!match) continue;

    const months = parseShippingSheetMonths_(match[2]);
    if (!months.length) continue;
    hasMonthlySheets = true;

    const sheetYear = Number(match[1] || approvalYear);
    const eligibleMonths = months.map(month => sheetYear * 12 + month).filter(month => month <= approvalMonth);
    if (!eligibleMonths.length) continue;

    const latestMonth = Math.max(...eligibleMonths);
    const isSingle = months.length === 1;
    if (latestMonth > bestMonth || (latestMonth === bestMonth && isSingle && !bestIsSingle)) {
      bestSheet = sheet;
      bestMonth = latestMonth;
      bestIsSingle = isSingle;
    }
  }

  return { sheet: bestSheet, hasMonthlySheets };
}

// ちぬやの未使用行には、SKUの入力を待つ商品名の数式が入っている。
function isUnusedChinuyaProduct_(formula, row) {
  const ref = "D" + row;
  const expected = '=IF(' + ref + '="","",VLOOKUP(' + ref + ",'シート2'!A:B,2,FALSE))";
  return formula.replace(/\s/g, "").toUpperCase() === expected;
}

function nextShippingRow_(sheet, headerRow, lastRow, blocks, chinuyaTemplate = false) {
  // 転記列の数式は、ちぬやの空のSKU参照式だけ上書き可能とする。
  const batchSize = 1000;
  for (let bottom = lastRow; bottom > headerRow; bottom -= batchSize) {
    const top = Math.max(headerRow + 1, bottom - batchSize + 1);
    let lastUsed = top - 1;
    for (const { start, end } of blocks) {
      const range = sheet.getRange(top, start + 1, bottom - top + 1, end - start);
      const values = range.getValues();
      const formulas = range.getFormulas();
      const checkSku = chinuyaTemplate && start <= 4 && end > 4;
      const skus = checkSku ? sheet.getRange(top, 4, values.length, 1).getValues() : null;
      for (let i = values.length - 1; top + i > lastUsed; i--) {
        const used = values[i].some((value, offset) => {
          const formula = formulas[i][offset];
          if (checkSku && start + offset === 4 && skus[i][0] === "" && value === "" &&
              isUnusedChinuyaProduct_(formula, top + i)) return false;
          return value !== "" || Boolean(formula);
        });
        if (used) {
          lastUsed = top + i;
          break;
        }
      }
      if (lastUsed === bottom) break;
    }
    if (lastUsed >= top) return lastUsed + 1;
  }
  return headerRow + 1;
}

function appendToShopExternalSheet_(shopSheetUrl, data) {
  if (!shopSheetUrl) return null;
  try {
    const shopSS = SpreadsheetApp.openByUrl(shopSheetUrl);
    const sheets = shopSS.getSheets();
    if (!sheets || sheets.length === 0) return null;

    let targetSheet = sheets.find(sheet => sheet.getName() === "発送依頼シート");
    if (!targetSheet) {
      const monthly = findMonthlyShippingSheet_(sheets, data.approvedAt);
      if (monthly.hasMonthlySheets && !monthly.sheet) {
        return {
          success: false,
          error: "承認月以前の月別タブが見つかりません。発送シートに対象月のタブを追加してください。",
          pendingStatus: "《要対応》承認月以前の月別タブなし"
        };
      }
      targetSheet = monthly.sheet || sheets.find(sheet => /発送/.test(sheet.getName().replace(/[\s\u3000]/g, ""))) || sheets[0];
    }

    const spreadsheetTitle = shopSS.getName();
    const sheetTitle = targetSheet.getName();
    const lastColumn = targetSheet.getLastColumn();
    const lastRow = targetSheet.getLastRow();
    const headerRowCount = Math.min(lastRow, 10);
    const preview = headerRowCount && lastColumn
      ? targetSheet.getRange(1, 1, headerRowCount, lastColumn).getDisplayValues()
      : [];
    const header = findShippingHeader_(preview);
    if (!header) {
      return {
        success: false,
        error: "「" + spreadsheetTitle + "」の「" + sheetTitle + "」タブで、1〜10行目に転記先の見出しを見つけられませんでした。",
        pendingStatus: "《要対応》発送シートの見出し要確認"
      };
    }

    const { headers, columns: cols } = header;
    const dateStr = formatShortDateMD_(data.approvedAt);
    // 店舗の管理列を除き、連続する転記列をまとめて読み書きする。
    const blocks = [];
    const shippingColumns = [cols.dateCol, cols.creatorCol, cols.nameCol, cols.addrCol,
      cols.postalCol, cols.phoneCol, cols.prodCol, cols.urlCol, cols.varCol, cols.detailCol];
    for (const column of shippingColumns.filter(c => c >= 0).sort((a, b) => a - b)) {
      const previous = blocks[blocks.length - 1];
      if (previous && previous.end === column) {
        previous.end++;
      } else {
        blocks.push({ start: column, end: column + 1 });
      }
    }
    const chinuyaTemplate = spreadsheetTitle.includes("ちぬや") && sheetTitle === "サンプル発送依頼" &&
      cols.prodCol === 4 && normalizeShippingHeader_(headers[3]) === "sku管理番号";
    const startRow = nextShippingRow_(targetSheet, header.row, lastRow, blocks, chinuyaTemplate);

    let products = data.products;
    if (!products || !Array.isArray(products) || products.length === 0) {
      products = [{ name: data.productName || "指定なし", url: "", variation: "-", details: "-" }];
    }

    const outputRows = products.map(p => {
      const row = new Array(lastColumn).fill("");
      if (cols.dateCol    !== -1) row[cols.dateCol]    = dateStr;
      if (cols.creatorCol !== -1) row[cols.creatorCol] = data.creatorId  || "";
      if (cols.nameCol    !== -1) row[cols.nameCol]    = data.realName   || "";
      if (cols.addrCol    !== -1) row[cols.addrCol]    = data.address    || "";
      if (cols.postalCol  !== -1) row[cols.postalCol]  = data.postalCode || "";
      if (cols.phoneCol   !== -1) row[cols.phoneCol]   = data.phone      || "";
      if (cols.prodCol !== -1) {
        const name = p.name || "";
        const url = (p.url || "").trim();
        row[cols.prodCol] = cols.urlCol === -1 && url && url !== "-"
          ? [name.trim(), url].filter(Boolean).join(" ")
          : name;
      }
      if (cols.urlCol     !== -1) row[cols.urlCol]     = p.url           || "-";
      if (cols.varCol     !== -1) row[cols.varCol]     = p.variation     || "-";
      if (cols.detailCol  !== -1) row[cols.detailCol]  = p.details       || "-";
      return row.map(sheetLiteral_);
    });
    const writtenHeaders = headers.filter((header, column) =>
      outputRows.some(row => row[column] !== "" && row[column] !== "-")
    );
    if (!writtenHeaders.length) {
      return {
        success: false,
        error: "発送シートの見出しに対応する転記データがありません。",
        pendingStatus: "《要対応》転記できる項目なし"
      };
    }
    const outputEnd = startRow + outputRows.length - 1;
    // 開いたファイルと実際の転記先タブからURLを組み立て、元のリンクのgidを引き継がない。
    const targetSheetUrl = "https://docs.google.com/spreadsheets/d/" + shopSS.getId() + "/edit#gid=" + targetSheet.getSheetId();
    // 実際に存在する転記先の列だけから確認用の文面を作る。
    const summaries = products.map((product, index) => {
      const account = cols.creatorCol !== -1 ? data.creatorId || "" : "";
      const name = cols.nameCol !== -1 ? data.realName || "" : "";
      const accountSummary = account && name ? account + "（" + name + "）" : account || name;
      const productName = cols.prodCol !== -1 ? product.name || "" : "";
      const variation = cols.varCol !== -1 && product.variation !== "-" ? product.variation || "" : "";
      const productSummary = productName && variation ? productName + "（" + variation + "）" : productName || variation;
      const delivery = [
        formatDeliveryAddress_({
          postalCode: cols.postalCol !== -1 ? data.postalCode : "",
          address: cols.addrCol !== -1 ? data.address : ""
        }).trim(),
        cols.phoneCol !== -1 ? data.phone || "" : ""
      ].filter(Boolean).join(" / ");
      return (startRow + index) + "行目：" + [accountSummary, productSummary, delivery].filter(Boolean).join("｜");
    });
    if (outputEnd > targetSheet.getMaxRows()) {
      targetSheet.insertRowsAfter(targetSheet.getMaxRows(), outputEnd - targetSheet.getMaxRows());
    }
    // 依頼日は日付書式を使い、その他の転記項目はすべて文字列として保持する。
    for (const column of [cols.creatorCol, cols.nameCol, cols.addrCol, cols.postalCol, cols.phoneCol,
      cols.prodCol, cols.urlCol, cols.varCol, cols.detailCol]) {
      if (column !== -1) targetSheet.getRange(startRow, column + 1, outputRows.length, 1).setNumberFormat("@");
    }
    for (const { start, end } of blocks) {
      const values = outputRows.map(row => row.slice(start, end));
      targetSheet.getRange(startRow, start + 1, values.length, end - start).setValues(values);
    }

    // 転記先の列が元々yyyy/MM/dd形式等にフォーマットされていても「10/10」形式で表示されるようにする
    const writtenDateCol = cols.dateCol;
    if (writtenDateCol !== -1) {
      try {
        targetSheet.getRange(startRow, writtenDateCol + 1, outputRows.length, 1).setNumberFormat("M/d");
      } catch (fmtErr) {
        Logger.log("setNumberFormat M/d skip: " + fmtErr.toString());
      }
    }

    const rowText = startRow === outputEnd ? startRow + "行目" : startRow + "〜" + outputEnd + "行目";
    return { success: true, rowText, spreadsheetTitle, sheetTitle, startRow, writtenHeaders, targetSheetUrl, summaries };

  } catch (err) {
    Logger.log("Shop sheet error: " + err.toString());
    return { success: false, error: err.toString() };
  }
}

// =============================================
// 店舗への発送依頼文面
// =============================================

/** 発送シートを持たない店舗向けに、チャットでそのまま送れる配送依頼文面を作る。 */
function buildDirectShopRequestMessage_(data) {
  const deliveryLines = [
    data.realName || "",
    formatDeliveryAddress_({ postalCode: data.postalCode, address: data.address }),
    data.phone || ""
  ].filter(Boolean);

  const productLines = (data.products || []).map(product => {
    const lines = [product.name || "商品名未入力"];
    if (product.url) lines.push(product.url);
    if (product.variation && product.variation !== "-") lines.push("バリエーション：" + product.variation);
    if (product.details && product.details !== "-") lines.push("詳細：" + product.details);
    return lines.join("\n");
  });

  return [
    "お世話になっております！",
    "下記サンプル配送お願いいたします！",
    "ーーーー",
    "【アカウント】",
    data.creatorId || "",
    "",
    "【配送先】",
    deliveryLines.join("\n"),
    "",
    "【商品】",
    productLines.join("\n\n")
  ].join("\n");
}

/** 同じ店舗・タブへの転記結果をまとめて、手動送信用の文章を作る。 */
function buildShopNotifications_(results) {
  const notifications = [];
  const shops = new Map();
  for (const result of results) {
    for (const item of result.shopNotifications || []) {
      if (item.directMessage) {
        notifications.push({
          shopName: item.shopName,
          sheetTitle: item.sheetTitle,
          sheetUrl: "",
          summaries: [],
          message: item.directMessage
        });
        continue;
      }
      const key = JSON.stringify([item.shopName, item.shopSheetUrl, item.sheetTitle]);
      if (!shops.has(key)) {
        const entry = {
          shopName: item.shopName,
          sheetTitle: item.sheetTitle,
          sheetUrl: item.shopSheetUrl || "",
          rows: new Set(),
          summaries: []
        };
        shops.set(key, entry);
        notifications.push(entry);
      }
      const entry = shops.get(key);
      entry.rows.add(item.rowText);
      if (Array.isArray(item.summaries)) entry.summaries.push(...item.summaries);
    }
  }
  return notifications.map(item => {
    if (item.message) return item;
    const sheetLabel = item.sheetTitle && item.sheetTitle !== "発送依頼シート"
      ? "発送依頼シート（" + item.sheetTitle + "）"
      : "発送依頼シート";
    return {
      shopName: item.shopName,
      sheetTitle: item.sheetTitle,
      sheetUrl: item.sheetUrl,
      summaries: item.summaries,
      message: "お世話になっております。\n" + sheetLabel + "の【" + [...item.rows].join("、") + "】に記入しました。\n" +
        "ご確認の上、発送手配をお願いいたします。"
    };
  });
}

// =============================================
// LINE Messaging API
// =============================================

function fetchLineGroupName_(groupId) {
  const token = PropertiesService.getScriptProperties().getProperty("LINE_CHANNEL_TOKEN");
  if (!token) return null;
  try {
    const res = UrlFetchApp.fetch(
      "https://api.line.me/v2/bot/group/" + groupId + "/summary",
      { method: "get", headers: { "Authorization": "Bearer " + token }, muteHttpExceptions: true }
    );
    if (res.getResponseCode() === 200) return JSON.parse(res.getContentText()).groupName;
  } catch (e) { Logger.log("Group name error: " + e.toString()); }
  return null;
}

function pushLineMessage_(toId, text, retryKey) {
  const token = PropertiesService.getScriptProperties().getProperty("LINE_CHANNEL_TOKEN");
  if (!token) {
    Logger.log("pushLineMessage_ SKIPPED: LINE_CHANNEL_TOKEN is empty");
    return -1;
  }
  try {
    const headers = { "Content-Type": "application/json", "Authorization": "Bearer " + token };
    if (retryKey) headers["X-Line-Retry-Key"] = retryKey;
    const res = UrlFetchApp.fetch("https://api.line.me/v2/bot/message/push", {
      method: "post",
      headers,
      payload: JSON.stringify({ to: toId, messages: [{ type: "text", text: text }] }),
      muteHttpExceptions: true
    });
    const status = res.getResponseCode();
    Logger.log("LINE push status: " + status);
    if (status === 409 && retryKey &&
        Object.keys(res.getAllHeaders()).some(key => key.toLowerCase() === "x-line-accepted-request-id")) return 200;
    return status;
  } catch (e) {
    Logger.log("LINE push failed");
    return 0;
  }
}

function createJsonResponse_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// =============================================
// カスタムメニュー（スプレッドシートを開いたとき）
// =============================================

function onOpen(e) {
  requireManagementSheet_();
  SpreadsheetApp.getUi()
    .createMenu("発送システム")
    .addItem("✅ チェックした行を一括承認する", "approveCheckedRows")
    .addItem("選択行を承認する", "approveSelectedRow")
    .addItem("直近の承認文面を再表示", "reopenLastApprovalResult")
    .addSeparator()
    .addItem("承認待ちシートの列を並べ替える", "migratePendingColumns")
    .addItem("承認待ちシートを整形", "formatPendingSheet")
    .addToUi();

  const spreadsheet = e?.source;
  if (!spreadsheet) return;

  const cfg = getConfig_();
  if (spreadsheet.getId() !== cfg.SPREADSHEET_ID.trim()) return;

  try {
    const sheet = spreadsheet.getSheetByName(cfg.SHEET_NAME_PENDING);
    if (!sheet) return;
    const layout = readPendingLayout_(sheet);
    const needsDateFormat = sheet.getLastRow() > 1 &&
      sheet.getRange(2, layout.columns.recvAt).getNumberFormat() !== PENDING_RECEIPT_DATE_FORMAT;
    if (layout.order !== PENDING_ORDER || needsDateFormat) migratePendingSheet_(sheet);
  } catch (error) {
    Logger.log("承認待ちシートの列移行に失敗しました: " + error.message);
    spreadsheet.toast("発送システムの「承認待ちシートの列を並べ替える」から再実行できます。", "承認待ちシート");
  }
}

// =============================================
// メニューから承認する（住所1件 or 複数で分岐）
// =============================================

function approveCheckedRows() {
  approvePendingRows_(true);
}

function approveSelectedRow() {
  approvePendingRows_(false);
}

function approvePendingRows_(checkedOnly) {
  const ss = requireManagementSheet_();
  const ui = SpreadsheetApp.getUi();
  const cfg = getConfig_();
  const sheet = SpreadsheetApp.getActiveSheet();
  if (!sheet || sheet.getName() !== cfg.SHEET_NAME_PENDING || sheet.getParent().getId() !== ss.getId()) {
    ui.alert("エラー", "管理用の承認待ちシートから承認してください。", ui.ButtonSet.OK);
    return;
  }

  const { columns } = readPendingLayout_(sheet);
  const values = sheet.getDataRange().getValues();
  const selected = new Set();
  if (checkedOnly) {
    for (let i = 1; i < values.length; i++) {
      const row = values[i];
      const status = String(row[columns.status - 1] || "").trim();
      if (row[columns.approval - 1] === true && !isApprovedPendingStatus_(status)) selected.add(i + 1);
    }
  } else {
    const ranges = SpreadsheetApp.getActiveRangeList()?.getRanges() || [];
    for (const range of ranges) {
      for (let row = Math.max(2, range.getRow()); row <= Math.min(values.length, range.getLastRow()); row++) {
        selected.add(row);
      }
    }
  }
  if (!selected.size) {
    const message = checkedOnly
      ? "承認にチェックが入った未処理の行がありません。"
      : "承認する商品の行にあるセルを選択してください。";
    ui.alert("確認", message, ui.ButtonSet.OK);
    return;
  }
  const requests = new Map();
  const skipped = [];
  for (const rowIndex of [...selected].sort((a, b) => a - b)) {
    const row = values[rowIndex - 1];
    const requestId = String(row[columns.reqId - 1] || "");
    const status = String(row[columns.status - 1] || "").trim();
    const brand = String(row[columns.shopName - 1] || "").trim();
    const product = String(row[columns.prodName - 1] || "商品名未入力");
    const label = rowIndex + "行目　" + brand + " / " + product;
    if (!requestId || isApprovedPendingStatus_(status) || status === "処理中...") {
      const reason = !requestId ? "管理番号が空欄" : status;
      skipped.push(rowIndex + "行目　" + reason);
      continue;
    }
    const shopInfo = resolveShopInfoByName_(ss, brand);
    if (!shopInfo.found) {
      skipped.push(label + "（" + shopInfo.issue + "）");
      continue;
    }

    const creatorId = row[columns.creatorId - 1];
    const realName = row[columns.realName - 1];
    const userId = String(row[columns.userId - 1] || "").trim();
    const addrCheckText = String(row[columns.addrCheck - 1] || "");
    const addressConfirmed = addrCheckText.includes("変更なし") || addrCheckText.includes("登録済");
    const allowExistingAddress = addrCheckText === "変更なし" || addrCheckText.includes("変更なし（既存住所）");
    const destinationKey = JSON.stringify([requestId, creatorId, realName, addressConfirmed, userId, allowExistingAddress]);
    let request = requests.get(destinationKey);
    if (!request) {
      request = { requestId, rows: [], labels: [], address: lookupAddress_(ss, creatorId, realName, addressConfirmed, userId, allowExistingAddress) };
      requests.set(destinationKey, request);
    }
    request.rows.push({ rowIndex, key: approvalRowKey_(row, columns), requiresCheck: checkedOnly });
    request.labels.push(label);
  }

  const ready = [];
  for (const { requestId, rows, labels, address } of requests.values()) {
    if (address.isFound) {
      ready.push({ requestId, rows, labels, candidates: address.multiple ? address.candidates : [address] });
    } else {
      skipped.push(labels.join("、") + "（" + address.address + "）");
    }
  }
  const skippedMessage = skipped.length ? "\n\n今回の承認対象外\n" + skipped.join("\n") : "";
  if (!ready.length) {
    ui.alert("確認", "承認できる行がありません。" + skippedMessage, ui.ButtonSet.OK);
    return;
  }
  const title = checkedOnly ? "チェックした行の一括承認" : "選択行の承認";
  if (ready.some(request => request.candidates.length > 1)) {
    showBatchAddressDialog_(ready, skippedMessage, title);
    return;
  }

  const preview = ready.map(request =>
    request.labels.join("\n") + "\nお届け先　" + formatDeliveryAddress_(request.candidates[0])
  ).join("\n\n");
  const answer = ui.alert(title, preview + skippedMessage, ui.ButtonSet.YES_NO);
  if (answer !== ui.Button.YES) return;
  const jobs = ready.map(({ requestId, rows, candidates }) => ({ requestId, rows, destination: candidates[0] }));
  const result = executeSelectedApprovals_(ss, sheet, jobs);
  showApprovalResultDialog_(result, skippedMessage);
}

function approvalRowKey_(row, columns) {
  return JSON.stringify(["reqId", "recvAt", "shopName", "creatorId", "realName", "userId", "addrCheck",
    "prodName", "prodUrl", "prodVar", "prodDetail", "groupId"].map(key => String(row[columns[key] - 1] ?? "")));
}

function executeSelectedApprovals_(ss, sheet, jobs) {
  const results = jobs.map(job => {
    if (!Array.isArray(job.rows) || !job.rows.length || !job.destination?.address) {
      return { success: false, message: "承認行またはお届け先を確認してください。" };
    }
    try {
      return executeApproval_(ss, sheet, job.requestId, job.destination, job.rows);
    } catch (error) {
      Logger.log("承認処理でエラーが発生しました。");
      const rows = job.rows.map(row => row.rowIndex).join("、");
      return { success: false, message: rows + "行目の承認処理が中断されました。転記先とステータスを確認してください。" };
    }
  });
  return {
    success: results.every(result => result.success),
    message: results.map(result => result.message).join("\n\n"),
    shopNotifications: buildShopNotifications_(results)
  };
}

const LAST_APPROVAL_CACHE_KEY_ = "last_approval_result_v1";
const LAST_APPROVAL_CACHE_SECONDS_ = 21600;
const LAST_APPROVAL_MANIFEST_KEY_ = "last_approval_result_v2_manifest";
const LAST_APPROVAL_CHUNK_PREFIX_ = "last_approval_result_v2_chunk_";
const LAST_APPROVAL_CHUNK_SIZE_ = 8000;

function approvalResultDate_(date) {
  return Utilities.formatDate(date, "Asia/Tokyo", "yyyy/MM/dd HH:mm");
}

/** 保存済みの結果以外の分割データを自動削除する。ユーザーロック内で呼び出す。 */
function cleanupLastApprovalChunks_(store, keepPrefix) {
  try {
    for (const key of store.getKeys()) {
      if (key.startsWith(LAST_APPROVAL_CHUNK_PREFIX_) && (!keepPrefix || !key.startsWith(keepPrefix))) {
        store.deleteProperty(key);
      }
    }
  } catch (error) {
    Logger.log("承認文面の旧保存データを整理できませんでした。");
  }
}

/** 1プロパティの容量制限に収まるよう圧縮・分割し、完成後に参照先を切り替える。 */
function writeLastApprovalResult_(store, record) {
  const oldManifest = JSON.parse(store.getProperty(LAST_APPROVAL_MANIFEST_KEY_) || "null");
  cleanupLastApprovalChunks_(store, oldManifest?.prefix);
  const blob = Utilities.newBlob(JSON.stringify(record), "application/json");
  const encoded = Utilities.base64Encode(Utilities.gzip(blob, "approval.json.gz").getBytes());
  const prefix = LAST_APPROVAL_CHUNK_PREFIX_ + Utilities.getUuid() + "_";
  const chunks = {};
  let count = 0;
  for (let offset = 0; offset < encoded.length; offset += LAST_APPROVAL_CHUNK_SIZE_) {
    chunks[prefix + count++] = encoded.slice(offset, offset + LAST_APPROVAL_CHUNK_SIZE_);
  }
  // 新規保存が途中で失敗しても、前の承認結果を再表示できるようにする。
  try {
    store.setProperties(chunks);
    store.setProperty(LAST_APPROVAL_MANIFEST_KEY_, JSON.stringify({ prefix, count }));
  } catch (error) {
    // 書き込みが中断された場合も、有効な参照先だけを残す。
    const active = JSON.parse(store.getProperty(LAST_APPROVAL_MANIFEST_KEY_) || "null");
    cleanupLastApprovalChunks_(store, active?.prefix);
    if (active?.prefix !== prefix) throw error;
  }
  cleanupLastApprovalChunks_(store, prefix);
  try {
    CacheService.getUserCache()?.remove(LAST_APPROVAL_CACHE_KEY_);
  } catch (error) {
    // 旧キャッシュは最長6時間で消えるため、永続保存の成功には影響しない。
  }
}

/** 旧版の一時保存が残っていれば、初回の再表示またはコピー時に引き継ぐ。 */
function readLastApprovalResult_(store) {
  const properties = store.getProperties();
  const manifest = properties[LAST_APPROVAL_MANIFEST_KEY_];
  if (manifest) {
    const { prefix, count } = JSON.parse(manifest);
    if (!prefix?.startsWith(LAST_APPROVAL_CHUNK_PREFIX_) || !Number.isInteger(count) || count < 1) {
      throw new Error("承認文面の保存情報が不正です。");
    }
    const chunks = [];
    for (let i = 0; i < count; i++) {
      const chunk = properties[prefix + i];
      if (!chunk) throw new Error("承認文面の保存データが不足しています。");
      chunks.push(chunk);
    }
    const blob = Utilities.newBlob(Utilities.base64Decode(chunks.join("")), "application/gzip");
    return JSON.parse(Utilities.ungzip(blob).getDataAsString("UTF-8"));
  }

  const cached = CacheService.getUserCache()?.get(LAST_APPROVAL_CACHE_KEY_);
  const legacy = cached ? JSON.parse(cached) : null;
  if (!legacy?.result?.shopNotifications?.length || !(legacy.expiresAt > Date.now())) return null;
  legacy.result.approvedAt = approvalResultDate_(new Date(legacy.expiresAt - LAST_APPROVAL_CACHE_SECONDS_ * 1000));
  const record = { result: legacy.result, skippedMessage: legacy.skippedMessage || "" };
  writeLastApprovalResult_(store, record);
  return record;
}

function saveLastApprovalResult_(result, skippedMessage) {
  // 転記やチャット用文面が1件も作れなかった承認では、前回の文面を保持する。
  if (!result?.shopNotifications?.length) return false;
  result.approvedAt = approvalResultDate_(new Date());
  result.reopenAvailable = false;
  const lock = LockService.getUserLock();
  if (!lock.tryLock(5000)) return false;
  try {
    result.approvalResultId = Utilities.getUuid();
    result.reopenAvailable = true;
    writeLastApprovalResult_(PropertiesService.getUserProperties(), { result, skippedMessage: skippedMessage || "" });
    return true;
  } catch (error) {
    result.reopenAvailable = false;
    Logger.log("承認文面を保存できませんでした。");
    return false;
  } finally {
    lock.releaseLock();
  }
}

function reopenLastApprovalResult() {
  requireManagementSheet_();
  const ui = SpreadsheetApp.getUi();
  const lock = LockService.getUserLock();
  if (!lock.tryLock(5000)) {
    ui.alert("確認", "承認文面を保存中です。少し待ってから再表示してください。", ui.ButtonSet.OK);
    return;
  }
  let record;
  let readFailed = false;
  try {
    record = readLastApprovalResult_(PropertiesService.getUserProperties());
  } catch (error) {
    readFailed = true;
    Logger.log("承認文面を読み込めませんでした。");
  } finally {
    lock.releaseLock();
  }
  if (readFailed) {
    ui.alert("確認", "承認文面を読み込めませんでした。時間をおいて再表示してください。", ui.ButtonSet.OK);
    return;
  }
  if (!record?.result?.shopNotifications?.length) {
    ui.alert("確認", "再表示できる直近の承認文面がありません。", ui.ButtonSet.OK);
    return;
  }
  record.result.reopenAvailable = true;
  showApprovalResultDialog_(record.result, record.skippedMessage || "", false);
}

/** 同じ承認結果に属する文面のコピー状態だけを、保存済みの結果に反映する。 */
function markApprovalMessageCopied(resultId, messageIndex) {
  requireManagementSheet_();
  if (typeof resultId !== "string" || !Number.isInteger(messageIndex) || messageIndex < 0) return false;
  const lock = LockService.getUserLock();
  if (!lock.tryLock(5000)) return false;
  try {
    const store = PropertiesService.getUserProperties();
    const record = readLastApprovalResult_(store);
    const item = record?.result?.shopNotifications?.[messageIndex];
    if (record?.result?.approvalResultId !== resultId || !item) return false;
    if (item.copied) return true;
    item.copied = true;
    writeLastApprovalResult_(store, record);
    return true;
  } catch (error) {
    return false;
  } finally {
    lock.releaseLock();
  }
}

function doSelectedApprovals(jobs, skippedMessage) {
  const ss = requireManagementSheet_();
  const sheet = ss.getSheetByName(getConfig_().SHEET_NAME_PENDING);
  if (!sheet) {
    return { success: false, message: "管理用の承認待ちシートから承認してください。" };
  }
  const result = executeSelectedApprovals_(ss, sheet, jobs);
  saveLastApprovalResult_(result, skippedMessage || "");
  return result;
}

function htmlEscape_(str) {
  return String(str || "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function approvalResultStyles_() {
  return 'body{font:14px sans-serif;padding:12px;color:#1e293b}' +
    '.shop-message{border:1px solid #cbd5e1;border-radius:8px;padding:12px;margin:12px 0;transition:background-color .15s,border-color .15s}' +
    '.shop-message.is-copied{border-color:#22c55e;background:#f0fdf4}' +
    '.shop-header{display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap}' +
    '.shop-message h4{margin:0;font-size:15px}' +
    '.sheet-link{font-size:12px;font-weight:600;color:#1d4ed8;text-decoration:none;border:1px solid #bfdbfe;background:#eff6ff;padding:3px 8px;border-radius:4px}' +
    '.sheet-link:hover{background:#dbeafe}' +
    '.shop-message .tab{margin:4px 0 8px;color:#475569;font-size:13px}' +
    '.summary-list{margin:0 0 8px;padding:8px 10px 8px 24px;background:#f8fafc;border:1px solid #e2e8f0;border-radius:4px;font-size:12px;line-height:1.5;color:#334155}' +
    '.shop-message textarea{display:block;width:100%;box-sizing:border-box;min-height:92px;resize:vertical;' +
    'padding:8px;font:14px/1.5 sans-serif;border:1px solid #94a3b8;border-radius:4px;margin:6px 0 10px}' +
    'button{margin:4px 8px 4px 0;padding:6px 12px;cursor:pointer}.copy-button{background:#1d4ed8;color:white;border:0;border-radius:4px}' +
    '.copy-status{font-size:12px;color:#334155}.copy-status.is-copied{color:#15803d;font-weight:600}' +
    'details{margin:16px 0}pre{white-space:pre-wrap;overflow-wrap:anywhere;font:13px/1.5 sans-serif}';
}

/** 承認結果を表示し、店舗ごとに送信用文面をコピーできる共通画面。 */
function approvalResultPanel_() {
  return `<section id="approval-result" hidden>
    <h3 id="result-title"></h3>
    <p id="approval-date" hidden></p>
    <div id="shop-messages"></div>
    <details id="approval-details"><summary>転記結果の詳細</summary><pre id="result-detail"></pre></details>
    <button type="button" onclick="google.script.host.close()">閉じる</button>
  </section>
  <script>
    function renderApprovalResult(result, skipped) {
      const confirmation = document.getElementById('approval-confirmation');
      if (confirmation) confirmation.hidden = true;

      document.getElementById('approval-result').hidden = false;
      document.getElementById('result-title').textContent = result.success ? '承認処理が完了しました' : '処理結果をご確認ください';
      const approvalDate = document.getElementById('approval-date');
      approvalDate.textContent = result.approvedAt ? '承認日時：' + result.approvedAt : '';
      approvalDate.hidden = !result.approvedAt;
      document.getElementById('result-detail').textContent = result.message + (skipped || '');

      const container = document.getElementById('shop-messages');
      container.replaceChildren();
      const messages = result.shopNotifications || [];
      if (messages.length) {
        const label = document.createElement('p');
        label.textContent = '店舗ごとに内容を確認して「文面をコピー」を押し、LINEに貼り付けてください。' +
          (result.reopenAvailable
            ? '（次の承認まで「発送システム ＞ 直近の承認文面を再表示」から再表示できます）'
            : '再表示用に保存できなかったため、この画面を閉じる前に必要な文面をコピーしてください。');
        container.append(label);
      }

      for (const [messageIndex, item] of messages.entries()) {
        const card = document.createElement('section');
        card.className = 'shop-message';
        const header = document.createElement('div');
        header.className = 'shop-header';
        const heading = document.createElement('h4');
        heading.textContent = item.shopName;
        header.append(heading);
        if (item.sheetUrl && item.sheetUrl.indexOf('https://docs.google.com/spreadsheets/') === 0) {
          const link = document.createElement('a');
          link.className = 'sheet-link';
          link.href = item.sheetUrl;
          link.target = '_blank';
          link.rel = 'noopener noreferrer';
          link.textContent = '発送シートを開く ↗';
          header.append(link);
        }

        const tab = document.createElement('p');
        tab.className = 'tab';
        tab.textContent = item.sheetTitle || '';
        card.append(header, tab);

        if (Array.isArray(item.summaries) && item.summaries.length) {
          const summaryList = document.createElement('ul');
          summaryList.className = 'summary-list';
          for (const line of item.summaries) {
            const li = document.createElement('li');
            li.textContent = line;
            summaryList.append(li);
          }
          card.append(summaryList);
        }

        const textarea = document.createElement('textarea');
        textarea.readOnly = true;
        textarea.rows = Math.min(Math.max(item.message.split(String.fromCharCode(10)).length + 1, 5), 14);
        textarea.value = item.message;
        textarea.setAttribute('aria-label', item.shopName + 'への送信用文面');
        const button = document.createElement('button');
        button.type = 'button';
        button.className = 'copy-button';
        button.textContent = '文面をコピー';
        const status = document.createElement('span');
        status.className = 'copy-status';
        status.setAttribute('role', 'status');
        function showCopied() {
          card.classList.add('is-copied');
          status.classList.add('is-copied');
          status.textContent = '✓ コピー済み';
        }
        if (item.copied) showCopied();

        button.addEventListener('click', async () => {
          textarea.focus();
          textarea.select();
          let copied = false;
          try {
            // Apps Scriptのダイアログ内でもユーザー操作からコピーを試す。
            copied = document.execCommand('copy');
          } catch (error) {}
          if (!copied && navigator.clipboard) {
            try {
              await navigator.clipboard.writeText(textarea.value);
              copied = true;
            } catch (error) {}
          }
          if (copied) {
            showCopied();
            if (result.reopenAvailable && result.approvalResultId) {
              const showSaveFailure = () => { status.textContent = '✓ コピー済み（再表示への記録は保存できませんでした）'; };
              google.script.run.withSuccessHandler(saved => { if (!saved) showSaveFailure(); })
                .withFailureHandler(showSaveFailure).markApprovalMessageCopied(result.approvalResultId, messageIndex);
            }
          } else {
            status.textContent = '文面を選択しました。Ctrl+C（Macは⌘C）でコピーしてください。';
          }
        });

        card.append(textarea, button, status);
        container.append(card);
      }
      document.getElementById('approval-details').open = !result.success || !messages.length;
    }
  </script>`;
}

function showApprovalResultDialog_(result, skippedMessage, shouldSave = true) {
  if (shouldSave) saveLastApprovalResult_(result, skippedMessage);
  const resultJson = JSON.stringify(result).replace(/</g, "\\u003c");
  const skippedJson = JSON.stringify(skippedMessage).replace(/</g, "\\u003c");
  const html = HtmlService.createHtmlOutput(
    '<!DOCTYPE html><html><head><meta charset="UTF-8"><style>' + approvalResultStyles_() +
    '</style></head><body>' + approvalResultPanel_() +
    '<script>renderApprovalResult(' + resultJson + ',' + skippedJson + ');</script></body></html>'
  ).setWidth(690).setHeight(520);
  SpreadsheetApp.getUi().showModalDialog(html, result.success ? "承認完了" : "処理結果の確認");
}

function showBatchAddressDialog_(requests, skippedMessage, title) {
  const requestsJson = JSON.stringify(requests).replace(/</g, "\\u003c");
  const sections = requests.map((request, index) => {
    const labels = request.labels.map(htmlEscape_).join("<br>");
    const choices = request.candidates.map((candidate, position) =>
      '<option value="' + position + '">' +
        htmlEscape_((candidate.label ? candidate.label + "　" : "") + formatDeliveryAddress_(candidate)) + '</option>'
    ).join("");
    const address = request.candidates.length === 1
      ? '<p>お届け先　' + htmlEscape_(formatDeliveryAddress_(request.candidates[0])) + '</p>'
      : '<label>お届け先 <select id="address-' + index + '" required><option value="">住所を選択</option>' + choices + '</select></label>';
    return '<fieldset><legend>' + labels + '</legend>' + address + '</fieldset>';
  }).join("");

  const html = HtmlService.createHtmlOutput(
    '<!DOCTYPE html><html><head><meta charset="UTF-8"><style>' +
    approvalResultStyles_() + 'fieldset{margin:0 0 12px;border:1px solid #cbd5e1}' +
    'select{max-width:100%;padding:4px}p{white-space:pre-wrap}' +
    '</style></head><body><div id="approval-confirmation"><h3>お届け先を確認して承認</h3>' +
    '<form onsubmit="submitApproval(event)">' + sections + '<p>' + htmlEscape_(skippedMessage.trim()) + '</p>' +
    '<button type="submit">表示した商品を承認する</button>' +
    '<button type="button" onclick="google.script.host.close()">キャンセル</button>' +
    '<p id="message" role="status"></p></form></div>' + approvalResultPanel_() + '<script>' +
    'const requests = ' + requestsJson + ';' +
    'const skipped = ' + JSON.stringify(skippedMessage).replace(/</g, "\\u003c") + ';' +
    'function submitApproval(event) {' +
    '  event.preventDefault();' +
    '  const buttons = document.querySelectorAll("#approval-confirmation button");' +
    '  buttons.forEach(button => button.disabled = true);' +
    '  document.getElementById("message").textContent = "処理中…";' +
    '  const jobs = requests.map((request,index) => ({requestId:request.requestId,rows:request.rows,' +
    '    destination:request.candidates[Number(document.getElementById("address-" + index)?.value ?? 0)]}));' +
    '  google.script.run.withSuccessHandler(result => { renderApprovalResult(result, skipped); })' +
    '    .withFailureHandler(error => { document.getElementById("message").textContent=error.message;' +
    '      buttons.forEach(button => button.disabled=false); }).doSelectedApprovals(jobs, skipped);' +
    '}' + '</script></body></html>'
  ).setWidth(690).setHeight(520);
  SpreadsheetApp.getUi().showModalDialog(html, title);
}

/**
 * 住所選択ポップアップから呼ばれる。選択した発送先で承認処理を実行する。
 * @param {string} requestId
 * @param {{address: string, postalCode?: string, phone?: string}|string} selectedAddress ユーザーが選んだ発送先
 * @returns {{ success: boolean, message: string }}
 */
function doFinalApproval_(requestId, selectedAddress) {
  const ss          = requireManagementSheet_();
  const cfg         = getConfig_();
  const pendingSheet = ss.getSheetByName(cfg.SHEET_NAME_PENDING);
  if (!pendingSheet) return { success: false, message: "エラー: 承認待ちシートが見つかりません。" };
  return executeApproval_(ss, pendingSheet, requestId, selectedAddress);
}
