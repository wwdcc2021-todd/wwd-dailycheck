/**
 * 五味鼎 每日例行檢查 — 伺服端（Google Apps Script）
 *
 * 登入改為呼叫叫貨系統（WWD Order Team V60）的 verify-only 端點，
 * 不再讀取 WWD order DB、不再使用 PEPPER、也不自行驗算雜湊。
 * 端點不發工作階段，成功後由本系統自行核發權杖（CacheService，6 小時）。
 *
 * 檢查紀錄寫入 Daily Check 自有資料庫「五味鼎 Daily Check 資料庫」
 * （opening_checks），絕不寫入 WWD Food Cost 或叫貨系統檔案。
 * 不自動建立試算表。
 *
 * 檢查照片寫入 Drive「daily check」> photos > <店名> 子資料夾
 * （可用 Script Property PHOTO_FOLDER_ID 覆寫 photos 根目錄）。
 * 送出後的 PDF 報告寫入 daily check > reports > <店名>。
 * 不變更分享設定。
 *
 * 絕不記錄密碼。不要拿真實帳號測試登入（失敗次數與叫貨系統共用：
 * 連錯 5 次會兩邊一起鎖定 15 分鐘）。
 */

var VERIFY_LOGIN_URL_DEFAULT = 'https://script.google.com/macros/s/AKfycbyC0lznybmsUKMzuvs8y-djN4Pn-J92pwM7PolmniMaCbkSCNu-EtM5nhggfnOPV9DmOQ/exec'; // v55：改用叫貨系統 DmOQ 正式部署（V111+ 會回傳 front_supervisor／kitchen_supervisor 等新角色；舊 …oQru0lQ 部署是舊版，新角色一律回 user）
var SESSION_TTL_SECONDS = 21600;
// v90：「五味鼎 Daily Check 資料庫」試算表退休（Todd 12/10 12:37 AM CT 電話）：本檔不再有它的 id，也不開它。
var DB_TAB_NAME = 'opening_checks';
var PHOTO_PARENT_FOLDER_ID = '1inWqA7matlpTG41aA-qZ5TrJpChvbe7F';
var PHOTO_FOLDER_ID_DEFAULT = '1ssm84lAppM_fvmb4szR2rmRY7cDGYu8u';
var REPORTS_FOLDER_ID_DEFAULT = '1jGBrA5WZw4-_jtho7mS820S4C9e3m5vt';
/** photos/<店名> 預設 ID；找不到時改以資料夾名稱在 photos 底下尋找或建立。 */
var STORE_PHOTO_FOLDER_IDS = {
  plano: '185vHH-z6vXie12Ps0Mb7s2QpZ_cwXOUc',
  lewisville: '1vXoFRiHscVlVLud6CdYM63PI0kKdh1Mz',
  fortworth: '1e4hIsc19xmvg1sGpggkFR3G4U5eB_Kzr'
};
/** reports/<店名> 預設 ID；找不到時改以資料夾名稱在 reports 底下尋找或建立。 */
var STORE_REPORT_FOLDER_IDS = {
  plano: '1XYotJaMZqztJpnvEomKthriBzTfRce-P',
  lewisville: '1lMHe_F7mu_7_S0Dt60r4qMNCu7B8EMGP',
  fortworth: '1by6qsniWL0BaDGTtdpXKNpX3ArkzBz4r'
};
var TZ = 'America/Chicago';
var PENDING = '待補';
/** Spreadsheet timezone for 五味鼎 Daily Check 資料庫. Confirmed 2026-12-05 via Sheets API: Etc/GMT (not America/Chicago). */
var SHEET_TZ_DEFAULT_ = 'Etc/GMT';
var cachedSpreadsheetTimeZone_ = '';

/**
 * Timezone used to interpret Date objects from Sheet getValues().
 * Writers store America/Chicago wall-clock as naive datetimes; the Sheet TZ is Etc/GMT,
 * so formatDate(date, 'America/Chicago') shifts the clock 5–6 hours (and can move the date back one day).
 * Format those Dates in the spreadsheet timezone to keep the stored wall-clock. True instants
 * (new Date(), ISO strings with Z/offset, Drive timestamps) still use TZ America/Chicago.
 */
function spreadsheetTimeZone_() {
  return SHEET_TZ_DEFAULT_;   // v90：不再開資料庫試算表；固定用它的時區設定 Etc/GMT（12/10 讀到的值），舊 Date 值的格式化不變
}

function formatDateInTz_(date, tz, pattern) {
  if (!(date instanceof Date) || isNaN(date.getTime())) return '';
  tz = String(tz || '').trim() || TZ;
  pattern = String(pattern || 'yyyy-MM-dd HH:mm');
  try {
    if (typeof Utilities !== 'undefined' && Utilities.formatDate) {
      return Utilities.formatDate(date, tz, pattern);
    }
  } catch (e0) {}
  try {
    var parts = new Intl.DateTimeFormat('en-CA', {
      timeZone: tz,
      year: 'numeric',
      month: '2-digit',
      day: '2-digit',
      hour: '2-digit',
      minute: '2-digit',
      second: '2-digit',
      hourCycle: 'h23'
    }).formatToParts(date);
    var map = {};
    var i;
    for (i = 0; i < parts.length; i++) map[parts[i].type] = parts[i].value;
    if (!map.year || !map.month || !map.day) return '';
    var ymd = map.year + '-' + map.month + '-' + map.day;
    var hm = (map.hour || '00') + ':' + (map.minute || '00');
    var hms = hm + ':' + (map.second || '00');
    if (pattern === 'yyyy-MM-dd') return ymd;
    if (pattern === 'HH:mm') return hm;
    if (pattern === 'yyyy-MM-dd HH:mm:ss') return ymd + ' ' + hms;
    return ymd + ' ' + hm;
  } catch (e1) {
    return '';
  }
}

/** Parse an ISO-8601 instant (Z or ±offset). Naive 'yyyy-MM-dd HH:mm:ss' is not an instant. */
function isoInstantDate_(s) {
  var t = String(s == null ? '' : s).trim();
  if (!t) return null;
  if (!/^\d{4}-\d{2}-\d{2}[T ]\d{2}:\d{2}(?::\d{2}(?:\.\d+)?)?(Z|[+-]\d{2}:?\d{2})$/.test(t)) return null;
  if (t.indexOf('T') < 0) t = t.replace(' ', 'T');
  var d = new Date(t);
  return isNaN(d.getTime()) ? null : d;
}

function chicagoWallClockMs_(s) {
  var m = String(s == null ? '' : s).trim().match(/^(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)?/);
  if (!m) return 0;
  return new Date(
    Number(m[1]), Number(m[2]) - 1, Number(m[3]),
    Number(m[4] || 0), Number(m[5] || 0), Number(m[6] || 0)
  ).getTime();
}

/**
 * v58：Sheet 的日期／時間儲存格一律用「儲存格顯示的文字」當作牆上時間（wall-clock），不再把 JS Date 換算時區。
 * 原因：getValues() 對時間儲存格回傳的 Date，其時間點是用哪個時區建立的（試算表、腳本專案、1899 年歷史位移）
 * 與 v57 用 spreadsheetTimeZone_() 去格式化的時區不一定相同，線上實測差 8 小時（21:08 顯示成 13:08）。
 * Google 官方建議的做法就是改用 getDisplayValue(s)。顯示文字不是日期時間樣式（例如 12 小時制、m/d/yyyy）時才退回 Date 路徑。
 */
var WALL_DISPLAY_DATETIME_RE_ = /^\d{4}-\d{1,2}-\d{1,2}[ T]\d{1,2}:\d{2}(?::\d{2})?$/;
var WALL_DISPLAY_DATE_RE_ = /^\d{4}-\d{1,2}-\d{1,2}$/;
var WALL_DISPLAY_TIME_RE_ = /^\d{1,2}:\d{2}(?::\d{2})?$/;

function wallClockDisplayText_(display) {
  var d = String(display == null ? '' : display).trim();
  if (!d) return '';
  if (WALL_DISPLAY_DATETIME_RE_.test(d) || WALL_DISPLAY_DATE_RE_.test(d) || WALL_DISPLAY_TIME_RE_.test(d)) return d;
  return '';
}

/** values / displays 為同形狀的 getValues() / getDisplayValues()；把 Date 儲存格換成顯示文字（就地修改並回傳 values）。 */
function wallClockMergeRow_(values, displays) {
  if (!values || !displays) return values;
  for (var c = 0; c < values.length; c++) {
    var v = values[c];
    if (v instanceof Date) {
      var w = wallClockDisplayText_(displays[c]);
      if (w) values[c] = w;
    }
  }
  return values;
}

function wallClockMergeValues_(values, displays) {
  if (!values || !displays) return values;
  for (var r = 0; r < values.length; r++) wallClockMergeRow_(values[r], displays[r]);
  return values;
}

/** 畫面右下／底部版本標籤用。之後升版只改這兩行，doGet 會注入 Login.html。 */
var APP_VERSION = 'v112';
var APP_BUILD_DATE = '2026-12-15';
var APP_BUILD_TIME = '22:11';   // v111：最終建置的 CST 時間（寫死，執行時不讀系統時間）
/** Nightly Closing 測試用相簿選圖。官方上線前改為 false，即可關閉按鈕與測試標記。 */
var ENABLE_TEST_PHOTO_PICKER = true;

/**
 * 主畫面功能項目（穩定 id，順序與主畫面按鈕一致）。
 * morning = 前台早上例行檢查
 * pre_open = 開店前檢查（v99）
 * evening = 前台晚上例行檢查
 * restaurant_audit = 餐館 Audit
 * xlb_night = 小籠包廚房夜間衛生檢查
 * inner_kitchen_night = 內廚房衛生夜間衛生檢查
 * check_records = 檢查紀錄
 * weekly_meeting = 會議秘書
 * closing = Totals Report（收店結帳）
 * server_tips = 服務生小費查詢
 * audit_results = 稽核結果
 * checkin = 出勤系統
 * dashboard = 檢視儀表板
 * v54：誰看得到哪一項，只由下面 FEATURE_ROLES_V54 決定（每項明列角色，不用等級比大小）。
 */
var HOME_MENU_ITEMS = [
  'morning',
  'pre_open',
  'evening',
  'restaurant_audit',
  'xlb_night',
  'inner_kitchen_night',
  'check_records',
  'weekly_meeting',
  'closing',
  'server_tips',
  'audit_results',
  'checkin',
  'dashboard'
];

/**
 * ===== v54 角色（Todd 2026-12-04 3:54 PM CST，與叫貨系統 WWD Order Team V111 同一套 7 個角色）=====
 * 數字越大權限越大；數字只做說明，權限一律看 FEATURE_ROLES_V54 的明列名單。
 * 角色代碼與叫貨系統 verifyLogin 回傳值一致：owner / manager / fo_manager / bo_manager /
 * front_supervisor / kitchen_supervisor / user。舊值 supervisor（主管）＝ front_supervisor。
 * 畫面只顯示職稱（老闆／經理／supervisor／員工），角色代碼只在後端做權限判斷。
 */
// v110b（Todd 12/15 7:12 PM 電話，最終）：帳號等級存在 Mac dc_accounts.role_weight，登入時由 /auth/lookup 帶回，程式裡不寫死數字。
// 這裡只保留角色代碼清單（沒有數字）。
var ROLE_LEVELS_V54 = {
  owner: null,              // 老闆 Owner
  manager: null,            // 經理 Manager
  fo_manager: null,         // 前台經理 Front Manager
  bo_manager: null,         // 後廚經理 Kitchen Manager
  front_supervisor: null,   // 前台 supervisor
  kitchen_supervisor: null, // 後廚 supervisor
  user: null                // 員工 Staff：不能登入 Daily Check
};
var ROLE_TITLE_V54 = {
  owner: '老闆',
  manager: '經理',
  fo_manager: '經理',
  bo_manager: '經理',
  front_supervisor: 'supervisor',
  kitchen_supervisor: 'supervisor',
  user: '員工'
};
/** 可以登入 Daily Check 的角色（員工 user 不行）。 */
var LOGIN_ROLES_V54 = ['owner', 'manager', 'fo_manager', 'bo_manager', 'front_supervisor', 'kitchen_supervisor'];

/**
 * v54 功能 × 角色 明列名單（主畫面顯示與伺服器 denyUnlessHomeItem_ 共用同一張表）。
 * 與 Login.html 的 WWD_FEATURE_ROLES_V54 必須保持一致。
 * Front Supervisor 不可用：restaurant_audit、xlb_night、inner_kitchen_night、check_records、audit_results、dashboard。
 * Kitchen Supervisor（v55）只可用：xlb_night、inner_kitchen_night（＋頁內 xlb_recent）；Front Supervisor（v55）只可用：morning、evening、weekly_meeting、closing、server_tips、checkin。
 * Kitchen Manager 不可用：closing（Totals Report）、server_tips。
 * xlb_recent / meeting_records 是頁內子功能（不是主畫面按鈕）：推論，待 Todd 確認。
 */
var FEATURE_ROLES_V54 = {
  morning:             ['owner', 'manager', 'fo_manager', 'bo_manager', 'front_supervisor'],
  pre_open:            ['owner', 'manager', 'fo_manager', 'bo_manager', 'front_supervisor'],   // v99：開店前檢查（角色同前台早上檢查；推論，Todd 未指定）
  evening:             ['owner', 'manager', 'fo_manager', 'bo_manager', 'front_supervisor'],
  restaurant_audit:    ['owner', 'manager', 'fo_manager', 'bo_manager'],
  xlb_night:           ['owner', 'manager', 'fo_manager', 'bo_manager', 'kitchen_supervisor'],
  inner_kitchen_night: ['owner', 'manager', 'fo_manager', 'bo_manager', 'kitchen_supervisor'],
  check_records:       ['owner', 'manager', 'fo_manager', 'bo_manager'],
  weekly_meeting:      ['owner', 'manager', 'fo_manager', 'bo_manager', 'front_supervisor'], // v55：後廚 supervisor 移除（Todd 12/4 5:33 PM CST）
  closing:             ['owner', 'manager', 'fo_manager', 'front_supervisor'],
  server_tips:         ['owner', 'manager', 'fo_manager', 'front_supervisor'],
  audit_results:       ['owner', 'manager', 'fo_manager', 'bo_manager'],
  checkin:             ['owner', 'manager', 'fo_manager', 'bo_manager', 'front_supervisor'],
  dashboard:           ['owner', 'manager', 'fo_manager', 'bo_manager'],
  // 頁內子功能
  xlb_recent:          ['owner', 'manager', 'fo_manager', 'bo_manager', 'kitchen_supervisor'],
  meeting_records:     ['owner', 'manager', 'fo_manager', 'bo_manager']
};

/** 叫貨系統回傳的角色（含舊值、中文、別名）→ v54 角色代碼。認不得的值一律當 員工 user（不能登入）。 */
function canonicalRoleV54_(r) {
  var s = String(r == null ? '' : r).trim().toLowerCase().replace(/[\s-]+/g, ' ');
  if (!s) return 'user';
  if (s === 'owner' || s === '老闆' || s === 'boss') return 'owner';
  if (s === 'manager' || s === '經理') return 'manager';
  if (s === 'fo_manager' || s === 'fo manager' || s === 'front_manager' || s === 'front manager' || s === '前台經理') return 'fo_manager';
  if (s === 'bo_manager' || s === 'bo manager' || s === 'kitchen_manager' || s === 'kitchen manager' || s === '後廚經理' || s === '廚房經理') return 'bo_manager';
  if (s === 'front_supervisor' || s === 'front supervisor' || s === 'supervisor' || s === '主管' ||
      s === '前台 supervisor' || s === '前台supervisor' || s === 'front desk supervisor') return 'front_supervisor';
  if (s === 'kitchen_supervisor' || s === 'kitchen supervisor' || s === '後廚 supervisor' || s === '後廚supervisor' ||
      s === '廚房 supervisor' || s === '廚房supervisor') return 'kitchen_supervisor';
  return 'user';
}

function sessionRoleV54_(session) {
  return canonicalRoleV54_(session && session.role);
}

function titleForRoleV54_(role) {
  return ROLE_TITLE_V54[canonicalRoleV54_(role)] || ROLE_TITLE_V54.user;
}

function roleMayLoginV54_(role) {
  return LOGIN_ROLES_V54.indexOf(canonicalRoleV54_(role)) >= 0;
}

/** 這個角色可以用這個功能嗎？只看 FEATURE_ROLES_V54 明列名單；員工 user 一律不行。 */
function featureAllowedV54_(feature, role) {
  var k = canonicalRoleV54_(role);
  if (!roleMayLoginV54_(k)) return false;
  var list = FEATURE_ROLES_V54[String(feature || '').trim()];
  if (!list) return false;
  return list.indexOf(k) >= 0;
}

function homeItemsForRoleV54_(role) {
  var out = [];
  for (var i = 0; i < HOME_MENU_ITEMS.length; i++) {
    if (featureAllowedV54_(HOME_MENU_ITEMS[i], role)) out.push(HOME_MENU_ITEMS[i]);
  }
  return out;
}

/** 舊名稱保留給既有測試與註解參照（v54 起由 FEATURE_ROLES_V54 推導，不再手寫）。 */
var HOME_MENU_ALLOWED_NON_OWNER = homeItemsForRoleV54_('user');
var HOME_MENU_ALLOWED_MANAGER = homeItemsForRoleV54_('manager');
var HOME_MENU_ALLOWED_SUPERVISOR = homeItemsForRoleV54_('front_supervisor');

function isOwnerRole_(role) {
  return canonicalRoleV54_(role) === 'owner';
}

function isManagerRole_(role) {
  return canonicalRoleV54_(role) === 'manager';
}

/** v54：前台或後廚 supervisor（舊值 supervisor 視為前台）。 */
function isSupervisorRole_(role) {
  var k = canonicalRoleV54_(role);
  return k === 'front_supervisor' || k === 'kitchen_supervisor';
}

/**
 * v53：supervisor 在稽核結果頁只看得到這四種檢查類型（順序固定）。
 * 與 Login.html 的同名常數必須保持一致。其他角色不受此限制。
 * v54：supervisor 已沒有「稽核結果」功能（FEATURE_ROLES_V54.audit_results），此限制保留作第二道防線。
 * morning＝前台早上例行檢查（opening_checks）
 * evening＝前台晚上例行檢查（讀取既有 nightly_closing／cash_audit_results；主畫面「前台晚上例行檢查」清單仍待補）
 * xlb_night＝小籠包廚房夜間衛生檢查
 * inner_kitchen_night＝內廚房衛生夜間檢查（尚無分頁，不建表）
 */
var WWD_SUPERVISOR_AUDIT_CHECK_TYPE_IDS = ['morning', 'evening', 'xlb_night', 'inner_kitchen_night', 'pre_open'];

function supervisorMayViewAuditType_(role, typeId) {
  if (!isSupervisorRole_(role)) return true;
  var id = String(typeId || '').trim();
  for (var i = 0; i < WWD_SUPERVISOR_AUDIT_CHECK_TYPE_IDS.length; i++) {
    if (WWD_SUPERVISOR_AUDIT_CHECK_TYPE_IDS[i] === id) return true;
  }
  return false;
}

function denyUnlessSupervisorAuditType_(session, typeId) {
  if (supervisorMayViewAuditType_(session && session.role, typeId)) return null;
  return fail_('FORBIDDEN', '無權查看此稽核類型');
}

function homeMenuItemsForSessionBase_(session) {
  if (!session) return [];
  return homeItemsForRoleV54_(session.role);
}

/** v54：主畫面項目＝FEATURE_ROLES_V54 明列名單（會議秘書也在表內，MEETING_VIEW_ROLES 由同一張表推導）。 */
function homeMenuItemsForSession_(session) {
  if (permLoadedV110_(session)) return permHomeItemsV110_(session);   // v110：權重表讀得到 → 只看權重（取代 FEATURE_ROLES_V54）
  return permFilterHomeItemsV110_(session, homeMenuItemsForSessionBase_(session));   // v110：讀不到 → 原本角色名單＋會議秘書
}

function canOpenHomeItem_(session, itemId) {
  var id = String(itemId || '').trim();
  if (id === 'weekly_meeting' || id === 'meeting_records') return permMeetingAllowedV110_(session, id);   // v110：會議秘書只看權重（002-8 = 0），不看角色
  if (permLoadedV110_(session)) return !!session && permCodeAllowsV110_(session, id);   // v110：只看權重
  var allowed = homeMenuItemsForSessionBase_(session);
  for (var i = 0; i < allowed.length; i++) {
    if (allowed[i] === id) return true;
  }
  return false;
}

function denyUnlessHomeItem_(session, itemId) {
  if (!session) return fail_('NO_SESSION');
  if (!canOpenHomeItem_(session, itemId)) return fail_('FORBIDDEN', '無權使用此功能');
  return null;
}

/** v54：共用端點（例如檢查照片、簽名上傳）只要能用其中一項功能就放行。 */
function denyUnlessAnyHomeItem_(session, itemIds) {
  if (!session) return fail_('NO_SESSION');
  for (var i = 0; i < (itemIds || []).length; i++) {
    if (canOpenHomeItem_(session, itemIds[i])) return null;
  }
  return fail_('FORBIDDEN', '無權使用此功能');
}

/** v54：檢查頁照片／簽名上傳（早上檢查與小籠包夜間檢查共用）。 */
var CHECK_UPLOAD_ITEMS_V54 = ['morning', 'xlb_night', 'inner_kitchen_night', 'pre_open'];   // v92：內廚房頁（權限角色與 xlb_night 相同）

function appVersionLabel_() {
  return '版本 ' + APP_VERSION + ' · ' + APP_BUILD_DATE + ' ' + APP_BUILD_TIME;   // v111：加上建置時間
}

function injectAppVersion_(html) {
  html = String(html == null ? '' : html);
  var label = appVersionLabel_();
  html = html.replace(/(id="wwd-app-version"[^>]*>)([\s\S]*?)(<\/p>)/, '$1' + label + '$3');
  html = html.replace(/(id="wwd-login-version"[^>]*>)([^<]*)/, '$1' + label);   // v111：登入畫面版本字也顯示完整標籤（含日期時間）
  html = html.replace(/__APP_VERSION_LABEL__/g, label);
  html = html.replace(/__APP_VERSION__/g, APP_VERSION);
  html = html.replace(/__APP_BUILD_DATE__/g, APP_BUILD_DATE);
  html = html.replace(/var ENABLE_TEST_PHOTO_PICKER = (true|false);/g, 'var ENABLE_TEST_PHOTO_PICKER = ' + (ENABLE_TEST_PHOTO_PICKER ? 'true' : 'false') + ';');
  return html;
}

/** 店址座標已寫死；來源見 README。shortName 為資料庫「店名」欄。 */
var STORES = [
  { id: 'plano', shortName: 'Plano 1505', name: 'Plano 1505 N Central Expy', address: '1505 N Central Expy, Plano, TX 75075', lat: 33.0199478, lng: -96.7114261 },
  { id: 'lewisville', shortName: 'Lewisville 2505', name: 'Lewisville 2505 S Stemmons Fwy', address: '2505 S Stemmons Fwy, Lewisville, TX 75067', lat: 33.002268, lng: -96.965554 },
  { id: 'fortworth', shortName: 'Fort Worth 3840 NE Loop 820', name: 'Fort Worth 3840 NE Loop 820', address: '3840 NE Loop 820, Fort Worth, TX 76137', lat: 32.838622, lng: -97.292328 }
];

/** 與試算表 opening_checks 第 1 列完全一致。 */
var DB_HEADERS = [
  'submission_id', '送出時間', '店名', '店內位置', '日期', '檢查人', '登入帳號', '角色', '角色代碼',
  '異常項目', '異常數',
  '門口招牌燈箱', '玻璃門入口', '點餐機螢幕讀卡機', '錢箱勾選', '錢箱金額',
  'POS印表機', '前台Cashier桌面ToGo', '可樂機水與冰', '廁所', '廁所清潔紀錄照',
  '桌面桌椅地', '桌面照片1', '桌面照片2', '桌面照片3',
  '地面已掃', '地面已擦',
  '地面掃照片1', '地面掃照片2', '地面掃照片3',
  '地面擦照片1', '地面擦照片2', '地面擦照片3',
  '前台服務生人數', 'Cashier人數', 'Full run人數', 'Bus girl人數',
  '小籠包廚房人數', '後面炒菜廚房人數',
  'GPS緯度', 'GPS經度', '距離店家(公尺)', '定位方式',
  '簽名',
  '門口招牌燈箱 備註', '玻璃門入口 備註', '點餐機螢幕讀卡機 備註', '錢箱 備註',
  'POS印表機 備註', '前台Cashier桌面ToGo 備註', '可樂機水與冰 備註', '廁所 備註',
  '桌面桌椅地 備註', '地面已掃 備註', '地面已擦 備註',
  '前台服務生人數 備註', 'Cashier人數 備註', 'Full run人數 備註', 'Bus girl人數 備註',
  '小籠包廚房人數 備註', '後面炒菜廚房人數 備註',
  '前台服務生人數 評分', 'Cashier人數 評分', 'Full run人數 評分', 'Bus girl人數 評分',
  '小籠包廚房人數 評分', '後面炒菜廚房人數 評分',
  '門市來源',
  '檢查時間',
  '菜單價目表', '菜單價目表照片', '菜單價目表 備註',
  '地面掃擦', '地面掃擦 備註', '地面掃擦照片1', '地面掃擦照片2', '地面掃擦照片3',
  // v34a-local：必拍照片欄（接在最後；部署後 ensureOpeningChecksHeaders_ 會自動補在表頭右側）
  '小籠包區照片1', '小籠包區照片2', '小籠包區照片3',
  '主餐區照片1', '主餐區照片2', '主餐區照片3',
  '洗手槽三槽槽照片1',
  '出菜口照片1', '出菜口照片2',
  // v34c-local：欄位不刪不改順序。煮麵區 1–2 → 主餐區照片1-2；小籠包區 → 小籠包區照片1；
  // 二槽水槽 → 洗手槽三槽槽照片1；出菜口 1–2 → 出菜口照片1-2。其餘照片欄（小籠包區照片2-3、主餐區照片3、煮麵區照片4-5）新資料留空。
  // 最後兩欄僅 Version 69（v34b）有；Version 68（v34a）沒有。ensureOpeningChecksHeaders_ 兩種表頭都接受，不自動補這兩欄。
  '煮麵區照片4', '煮麵區照片5'
];
var DB_HEADERS_V68_LEN = DB_HEADERS.length - 2;

/** 人數項的評分欄（接在備註之後），避免覆蓋人數欄。 */
var COUNT_RATING_COLUMNS = [
  { id: 'servers', header: '前台服務生人數 評分' },
  { id: 'cashier', header: 'Cashier人數 評分' },
  { id: 'fullrun', header: 'Full run人數 評分' },
  { id: 'busgirl', header: 'Bus girl人數 評分' },
  { id: 'xlb_kitchen', header: '小籠包廚房人數 評分' },
  { id: 'stirfry_kitchen', header: '後面炒菜廚房人數 評分' }
];

/** 備註欄順序（接在「簽名」之後），與 opening_checks 表頭一致。 */
var NOTE_COLUMNS = [
  { id: 'signage', header: '門口招牌燈箱 備註' },
  { id: 'glass', header: '玻璃門入口 備註' },
  { id: 'pos_boot', header: '點餐機螢幕讀卡機 備註' },
  { id: 'cash_drawer', header: '錢箱 備註' },
  { id: 'pos_print', header: 'POS印表機 備註' },
  { id: 'counter', header: '前台Cashier桌面ToGo 備註' },
  { id: 'soda_ice', header: '可樂機水與冰 備註' },
  { id: 'restroom', header: '廁所 備註' },
  { id: 'tables', header: '桌面桌椅地 備註' },
  { id: 'floor_sweep', header: '地面已掃 備註' },
  { id: 'floor_mop', header: '地面已擦 備註' },
  { id: 'servers', header: '前台服務生人數 備註' },
  { id: 'cashier', header: 'Cashier人數 備註' },
  { id: 'fullrun', header: 'Full run人數 備註' },
  { id: 'busgirl', header: 'Bus girl人數 備註' },
  { id: 'xlb_kitchen', header: '小籠包廚房人數 備註' },
  { id: 'stirfry_kitchen', header: '後面炒菜廚房人數 備註' }
];

/** 列入異常的檢查項標籤（人數項在 collectAnomalies_ 一併列入）。 */
var ANOMALY_DEFS = [
  { id: 'signage', label: '門口招牌燈箱' },
  { id: 'glass', label: '玻璃門入口' },
  { id: 'pos_boot', label: '點餐機螢幕讀卡機' },
  { id: 'cash_drawer', label: '錢箱' },
  { id: 'pos_print', label: 'POS印表機' },
  { id: 'counter', label: '前台Cashier桌面ToGo' },
  { id: 'soda_ice', label: '可樂機水與冰' },
  { id: 'restroom', label: '廁所' },
  { id: 'tables', label: '桌面桌椅地' },
  { id: 'floor_sweep_mop', label: '地面已掃、已擦' },
  { id: 'menu_board', label: '菜單價目表' }
];

var PHOTO_ITEMS = {
  restroom_log: { max: 1 },
  tables: { max: 3 },
  floor_sweep: { max: 3 },
  floor_mop: { max: 3 },
  floor_sweep_mop: { max: 3 },
  menu_board: { max: 1 },
  main_area: { max: 2 },
  xlb_area: { max: 2 },
  // v48：v42 起夜間頁「小籠包區照片1／照片2」兩格各自用 xlb_area_1／xlb_area_2 當 item 上傳；舊清單沒有這兩個鍵，伺服器回「無效的照片項目」。
  xlb_area_1: { max: 1 },
  xlb_area_2: { max: 1 },
  sink_2comp: { max: 1 },
  pass_window: { max: 2 },
  // v92：內廚房衛生檢查（inner_kitchen_night）的照片項目；和 XLB 頁的鍵完全分開。儲存位置尚未開通前（INNER_KITCHEN_STORAGE_READY=false）上傳會被擋下。
  ik_pass_window: { max: 2 },
  ik_deep_fry: { max: 2 },
  ik_wok: { max: 3 },
  ik_prep: { max: 2 },
  ik_dish: { max: 3 },
  // v99：開店前檢查（pre_open）的照片項目；鍵一律 po_ 前綴，和其他頁完全分開。
  po_glass: { max: 2 },
  po_counter: { max: 2 },
  po_soda: { max: 2 },
  po_restroom_m: { max: 2 },
  po_restroom_f: { max: 2 },
  po_dining: { max: 3 },
  po_bar: { max: 2 },
  po_floor: { max: 3 }
};

/**
 * v34d-local：這批必拍照片已從早上檢查移到「小籠包廚房夜間衛生檢查」（夜間頁第 1–3 項）。
 * 夜間頁送出時伺服器強制檢查（submitXlbNightCheck_），不信任前端；早上檢查不再要求。
 * 原 v34c／v34d：煮麵區 2＋小籠包區 1＋二槽水槽 1＋出菜口 2，共 6 張。
 * v40（Todd 2026-12-02）：小籠包區改為必拍 2 張（含 AC「小籠包區照片2」），夜間共 7 張必拍。
 * v42：小籠包區在表單上拆成「小籠包區照片1／2」兩格，伺服器仍寫入同一欄 N 與 AC；舊版合併陣列 payload 仍可送。
 * 試算表欄位不刪不改順序：煮麵區 1–2 寫入「主餐區照片1-2」，小籠包區寫入「小籠包區照片1」，
 * 二槽水槽寫入既有「洗手槽三槽槽照片1」，出菜口寫入既有「出菜口照片1-2」；其餘照片欄留空。
 */
var REQUIRED_PHOTO_ITEMS = [
  { id: 'main_area', label: '煮麵區', labelEn: 'Noodle cooking area', labelEs: 'Área de cocción de fideos', need: 2 },
  { id: 'xlb_area', label: '小籠包區', labelEn: 'Xiaolongbao (XLB) station', labelEs: 'Área de xiaolongbao (XLB)', need: 2 },
  { id: 'sink_2comp', label: '水槽', labelEn: 'Sink', labelEs: 'Fregadero', need: 1 },   // v94：顯示名「二槽水槽」→「水槽」（id 不變）
  { id: 'pass_window', label: '出菜口', labelEn: 'Food pass window', labelEs: 'Ventanilla de salida de platos', need: 2 }
];

/** v54：可登入角色見 LOGIN_ROLES_V54（員工 user 不能登入）。舊常數保留不用。 */
var ACCEPTED_ROLES = { owner: 1, manager: 1, fo_manager: 1, bo_manager: 1, front_supervisor: 1, kitchen_supervisor: 1 };

var FRIENDLY_ERRORS = {
  LOGIN_FAILED: '帳號或密碼不正確',
  ACCOUNT_LOCKED: '此帳號暫時鎖定，請稍後再試',
  INVALID_TEXT: '請輸入帳號和密碼',
  BUSY: '系統忙碌，請稍後再試',
  PEPPER_NOT_CONFIGURED: '系統尚未設定完成',
  ACCOUNTS_MISSING: '系統尚未設定完成',
  ACCOUNTS_SCHEMA_MISMATCH: '系統尚未設定完成',
  BAD_REQUEST: '請輸入帳號和密碼',
  UNKNOWN_ACTION: '系統尚未設定完成',
  SERVER_ERROR: '系統發生錯誤，請稍後再試',
  MUST_CHANGE: '請先到叫貨系統變更臨時密碼後，再回來登入。',
  MAC_UNREACHABLE: '登入伺服器暫時連不上，請稍後再試。',   // v81：Mac（Postgres）帳號資料連不上
  MAC_NOT_CONFIGURED: '系統尚未設定完成',
  // v83：小籠包夜間檢查只存 Mac Postgres。連不上 → 什麼都不存（三語寫在同一句，和 PHOTOS_SHORT 相同做法）。
  // v86：前台早上／晚上例行檢查只存 Mac Postgres。連不上 → 什麼都不存。
  DAILY_DB_UNAVAILABLE: '早上／晚上例行檢查資料庫暫時連不上，這次沒有存任何資料，請稍後再試。 | The opening/closing check database cannot be reached; nothing was saved. Please try again later. | No se puede conectar con la base de datos de las revisiones de apertura y cierre; no se guardó nada. Intente más tarde.',
  DAILY_DB_READ_UNAVAILABLE: '早上／晚上例行檢查資料庫暫時連不上，無法讀取紀錄，請稍後再試。 | The opening/closing check database cannot be reached; records cannot be loaded right now. Please try again later. | No se puede conectar con la base de datos de las revisiones de apertura y cierre; no se pueden cargar los registros. Intente más tarde.',
  DAILY_DB_NOT_CONFIGURED: '早上／晚上例行檢查資料庫尚未設定，這次沒有存任何資料，請通知管理員。 | The opening/closing check database is not set up; nothing was saved. Please tell the manager. | La base de datos de las revisiones de apertura y cierre no está configurada; no se guardó nada. Avise al gerente.',
  AUDIT_NOT_READY: '這份檢查的稽核結果還沒寫進資料庫（Audit Bot 還在稽核或還沒開始），暫時不能寫主管判定，請稍後再試。這次沒有存任何資料。',
  AUDIT_ROW_READ_ONLY: '這份是 12/9 以前的舊紀錄（稽核結果已原樣搬到 Mac 資料庫，唯讀），不能再改主管判定。這次沒有存任何資料。',
  // v90：服務生名單／Totals Report 紀錄／週報改在 Mac。連不上 → 不退回試算表。
  MAC_DB_READ_UNAVAILABLE: 'Mac 資料庫暫時連不上，無法讀取資料（不會改讀試算表），請稍後再試。 | The Mac database cannot be reached; the data cannot be loaded right now. Please try again later. | No se puede conectar con la base de datos Mac; no se pueden cargar los datos ahora. Intente de nuevo más tarde.',
  MAC_DB_UNAVAILABLE: 'Mac 資料庫暫時連不上，這次沒有存任何資料，請稍後再試。 | The Mac database cannot be reached; nothing was saved. Please try again later. | No se puede conectar con la base de datos Mac; no se guardó nada. Intente de nuevo más tarde.',
  AUDIT_DB_UNAVAILABLE: '稽核結果資料庫暫時連不上，這次沒有存任何資料，請稍後再試。',
  DAILY_BAD_REQUEST: '資料格式不正確，這次沒有存任何資料，請重新整理後再送一次。 | The data format is not valid; nothing was saved. Please reload and submit again. | El formato de los datos no es válido; no se guardó nada. Recargue la página y envíe de nuevo.',
  XLB_DB_UNAVAILABLE: '小籠包夜間檢查資料庫暫時連不上，這次沒有存任何資料，請稍後再試。 | The XLB night-check database cannot be reached; nothing was saved. Please try again later. | No se puede conectar con la base de datos de la revisión nocturna XLB; no se guardó nada. Intente más tarde.',
  XLB_DB_READ_UNAVAILABLE: '小籠包夜間檢查資料庫暫時連不上，無法讀取紀錄，請稍後再試。 | The XLB night-check database cannot be reached; records cannot be loaded right now. Please try again later. | No se puede conectar con la base de datos de la revisión nocturna XLB; no se pueden cargar los registros. Intente más tarde.',
  XLB_DB_NOT_CONFIGURED: '小籠包夜間檢查資料庫尚未設定，這次沒有存任何資料，請通知管理員。 | The XLB night-check database is not set up; nothing was saved. Please tell the manager. | La base de datos de la revisión nocturna XLB no está configurada; no se guardó nada. Avise al gerente.',
  XLB_BAD_REQUEST: '資料格式不正確，這次沒有存任何資料，請重新整理頁面後再試。 | The data format was not accepted; nothing was saved. Reload the page and try again. | El formato de los datos no fue aceptado; no se guardó nada. Recargue la página e intente de nuevo.',
  LOGIN_KEY_MISSING: '登入金鑰尚未設定，請通知管理員。',   // v81：Script Property DAILY_CHECK_PEPPER 不存在或太短
  RATE_LIMITED: '嘗試次數太多，請一分鐘後再試。',
  ROLE_LOGIN_DISABLED: '此帳號沒有每日例行檢查的使用權限',
  NO_SESSION: '請重新登入',
  STDNOTE_FORBIDDEN: '只有老闆可以記錄稽核標準。 | Only the owner can record audit standards. | Solo el dueño puede registrar estándares de auditoría.',   // v105
  STDNOTE_TRANSCRIPT_REQUIRED: '請先說或輸入稽核標準內容。 | Please speak or type the audit standard first. | Primero diga o escriba el estándar de auditoría.',   // v105
  STDNOTE_TOO_LONG: '內容太長（最多 4000 字）。 | Too long (4000 characters max). | Demasiado largo (máximo 4000 caracteres).',   // v105
  STDNOTE_BAD_SCORE: '分數要是 0 到 100 的數字，或留空。 | Score must be a number from 0 to 100, or blank. | La puntuación debe ser un número de 0 a 100, o quedar en blanco.',   // v105
  STDNOTE_BAD_CHECK_TYPE: '找不到這張照片的檢查類型，沒有儲存。 | Unknown check type for this photo; nothing was saved. | Tipo de revisión desconocido para esta foto; no se guardó nada.',   // v105
  STDNOTE_STORE_REQUIRED: '找不到這張照片的店別，沒有儲存。 | Unknown store for this photo; nothing was saved. | Sucursal desconocida para esta foto; no se guardó nada.',   // v105
  STDNOTE_ITEM_REQUIRED: '找不到這張照片的項目，沒有儲存。 | Unknown item for this photo; nothing was saved. | Elemento desconocido para esta foto; no se guardó nada.',   // v105
  STDNOTE_BAD_REQUEST: '稽核標準資料庫拒絕這筆資料，沒有儲存。 | The audit standards database rejected this note; nothing was saved. | La base de datos de estándares rechazó esta nota; no se guardó nada.',   // v105
  STDNOTE_DB_UNAVAILABLE: '稽核標準資料庫暫時連不上，沒有儲存，請稍後再試。 | The audit standards database cannot be reached; nothing was saved. Please try again later. | No se puede conectar con la base de datos de estándares; no se guardó nada. Intente más tarde.',   // v105
  STORE_REQUIRED: '請選擇店別',
  DATE_REQUIRED: '請選擇檢查日期',
  TIME_REQUIRED: '請填寫檢查時間',
  DB_MISSING: '檢查資料庫尚未設定或找不到工作表',
  PHOTO_FAILED: '照片上傳失敗，請重試',
  SIGNATURE_REQUIRED: '請先簽名後再送出',
  FORBIDDEN: '無權查看儀表板',
  PHOTOS_SHORT: '必拍照片張數不足，請補拍 | Required photos are missing. Please add them. | Faltan fotos obligatorias. Agréguelas.',
  TEST_MODE_DISABLED: 'Test mode is not enabled',
  TEST_UNLOCK_BLOCKED: 'Too many incorrect attempts. Try again in 1 hour',
  TEST_PASSCODE_WRONG: 'Incorrect password',
  TEST_TOKEN_INVALID: 'Test mode expired or is invalid. Please turn it on again',
  TEST_CREDENTIAL_REQUIRED: 'A test-mode credential is required to choose a store',
  TEST_STORE_NOT_ALLOWED: 'Test mode can only use Plano 1505, Lewisville 2505 or Fort Worth 3840',
  TEST_DATE_INVALID: 'That date is not valid',
  TEST_DATE_FUTURE: 'A future date cannot be used',
  DATE_ALREADY_SUBMITTED: '此日期已送出報表，不能選擇 | Report already submitted for this date | Ya se envió el reporte de esta fecha',
  DATE_NOT_TODAY: '只能確認當天報表，過去日期僅供檢視 | Only today\'s report can be confirmed; past dates are view-only | Solo se puede confirmar el reporte de hoy; las fechas pasadas son solo de consulta'
};

/**
 * v34b-local：必拍照片不足的錯誤字串，三語寫在同一句（中 | EN | ES）。
 * 新版前端用 res.code + res.short 自行依語言顯示；舊版（v33c 快取）前端直接顯示這句，三種語言都看得懂。
 */
function photosShortMessage_(shortPhotos) {
  function list(key, open, close, sep) {
    return shortPhotos.map(function (x) {
      return (x[key] || x.label) + open + x.have + '/' + x.need + close;
    }).join(sep);
  }
  return '必拍照片張數不足，請補拍：' + list('label', '（', '）', '、') +
    ' | Required photos are missing. Please add: ' + list('labelEn', ' (', ')', '; ') +
    ' | Faltan fotos obligatorias. Agregue: ' + list('labelEs', ' (', ')', '; ') +
    // 舊版快取畫面每項最多只能放 3 張，煮麵區要 5 張：提醒重新整理以載入新版。
    ' | 若項目與畫面不符或無法再新增照片，請重新整理頁面載入新版。 If the items on screen do not match or you can\'t add the required photos, reload the page. Si los renglones no coinciden o no puede agregar las fotos requeridas, recargue la página.';
}

function doGet(e) {
  var params = (e && e.parameter) || {};
  if (String(params.selftest || '') === 'ocr') return ocrSelfTestResponse_(params);
  var html = injectAppVersion_(HtmlService.createHtmlOutputFromFile('Login').getContent());
  if (String(params.timing || '') === '1') html = html.replace('var WWD_LOGIN_TIMING_PAGE = false;', 'var WWD_LOGIN_TIMING_PAGE = true;');   // v81
  return HtmlService.createHtmlOutput(html)
    .setTitle('五味鼎 每日例行檢查')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// ===================== v36a-local：獨立網域版 JSON API（dailycheck.wuweidinchinesecuisine.com） =====================
// 靜態網站（GitHub Pages，最上層頁面，不包在 Google iframe 裡 → iPhone Safari 可用麥克風）以
//   fetch(EXEC_URL, { method:'POST', headers:{'Content-Type':'text/plain;charset=utf-8'}, body:JSON.stringify({api:'dc', v:1, method, args}) })
// 呼叫本 exec 網址。text/plain 是「簡單請求」→ 沒有 CORS preflight；Apps Script 302 轉到 script.googleusercontent.com，
// 該回應帶 Access-Control-Allow-Origin:*，前端 redirect:'follow' 即可讀到 JSON。
// 只開放 DC_API_METHODS_ 白名單內、前端 runServer_ 本來就會呼叫的函式（google.script.run 能叫所有非底線函式，白名單更窄）。
// 每個函式自己驗證 token（與 google.script.run 相同），工作階段仍存在 CacheService（6 小時），兩種入口共用。
// 回應格式（信封）：成功 {rpc:1, result:<函式回傳值>}；例外 {rpc:1, error:{message, code}}（前端轉成 withFailureHandler）。
//
// 合併點（v35a Weekly Meeting + v36a 獨立網域版 = v36b）：這個檔案已合併。doPost 只此一個。
//   {action:'meeting.*'} → meetingRoute_（不包信封，Weekly Meeting 網站原樣可用）。
//   {api:'dc', method, args} → dcApiHandle_（獨立網域版）。交接碼：createMeetingHandoff（wwd_mh_）與
//   createHandoff / redeemHandoff（wwd_handoff_）並存。Gemini 金鑰共用 Script Properties GEMINI_API_KEY。
var DC_API_VERSION = 1;
var HANDOFF_TTL_SECONDS = 120;
var HANDOFF_CACHE_PREFIX = 'wwd_handoff_';
var API_MAX_BODY_CHARS = 45 * 1024 * 1024; // Apps Script 單次請求上限約 50 megabyte；照片已在前端壓縮

/** 前端 runServer_ 會呼叫的函式（全部）＋交接碼／健康檢查。新增前端呼叫時要同步加在這裡（測試會比對）。 */
function dcApiMethods_() {
  return {
    login: login, checkSession: checkSession, logout: logout, reverseGeocode: reverseGeocode,
    submitChecklist: submitChecklist, uploadCheckPhoto: uploadCheckPhoto, uploadSignature: uploadSignature,
    getPhotoDataUrl: getPhotoDataUrl, translateXlbNightNote: translateXlbNightNote, listXlbNightChecks: listXlbNightChecks,
    listCheckRecords: listCheckRecords, getCollectionReport: getCollectionReport, getOpeningCheckList: getOpeningCheckList, getOpeningCheckDetail: getOpeningCheckDetail,
    releaseOpeningCheckReview: releaseOpeningCheckReview, setManagerVerdict: setManagerVerdict,
    getDashboardMeta: getDashboardMeta, getDailyComparison: getDailyComparison, getStoreTrend: getStoreTrend,
    getThreeStoreComparison: getThreeStoreComparison, getWeeklyReport: getWeeklyReport, getWeeklyReportDetail: getWeeklyReportDetail,
    getWeeklyReportWeeks: getWeeklyReportWeeks, getAuditResults: getAuditResults, getAuditStatusForReport: getAuditStatusForReport,
    triggerAuditForReport: triggerAuditForReport, deleteAuditRecord: deleteAuditRecord, sendXlbAuditRequest: sendXlbAuditRequest, sendInnerKitchenAuditRequest: sendInnerKitchenAuditRequest, getInnerKitchenAuditList: getInnerKitchenAuditList, sendPreOpenAuditRequest: sendPreOpenAuditRequest, getPreOpenAuditList: getPreOpenAuditList, translatePreOpenNote: translatePreOpenNote, getXlbNightAuditList: getXlbNightAuditList, getNightlyClosingAuditList: getNightlyClosingAuditList, submitNightlyClosing: submitNightlyClosing, uploadNightlyClosingFile: uploadNightlyClosingFile,
    readPosReport: readPosReport, sendClosingEmail: sendClosingEmail, listDrivePdfs: listDrivePdfs, extractDrivePdf: extractDrivePdf, checkTodayTotalsReport: checkTodayTotalsReport, waitTotalsReportReady: waitTotalsReportReady, analyzeTodayTotalsReport: analyzeTodayTotalsReport, checkNightlyDateSubmitted: checkNightlyDateSubmitted, unlockTestMode: unlockTestMode, validateTestToken: validateTestToken,
    getServerRoster: getServerRoster, getServerTipsSummary: getServerTipsSummary, submitManualPunch: submitManualPunch,
    getHalfMonthHours: getHalfMonthHours, getAttendanceRoster: getAttendanceRoster, listLoginAccounts: listLoginAccounts, saveAttendanceEmployee: saveAttendanceEmployee, getEmployeeMasterPreview: getEmployeeMasterPreview, getEmployeeMasterList: getEmployeeMasterList, setEmployeeCheckinRequired: setEmployeeCheckinRequired, getXlbVoiceConfig: getXlbVoiceConfig, transcribeXlbNightAudio: transcribeXlbNightAudio, saveAuditStandardNote: saveAuditStandardNote, listAuditStandardNotes: listAuditStandardNotes, createMeetingHandoff: createMeetingHandoff, meetingApi: meetingApi,
    createHandoff: createHandoff, redeemHandoff: redeemHandoff, ping: apiPing_
  };
}

/** 分派表。v35a 合併時在這裡加 meeting: meetingApiHandle_。 */
function apiRoutes_() {
  return { dc: dcApiHandle_, totals: totalsApiHandle_ };
}

function doPost(e) {
  var out;
  try {
    var body = parseApiBody_(e);
    // v36b：v35a Weekly Meeting 的請求格式是 {action:'meeting.xxx', token, …}，回傳不包信封（與 v35a doPost 相同）。
    // 有 action 欄就走 meetingRoute_（沒有 meetingRoute_、或不是 meeting.*，則 UNKNOWN_ACTION）。Daily Check 用 {api:'dc', method, args}，沒有 action。
    if (typeof body.action === 'string') {
      return apiJsonOut_(typeof meetingRoute_ === 'function' ? meetingRoute_(body) : { ok: false, code: 'UNKNOWN_ACTION', error: 'UNKNOWN_ACTION' });
    }
    var api = String(body.api || 'dc');
    var routes = apiRoutes_();
    out = Object.prototype.hasOwnProperty.call(routes, api)
      ? routes[api](body)
      : apiError_('BAD_API', 'Unknown api: ' + api);
  } catch (err) {
    out = apiError_(err && err.apiCode ? err.apiCode : 'BAD_REQUEST', errMsg_(err) || String(err));
  }
  return apiJsonOut_(out);
}

function parseApiBody_(e) {
  var raw = e && e.postData ? String(e.postData.contents || '') : '';
  if (!raw) throw apiErr_('BAD_REQUEST', 'Empty request body');
  if (raw.length > API_MAX_BODY_CHARS) throw apiErr_('TOO_LARGE', 'Request too large');
  var body;
  try { body = JSON.parse(raw); } catch (x) { throw apiErr_('BAD_JSON', 'Request body is not JSON'); }
  if (!body || typeof body !== 'object' || Array.isArray(body)) throw apiErr_('BAD_REQUEST', 'Request body must be a JSON object');
  return body;
}

function apiErr_(code, message) {
  var err = new Error(message);
  err.apiCode = code;
  return err;
}

function apiError_(code, message) {
  return { rpc: 1, error: { code: String(code || 'SERVER_ERROR'), message: String(message || code || 'Server error') } };
}

function dcApiHandle_(body) {
  var method = String(body.method || '');
  var args = body.args == null ? [] : body.args;
  if (!Array.isArray(args)) return apiError_('BAD_REQUEST', 'args must be an array');
  if (args.length > 8) return apiError_('BAD_REQUEST', 'Too many args');
  var methods = dcApiMethods_();
  if (!method || !Object.prototype.hasOwnProperty.call(methods, method) || typeof methods[method] !== 'function') {
    return apiError_('NO_METHOD', '伺服器沒有 ' + method + ' 方法');
  }
  // v70：頂層 testToken（不是 args 裡的）有效 → 這一次請求可選任一家店（只影響「依店別限制」的讀取與建立；權限與角色照舊）。無效／沒帶 → false。
  DC_REQ_TEST_ = false;
  try { DC_REQ_TEST_ = !!(body.testToken != null && String(body.testToken) !== '' && verifyDcTestToken_(body.testToken)); } catch (eTt) { DC_REQ_TEST_ = false; }
  try {
    var result = methods[method].apply(null, args);
    // 與 google.script.run 一致：undefined → null；Date 等轉成 JSON 可傳的值
    return { rpc: 1, result: result === undefined ? null : JSON.parse(JSON.stringify(result)) };
  } catch (err) {
    return apiError_('SERVER_ERROR', errMsg_(err) || String(err));
  } finally {
    DC_REQ_TEST_ = false;
  }
}

function apiJsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function apiPing_() {
  return { ok: true, app: 'daily-check', version: APP_VERSION, build: APP_BUILD_DATE, api: DC_API_VERSION };
}

/**
 * 交接碼：已登入的頁面（Apps Script 版、Weekly Meeting 網站、Daily Check 獨立版）換頁到另一個網址時，
 * 不把 token 放在網址上，而是換一個 120 秒、只能用一次的交接碼（#h=交接碼），對方用 redeemHandoff 換回工作階段。
 */
function createHandoff(token, target) {
  try {
    var session = loadSession_(token);
    if (!session) return fail_('NO_SESSION');
    var code = String(Utilities.getUuid()).replace(/-/g, '') + String(Utilities.getUuid()).replace(/-/g, '').slice(0, 8);
    CacheService.getScriptCache().put(HANDOFF_CACHE_PREFIX + sha256Hex_(code), JSON.stringify({ token: String(token), target: String(target || '') }), HANDOFF_TTL_SECONDS);
    return { ok: true, code: code, expiresIn: HANDOFF_TTL_SECONDS };
  } catch (err) {
    return fail_('SERVER_ERROR');
  }
}

function redeemHandoff(code) {
  try {
    code = String(code || '').trim();
    if (!/^[A-Za-z0-9]{24,64}$/.test(code)) return fail_('NO_SESSION');
    var cache = CacheService.getScriptCache();
    var key = HANDOFF_CACHE_PREFIX + sha256Hex_(code);
    var raw = cache.get(key);
    if (!raw) return fail_('NO_SESSION');
    cache.remove(key); // 只能用一次
    var data = JSON.parse(raw);
    var res = checkSession(data.token);
    if (!res || !res.ok) return res;
    res.token = data.token;
    return res;
  } catch (err) {
    return fail_('NO_SESSION');
  }
}
// =================== end v36a-local JSON API ===================

/**
 * 登入。向叫貨系統 verifyLogin 端點驗證帳號，再核發本系統工作階段。
 * 成功：{ok, token, account_id, display_name, role}
 * 失敗：{ok:false, error:<中文訊息>, code}
 * v54：角色接受 owner / manager / fo_manager / bo_manager / front_supervisor / kitchen_supervisor
 * （舊值 supervisor＝front_supervisor）；員工 user 與認不得的角色在密碼驗證後拒絕登入、不發工作階段。
 * 回傳 title（職稱：老闆／經理／supervisor／員工）給畫面顯示；role 只供後端權限判斷。
 */
function login(accountId, password, opts) {
  // v111（Todd 12/15 電話）：只在登入時檢查版本。前端要帶 opts.clientVersion＝頁面自己的版本（v112 起為 'v112'）；
  //   沒帶或不一樣 → 直接回 APP_OUTDATED，不驗密碼、不發工作階段。已登入的工作階段不檢查。
  if (String((opts && opts.clientVersion) || '') !== APP_VERSION) {
    return fail_('APP_OUTDATED', '目前不是最新版本，請把程式完全關掉，再重新打開。');
  }
  // v81：登入計時（預設關閉）。只在新的 Postgres 登入路徑（LOGIN_BACKEND=mac）量；叫貨系統路徑完全不變、不量。
  //   開法：前端帶 opts.timing===true（網址 ?timing=1）或 Script Property LOGIN_TIMING=on。
  var tStart = Date.now();
  var tm = (loginBackend_() === 'mac' && loginTimingOn_(opts)) ? { backend: 'mac', server_received_at: tStart, client_sent_at: Number(opts && opts.clientSentAt) || null } : null;
  var res = loginCore_(accountId, password, tm);
  if (tm && res && typeof res === 'object') {
    tm.server_done_at = Date.now();
    tm.server_total_ms = tm.server_done_at - tStart;
    res.timing = tm;
  }
  return res;
}

function loginCore_(accountId, password, tm) {
  try {
    accountId = String(accountId || '').trim();
    password = String(password || '');
    if (!accountId || !password) {
      return fail_('BAD_REQUEST');
    }

    var verified = verifyLoginBackend_(accountId, password, tm);
    if (!verified || verified.ok !== true) {
      return mapRemoteFailure_(verified);
    }

    var account = verified.account || {};
    var role = canonicalRoleV54_(account.role);
    if (!roleMayLoginV54_(role)) {
      return fail_('ROLE_LOGIN_DISABLED');
    }
    if (isTruthy_(account.must_change)) {
      return fail_('MUST_CHANGE');
    }

    var storeField = account.store_id || account.storeId || account.store || account.home_store || '';
    var storeObj = findStore_(storeField);
    var session = {
      account_id: String(account.account_id || accountId),
      display_name: String(account.display_name || account.account_id || accountId),
      role: role,
      title: titleForRoleV54_(role),
      storeId: storeObj ? storeObj.id : ''
    };
    session.acctWeight = permAcctWeightV110_(account.role_weight);   // v110b：帳號等級＝dc_accounts.role_weight（登入時由 /auth/lookup 帶回）
    permAttachAtLoginV110_(session);   // v110：登入時讀一次權重表，存進工作階段
    var token = makeSessionToken_();
    putSessionV109_(token, session);   // v109：TTL 由 putSessionV109_ 決定（一般 6 小時；有效測試權杖 180 秒）
    return {
      ok: true,
      token: token,
      permAllowed: permAllowedListV110_(session),   // v110：頁內子功能（xlb_recent 等）用
      account_id: session.account_id,
      display_name: session.display_name,
      role: session.role,
      title: session.title,
      accountCode: accountCodeV98_(session),   // v98；v110b：用工作階段裡的 DB 等級
      storeId: session.storeId || '',
      homeItems: homeMenuItemsForSession_(session)
    };
  } catch (err) {
    return fail_('SERVER_ERROR');
  }
}

function checkSession(token) {
  var session = loadSession_(token);
  if (!session) return fail_('NO_SESSION');
  // v54：員工或認不得的角色（例如 v53 時發出、尚未過期的 user 工作階段）一律請重新登入。
  if (!roleMayLoginV54_(session.role)) return fail_('ROLE_LOGIN_DISABLED');
  permEnsureV110_(token, session);   // v110：舊工作階段或登入時讀不到權重表 → 補讀一次
  return {
    ok: true,
    account_id: session.account_id,
    display_name: session.display_name,
    role: session.role,
    title: titleForRoleV54_(session.role),
    accountCode: accountCodeV98_(session),   // v98；v110b：用工作階段裡的 DB 等級
    storeId: session.storeId || resolveSessionStoreId_(session) || '',
    homeItems: homeMenuItemsForSession_(session),
    permAllowed: permAllowedListV110_(session)   // v110
  };
}

function logout(token) {
  try {
    if (token) CacheService.getScriptCache().remove(sessionCacheKey_(token));
  } catch (e) {}
  return { ok: true };
}

/**
 * 選用：以 Apps Script 內建 Maps.newGeocoder 反查地址，不需 API 金鑰。
 * 失敗時前端只顯示座標與最近店別。
 */
function reverseGeocode(lat, lng) {
  try {
    lat = Number(lat);
    lng = Number(lng);
    if (!isFinite(lat) || !isFinite(lng)) return { ok: false };
    if (typeof Maps === 'undefined' || !Maps.newGeocoder) return { ok: false };
    var res = Maps.newGeocoder().reverseGeocode(lat, lng);
    if (res && res.status === 'OK' && res.results && res.results.length) {
      var addr = res.results[0].formatted_address || '';
      if (addr) return { ok: true, address: addr };
    }
  } catch (e) {}
  return { ok: false };
}

/**
 * 上傳一張檢查照片到 photos 資料夾。
 * meta: { date, storeId, item, n, source, capturedAt }（物件或 JSON 字串）；
 * dataUrl 為 data:image/jpeg;base64,...
 * 檔名：<date>_<store>_<item>_<n>[_camera|_gallery].jpg。
 * 說明含拍攝時間與來源。不要求簽名；簽名在最終送出時另行上傳。不變更分享設定。
 * 所有早退與成功都會 Logger.log，方便在執行記錄中看到原因。
 */
function uploadCheckPhoto(token, meta, dataUrl) {
  var reason = '';
  try {
    meta = parseMeta_(meta);
    var dataInfo = describeDataUrl_(dataUrl);
    Logger.log('uploadCheckPhoto start item=%s n=%s store=%s source=%s dataUrl=%s',
      meta.item, meta.n, meta.storeId || meta.store, meta.source, dataInfo);

    var session = loadSession_(token);
    if (!session) {
      return logFail_('NO_SESSION', '', 'no session for token (len=' + String(token || '').length + ')');
    }
    var deniedUp = denyUnlessAnyHomeItem_(session, CHECK_UPLOAD_ITEMS_V54);
    if (deniedUp) return deniedUp;

    var store = findStore_(meta.storeId || meta.store);
    if (!store) {
      return logFail_('STORE_REQUIRED', '', 'store not found: ' + String(meta.storeId || meta.store || ''));
    }

    var item = String(meta.item || '').trim();
    var spec = PHOTO_ITEMS[item];
    if (!spec) {
      return logFail_('BAD_REQUEST', '無效的照片項目', 'unknown item: ' + item);
    }
    if (item.indexOf('ik_') === 0) {   // v92：內廚房頁照片：必須有 inner_kitchen_night 權限，且儲存位置已開通（沒開通就不上傳，避免 Drive 留下沒有紀錄的孤兒照片）
      var deniedIk = denyUnlessHomeItem_(session, INNER_KITCHEN_CHECK_TYPE);
      if (deniedIk) return deniedIk;
      if (!INNER_KITCHEN_STORAGE_READY) return logFail_('INNER_KITCHEN_NOT_READY', INNER_KITCHEN_NOT_READY_MSG, 'ik photo refused: storage not ready');
    }
    if (item.indexOf('po_') === 0) {   // v99：開店前檢查照片：必須有 pre_open 權限，且儲存位置已開通
      var deniedPo = denyUnlessHomeItem_(session, PRE_OPEN_CHECK_TYPE);
      if (deniedPo) return deniedPo;
      if (!PRE_OPEN_STORAGE_READY) return logFail_('PRE_OPEN_NOT_READY', PRE_OPEN_NOT_READY_MSG, 'po photo refused: storage not ready');
    }
    var n = Number(meta.n);
    if (!isFinite(n) || n < 1 || n > spec.max) {
      return logFail_('BAD_REQUEST', '無效的照片序號', 'bad n=' + meta.n + ' for item=' + item + ' max=' + spec.max);
    }

    var blob;
    try {
      blob = blobFromDataUrl_(dataUrl);
    } catch (decErr) {
      return logFail_('PHOTO_FAILED', '無法讀取照片：' + errMsg_(decErr), 'decode threw: ' + errMsg_(decErr));
    }
    if (!blob) {
      return logFail_('PHOTO_FAILED', '無法讀取照片', 'blobFromDataUrl_ returned null; ' + dataInfo);
    }
    Logger.log('uploadCheckPhoto decoded bytes=%s mime=%s', blob.getBytes().length, blob.getContentType());

    var datePart = sanitizeDate_(meta.date) || Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
    var source = String(meta.source || '').trim().toLowerCase();
    if (source !== 'camera' && source !== 'gallery') source = '';
    var nameParts = [datePart, fileNamePart_(store.shortName), fileNamePart_(item), String(Math.floor(n))];
    if (source) nameParts.push(fileNamePart_(source));
    var fname = nameParts.join('_') + '.jpg';

    var folder;
    try {
      folder = storePhotosFolder_(store);
    } catch (folderErr) {
      return logFail_('PHOTO_FAILED', errMsg_(folderErr), 'storePhotosFolder_ failed: ' + errMsg_(folderErr));
    }
    Logger.log('uploadCheckPhoto folder=%s id=%s', folder.getName(), folder.getId());

    var file;
    try {
      file = folder.createFile(blob.setName(fname));
    } catch (createErr) {
      return logFail_('PHOTO_FAILED', '無法寫入 Drive：' + errMsg_(createErr), 'createFile failed: ' + errMsg_(createErr));
    }

    var capturedAt = String(meta.capturedAt || '').trim();
    var desc = [];
    if (capturedAt) desc.push('captured_at=' + capturedAt);
    if (source) desc.push('source=' + source);
    desc.push('tz=America/Chicago');
    try { file.setDescription(desc.join('; ')); } catch (e2) {
      Logger.log('uploadCheckPhoto setDescription skipped: %s', errMsg_(e2));
    }

    var out = {
      ok: true,
      fileId: String(file.getId()),
      name: String(file.getName()),
      url: 'https://drive.google.com/file/d/' + file.getId() + '/view'
    };
    Logger.log('uploadCheckPhoto success fileId=%s name=%s', out.fileId, out.name);
    return out;
  } catch (err) {
    return logFail_('PHOTO_FAILED', errMsg_(err), 'uncaught: ' + errMsg_(err));
  }
}

/**
 * 上傳檢查表簽名 PNG 到該店的 photos 子資料夾。
 * 檔名：<date>_<store>_簽名_<檢查人>.png。連結寫入工作階段，送出時寫入「簽名」欄。
 */
function uploadSignature(token, meta, dataUrl) {
  try {
    meta = parseMeta_(meta);
    Logger.log('uploadSignature start store=%s signer=%s dataUrl=%s',
      meta.storeId || meta.store, meta.signer, describeDataUrl_(dataUrl));

    var session = loadSession_(token);
    if (!session) {
      return logFail_('NO_SESSION', '', 'uploadSignature: no session');
    }
    var deniedSig = denyUnlessAnyHomeItem_(session, CHECK_UPLOAD_ITEMS_V54);
    if (deniedSig) return deniedSig;
    var store = findStore_(meta.storeId || meta.store);
    if (!store) {
      return logFail_('STORE_REQUIRED', '', 'uploadSignature: store not found');
    }

    var blob;
    try {
      blob = blobFromDataUrl_(dataUrl, 'image/png');
    } catch (decErr) {
      return logFail_('PHOTO_FAILED', '無法讀取簽名：' + errMsg_(decErr), 'signature decode: ' + errMsg_(decErr));
    }
    if (!blob) {
      return logFail_('PHOTO_FAILED', '無法讀取簽名', 'signature blob null; ' + describeDataUrl_(dataUrl));
    }

    var datePart = sanitizeDate_(meta.date) || Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
    var signer = fileNamePart_(meta.signer || session.display_name || session.account_id || 'signer');
    var fname = [datePart, fileNamePart_(store.shortName), '簽名', signer].join('_') + '.png';

    var folder = storePhotosFolder_(store);
    Logger.log('uploadSignature folder=%s id=%s', folder.getName(), folder.getId());
    var file = folder.createFile(blob.setName(fname));
    try { file.setDescription('kind=signature; signer=' + signer + '; tz=America/Chicago'); } catch (e2) {}

    var url = 'https://drive.google.com/file/d/' + file.getId() + '/view';
    session.signature_url = url;
    session.signature_id = file.getId();
    putSessionV109_(token, session);   // v109：TTL 由 putSessionV109_ 決定（一般 6 小時；有效測試權杖 180 秒）
    var out = { ok: true, fileId: String(file.getId()), name: String(file.getName()), url: url };
    Logger.log('uploadSignature success fileId=%s name=%s', out.fileId, out.name);
    return out;
  } catch (err) {
    return logFail_('PHOTO_FAILED', '簽名上傳失敗：' + errMsg_(err), 'uploadSignature uncaught: ' + errMsg_(err));
  }
}

/**
 * 送出開店前檢查表，追加一列到「五味鼎 Daily Check 資料庫」的 opening_checks。
 * 檢查人、登入帳號、角色、簽名連結只取伺服器工作階段，不采信客戶端。
 * 使用 LockService；不會自動建立試算表。不記錄密碼。
 * 若表頭列比 DB_HEADERS 短（例如尚未手動加上「簽名」、各項備註、「門市來源」或「檢查時間」），會自動補上缺少的表頭。
 * 送出成功後另存 PDF 到 reports/<店名>，檔名 <日期>_<店名>_開店檢查.pdf；同名舊檔不刪不覆寫。
 */
function submitChecklist(token, payload) {
  // v34d-local：小籠包廚房夜間衛生檢查也走同一個送出入口，以 checkType 分流（另寫 xlb_night_checks 分頁）。
  if (payload && String(payload.checkType || '').trim() === XLB_NIGHT_CHECK_TYPE) return submitXlbNightCheck_(token, payload);
  if (payload && String(payload.checkType || '').trim() === INNER_KITCHEN_CHECK_TYPE) return submitInnerKitchenCheck_(token, payload);   // v92
  if (payload && String(payload.checkType || '').trim() === PRE_OPEN_CHECK_TYPE) return submitPreOpenCheck_(token, payload);   // v99
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return fail_('BUSY');
  var auditHook = null;
  try {
    var session = loadSession_(token);
    if (!session) return fail_('NO_SESSION');
    var deniedMorning = denyUnlessHomeItem_(session, 'morning'); // v54：前台早上例行檢查
    if (deniedMorning) return deniedMorning;
    payload = applyServerCheckClock_(payload || {});

    var store = findStore_(payload.storeId || payload.store);
    if (!store) return fail_('STORE_REQUIRED');

    var dateStr = String(payload.date || '').trim();
    if (!dateStr) return fail_('DATE_REQUIRED');

    var timeStr = checkTimeOrPending_(payload);
    if (timeStr === PENDING) return fail_('TIME_REQUIRED');

    var sig = String(session.signature_url || '').trim();
    if (!sig) return fail_('SIGNATURE_REQUIRED');

    var checkErr = validateOpeningCheckPayload_(payload);
    if (checkErr) return fail_('BAD_REQUEST', checkErr);

    // v34d-local：第 18–20 項已移到「小籠包廚房夜間衛生檢查」，早上檢查不再要求那 6 張照片。

    var row = buildOpeningCheckRow_(session, store, payload, sig);
    // v86：只寫 Mac Postgres（opening_checks），列號接續試算表。連不上 → 失敗、什麼都不存、不存 PDF、不送通知。
    var put = dailyPgSubmit_('opening', dailyRowObject_(DB_HEADERS, row));
    if (!put.ok) return dailyFail_(put.r, 'write');
    var sheetRow = put.rowNo;
    var submittedAt = String(row[1] || '').trim();
    var reportKey = makeAuditReportKey_(sheetRow, submittedAt);
    auditHook = {
      store: store.shortName || store.name,
      storeLabel: dailyCheckStoreLabel_(store),
      date: dateStr,
      checker: String(row[5] || '').trim(),
      checkTime: timeStr,
      submittedAt: submittedAt,
      reportKey: reportKey,
      sheetRow: sheetRow,
      role: sessionRoleV54_(session),
      message: buildDailyCheckMessage_(payload),
      dailyStorage: true, dailySubmissionId: String(row[0] || ''), dailyAppVersion: APP_VERSION   // v86
    };

    var pdfOut = null;
    try {
      pdfOut = saveOpeningCheckPdf_(session, store, payload, sig, row[0]);
    } catch (pdfErr) {
      Logger.log('saveOpeningCheckPdf_ failed: %s', errMsg_(pdfErr));
    }

    try {
      delete session.signature_url;
      delete session.signature_id;
      putSessionV109_(token, session);   // v109：TTL 由 putSessionV109_ 決定（一般 6 小時；有效測試權杖 180 秒）
    } catch (e3) {}

    var result = { ok: true, submission_id: row[0], reportKey: reportKey, row: sheetRow, sheetRow: sheetRow, storage: 'postgres', appVersion: APP_VERSION };   // v86
    if (pdfOut && pdfOut.fileId) {
      result.pdfId = pdfOut.fileId;
      result.pdfName = pdfOut.name;
      result.pdfUrl = pdfOut.url;
    }
    return result;
  } catch (err) {
    Logger.log('submitChecklist error: %s', errMsg_(err));
    return fail_('SERVER_ERROR', errMsg_(err));
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
    if (auditHook) {
      try {
        sendAuditRequestWebhook_(auditHook);
      } catch (hookErr) {
        Logger.log('submitChecklist auto audit webhook failed: %s', errMsg_(hookErr));
      }
      try {
        sendDailyCheckWebhook_(auditHook);
      } catch (dailyErr) {
        Logger.log('submitChecklist daily check webhook failed: %s', errMsg_(dailyErr));
      }
    }
  }
}

// ----- v34d-local：小籠包廚房夜間衛生檢查 -----

/** 夜間頁檢查類型（前端 payload.checkType）與名稱（主畫面按鈕原字）。 */
var XLB_NIGHT_CHECK_TYPE = 'xlb_night';
var XLB_NIGHT_CHECK_NAME = '小籠包廚房夜間衛生檢查';
var XLB_NIGHT_CHECK_NAME_EN = 'XLB kitchen night sanitation check';
/** 夜間檢查另存同一試算表（五味鼎 Daily Check 資料庫）的獨立分頁，不動 opening_checks 欄位。缺分頁時自動新增並寫表頭。 */
var XLB_NIGHT_TAB_NAME = 'xlb_night_checks';
var XLB_NIGHT_HEADERS = [
  'submission_id', '送出時間', '檢查類型', '店名', '店內位置', '日期', '檢查時間', '檢查人', '登入帳號', '角色', '角色代碼',
  '煮麵區照片1', '煮麵區照片2', '小籠包區照片1', '二槽水槽照片1', '出菜口照片1', '出菜口照片2',
  '備註', '備註原文', '備註語言',
  '簽名', 'GPS緯度', 'GPS經度', '距離店家(公尺)', '定位方式', '門市來源', 'PDF', '備註英文翻譯',
  '小籠包區照片2'
];
/** v40：xlb_night_checks 既有格線是 A–AB（28 欄，最後一欄「備註英文翻譯」）。新欄「小籠包區照片2」補在右側 AC，不插入、不改前面欄位順序。寫表頭或值之前必須先把格線擴到 getMaxColumns() >= 需要欄數，否則 getRange 會超出上限而丟出。 */
var XLB_NIGHT_PHOTO2_HEADER = '小籠包區照片2';
/** v50：Audit Bot 寫入 xlb_night_audit_results（一列一張照片）。舊名 xlb_audit_results 不存在。此分頁只讀，不寫入。 */
var XLB_AUDIT_TAB_NAME = 'xlb_night_audit_results';
var CASH_AUDIT_TAB_NAME = 'cash_audit_results';
var XLB_NIGHT_PHOTO_AREAS = [
  { id: 'main_area', sectionNo: 1, label: '煮麵區', labelEn: 'Noodle cooking area', labelEs: 'Área de cocción de fideos', headers: ['煮麵區照片1', '煮麵區照片2'] },
  { id: 'xlb_area', sectionNo: 2, label: '小籠包區', labelEn: 'Xiaolongbao (XLB) station', labelEs: 'Área de xiaolongbao (XLB)', headers: ['小籠包區照片1', '小籠包區照片2'] },
  { id: 'sink_2comp', sectionNo: 3, label: '水槽', labelEn: 'Sink', labelEs: 'Fregadero', headers: ['二槽水槽照片1'] },   // v94：顯示名改「水槽」；headers 是資料鍵（對應 Mac sink_2comp_photo1），不改
  { id: 'pass_window', sectionNo: 4, label: '出菜口', labelEn: 'Food pass window', labelEs: 'Ventanilla de salida de platos', headers: ['出菜口照片1', '出菜口照片2'] }
];
var XLB_SECTION_MARKS_ = ['一', '二', '三', '四'];
function xlbSectionPrefix_(n, lang) {
  n = parseInt(n, 10);
  if (!isFinite(n) || n < 1) return '';
  if (lang === 'en' || lang === 'es') return String(n) + '. ';
  var mark = XLB_SECTION_MARKS_[n - 1];
  return (mark || String(n)) + '、';
}
function xlbAreaSectionLabel_(area, lang) {
  if (!area) return '';
  var name = (lang === 'en' && area.labelEn) ? area.labelEn : ((lang === 'es' && area.labelEs) ? area.labelEs : area.label);
  return xlbSectionPrefix_(area.sectionNo, lang) + name;
}
var XLB_NIGHT_NOTE_MAX = 2000;
var XLB_NIGHT_TRANSLATE_FAIL = '(EN translation 待補)';
var XLB_NIGHT_EN_PENDING = '英文翻譯待補';

/**
 * 備註語言判斷（不呼叫外部服務）：
 *  1) 含中日韓漢字 → zh
 *  2) 含西文專用字元（ñ ¿ ¡ á é í ó ú ü）或西文常用字比英文常用字多 → es
 *  3) 其他 → en（只顯示英文原文，不翻譯）
 */
var XLB_ES_WORDS = ['el','la','los','las','de','del','que','y','en','un','una','es','está','esta','están','estan','no','sí','si','muy','hay','con','para','por','pero','limpio','limpia','limpios','sucio','sucia','todo','bien','falta','faltan','agua','piso','cocina','mesa','también','tambien','se','lo','al','más','mas','ya','hoy','noche','fregadero'];
var XLB_EN_WORDS = ['the','a','an','is','are','was','and','of','to','in','it','clean','dirty','all','good','ok','not','no','yes','with','for','but','missing','floor','sink','kitchen','table','done','need','needs','today','tonight','on','at','be','has','have'];

function detectNoteLang_(text) {
  var s = String(text || '');
  if (/[\u3400-\u9fff\uf900-\ufaff]/.test(s)) return 'zh';
  if (/[ñÑ¿¡áéíóúÁÉÍÓÚüÜ]/.test(s)) return 'es';
  var words = s.toLowerCase().match(/[a-zñáéíóúü]+/g) || [];
  var es = 0, en = 0;
  for (var i = 0; i < words.length; i++) {
    if (XLB_ES_WORDS.indexOf(words[i]) >= 0) es++;
    if (XLB_EN_WORDS.indexOf(words[i]) >= 0) en++;
  }
  return es > en ? 'es' : 'en';
}

/**
 * 備註一律雙語：中文 → 「中文原文\nEN: 英譯」；西文 → 「西文原文\nEN: 英譯」；英文 → 只放英文。
 * 翻譯用 Apps Script 內建 LanguageApp.translate（不需金鑰）。失敗時保留原文並加「(EN translation 待補)」，不擋送出。
 * 回傳 { text: 雙語結果, original, lang, translated: bool, failed: bool }。空白備註回傳 text ''。
 */
function parseExistingBilingualNote_(text) {
  var s = String(text || '');
  var m = s.match(/^(?!\s*$)([\s\S]*?)\n(?:EN:\s*(.+)|(\(EN translation 待補\))|(英文翻譯待補))\s*$/);
  if (!m) return null;
  var original = m[1].replace(/\s+$/, '');
  if (m[2] != null && String(m[2]).trim()) return { original: original, en: String(m[2]).trim(), failed: false };
  return { original: original, en: XLB_NIGHT_EN_PENDING, failed: true };
}

function bilingualNote_(raw) {
  var original = String(raw == null ? '' : raw).replace(/\r\n?/g, '\n').trim();
  if (original.length > XLB_NIGHT_NOTE_MAX) original = original.slice(0, XLB_NIGHT_NOTE_MAX);
  if (!original) return { text: '', original: '', en: '', lang: '', translated: false, failed: false };
  var existing = parseExistingBilingualNote_(original);
  if (existing) {
    var lang0 = detectNoteLang_(existing.original) || 'en';
    var text0 = existing.failed ? (existing.original + '\n' + XLB_NIGHT_TRANSLATE_FAIL) : (lang0 === 'en' && existing.en === existing.original ? existing.original : (existing.original + '\nEN: ' + existing.en));
    return { text: text0, original: existing.original, en: existing.en, lang: lang0, translated: !existing.failed, failed: existing.failed };
  }
  var lang = detectNoteLang_(original);
  if (lang === 'en') return { text: original, original: original, en: original, lang: 'en', translated: false, failed: false };
  var en = '';
  try {
    if (typeof LanguageApp !== 'undefined' && LanguageApp && LanguageApp.translate) {
      en = String(LanguageApp.translate(original, lang === 'zh' ? 'zh-TW' : 'es', 'en') || '').trim();
    }
  } catch (err) {
    Logger.log('bilingualNote_ translate failed: %s', errMsg_(err));
    en = '';
  }
  if (!en) return { text: original + '\n' + XLB_NIGHT_TRANSLATE_FAIL, original: original, en: XLB_NIGHT_EN_PENDING, lang: lang, translated: false, failed: true };
  return { text: original + '\nEN: ' + en, original: original, lang: lang, en: en, translated: true, failed: false };
}

/**
 * v36a-local：夜間頁備註麥克風 — 自動判斷說話語言（英文／西文／中文，不用手動選）。
 * Web Speech（SpeechRecognition）必須先指定語言、不能自動判斷，所以獨立網域版改成：
 *   瀏覽器 getUserMedia 錄音 → 前端轉成 16 kHz 單聲道 WAV → JSON API → 這裡呼叫 Gemini（金鑰在 Script Properties
 *   GEMINI_API_KEY，與 Weekly Meeting 同一把）做逐字稿＋語言判斷 → 用既有 LanguageApp 翻成英文（與「翻譯」按鈕同一套規則：
 *   中文／西文 → 原文＋EN 英譯；英文 → 只存英文）。
 * 沒有金鑰：getXlbVoiceConfig 回 stt:false，前端退回 v34f 行為（Web Speech 或「請用鍵盤上的麥克風說話」）。
 * 錄音不存 Drive、不寫進 Sheet；只有逐字稿進備註欄（送出時仍走 v34f 的備註雙語邏輯，PDF 欄仍空白）。
 */
var XLB_VOICE_MAX_SECONDS = 60;
var XLB_VOICE_MAX_B64 = 4 * 1024 * 1024;          // 60 秒 16 kHz WAV ≈ 1.9 megabyte → base64 ≈ 2.6 megabyte
var XLB_VOICE_MIMES = ['audio/wav'];
var XLB_VOICE_DEFAULT_MODEL = 'gemini-2.5-flash';
FRIENDLY_ERRORS.STT_UNAVAILABLE = '語音辨識尚未設定，請用鍵盤上的麥克風說話';
FRIENDLY_ERRORS.STT_FAILED = '語音辨識失敗，請再試一次或直接打字';
FRIENDLY_ERRORS.AUDIO_INVALID = '錄音格式不正確，請再錄一次';

function xlbVoiceKey_() {
  try { return String(PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY') || '').trim(); } catch (e) { return ''; }
}
function xlbVoiceModel_() {
  var m = '';
  try { m = String(PropertiesService.getScriptProperties().getProperty('GEMINI_MODEL') || '').trim(); } catch (e) { m = ''; }
  return /^[A-Za-z0-9._-]{3,60}$/.test(m) ? m : XLB_VOICE_DEFAULT_MODEL;
}

/** 前端建夜間備註區時問一次：能不能用自動判斷語言的語音輸入（不回傳金鑰本身）。 */
function getXlbVoiceConfig(token) {
  var session = loadSession_(token);
  if (!session) return fail_('NO_SESSION');
  var denied = denyUnlessAnyHomeItem_(session, [XLB_NIGHT_CHECK_TYPE, PRE_OPEN_CHECK_TYPE]);   // v100：開店前檢查第 10 項也用麥克風
  if (denied) return denied;
  return { ok: true, stt: !!xlbVoiceKey_(), maxSeconds: XLB_VOICE_MAX_SECONDS, mimes: XLB_VOICE_MIMES.slice() };
}

function normVoiceLang_(v) {
  var s = String(v || '').trim().toLowerCase();
  if (/^(zh|cmn|yue|chinese|mandarin)/.test(s) || s === '中文') return 'zh';
  if (/^(es|spa|spanish)/.test(s) || s === 'español') return 'es';
  if (/^(en|eng|english)/.test(s)) return 'en';
  return '';
}

/** 呼叫 Gemini：回 { lang:'zh'|'en'|'es'|'', text } ；失敗丟例外。 */
function geminiTranscribe_(key, mime, b64) {
  var prompt = [
    'You transcribe short voice notes recorded by restaurant kitchen supervisors.',
    'The speaker uses exactly one of: Mandarin Chinese, English, or Spanish. Detect which one from the audio itself.',
    'Transcribe verbatim in the spoken language. For Mandarin, write Traditional Chinese characters (Taiwan usage) with Chinese punctuation.',
    'Do not translate. Do not add anything that was not said. If there is no intelligible speech, return an empty text.',
    'Reply with JSON only: {"language":"zh"|"en"|"es","text":"..."}'
  ].join('\n');
  var url = 'https://generativelanguage.googleapis.com/v1beta/models/' + encodeURIComponent(xlbVoiceModel_()) + ':generateContent';
  var resp = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    headers: { 'x-goog-api-key': key },
    muteHttpExceptions: true,
    payload: JSON.stringify({
      contents: [{ role: 'user', parts: [{ text: prompt }, { inline_data: { mime_type: mime, data: b64 } }] }],
      generationConfig: { temperature: 0, responseMimeType: 'application/json' }
    })
  });
  var code = resp.getResponseCode();
  var body = String(resp.getContentText() || '');
  if (code !== 200) throw new Error('Gemini HTTP ' + code + ': ' + body.slice(0, 200));
  var data = JSON.parse(body);
  var parts = (((data.candidates || [])[0] || {}).content || {}).parts || [];
  var txt = parts.map(function (x) { return x && x.text ? x.text : ''; }).join('').trim();
  txt = txt.replace(/^```(?:json)?\s*/i, '').replace(/\s*```$/, '');
  var out = JSON.parse(txt);
  return { lang: normVoiceLang_(out.language || out.lang), text: String(out.text || '').trim() };
}

/** 依偵測到的語言翻成英文（與 bilingualNote_ 同格式；只是來源語言用語音判斷結果，不靠文字猜）。 */
function voiceNoteBilingual_(text, lang) {
  var original = String(text || '').replace(/\r\n?/g, '\n').trim().slice(0, XLB_NIGHT_NOTE_MAX);
  if (!original) return { text: '', original: '', en: '', lang: lang || '', translated: false, failed: false };
  if (!lang) lang = detectNoteLang_(original);
  if (lang === 'en') return { text: original, original: original, en: original, lang: 'en', translated: false, failed: false };
  var en = '';
  try { en = String(LanguageApp.translate(original, lang === 'zh' ? 'zh-TW' : 'es', 'en') || '').trim(); } catch (err) { en = ''; }
  if (!en) return { text: original + '\n' + XLB_NIGHT_TRANSLATE_FAIL, original: original, en: XLB_NIGHT_EN_PENDING, lang: lang, translated: false, failed: true };
  return { text: original + '\nEN: ' + en, original: original, en: en, lang: lang, translated: true, failed: false };
}

/**
 * 夜間備註語音 → 逐字稿＋語言＋英譯。audio = { mime:'audio/wav', data:<base64>, seconds }。
 * 回 { ok, lang, text, en, bilingual, translated, failed } 或 fail_(STT_UNAVAILABLE | STT_FAILED | AUDIO_INVALID | …)。
 */
function transcribeXlbNightAudio(token, audio) {
  try {
    var session = loadSession_(token);
    if (!session) return fail_('NO_SESSION');
    var denied = denyUnlessAnyHomeItem_(session, [XLB_NIGHT_CHECK_TYPE, INNER_KITCHEN_CHECK_TYPE, PRE_OPEN_CHECK_TYPE]);   // v92：內廚房頁共用備註麥克風／翻譯；v100：開店前檢查也共用
    if (denied) return denied;
    var key = xlbVoiceKey_();
    if (!key) return fail_('STT_UNAVAILABLE');
    audio = audio || {};
    var mime = String(audio.mime || '').toLowerCase().split(';')[0].trim();
    var b64 = String(audio.data || '').replace(/^data:[^,]*,/, '');
    if (XLB_VOICE_MIMES.indexOf(mime) < 0 || !b64 || b64.length > XLB_VOICE_MAX_B64 || !/^[A-Za-z0-9+/=]+$/.test(b64)) return fail_('AUDIO_INVALID');
    var res;
    try { res = geminiTranscribe_(key, mime, b64); } catch (e1) {
      Logger.log('transcribeXlbNightAudio gemini failed: %s', errMsg_(e1));
      return fail_('STT_FAILED');
    }
    if (!res.text) return { ok: true, lang: res.lang || '', text: '', en: '', bilingual: '', translated: false, failed: false, empty: true };
    var lang = res.lang || detectNoteLang_(res.text);
    var note = voiceNoteBilingual_(res.text, lang);
    return { ok: true, lang: lang, text: note.original, en: note.en, bilingual: note.text, translated: note.translated, failed: note.failed };
  } catch (err) {
    Logger.log('transcribeXlbNightAudio error: %s', errMsg_(err));
    return fail_('SERVER_ERROR', errMsg_(err));
  }
}

/** 預覽翻譯：主管在夜間頁按「翻譯」時呼叫。失敗不擋，回傳原文 + 英文翻譯待補。已是雙語則不再翻譯。 */
function translateXlbNightNote(token, text) {
  try {
    var session = loadSession_(token);
    if (!session) return fail_('NO_SESSION');
    var denied = denyUnlessAnyHomeItem_(session, [XLB_NIGHT_CHECK_TYPE, INNER_KITCHEN_CHECK_TYPE, PRE_OPEN_CHECK_TYPE]);   // v92：內廚房頁共用備註麥克風／翻譯；v100：開店前檢查也共用
    if (denied) return denied;
    var note = bilingualNote_(text);
    return { ok: true, text: note.text, original: note.original, en: note.en, lang: note.lang, translated: note.translated, failed: note.failed };
  } catch (err) {
    Logger.log('translateXlbNightNote error: %s', errMsg_(err));
    return fail_('SERVER_ERROR', errMsg_(err));
  }
}

function chicagoNowParts_() {
  var d = new Date();
  return {
    date: Utilities.formatDate(d, TZ, 'yyyy-MM-dd'),
    time: Utilities.formatDate(d, TZ, 'HH:mm'),
    datetime: Utilities.formatDate(d, TZ, 'yyyy-MM-dd HH:mm:ss')
  };
}

/** 日期／檢查時間一律用伺服器 America/Chicago 現在時間，不采信客戶端；若客戶端不一致只記 log。 */
function applyServerCheckClock_(payload) {
  payload = payload || {};
  var now = chicagoNowParts_();
  var clientDate = String(payload.date || '').trim();
  var clientTime = String((payload.checkTime || payload.time) || '').trim();
  if (clientDate && clientDate !== now.date) Logger.log('applyServerCheckClock_ date mismatch client=%s server=%s', clientDate, now.date);
  if (clientTime && clientTime !== now.time) Logger.log('applyServerCheckClock_ time mismatch client=%s server=%s', clientTime, now.time);
  payload.date = now.date;
  payload.checkTime = now.time;
  if (payload.inspector || payload.who || payload.checker) {
    Logger.log('applyServerCheckClock_ ignored client inspector');
  }
  return payload;
}

// ===== v83（Todd 12/9 7:58–8:11 PM CT）：小籠包夜間衛生檢查只用 Mac Air Postgres（wuweidin_daily_check），不讀、不寫試算表 =====
// 版本分界：v83 起（含）夜間檢查的送件、最近紀錄、餐館 Audit 清單、稽核結果、照片授權，全部走 Mac 接收程式 /xlb/*。
// v82 以前的版本照舊用試算表。退回＝把 v82 重新部署成新版本（v83 沒有開關、沒有試算表備援）。
// Mac 或資料庫連不上 → 送出顯示失敗、什麼都不存、不送通知；讀取顯示明確錯誤。
// 網址：XLB_MAC_URL（選用）→ 否則 MEETING_MAC_RECEIVER_URL；token：MEETING_MAC_RECEIVER_TOKEN（X-Receiver-Token）。
var XLB_MAC_URL_PROP = 'XLB_MAC_URL';
var XLB_PG_STORAGE = 'postgres:wuweidin_daily_check.xlb_night_checks';
/** [Postgres 欄名, 試算表表頭]。前 29 個與 XLB_NIGHT_HEADERS 同順序。 */
var XLB_PG_CHECK_COLS = [
  ['submission_id', 'submission_id'], ['submitted_at', '送出時間'], ['check_type', '檢查類型'], ['store_name', '店名'],
  ['in_store_location', '店內位置'], ['check_date', '日期'], ['check_time', '檢查時間'], ['inspector', '檢查人'],
  ['login_account', '登入帳號'], ['role', '角色'], ['role_code', '角色代碼'], ['noodle_area_photo1', '煮麵區照片1'],
  ['noodle_area_photo2', '煮麵區照片2'], ['xlb_area_photo1', '小籠包區照片1'], ['sink_2comp_photo1', '二槽水槽照片1'],
  ['pass_window_photo1', '出菜口照片1'], ['pass_window_photo2', '出菜口照片2'], ['note', '備註'], ['note_original', '備註原文'],
  ['note_language', '備註語言'], ['signature', '簽名'], ['gps_lat', 'GPS緯度'], ['gps_lng', 'GPS經度'],
  ['distance_m', '距離店家(公尺)'], ['location_method', '定位方式'], ['store_source', '門市來源'], ['pdf', 'PDF'],
  ['note_en', '備註英文翻譯'], ['xlb_area_photo2', '小籠包區照片2'], ['test_flag', '測試標記'], ['app_version', '版本']
];
var XLB_PG_AUDIT_COLS = [
  ['audited_at', '稽核時間'], ['store', '店'], ['source_row_or_submitted_at', '原始列號或送出時間'], ['inspector', '檢查人'],
  ['area', '區域'], ['photo_url', '照片連結'], ['text_read_from_photo', '照片中讀到的文字'], ['cleanliness_score', '乾淨度分數(0-10)'],
  ['audit_result', '稽核結果'], ['reason', '理由'], ['item_prescreen', '項目初篩(pass/fail)'], ['item_code', '項目代碼'],
  ['submission_id', 'submission_id'],
  ['audit_result_en', 'audit_result_en'], ['audit_result_es', 'audit_result_es'], ['reason_en', 'reason_en'], ['reason_es', 'reason_es']   // v104
];
/** audit_request 的 photos：photo_index 1–7 與 /xlb/audit_write 相同。 */
var XLB_PG_PHOTO_SLOTS = [
  [1, 'main_area', 'noodle_area_photo1'], [2, 'main_area', 'noodle_area_photo2'], [3, 'xlb_area', 'xlb_area_photo1'],
  [4, 'xlb_area', 'xlb_area_photo2'], [5, 'sink_2comp', 'sink_2comp_photo1'], [6, 'pass_window', 'pass_window_photo1'],
  [7, 'pass_window', 'pass_window_photo2']
];

function xlbMacConfig_() {
  var url = String(getProp_(XLB_MAC_URL_PROP) || getProp_(MEETING_MAC_URL_PROP) || '').trim().replace(/\/+$/, '');
  if (!url) return null;
  if (!(/^https:\/\/[^\s\/]+/i.test(url) || /^http:\/\/(127\.0\.0\.1|localhost)(:\d+)?(\/|$)/i.test(url))) return null;
  return { base: url, token: String(getProp_(MEETING_MAC_TOKEN_PROP) || '').trim() };
}

/** 呼叫 Mac /xlb/*。回 {ok:true, body} 或 {ok:false, code}。永遠不丟例外；記錄不含 token、不含資料內容。 */
function xlbMacCall_(path, body) {
  var cfg = xlbMacConfig_();
  if (!cfg) return { ok: false, code: 'XLB_DB_NOT_CONFIGURED' };
  try {
    var headers = {};
    if (cfg.token) headers['X-Receiver-Token'] = cfg.token;
    var resp = UrlFetchApp.fetch(cfg.base + path, { method: 'post', contentType: 'application/json', headers: headers,
      payload: JSON.stringify(body || {}), muteHttpExceptions: true, followRedirects: true });
    var http = resp.getResponseCode();
    var out = null;
    try { out = JSON.parse(resp.getContentText()); } catch (eJ) { out = null; }
    if (http === 200 && out && out.ok === true) return { ok: true, body: out };
    var se = out && out.error ? String(out.error).slice(0, 40) : '';
    Logger.log('xlb mac %s http=%s error=%s', path, http, se);
    return { ok: false, code: http === 400 ? 'XLB_BAD_REQUEST' : 'XLB_DB_UNAVAILABLE', http: http, serverError: se };
  } catch (err) {
    Logger.log('xlb mac %s exception: %s', path, meetingMacRedact_(errMsg_(err)).slice(0, 120));
    return { ok: false, code: 'XLB_DB_UNAVAILABLE' };
  }
}

function xlbFail_(r, kind) {
  var code = kind === 'read' ? 'XLB_DB_READ_UNAVAILABLE' : 'XLB_DB_UNAVAILABLE';
  if (r && r.code === 'XLB_DB_NOT_CONFIGURED') code = 'XLB_DB_NOT_CONFIGURED';
  else if (r && r.code === 'XLB_BAD_REQUEST' && kind !== 'read') code = 'XLB_BAD_REQUEST';
  return fail_(code);
}

/** Postgres 列（英文鍵）→ 和試算表一樣的中文表頭二維陣列（第 0 列是表頭），既有解析程式照用。rowNos[i] = 第 i 列的 row_no。 */
function xlbPgTable_(rows) {
  var headers = XLB_PG_CHECK_COLS.map(function (c) { return c[1]; });
  var values = [headers.slice()];
  var rowNos = [0];
  for (var i = 0; i < (rows || []).length; i++) {
    var src = rows[i] || {};
    var v = [];
    for (var c = 0; c < XLB_PG_CHECK_COLS.length; c++) {
      var x = src[XLB_PG_CHECK_COLS[c][0]];
      v.push(x == null ? '' : String(x));
    }
    values.push(v);
    rowNos.push(parseInt(src.row_no, 10) || 0);
  }
  return { headers: headers, values: values, displays: values, rowNos: rowNos };
}

function xlbPgAuditPack_(audits) {
  var headers = XLB_PG_AUDIT_COLS.map(function (c) { return c[1]; });
  var values = [headers.slice()];
  for (var i = 0; i < (audits || []).length; i++) {
    var src = audits[i] || {};
    var v = [];
    for (var c = 0; c < XLB_PG_AUDIT_COLS.length; c++) {
      var x = src[XLB_PG_AUDIT_COLS[c][0]];
      v.push(x == null ? '' : String(x));
    }
    values.push(v);
  }
  return { headers: headers, values: values, displays: values };
}

function xlbPgList_(filter) {
  var r = xlbMacCall_('/xlb/list', filter || {});
  if (!r.ok) return { ok: false, r: r };
  return { ok: true, table: xlbPgTable_(r.body.rows || []), audits: xlbPgAuditPack_(r.body.audits || []) };
}

function xlbStoreNames_(store) {
  var out = [];
  [store && store.shortName, store && store.name, store && store.id].forEach(function (n) {
    n = String(n || '').trim();
    if (n && out.indexOf(n) < 0) out.push(n);
  });
  return out;
}

/** 'YYYY-M-D HH:MM(:SS)' → 'YYYY-MM-DD HH:MM'（給 /xlb/list submitted_prefix）；看不懂回 ''。 */
function xlbSubmittedPrefix_(submitted) {
  var s = String(submitted || '').replace(/T/g, ' ').replace(/\//g, '-').replace(/\s+/g, ' ').trim();
  var m = s.match(/(\d{4})-(\d{1,2})-(\d{1,2}) (\d{1,2}):(\d{2})/);
  if (!m) return '';
  function p2(n) { n = parseInt(n, 10); return (n < 10 ? '0' : '') + n; }
  return m[1] + '-' + p2(m[2]) + '-' + p2(m[3]) + ' ' + p2(m[4]) + ':' + m[5];
}

/** 稽核列屬於哪一筆送件：兩邊都有 submission_id 就只比 submission_id；否則用舊規則（第N列｜送出時間）。 */
function xlbAuditMatches_(auditSid, source, rec) {
  var a = String(auditSid || '').trim();
  var b = String((rec && rec.xlbSubmissionId) || '').trim();
  if (a && b) return a === b;
  return auditSourceMatchesReport_(source, rec && rec.sheetRow, rec && rec.submitted);
}

function xlbHookPhotos_(pgRow) {
  var out = [];
  for (var i = 0; i < XLB_PG_PHOTO_SLOTS.length; i++) {
    var s = XLB_PG_PHOTO_SLOTS[i];
    var u = String((pgRow && pgRow[s[2]]) || '').trim();
    out.push({ photo_index: s[0], item_code: s[1], photo_url: (u && u !== PENDING) ? u : '' });
  }
  return out;
}

/** 給 audit_request 用的紀錄（和 lookupXlbNightForAudit_ 回傳格式相同）。 */
function xlbAuditRecFromTable_(t, r) {
  var headers = t.headers, row = t.values[r];
  var pgRow = {};
  for (var c = 0; c < XLB_PG_CHECK_COLS.length; c++) pgRow[XLB_PG_CHECK_COLS[c][0]] = row[c];
  var submittedAt = auditCellText_(row, auditHeaderIndex_(headers, '送出時間'));
  return {
    checkType: XLB_NIGHT_CHECK_TYPE,
    checkName: XLB_NIGHT_CHECK_NAME,
    sheetName: XLB_PG_STORAGE,
    sheetRow: t.rowNos[r],
    store: auditCellText_(row, auditHeaderIndex_(headers, '店名')),
    date: auditCellText_(row, auditHeaderIndex_(headers, '日期')),
    checker: auditCellText_(row, auditHeaderIndex_(headers, '檢查人')),
    checkTime: formatCheckTimeCell_(row[auditHeaderIndex_(headers, '檢查時間')]),
    submittedAt: submittedAt,
    reportKey: makeAuditReportKey_(t.rowNos[r], submittedAt),
    submissionId: pgRow.submission_id,
    appVersion: pgRow.app_version || '',
    photos: xlbHookPhotos_(pgRow)
  };
}

/** 依報告編號（第N列／送出時間）找 Postgres 的那一筆。回 {got, r}；r = 0 表示找不到。連不上 → 丟 XLB_DB_READ_UNAVAILABLE。 */
function xlbFindByReport_(parsed, withAudits) {
  var tries = [];
  if (parsed && parsed.row) tries.push({ row_no: parsed.row });
  var pre = xlbSubmittedPrefix_(parsed && parsed.submitted);
  if (pre) tries.push({ submitted_prefix: pre });
  for (var i = 0; i < tries.length; i++) {
    var q = tries[i];
    q.limit = 5;
    if (withAudits) q.include_audits = true;
    var got = xlbPgList_(q);
    if (!got.ok) throw new Error('XLB_DB_READ_UNAVAILABLE');
    var t = got.table;
    for (var r = 1; r < t.values.length; r++) {
      var sub = auditCellText_(t.values[r], auditHeaderIndex_(t.headers, '送出時間'));
      if (q.row_no && parsed.submitted && !submittedTimeMatches_(sub, parsed.submitted)) continue;
      return { got: got, r: r };
    }
  }
  return { got: null, r: 0 };
}

/** 稽核狀態（Postgres）。和 findAuditStatusInTab_ 回傳格式相同。 */
function xlbAuditStatusPg_(parsed) {
  var hit = xlbFindByReport_(parsed, true);
  if (!hit.r) return classifyAuditMappedRows_([]);
  var t = hit.got.table;
  var rec = { sheetRow: t.rowNos[hit.r], submitted: auditCellText_(t.values[hit.r], 1), xlbSubmissionId: t.values[hit.r][0] };
  var pack = hit.got.audits;
  // v96：這一筆的稽核結果改用 POST /xlb/audit_list {submission_id}（不帶 exclude_test），測試列的「未稽核：」結果才看得到。
  // 讀不到就沿用 /xlb/list include_audits 的結果（v95 行為）。
  var sid96 = String(rec.xlbSubmissionId || '').trim();
  if (sid96) {
    var al96 = xlbMacCall_('/xlb/audit_list', { submission_id: sid96, limit: 500 });
    if (al96.ok) pack = xlbPgAuditPack_(al96.body.rows || []);
  }
  var idx = auditResultsColIndex_(pack.headers);
  var mapped = [];
  for (var a = 1; a < pack.values.length; a++) {
    var row = pack.values[a];
    if (auditRowEmpty_(row)) continue;
    if (!xlbAuditMatches_(row[idx.submissionId], row[idx.source], rec)) continue;
    mapped.push(mapAuditResultRow_(row, row, idx));
  }
  return classifyAuditMappedRows_(mapped);
}

/** 和 attachAuditFlagsFromTab_ 相同，但稽核列來自 Postgres，且優先用 submission_id 對應。 */
function xlbAttachAuditFlagsPg_(rows, pack) {
  if (!rows || !rows.length || !pack) return;
  var idx = auditResultsColIndex_(pack.headers);
  var mapped = [], sids = [], sources = [];
  for (var r = 1; r < pack.values.length; r++) {
    var row = pack.values[r];
    if (auditRowEmpty_(row)) continue;
    mapped.push(mapAuditResultRow_(row, row, idx));
    sids.push(String(row[idx.submissionId] || '').trim());
    sources.push(String(row[idx.source] || '').trim());
  }
  for (var i = 0; i < rows.length; i++) {
    var rec = rows[i];
    var group = [];
    for (var j = 0; j < mapped.length; j++) {
      if (xlbAuditMatches_(sids[j], sources[j], rec)) group.push(mapped[j]);
    }
    var classified = classifyAuditMappedRows_(group);
    rec.auditState = classified.state;
    rec.audited = isTerminalAuditState_(classified.state);
    rec.auditOverall = classified.overall || null;
    rec.auditPhotoCount = classified.itemCount || classified.photoCount || 0;
    rec.auditItemCount = rec.auditPhotoCount;
    applyBotVerdictV52_(rec, classified);
    applyAuditOutcomeV97_(rec, classified);   // v97
  }
}
// ===== end v83 helpers =====
// ===== v84（Todd 12/9 9:02 PM 語音核准）：夜間檢查送出後「立刻回成功」，Audit Bot 的 audit_request 改成背景送 =====
// v83 的 submitXlbNightCheck_ 會在 finally 裡依序同步呼叫：主管通知 webhook → Audit Bot audit_request（UrlFetch，沒有逾時設定，會一路等到 Audit Bot 回應）。
// v84：Mac Postgres 寫入成功後只送主管通知（不變），audit_request 不在送出流程裡送；改由前端收到成功後「立刻」補一個 sendXlbAuditRequest
// （獨立的伺服器呼叫，使用者不用等）。這個呼叫只送「已經存進 Postgres」的那一筆，payload 與 v83 相同（讀 Postgres 重組）。
// 安全網（不需要 ScriptApp 觸發器，所以不增加 OAuth 權限）：
//   1) 前端把還沒確認送出的 submission_id 記在 localStorage，下次開頁面時補送；
//   2) sendXlbAuditRequest 每次呼叫後順便「掃描」最近 36 小時內、app_version ≥ v84、Postgres 還沒有任何稽核列、且送出超過 2 分鐘、
//      又沒有送出紀錄的夜間檢查，補送 audit_request（最多 2 筆，單次呼叫）。
// 不重複：以 CacheService 的 claim（wwd_xlb_aud_<submission_id>）＋Postgres 已有稽核列＋既有 10 分鐘 reportKey 冷卻三層擋住；
// 送出失敗只記 Logger（不含 token／webhook 金鑰），claim 清掉讓前端可重試（最多 3 次）。完全不碰試算表。
var XLB_AUDIT_CLAIM_PREFIX = 'wwd_xlb_aud_';
var XLB_AUDIT_CLAIM_TTL_S = 21600;               // CacheService 上限 6 小時
var XLB_AUDIT_INFLIGHT_MS = 300000;              // 另一個呼叫正在送：5 分鐘內不重送
var XLB_AUDIT_MAX_ATTEMPTS = 3;
var XLB_AUDIT_SWEEP_MIN_AGE_MS = 120000;         // 送出超過 2 分鐘才由掃描補送（避免和前端正常補送搶）
var XLB_AUDIT_SWEEP_MAX_AGE_MS = 36 * 3600000;
var XLB_AUDIT_SWEEP_MAX_SENDS = 2;
var XLB_AUDIT_MIN_VERSION = 84;
var XLB_UUID_RE_ = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;

function xlbVersionNum_(v) {
  var m = String(v || '').match(/^v(\d+)/i);
  return m ? parseInt(m[1], 10) : 0;
}

function xlbAuditClaimGet_(sid) {
  try {
    var raw = CacheService.getScriptCache().get(XLB_AUDIT_CLAIM_PREFIX + sid);
    return raw ? JSON.parse(raw) : null;
  } catch (e) { return null; }
}

function xlbAuditClaimPut_(sid, obj) {
  try { CacheService.getScriptCache().put(XLB_AUDIT_CLAIM_PREFIX + sid, JSON.stringify(obj), XLB_AUDIT_CLAIM_TTL_S); } catch (e) {}
}

/** 在很短的鎖裡搶「送這一筆」。回 {claimed:true, n} 或 {claimed:false, state:'sent'|'inflight'|'exhausted'|'busy'}。 */
function xlbAuditTryClaim_(sid) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(8000)) return { claimed: false, state: 'busy' };
  try {
    var c = xlbAuditClaimGet_(sid);
    var now = new Date().getTime();
    if (c && c.done) return { claimed: false, state: 'sent' };
    if (c && c.at && now - c.at < XLB_AUDIT_INFLIGHT_MS && !c.failed) return { claimed: false, state: 'inflight' };
    var n = (c && c.n) || 0;
    if (n >= XLB_AUDIT_MAX_ATTEMPTS) return { claimed: false, state: 'exhausted' };
    xlbAuditClaimPut_(sid, { n: n + 1, at: now, done: false, failed: false });
    return { claimed: true, n: n + 1 };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/** 已 claim 的那一筆：送 audit_request（沿用 sendAuditRequestWebhook_ 與 v83 相同的 payload）。成功 → claim 標 done；失敗 → 標 failed（可重試）。 */
function xlbAuditSendClaimed_(sid, rec, n) {
  var r;
  try { r = sendAuditRequestWebhook_(rec); } catch (e) { r = { ok: false, reason: errMsg_(e) }; }
  var now = new Date().getTime();
  if (r && r.ok) {
    xlbAuditClaimPut_(sid, { n: n, at: now, done: true, failed: false });
    return { ok: true, state: r.cooldown ? 'sent' : 'sent_now' };
  }
  xlbAuditClaimPut_(sid, { n: n, at: now, done: false, failed: true });
  Logger.log('xlb audit_request failed sid=%s attempt=%s reason=%s', sid, n, String((r && r.reason) || 'unknown').slice(0, 80));
  return { ok: false, state: 'failed' };
}

/** 用 submission_id 從 Postgres 找那一筆（含稽核列）。回 {ok, found, table, audits, audited}；Mac 連不上 → ok:false。 */
function xlbAuditFindBySid_(sid) {
  var got = xlbPgList_({ submission_id: sid, limit: 1, include_audits: true });
  if (!got.ok) return { ok: false };
  var t = got.table;
  if (t.values.length < 2) return { ok: true, found: false };
  var idx = auditResultsColIndex_(got.audits.headers);
  var audited = false;
  for (var a = 1; a < got.audits.values.length; a++) {
    if (String(got.audits.values[a][idx.submissionId] || '').trim() === sid) { audited = true; break; }
  }
  return { ok: true, found: true, table: t, audited: audited };
}

/**
 * 前端在夜間檢查送出成功後立刻呼叫（也會在下次開頁面時補呼叫）。submissionId 可以空白（只做掃描）。
 * 回 {ok:true, state:'sent_now'|'sent'|'inflight'|'audited'|'not_eligible'|'busy', swept:N} 或 {ok:false, code}。
 * 這個呼叫會等 Audit Bot 回應（可能很久），但使用者不用等：前端不顯示、不阻擋。
 */
function sendXlbAuditRequest(token, submissionId) {
  try {
    var session = loadSession_(token);
    if (!session) return fail_('NO_SESSION');
    var denied = denyUnlessHomeItem_(session, XLB_NIGHT_CHECK_TYPE);
    if (denied) return denied;
    var sid = String(submissionId || '').trim().toLowerCase();
    var out = { ok: true, state: '', swept: 0 };
    if (sid) {
      if (!XLB_UUID_RE_.test(sid)) return fail_('XLB_BAD_REQUEST');
      var one = xlbAuditSendBySid_(sid);
      if (one.dbDown) return fail_('XLB_DB_READ_UNAVAILABLE');
      if (one.notFound) return { ok: false, code: 'XLB_NOT_FOUND', error: 'not found' };
      out.state = one.state;
      if (one.state === 'failed') { out.ok = false; out.code = 'XLB_AUDIT_SEND_FAILED'; out.error = 'audit request not delivered; will retry'; }
      else if (one.state === 'busy') { out.ok = false; out.code = 'XLB_BUSY'; out.error = 'busy; will retry'; }
    }
    try { out.swept = xlbAuditSweep_(sid); } catch (eS) { Logger.log('xlb audit sweep error: %s', errMsg_(eS)); }
    return out;
  } catch (err) {
    Logger.log('sendXlbAuditRequest error: %s', errMsg_(err));
    return fail_('SERVER_ERROR', errMsg_(err));
  }
}

function xlbAuditSendBySid_(sid) {
  var hit = xlbAuditFindBySid_(sid);
  if (!hit.ok) return { dbDown: true };
  if (!hit.found) return { notFound: true };
  var t = hit.table;
  if (xlbVersionNum_(t.values[1][XLB_PG_CHECK_COLS.length - 1]) < XLB_AUDIT_MIN_VERSION) return { state: 'not_eligible' };   // v83 以前的送件 audit_request 已經在送出時送過
  if (hit.audited) { xlbAuditClaimPut_(sid, { n: 1, at: new Date().getTime(), done: true, failed: false }); return { state: 'audited' }; }
  var cl = xlbAuditTryClaim_(sid);
  if (!cl.claimed) return { state: cl.state };
  return xlbAuditSendClaimed_(sid, xlbAuditRecFromTable_(t, 1), cl.n);
}

/** 掃描最近的 v84 以後夜間檢查：還沒有稽核列、送出超過 2 分鐘、沒有 done／inflight claim → 補送（最多 XLB_AUDIT_SWEEP_MAX_SENDS 筆）。回補送筆數。 */
function xlbAuditSweep_(excludeSid) {
  var from = Utilities.formatDate(new Date(new Date().getTime() - 2 * 86400000), TZ, 'yyyy-MM-dd');
  var got = xlbPgList_({ from: from, limit: 60, include_audits: true });
  if (!got.ok) return 0;
  var t = got.table, idx = auditResultsColIndex_(got.audits.headers), audited = {};
  for (var a = 1; a < got.audits.values.length; a++) audited[String(got.audits.values[a][idx.submissionId] || '').trim()] = true;
  var verCol = XLB_PG_CHECK_COLS.length - 1, now = new Date().getTime(), sent = 0;
  for (var r = 1; r < t.values.length && sent < XLB_AUDIT_SWEEP_MAX_SENDS; r++) {
    var sid = String(t.values[r][0] || '').trim().toLowerCase();
    if (!sid || sid === excludeSid || audited[sid] || !XLB_UUID_RE_.test(sid)) continue;
    if (xlbVersionNum_(t.values[r][verCol]) < XLB_AUDIT_MIN_VERSION) continue;
    var at = 0;
    try { at = Utilities.parseDate(String(t.values[r][1] || ''), TZ, 'yyyy-MM-dd HH:mm:ss').getTime(); } catch (eP) { at = 0; }
    if (!at || now - at < XLB_AUDIT_SWEEP_MIN_AGE_MS || now - at > XLB_AUDIT_SWEEP_MAX_AGE_MS) continue;
    var c0 = xlbAuditClaimGet_(sid);
    if (c0 && c0.done) continue;
    var cl = xlbAuditTryClaim_(sid);
    if (!cl.claimed) continue;
    var res = xlbAuditSendClaimed_(sid, xlbAuditRecFromTable_(t, r), cl.n);
    if (res.ok) sent++;
  }
  return sent;
}
// ===== end v84 helpers =====

// ===== v86（Todd 12/9 10:10–10:12 PM CT 電話）：前台早上例行檢查 opening_checks、前台晚上例行檢查 nightly_closing＋server_tips 只用 Mac Air Postgres =====
// v86 起（含）這三張表的送出、清單、餐館 Audit 讀取、稽核結果頁讀取、照片授權、對應開店檢查、日期已送出檢查、分潤統計，全部走 Mac 接收程式 /daily/*。
// 試算表分頁保留，但不再讀寫（totals_report_log、audit_results、cash_audit_results 照舊在試算表）。退回＝把 v85 重新部署成新版本。
// Mac 或資料庫連不上 → 送出顯示失敗、什麼都不存、不送通知；讀取顯示明確錯誤（DAILY_DB_*）。網址／token 和 v83 相同（xlbMacConfig_）。
// 列號：row_no＝試算表列號（第N列）；新列接續編號。讀取時把 Postgres 的列排成「和試算表一樣」的表（第 1 列表頭、第 N 列＝row_no N），既有解析程式照用。
var DAILY_PG_KINDS = { opening: 'opening_checks', closing: 'nightly_closing', tips: 'server_tips' };
var DAILY_PG_CACHE_ = {};
/** nightly_closing 在 Postgres 的欄（試算表欄序＋v69 三欄），和 Mac 接收程式 DAILY_COLS['closing'] 相同。 */
var DAILY_PG_CLOSING_HEADERS = ["submission_id","送出時間","店名","日期","檢查人","登入帳號","角色","Net Sales","Total Tax","Order Discount","Cash Net Income","實點現金","Credit Sales","現金溢短","異常備註","Cash Tips","Credit Tips","Tips","支援員工10%","信用卡手續費4%","小費淨額","服務生人數","每人金額","服務生姓名","# of Voided Orders","Voided Order Amount","POS照片","對應開店檢查","POS辨識狀態","服務生分潤明細","上傳人簽名","測試標記","# of Voided Items","Voided Item Amount","POS&Other","Online Order","Cash Tips 2"];

/** 呼叫 Mac /daily/*。回 {ok:true, body} 或 {ok:false, code}。永遠不丟例外；記錄不含 token、不含資料內容。 */
function dailyMacCall_(path, body) {
  var cfg = xlbMacConfig_();
  if (!cfg) return { ok: false, code: 'DAILY_DB_NOT_CONFIGURED' };
  try {
    var headers = {};
    if (cfg.token) headers['X-Receiver-Token'] = cfg.token;
    var resp = UrlFetchApp.fetch(cfg.base + path, { method: 'post', contentType: 'application/json', headers: headers,
      payload: JSON.stringify(body || {}), muteHttpExceptions: true, followRedirects: true });
    var http = resp.getResponseCode();
    var out = null;
    try { out = JSON.parse(resp.getContentText()); } catch (eJ) { out = null; }
    if (http === 200 && out && out.ok === true) return { ok: true, body: out };
    var se = out && out.error ? String(out.error).slice(0, 40) : '';
    Logger.log('daily mac %s http=%s error=%s', path, http, se);
    return { ok: false, code: http === 400 ? 'DAILY_BAD_REQUEST' : 'DAILY_DB_UNAVAILABLE', http: http, serverError: se };
  } catch (err) {
    Logger.log('daily mac %s exception: %s', path, meetingMacRedact_(errMsg_(err)).slice(0, 120));
    return { ok: false, code: 'DAILY_DB_UNAVAILABLE' };
  }
}

function dailyFail_(r, kind) {
  var code = kind === 'read' ? 'DAILY_DB_READ_UNAVAILABLE' : 'DAILY_DB_UNAVAILABLE';
  if (r && r.code === 'DAILY_DB_NOT_CONFIGURED') code = 'DAILY_DB_NOT_CONFIGURED';
  else if (r && r.code === 'DAILY_BAD_REQUEST' && kind !== 'read') code = 'DAILY_BAD_REQUEST';
  return fail_(code);
}

/** 試算表格子的值 → Postgres text（和試算表顯示一致：Date 用 TZ 格式、布林 TRUE/FALSE、null → 空字串）。 */
function dailyCellText_(v) {
  if (v == null) return '';
  if (v instanceof Date) return isNaN(v.getTime()) ? '' : Utilities.formatDate(v, TZ, 'yyyy-MM-dd HH:mm:ss');
  if (v === true) return 'TRUE';
  if (v === false) return 'FALSE';
  return String(v);
}

/**
 * Postgres 表（kind）→ 唯讀的「試算表」物件：getLastRow／getLastColumn／getRange(r,c,nr,nc).getValues()/getDisplayValues()/getValue()/getDisplayValue()。
 * 第 1 列＝表頭（opening 依 DB_HEADERS 順序，其餘依試算表欄序），第 N 列＝row_no N（中間空號＝空列）。同一次執行內快取。
 * 連不上 → 丟 Error('DAILY_DB_READ_UNAVAILABLE')（或 DAILY_DB_NOT_CONFIGURED）。
 */
function dailyPgSheet_(kind) {
  if (!DAILY_PG_KINDS[kind]) throw new Error('DAILY_BAD_KIND');
  if (DAILY_PG_CACHE_[kind]) return DAILY_PG_CACHE_[kind];
  var r = dailyMacCall_('/daily/list', { kind: kind, format: 'arrays', limit: 20000, order: 'asc' });
  if (!r.ok) throw new Error(r.code === 'DAILY_DB_NOT_CONFIGURED' ? 'DAILY_DB_NOT_CONFIGURED' : 'DAILY_DB_READ_UNAVAILABLE');
  var b = r.body || {};
  var pgHeaders = (b.headers || []).map(function (h) { return String(h); });
  if (!pgHeaders.length || b.truncated === true) throw new Error('DAILY_DB_READ_UNAVAILABLE');
  var headers = pgHeaders.slice();
  if (kind === 'opening') {   // DB_HEADERS 的欄位置不變（第 1–88 欄），試算表才有的欄（測試標記）放後面
    headers = DB_HEADERS.filter(function (h) { return pgHeaders.indexOf(h) >= 0; });
    pgHeaders.forEach(function (h) { if (headers.indexOf(h) < 0) headers.push(h); });
  }
  var pos = headers.map(function (h) { return pgHeaders.indexOf(h); });
  var data = [headers.slice()];
  var meta = {};
  var lastRow = 1;
  (b.rows || []).forEach(function (a) {
    var n = parseInt(a[0], 10);
    if (!(n >= 2)) return;
    var row = [];
    for (var c = 0; c < pos.length; c++) { var x = a[2 + pos[c]]; row.push(x == null ? '' : String(x)); }
    data[n - 1] = row;
    meta[n] = { appVersion: String(a[1] || ''), submissionId: row[headers.indexOf('submission_id')] || '' };
    if (n > lastRow) lastRow = n;
  });
  var width = headers.length;
  function cell_(r, c) { var row = data[r - 1]; var v = row ? row[c - 1] : ''; return v == null ? '' : v; }
  function grid_(r, c, nr, nc) {
    var out = [];
    for (var i = 0; i < nr; i++) { var line = []; for (var j = 0; j < nc; j++) line.push(cell_(r + i, c + j)); out.push(line); }
    return out;
  }
  var sheet = {
    dailyKind: kind,
    dailyMeta: meta,
    getName: function () { return 'postgres:' + DAILY_PG_KINDS[kind]; },
    getLastRow: function () { return lastRow; },
    getLastColumn: function () { return width; },
    getMaxColumns: function () { return width; },
    getRange: function (r, c, nr, nc) {
      r = parseInt(r, 10); c = parseInt(c, 10); nr = nr == null ? 1 : parseInt(nr, 10); nc = nc == null ? 1 : parseInt(nc, 10);
      if (!(r >= 1) || !(c >= 1) || !(nr >= 0) || !(nc >= 0)) throw new Error('DAILY_BAD_RANGE');
      return {
        getValues: function () { return grid_(r, c, nr, nc); },
        getDisplayValues: function () { return grid_(r, c, nr, nc); },
        getValue: function () { return cell_(r, c); },
        getDisplayValue: function () { return cell_(r, c); },
        setValue: function () { throw new Error('DAILY_PG_READ_ONLY'); },
        setValues: function () { throw new Error('DAILY_PG_READ_ONLY'); }
      };
    },
    appendRow: function () { throw new Error('DAILY_PG_READ_ONLY'); }
  };
  DAILY_PG_CACHE_[kind] = sheet;
  return sheet;
}

function dailyPgInvalidate_(kind) {
  if (kind) delete DAILY_PG_CACHE_[kind]; else DAILY_PG_CACHE_ = {};
}

/** 這一列的 submission_id／app_version（給 audit_request 用）。讀不到回空字串，不丟例外。 */
function dailyPgRowMeta_(kind, rowNo) {
  try {
    var m = dailyPgSheet_(kind).dailyMeta[parseInt(rowNo, 10)];
    return m || { appVersion: '', submissionId: '' };
  } catch (e) {
    return { appVersion: '', submissionId: '' };
  }
}

/** 表頭陣列＋同順序的值 → {表頭: text}。 */
function dailyRowObject_(headers, row) {
  var o = {};
  for (var i = 0; i < headers.length && i < row.length; i++) {
    var h = String(headers[i] == null ? '' : headers[i]).trim();
    if (!h) continue;
    o[h] = dailyCellText_(row[i]);
  }
  return o;
}

/** 寫入一筆（opening 或 closing＋分潤列，同一個交易）。回 {ok:true, rowNo, tipsRows, duplicate} 或 {ok:false, r}。 */
function dailyPgSubmit_(kind, rowObj, tipsObjs) {
  var body = { kind: kind, app_version: APP_VERSION, row: rowObj };
  if (kind === 'closing') body.tips = tipsObjs || [];
  var r = dailyMacCall_('/daily/submit', body);
  dailyPgInvalidate_(kind);
  if (kind === 'closing') dailyPgInvalidate_('tips');
  if (!r.ok) return { ok: false, r: r };
  var n = parseInt(r.body.row_no, 10);
  if (!(n >= 2)) return { ok: false, r: { code: 'DAILY_DB_UNAVAILABLE' } };
  return { ok: true, rowNo: n, tipsRows: parseInt(r.body.tips_rows, 10) || 0, duplicate: r.body.duplicate === true, body: r.body };
}
// ===== end v86 helpers =====

// ===== v89（Todd 12/9 11:28 PM CT 在 Audit Bot 核准＋11:3x PM 在 Daily Check 同意）：稽核結果改從 Mac Postgres 讀，主管判定／審核欄寫回 Mac =====
// Audit Bot 從 12/9 11:28 PM 起只把開店稽核寫進 opening_audit_results、結帳現金稽核寫進 closing_cash_audit_results；試算表 audit_results／
// cash_audit_results 不再新增列，舊列留著唯讀（這裡絕不寫入試算表）。
// 讀取：readAuditTabValues_('audit_results'|'cash_audit_results') 回傳「合併表」＝第 1 列表頭＋試算表舊列（位置不變，週報「明細列號」照用）＋
//       Mac 列接在後面（audit_id 由小到大）。同一個來源列號（第N列）Mac 也有時，試算表那幾列換成空白列（以 Mac 為準）。
//       TEST-auditbot-* 測試列不顯示。Mac 連不上 → 丟 DAILY_DB_READ_UNAVAILABLE（不悄悄只顯示舊資料）。
// 寫入：主管判定（主管判定／判定主管／判定時間）與審核鎖（審核狀態／審核人／審核開始時間）只寫 Mac：POST /audit/verdict_write
//       （只更新既有 (submission_id, item) 列的這 6 欄，不新增列）。目標列＝整體（沒有就用「主管判定」列），和 v88 相同的挑法。
//       找不到 Mac 列 → 不新增（AUDIT_NOT_READY）；只在試算表舊列 → 唯讀（AUDIT_ROW_READ_ONLY）。
var AUDIT_MERGED_CACHE_ = {};
var AUDIT_TEST_SID_PREFIX = 'TEST-auditbot-';
var AUDIT_PG_SKIP_HEADERS = { audit_id: 1, created_at: 1, source: 1 };
// v104（Todd 12/10 晚上，經 Audit Bot）：每張稽核結果表多 4 個可為空的文字欄 audit_result_en／audit_result_es／reason_en／reason_es。
// 一律依「欄位名稱」讀（Mac 表頭標題不可靠）：內部表頭就叫欄位名稱，只給翻譯用，不當一般欄位顯示；舊伺服器沒有這 4 欄 → 值是空字串 → 畫面退回中文。
var AUDIT_I18N_COLS_ = { audit_result_en: 1, audit_result_es: 1, reason_en: 1, reason_es: 1 };
/** v104：Audit Bot 的觸發器在中文理由已寫、翻譯還沒好時，會先放 "Translation pending"／"Traducción pendiente"。這兩句當作「空」（畫面退回中文，不顯示佔位字）。 */
function auditI18nText_(v) {
  var t = String(v == null ? '' : v).trim();
  return /^(translation pending|traducci[oó]n pendiente)\s*\.?$/i.test(t) ? '' : t;
}
function auditI18nCol_(col) { return Object.prototype.hasOwnProperty.call(AUDIT_I18N_COLS_, String(col || '')); }

function auditPgKind_(tabName) {
  var t = String(tabName || '').trim();
  if (t === 'audit_results') return 'opening';
  if (t === 'cash_audit_results') return 'cash';
  return '';
}

/** /audit/opening_list 或 /audit/cash_list（唯讀，全部列，依 audit_id）。連不上 → 丟 Error。 */
function auditPgList_(kind) {
  var r = dailyMacCall_('/audit/' + kind + '_list', { limit: 20000, order: 'asc' });
  if (!r.ok) throw new Error(r.code === 'DAILY_DB_NOT_CONFIGURED' ? 'DAILY_DB_NOT_CONFIGURED' : 'DAILY_DB_READ_UNAVAILABLE');
  var b = r.body || {};
  if (b.truncated === true || !b.columns || !b.headers) throw new Error('DAILY_DB_READ_UNAVAILABLE');
  return { columns: b.columns, headers: b.headers, rows: b.rows || [] };
}

/** 「第N列｜…」→ N；沒有列號回 0。 */
function auditSourceRowNo_(v) {
  var m = String(v == null ? '' : v).match(/第\s*(\d+)\s*列/);
  return m ? parseInt(m[1], 10) : 0;
}

function auditPgCell_(v) {
  if (v == null) return '';
  if (typeof v === 'number' || typeof v === 'string') return v;
  if (v === true) return 'TRUE';
  if (v === false) return 'FALSE';
  return String(v);
}

/** 合併表（見上方說明）。pack.origin[i]＝'header'|'sheet'|'mac'；pack.macKeys[i]＝{submissionId, item}；pack.sheetLastRow＝試算表最後一列。 */
function readAuditMergedValues_(tabName, kind) {
  if (AUDIT_MERGED_CACHE_[kind]) return AUDIT_MERGED_CACHE_[kind];
  var mac = auditPgList_(kind);
  var sheet = null;
  sheet = readAuditTabValuesLegacy_(tabName);   // v90：舊列也在 Mac；連不上 → 丟 DAILY_DB_READ_UNAVAILABLE（不悄悄少一半）
  var headers = (sheet && sheet.values && sheet.values.length) ? sheet.values[0].slice() : ((sheet && sheet.headers) ? sheet.headers.slice() : []);
  var macPos = [];
  for (var h = 0; h < mac.columns.length; h++) {
    var col = String(mac.columns[h] || '');
    var title = String(mac.headers[h] == null ? '' : mac.headers[h]).trim();
    if (auditI18nCol_(col)) title = col;   // v104：翻譯欄依欄位名稱併入（表頭標題不管是什麼）
    if (AUDIT_PG_SKIP_HEADERS[col] || !title) { macPos.push(-1); continue; }
    var at = auditHeaderIndex_(headers, title);
    if (at < 0) { headers.push(title); at = headers.length - 1; }
    macPos.push(at);
  }
  var width = headers.length;
  var keyCol = kind === 'cash' ? 'compared_item' : 'item';
  var macRows = [], macKeys = [], macRowNos = {};
  for (var i = 0; i < mac.rows.length; i++) {
    var o = mac.rows[i] || {};
    var sid = String(o.submission_id == null ? '' : o.submission_id);
    if (sid.indexOf(AUDIT_TEST_SID_PREFIX) === 0) continue;   // Audit Bot 測試列不顯示
    var line = [];
    for (var w = 0; w < width; w++) line.push('');
    for (var c = 0; c < mac.columns.length; c++) {
      if (macPos[c] < 0) continue;
      line[macPos[c]] = auditPgCell_(o[mac.columns[c]]);
    }
    var rn = parseInt(o.source_row_no, 10);
    if (!(rn >= 2)) rn = auditSourceRowNo_(o.source_row_or_submitted_at);
    if (rn >= 2) macRowNos[rn] = true;
    macRows.push(line);
    macKeys.push({ submissionId: sid, item: String(o[keyCol] == null ? '' : o[keyCol]) });
  }
  var values = [headers.slice()], displays = [headers.slice()], origin = ['header'], keys = [null];
  var srcIdx = auditHeaderIndex_(headers, '原始列號或送出時間');
  var superseded = 0;
  var sv = (sheet && sheet.values) ? sheet.values : [];
  var sd = (sheet && sheet.displays) ? sheet.displays : [];
  for (var r = 1; r < sv.length; r++) {
    var row = sv[r].slice(), disp = (sd[r] || sv[r]).slice();
    while (row.length < width) row.push('');
    while (disp.length < width) disp.push('');
    var n = srcIdx >= 0 ? auditSourceRowNo_(disp[srcIdx] != null && disp[srcIdx] !== '' ? disp[srcIdx] : row[srcIdx]) : 0;
    if (n >= 2 && macRowNos[n]) {   // 以 Mac 為準：保留列位置，內容清空
      superseded++;
      row = []; disp = [];
      for (var b = 0; b < width; b++) { row.push(''); disp.push(''); }
    }
    values.push(row); displays.push(disp); origin.push('sheet'); keys.push(null);
  }
  var sheetLastRow = values.length;
  for (var m = 0; m < macRows.length; m++) {
    values.push(macRows[m]);
    displays.push(macRows[m].map(function (x) { return x === '' ? '' : String(x); }));
    origin.push('mac'); keys.push(macKeys[m]);
  }
  var pack = { headers: headers, values: values, displays: displays, origin: origin, macKeys: keys, sheetLastRow: sheetLastRow,
               macCount: macRows.length, sheetSuperseded: superseded, storage: 'postgres' };   // v90：origin 'sheet' ＝ 匯入 Mac 的 12/9 以前舊列（唯讀）
  AUDIT_MERGED_CACHE_[kind] = pack;
  return pack;
}

function auditMergedInvalidate_() { AUDIT_MERGED_CACHE_ = {}; }

/** 合併表第 sheetRow 列（1-based）若來自 Mac，回 {submissionId, item}；否則 null。 */
function auditMacKeyForRow_(pack, sheetRow) {
  if (!pack || !pack.origin) return null;
  var i = parseInt(sheetRow, 10) - 1;
  if (!(i >= 1) || pack.origin[i] !== 'mac') return null;
  var k = pack.macKeys[i];
  return (k && k.submissionId && k.item) ? k : null;
}

/** 只改主管判定／審核 6 欄（Mac /audit/verdict_write）。回 {ok, updated, row} 或 {ok:false, code}。 */
function auditVerdictWrite_(key, set, expect) {
  var body = { kind: 'opening', submission_id: key.submissionId, item: key.item, set: set };
  if (expect) body.expect = expect;
  var r = dailyMacCall_('/audit/verdict_write', body);
  auditMergedInvalidate_();
  if (!r.ok) return { ok: false, code: r.http === 404 ? 'AUDIT_NOT_READY' : (r.code === 'DAILY_BAD_REQUEST' ? 'DAILY_BAD_REQUEST' : 'AUDIT_DB_UNAVAILABLE') };
  return { ok: true, updated: parseInt(r.body.updated, 10) || 0, row: r.body.row || {} };
}
// ===== end v89 helpers =====

// ===== v90（Todd 12/10 12:37 AM CT 電話交辦）：「五味鼎 Daily Check 資料庫」試算表退休 =====
// 服務生名單（server_roster／server_roster_daily）、Totals Report 紀錄（totals_report_log）、週報、12/9 以前的舊稽核列（audit_results／cash_audit_results）都改讀 Mac。
// 沿用 12/9 搬遷時在 Mac 建好的同名表（sheet_row＝原列號，欄位＝原表頭），上線前再從試算表補齊一次；這裡只用 /dctab/list 讀、/dctab/write 寫（append／update）。
// Totals Report 紀錄走 /totals/log_list、/totals/log_write（Email Bot 也用）；週報走 Audit Bot 的 /audit/weekly_list（唯讀）。
// 本檔不再開資料庫試算表（不讀、不寫、不退回）。Mac 連不上 → 讀：MAC_DB_READ_UNAVAILABLE；寫：MAC_DB_UNAVAILABLE（什麼都沒存）。
var MAC_TAB_CACHE_ = {};
var MAC_TAB_WRITE_SOURCE = 'daily_check_v90';

/** /dctab/list → 唯讀「試算表」物件（getLastRow／getLastColumn／getRange().getValues()/getDisplayValues()），與 dailyPgSheet_ 相同做法。同一次執行內快取。 */
function macTabSheet_(tab) {
  if (MAC_TAB_CACHE_[tab]) return MAC_TAB_CACHE_[tab];
  var r = dailyMacCall_('/dctab/list', { tab: tab, limit: 20000 });
  if (!r.ok) throw new Error(r.code === 'DAILY_DB_NOT_CONFIGURED' ? 'MAC_DB_READ_UNAVAILABLE (not configured)' : 'MAC_DB_READ_UNAVAILABLE');
  var b = r.body || {};
  if (!b.headers || b.truncated === true) throw new Error('MAC_DB_READ_UNAVAILABLE');
  MAC_TAB_CACHE_[tab] = macSheetFrom_(tab, b.headers, b.rows || []);
  return MAC_TAB_CACHE_[tab];
}

/** 週報：Audit Bot 的 /audit/weekly_list（weekly_audit_reports，唯讀，exclude_test）→ 同樣的唯讀「試算表」物件（原 A–T 20 欄，依週次、id 排序）。 */
function macWeeklySheet_() {
  var tab = WEEKLY_REPORT_TAB_NAME;
  if (MAC_TAB_CACHE_[tab]) return MAC_TAB_CACHE_[tab];
  var r = dailyMacCall_('/audit/weekly_list', { exclude_test: true, order: 'asc', limit: 5000 });
  if (!r.ok) throw new Error('MAC_DB_READ_UNAVAILABLE');
  var b = r.body || {};
  if (!b.headers || !b.columns || b.truncated === true) throw new Error('MAC_DB_READ_UNAVAILABLE');
  var cols = b.columns.slice(0, b.headers.length);
  var rows = (b.rows || []).map(function (o, i) {
    var cells = [], disp = [];
    cols.forEach(function (c) {
      var v = o[c];
      if (v == null) v = '';
      disp.push(String(v));
      cells.push(typeof v === 'string' && /^-?(0|[1-9][0-9]{0,14})(\.[0-9]+)?$/.test(v) ? Number(v) : v);   // 和試算表 getValues 一樣：數字字串 → 數字
    });
    return [i + 2, cells, disp];
  });
  MAC_TAB_CACHE_[tab] = macSheetFrom_(tab, b.headers, rows);
  return MAC_TAB_CACHE_[tab];
}

function macSheetFrom_(tab, headersIn, rowsIn) {
  var headers = headersIn.map(function (h) { return h == null ? '' : h; });
  var b = { rows: rowsIn };
  var vals = [headers.slice()], disp = [headers.map(function (h) { return String(h); })];
  var lastRow = 1, width = headers.length;
  (b.rows || []).forEach(function (a) {
    var n = parseInt(a[0], 10);
    if (!(n >= 2)) return;
    vals[n - 1] = a[1] || [];
    disp[n - 1] = a[2] || a[1] || [];
    if (n > lastRow) lastRow = n;
  });
  function cell_(g, rr, cc, asText) { var row = g[rr - 1]; var v = row ? row[cc - 1] : ''; if (v == null) v = ''; return asText ? String(v) : v; }
  function grid_(g, rr, cc, nr, nc, asText) {
    var out = [];
    for (var i = 0; i < nr; i++) { var line = []; for (var j = 0; j < nc; j++) line.push(cell_(g, rr + i, cc + j, asText)); out.push(line); }
    return out;
  }
  var sheet = {
    macTab: tab,
    getName: function () { return 'postgres:' + tab; },
    getLastRow: function () { return lastRow; },
    getLastColumn: function () { return width; },
    getMaxColumns: function () { return width; },
    getRange: function (rr, cc, nr, nc) {
      rr = parseInt(rr, 10); cc = parseInt(cc, 10); nr = nr == null ? 1 : parseInt(nr, 10); nc = nc == null ? 1 : parseInt(nc, 10);
      if (!(rr >= 1) || !(cc >= 1) || !(nr >= 0) || !(nc >= 0)) throw new Error('MAC_TAB_BAD_RANGE');
      return {
        getValues: function () { return grid_(vals, rr, cc, nr, nc, false); },
        getDisplayValues: function () { return grid_(disp, rr, cc, nr, nc, true); },
        getValue: function () { return cell_(vals, rr, cc, false); },
        getDisplayValue: function () { return cell_(disp, rr, cc, true); },
        setValue: function () { throw new Error('MAC_TAB_READ_ONLY'); },
        setValues: function () { throw new Error('MAC_TAB_READ_ONLY'); },
        setNumberFormat: function () { throw new Error('MAC_TAB_READ_ONLY'); }
      };
    },
    appendRow: function () { throw new Error('MAC_TAB_READ_ONLY'); }
  };
  return sheet;
}

/** /dctab/write：mode 'append'（rows:[{values:{表頭:值}}]）或 'update'（rows:[{row_no, values}]，只改給的欄）。失敗 → 丟 MAC_DB_UNAVAILABLE。 */
function macTabWrite_(tab, mode, rows) {
  var r = dailyMacCall_('/dctab/write', { tab: tab, mode: mode, source: MAC_TAB_WRITE_SOURCE, rows: rows });
  delete MAC_TAB_CACHE_[tab];
  if (!r.ok) throw new Error('MAC_DB_UNAVAILABLE' + (r.serverError ? ' ' + r.serverError : ''));
  return r.body || {};
}
// ===== end v90 helpers =====


function missingXlbNightPhotos_(payload) {
  return missingRequiredPhotos_(payload);
}

/**
 * 把工作表格線擴到至少 need 欄。寫入 getRange 之前一定要先呼叫。
 * 現有 xlb_night_checks 只有 28 欄（A–AB）時，要在 AC 寫「小籠包區照片2」必須先 insertColumnsAfter。
 * 可在本機用假 sheet 物件驗證（見 _preview/test-v40-xlb-audit.js）。
 */
function ensureSheetColumnCount_(sh, need) {
  need = parseInt(need, 10);
  if (!sh || !isFinite(need) || need < 1) return 0;
  var max = 0;
  if (typeof sh.getMaxColumns === 'function') {
    try { max = parseInt(sh.getMaxColumns(), 10) || 0; } catch (e0) { max = 0; }
  }
  if (max < need) {
    var after = max >= 1 ? max : 1;
    var add = need - max;
    if (typeof sh.insertColumnsAfter === 'function') {
      sh.insertColumnsAfter(after, add);
    }
  }
  return need;
}

/** 既有分頁表頭須與 XLB_NIGHT_HEADERS 前段一致；較短才在右側補欄，不刪不改順序。右側多出來的欄（例如 AD「測試標記」）保留不動。 */
function ensureXlbNightHeaders_(sh) {
  var need = XLB_NIGHT_HEADERS.length;
  // v40：先擴欄（28→29）再 getRange。若先讀 A1:AC 而格線仍停在 AB，Apps Script 會丟出。
  ensureSheetColumnCount_(sh, need);
  var last = Math.max(sh.getLastColumn(), 1);
  var existing = sh.getRange(1, 1, 1, Math.max(last, need)).getValues()[0];
  var len = existing.length;
  while (len > 0 && String(existing[len - 1] || '') === '') len--;
  for (var i = 0; i < len && i < need; i++) {
    if (String(existing[i] || '') !== XLB_NIGHT_HEADERS[i]) {
      throw new Error(XLB_NIGHT_TAB_NAME + ' schema mismatch at column ' + (i + 1) + ' (found "' + existing[i] + '", expected "' + XLB_NIGHT_HEADERS[i] + '")');
    }
  }
  if (len < need) {
    ensureSheetColumnCount_(sh, need);
    sh.getRange(1, len + 1, 1, need - len).setValues([XLB_NIGHT_HEADERS.slice(len, need)]);
  }
}

function buildXlbNightRow_(session, store, payload, signatureUrl, note) {
  var roleRaw = sessionRoleV54_(session);
  var lat = payload.lat, lng = payload.lng;
  return [
    Utilities.getUuid(),
    Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'),
    XLB_NIGHT_CHECK_NAME,
    textOrPending_(store.shortName || store.name),
    textOrPending_(store.address),
    textOrPending_(payload.date),
    checkTimeOrPending_(payload),
    textOrPending_(session.display_name),
    textOrPending_(session.account_id),
    roleLabel_(roleRaw),
    roleRaw || PENDING,
    photoOrPending_(photosOf_(payload, 'main_area'), 0),
    photoOrPending_(photosOf_(payload, 'main_area'), 1),
    photoOrPending_(photosOf_(payload, 'xlb_area'), 0),
    photoOrPending_(photosOf_(payload, 'sink_2comp'), 0),
    photoOrPending_(photosOf_(payload, 'pass_window'), 0),
    photoOrPending_(photosOf_(payload, 'pass_window'), 1),
    note.text,
    note.original,
    note.lang,
    textOrPending_(signatureUrl),
    gpsOrPending_(lat),
    gpsOrPending_(lng),
    gpsOrPending_(payload.distanceM),
    locateMethod_(payload),
    storeSourceOrPending_(payload),
    '',
    note.en || '',
    photoOrPending_(photosOf_(payload, 'xlb_area'), 1)
  ];
}

/** 主管通知：標題為夜間頁名稱，再列 一、煮麵區…四、出菜口 的照片數與雙語備註。 */
function buildXlbNightMessage_(payload, noteText) {
  var lines = ['【' + XLB_NIGHT_CHECK_NAME + '｜' + XLB_NIGHT_CHECK_NAME_EN + '】'];
  for (var r = 0; r < REQUIRED_PHOTO_ITEMS.length; r++) {
    var req = REQUIRED_PHOTO_ITEMS[r];
    var area = null;
    for (var a = 0; a < XLB_NIGHT_PHOTO_AREAS.length; a++) {
      if (XLB_NIGHT_PHOTO_AREAS[a].id === req.id) { area = XLB_NIGHT_PHOTO_AREAS[a]; break; }
    }
    var title = area ? xlbAreaSectionLabel_(area, 'zh') : req.label;
    lines.push(title + '：照片 ' + validRequiredPhotoCount_(photosOf_(payload, req.id)) + '/' + req.need);
  }
  lines.push('備註：' + (String(noteText || '').trim() ? String(noteText).trim() : '無'));
  return lines.join('\n');
}

function xlbNightPdfFileName_(dateStr, store) {
  var datePart = sanitizeDate_(dateStr) || Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  var storePart = String(store.shortName || store.name || 'store').replace(/[\\/:*?"<>|]+/g, '').trim() || 'store';
  return datePart + '_' + storePart + '_小籠包廚房夜間衛生檢查.pdf';
}

function buildXlbNightPdfHtml_(session, store, payload, signatureUrl, submissionId, noteText) {
  payload = payload || {};
  var photos = payload.photos || {};
  var dateStr = htmlEsc_(payload.date || '');
  var timeShow = checkTimeOrPending_(payload);
  if (timeShow !== PENDING) dateStr += (dateStr ? ' ' : '') + htmlEsc_(timeShow);
  var storeSource = String(payload.storeSource || '').trim();
  var storeName = htmlEsc_(store.shortName || store.name || '') + (storeSource ? '（' + htmlEsc_(storeSource) + '）' : '');
  var rows = [];
  function links(key) {
    var arr = photos[key] || [], out = [];
    for (var i = 0; i < arr.length; i++) {
      var u = arr[i];
      if (u && typeof u === 'object') u = u.url || '';
      u = String(u || '').trim();
      if (u) out.push('<a href="' + htmlEsc_(u) + '">照片 ' + (out.length + 1) + '</a>');
    }
    return out;
  }
  function row(num, label, key, need) {
    var have = validRequiredPhotoCount_(photosOf_(payload, key));
    var bad = have < need;
    rows.push('<tr class="' + (bad ? 'bad' : '') + '"><td class="num">' + htmlEsc_(num) + '</td><td>' + htmlEsc_(label) + '</td>' +
      '<td class="res">' + have + '/' + need + '<div class="photos">' + links(key).join('　') + '</div></td></tr>');
  }
  row('一', '煮麵區', 'main_area', 2);
  row('二', '小籠包區', 'xlb_area', 2);
  row('三', '水槽', 'sink_2comp', 1);   // v94：PDF 顯示名
  row('四', '出菜口', 'pass_window', 2);
  var note = String(noteText || '').trim();
  return '<!DOCTYPE html><html><head><meta charset="UTF-8"><style>' +
    'body{font-family:"Noto Sans TC","Microsoft JhengHei",sans-serif;color:#153e67;font-size:11pt;margin:24px;}' +
    'h1{font-size:16pt;color:#1f4e79;margin:0 0 4px;}.meta{margin:0 0 12px;line-height:1.5;}' +
    'table{width:100%;border-collapse:collapse;}td,th{border:1px solid #d5e0ea;padding:6px 8px;vertical-align:top;}' +
    'th{background:#1f4e79;color:#fff;text-align:left;}td.num{width:36px;text-align:center;font-weight:700;}td.res{width:170px;text-align:right;font-weight:700;}' +
    'tr.bad td{background:#fff5f5;color:#b71c1c;}.photos{font-size:9pt;font-weight:400;}.note{margin-top:12px;white-space:pre-wrap;}' +
    '</style></head><body><h1>五味鼎　' + XLB_NIGHT_CHECK_NAME + '</h1>' +
    '<div class="meta">店別：' + storeName + '<br>檢查日期：' + dateStr + '<br>送出時間：' + htmlEsc_(payload.submittedAt || '') +
    '<br>檢查人：' + htmlEsc_(session.display_name || session.account_id || '') + '<br>編號：' + htmlEsc_(submissionId || '') + '</div>' +
    '<table><tr><th>#</th><th>項目</th><th>照片</th></tr>' + rows.join('') + '</table>' +
    '<div class="note"><b>備註：</b>' + (note ? htmlEsc_(note) : '無') + '</div>' +
    (signatureUrl ? '<div class="note">簽名：<a href="' + htmlEsc_(signatureUrl) + '">' + htmlEsc_(signatureUrl) + '</a></div>' : '') +
    '</body></html>';
}

function saveXlbNightPdf_(session, store, payload, signatureUrl, submissionId, noteText) {
  var folder = storeReportsFolder_(store);
  var html = buildXlbNightPdfHtml_(session, store, payload, signatureUrl, submissionId, noteText);
  var pdf = Utilities.newBlob(html, 'text/html', 'report.html').getAs(MimeType.PDF).setName(xlbNightPdfFileName_(payload.date, store));
  var file = folder.createFile(pdf);
  return { fileId: String(file.getId()), name: String(file.getName()), url: 'https://drive.google.com/file/d/' + file.getId() + '/view' };
}

/**
 * 送出小籠包廚房夜間衛生檢查：7 張必拍照片（伺服器強制：煮麵區 2、小籠包區 2、二槽水槽 1、出菜口 2）、店別、日期、時間、簽名；選填備註（一律雙語）。
 * 寫入 xlb_night_checks；照片已在拍照時上傳到同一個 photos/<店名>。
 * v34f-local：夜間檢查不產生 PDF、不寫入 PDF 連結（PDF 欄留空，表頭與欄位順序不變）、主管通知不含 PDF。
 * 送主管通知（同一 Daily Check webhook，check_type=xlb_night）。
 * v40：同時送 Audit Bot audit_request，JSON 帶 check_type=xlb_night、check_name、sheet=xlb_night_checks（早上檢查的 audit_request 本體不加這些欄，以免改到既有契約）。
 */
function submitXlbNightCheck_(token, payload) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return fail_('BUSY');
  var hook = null;
  try {
    var session = loadSession_(token);
    if (!session) return fail_('NO_SESSION');
    var denied = denyUnlessHomeItem_(session, XLB_NIGHT_CHECK_TYPE);
    if (denied) return denied;
    payload = applyServerCheckClock_(payload || {});
    // v56（Todd 12/5）：夜間檢查的店別由使用者自選（Plano 1505／Lewisville 2505），伺服器不比對帳號所屬店（目前沒有帳號綁店）；此函式本來就沒有這個限制，v56 未改伺服器邏輯。
    var store = findStore_(payload.storeId || payload.store);
    if (!store) return fail_('STORE_REQUIRED');
    var dateStr = String(payload.date || '').trim();
    if (!dateStr) return fail_('DATE_REQUIRED');
    var timeStr = checkTimeOrPending_(payload);
    if (timeStr === PENDING) return fail_('TIME_REQUIRED');
    var sig = String(session.signature_url || '').trim();
    if (!sig) return fail_('SIGNATURE_REQUIRED');
    var shortPhotos = missingXlbNightPhotos_(payload);
    if (shortPhotos.length) {
      var shortRes = fail_('PHOTOS_SHORT', photosShortMessage_(shortPhotos));
      shortRes.short = shortPhotos;
      return shortRes;
    }
    var note = bilingualNote_(payload.note);
    var row = buildXlbNightRow_(session, store, payload, sig, note);
    // v83：只寫 Mac Postgres（xlb_night_checks）。連不上／被拒 → 回失敗，什麼都不存、不送通知、不碰試算表。
    var pgRow = {};
    for (var pc = 0; pc < XLB_NIGHT_HEADERS.length; pc++) pgRow[XLB_PG_CHECK_COLS[pc][0]] = row[pc] == null ? '' : String(row[pc]);
    var put = xlbMacCall_('/xlb/submit', { row: pgRow, app_version: APP_VERSION });
    if (!put.ok) return xlbFail_(put, 'write');
    var sheetRow = parseInt(put.body.row_no, 10) || 0;   // v83：row_no（不是試算表列號）
    var submittedAt = String(put.body.submitted_at || row[1] || '').trim();
    payload.submittedAt = submittedAt;
    // v34f-local：不呼叫 saveXlbNightPdf_，不建立 Drive 檔，PDF 欄維持空白。
    hook = {
      checkType: XLB_NIGHT_CHECK_TYPE,
      checkName: XLB_NIGHT_CHECK_NAME,
      sheetName: XLB_PG_STORAGE,
      submissionId: String(row[0] || ''),
      appVersion: APP_VERSION,
      photos: xlbHookPhotos_(pgRow),
      store: store.shortName || store.name,
      storeLabel: dailyCheckStoreLabel_(store),
      date: dateStr,
      checker: String(row[7] || '').trim(),
      checkTime: timeStr,
      submittedAt: submittedAt,
      reportKey: makeAuditReportKey_(sheetRow, submittedAt),
      sheetRow: sheetRow,
      role: sessionRoleV54_(session),
      message: buildXlbNightMessage_(payload, note.text)
    };
    try {
      delete session.signature_url;
      delete session.signature_id;
      putSessionV109_(token, session);   // v109：TTL 由 putSessionV109_ 決定（一般 6 小時；有效測試權杖 180 秒）
    } catch (e3) {}
    var result = { ok: true, checkType: XLB_NIGHT_CHECK_TYPE, submission_id: row[0], row: sheetRow, sheetRow: sheetRow, rowNo: sheetRow, storage: 'postgres', appVersion: APP_VERSION, auditDeferred: true, reportKey: hook.reportKey, duplicate: put.body.duplicate === true, note: note.text, noteTranslated: note.translated, noteTranslateFailed: note.failed };
    return result;
  } catch (err) {
    Logger.log('submitXlbNightCheck_ error: %s', errMsg_(err));
    return fail_('SERVER_ERROR', errMsg_(err));
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
    if (hook) {
      try { sendDailyCheckWebhook_(hook); } catch (hookErr) { Logger.log('xlb night webhook failed: %s', errMsg_(hookErr)); }
      // v84：audit_request 不在這裡送（會讓使用者等 Audit Bot）。前端收到成功後立刻呼叫 sendXlbAuditRequest，另有掃描補送。
    }
  }
}

// ===================== v92：內廚房衛生檢查 inner_kitchen_night（Todd 2026-12-10 電話：整頁複製「小籠包廚房夜間衛生檢查」，只換區名；備菜區多一個評分與備註） =====================
// 同一個送出入口 submitChecklist，以 checkType = 'inner_kitchen_night' 分流。資料列帶 check_type = inner_kitchen_night，寫進 Audit Bot 建好的 Mac 表 public.inner_kitchen_checks
// （POST /kitchen/submit，和 /xlb/submit 同一個接收器網址與 X-Receiver-Token），不會寫進 xlb_night_checks。照片和 XLB 一樣：拍照時先上傳到 Drive，送出只帶 Drive 連結（不帶圖檔）。
// 不送 Audit Bot audit_request、不進餐館 Audit 清單；主管通知 webhook 也沒有照 XLB 送（那個 webhook 的接收端要跟著改，等於新增伺服器工作）。
// 連不上／被拒 → 失敗訊息，什麼都不存，不改寫任何試算表。
var INNER_KITCHEN_CHECK_TYPE = 'inner_kitchen_night';
var INNER_KITCHEN_CHECK_NAME = '內廚房衛生檢查';
var INNER_KITCHEN_CHECK_NAME_EN = 'Inner Kitchen Hygiene Check';
var INNER_KITCHEN_STORAGE_READY = true;   // 緊急開關：改 false → 上傳與送出都回「尚未開通」，什麼都不存
/* ===== SWAP POINT：Mac 端點路徑與欄位名稱只在這一區（Audit Bot 的表 public.inner_kitchen_checks）。 ===== */
var INNER_KITCHEN_SUBMIT_PATH = '/kitchen/submit';
var INNER_KITCHEN_STORAGE = 'postgres:wuweidin_daily_check.inner_kitchen_checks';
var INNER_KITCHEN_NOT_READY_MSG = '內廚房衛生檢查的儲存位置尚未開通，這次沒有存任何資料 | Inner Kitchen Hygiene Check storage is not enabled yet; nothing was saved | El almacenamiento de la inspección de cocina interior aún no está habilitado; no se guardó nada';
/* ===== SWAP POINT（v92b）：第 5 區「Drama 台區」3 張照片寫進 Mac 表的欄位名稱，只在這裡改一次（Audit Bot 確認會用 drama_area_photo1/2/3，但要等 Todd 直接同意改 Mac）。 ===== */
var INNER_KITCHEN_ZONE5_PHOTO_COLS = ['drama_area_photo1', 'drama_area_photo2', 'drama_area_photo3'];
/** 區順序＝畫面順序（Todd 12/10）。id＝前端區鍵（payload.photos 的鍵）；cols＝Mac 表的照片欄（依序對應每區的第 1、2…張）。 */
var INNER_KITCHEN_SECTIONS = [
  { id: 'ik_pass_window', label: '出菜口', labelEn: 'Food pass window', labelEs: 'Ventanilla de salida de platos', need: 2, cols: ['pass_window_photo1', 'pass_window_photo2'] },
  { id: 'ik_deep_fry', label: 'Deep Fried 區', labelEn: 'Deep Fried Area', labelEs: 'Área de fritura', need: 2, cols: ['deep_fried_area_photo1', 'deep_fried_area_photo2'] },
  { id: 'ik_wok', label: 'wok 區', labelEn: 'Wok area', labelEs: 'Área de wok', need: 3, cols: ['wok_area_photo1', 'wok_area_photo2', 'wok_area_photo3'] },
  { id: 'ik_prep', label: '備菜區', labelEn: 'Prep Area', labelEs: 'Área de preparación', need: 2, cols: ['prep_area_photo1', 'prep_area_photo2'] },
  { id: 'ik_dish', label: 'Drama 台區', labelEn: 'Drama Area (Prep Refrigerator)', labelEs: 'Área Drama (refrigerador de preparación)', need: 3, cols: INNER_KITCHEN_ZONE5_PHOTO_COLS }
];
/** 送出給 /kitchen/submit 的 row 欄位（37 個，順序同 Audit Bot 的 KITCHEN_CHECK_COLS；第 5 區 3 欄由 INNER_KITCHEN_ZONE5_PHOTO_COLS 決定）。 */
var INNER_KITCHEN_PG_COLS = ['submission_id', 'submitted_at', 'check_type', 'store_name', 'in_store_location', 'check_date', 'check_time', 'inspector',
  'login_account', 'role', 'role_code', 'pass_window_photo1', 'pass_window_photo2', 'deep_fried_area_photo1', 'deep_fried_area_photo2',
  'wok_area_photo1', 'wok_area_photo2', 'wok_area_photo3', 'prep_area_photo1', 'prep_area_photo2', 'prep_area_rating', 'prep_area_note'].concat(INNER_KITCHEN_ZONE5_PHOTO_COLS, [
  'note', 'note_original', 'note_language', 'note_en', 'signature', 'gps_lat', 'gps_lng', 'distance_m', 'location_method', 'store_source', 'pdf', 'test_flag']);

function missingInnerKitchenPhotos_(payload) {
  var out = [];
  for (var i = 0; i < INNER_KITCHEN_SECTIONS.length; i++) {
    var def = INNER_KITCHEN_SECTIONS[i];
    var have = validRequiredPhotoCount_(photosOf_(payload, def.id));
    if (have < def.need) out.push({ id: def.id, label: def.label, labelEn: def.labelEn, labelEs: def.labelEs, need: def.need, have: have });
  }
  return out;
}

/* ===== v95（Todd 2026-12-10 3:42 PM CST 電話）：備菜區的評分與備註、Drama 台區備註、整份檢查最下面的總備註，全部從這一頁拿掉。=====
   Mac 表 inner_kitchen_checks 的欄位 prep_area_rating／prep_area_note／note／note_original／note_language／note_en 都保留不動（不改資料庫結構），
   新資料這幾欄寫空字串。伺服器不再要求評分，也不再讀 payload.items.ik_prep／payload.notes.ik_prep。
   雙語儲存：這一頁「還留著的」自由文字欄位，送出時由伺服器翻成英文（原文保留、英文一起存）；沿用小籠包頁既有的 bilingualNote_（LanguageApp，中文／西文→英文；英文只存英文）。
   目前這一頁沒有任何自由文字欄位（檢查人姓名不翻譯），所以 INNER_KITCHEN_FREE_TEXT_FIELDS 只留一個 payload.note 項目：v95 前端不送它（空字串），
   它的存在是為了之後這一頁再加文字欄位、或舊版快取頁面還送 note 時，仍然走同一套雙語儲存。 */
/** payload 鍵 → Mac 欄位。cols.en 有值＝英文另存一欄；沒有 en 欄的文字欄位（例如若要加每區備註）就把「原文\nEN: 英文」合併存進 cols.text（不需要新欄位）。 */
var INNER_KITCHEN_FREE_TEXT_FIELDS = [
  { key: 'note', cols: { text: 'note', original: 'note_original', lang: 'note_language', en: 'note_en' } }
];
/** 回 { cols: {Mac 欄名: 值}, recs: {payload 鍵: bilingualNote_ 結果} }。沒有文字時全部空字串。 */
function innerKitchenBilingualFields_(payload) {
  var out = { cols: {}, recs: {} };
  for (var i = 0; i < INNER_KITCHEN_FREE_TEXT_FIELDS.length; i++) {
    var f = INNER_KITCHEN_FREE_TEXT_FIELDS[i];
    var rec = bilingualNote_(payload ? payload[f.key] : '');
    out.recs[f.key] = rec;
    if (f.cols.text) out.cols[f.cols.text] = rec.text || '';
    if (f.cols.original) out.cols[f.cols.original] = rec.original || '';
    if (f.cols.lang) out.cols[f.cols.lang] = rec.lang || '';
    if (f.cols.en) out.cols[f.cols.en] = rec.en || '';
  }
  return out;
}

/** 資料列（物件，鍵＝INNER_KITCHEN_PG_COLS，全部字串）。照片欄只放通過驗證的 Drive 連結，依畫面順序；缺的欄位空字串（不填 待補）。 */
function buildInnerKitchenRow_(session, store, payload, signatureUrl, texts) {
  var roleRaw = sessionRoleV54_(session);
  var row = {
    submission_id: Utilities.getUuid(),
    submitted_at: Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'),
    check_type: INNER_KITCHEN_CHECK_TYPE,
    store_name: textOrPending_(store.shortName || store.name),
    in_store_location: textOrPending_(store.address),
    check_date: textOrPending_(payload.date),
    check_time: checkTimeOrPending_(payload),
    inspector: textOrPending_(session.display_name),
    login_account: textOrPending_(session.account_id),
    role: roleLabel_(roleRaw),
    role_code: roleRaw || PENDING,
    prep_area_rating: '',   // v95：評分拿掉；欄位保留（資料庫不動），新資料寫空字串
    prep_area_note: '',     // v95：備註拿掉；同上
    signature: textOrPending_(signatureUrl),
    gps_lat: String(gpsOrPending_(payload.lat)), gps_lng: String(gpsOrPending_(payload.lng)), distance_m: String(gpsOrPending_(payload.distanceM)),
    location_method: locateMethod_(payload), store_source: storeSourceOrPending_(payload), pdf: '', test_flag: ''
  };
  for (var i = 0; i < INNER_KITCHEN_SECTIONS.length; i++) {
    var sec = INNER_KITCHEN_SECTIONS[i];
    var urls = [];
    var arr = photosOf_(payload, sec.id) || [];
    for (var k = 0; k < arr.length; k++) {
      var v = arr[k];
      if (v && typeof v === 'object') v = v.url || '';
      v = String(v == null ? '' : v).trim();
      if (/^https:\/\/drive\.google\.com\/file\/d\/[A-Za-z0-9_-]{10,}\/view$/.test(v) && urls.indexOf(v) < 0) urls.push(v);
    }
    for (var c = 0; c < sec.cols.length; c++) row[sec.cols[c]] = urls[c] || '';
  }
  if (texts && texts.cols) { for (var tk in texts.cols) { if (Object.prototype.hasOwnProperty.call(texts.cols, tk)) row[tk] = texts.cols[tk]; } }   // v95：雙語文字欄（note／note_original／note_language／note_en）
  var ordered = {};   // 欄位順序＝Mac 表（INNER_KITCHEN_PG_COLS），全部字串，缺的空字串
  for (var p = 0; p < INNER_KITCHEN_PG_COLS.length; p++) { var key = INNER_KITCHEN_PG_COLS[p]; ordered[key] = row[key] == null ? '' : String(row[key]); }
  return ordered;
}

/**
 * 送出內廚房衛生檢查。驗證和 submitXlbNightCheck_ 相同（工作階段、權限、店別、日期、時間、簽名、必拍照片，伺服器強制），
 * 差別：必拍 12 張（出菜口 2、Deep Fried 區 2、wok 區 3、備菜區 2、Drama 台區 3）（v95：不再有備菜區評分與任何備註欄）；寫 Mac INNER_KITCHEN_SUBMIT_PATH（不是 /xlb/submit）；不送主管通知、不送 Audit Bot。
 */
function submitInnerKitchenCheck_(token, payload) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return fail_('BUSY');
  try {
    var session = loadSession_(token);
    if (!session) return fail_('NO_SESSION');
    var denied = denyUnlessHomeItem_(session, INNER_KITCHEN_CHECK_TYPE);
    if (denied) return denied;
    if (!INNER_KITCHEN_STORAGE_READY) return fail_('INNER_KITCHEN_NOT_READY', INNER_KITCHEN_NOT_READY_MSG);
    payload = applyServerCheckClock_(payload || {});
    var store = findStore_(payload.storeId || payload.store);
    if (!store) return fail_('STORE_REQUIRED');
    var dateStr = String(payload.date || '').trim();
    if (!dateStr) return fail_('DATE_REQUIRED');
    var timeStr = checkTimeOrPending_(payload);
    if (timeStr === PENDING) return fail_('TIME_REQUIRED');
    var sig = String(session.signature_url || '').trim();
    if (!sig) return fail_('SIGNATURE_REQUIRED');
    var shortPhotos = missingInnerKitchenPhotos_(payload);
    if (shortPhotos.length) {
      var shortRes = fail_('PHOTOS_SHORT', photosShortMessage_(shortPhotos));
      shortRes.short = shortPhotos;
      return shortRes;
    }
    var texts = innerKitchenBilingualFields_(payload);   // v95：沒有評分驗證；文字欄位（若有）翻成英文，原文保留
    var note = texts.recs.note;
    var row = buildInnerKitchenRow_(session, store, payload, sig, texts);
    var put = xlbMacCall_(INNER_KITCHEN_SUBMIT_PATH, { row: row, app_version: APP_VERSION });
    if (!put.ok) {   // 失敗就是失敗：顯示錯誤，什麼都不存，不退回試算表
      var pf = xlbFail_(put, 'write');
      pf.error = '內廚房衛生檢查資料庫暫時連不上或拒絕寫入，這次沒有存任何資料，請稍後再試。 | The Inner Kitchen check database is unreachable or rejected the write; nothing was saved. Please try again later. | La base de datos de la inspección de cocina interior no responde o rechazó el registro; no se guardó nada. Intente más tarde.' + (put.serverError ? ' [' + put.serverError + ']' : '');
      return pf;
    }
    try {
      delete session.signature_url;
      delete session.signature_id;
      putSessionV109_(token, session);   // v109：TTL 由 putSessionV109_ 決定（一般 6 小時；有效測試權杖 180 秒）
    } catch (e3) {}
    return { ok: true, checkType: INNER_KITCHEN_CHECK_TYPE, submission_id: row.submission_id, row: parseInt(put.body.row_no, 10) || 0, storage: 'postgres',
      appVersion: APP_VERSION, note: note.text, duplicate: put.body.duplicate, auditDeferred: true };   // v93：audit_request 由前端立刻補一個 sendInnerKitchenAuditRequest（不擋送出）
  } catch (err) {
    Logger.log('submitInnerKitchenCheck_ error: %s', errMsg_(err));
    return fail_('SERVER_ERROR', errMsg_(err));
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}
// ===================== end v92 =====================

// ===================== v93：內廚房稽核請求＋稽核結果顯示（Audit Bot 12/10 規格；Todd 12/10 電話） =====================
// 稽核請求：送出成功後，前端立刻呼叫 sendInnerKitchenAuditRequest（和 XLB v84 同一個做法，使用者不用等 Audit Bot）：讀 Mac /kitchen/list 那一筆 →
//   POST AUDIT_BOT_WEBHOOK_URL（Bearer AUDIT_BOT_WEBHOOK_KEY，和 XLB 相同）{type:'audit_request', check_type:'inner_kitchen_night', sheet:'inner_kitchen_checks',
//   submission_id, row_no, store, checker, submitted_at, app_version}。送出本身不等這個呼叫；失敗只記 Logger，前端稍後重試（最多 3 次，另存 localStorage 下次開頁面補送）。
// 稽核結果：POST {Mac}/kitchen/audit_list（標頭 X-Receiver-Token 只在這裡的伺服器端，瀏覽器看不到）。正式畫面一律 exclude_test:true。
// 絕不呼叫 /kitchen/audit_write；不寫 manager_verdict／verdict_manager／verdict_at／review_status／reviewer／review_started_at（目前沒有主管判定入口）。
var INNER_KITCHEN_LIST_PATH = '/kitchen/list';
var INNER_KITCHEN_AUDIT_LIST_PATH = '/kitchen/audit_list';
var INNER_KITCHEN_SHEET_NAME = 'inner_kitchen_checks';
var INNER_KITCHEN_SID_RE_ = /^(?:[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}|TEST-[A-Za-z0-9._-]{3,80})$/i;
var INNER_KITCHEN_AUDIT_RUNNING_WINDOW_MS = 30 * 60000;   // 剛送出 30 分鐘內還沒有稽核列 → 清單顯示「稽核中」
var INNER_KITCHEN_AUDIT_INCLUDE_TEST_ = false;            // 只給本機測試腳本改成 true（正式版永遠 false；前端無法傳入）
var INNER_KITCHEN_AUDIT_HEADERS = ['稽核時間', '店', '原始列號或送出時間', '檢查人', '項目', '主管評分', '照片連結', '稽核結果', '理由', '照片中讀到的文字',
  '狀態', '預估完成時間', '項目滿分', '得分', '項目初篩(pass/fail)', '項目代碼', 'submission_id',
  'audit_result_en', 'audit_result_es', 'reason_en', 'reason_es'];   // v104

function innerKitchenMacList_(filter) {
  var r = xlbMacCall_(INNER_KITCHEN_LIST_PATH, filter || {});
  if (!r.ok) return { ok: false, r: r };
  return { ok: true, rows: r.body.rows || [] };
}

/** POST /kitchen/audit_list。includeTest 預設 false → 一律帶 exclude_test:true。回 {ok, rows, truncated} 或 {ok:false, r}。 */
function innerKitchenAuditFetch_(filter, includeTest) {
  var f = {};
  var src = filter || {};
  for (var k in src) if (Object.prototype.hasOwnProperty.call(src, k)) f[k] = src[k];
  if (!(includeTest || INNER_KITCHEN_AUDIT_INCLUDE_TEST_)) f.exclude_test = true;
  var r = xlbMacCall_(INNER_KITCHEN_AUDIT_LIST_PATH, f);
  if (!r.ok) return { ok: false, r: r };
  return { ok: true, rows: r.body.rows || [], truncated: !!r.body.truncated };
}

function innerKitchenIsTestRow_(r) {
  var f = String((r && r.test_flag) == null ? '' : r.test_flag).trim().toLowerCase();
  return (!!f && f !== '0' && f !== 'false') || /^TEST-/i.test(String((r && r.submission_id) || ''));
}

/** 稽核列的「項目」顯示名：整體 → 整體；照片 → 「區名 照片N」。 */
function innerKitchenAuditItemLabel_(a) {
  if (String(a.item || '').trim() === '整體' || Number(a.photo_index) === 0) return '整體';
  var zone = String(a.zone || '').trim();
  var m = String(a.photo_field || a.item || '').match(/photo(\d+)$/);
  var n = m ? m[1] : String(a.photo_index == null ? '' : a.photo_index);
  return (zone || String(a.item || '')) + (n ? ' 照片' + n : '');
}

function innerKitchenAuditPack_(rows) {
  var values = [INNER_KITCHEN_AUDIT_HEADERS.slice()];
  function s(x) { return x == null ? '' : String(x); }
  for (var i = 0; i < (rows || []).length; i++) {
    var a = rows[i] || {};
    values.push([s(a.audited_at), s(a.store), s(a.source_row_or_submitted_at), s(a.inspector), innerKitchenAuditItemLabel_(a), s(a.manager_rating), s(a.photo_url),
      s(a.audit_result), s(a.reason), s(a.text_read_from_photo), s(a.status), s(a.estimated_completion_at), s(a.item_max_score), s(a.score), s(a.item_prescreen),
      s(a.item_code), s(a.submission_id), s(a.audit_result_en), s(a.audit_result_es), s(a.reason_en), s(a.reason_es)]);   // v104
  }
  return { headers: INNER_KITCHEN_AUDIT_HEADERS.slice(), values: values, displays: values };
}

/** 同一筆送件若有多次稽核（audit_run_id 不同），只取最新一次（audit_id 最大）。 */
function innerKitchenLatestRun_(rows) {
  var best = '', bestId = -1;
  for (var i = 0; i < rows.length; i++) {
    var run = String(rows[i].audit_run_id || '');
    var id = parseInt(rows[i].audit_id, 10) || 0;
    if (run && id >= bestId) { best = run; bestId = id; }
  }
  if (!best) return rows;
  return rows.filter(function (a) { return !a.audit_run_id || String(a.audit_run_id) === best; });
}

/** 一筆送件的稽核列 → {state, overall, photos, photoCount, itemCount}（和 classifyAuditMappedRows_ 相同格式）。 */
function innerKitchenAuditClassify_(rows) {
  var pack = innerKitchenAuditPack_(innerKitchenLatestRun_(rows || []));
  var idx = auditResultsColIndex_(pack.headers);
  var mapped = [];
  for (var r = 1; r < pack.values.length; r++) {
    if (auditRowEmpty_(pack.values[r])) continue;
    mapped.push(mapAuditResultRow_(pack.values[r], pack.values[r], idx));
  }
  return classifyAuditMappedRows_(mapped);
}

/** 依報告編號（第N列／送出時間）找 Mac 那一筆。回列物件或 null；連不上 → 丟 XLB_DB_READ_UNAVAILABLE。 */
function innerKitchenFindByReport_(parsed) {
  var tries = [];
  if (parsed && parsed.row) tries.push({ row_no: parsed.row });
  var pre = xlbSubmittedPrefix_(parsed && parsed.submitted);
  if (pre) tries.push({ submitted_prefix: pre });
  for (var i = 0; i < tries.length; i++) {
    var q = tries[i];
    q.limit = 5;
    var got = innerKitchenMacList_(q);
    if (!got.ok) throw new Error('XLB_DB_READ_UNAVAILABLE');
    for (var r = 0; r < got.rows.length; r++) {
      var sub = String(got.rows[r].submitted_at || '');
      if (q.row_no && parsed.submitted && !submittedTimeMatches_(sub, parsed.submitted)) continue;
      return got.rows[r];
    }
  }
  return null;
}

function innerKitchenAuditStatusPg_(parsed) {
  var found = innerKitchenFindByReport_(parsed);
  if (!found) return classifyAuditMappedRows_([]);
  // v96：單筆輪詢／查看稽核用 POST /kitchen/audit_list {submission_id}，不帶 exclude_test（exclude_test 會藏掉 TEST-% 與 test_flag 的「未稽核：」列 → 一直轉圈）。
  // 清單畫面（readInnerKitchenAuditList_）仍帶 exclude_test:true，不變。
  var got = innerKitchenAuditFetch_({ submission_id: String(found.submission_id), limit: 500 }, true);
  if (!got.ok) throw new Error('XLB_DB_READ_UNAVAILABLE');
  return innerKitchenAuditClassify_(got.rows);
}

/** 給 audit_request 用的紀錄（Mac /kitchen/list 的一列）。innerKitchen:true → buildAuditRequestPayload_ 走 Audit Bot 的內廚房規格。 */
function innerKitchenAuditRecFromRow_(row) {
  var submittedAt = String(row.submitted_at || '').trim();
  var rowNo = parseInt(row.row_no, 10) || 0;
  return {
    innerKitchen: true,
    checkType: INNER_KITCHEN_CHECK_TYPE,
    checkName: INNER_KITCHEN_CHECK_NAME,
    sheetName: INNER_KITCHEN_SHEET_NAME,
    sheetRow: rowNo,
    store: String(row.store_name || ''),
    date: String(row.check_date || ''),
    checker: String(row.inspector || ''),
    checkTime: String(row.check_time || ''),
    submittedAt: submittedAt,
    reportKey: makeAuditReportKey_(rowNo, submittedAt),
    submissionId: String(row.submission_id || ''),
    appVersion: String(row.app_version || '')
  };
}

/**
 * 前端在內廚房檢查送出成功後立刻呼叫（開頁面時也會補呼叫）。回 {ok:true, state:'sent_now'|'sent'|'inflight'|'audited'|'busy'} 或 {ok:false, code}。
 * 會等 Audit Bot 回應（可能很久），但使用者不用等：前端不顯示、不阻擋。去重沿用 XLB 的 claim（CacheService）＋Mac 已有稽核列＋10 分鐘 reportKey 冷卻。
 */
function sendInnerKitchenAuditRequest(token, submissionId) {
  try {
    var session = loadSession_(token);
    if (!session) return fail_('NO_SESSION');
    var denied = denyUnlessHomeItem_(session, INNER_KITCHEN_CHECK_TYPE);
    if (denied) return denied;
    var sid = String(submissionId || '').trim();
    if (!INNER_KITCHEN_SID_RE_.test(sid)) return fail_('XLB_BAD_REQUEST');
    var got = innerKitchenMacList_({ submission_id: sid, limit: 1 });
    if (!got.ok) return fail_('XLB_DB_READ_UNAVAILABLE');
    if (!got.rows.length) return { ok: false, code: 'XLB_NOT_FOUND', error: 'not found' };
    var aud = innerKitchenAuditFetch_({ submission_id: sid, overall_only: true, limit: 5 }, true);
    if (aud.ok && aud.rows.length) { xlbAuditClaimPut_(sid, { n: 1, at: new Date().getTime(), done: true, failed: false }); return { ok: true, state: 'audited' }; }
    var cl = xlbAuditTryClaim_(sid);
    if (!cl.claimed) return (cl.state === 'busy') ? { ok: false, code: 'XLB_BUSY', error: 'busy; will retry', state: 'busy' } : { ok: true, state: cl.state };
    var res = xlbAuditSendClaimed_(sid, innerKitchenAuditRecFromRow_(got.rows[0]), cl.n);
    if (res.state === 'failed') return { ok: false, code: 'XLB_AUDIT_SEND_FAILED', error: 'audit request not delivered; will retry', state: 'failed' };
    return { ok: true, state: res.state };
  } catch (err) {
    Logger.log('sendInnerKitchenAuditRequest error: %s', errMsg_(err));
    return fail_('SERVER_ERROR', errMsg_(err));
  }
}

function innerKitchenPhotoLinks_(row) {
  var out = [];
  for (var i = 0; i < INNER_KITCHEN_SECTIONS.length; i++) {
    var sec = INNER_KITCHEN_SECTIONS[i];
    for (var c = 0; c < sec.cols.length; c++) {
      var u = String(row[sec.cols[c]] || '').trim();
      var rec = { header: sec.cols[c], areaId: sec.id, areaLabel: sec.label, areaLabelEn: sec.labelEn, areaLabelEs: sec.labelEs, sectionNo: i + 1, photoNo: c + 1,
        url: (u && u !== PENDING) ? u : '' };
      if (!rec.url) rec.missing = '待補';
      out.push(rec);
    }
  }
  return out;
}

function ymdAddDays_(ymd, n) {
  var p = String(ymd).split('-');
  var d = new Date(Date.UTC(parseInt(p[0], 10), parseInt(p[1], 10) - 1, parseInt(p[2], 10) + n));
  function p2(x) { return (x < 10 ? '0' : '') + x; }
  return d.getUTCFullYear() + '-' + p2(d.getUTCMonth() + 1) + '-' + p2(d.getUTCDate());
}

function getInnerKitchenAuditList(token, store, startDate, endDate) {
  var session = loadSession_(token);
  if (!session) return fail_('NO_SESSION');
  var denied = denyUnlessHomeItem_(session, 'restaurant_audit');
  if (denied) return denied;
  denied = denyUnlessSupervisorAuditType_(session, INNER_KITCHEN_CHECK_TYPE);
  if (denied) return denied;
  try {
    return { ok: true, results: readInnerKitchenAuditList_(store, startDate, endDate), tab: 'postgres', storage: 'postgres', missingAuditTab: false };
  } catch (err) {
    Logger.log('getInnerKitchenAuditList error: %s', errMsg_(err));
    if (/XLB_DB_/.test(errMsg_(err))) return fail_('XLB_DB_READ_UNAVAILABLE');
    return fail_('SERVER_ERROR', errMsg_(err));
  }
}

function readInnerKitchenAuditList_(store, startDate, endDate) {
  var start = parseSheetDateYmd_(startDate);
  var end = parseSheetDateYmd_(endDate) || start;
  if (!start) return [];
  if (end < start) { var tmp = start; start = end; end = tmp; }
  var got = innerKitchenMacList_({ from: start, to: end, limit: 500 });
  if (!got.ok) throw new Error('XLB_DB_READ_UNAVAILABLE');
  var aud = innerKitchenAuditFetch_({ from: start, to: ymdAddDays_(end, 3), limit: 5000 }, false);   // 稽核日期可能比檢查日晚（晚上 10 點補稽核）
  if (!aud.ok) throw new Error('XLB_DB_READ_UNAVAILABLE');
  var bySid = {};
  for (var a = 0; a < aud.rows.length; a++) {
    var asid = String(aud.rows[a].submission_id || '');
    if (!bySid[asid]) bySid[asid] = [];
    bySid[asid].push(aud.rows[a]);
  }
  var storeKey = resolveListStoreKey_(store);
  var storeObj = null;
  if (storeKey && storeKey !== 'all' && storeKey !== '全部門市') {
    storeObj = findStore_(storeKey);
    if (!storeObj) storeObj = { id: storeKey, shortName: storeKey, name: storeKey };
  }
  var out = [];
  var now = new Date().getTime();
  for (var i = 0; i < got.rows.length; i++) {
    var r = got.rows[i];
    if (innerKitchenIsTestRow_(r)) continue;   // 正式畫面不顯示測試列
    var ymd = parseSheetDateYmd_(r.check_date);
    if (!ymd || ymd < start || ymd > end) continue;
    var storeVal = String(r.store_name || '').trim();
    if (storeObj && !auditStoreMatches_(storeObj, storeVal)) continue;
    var rowNo = parseInt(r.row_no, 10) || 0;
    var submitted = String(r.submitted_at || '').trim();
    var nv = xlbNightNoteView_(r.note, r.note_original, r.note_en);
    var rec = {
      checkKind: INNER_KITCHEN_CHECK_TYPE,
      groupLabel: INNER_KITCHEN_CHECK_NAME,
      sheetRow: rowNo,
      xlbSubmissionId: String(r.submission_id || ''),
      appVersion: String(r.app_version || ''),
      storage: 'postgres',
      date: ymd,
      store: storeVal,
      inspector: String(r.inspector || '').trim(),
      checkTime: formatCheckTimeCell_(r.check_time),
      submitted: submitted,
      reportKey: makeAuditReportKey_(rowNo, submitted),
      anomalyCount: 0,
      anomalies: '',
      note: nv.text, noteOriginal: nv.original, noteEn: nv.en, noteBlank: nv.blank, noteLabel: nv.label,
      prepRating: String(r.prep_area_rating || ''),
      prepNote: String(r.prep_area_note || ''),
      role: String(r.role || ''),
      location: String(r.in_store_location || ''),
      lat: String(r.gps_lat || ''), lng: String(r.gps_lng || ''), distanceM: String(r.distance_m || ''), locateMethod: String(r.location_method || ''),
      storeSource: String(r.store_source || ''),
      signatureUrl: /^https:\/\//.test(String(r.signature || '')) ? String(r.signature) : '',
      photos: innerKitchenPhotoLinks_(r),
      testFlag: '', isTest: false
    };
    var c = innerKitchenAuditClassify_(bySid[String(r.submission_id || '')] || []);
    rec.auditState = c.state;
    rec.audited = isTerminalAuditState_(c.state);
    rec.auditOverall = c.overall || null;
    rec.auditPhotoCount = c.itemCount || c.photoCount || 0;
    rec.auditItemCount = rec.auditPhotoCount;
    if (c.state === 'none') {   // 剛送出、Audit Bot 還沒寫任何列 → 顯示「稽核中」
      var ageMs = now - auditTimeMs_(submitted);
      if (submitted && ageMs >= 0 && ageMs < INNER_KITCHEN_AUDIT_RUNNING_WINDOW_MS) { rec.auditState = 'running'; rec.auditOverall = null; rec.auditPhotoCount = 0; rec.auditItemCount = 0; }
    }
    applyBotVerdictV52_(rec, c);
    applyAuditOutcomeV97_(rec, c);   // v97
    out.push(rec);
  }
  out.sort(compareAuditListNewestFirst_);
  return out;
}

/** 照片檢視權限：這一筆內廚房送件裡的照片（含簽名）。連不上 → 丟例外（getPhotoDataUrl 回「照片載入失敗」）。 */
function collectInnerKitchenPhotoIds_(sheetRow) {
  var got = innerKitchenMacList_({ row_no: sheetRow, limit: 1 });
  if (!got.ok) throw new Error('XLB_DB_READ_UNAVAILABLE');
  if (!got.rows.length) return null;
  var row = got.rows[0];
  var ids = {};
  for (var k in row) {
    if (!Object.prototype.hasOwnProperty.call(row, k)) continue;
    if (/_photo\d+$/.test(k) || k === 'signature') addPhotoIdsFromRaw_(ids, row[k]);
  }
  return ids;
}
// ===================== end v93 =====================

// ===================== v99：開店前檢查的稽核請求＋稽核結果顯示（照 v93 內廚房；Audit Bot 規格：每張照片一列＋整體一列；OK／通過／失敗） =====================
// 稽核請求：送出成功後，前端立刻呼叫 sendPreOpenAuditRequest（和 XLB v84 同一個做法，使用者不用等 Audit Bot）：讀 Mac /preopen/list 那一筆 →
//   POST AUDIT_BOT_WEBHOOK_URL（Bearer AUDIT_BOT_WEBHOOK_KEY，和 XLB 相同）{type:'audit_request', check_type:'pre_opening', sheet:'pre_opening_checks',
//   submission_id, row_no, store, checker, submitted_at, app_version}。送出本身不等這個呼叫；失敗只記 Logger，前端稍後重試（最多 3 次，另存 localStorage 下次開頁面補送）。
// 稽核結果：POST {Mac}/preopen/audit_list（標頭 X-Receiver-Token 只在這裡的伺服器端，瀏覽器看不到）。正式畫面一律 exclude_test:true。
// 絕不呼叫 /preopen/audit_write；不寫 manager_verdict／verdict_manager／verdict_at／review_status／reviewer／review_started_at（目前沒有主管判定入口）。
var PRE_OPEN_LIST_PATH = '/preopen/list';
var PRE_OPEN_AUDIT_LIST_PATH = '/preopen/audit_list';
var PRE_OPEN_SHEET_NAME = 'pre_opening_checks';   // Mac 表名（audit_request.sheet）
var PRE_OPEN_SID_RE_ = /^(?:[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}|TEST-[A-Za-z0-9._-]{3,80})$/i;
var PRE_OPEN_AUDIT_RUNNING_WINDOW_MS = 30 * 60000;   // 剛送出 30 分鐘內還沒有稽核列 → 清單顯示「稽核中」
var PRE_OPEN_AUDIT_INCLUDE_TEST_ = false;            // 只給本機測試腳本改成 true（正式版永遠 false；前端無法傳入）
var PRE_OPEN_AUDIT_HEADERS = ['稽核時間', '店', '原始列號或送出時間', '檢查人', '項目', '主管評分', '照片連結', '稽核結果', '理由', '照片中讀到的文字',
  '狀態', '預估完成時間', '項目滿分', '得分', '項目初篩(pass/fail)', '項目代碼', 'submission_id',
  'audit_result_en', 'audit_result_es', 'reason_en', 'reason_es'];   // v104

function preOpenMacList_(filter) {
  var r = xlbMacCall_(PRE_OPEN_LIST_PATH, filter || {});
  if (!r.ok) return { ok: false, r: r };
  return { ok: true, rows: r.body.rows || [] };
}

/** POST /preopen/audit_list。includeTest 預設 false → 一律帶 exclude_test:true。回 {ok, rows, truncated} 或 {ok:false, r}。 */
function preOpenAuditFetch_(filter, includeTest) {
  var f = {};
  var src = filter || {};
  for (var k in src) if (Object.prototype.hasOwnProperty.call(src, k)) f[k] = src[k];
  if (!(includeTest || PRE_OPEN_AUDIT_INCLUDE_TEST_)) f.exclude_test = true;
  var r = xlbMacCall_(PRE_OPEN_AUDIT_LIST_PATH, f);
  if (!r.ok) return { ok: false, r: r };
  return { ok: true, rows: r.body.rows || [], truncated: !!r.body.truncated };
}

function preOpenIsTestRow_(r) {
  var f = String((r && r.test_flag) == null ? '' : r.test_flag).trim().toLowerCase();
  return (!!f && f !== '0' && f !== 'false') || /^TEST-/i.test(String((r && r.submission_id) || ''));
}

/** 稽核列的「項目」顯示名：整體 → 整體；照片 → 「區名 照片N」。 */
function preOpenAuditItemLabel_(a) {
  if (String(a.item || '').trim() === '整體') return '整體';
  var zone = String(a.zone || '').trim();
  if (Number(a.photo_index) === 0 && zone) return zone;   // v99：早班人數／晚班人數／今天注意事項 這幾列不是照片
  var m = String(a.photo_field || a.item || '').match(/photo(\d+)$/);
  var n = m ? m[1] : String(a.photo_index == null ? '' : a.photo_index);
  return (zone || String(a.item || '')) + (n ? ' 照片' + n : '');
}

function preOpenAuditPack_(rows) {
  var values = [PRE_OPEN_AUDIT_HEADERS.slice()];
  function s(x) { return x == null ? '' : String(x); }
  for (var i = 0; i < (rows || []).length; i++) {
    var a = rows[i] || {};
    values.push([s(a.audited_at), s(a.store), s(a.source_row_or_submitted_at), s(a.inspector), preOpenAuditItemLabel_(a), s(a.manager_rating), s(a.photo_url),
      s(a.audit_result), s(a.reason), s(a.text_read_from_photo), s(a.status), s(a.estimated_completion_at), s(a.item_max_score), s(a.score), s(a.item_prescreen),
      s(a.item_code), s(a.submission_id), s(a.audit_result_en), s(a.audit_result_es), s(a.reason_en), s(a.reason_es)]);   // v104
  }
  return { headers: PRE_OPEN_AUDIT_HEADERS.slice(), values: values, displays: values };
}

/** 同一筆送件若有多次稽核（audit_run_id 不同），只取最新一次（audit_id 最大）。 */
function preOpenLatestRun_(rows) {
  var best = '', bestId = -1;
  for (var i = 0; i < rows.length; i++) {
    var run = String(rows[i].audit_run_id || '');
    var id = parseInt(rows[i].audit_id, 10) || 0;
    if (run && id >= bestId) { best = run; bestId = id; }
  }
  if (!best) return rows;
  return rows.filter(function (a) { return !a.audit_run_id || String(a.audit_run_id) === best; });
}

/** 一筆送件的稽核列 → {state, overall, photos, photoCount, itemCount}（和 classifyAuditMappedRows_ 相同格式）。 */
function preOpenAuditClassify_(rows) {
  var pack = preOpenAuditPack_(preOpenLatestRun_(rows || []));
  var idx = auditResultsColIndex_(pack.headers);
  var mapped = [];
  for (var r = 1; r < pack.values.length; r++) {
    if (auditRowEmpty_(pack.values[r])) continue;
    mapped.push(mapAuditResultRow_(pack.values[r], pack.values[r], idx));
  }
  return classifyAuditMappedRows_(mapped);
}

/** 依報告編號（第N列／送出時間）找 Mac 那一筆。回列物件或 null；連不上 → 丟 XLB_DB_READ_UNAVAILABLE。 */
function preOpenFindByReport_(parsed) {
  var tries = [];
  if (parsed && parsed.row) tries.push({ row_no: parsed.row });
  var pre = xlbSubmittedPrefix_(parsed && parsed.submitted);
  if (pre) tries.push({ submitted_prefix: pre });
  for (var i = 0; i < tries.length; i++) {
    var q = tries[i];
    q.limit = 5;
    var got = preOpenMacList_(q);
    if (!got.ok) throw new Error('XLB_DB_READ_UNAVAILABLE');
    for (var r = 0; r < got.rows.length; r++) {
      var sub = String(got.rows[r].submitted_at || '');
      if (q.row_no && parsed.submitted && !submittedTimeMatches_(sub, parsed.submitted)) continue;
      return got.rows[r];
    }
  }
  return null;
}

function preOpenAuditStatusPg_(parsed) {
  var found = preOpenFindByReport_(parsed);
  if (!found) return classifyAuditMappedRows_([]);
  // v96：單筆輪詢／查看稽核用 POST /preopen/audit_list {submission_id}，不帶 exclude_test（exclude_test 會藏掉 TEST-% 與 test_flag 的「未稽核：」列 → 一直轉圈）。
  // 清單畫面（readPreOpenAuditList_）仍帶 exclude_test:true，不變。
  var got = preOpenAuditFetch_({ submission_id: String(found.submission_id), limit: 500 }, true);
  if (!got.ok) throw new Error('XLB_DB_READ_UNAVAILABLE');
  return preOpenAuditClassify_(got.rows);
}

/** 給 audit_request 用的紀錄（Mac /preopen/list 的一列）。preOpen:true → buildAuditRequestPayload_ 走 Audit Bot 的開店前規格。 */
function preOpenAuditRecFromRow_(row) {
  var submittedAt = String(row.submitted_at || '').trim();
  var rowNo = parseInt(row.row_no, 10) || 0;
  return {
    preOpen: true,
    checkType: PRE_OPEN_CHECK_TYPE,
    checkName: PRE_OPEN_CHECK_NAME,
    sheetName: PRE_OPEN_SHEET_NAME,
    sheetRow: rowNo,
    store: String(row.store_name || ''),
    date: String(row.check_date || ''),
    checker: String(row.inspector || ''),
    checkTime: String(row.check_time || ''),
    submittedAt: submittedAt,
    reportKey: makeAuditReportKey_(rowNo, submittedAt),
    submissionId: String(row.submission_id || ''),
    appVersion: String(row.app_version || '')
  };
}

/**
 * 前端在開店前檢查送出成功後立刻呼叫（開頁面時也會補呼叫）。回 {ok:true, state:'sent_now'|'sent'|'inflight'|'audited'|'busy'} 或 {ok:false, code}。
 * 會等 Audit Bot 回應（可能很久），但使用者不用等：前端不顯示、不阻擋。去重沿用 XLB 的 claim（CacheService）＋Mac 已有稽核列＋10 分鐘 reportKey 冷卻。
 */
function sendPreOpenAuditRequest(token, submissionId) {
  try {
    var session = loadSession_(token);
    if (!session) return fail_('NO_SESSION');
    var denied = denyUnlessHomeItem_(session, PRE_OPEN_CHECK_TYPE);
    if (denied) return denied;
    var sid = String(submissionId || '').trim();
    if (!PRE_OPEN_SID_RE_.test(sid)) return fail_('XLB_BAD_REQUEST');
    var got = preOpenMacList_({ submission_id: sid, limit: 1 });
    if (!got.ok) return fail_('XLB_DB_READ_UNAVAILABLE');
    if (!got.rows.length) return { ok: false, code: 'XLB_NOT_FOUND', error: 'not found' };
    var aud = preOpenAuditFetch_({ submission_id: sid, overall_only: true, limit: 5 }, true);
    if (aud.ok && aud.rows.length) { xlbAuditClaimPut_(sid, { n: 1, at: new Date().getTime(), done: true, failed: false }); return { ok: true, state: 'audited' }; }
    var cl = xlbAuditTryClaim_(sid);
    if (!cl.claimed) return (cl.state === 'busy') ? { ok: false, code: 'XLB_BUSY', error: 'busy; will retry', state: 'busy' } : { ok: true, state: cl.state };
    var res = xlbAuditSendClaimed_(sid, preOpenAuditRecFromRow_(got.rows[0]), cl.n);
    if (res.state === 'failed') return { ok: false, code: 'XLB_AUDIT_SEND_FAILED', error: 'audit request not delivered; will retry', state: 'failed' };
    return { ok: true, state: res.state };
  } catch (err) {
    Logger.log('sendPreOpenAuditRequest error: %s', errMsg_(err));
    return fail_('SERVER_ERROR', errMsg_(err));
  }
}

function preOpenPhotoLinks_(row) {
  var out = [];
  for (var i = 0; i < PRE_OPEN_SECTIONS.length; i++) {
    var sec = PRE_OPEN_SECTIONS[i];
    for (var c = 0; c < sec.cols.length; c++) {
      var u = String(row[sec.cols[c]] || '').trim();
      var rec = { header: sec.cols[c], areaId: sec.id, areaLabel: sec.label, areaLabelEn: sec.labelEn, areaLabelEs: sec.labelEs, sectionNo: i + 1, photoNo: c + 1,
        url: (u && u !== PENDING) ? u : '' };
      if (!rec.url) rec.missing = '待補';
      out.push(rec);
    }
  }
  return out;
}

function ymdAddDays_(ymd, n) {
  var p = String(ymd).split('-');
  var d = new Date(Date.UTC(parseInt(p[0], 10), parseInt(p[1], 10) - 1, parseInt(p[2], 10) + n));
  function p2(x) { return (x < 10 ? '0' : '') + x; }
  return d.getUTCFullYear() + '-' + p2(d.getUTCMonth() + 1) + '-' + p2(d.getUTCDate());
}

function getPreOpenAuditList(token, store, startDate, endDate) {
  var session = loadSession_(token);
  if (!session) return fail_('NO_SESSION');
  var denied = denyUnlessHomeItem_(session, 'restaurant_audit');
  if (denied) return denied;
  denied = denyUnlessSupervisorAuditType_(session, PRE_OPEN_CHECK_TYPE);
  if (denied) return denied;
  try {
    return { ok: true, results: readPreOpenAuditList_(store, startDate, endDate), tab: 'postgres', storage: 'postgres', missingAuditTab: false };
  } catch (err) {
    Logger.log('getPreOpenAuditList error: %s', errMsg_(err));
    if (/XLB_DB_/.test(errMsg_(err))) return fail_('XLB_DB_READ_UNAVAILABLE');
    return fail_('SERVER_ERROR', errMsg_(err));
  }
}

function readPreOpenAuditList_(store, startDate, endDate) {
  var start = parseSheetDateYmd_(startDate);
  var end = parseSheetDateYmd_(endDate) || start;
  if (!start) return [];
  if (end < start) { var tmp = start; start = end; end = tmp; }
  var got = preOpenMacList_({ from: start, to: end, limit: 500 });
  if (!got.ok) throw new Error('XLB_DB_READ_UNAVAILABLE');
  var aud = preOpenAuditFetch_({ from: start, to: ymdAddDays_(end, 3), limit: 5000 }, false);   // 稽核日期可能比檢查日晚（晚上 10 點補稽核）
  if (!aud.ok) throw new Error('XLB_DB_READ_UNAVAILABLE');
  var bySid = {};
  for (var a = 0; a < aud.rows.length; a++) {
    var asid = String(aud.rows[a].submission_id || '');
    if (!bySid[asid]) bySid[asid] = [];
    bySid[asid].push(aud.rows[a]);
  }
  var storeKey = resolveListStoreKey_(store);
  var storeObj = null;
  if (storeKey && storeKey !== 'all' && storeKey !== '全部門市') {
    storeObj = findStore_(storeKey);
    if (!storeObj) storeObj = { id: storeKey, shortName: storeKey, name: storeKey };
  }
  var out = [];
  var now = new Date().getTime();
  for (var i = 0; i < got.rows.length; i++) {
    var r = got.rows[i];
    if (preOpenIsTestRow_(r)) continue;   // 正式畫面不顯示測試列
    var ymd = parseSheetDateYmd_(r.check_date);
    if (!ymd || ymd < start || ymd > end) continue;
    var storeVal = String(r.store_name || '').trim();
    if (storeObj && !auditStoreMatches_(storeObj, storeVal)) continue;
    var rowNo = parseInt(r.row_no, 10) || 0;
    var submitted = String(r.submitted_at || '').trim();
    var nv = xlbNightNoteView_(preOpenNoteText_(r), r.notes_original, r.notes_en);
    var rec = {
      checkKind: PRE_OPEN_CHECK_TYPE,
      groupLabel: PRE_OPEN_CHECK_NAME,
      sheetRow: rowNo,
      xlbSubmissionId: String(r.submission_id || ''),
      appVersion: String(r.app_version || ''),
      storage: 'postgres',
      date: ymd,
      store: storeVal,
      inspector: String(r.inspector || '').trim(),
      checkTime: formatCheckTimeCell_(r.check_time),
      submitted: submitted,
      reportKey: makeAuditReportKey_(rowNo, submitted),
      anomalyCount: 0,
      anomalies: '',
      note: nv.text, noteOriginal: nv.original, noteEn: nv.en, noteBlank: nv.blank, noteLabel: nv.label,
      morningShiftCount: String(r.morning_shift_count == null ? '' : r.morning_shift_count),
      eveningShiftCount: String(r.evening_shift_count == null ? '' : r.evening_shift_count),
      role: String(r.role || ''),
      location: String(r.in_store_location || ''),
      lat: String(r.gps_lat || ''), lng: String(r.gps_lng || ''), distanceM: String(r.distance_m || ''), locateMethod: String(r.location_method || ''),
      storeSource: String(r.store_source || ''),
      signatureUrl: /^https:\/\//.test(String(r.signature || '')) ? String(r.signature) : '',
      photos: preOpenPhotoLinks_(r),
      testFlag: '', isTest: false
    };
    var c = preOpenAuditClassify_(bySid[String(r.submission_id || '')] || []);
    rec.auditState = c.state;
    rec.audited = isTerminalAuditState_(c.state);
    rec.auditOverall = c.overall || null;
    rec.auditPhotoCount = c.itemCount || c.photoCount || 0;
    rec.auditItemCount = rec.auditPhotoCount;
    if (c.state === 'none') {   // 剛送出、Audit Bot 還沒寫任何列 → 顯示「稽核中」
      var ageMs = now - auditTimeMs_(submitted);
      if (submitted && ageMs >= 0 && ageMs < PRE_OPEN_AUDIT_RUNNING_WINDOW_MS) { rec.auditState = 'running'; rec.auditOverall = null; rec.auditPhotoCount = 0; rec.auditItemCount = 0; }
    }
    applyBotVerdictV52_(rec, c);
    applyAuditOutcomeV97_(rec, c);   // v97
    out.push(rec);
  }
  out.sort(compareAuditListNewestFirst_);
  return out;
}

/** 照片檢視權限：這一筆開店前送件裡的照片（含簽名）。連不上 → 丟例外（getPhotoDataUrl 回「照片載入失敗」）。 */
function collectPreOpenPhotoIds_(sheetRow) {
  var got = preOpenMacList_({ row_no: sheetRow, limit: 1 });
  if (!got.ok) throw new Error('XLB_DB_READ_UNAVAILABLE');
  if (!got.rows.length) return null;
  var row = got.rows[0];
  var ids = {};
  for (var k in row) {
    if (!Object.prototype.hasOwnProperty.call(row, k)) continue;
    if (/_photo\d+$/.test(k) || k === 'signature') addPhotoIdsFromRaw_(ids, row[k]);
  }
  return ids;
}
// ===================== end v99 audit =====================

// ===================== v99：開店前檢查 pre_open（Todd 2026-12-10 5:34 PM 電話：新增獨立頁，舊的前台早上例行檢查和舊紀錄不動） =====================
// 同一個送出入口 submitChecklist，以 checkType = 'pre_open' 分流。資料寫 Mac 新表 public.pre_opening_checks（POST /preopen/submit，和 /kitchen/submit 同一個接收器網址與 X-Receiver-Token），
// 稽核結果讀 pre_opening_audit_results（POST /preopen/audit_list）。Mac 端的 check_type 是 'pre_opening'；Daily Check 內部的類型鍵是 'pre_open'。
// 8 個照片項目（每張一欄 Drive 連結）＋早班人數／晚班人數（1–15 整數，必填）＋今天注意事項（選填，伺服器翻成英文，原文保留）。
// 絕不呼叫 /preopen/audit_write（只有 Audit Bot 寫）。
var PRE_OPEN_CHECK_TYPE = 'pre_open';
var PRE_OPEN_MAC_CHECK_TYPE = 'pre_opening';
var PRE_OPEN_CHECK_NAME = '開店前檢查';
var PRE_OPEN_CHECK_NAME_EN = 'Pre-Opening Check';
var PRE_OPEN_STORAGE_READY = true;   // 緊急開關：改 false → 上傳與送出都回「尚未開通」，什麼都不存
var PRE_OPEN_SUBMIT_PATH = '/preopen/submit';
var PRE_OPEN_SHIFT_MIN = 1;
var PRE_OPEN_SHIFT_MAX = 15;
var PRE_OPEN_NOT_READY_MSG = '開店前檢查的儲存位置尚未開通，這次沒有存任何資料 | Pre-Opening Check storage is not enabled yet; nothing was saved | El almacenamiento de la revisión antes de abrir aún no está habilitado; no se guardó nada';
/** 區順序＝畫面順序（Todd 12/10）。id＝前端照片鍵（payload.photos 的鍵）；cols＝Mac 表的照片欄（依序對應每項的第 1、2…張）。 */
var PRE_OPEN_SECTIONS = [
  { id: 'po_glass', label: '玻璃門入口', labelEn: 'Glass entrance door', labelEs: 'Puerta de vidrio de entrada', need: 2, cols: ['glass_door_photo1', 'glass_door_photo2'] },
  { id: 'po_counter', label: '櫃檯桌面、To-go 區', labelEn: 'Counter top and To-go area', labelEs: 'Mostrador y área de Para llevar (To-go)', need: 2, cols: ['counter_togo_photo1', 'counter_togo_photo2'] },
  { id: 'po_soda', label: '可樂機的冰、冰桶的冰', labelEn: 'Soda machine ice and ice bin ice', labelEs: 'Hielo de la máquina de refrescos y del contenedor de hielo', need: 2, cols: ['soda_ice_photo1', 'soda_ice_photo2'] },
  { id: 'po_restroom_m', label: '男廁所', labelEn: "Men's restroom", labelEs: 'Baño de hombres', need: 2, cols: ['restroom_men_photo1', 'restroom_men_photo2'] },
  { id: 'po_restroom_f', label: '女廁所', labelEn: "Women's restroom", labelEs: 'Baño de mujeres', need: 2, cols: ['restroom_women_photo1', 'restroom_women_photo2'] },
  { id: 'po_dining', label: '用餐區', labelEn: 'Dining area', labelEs: 'Área del comedor', need: 3, cols: ['dining_area_photo1', 'dining_area_photo2', 'dining_area_photo3'] },
  { id: 'po_bar', label: '酒吧區', labelEn: 'Bar area', labelEs: 'Área del bar', need: 2, cols: ['bar_area_photo1', 'bar_area_photo2'] },
  { id: 'po_floor', label: '地面', labelEn: 'Floor', labelEs: 'Piso', need: 3, cols: ['floor_photo1', 'floor_photo2', 'floor_photo3'] }
];
/** 送出給 /preopen/submit 的 row 欄位（順序同 Mac server.py 的 PREOPEN_CHECK_COLS）。 */
var PRE_OPEN_PG_COLS = ['submission_id', 'submitted_at', 'check_type', 'store_name', 'in_store_location', 'check_date', 'check_time', 'inspector', 'login_account', 'role', 'role_code',
  'glass_door_photo1', 'glass_door_photo2', 'counter_togo_photo1', 'counter_togo_photo2', 'soda_ice_photo1', 'soda_ice_photo2', 'restroom_men_photo1', 'restroom_men_photo2',
  'restroom_women_photo1', 'restroom_women_photo2', 'dining_area_photo1', 'dining_area_photo2', 'dining_area_photo3', 'bar_area_photo1', 'bar_area_photo2',
  'floor_photo1', 'floor_photo2', 'floor_photo3', 'morning_shift_count', 'evening_shift_count', 'notes_zh', 'notes_original', 'notes_language', 'notes_en',
  'signature', 'gps_lat', 'gps_lng', 'distance_m', 'location_method', 'store_source', 'pdf', 'test_flag'];

function missingPreOpenPhotos_(payload) {
  var out = [];
  for (var i = 0; i < PRE_OPEN_SECTIONS.length; i++) {
    var def = PRE_OPEN_SECTIONS[i];
    var have = validRequiredPhotoCount_(photosOf_(payload, def.id));
    if (have < def.need) out.push({ id: def.id, label: def.label, labelEn: def.labelEn, labelEs: def.labelEs, need: def.need, have: have });
  }
  return out;
}

/** 早班／晚班人數：1–15 的整數（字串或數字都收，不收小數、空白、文字）。回 {ok, morning, evening} 或 {ok:false, field}。 */
function preOpenShiftCounts_(payload) {
  function one(v) {
    var s = String(v == null ? '' : v).trim();
    if (!/^\d{1,2}$/.test(s)) return null;
    var n = parseInt(s, 10);
    return (n >= PRE_OPEN_SHIFT_MIN && n <= PRE_OPEN_SHIFT_MAX) ? n : null;
  }
  var m = one(payload && payload.morningCount);
  if (m == null) return { ok: false, field: 'morning' };
  var e = one(payload && payload.eveningCount);
  if (e == null) return { ok: false, field: 'evening' };
  return { ok: true, morning: m, evening: e };
}

/** 清單顯示用備註文字：英文或翻譯失敗只顯示原文；其他「原文＋EN: 英文」。 */
function preOpenNoteText_(r) {
  var o = String((r && r.notes_original) || '').trim();
  var en = String((r && r.notes_en) || '').trim();
  if (!o) return '';
  if (!en || en === o || en === XLB_NIGHT_EN_PENDING) return o;
  return o + '\nEN: ' + en;
}


/** v100：notes_zh 欄：原文是中文就存原文；原文是英文或西文就翻成中文（LanguageApp）。翻譯失敗或空白回空字串，不擋送出。 */
function preOpenNotesZh_(note) {
  if (!note || !note.original) return '';
  if (note.lang === 'zh') return note.original;
  var zh = '';
  try {
    if (typeof LanguageApp !== 'undefined' && LanguageApp && LanguageApp.translate) {
      zh = String(LanguageApp.translate(note.original, note.lang === 'es' ? 'es' : 'en', 'zh-TW') || '').trim();
    }
  } catch (err) {
    Logger.log('preOpenNotesZh_ translate failed: %s', errMsg_(err));
    zh = '';
  }
  return zh;
}

/** v100：開店前檢查第 10 項的翻譯預覽。中文／西文 → 英文；英文 → 中文。回 { ok, original, lang, en, zh, failed }。 */
function translatePreOpenNote(token, text) {
  try {
    var session = loadSession_(token);
    if (!session) return fail_('NO_SESSION');
    var denied = denyUnlessHomeItem_(session, PRE_OPEN_CHECK_TYPE);
    if (denied) return denied;
    var note = bilingualNote_(text);
    var zh = preOpenNotesZh_(note);
    return { ok: true, original: note.original, lang: note.lang, en: note.en, zh: zh, translated: note.translated, failed: note.failed || (note.lang === 'en' && !!note.original && !zh) };
  } catch (err) {
    Logger.log('translatePreOpenNote error: %s', errMsg_(err));
    return fail_('SERVER_ERROR', errMsg_(err));
  }
}

/** 資料列（物件，鍵＝PRE_OPEN_PG_COLS，全部字串）。照片欄只放通過驗證的 Drive 連結，依畫面順序；缺的空字串。 */
function buildPreOpenRow_(session, store, payload, signatureUrl, note, counts) {
  var roleRaw = sessionRoleV54_(session);
  var row = {
    submission_id: Utilities.getUuid(),
    submitted_at: Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'),
    check_type: PRE_OPEN_MAC_CHECK_TYPE,
    store_name: textOrPending_(store.shortName || store.name),
    in_store_location: textOrPending_(store.address),
    check_date: textOrPending_(payload.date),
    check_time: checkTimeOrPending_(payload),
    inspector: textOrPending_(session.display_name),
    login_account: textOrPending_(session.account_id),
    role: roleLabel_(roleRaw),
    role_code: roleRaw || PENDING,
    morning_shift_count: String(counts.morning),
    evening_shift_count: String(counts.evening),
    notes_zh: preOpenNotesZh_(note),   // v100：中文原文直接存；英文／西文輸入時存中文翻譯（欄位本來就有，不用改 Mac）
    notes_original: note ? note.original : '',
    notes_language: note ? note.lang : '',
    notes_en: note ? note.en : '',
    signature: textOrPending_(signatureUrl),
    gps_lat: String(gpsOrPending_(payload.lat)), gps_lng: String(gpsOrPending_(payload.lng)), distance_m: String(gpsOrPending_(payload.distanceM)),
    location_method: locateMethod_(payload), store_source: storeSourceOrPending_(payload), pdf: '', test_flag: ''
  };
  for (var i = 0; i < PRE_OPEN_SECTIONS.length; i++) {
    var sec = PRE_OPEN_SECTIONS[i];
    var urls = [];
    var arr = photosOf_(payload, sec.id) || [];
    for (var k = 0; k < arr.length; k++) {
      var v = arr[k];
      if (v && typeof v === 'object') v = v.url || '';
      v = String(v == null ? '' : v).trim();
      if (/^https:\/\/drive\.google\.com\/file\/d\/[A-Za-z0-9_-]{10,}\/view$/.test(v) && urls.indexOf(v) < 0) urls.push(v);
    }
    for (var c = 0; c < sec.cols.length; c++) row[sec.cols[c]] = urls[c] || '';
  }
  var ordered = {};
  for (var p = 0; p < PRE_OPEN_PG_COLS.length; p++) { var key = PRE_OPEN_PG_COLS[p]; ordered[key] = row[key] == null ? '' : String(row[key]); }
  return ordered;
}

/**
 * 送出開店前檢查。驗證（伺服器強制，不信任前端）：工作階段、pre_open 權限、店別、日期、時間、簽名、8 項必拍照片（2/2/2/2/2/3/2/3 共 18 張）、早班／晚班人數 1–15 整數。
 * 今天注意事項選填，送出時翻成英文（原文保留）。寫 Mac PRE_OPEN_SUBMIT_PATH；不送主管通知；audit_request 由前端立刻補 sendPreOpenAuditRequest（不擋送出）。
 */
function submitPreOpenCheck_(token, payload) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return fail_('BUSY');
  try {
    var session = loadSession_(token);
    if (!session) return fail_('NO_SESSION');
    var denied = denyUnlessHomeItem_(session, PRE_OPEN_CHECK_TYPE);
    if (denied) return denied;
    if (!PRE_OPEN_STORAGE_READY) return fail_('PRE_OPEN_NOT_READY', PRE_OPEN_NOT_READY_MSG);
    payload = applyServerCheckClock_(payload || {});
    var store = findStore_(payload.storeId || payload.store);
    if (!store) return fail_('STORE_REQUIRED');
    var dateStr = String(payload.date || '').trim();
    if (!dateStr) return fail_('DATE_REQUIRED');
    var timeStr = checkTimeOrPending_(payload);
    if (timeStr === PENDING) return fail_('TIME_REQUIRED');
    var sig = String(session.signature_url || '').trim();
    if (!sig) return fail_('SIGNATURE_REQUIRED');
    var shortPhotos = missingPreOpenPhotos_(payload);
    if (shortPhotos.length) {
      var shortRes = fail_('PHOTOS_SHORT', photosShortMessage_(shortPhotos));
      shortRes.short = shortPhotos;
      return shortRes;
    }
    var counts = preOpenShiftCounts_(payload);
    if (!counts.ok) {
      var which = counts.field === 'morning' ? '早班人數 | Morning shift headcount | Personal del turno de la mañana' : '晚班人數 | Evening shift headcount | Personal del turno de la noche';
      return fail_('BAD_REQUEST', '請選擇' + which.split(' | ')[0] + '（1–15 的整數） | Please select ' + which.split(' | ')[1] + ' (whole number 1–15) | Seleccione ' + which.split(' | ')[2] + ' (entero 1–15)');
    }
    var note = bilingualNote_(payload.note);   // 沿用既有的雙語備註（中文／西文→英文；英文只存英文；原文保留）
    var row = buildPreOpenRow_(session, store, payload, sig, note, counts);
    var put = xlbMacCall_(PRE_OPEN_SUBMIT_PATH, { row: row, app_version: APP_VERSION });
    if (!put.ok) {   // 失敗就是失敗：顯示錯誤，什麼都不存
      var pf = xlbFail_(put, 'write');
      pf.error = '開店前檢查資料庫暫時連不上或拒絕寫入，這次沒有存任何資料，請稍後再試。 | The Pre-Opening Check database is unreachable or rejected the write; nothing was saved. Please try again later. | La base de datos de la revisión antes de abrir no responde o rechazó el registro; no se guardó nada. Intente más tarde.' + (put.serverError ? ' [' + put.serverError + ']' : '');
      return pf;
    }
    try {
      delete session.signature_url;
      delete session.signature_id;
      putSessionV109_(token, session);   // v109：TTL 由 putSessionV109_ 決定（一般 6 小時；有效測試權杖 180 秒）
    } catch (e3) {}
    return { ok: true, checkType: PRE_OPEN_CHECK_TYPE, submission_id: row.submission_id, row: parseInt(put.body.row_no, 10) || 0, storage: 'postgres',
      appVersion: APP_VERSION, note: note.text, duplicate: put.body.duplicate, auditDeferred: true };
  } catch (err) {
    Logger.log('submitPreOpenCheck_ error: %s', errMsg_(err));
    return fail_('SERVER_ERROR', errMsg_(err));
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}
// ===================== end v99 =====================

/** 檢視：最近的夜間檢查（v54：FEATURE_ROLES_V54.xlb_recent；非 owner 只看自己店）。回傳最新在前，最多 limit 筆。 */
function listXlbNightChecks(token, opts) {
  try {
    var session = loadSession_(token);
    if (!session) return fail_('NO_SESSION');
    var role = sessionRoleV54_(session);
    if (permLoadedV110_(session) ? !permWeightAllowsV110_(session, 'xlb_recent') : !featureAllowedV54_('xlb_recent', role)) return fail_('FORBIDDEN', '無權使用此功能');   // v110
    if (!permWeightAllowsV110_(session, 'xlb_recent')) return fail_('FORBIDDEN', '無權使用此功能');   // v110
    opts = opts || {};
    var limit = Math.max(1, Math.min(100, parseInt(opts.limit, 10) || 30));
    var homeStore = role === 'owner' ? null : (findStore_(session.storeId || resolveSessionStoreId_(session) || '') || null);
    var filterStore = findStore_(opts.storeId || '') || homeStore;
    // v83：只讀 Mac Postgres（最新在前）。
    var q = { limit: limit };
    if (filterStore) q.store_names = xlbStoreNames_(filterStore);
    var got = xlbPgList_(q);
    if (!got.ok) return xlbFail_(got.r, 'read');
    var t = got.table;
    var out = [];
    for (var i = 1; i < t.values.length && out.length < limit; i++) {
      var rec = {};
      for (var c = 0; c < t.headers.length; c++) {
        var h = String(t.headers[c] || '').trim();
        if (h) rec[h] = t.values[i][c];
      }
      out.push(rec);
    }
    return { ok: true, rows: out, storage: 'postgres' };
  } catch (err) {
    return fail_('SERVER_ERROR', errMsg_(err));
  }
}


// ----- v40-local：餐館 Audit 早晨／夜間清單（唯讀；不新增分頁、不改資料列）-----

function xlbNightNoteView_(note, original, en) {
  var n = String(note == null ? '' : note).trim();
  var o = String(original == null ? '' : original).trim();
  var e = String(en == null ? '' : en).trim();
  if (!n && !o && !e) {
    return { blank: true, label: '未填', original: '', en: '', text: '' };
  }
  return {
    blank: false,
    label: '',
    original: o || n,
    en: e,
    text: n || o
  };
}

/**
 * XLB 夜間檢查單區判決（Todd 2026-12-02）。
 * 合格：內容符合該區且現場乾淨。
 * 不合格：照片內容不是該區該拍的東西。
 * 待補：看不清楚，或內容對但現場不乾淨（留給人看，不定不合格）。不估算、不推論。
 * photoUsable === false（缺照片、模糊、太暗、看不出）一律待補。
 */
function xlbNightAreaVerdict_(contentMatches, siteClean, photoUsable) {
  if (photoUsable === false) return '待補';
  if (contentMatches === true && siteClean === true) return '合格';
  if (contentMatches === false && photoUsable !== false) return '不合格';
  return '待補';
}

/**
 * XLB 夜間檢查總分。100 分只平均分給已判定（合格／不合格）的區；待補不進分母、不計分。
 * 全部待補或沒有已判定區：分數空白，scoreText 為「待補」，不是 100。
 * 不合格扣該區一半。
 */
function xlbNightAuditScore_(verdicts) {
  var list = verdicts || [];
  var judged = [];
  var pending = 0;
  var i, v, each, sum, score;
  for (i = 0; i < list.length; i++) {
    v = String(list[i] == null ? '' : list[i]).trim();
    if (v === '合格' || v === '不合格') judged.push(v);
    else pending++;
  }
  if (!judged.length) {
    return { score: null, scoreText: '待補', judged: 0, pending: pending, pointsEach: null, totalAreas: list.length };
  }
  each = 100 / judged.length;
  sum = 0;
  for (i = 0; i < judged.length; i++) {
    sum += judged[i] === '合格' ? each : (each / 2);
  }
  score = Math.round(sum * 10) / 10;
  return {
    score: score,
    scoreText: String(score),
    judged: judged.length,
    pending: pending,
    pointsEach: Math.round(each * 100) / 100,
    totalAreas: list.length
  };
}

function lookupXlbNightForAudit_(parsed) {
  // v83：從 Mac Postgres 找（第N列＝row_no，或送出時間）。連不上 → 丟 XLB_DB_READ_UNAVAILABLE。
  var hit = xlbFindByReport_(parsed, false);
  if (!hit.r) return null;
  return xlbAuditRecFromTable_(hit.got.table, hit.r);
}

function attachAuditFlagsFromTab_(rows, tabName) {
  if (!rows || !rows.length) return;
  var pack;
  try { pack = readAuditTabValues_(tabName); } catch (err) {
    Logger.log('attachAuditFlagsFromTab_ %s: %s', tabName, errMsg_(err));
    return;
  }
  if (!pack || !pack.values || pack.values.length < 2) return;
  var idx = auditResultsColIndex_(pack.headers);
  if (idx.source < 0) return;
  var mapped = [];
  var sources = [];
  for (var r = 1; r < pack.values.length; r++) {
    var row = pack.values[r];
    if (auditRowEmpty_(row)) continue;
    var disp = pack.displays && pack.displays[r] ? pack.displays[r] : row;
    mapped.push(mapAuditResultRow_(row, disp, idx));
    sources.push(idx.source >= 0 ? String((disp[idx.source] != null ? disp[idx.source] : row[idx.source]) || '').trim() : '');
  }
  for (var i = 0; i < rows.length; i++) {
    var rec = rows[i];
    var group = [];
    for (var j = 0; j < mapped.length; j++) {
      if (auditSourceMatchesReport_(sources[j], rec.sheetRow, rec.submitted)) group.push(mapped[j]);
    }
    var classified = classifyAuditMappedRows_(group);
    rec.auditState = classified.state;
    rec.audited = isTerminalAuditState_(classified.state);
    rec.auditOverall = classified.overall || null;
    rec.auditPhotoCount = classified.itemCount || classified.photoCount || 0;
    rec.auditItemCount = rec.auditPhotoCount;
    applyBotVerdictV52_(rec, classified);
    applyAuditOutcomeV97_(rec, classified);   // v97
  }
}

function getXlbNightAuditList(token, store, startDate, endDate) {
  var session = loadSession_(token);
  if (!session) return fail_('NO_SESSION');
  var denied = denyUnlessHomeItem_(session, 'restaurant_audit');
  if (denied) return denied;
  denied = denyUnlessSupervisorAuditType_(session, 'xlb_night');
  if (denied) return denied;
  try {
    return { ok: true, results: readXlbNightAuditList_(store, startDate, endDate), tab: 'postgres', storage: 'postgres', missingAuditTab: false };
  } catch (err) {
    Logger.log('getXlbNightAuditList error: %s', errMsg_(err));
    if (/XLB_DB_/.test(errMsg_(err))) return fail_('XLB_DB_READ_UNAVAILABLE');
    return fail_('SERVER_ERROR', errMsg_(err));
  }
}

function auditTabExists_(tabName) {
  try {
    return !!readAuditTabValuesLegacy_(tabName);   // v90：Mac 舊列表存在
  } catch (err) {
    return false;
  }
}

function readXlbNightAuditList_(store, startDate, endDate) {
  var start = parseSheetDateYmd_(startDate);
  var end = parseSheetDateYmd_(endDate) || start;
  if (!start) return [];
  if (end < start) {
    var tmp = start;
    start = end;
    end = tmp;
  }
  // v83：只讀 Mac Postgres（送件＋稽核結果一次拿回）。連不上 → 丟 XLB_DB_READ_UNAVAILABLE。
  var got = xlbPgList_({ from: start, to: end, include_audits: true, limit: 500 });
  if (!got.ok) throw new Error('XLB_DB_READ_UNAVAILABLE');
  var values = got.table.values;
  var displays = got.table.displays;
  var rowNos = got.table.rowNos;
  var headers = values[0];
  var idx = {
    submitted: auditHeaderIndex_(headers, '送出時間'),
    store: auditHeaderIndex_(headers, '店名'),
    date: auditHeaderIndex_(headers, '日期'),
    inspector: auditHeaderIndex_(headers, '檢查人'),
    checkTime: auditHeaderIndex_(headers, '檢查時間'),
    note: auditHeaderIndex_(headers, '備註'),
    noteOriginal: auditHeaderIndex_(headers, '備註原文'),
    noteEn: auditHeaderIndex_(headers, '備註英文翻譯'),
    testFlag: auditHeaderIndex_(headers, '測試標記')
  };
  var storeKey = resolveListStoreKey_(store);
  var storeObj = null;
  if (storeKey && storeKey !== 'all' && storeKey !== '全部門市') {
    storeObj = findStore_(storeKey);
    if (!storeObj) storeObj = { id: storeKey, shortName: storeKey, name: storeKey };
  }
  var out = [];
  for (var r = 1; r < values.length; r++) {
    var row = values[r];
    if (auditRowEmpty_(row)) continue;
    var displayRow = displays[r] || row;
    var ymd = openingCheckRowDateYmd_(displayRow, idx) || openingCheckRowDateYmd_(row, idx);
    if (!ymd || ymd < start || ymd > end) continue;
    var storeVal = auditCellText_(row, idx.store);
    if (storeObj && !auditStoreMatches_(storeObj, storeVal)) continue;
    var submittedDisplay = '';
    if (idx.submitted >= 0) {
      submittedDisplay = String(displayRow[idx.submitted] == null ? '' : displayRow[idx.submitted]).trim();
      if (!submittedDisplay) submittedDisplay = formatAuditTime_(row[idx.submitted]);
    }
    var noteView = xlbNightNoteView_(
      auditCellText_(displayRow, idx.note),
      auditCellText_(displayRow, idx.noteOriginal),
      auditCellText_(displayRow, idx.noteEn)
    );
    out.push({
      checkKind: XLB_NIGHT_CHECK_TYPE,
      groupLabel: XLB_NIGHT_CHECK_NAME,
      sheetRow: rowNos[r],
      xlbSubmissionId: auditCellText_(row, 0),
      appVersion: auditCellText_(row, auditHeaderIndex_(headers, '版本')),
      storage: 'postgres',
      date: ymd,
      store: storeVal,
      inspector: auditCellText_(row, idx.inspector),
      checkTime: formatCheckTimeCell_(idx.checkTime >= 0 ? row[idx.checkTime] : ''),
      submitted: submittedDisplay,
      reportKey: makeAuditReportKey_(rowNos[r], submittedDisplay),
      anomalyCount: 0,
      anomalies: '',
      note: noteView.text,
      noteOriginal: noteView.original,
      noteEn: noteView.en,
      noteBlank: noteView.blank,
      noteLabel: noteView.label,
      photos: xlbNightPhotoLinksFromRow_(headers, displayRow),
      testFlag: auditCellText_(displayRow, idx.testFlag) || auditCellText_(row, idx.testFlag),
      isTest: (auditCellText_(displayRow, idx.testFlag) || auditCellText_(row, idx.testFlag)) === '測試'
    });
  }
  out.sort(compareAuditListNewestFirst_);
  xlbAttachAuditFlagsPg_(out, got.audits);
  return out;
}

function xlbNightPhotoLinksFromRow_(headers, displayRow) {
  var out = [];
  var seen = {};
  var photo1Url = '';
  var a, h, col, url, header, area;
  // First pass: remember 小籠包區照片1 so an old row (photo1 present, AC missing/empty) can be labelled 舊版無此照片.
  col = auditHeaderIndex_(headers, '小籠包區照片1');
  if (col >= 0) photo1Url = String(displayRow[col] == null ? '' : displayRow[col]).trim();
  for (a = 0; a < XLB_NIGHT_PHOTO_AREAS.length; a++) {
    area = XLB_NIGHT_PHOTO_AREAS[a];
    for (h = 0; h < area.headers.length; h++) {
      header = area.headers[h];
      if (seen[header]) continue;
      seen[header] = 1;
      col = auditHeaderIndex_(headers, header);
      url = col >= 0 ? String(displayRow[col] == null ? '' : displayRow[col]).trim() : '';
      var rec = {
        header: header,
        areaId: area.id,
        areaLabel: xlbAreaSectionLabel_(area, 'zh'),
        areaLabelEn: xlbAreaSectionLabel_(area, 'en'),
        areaLabelEs: xlbAreaSectionLabel_(area, 'es'),
        url: (url && url !== '待補') ? url : ''
      };
      if (!rec.url) {
        if (header === '小籠包區照片2' && col < 0) rec.missing = '舊版無此照片';
        else if (header === '小籠包區照片2' && (!url || url === '待補') && photo1Url && photo1Url !== '待補') rec.missing = '舊版無此照片';
        else rec.missing = '待補';
      }
      out.push(rec);
    }
  }
  return out;
}

function getNightlyClosingAuditList(token, store, startDate, endDate) {
  var session = loadSession_(token);
  if (!session) return fail_('NO_SESSION');
  var denied = denyUnlessHomeItem_(session, 'restaurant_audit');
  if (denied) return denied;
  denied = denyUnlessSupervisorAuditType_(session, 'evening');
  if (denied) return denied;
  try {
    return { ok: true, results: readNightlyClosingAuditList_(store, startDate, endDate), tab: CASH_AUDIT_TAB_NAME, missingAuditTab: !auditTabExists_(CASH_AUDIT_TAB_NAME) };
  } catch (err) {
    Logger.log('getNightlyClosingAuditList error: %s', errMsg_(err));
    return fail_('SERVER_ERROR', errMsg_(err));
  }
}

function readNightlyClosingAuditList_(store, startDate, endDate) {
  var start = parseSheetDateYmd_(startDate);
  var end = parseSheetDateYmd_(endDate) || start;
  if (!start) return [];
  if (end < start) {
    var tmp = start;
    start = end;
    end = tmp;
  }
  var sh = dailyPgSheet_('closing');   // v86：只讀 Mac Postgres（nightly_closing）
  if (!sh || sh.getLastRow() < 2) return [];
  var lastRow = sh.getLastRow();
  var lastCol = sh.getLastColumn();
  var dataRange = sh.getRange(1, 1, lastRow, lastCol);
  var values = dataRange.getValues();
  var displays = dataRange.getDisplayValues();
  wallClockMergeValues_(values, displays); // v58
  var headers = values[0];
  var idx = {
    submitted: nightlyHeaderIndex_(headers, '送出時間'),
    store: nightlyHeaderIndex_(headers, '店名'),
    date: nightlyHeaderIndex_(headers, '日期'),
    inspector: nightlyHeaderIndex_(headers, '檢查人'),
    over: auditHeaderIndex_(headers, '現金溢短')
  };
  if (idx.over < 0) idx.over = nightlyHeaderIndex_(headers, '現金溢短');
  var storeKey = resolveListStoreKey_(store);
  var storeObj = null;
  if (storeKey && storeKey !== 'all' && storeKey !== '全部門市') {
    storeObj = findStore_(storeKey);
    if (!storeObj) storeObj = { id: storeKey, shortName: storeKey, name: storeKey };
  }
  var out = [];
  for (var r = 1; r < values.length; r++) {
    var row = values[r];
    if (auditRowEmpty_(row)) continue;
    var displayRow = displays[r] || row;
    var ymd = openingCheckRowDateYmd_(displayRow, idx) || openingCheckRowDateYmd_(row, idx);
    if (!ymd || ymd < start || ymd > end) continue;
    var storeVal = auditCellText_(row, idx.store);
    if (storeObj && !auditStoreMatches_(storeObj, storeVal)) continue;
    var submittedDisplay = '';
    if (idx.submitted >= 0) {
      submittedDisplay = String(displayRow[idx.submitted] == null ? '' : displayRow[idx.submitted]).trim();
      if (!submittedDisplay) submittedDisplay = formatAuditTime_(row[idx.submitted]);
    }
    var over = idx.over >= 0 ? String(displayRow[idx.over] == null ? '' : displayRow[idx.over]).trim() : '';
    var checkTime = '';
    var tm = submittedDisplay.match(/(\d{1,2}:\d{2})(?::\d{2})?/);
    if (tm) checkTime = tm[1];
    out.push({
      checkKind: 'nightly_closing',
      groupLabel: '收店結帳',
      sheetRow: r + 1,
      date: ymd,
      store: storeVal,
      inspector: auditCellText_(row, idx.inspector),
      checkTime: checkTime,
      submitted: submittedDisplay,
      reportKey: makeAuditReportKey_(r + 1, submittedDisplay),
      anomalyCount: over && over !== '0' && over !== '0.00' && over !== '待補' ? 1 : 0,
      anomalies: over ? ('現金溢短：' + over) : '',
      triggerAudit: false
    });
  }
  out.sort(compareAuditListNewestFirst_);
  attachAuditFlagsFromTab_(out, CASH_AUDIT_TAB_NAME);
  return out;
}

// ----- v34f-local：檢查紀錄（唯讀；早上 opening_checks + 夜間 xlb_night_checks）-----
var CHECK_RECORDS_ITEM = 'check_records';
var CHECK_RECORDS_LIMIT_DEFAULT = 50;
var CHECK_RECORDS_LIMIT_MAX = 200;
var CHECK_RECORDS_DEFAULT_DAYS = 7;
var CHECK_RECORDS_NOTE_SUMMARY_LEN = 30;
var OPENING_CHECK_NAME = '前台早上例行檢查';
var CHECK_RECORDS_NIGHT_PHOTO_HEADERS = ['煮麵區照片1', '煮麵區照片2', '小籠包區照片1', '二槽水槽照片1', '出菜口照片1', '出菜口照片2', '小籠包區照片2'];

/** 只組 yyyy-MM-dd，不經過 Utilities.formatDate（測試 mock 會固定回傳同一天）。 */
function formatYmdParts_(y, m, d) {
  function pad(n) { return (n < 10 ? '0' : '') + n; }
  return y + '-' + pad(m) + '-' + pad(d);
}

function parseYmd_(val) {
  if (val instanceof Date && !isNaN(val.getTime())) {
    var ymd = formatDateInTz_(val, spreadsheetTimeZone_(), 'yyyy-MM-dd');
    if (ymd) return ymd;
    try { return Utilities.formatDate(val, spreadsheetTimeZone_(), 'yyyy-MM-dd'); } catch (e0) {}
    return formatYmdParts_(val.getUTCFullYear(), val.getUTCMonth() + 1, val.getUTCDate());
  }
  var s = String(val == null ? '' : val).trim();
  if (!s || s === PENDING) return '';
  var m = s.match(/(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) return formatYmdParts_(parseInt(m[1], 10), parseInt(m[2], 10), parseInt(m[3], 10));
  m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (m) return formatYmdParts_(parseInt(m[3], 10), parseInt(m[1], 10), parseInt(m[2], 10));
  return '';
}

function addDaysYmd_(ymd, days) {
  var p = parseYmd_(ymd);
  var m = p && p.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return '';
  var dt = new Date(Date.UTC(parseInt(m[1], 10), parseInt(m[2], 10) - 1, parseInt(m[3], 10) + days));
  return formatYmdParts_(dt.getUTCFullYear(), dt.getUTCMonth() + 1, dt.getUTCDate());
}

function checkRecordsDefaultRange_() {
  var to = chicagoNowParts_().date;
  return { from: addDaysYmd_(to, 1 - CHECK_RECORDS_DEFAULT_DAYS), to: to };
}

function checkRecordNoteSummary_(text) {
  var s = String(text == null ? '' : text).replace(/\s+/g, ' ').trim();
  if (!s) return '—';
  if (s.length <= CHECK_RECORDS_NOTE_SUMMARY_LEN) return s;
  return s.slice(0, CHECK_RECORDS_NOTE_SUMMARY_LEN) + '…';
}

function checkRecordPhotoFilled_(val) {
  var s = String(val == null ? '' : val).trim();
  return !!(s && s !== PENDING);
}

function checkRecordStoreText_(val) {
  if (val instanceof Date) return '';
  return String(val == null ? '' : val).trim();
}

function checkRecordStoreMatches_(storeVal, store) {
  if (!store) return true;
  var t = checkRecordStoreText_(storeVal);
  if (!t) return false;
  return t === store.id || t === store.shortName || t === store.name;
}

/**
 * 唯讀讀取分頁（依表頭名稱對應，不假設欄位位置）。
 * 不呼叫 ensure*、不補欄、不新增分頁、不寫入任何儲存格。缺分頁或沒有資料列時回傳空。
 */
function readCheckRecordsTab_(tabName) {
  if (tabName !== DB_TAB_NAME) throw new Error('V86_UNSUPPORTED_TAB');   // v86：只剩早上檢查用這裡，而且只讀 Mac Postgres
  var sh = dailyPgSheet_('opening');
  if (!sh || sh.getLastRow() < 2) return { headers: [], values: [] };
  var lastCol = Math.max(sh.getLastColumn(), 1);
  var headers = sh.getRange(1, 1, 1, lastCol).getValues()[0];
  var bodyRange = sh.getRange(2, 1, sh.getLastRow() - 1, lastCol);
  var values = bodyRange.getValues();
  wallClockMergeValues_(values, bodyRange.getDisplayValues()); // v58：日期／檢查時間／送出時間用顯示文字
  return { headers: headers, values: values };
}

function checkRecordSortKey_(rec) {
  return String(rec.date || '') + 'T' + String(rec.time || '') + '|' + String(rec.submittedAt || '');
}

/**
 * 檢查紀錄清單（唯讀）。opts: { type: 'morning'|'xlb_night', storeId, from, to, limit }
 * owner 可看全店或指定店；manager／supervisor 只能看自己的店（即使傳了別的 storeId）。
 * 日期預設為 America/Chicago 今天往回 7 天（含今天）。最新在前，預設 50 筆、最多 200 筆。
 */
function listCheckRecords(token, opts) {
  try {
    var session = loadSession_(token);
    if (!session) return fail_('NO_SESSION');
    var denied = denyUnlessHomeItem_(session, CHECK_RECORDS_ITEM);
    if (denied) return denied;
    opts = opts || {};
    var typeRaw = String(opts.type || opts.checkType || 'morning').trim();
    var type = typeRaw === 'night' || typeRaw === XLB_NIGHT_CHECK_TYPE ? XLB_NIGHT_CHECK_TYPE : 'morning';
    var def = checkRecordsDefaultRange_();
    var from = parseYmd_(opts.from) || def.from;
    var to = parseYmd_(opts.to) || def.to;
    if (from && to && from > to) { var tmp = from; from = to; to = tmp; }
    var limit = parseInt(opts.limit, 10);
    if (!isFinite(limit) || limit <= 0) limit = CHECK_RECORDS_LIMIT_DEFAULT;
    if (limit > CHECK_RECORDS_LIMIT_MAX) limit = CHECK_RECORDS_LIMIT_MAX;
    var role = sessionRoleV54_(session);
    var requested = findStore_(opts.storeId || opts.store || '');
    var homeStore = findStore_(session.storeId || resolveSessionStoreId_(session) || '');
    var filterStore = null;
    if (role === 'owner' || dcReqTest_()) {   // v70：有效 testToken → 可選店
      filterStore = requested || null;
    } else {
      if (!homeStore) return fail_('STORE_REQUIRED');
      filterStore = homeStore;
    }
    var tabName = type === XLB_NIGHT_CHECK_TYPE ? XLB_NIGHT_TAB_NAME : DB_TAB_NAME;
    var tab;
    if (type === XLB_NIGHT_CHECK_TYPE) {
      // v83：夜間檢查只讀 Mac Postgres；店別仍由下面原本的規則篩。
      var gotN = xlbPgList_({ from: from || undefined, to: to || undefined, limit: 500 });
      if (!gotN.ok) return xlbFail_(gotN.r, 'read');
      tab = { headers: gotN.table.headers, values: gotN.table.values.slice(1) };
    } else {
      tab = readCheckRecordsTab_(tabName);
    }
    var rows = [];
    var i, rec, ymd, timeStr, storeVal, submitted;
    for (i = 0; i < tab.values.length; i++) {
      var row = tab.values[i];
      var headers = tab.headers;
      ymd = parseYmd_(row[auditHeaderIndex_(headers, '日期')]);
      if (from && ymd && ymd < from) continue;
      if (to && ymd && ymd > to) continue;
      if (!ymd && (from || to)) continue;
      storeVal = checkRecordStoreText_(row[auditHeaderIndex_(headers, '店名')]);
      if (filterStore && !checkRecordStoreMatches_(storeVal, filterStore)) continue;
      timeStr = formatCheckTimeCell_(row[auditHeaderIndex_(headers, '檢查時間')]);
      submitted = auditCellText_(row, auditHeaderIndex_(headers, '送出時間'));
      rec = {
        store: storeVal,
        date: ymd,
        time: timeStr,
        inspector: auditCellText_(row, auditHeaderIndex_(headers, '檢查人')),
        checkType: type === XLB_NIGHT_CHECK_TYPE
          ? (auditCellText_(row, auditHeaderIndex_(headers, '檢查類型')) || XLB_NIGHT_CHECK_NAME)
          : OPENING_CHECK_NAME,
        submittedAt: submitted
      };
      if (type === XLB_NIGHT_CHECK_TYPE) {
        var photos = 0;
        for (var p = 0; p < CHECK_RECORDS_NIGHT_PHOTO_HEADERS.length; p++) {
          var pi = auditHeaderIndex_(headers, CHECK_RECORDS_NIGHT_PHOTO_HEADERS[p]);
          if (checkRecordPhotoFilled_(pi >= 0 ? row[pi] : '')) photos++;
        }
        rec.photoCount = photos;
        rec.photoNeed = CHECK_RECORDS_NIGHT_PHOTO_HEADERS.length;
        rec.noteSummary = checkRecordNoteSummary_(auditCellText_(row, auditHeaderIndex_(headers, '備註原文')));
      }
      rows.push(rec);
    }
    rows.sort(function (a, b) {
      var ka = checkRecordSortKey_(a);
      var kb = checkRecordSortKey_(b);
      if (ka < kb) return 1;
      if (ka > kb) return -1;
      return 0;
    });
    if (rows.length > limit) rows = rows.slice(0, limit);
    return {
      ok: true,
      type: type,
      from: from,
      to: to,
      storeId: filterStore ? filterStore.id : '',
      store: filterStore ? (filterStore.shortName || filterStore.name) : '',
      rows: rows
    };
  } catch (err) {
    return fail_('SERVER_ERROR', errMsg_(err));
  }
}


/**
 * v61：集合紀錄唯讀「集合報告」。依店別＋日期（America/Chicago 日曆日）找出
 *   日間檢查＝前台早上例行檢查（morning / opening_checks）
 *   夜間檢查＝小籠包廚房夜間衛生檢查（xlb_night）
 * 同一店、同一日若有多筆，取最新一筆（已由清單函式排序）。不寫入任何工作表、不加審核標記。
 * 權限與 listCheckRecords 相同。
 */
function getCollectionReport(token, opts) {
  try {
    var session = loadSession_(token);
    if (!session) return fail_('NO_SESSION');
    var denied = denyUnlessHomeItem_(session, CHECK_RECORDS_ITEM);
    if (denied) return denied;
    opts = opts || {};
    var date = parseYmd_(opts.date || opts.ymd || '');
    if (!date) return fail_('DATE_REQUIRED');
    var role = sessionRoleV54_(session);
    var requested = findStore_(opts.storeId || opts.store || '');
    var homeStore = findStore_(session.storeId || resolveSessionStoreId_(session) || '');
    var filterStore = null;
    if (role === 'owner' || dcReqTest_()) {   // v70：有效 testToken → 可選店
      filterStore = requested || null;
      if (!filterStore) return fail_('STORE_REQUIRED');
    } else {
      if (!homeStore) return fail_('STORE_REQUIRED');
      if (requested && requested.id !== homeStore.id) return fail_('FORBIDDEN', '只能查看自己門市的集合報告');
      filterStore = homeStore;
    }
    var sid = filterStore.id;
    if (sid !== 'plano' && sid !== 'lewisville' && sid !== 'fortworth') return fail_('STORE_REQUIRED');
    var dayRows = [];
    var nightRows = [];
    var nightError = '';   // v83
    try { dayRows = readOpeningCheckList_(sid, date, date) || []; } catch (eDay) {
      Logger.log('getCollectionReport day: %s', errMsg_(eDay));
      if (/DAILY_DB_/.test(errMsg_(eDay))) return fail_('DAILY_DB_READ_UNAVAILABLE');   // v86：早上檢查讀不到 Mac → 直接顯示，不當作「沒有資料」
      dayRows = [];
    }
    try { nightRows = readXlbNightAuditList_(sid, date, date) || []; } catch (eNight) {
      Logger.log('getCollectionReport night: %s', errMsg_(eNight));
      nightRows = [];
      if (/XLB_DB_/.test(errMsg_(eNight))) nightError = FRIENDLY_ERRORS.XLB_DB_READ_UNAVAILABLE;
    }
    var morning = dayRows.length ? dayRows[0] : null;
    var night = nightRows.length ? nightRows[0] : null;
    if (morning && !morning.checkKind) morning.checkKind = 'morning';
    if (night && !night.checkKind) night.checkKind = XLB_NIGHT_CHECK_TYPE;
    return {
      ok: true,
      nightError: nightError,
      date: date,
      storeId: filterStore.id,
      store: filterStore.shortName || filterStore.name,
      hasDay: !!morning,
      hasNight: !!night,
      empty: !morning && !night,
      morning: morning,
      night: night,
      wrote: false
    };
  } catch (err) {
    Logger.log('getCollectionReport error: %s', errMsg_(err));
    return fail_('SERVER_ERROR', errMsg_(err));
  }
}


// ----- 內部函式 -----

function getProp_(key) {
  var v = PropertiesService.getScriptProperties().getProperty(key);
  return v == null ? '' : String(v).trim();
}

function openingChecksHeaderLen_(sh) {
  var last = Math.max(sh.getLastColumn(), 1);
  var existing = sh.getRange(1, 1, 1, last).getValues()[0];
  var len = existing.length;
  while (len > 0 && String(existing[len - 1] || '') === '') len--;
  return len;
}

function ensureOpeningChecksHeaders_(sh) {
  var neededFull = DB_HEADERS.length;
  var neededV68 = DB_HEADERS_V68_LEN;
  var last = Math.max(sh.getLastColumn(), 1);
  var existing = sh.getRange(1, 1, 1, Math.max(last, neededFull)).getValues()[0];
  var len = existing.length;
  while (len > 0 && String(existing[len - 1] || '') === '') len--;
  for (var i = 0; i < len && i < neededFull; i++) {
    if (String(existing[i] || '') !== DB_HEADERS[i]) {
      throw new Error('opening_checks schema mismatch at column ' + (i + 1) + ' (found "' + existing[i] + '", expected "' + DB_HEADERS[i] + '")');
    }
  }
  // Version 68（到出菜口照片2）與 Version 69（再加煮麵區照片4-5）都接受。
  // 短於 v68 的舊表才補欄到 v68；不把 v69 多的兩欄自動加到 v68 表上。
  if (len < neededV68) {
    sh.getRange(1, len + 1, 1, neededV68 - len).setValues([DB_HEADERS.slice(len, neededV68)]);
    Logger.log('ensureOpeningChecksHeaders_ appended columns from %s: %s', len + 1, DB_HEADERS.slice(len, neededV68).join(','));
  }
}

function appendOpeningCheckRow_(sh, row) {
  var len = openingChecksHeaderLen_(sh);
  if (len > 0 && row.length > len) row = row.slice(0, len);
  sh.appendRow(row);
}

function photosFolder_() {
  var id = getProp_('PHOTO_FOLDER_ID') || PHOTO_FOLDER_ID_DEFAULT;
  var lastErr = '';
  if (id) {
    try {
      var folder = DriveApp.getFolderById(id);
      Logger.log('photosFolder_ using id=%s name=%s', id, folder.getName());
      return folder;
    } catch (e) {
      lastErr = 'PHOTO_FOLDER_ID (' + id + '): ' + errMsg_(e);
      Logger.log('photosFolder_ primary id failed: %s', lastErr);
    }
  }
  try {
    var parent = DriveApp.getFolderById(PHOTO_PARENT_FOLDER_ID);
    var it = parent.getFoldersByName('photos');
    if (it.hasNext()) return it.next();
    return parent.createFolder('photos');
  } catch (e2) {

    throw new Error('無法開啟照片資料夾。' + (lastErr ? lastErr + '；' : '') + errMsg_(e2));
  }
}

/**
 * 將照片／簽名寫入 photos/<店名>。先用預設資料夾 ID，失敗則在 photos 底下
 * 以店名精確尋找或建立子資料夾。店別未知時丟出清楚錯誤，不寫入 photos 根目錄。
 */
function storePhotosFolder_(store) {
  if (!store) throw new Error('未知店別，無法決定照片資料夾');
  return resolveStoreChildFolder_(photosFolder_(), store, STORE_PHOTO_FOLDER_IDS[store.id], 'photos');
}

function reportsFolder_() {
  var id = getProp_('REPORTS_FOLDER_ID') || REPORTS_FOLDER_ID_DEFAULT;
  var lastErr = '';
  if (id) {
    try {
      var folder = DriveApp.getFolderById(id);
      Logger.log('reportsFolder_ using id=%s name=%s', id, folder.getName());
      return folder;
    } catch (e) {
      lastErr = 'REPORTS_FOLDER_ID (' + id + '): ' + errMsg_(e);
      Logger.log('reportsFolder_ primary id failed: %s', lastErr);
    }
  }
  try {
    var parent = DriveApp.getFolderById(PHOTO_PARENT_FOLDER_ID);
    var it = parent.getFoldersByName('reports');
    if (it.hasNext()) return it.next();
    return parent.createFolder('reports');
  } catch (e2) {
    throw new Error('無法開啟報告資料夾。' + (lastErr ? lastErr + '；' : '') + errMsg_(e2));
  }
}

/**
 * 將 PDF 寫入 reports/<店名>。先用預設資料夾 ID，失敗則在 reports 底下
 * 以店名精確尋找或建立子資料夾。店別未知時丟出清楚錯誤，不寫入 reports 根目錄。
 */
function storeReportsFolder_(store) {
  if (!store) throw new Error('未知店別，無法決定報告資料夾');
  return resolveStoreChildFolder_(reportsFolder_(), store, STORE_REPORT_FOLDER_IDS[store.id], 'reports');
}

function resolveStoreChildFolder_(parent, store, defaultId, kind) {
  if (!store) throw new Error('未知店別，無法決定' + kind + '資料夾');
  var name = String(store.shortName || store.name || '').trim();
  if (!name) throw new Error('未知店別，無法決定' + kind + '資料夾');
  var id = String(defaultId || '').trim();
  if (id) {
    try {
      var byId = DriveApp.getFolderById(id);
      Logger.log('%s store folder by id=%s name=%s', kind, id, byId.getName());
      return byId;
    } catch (e) {
      Logger.log('%s default id failed (%s): %s', kind, id, errMsg_(e));
    }
  }
  var it = parent.getFoldersByName(name);
  if (it.hasNext()) {
    var found = it.next();
    Logger.log('%s store folder by name=%s id=%s', kind, name, found.getId());
    return found;
  }
  var created = parent.createFolder(name);
  Logger.log('%s store folder created name=%s id=%s', kind, name, created.getId());
  return created;
}

function reportPdfFileName_(dateStr, store) {
  var datePart = sanitizeDate_(dateStr) || Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  var storePart = String(store.shortName || store.name || 'store').replace(/[\\/:*?"<>|]+/g, '').trim() || 'store';
  return datePart + '_' + storePart + '_開店檢查.pdf';
}

/**
 * 產生開店檢查 PDF 並存到 reports/<店名>。
 * 檔名 <yyyy-MM-dd>_<店名>_開店檢查.pdf。同名舊檔不刪除、不覆寫，直接再建立一份。
 */
function saveOpeningCheckPdf_(session, store, payload, signatureUrl, submissionId) {
  payload = payload || {};
  if (!payload.submittedAt) payload.submittedAt = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
  var folder = storeReportsFolder_(store);
  var fname = reportPdfFileName_(payload && payload.date, store);
  var html = buildOpeningCheckPdfHtml_(session, store, payload, signatureUrl, submissionId);
  var pdf = Utilities.newBlob(html, 'text/html', 'report.html').getAs(MimeType.PDF).setName(fname);
  var file = folder.createFile(pdf);
  var out = {
    fileId: String(file.getId()),
    name: String(file.getName()),
    url: 'https://drive.google.com/file/d/' + file.getId() + '/view'
  };
  Logger.log('saveOpeningCheckPdf_ folder=%s id=%s file=%s', folder.getName(), folder.getId(), out.name);
  return out;
}

function htmlEsc_(s) {
  return String(s == null ? '' : s)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function buildOpeningCheckPdfHtml_(session, store, payload, signatureUrl, submissionId) {
  payload = payload || {};
  var items = payload.items || {};
  var notes = payload.notes || {};
  var photos = payload.photos || {};
  var anomalies = collectAnomalies_(items, notes);
  var dateStr = htmlEsc_(payload.date || '');
  var timeShow = checkTimeOrPending_(payload);
  if (timeShow !== PENDING) dateStr = dateStr + (dateStr ? ' ' : '') + htmlEsc_(timeShow);
  var submittedAt = htmlEsc_(payload.submittedAt || Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'));
  var storeSource = String(payload.storeSource || '').trim();
  var storeName = htmlEsc_(store.shortName || store.name || '') + (storeSource ? '（' + htmlEsc_(storeSource) + '）' : '');
  var who = htmlEsc_(session.display_name || session.account_id || '');
  var rows = [];

  function noteCell(id) {
    var n = String(notes[id] || '').trim();
    return n ? '<div class="note">備註：' + htmlEsc_(n) + '</div>' : '';
  }
  function ratingOf(id) {
    return itemRating_(items[id]);
  }
  function isChecked(id) {
    return isTruthy_(items[id] && items[id].checked);
  }
  function photoLinks(key) {
    var arr = photos[key] || [];
    var out = [];
    for (var i = 0; i < arr.length; i++) {
      var url = arr[i];
      if (url && typeof url === 'object') url = url.url || '';
      url = String(url || '').trim();
      if (!url) continue;
      out.push('<a href="' + htmlEsc_(url) + '">照片 ' + (out.length + 1) + '</a>');
    }
    if (!out.length) return '';
    return '<div class="photos">' + out.join('　') + '</div>';
  }
  function addRatingRow(num, label, id, valueText) {
    var rating = ratingOf(id);
    var bad = isBadRating_(rating);
    var rateHtml = rating
      ? '<div class="rate' + (bad ? ' bad' : '') + '">' + htmlEsc_(rating) + '</div>'
      : '<div class="rate">（未評分）</div>';
    if (valueText) rateHtml += '<div class="extra">' + htmlEsc_(valueText) + '</div>';
    rateHtml += photoLinks(id === 'restroom' ? 'restroom_log' : id);
    rows.push(
      '<tr class="' + (bad ? 'bad' : '') + '">' +
        '<td class="num">' + htmlEsc_(num) + '</td>' +
        '<td>' + htmlEsc_(label) + noteCell(id) + '</td>' +
        '<td class="res">' + rateHtml + '</td>' +
      '</tr>'
    );
  }
  function addCheckRow(num, label, id, valueText, badExtra) {
    var checked = isChecked(id);
    var bad = !checked || !!badExtra;
    var html = '<div class="rate' + (checked ? '' : ' bad') + '">' + (checked ? '✓' : '✗') + '</div>';
    if (valueText) html += '<div class="extra' + (badExtra ? ' bad' : '') + '">' + htmlEsc_(valueText) + '</div>';
    rows.push(
      '<tr class="' + (bad ? 'bad' : '') + '">' +
        '<td class="num">' + htmlEsc_(num) + '</td>' +
        '<td>' + htmlEsc_(label) + noteCell(id) + '</td>' +
        '<td class="res">' + html + '</td>' +
      '</tr>'
    );
  }
  function headcount(id) {
    var n = items[id] && items[id].count;
    n = parseInt(n, 10);
    return (isFinite(n) && n >= 0 ? String(n) : '0') + ' 人';
  }

  addRatingRow('1', '門口招牌、燈箱正常亮起', 'signage', '');
  addRatingRow('2', '玻璃門、入口乾淨無污漬', 'glass', '');
  addRatingRow('3', '點餐機、螢幕、讀卡機可正常開機', 'pos_boot', '');
  addRatingRow('4', 'POS、印表機連線正常、測試印單、電話是否能撥通', 'pos_print', '');
  var cashItem = items.cash_drawer || {};
  var cashRaw = cashItem.amount != null && String(cashItem.amount).trim() !== '' ? String(cashItem.amount).trim() : '';
  var cashN = cashRaw === '' ? NaN : Number(cashRaw);
  var cashLow = isFinite(cashN) && cashN < 200;
  var cashAmt = cashRaw !== '' && isFinite(cashN) ? '$' + cashRaw : '未填金額';
  addCheckRow('5', '錢箱有多少錢', 'cash_drawer', cashAmt + (cashLow ? '（金額低於 200）' : ''), cashLow || cashRaw === '');
  addRatingRow('6', '前台 Cashier 桌面檢查、打包，以及 To Go 置放區是否整齊', 'counter', '');
  addRatingRow('7', '可樂機的水與冰：機內的冰和冰桶的冰都已補好', 'soda_ice', '');
  addRatingRow('8', '廁所、馬桶、小便池、洗手台、地面是否清乾淨', 'restroom', '');
  addRatingRow('9', '桌面、桌椅、地是否乾淨', 'tables', '');
  addRatingRow('10', '地面已掃、已擦', 'floor_sweep_mop', '');
  addCheckRow('11', '前台服務生人數', 'servers', headcount('servers'), false);
  addCheckRow('12', 'Cashier 人數', 'cashier', headcount('cashier'), false);
  addCheckRow('13', 'Full run 人數', 'fullrun', headcount('fullrun'), false);
  addCheckRow('14', 'Bus girl 人數', 'busgirl', headcount('busgirl'), false);
  addCheckRow('15', '小籠包廚房人數', 'xlb_kitchen', headcount('xlb_kitchen'), false);
  addCheckRow('16', '後面炒菜廚房人數', 'stirfry_kitchen', headcount('stirfry_kitchen'), false);
  addRatingRow('17', '菜單和價目表完整且無破損', 'menu_board', '');
  function addPhotoOnlyRow(num, label, id, need) {
    var urls = photoLinks(id);
    var okCount = (urls.match(/<a /g) || []).length;
    var bad = okCount < need;
    rows.push(
      '<tr class="' + (bad ? 'bad' : '') + '">' +
        '<td class="num">' + htmlEsc_(num) + '</td>' +
        '<td>' + htmlEsc_(label) + '</td>' +
        '<td class="res"><div class="rate' + (bad ? ' bad' : '') + '">' + okCount + '/' + need + '</div>' + urls + '</td>' +
      '</tr>'
    );
  }
  // v34d-local：第 18–20 項（煮麵區／小籠包區、二槽水槽、出菜口）已移到小籠包廚房夜間衛生檢查，早上 PDF 只到第 17 項。

  var anomalyHtml = anomalies.count
    ? '<div class="anom">需注意項目（' + anomalies.count + '）：' + htmlEsc_(anomalies.list) + '</div>'
    : '<div class="ok">無異常項目</div>';

  var gpsHtml = '';
  var lat = payload.lat, lng = payload.lng;
  if (lat !== '' && lat != null && lng !== '' && lng != null && isFinite(Number(lat)) && isFinite(Number(lng))) {
    gpsHtml = '緯度：' + htmlEsc_(lat) + '　經度：' + htmlEsc_(lng);
    if (payload.distanceM !== '' && payload.distanceM != null && isFinite(Number(payload.distanceM))) {
      gpsHtml += '　距離店家：' + htmlEsc_(payload.distanceM) + ' 公尺';
    }
    gpsHtml += '　定位方式：' + htmlEsc_(locateMethod_(payload));
    if (payload.address) gpsHtml += '<br>地址：' + htmlEsc_(payload.address);
  }

  var sigData = String(payload.signatureDataUrl || '').trim();
  var sigHtml = '<div class="sig"><div>簽名</div>';
  if (sigData.indexOf('data:image/') === 0) {
    sigHtml += '<img class="sig-img" src="' + htmlEsc_(sigData) + '" alt="簽名">';
  }
  if (signatureUrl) {
    sigHtml += '<div class="sig-link"><a href="' + htmlEsc_(signatureUrl) + '">' + htmlEsc_(signatureUrl) + '</a></div>';
  } else if (!sigData) {
    sigHtml += '<div>（無簽名）</div>';
  }
  sigHtml += '</div>';

  return '<!DOCTYPE html><html><head><meta charset="UTF-8"><style>' +
    'body{font-family:"Noto Sans TC","Microsoft JhengHei",sans-serif;color:#153e67;font-size:11pt;margin:24px;}' +
    'h1{font-size:16pt;color:#1f4e79;margin:0 0 4px;}' +
    '.meta{margin:0 0 12px;line-height:1.5;}' +
    '.anom{background:#fdecea;color:#b71c1c;padding:8px 10px;border-radius:6px;margin:0 0 12px;}' +
    '.ok{color:#1b5e20;margin:0 0 12px;}' +
    'table{width:100%;border-collapse:collapse;}' +
    'th,td{border:1px solid #d5e0ea;padding:6px 8px;vertical-align:top;}' +
    'th{background:#1f4e79;color:#fff;text-align:left;}' +
    'td.num{width:36px;text-align:center;color:#4a6a8a;font-weight:700;}' +
    'td.res{width:150px;text-align:right;font-weight:700;}' +
    'tr.bad td{background:#fff5f5;color:#b71c1c;}' +
    'tr.parent td{background:#f7fafc;font-weight:700;}' +
    '.rate.bad{color:#b71c1c;}' +
    '.note{margin-top:4px;font-size:9.5pt;font-weight:400;color:#536579;white-space:pre-wrap;}' +
    '.extra{margin-top:3px;font-size:9.5pt;font-weight:700;}' +
    '.photos{margin-top:4px;font-size:9pt;font-weight:400;text-align:right;}' +
    '.photos a{color:#1f4e79;word-break:break-all;}' +
    '.sig{margin-top:16px;font-size:10pt;}' +
    '.sig-img{display:block;max-width:260px;height:auto;margin:8px 0;border:1px dashed #9bb6ce;background:#fff;}' +
    '.sig-link{font-size:9pt;word-break:break-all;}' +
    '</style></head><body>' +
    '<h1>五味鼎　前台早上例行檢查</h1>' +
    '<div class="meta">店別：' + storeName +
    '<br>檢查日期：' + dateStr +
    '<br>送出時間：' + submittedAt +
    '<br>檢查人：' + who +
    (submissionId ? '<br>送出編號：' + htmlEsc_(submissionId) : '') +
    (gpsHtml ? '<br>' + gpsHtml : '') +
    '</div>' + anomalyHtml +
    '<table><thead><tr><th>#</th><th>檢查項目</th><th>結果</th></tr></thead><tbody>' +
    rows.join('') + '</tbody></table>' +
    sigHtml +
    '</body></html>';
}

function parseMeta_(meta) {
  if (meta == null || meta === '') return {};
  if (typeof meta === 'string') {
    try { return JSON.parse(meta) || {}; } catch (e) { return {}; }
  }
  if (typeof meta === 'object') return meta;
  return {};
}

function describeDataUrl_(dataUrl) {
  if (dataUrl == null) return 'type=null';
  var t = typeof dataUrl;
  if (t !== 'string') return 'type=' + t;
  var prefix = dataUrl.slice(0, 40).replace(/\s+/g, ' ');
  return 'type=string len=' + dataUrl.length + ' prefix=' + prefix;
}

function blobFromDataUrl_(dataUrl, fallbackMime) {
  if (dataUrl == null) throw new Error('未收到照片資料');
  var s = String(dataUrl).replace(/\s+/g, '');
  if (!s) throw new Error('照片資料是空的');
  var mime = fallbackMime || 'image/jpeg';
  var b64 = '';
  var m = s.match(/^data:([^,]*),(.*)$/i);
  if (m) {
    var header = m[1] || '';
    var payload = m[2] || '';
    var headerMime = String(header.split(';')[0] || '').trim().toLowerCase();
    if (headerMime && /^image\//.test(headerMime) && headerMime.indexOf('google-apps') < 0) {
      mime = headerMime;
    }
    if (!/;base64/i.test(header) && !/^[A-Za-z0-9+/=]+$/.test(payload)) {
      throw new Error('無法辨識的 dataUrl（開頭：' + s.slice(0, 40) + '，長度 ' + s.length + '）');
    }
    b64 = payload;
  } else if (/^[A-Za-z0-9+/=]+$/.test(s) && s.length > 80) {
    b64 = s;
  } else {
    throw new Error('無法辨識的 dataUrl（開頭：' + s.slice(0, 40) + '，長度 ' + s.length + '）');
  }
  if (String(mime).toLowerCase().indexOf('google-apps') >= 0) {
    mime = fallbackMime || 'image/jpeg';
  }
  var pad = b64.length % 4;
  if (pad) b64 += '===='.substring(pad);
  try {
    var bytes = Utilities.base64Decode(b64);
    if (!bytes || !bytes.length) throw new Error('解碼後是空的（base64 長度 ' + b64.length + '）');
    return Utilities.newBlob(bytes, mime, String(mime).indexOf('png') >= 0 ? 'signature.png' : 'photo.jpg');
  } catch (e) {
    throw new Error('base64 解碼失敗：' + errMsg_(e) + '（長度 ' + b64.length + '）');
  }
}

function errMsg_(err) {
  if (err == null) return '';
  if (typeof err === 'string') return err;
  if (err.message) return String(err.message);
  try { return String(err); } catch (e) { return 'unknown error'; }
}

function logFail_(code, message, reason) {
  var out = fail_(code, message);
  out.reason = reason || out.error;
  Logger.log('FAIL %s error=%s reason=%s', code, out.error, out.reason);
  return out;
}

function sanitizeDate_(v) {
  var s = String(v || '').trim();
  return /^\d{4}-\d{2}-\d{2}$/.test(s) ? s : '';
}

function fileNamePart_(s) {
  var t = String(s || '').replace(/[^\w\u4e00-\u9fff\-]+/g, '');
  return t ? t.slice(0, 40) : 'x';
}

function verifyLoginUrl_() {
  return getProp_('VERIFY_LOGIN_URL') || VERIFY_LOGIN_URL_DEFAULT;
}

/**
 * ===== v81（Todd 12/9 4:12–4:14 PM CST 定案）：登入改用 Mac Postgres 存的帳號，核對在這裡做 =====
 * - 金鑰：Script Property DAILY_CHECK_PEPPER（Daily Check 自己的，和叫貨系統無關）。只在這個專案裡讀，
 *   不送出、不寫記錄、不存資料庫、不給 Mac。不存在或少於 32 字元 → 「登入金鑰尚未設定」，不改用別的方式。
 * - 雜湊：DC-HMAC-SHA256-CHAIN-v1：h0 = HMAC(金鑰, salt|密碼)，hi = HMAC(金鑰, h(i-1)|salt|i)，共 1151 次，hex 小寫。
 * - 流程：Mac /auth/lookup（拿 salt／hash／角色）→ 這裡雜湊 → 固定時間比對 → Mac /auth/result（記成功／失敗；5 次鎖 15 分鐘）。
 *   送到 Mac 的內容只有帳號與成功／失敗，從不含密碼。
 * - Script Property LOGIN_BACKEND：'mac'（預設）或 'order'（退回 v80 的叫貨系統核對；不用重新部署）。
 * - Mac 連不上 → 「登入伺服器暫時連不上，請稍後再試。」，不自動改問叫貨系統。
 * - 網址：LOGIN_MAC_URL（選用）→ 否則 MEETING_MAC_RECEIVER_URL；token：MEETING_MAC_RECEIVER_TOKEN。不看會議開關。
 */
var LOGIN_BACKEND_PROP = 'LOGIN_BACKEND';
var LOGIN_MAC_URL_PROP = 'LOGIN_MAC_URL';
var LOGIN_TIMING_PROP = 'LOGIN_TIMING';
var DC_LOGIN_KEY_PROP = 'DAILY_CHECK_PEPPER';
var DC_AUTH_ALGO = 'DC-HMAC-SHA256-CHAIN-v1';
var DC_AUTH_ITERATIONS = 1151;

function loginBackend_() {
  var v = String(getProp_(LOGIN_BACKEND_PROP) || '').trim().toLowerCase();
  return v === 'order' ? 'order' : 'mac';
}

function loginTimingOn_(opts) {
  if (opts && typeof opts === 'object' && opts.timing === true) return true;
  return /^(on|true|1|yes)$/i.test(String(getProp_(LOGIN_TIMING_PROP) || '').trim());
}

function verifyLoginBackend_(accountId, password, tm) {
  if (loginBackend_() === 'order') return verifyLoginRemote_(accountId, password);
  return verifyLoginMac_(accountId, password, tm);
}

/** 金鑰；沒有或太短 → ''。值絕不記錄、不回傳、不送出。 */
function dcLoginKey_() {
  var k = '';
  try { k = String(PropertiesService.getScriptProperties().getProperty(DC_LOGIN_KEY_PROP) || ''); } catch (e) { k = ''; }
  return k.length >= 32 ? k : '';
}

function dcHex_(bytes) {
  var out = '';
  for (var i = 0; i < bytes.length; i++) {
    var b = (bytes[i] + 256) % 256;
    out += (b < 16 ? '0' : '') + b.toString(16);
  }
  return out;
}

function dcHashPassword_(password, salt, iterations, key) {
  var h = dcHex_(Utilities.computeHmacSha256Signature(salt + '|' + password, key));
  for (var i = 1; i < iterations; i++) {
    h = dcHex_(Utilities.computeHmacSha256Signature(h + '|' + salt + '|' + i, key));
  }
  return h;
}

function dcSame_(a, b) {
  a = String(a || ''); b = String(b || '');
  var d = a.length ^ b.length;
  for (var i = 0; i < Math.max(a.length, b.length); i++) d |= (a.charCodeAt(i) || 0) ^ (b.charCodeAt(i) || 0);
  return d === 0;
}

function dcRandomHex_() {
  return Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
}

function loginMacConfig_() {
  var url = String(getProp_(LOGIN_MAC_URL_PROP) || getProp_(MEETING_MAC_URL_PROP) || '').trim().replace(/\/+$/, '');
  if (!url) return null;
  if (!(/^https:\/\/[^\s\/]+/i.test(url) || /^http:\/\/(127\.0\.0\.1|localhost)(:\d+)?(\/|$)/i.test(url))) return null;
  return { base: url, token: String(getProp_(MEETING_MAC_TOKEN_PROP) || '').trim() };
}

/** 呼叫 Mac 帳號端點。回 {ok:true, body} 或 {ok:false, error, http, serverError}。永遠不丟例外；錯誤文字遮掉 token。 */
function loginMacCall_(path, body, tm) {
  var cfg = loginMacConfig_();
  if (!cfg) return { ok: false, error: 'MAC_NOT_CONFIGURED' };
  if (tm) body.timing = true;
  try {
    var headers = {};
    if (cfg.token) headers['X-Receiver-Token'] = cfg.token;
    var resp = UrlFetchApp.fetch(cfg.base + path, { method: 'post', contentType: 'application/json', headers: headers,
      payload: JSON.stringify(body), muteHttpExceptions: true, followRedirects: true });
    var code = resp.getResponseCode();
    var out = null;
    try { out = JSON.parse(resp.getContentText()); } catch (eJ) { out = null; }
    var se = out && out.error ? String(out.error).slice(0, 40) : '';
    if (code === 429) return { ok: false, error: 'RATE_LIMITED', http: code, serverError: se };
    if (code === 200 && out && out.ok === true) return { ok: true, body: out };
    if (code === 200 && out && se === 'INVALID_TEXT') return { ok: false, error: 'INVALID_TEXT', http: code, serverError: se };
    Logger.log('login mac %s http=%s error=%s', path, code, se);
    return { ok: false, error: 'MAC_UNREACHABLE', http: code, serverError: se };
  } catch (err) {
    Logger.log('login mac %s exception: %s', path, meetingMacRedact_(errMsg_(err)).slice(0, 120));
    return { ok: false, error: 'MAC_UNREACHABLE' };
  }
}

/** 回傳和叫貨系統 verifyLogin 相同的格式 {ok, account:{account_id, display_name, role, must_change, store_id}} 或 {ok:false, error}。 */
function verifyLoginMac_(accountId, password, tm) {
  var key = dcLoginKey_();
  if (!key) return { ok: false, error: 'LOGIN_KEY_MISSING' };
  var t = Date.now();
  var lk = loginMacCall_('/auth/lookup', { account_id: accountId }, tm);
  if (tm) { tm.lookup_ms = Date.now() - t; if (lk.body && lk.body.timing) tm.mac_lookup_pg_ms = lk.body.timing.pg_ms; }
  if (!lk.ok) return { ok: false, error: lk.error };
  var a = lk.body.found ? lk.body.account : null;
  var usable = !!(a && a.active === true && a.password_algo === DC_AUTH_ALGO && /^[0-9a-f]{64}$/.test(String(a.password_hash || '')) && a.password_salt);
  if (usable && a.locked) return { ok: false, error: 'ACCOUNT_LOCKED' };
  var iters = usable ? Math.max(1000, Math.min(20000, Number(a.password_iterations) || DC_AUTH_ITERATIONS)) : DC_AUTH_ITERATIONS;
  t = Date.now();
  var h = dcHashPassword_(password, usable ? String(a.password_salt) : dcRandomHex_(), iters, key);   // 帳號不存在也算一次（時間一樣）
  if (tm) tm.hash_ms = Date.now() - t;
  if (!usable) return { ok: false, error: 'LOGIN_FAILED' };
  t = Date.now();
  var good = dcSame_(h, String(a.password_hash));
  if (tm) tm.compare_ms = Date.now() - t;
  h = null; key = null;
  t = Date.now();
  var rr = loginMacCall_('/auth/result', { account_id: String(a.account_id), success: good }, tm);
  if (tm) { tm.result_ms = Date.now() - t; if (rr.body && rr.body.timing) tm.mac_result_pg_ms = rr.body.timing.pg_ms; }
  if (!good) return { ok: false, error: (rr.ok && rr.body.locked) ? 'ACCOUNT_LOCKED' : 'LOGIN_FAILED' };
  if (!rr.ok) Logger.log('login result not recorded: %s', rr.error);   // 密碼正確但記錄失敗：仍讓他登入（只影響 last_login_at）
  return { ok: true, account: { account_id: String(a.account_id), display_name: String(a.display_name || ''), role: String(a.role || ''),
    must_change: a.must_change === true, store_id: String(a.store_id || ''),
    role_weight: (a.role_weight === undefined ? null : a.role_weight) } };   // v110b：dc_accounts.role_weight
}

/**
 * ===== v81 一次性：把 12 個帳號寫進 Mac Postgres（Todd 同意「(3) 搬帳號」後，由管理員在 Apps Script 編輯器手動執行 seedAccountsV81_）=====
 * - 只讀叫貨系統 WWD order DB 的 Accounts 分頁的 account_id／role／display_name／disabled／職稱 這幾欄（逐欄讀，不讀 salt／hash 欄）；
 *   絕不開 AccountPasswords 分頁。
 * - 帳號必須剛好是下面 12 個，否則不送。
 * - 每個帳號：新的隨機 salt（64 hex），初始密碼用 DAILY_CHECK_PEPPER 雜湊 1151 次後才送；送出的內容沒有明碼。
 * - Mac /auth/seed：剛好 12 筆、一個交易；成功一次後同一個 seed_id 再送會被拒絕（SEED_ALREADY_DONE）。
 * - 記錄檔只寫筆數與錯誤代碼。結尾有底線＝不能從網頁呼叫；也不在 dcApiMethods_ 白名單裡。
 */
var DC_SEED_ID = 'accounts_v81';
var DC_SEED_ORDER_DB_ID = '1RolQ66eesBqEKsAnRiS48ltgLC-fe5EcndXZh1sFBQE';
var DC_SEED_EXPECTED_IDS = ['manager', 'Todd', 'Judy', 'Sandy', 'Orlando', 'Jacob', 'Wendy', 'Nick', 'Lee', 'Zhang', 'Julio', 'Kevin'];
var DC_SEED_INITIAL_PASSWORD = 'wwd123456';   // Todd 12/9 定的共用初始密碼（全小寫）；只在這裡雜湊，不送出明碼

function seedAccountsV81_() {
  var out;
  try { out = seedAccountsV81Core_(); } catch (e) { out = { ok: false, error: 'SEED_EXCEPTION' }; }
  Logger.log('seedAccountsV81_: %s', JSON.stringify(out));
  return out;
}

function seedAccountsV81Core_() {
  var key = dcLoginKey_();
  if (!key) return { ok: false, error: 'LOGIN_KEY_MISSING' };
  var sh = SpreadsheetApp.openById(DC_SEED_ORDER_DB_ID).getSheetByName('Accounts');
  if (!sh) return { ok: false, error: 'ACCOUNTS_MISSING' };
  var lastRow = sh.getLastRow(), lastCol = sh.getLastColumn();
  if (lastRow < 2) return { ok: false, error: 'ACCOUNTS_EMPTY' };
  var hdr = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(function (h) { return String(h == null ? '' : h).trim(); });
  function col(name) { return hdr.indexOf(name) + 1; }
  var need = ['account_id', 'role', 'display_name', 'disabled'];
  for (var i = 0; i < need.length; i++) if (!col(need[i])) return { ok: false, error: 'ACCOUNTS_SCHEMA_MISMATCH' };
  var n = lastRow - 1;
  function read(name) { var c = col(name); return c ? sh.getRange(2, c, n, 1).getValues().map(function (r) { return r[0]; }) : []; }
  var ids = read('account_id'), roles = read('role'), names = read('display_name'), dis = read('disabled'), titles = read('職稱');
  var hasOwner = roles.some(function (r) { return String(r || '').trim().toLowerCase() === 'owner'; });
  var meta = [];
  for (var r = 0; r < n; r++) {
    var id = String(ids[r] == null ? '' : ids[r]).trim();
    if (!id) continue;
    var stored = String(roles[r] == null ? '' : roles[r]).trim();
    var role = (stored.toLowerCase() === 'manager' && !hasOwner) ? 'owner' : canonicalRoleV54_(stored);
    meta.push({ account_id: id, display_name: String(names[r] == null ? '' : names[r]).trim(), role: role,
      title: String((titles[r] == null ? '' : titles[r]) || '').trim() || null, store_id: null, disabled: isTruthy_(dis[r]), must_change: false });
  }
  var got = meta.map(function (m) { return m.account_id; });
  var missing = DC_SEED_EXPECTED_IDS.filter(function (x) { return got.indexOf(x) < 0; });
  var extra = got.filter(function (x) { return DC_SEED_EXPECTED_IDS.indexOf(x) < 0; });
  if (meta.length !== DC_SEED_EXPECTED_IDS.length || missing.length || extra.length) {
    return { ok: false, error: 'ACCOUNT_SET_MISMATCH', count: meta.length, missing: missing, extra: extra };
  }
  var rows = meta.map(function (m) {
    var salt = dcRandomHex_();
    m.password_algo = DC_AUTH_ALGO;
    m.password_salt = salt;
    m.password_iterations = DC_AUTH_ITERATIONS;
    m.password_hash = dcHashPassword_(DC_SEED_INITIAL_PASSWORD, salt, DC_AUTH_ITERATIONS, key);
    return m;
  });
  key = null;
  var res = loginMacCall_('/auth/seed', { seed_id: DC_SEED_ID, rows: rows }, null);
  var count = rows.length;
  rows = null; meta = null;
  if (!res.ok) return { ok: false, error: res.serverError || res.error, http: res.http || null, count: count };
  return { ok: true, count: count, seeded: Number(res.body.seeded) || 0 };
}

function verifyLoginRemote_(accountId, password) {
  var body = {
    action: 'verifyLogin',
    account_id: accountId,
    password: password
  };
  var res = UrlFetchApp.fetch(verifyLoginUrl_(), {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(body),
    followRedirects: true,
    muteHttpExceptions: true
  });
  var text = res.getContentText();
  try {
    return JSON.parse(text);
  } catch (e) {
    return { ok: false, error: 'SERVER_ERROR' };
  }
}

function mapRemoteFailure_(verified) {
  var code = 'SERVER_ERROR';
  var message = '';
  if (verified && typeof verified === 'object') {
    code = String(verified.error || 'SERVER_ERROR');
    message = String(verified.message || '').trim();
  }
  if (!FRIENDLY_ERRORS[code]) code = 'SERVER_ERROR';
  return fail_(code, message);
}

function fail_(code, message) {
  var dm = String(message == null ? '' : message).match(/\bDAILY_DB_(READ_UNAVAILABLE|UNAVAILABLE|NOT_CONFIGURED)\b/);   // v86：讀寫 Mac 失敗 → 固定的三語訊息
  if (dm && FRIENDLY_ERRORS['DAILY_DB_' + dm[1]]) { code = 'DAILY_DB_' + dm[1]; message = ''; }
  var mm = String(message == null ? '' : message).match(/\bMAC_DB_(READ_UNAVAILABLE|UNAVAILABLE)\b/);   // v90
  if (!dm && mm && FRIENDLY_ERRORS['MAC_DB_' + mm[1]]) { code = 'MAC_DB_' + mm[1]; message = ''; }
  var text = (message && String(message).trim()) || FRIENDLY_ERRORS[code] || FRIENDLY_ERRORS.SERVER_ERROR;
  return { ok: false, error: text, code: code };
}

function isTruthy_(v) {
  if (v === true || v === 1) return true;
  var s = String(v == null ? '' : v).trim().toLowerCase();
  return s === 'true' || s === 'yes' || s === 'y' || s === '1' || s === '是';
}

var RATING_VALUES = ['Excellent', 'Good', 'Normal', 'Bad', 'Failed'];

function itemRating_(item) {
  if (!item) return '';
  return String(item.rating == null ? '' : item.rating).trim();
}

function isBadRating_(rating) {
  var r = String(rating || '').trim();
  return r === 'Bad' || r === 'Failed';
}

function ratingOrPending_(item) {
  var r = itemRating_(item);
  return r ? r : PENDING;
}

function checkMark_(item) {
  return (item && isTruthy_(item.checked)) ? '✓' : PENDING;
}

var RATING_ITEM_IDS = ['signage', 'glass', 'pos_boot', 'pos_print', 'counter', 'soda_ice', 'restroom', 'tables', 'floor_sweep_mop', 'menu_board'];

/** 照片連結需是本系統上傳後回傳的 Drive 檢視連結；重複的連結只算一張。 */
function validRequiredPhotoCount_(arr) {
  var seen = {};
  var n = 0;
  arr = arr || [];
  for (var i = 0; i < arr.length; i++) {
    var v = arr[i];
    if (v && typeof v === 'object') v = v.url || '';
    var url = String(v == null ? '' : v).trim();
    if (!/^https:\/\/drive\.google\.com\/file\/d\/[A-Za-z0-9_-]{10,}\/view$/.test(url)) continue;
    if (seen[url]) continue;
    seen[url] = true;
    n++;
  }
  return n;
}

/** 回傳張數不足的必拍項：[{id, label, need, have}]；空陣列表示全部達標。 */
function missingRequiredPhotos_(payload) {
  var out = [];
  for (var i = 0; i < REQUIRED_PHOTO_ITEMS.length; i++) {
    var def = REQUIRED_PHOTO_ITEMS[i];
    var have = validRequiredPhotoCount_(photosOf_(payload, def.id));
    if (have < def.need) out.push({ id: def.id, label: def.label, labelEn: def.labelEn, labelEs: def.labelEs, need: def.need, have: have });
  }
  return out;
}

function validateOpeningCheckPayload_(payload) {
  payload = payload || {};
  var items = payload.items || {};
  var notes = payload.notes || {};
  var missing = [];
  for (var i = 0; i < RATING_ITEM_IDS.length; i++) {
    if (!itemRating_(items[RATING_ITEM_IDS[i]])) missing.push(RATING_ITEM_IDS[i]);
  }
  if (missing.length) return '請先完成評分';
  var cash = items.cash_drawer || {};
  var raw = cash.amount == null ? '' : String(cash.amount).trim();
  var n = raw === '' ? NaN : Number(raw);
  if (raw === '' || !isFinite(n) || n < 0) return '請填寫錢箱金額';
  if (n < 200 && !String(notes.cash_drawer || '').trim()) return '金額低於 200，請先填寫備註';
  if (!isTruthy_(cash.checked)) return '請勾選錢箱檢查項';
  return '';
}

function countOrPending_(item) {
  if (!item || item.count === '' || item.count == null) return PENDING;
  var n = parseInt(item.count, 10);
  return isFinite(n) && n >= 0 ? n : PENDING;
}

function moneyOrPending_(item) {
  if (!item || item.amount === '' || item.amount == null) return PENDING;
  var n = Number(item.amount);
  return isFinite(n) ? n : PENDING;
}

function gpsOrPending_(v) {
  if (v === '' || v == null) return PENDING;
  var n = Number(v);
  return isFinite(n) ? n : PENDING;
}

function noteOrEmpty_(v) {
  var s = String(v == null ? '' : v).trim();
  return s;
}

function textOrPending_(v) {
  var s = v == null ? '' : String(v).trim();
  return s ? s : PENDING;
}

function photoOrPending_(arr, idx) {
  if (!arr || arr.length <= idx) return PENDING;
  var v = arr[idx];
  if (v && typeof v === 'object') v = v.url || v.fileId || '';
  var s = String(v == null ? '' : v).trim();
  return s ? s : PENDING;
}

function photoOrEmpty_(arr, idx) {
  var v = photoOrPending_(arr, idx);
  return v === PENDING ? '' : v;
}

function firstPhotoEntry_(v) {
  if (v && Object.prototype.toString.call(v) === '[object Array]') {
    for (var i = 0; i < v.length; i++) {
      var x = v[i];
      if (x && typeof x === 'object') x = x.url || x.fileId || '';
      if (String(x == null ? '' : x).trim()) return v[i];
    }
    return '';
  }
  return v == null ? '' : v;
}

/** v42：新表單可能分開送 xlb_area_1／xlb_area_2；舊快取頁面仍送合併的 xlb_area 陣列（2 張）。兩種都要讀到 N／AC。 */
function xlbAreaPhotos_(photos) {
  photos = photos || {};
  var combined = photos.xlb_area;
  if (Object.prototype.toString.call(combined) !== '[object Array]') combined = combined ? [combined] : [];
  var a = firstPhotoEntry_(photos.xlb_area_1);
  if (a === '' || a == null) a = firstPhotoEntry_(photos['小籠包區照片1']);
  if (a === '' || a == null) a = combined.length > 0 ? combined[0] : '';
  var b = firstPhotoEntry_(photos.xlb_area_2);
  if (b === '' || b == null) b = firstPhotoEntry_(photos['小籠包區照片2']);
  if (b === '' || b == null) b = combined.length > 1 ? combined[1] : '';
  return [a, b];
}

function photosOf_(payload, key) {
  var photos = (payload && payload.photos) || {};
  if (key === 'xlb_area') return xlbAreaPhotos_(photos);
  return photos[key] || [];
}

/** v54：試算表「角色」欄寫職稱（老闆／經理／supervisor／員工），「角色代碼」欄寫 v54 角色代碼。 */
function roleLabel_(role) {
  if (String(role == null ? '' : role).trim() === '') return PENDING;
  return titleForRoleV54_(role);
}

function locateMethod_(payload) {
  var lat = Number(payload && payload.lat);
  var lng = Number(payload && payload.lng);
  if (isFinite(lat) && isFinite(lng)) return 'GPS';
  return '手動';
}

function collectAnomalies_(items, notes) {
  items = items || {};
  notes = notes || {};
  var bad = [];
  var other = [];
  for (var i = 0; i < ANOMALY_DEFS.length; i++) {
    var def = ANOMALY_DEFS[i];
    if (def.id === 'cash_drawer') continue;
    var rating = itemRating_(items[def.id]);
    if (isBadRating_(rating)) bad.push(def.label + '（' + rating + '）');
  }
  var cash = items.cash_drawer || {};
  var raw = cash.amount == null ? '' : String(cash.amount).trim();
  var n = raw === '' ? NaN : Number(raw);
  if (isFinite(n) && n < 200) other.push('錢箱（金額低於 200）');
  if (!isTruthy_(cash.checked)) other.push('錢箱');
  var counts = [
    { id: 'servers', label: '前台服務生人數' },
    { id: 'cashier', label: 'Cashier人數' },
    { id: 'fullrun', label: 'Full run人數' },
    { id: 'busgirl', label: 'Bus girl人數' },
    { id: 'xlb_kitchen', label: '小籠包廚房人數' },
    { id: 'stirfry_kitchen', label: '後面炒菜廚房人數' }
  ];
  for (var c = 0; c < counts.length; c++) {
    if (!isTruthy_(items[counts[c].id] && items[counts[c].id].checked)) other.push(counts[c].label);
  }
  var names = bad.concat(other);
  return {
    list: names.length ? names.join('、') : '無',
    count: names.length
  };
}

function buildOpeningCheckRow_(session, store, payload, signatureUrl) {
  var items = (payload && payload.items) || {};
  var notesIn = (payload && payload.notes) || {};
  var anomalies = collectAnomalies_(items, notesIn);
  var roleRaw = sessionRoleV54_(session);
  var row = [
    Utilities.getUuid(),
    Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'),
    textOrPending_(store.shortName || store.name),
    textOrPending_(store.address),
    textOrPending_(payload.date),
    textOrPending_(session.display_name),
    textOrPending_(session.account_id),
    roleLabel_(roleRaw),
    roleRaw || PENDING,
    anomalies.list,
    anomalies.count,
    ratingOrPending_(items.signage),
    ratingOrPending_(items.glass),
    ratingOrPending_(items.pos_boot),
    checkMark_(items.cash_drawer),
    moneyOrPending_(items.cash_drawer),
    ratingOrPending_(items.pos_print),
    ratingOrPending_(items.counter),
    ratingOrPending_(items.soda_ice),
    ratingOrPending_(items.restroom),
    photoOrPending_(photosOf_(payload, 'restroom_log'), 0),
    ratingOrPending_(items.tables),
    photoOrPending_(photosOf_(payload, 'tables'), 0),
    photoOrPending_(photosOf_(payload, 'tables'), 1),
    photoOrPending_(photosOf_(payload, 'tables'), 2),
    '',
    '',
    '',
    '',
    '',
    '',
    '',
    '',
    countOrPending_(items.servers),
    countOrPending_(items.cashier),
    countOrPending_(items.fullrun),
    countOrPending_(items.busgirl),
    countOrPending_(items.xlb_kitchen),
    countOrPending_(items.stirfry_kitchen),
    gpsOrPending_(payload.lat),
    gpsOrPending_(payload.lng),
    gpsOrPending_(payload.distanceM),
    locateMethod_(payload),
    textOrPending_(signatureUrl)
  ];
  var notes = (payload && payload.notes) || {};
  for (var ni = 0; ni < NOTE_COLUMNS.length; ni++) {
    row.push(noteOrEmpty_(notes[NOTE_COLUMNS[ni].id]));
  }
  for (var ri = 0; ri < COUNT_RATING_COLUMNS.length; ri++) {
    row.push('');
  }
  row.push(storeSourceOrPending_(payload));
  row.push(checkTimeOrPending_(payload));
  row.push(ratingOrPending_(items.menu_board));
  row.push(photoOrPending_(photosOf_(payload, 'menu_board'), 0));
  row.push(noteOrEmpty_(notes.menu_board));
  row.push(ratingOrPending_(items.floor_sweep_mop));
  row.push(noteOrEmpty_(notes.floor_sweep_mop));
  row.push(photoOrPending_(photosOf_(payload, 'floor_sweep_mop'), 0));
  row.push(photoOrPending_(photosOf_(payload, 'floor_sweep_mop'), 1));
  row.push(photoOrPending_(photosOf_(payload, 'floor_sweep_mop'), 2));
  // v34c 欄位對應（不刪不改順序）：小籠包區只寫第 1 欄；煮麵區寫主餐區照片1-2；二槽水槽寫洗手槽欄；出菜口寫回出菜口照片1-2。其餘留空。
  // v34d-local：這些照片已移到夜間頁（xlb_night_checks）。新版早上頁不送，欄位留空；
  // 舊版快取頁面若仍送來照片，照樣寫進原欄位（不丟資料）。欄位不刪不改順序。
  row.push(photoOrEmpty_(photosOf_(payload, 'xlb_area'), 0));
  row.push('');
  row.push('');
  row.push(photoOrEmpty_(photosOf_(payload, 'main_area'), 0));
  row.push(photoOrEmpty_(photosOf_(payload, 'main_area'), 1));
  row.push('');
  row.push(photoOrEmpty_(photosOf_(payload, 'sink_2comp'), 0));
  row.push(photoOrEmpty_(photosOf_(payload, 'pass_window'), 0));
  row.push(photoOrEmpty_(photosOf_(payload, 'pass_window'), 1));
  row.push('');
  row.push('');
  return row;
}

function checkTimeOrPending_(payload) {
  var s = String((payload && (payload.checkTime || payload.time)) || '').trim();
  var m = s.match(/^(\d{1,2}):(\d{2})(?::\d{2})?$/);
  if (!m) return PENDING;
  var hh = parseInt(m[1], 10);
  var mm = parseInt(m[2], 10);
  if (!isFinite(hh) || !isFinite(mm) || hh < 0 || hh > 23 || mm < 0 || mm > 59) return PENDING;
  return (hh < 10 ? '0' : '') + hh + ':' + (mm < 10 ? '0' : '') + mm;
}

function storeSourceOrPending_(payload) {
  var s = String((payload && payload.storeSource) || '').trim();
  if (s === 'GPS 定位' || s === '選單選擇') return s;
  return PENDING;
}


/**
 * 清單讀取的店別參數：接受店別 id／名稱字串，或 STORES 物件。
 * 不可對物件做 String(store)，會得到 "[object Object]"，findStore_ 對不到，所有列都會被濾掉。
 */
function resolveListStoreKey_(store) {
  if (store && typeof store === 'object') {
    var fromObj = String(store.id || store.shortName || store.name || '').trim();
    if (fromObj) return fromObj;
  }
  return String(store == null ? '' : store).trim();
}

function findStore_(idOrName) {
  var key = String(idOrName || '').trim();
  if (!key) return null;
  for (var i = 0; i < STORES.length; i++) {
    var s = STORES[i];
    if (s.id === key || s.name === key || s.shortName === key) return s;
  }
  return null;
}

function makeSessionToken_() {
  var raw = Utilities.getUuid() + Utilities.getUuid();
  return sha256Hex_(raw);
}

function sha256Hex_(msg) {
  return toHex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, msg));
}

function toHex_(bytes) {
  var out = '';
  for (var i = 0; i < bytes.length; i++) {
    var v = bytes[i];
    if (v < 0) v += 256;
    var h = v.toString(16);
    if (h.length < 2) h = '0' + h;
    out += h;
  }
  return out;
}

function sessionCacheKey_(token) {
  return 'wwd_session_' + sha256Hex_(String(token || ''));
}

// ===== v109（Todd 12/15 電話）：滑動式登入期限＋測試模式短期限 =====
// 一般：每次伺服器確認登入成功，就把 6 小時（SESSION_TTL_SECONDS）重新計算 → 閒置 6 小時才過期（原本是登入後 6 小時）。
// 測試模式：這一次請求帶「有效」testToken（dcApiHandle_ 用 verifyDcTestToken_ 驗證後設定 DC_REQ_TEST_；不採信前端旗標、不看密碼），
//   就把工作階段標成 test_ttl:true、期限 180 秒；標過的工作階段之後每次延長也只給 180 秒，直到重新一般登入（新的工作階段沒有標記）。
var TEST_SESSION_TTL_SECONDS = 180;
function sessionTtlV109_(session) {
  return (dcReqTest_() || (session && session.test_ttl === true)) ? TEST_SESSION_TTL_SECONDS : SESSION_TTL_SECONDS;
}
/** 寫入工作階段（登入、簽名、送出後清簽名）。寫入失敗照舊往外丟（呼叫端原本怎麼處理就怎麼處理）。 */
function putSessionV109_(token, session) {
  if (dcReqTest_() && session && typeof session === 'object') session.test_ttl = true;
  CacheService.getScriptCache().put(sessionCacheKey_(token), JSON.stringify(session), sessionTtlV109_(session));
}

function loadSession_(token) {
  if (!token) return null;
  var cache = CacheService.getScriptCache();
  var key = sessionCacheKey_(token);
  var raw = cache.get(key);
  if (!raw) return null;
  var session;
  try { session = JSON.parse(raw); } catch (e) { return null; }
  if (!session || typeof session !== 'object') return null;
  // v109：滑動期限。寫回的是快取裡原本的內容（raw；只有第一次帶有效測試權杖時多加 test_ttl:true），
  // 不寫下面重算的 role／title／accountCode。寫入失敗不影響這次請求。
  try {
    var keepRaw = raw;
    if (dcReqTest_() && session.test_ttl !== true) { session.test_ttl = true; keepRaw = JSON.stringify(session); }
    cache.put(key, keepRaw, sessionTtlV109_(session));
  } catch (eTtl) {}
  // v54：v53 以前發出的工作階段可能是舊角色（supervisor／user）；一律換成 v54 角色代碼。
  session.role = canonicalRoleV54_(session.role);
  session.title = titleForRoleV54_(session.role);
  session.accountCode = accountCodeV98_(session);   // v98：每次都由伺服器端工作階段的角色重算，不收前端傳來的值
  return session;
}

var AUDIT_RESULTS_TAB_NAME = 'audit_results';
var AUDIT_RESULTS_LIMIT_DEFAULT = 50;

/**
 * 讀取 Audit Bot 寫入的 audit_results（唯讀）。
 * 成功：{ok:true, results:[{auditTime, store, sourceRef, inspector, item, managerRating, photoUrl, auditResult, reason, photoText}]}
 * 無工作階段：{ok:false, code:'NO_SESSION', ...}
 * 分頁不存在、無資料或讀取失敗：results 為 []（介面顯示「尚無稽核結果」）。
 * 絕不寫入試算表、不建立分頁、不改標題列。
 */
function getAuditResults(token, store, limit) {
  var session = loadSession_(token);
  if (!session) return fail_('NO_SESSION');
  var denied = denyUnlessHomeItem_(session, 'audit_results');
  if (denied) return denied;
  try {
    return {
      ok: true,
      results: readAuditResultRows_(store, limit),
      submissions: readOpeningCheckVerdictList_(store, limit)
    };
  } catch (err) {
    Logger.log('getAuditResults error: %s', errMsg_(err));
    if (/DAILY_DB_/.test(errMsg_(err))) return fail_('DAILY_DB_READ_UNAVAILABLE');   // v86
    return { ok: true, results: [], submissions: [] };
  }
}

function readAuditResultRows_(store, limit) {
  limit = parseInt(limit, 10);
  if (!isFinite(limit) || limit <= 0) limit = AUDIT_RESULTS_LIMIT_DEFAULT;
  if (limit > 200) limit = 200;

  var pack = readAuditTabValues_(AUDIT_RESULTS_TAB_NAME);   // v89：Mac＋試算表舊列（唯讀）
  if (!pack || !pack.values || pack.values.length < 2) return [];
  var values = pack.values.map(function (x) { return x.slice(); });
  wallClockMergeValues_(values, pack.displays); // v58

  var headers = values[0];
  var idx = {
    time: auditHeaderIndex_(headers, '稽核時間'),
    store: auditHeaderIndex_(headers, '店'),
    source: auditHeaderIndex_(headers, '原始列號或送出時間'),
    inspector: auditHeaderIndex_(headers, '檢查人'),
    item: auditHeaderIndex_(headers, '項目'),
    manager: auditHeaderIndex_(headers, '主管評分'),
    photo: auditHeaderIndex_(headers, '照片連結'),
    result: auditHeaderIndex_(headers, '稽核結果'),
    reason: auditHeaderIndex_(headers, '理由'),
    ocr: auditHeaderIndex_(headers, '照片中讀到的文字'),
    maxScore: auditHeaderIndex_(headers, '項目滿分'),
    score: auditHeaderIndex_(headers, '得分'),
    resultEn: auditHeaderIndex_(headers, 'audit_result_en'),   // v104
    resultEs: auditHeaderIndex_(headers, 'audit_result_es'),
    reasonEn: auditHeaderIndex_(headers, 'reason_en'),
    reasonEs: auditHeaderIndex_(headers, 'reason_es')
  };
  if (idx.store < 0) idx.store = auditHeaderIndex_(headers, '店名');

  var storeObj = findStore_(store);
  var out = [];
  for (var r = 1; r < values.length; r++) {
    var row = values[r];
    if (auditRowEmpty_(row)) continue;
    if (isOverallAuditItem_(auditCellText_(row, idx.item))) continue;
    var storeVal = auditCellText_(row, idx.store);
    if (storeObj && !auditStoreMatches_(storeObj, storeVal)) continue;
    out.push({
      auditTime: formatAuditTime_(idx.time >= 0 ? row[idx.time] : ''),
      auditTimeMs: auditTimeMs_(idx.time >= 0 ? row[idx.time] : ''),
      store: storeVal,
      sourceRef: formatAuditTime_(idx.source >= 0 ? row[idx.source] : ''),
      inspector: auditCellText_(row, idx.inspector),
      item: auditCellText_(row, idx.item),
      managerRating: auditCellText_(row, idx.manager),
      photoUrl: auditCellText_(row, idx.photo),
      auditResult: auditCellText_(row, idx.result),
      reason: auditCellText_(row, idx.reason),
      auditResultEn: auditI18nText_(auditCellText_(row, idx.resultEn)),   // v104（auditCellText_ 對 -1 回空字串；佔位字也當空）
      auditResultEs: auditI18nText_(auditCellText_(row, idx.resultEs)),
      reasonEn: auditI18nText_(auditCellText_(row, idx.reasonEn)),
      reasonEs: auditI18nText_(auditCellText_(row, idx.reasonEs)),
      photoText: auditCellText_(row, idx.ocr),
      maxScore: auditScoreField_(row, row, idx.maxScore != null ? idx.maxScore : auditHeaderIndex_(headers, '項目滿分')).value,
      maxScoreText: auditScoreField_(row, row, idx.maxScore != null ? idx.maxScore : auditHeaderIndex_(headers, '項目滿分')).text,
      score: auditScoreField_(row, row, idx.score != null ? idx.score : auditHeaderIndex_(headers, '得分')).value,
      scoreText: auditScoreField_(row, row, idx.score != null ? idx.score : auditHeaderIndex_(headers, '得分')).text,
      flaggedPending: String(auditCellText_(row, idx.result) || '').trim() === '待人確認',
      rowIndex: r + 1
    });
  }

  out.sort(function(a, b) {
    var da = a.auditTimeMs || 0;
    var db = b.auditTimeMs || 0;
    if (db !== da) return db - da;
    return (b.rowIndex || 0) - (a.rowIndex || 0);
  });
  if (out.length > limit) out = out.slice(0, limit);
  for (var i = 0; i < out.length; i++) {
    delete out[i].auditTimeMs;
    delete out[i].rowIndex;
  }
  return out;
}

function auditHeaderIndex_(headers, name) {
  var want = String(name || '').trim();
  if (!want || !headers) return -1;
  for (var i = 0; i < headers.length; i++) {
    if (String(headers[i] || '').trim() === want) return i;
  }
  return -1;
}

function auditCellText_(row, idx) {
  if (idx == null || idx < 0 || !row) return '';
  var v = row[idx];
  if (v instanceof Date && !isNaN(v.getTime())) return formatAuditTime_(v);
  return String(v == null ? '' : v).trim();
}

function auditRowEmpty_(row) {
  if (!row) return true;
  for (var i = 0; i < row.length; i++) {
    var v = row[i];
    if (v instanceof Date && !isNaN(v.getTime())) return false;
    if (String(v == null ? '' : v).trim()) return false;
  }
  return true;
}

function formatAuditTime_(v) {
  if (v instanceof Date && !isNaN(v.getTime())) {
    return formatDateInTz_(v, spreadsheetTimeZone_(), 'yyyy-MM-dd HH:mm');
  }
  var s = String(v == null ? '' : v).trim();
  if (!s) return '';
  var iso = isoInstantDate_(s);
  if (iso) return formatDateInTz_(iso, TZ, 'yyyy-MM-dd HH:mm') || s;
  return s;
}

function auditTimeMs_(v) {
  if (v instanceof Date && !isNaN(v.getTime())) {
    return chicagoWallClockMs_(formatDateInTz_(v, spreadsheetTimeZone_(), 'yyyy-MM-dd HH:mm:ss'));
  }
  var s = String(v == null ? '' : v).trim();
  if (!s) return 0;
  var iso = isoInstantDate_(s);
  if (iso) return iso.getTime();
  return chicagoWallClockMs_(s) || (function() {
    var d = new Date(s);
    return isNaN(d.getTime()) ? 0 : d.getTime();
  })();
}

/**
 * v52：清單最新在前。用送出時間（沒有則用日期＋檢查時間）解析成毫秒，避免「9:49」字串排在「21:01」前面（小時未補零）。
 */
function compareAuditListNewestFirst_(a, b) {
  var ta = auditTimeMs_((a && a.submitted) || '') || auditTimeMs_(String((a && a.date) || '') + ' ' + String((a && a.checkTime) || ''));
  var tb = auditTimeMs_((b && b.submitted) || '') || auditTimeMs_(String((b && b.date) || '') + ' ' + String((b && b.checkTime) || ''));
  if (tb !== ta) return tb - ta;
  return ((b && b.sheetRow) || 0) - ((a && a.sheetRow) || 0);
}

function auditStoreMatches_(storeObj, value) {
  if (!storeObj) return true;
  var raw = String(value || '').trim();
  if (!raw) return false;
  var key = raw.toLowerCase();
  var candidates = [storeObj.id, storeObj.shortName, storeObj.name];
  for (var i = 0; i < candidates.length; i++) {
    var c = String(candidates[i] || '').trim();
    if (!c) continue;
    if (c === raw || c.toLowerCase() === key) return true;
    if (key.indexOf(c.toLowerCase()) >= 0 || c.toLowerCase().indexOf(key) >= 0) return true;
  }
  return false;
}

var OPENING_CHECK_LIST_LIMIT_DEFAULT = 200;
var OPENING_CHECK_PDF_HEADERS = ['報告PDF', 'PDF連結', 'PDF報告', 'PDF', 'pdfUrl', 'pdf_url', '報告'];
/** 完整報告用：前台早上例行檢查第 1–17 項與欄位對應（依 header 名稱查找）。 */
var OPENING_CHECK_REPORT_ITEMS = [
  { num: '1', label: '門口招牌、燈箱正常亮起', value: '門口招牌燈箱', note: '門口招牌燈箱 備註' },
  { num: '2', label: '玻璃門、入口乾淨無污漬', value: '玻璃門入口', note: '玻璃門入口 備註' },
  { num: '3', label: '點餐機、螢幕、讀卡機可正常開機', value: '點餐機螢幕讀卡機', note: '點餐機螢幕讀卡機 備註' },
  { num: '4', label: 'POS、印表機連線正常、測試印單、電話是否能撥通', value: 'POS印表機', note: 'POS印表機 備註' },
  { num: '5', label: '錢箱有多少錢', check: '錢箱勾選', amount: '錢箱金額', note: '錢箱 備註' },
  { num: '6', label: '前台 Cashier 桌面檢查、打包，以及 To Go 置放區是否整齊', value: '前台Cashier桌面ToGo', note: '前台Cashier桌面ToGo 備註' },
  { num: '7', label: '可樂機的水與冰：機內的冰和冰桶的冰都已補好', value: '可樂機水與冰', note: '可樂機水與冰 備註' },
  { num: '8', label: '廁所、馬桶、小便池、洗手台、地面是否清乾淨', value: '廁所', note: '廁所 備註', photos: ['廁所清潔紀錄照'] },
  { num: '9', label: '桌面、桌椅、地是否乾淨', value: '桌面桌椅地', note: '桌面桌椅地 備註', photos: ['桌面照片1', '桌面照片2', '桌面照片3'] },
  { num: '10', label: '地面已掃、已擦', value: '地面掃擦', note: '地面掃擦 備註', photos: ['地面掃擦照片1', '地面掃擦照片2', '地面掃擦照片3'], floorMode: 'new' },
  { num: '10', label: '地面已掃', value: '地面已掃', note: '地面已掃 備註', photos: ['地面掃照片1', '地面掃照片2', '地面掃照片3'], floorMode: 'old' },
  { num: '10', label: '地面已擦', value: '地面已擦', note: '地面已擦 備註', photos: ['地面擦照片1', '地面擦照片2', '地面擦照片3'], floorMode: 'old' },
  { num: '11', label: '前台服務生人數', value: '前台服務生人數', note: '前台服務生人數 備註', count: true },
  { num: '12', label: 'Cashier 人數', value: 'Cashier人數', note: 'Cashier人數 備註', count: true },
  { num: '13', label: 'Full run 人數', value: 'Full run人數', note: 'Full run人數 備註', count: true },
  { num: '14', label: 'Bus girl 人數', value: 'Bus girl人數', note: 'Bus girl人數 備註', count: true },
  { num: '15', label: '小籠包廚房人數', value: '小籠包廚房人數', note: '小籠包廚房人數 備註', count: true },
  { num: '16', label: '後面炒菜廚房人數', value: '後面炒菜廚房人數', note: '後面炒菜廚房人數 備註', count: true },
  { num: '17', label: '菜單和價目表完整且無破損', value: '菜單價目表', note: '菜單價目表 備註', photos: ['菜單價目表照片'] }
];

/**
 * 讀取 opening_checks 檢查送出清單（唯讀），每筆含完整報告欄位供明細視窗使用。
 * 成功：{ok:true, results:[...]}
 * 無工作階段：{ok:false, code:'NO_SESSION', ...}
 * 絕不寫入、不呼叫 ensureOpeningChecksHeaders_、不改標題列。
 */
function getOpeningCheckList(token, store, startDate, endDate) {
  var session = loadSession_(token);
  if (!session) return fail_('NO_SESSION');
  var denied = denyUnlessHomeItem_(session, 'restaurant_audit');
  if (denied) return denied;
  denied = denyUnlessSupervisorAuditType_(session, 'morning');
  if (denied) return denied;
  try {
    return { ok: true, results: readOpeningCheckList_(store, startDate, endDate) };
  } catch (err) {
    Logger.log('getOpeningCheckList error: %s', errMsg_(err));
    return fail_('SERVER_ERROR', errMsg_(err));
  }
}

function readOpeningCheckList_(store, startDate, endDate) {
  var start = parseSheetDateYmd_(startDate);
  var end = parseSheetDateYmd_(endDate) || start;
  if (!start) return [];
  if (end < start) {
    var tmp = start;
    start = end;
    end = tmp;
  }

  var sh = dailyPgSheet_('opening');   // v86：只讀 Mac Postgres（opening_checks）
  if (!sh) return [];

  var lastRow = sh.getLastRow();
  var lastCol = sh.getLastColumn();
  if (lastRow < 2 || lastCol < 1) return [];

  var dataRange = sh.getRange(1, 1, lastRow, lastCol);
  var values = dataRange.getValues();
  if (!values || values.length < 2) return [];
  // v17：日期比對用表格上顯示的文字，避免 Date 物件經時區換算而差一天。
  var displays = dataRange.getDisplayValues();
  wallClockMergeValues_(values, displays); // v58：檢查時間也用顯示文字

  var headers = values[0];
  var idx = openingCheckListIndexes_(headers);

  var storeKey = resolveListStoreKey_(store);
  var storeObj = null;
  if (storeKey && storeKey !== 'all' && storeKey !== '全部門市') {
    storeObj = findStore_(storeKey);
    if (!storeObj) storeObj = { id: storeKey, shortName: storeKey, name: storeKey };
  }

  var out = [];
  for (var r = 1; r < values.length; r++) {
    var row = values[r];
    if (auditRowEmpty_(row)) continue;
    var ymd = openingCheckRowDateYmd_(displays[r] || row, idx) || openingCheckRowDateYmd_(row, idx);
    if (!ymd || ymd < start || ymd > end) continue;
    var storeVal = auditCellText_(row, idx.store);
    if (storeObj && !auditStoreMatches_(storeObj, storeVal)) continue;
    var displayRow = displays[r] || row;
    var submittedDisplay = '';
    if (idx.submitted >= 0) {
      submittedDisplay = String(displayRow[idx.submitted] == null ? '' : displayRow[idx.submitted]).trim();
      if (!submittedDisplay) submittedDisplay = formatAuditTime_(row[idx.submitted]);
    }
    out.push(openingCheckReportFromRow_(row, idx, ymd, storeVal, {
      sheetRow: r + 1,
      submittedDisplay: submittedDisplay
    }));
  }

  out.sort(compareAuditListNewestFirst_);

  var limit = OPENING_CHECK_LIST_LIMIT_DEFAULT;
  if (out.length > limit) out = out.slice(0, limit);
  attachOpeningCheckAuditFlags_(out);
  attachOpeningCheckVerdicts_(out);
  return out;
}

function openingCheckListIndexes_(headers) {
  var idx = {
    submitted: auditHeaderIndex_(headers, '送出時間'),
    store: auditHeaderIndex_(headers, '店名'),
    location: auditHeaderIndex_(headers, '店內位置'),
    date: auditHeaderIndex_(headers, '日期'),
    inspector: auditHeaderIndex_(headers, '檢查人'),
    account: auditHeaderIndex_(headers, '登入帳號'),
    role: auditHeaderIndex_(headers, '角色'),
    anomalies: auditHeaderIndex_(headers, '異常項目'),
    anomalyCount: auditHeaderIndex_(headers, '異常數'),
    lat: auditHeaderIndex_(headers, 'GPS緯度'),
    lng: auditHeaderIndex_(headers, 'GPS經度'),
    distance: auditHeaderIndex_(headers, '距離店家(公尺)'),
    locateMethod: auditHeaderIndex_(headers, '定位方式'),
    signature: auditHeaderIndex_(headers, '簽名'),
    storeSource: auditHeaderIndex_(headers, '門市來源'),
    checkTime: auditHeaderIndex_(headers, '檢查時間'),
    submissionId: auditHeaderIndex_(headers, 'submission_id'),
    pdf: openingCheckPdfHeaderIndex_(headers),
    items: []
  };
  for (var i = 0; i < OPENING_CHECK_REPORT_ITEMS.length; i++) {
    var def = OPENING_CHECK_REPORT_ITEMS[i];
    var mapped = { num: def.num, label: def.label, count: !!def.count, floorMode: def.floorMode || '' };
    mapped.value = def.value ? auditHeaderIndex_(headers, def.value) : -1;
    mapped.valueName = def.value || '';
    mapped.note = def.note ? auditHeaderIndex_(headers, def.note) : -1;
    mapped.check = def.check ? auditHeaderIndex_(headers, def.check) : -1;
    mapped.amount = def.amount ? auditHeaderIndex_(headers, def.amount) : -1;
    mapped.photos = [];
    var ph = def.photos || [];
    for (var p = 0; p < ph.length; p++) {
      var pi = auditHeaderIndex_(headers, ph[p]);
      if (pi >= 0) mapped.photos.push(pi);
    }
    idx.items.push(mapped);
  }
  return idx;
}

function openingCheckReportFromRow_(row, idx, ymd, storeVal, opt) {
  opt = opt || {};
  var countRaw = idx.anomalyCount >= 0 ? row[idx.anomalyCount] : '';
  var count = parseInt(countRaw, 10);
  if (!isFinite(count)) count = 0;
  var sig = openingCheckLink_(idx.signature >= 0 ? row[idx.signature] : '');
  var pdf = idx.pdf >= 0 ? openingCheckLink_(row[idx.pdf]) : '';
  var submitted = opt.submittedDisplay || formatAuditTime_(idx.submitted >= 0 ? row[idx.submitted] : '');
  var sheetRow = parseInt(opt.sheetRow, 10);
  if (!isFinite(sheetRow) || sheetRow <= 0) sheetRow = 0;
  var submissionId = idx.submissionId >= 0 ? auditCellText_(row, idx.submissionId) : '';
  return {
    date: ymd,
    checkTime: formatCheckTimeCell_(idx.checkTime >= 0 ? row[idx.checkTime] : ''),
    store: storeVal,
    sheetRow: sheetRow,
    submissionId: submissionId,
    reportKey: makeAuditReportKey_(sheetRow, submitted),
    audited: false,
    storeSource: auditCellText_(row, idx.storeSource),
    location: auditCellText_(row, idx.location),
    inspector: auditCellText_(row, idx.inspector),
    accountId: auditCellText_(row, idx.account),
    role: auditCellText_(row, idx.role),
    submitted: submitted,
    anomalyCount: count,
    anomalies: auditCellText_(row, idx.anomalies),
    pdfUrl: pdf,
    lat: auditCellText_(row, idx.lat),
    lng: auditCellText_(row, idx.lng),
    distanceM: auditCellText_(row, idx.distance),
    locateMethod: auditCellText_(row, idx.locateMethod),
    signatureUrl: sig,
    items: openingCheckReportItems_(row, idx.items)
  };
}

function openingCheckCellUsed_(row, idx) {
  if (idx == null || idx < 0) return false;
  return String(row[idx] == null ? '' : row[idx]).trim() !== '';
}

function openingCheckItemUsed_(row, def) {
  if (!def) return false;
  if (openingCheckCellUsed_(row, def.value) || openingCheckCellUsed_(row, def.note) ||
      openingCheckCellUsed_(row, def.check) || openingCheckCellUsed_(row, def.amount)) return true;
  var photos = def.photos || [];
  for (var i = 0; i < photos.length; i++) {
    if (openingCheckCellUsed_(row, photos[i])) return true;
  }
  return false;
}

function openingCheckReportItems_(row, itemIdx) {
  itemIdx = itemIdx || [];
  var hasNew = false;
  var hasOld = false;
  for (var d = 0; d < itemIdx.length; d++) {
    if (itemIdx[d].floorMode === 'new' && openingCheckItemUsed_(row, itemIdx[d])) hasNew = true;
    if (itemIdx[d].floorMode === 'old' && openingCheckItemUsed_(row, itemIdx[d])) hasOld = true;
  }
  var preferNew = hasNew || !hasOld;
  var items = [];
  for (var i = 0; i < itemIdx.length; i++) {
    var def = itemIdx[i];
    if (def.floorMode === 'new' && !preferNew) continue;
    if (def.floorMode === 'old' && preferNew) continue;
    var photos = openingCheckPhotoUrls_(row, def.photos);
    items.push({
      num: def.num,
      label: def.label,
      key: def.valueName || '',
      value: def.value >= 0 ? auditCellText_(row, def.value) : '',
      checked: def.check >= 0 ? auditCellText_(row, def.check) : '',
      amount: def.amount >= 0 ? auditCellText_(row, def.amount) : '',
      note: def.note >= 0 ? auditCellText_(row, def.note) : '',
      photos: photos,
      count: def.count
    });
  }
  return items;
}

function openingCheckPhotoUrls_(row, indexes) {
  var urls = [];
  if (!indexes) return urls;
  for (var i = 0; i < indexes.length; i++) {
    var u = openingCheckLink_(indexes[i] >= 0 ? row[indexes[i]] : '');
    if (u) urls.push(u);
  }
  return urls;
}

function openingCheckLink_(v) {
  var s = String(v == null ? '' : v).trim();
  if (!s || s === PENDING || s === '待訽' || s === '待詢') return '';
  return s;
}

function openingCheckPdfHeaderIndex_(headers) {
  for (var i = 0; i < OPENING_CHECK_PDF_HEADERS.length; i++) {
    var idx = auditHeaderIndex_(headers, OPENING_CHECK_PDF_HEADERS[i]);
    if (idx >= 0) return idx;
  }
  return -1;
}

function openingCheckRowDateYmd_(row, idx) {
  var fromDate = idx && idx.date >= 0 ? parseSheetDateYmd_(row[idx.date]) : '';
  if (fromDate) return fromDate;
  return idx && idx.submitted >= 0 ? parseSheetDateYmd_(row[idx.submitted]) : '';
}

function parseSheetDateYmd_(v) {
  if (v instanceof Date && !isNaN(v.getTime())) {
    return formatDateInTz_(v, spreadsheetTimeZone_(), 'yyyy-MM-dd');
  }
  var s = String(v == null ? '' : v).trim();
  if (!s) return '';
  var m = s.match(/^(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})/);
  if (!m) return '';
  var mm = Number(m[2]);
  var dd = Number(m[3]);
  if (mm < 1 || mm > 12 || dd < 1 || dd > 31) return '';
  return m[1] + '-' + (mm < 10 ? '0' : '') + mm + '-' + (dd < 10 ? '0' : '') + dd;
}

function formatCheckTimeCell_(v) {
  if (v instanceof Date && !isNaN(v.getTime())) {
    return formatDateInTz_(v, spreadsheetTimeZone_(), 'HH:mm');
  }
  var s = String(v == null ? '' : v).trim();
  if (!s || s === PENDING) return '';
  var m = s.match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?$/);
  if (!m) return s;
  var hh = parseInt(m[1], 10);
  var mm = parseInt(m[2], 10);
  if (!isFinite(hh) || !isFinite(mm) || hh < 0 || hh > 23 || mm < 0 || mm > 59) return s;
  return (hh < 10 ? '0' : '') + hh + ':' + (mm < 10 ? '0' : '') + mm;
}

var AUDIT_TRIGGER_COOLDOWN_SECONDS = 600;
var AUDIT_BOT_WEBHOOK_URL_PROP = 'AUDIT_BOT_WEBHOOK_URL';
var AUDIT_BOT_WEBHOOK_KEY_PROP = 'AUDIT_BOT_WEBHOOK_KEY';
var DAILY_CHECK_WEBHOOK_URL_PROP = 'DAILY_CHECK_WEBHOOK_URL';
var DAILY_CHECK_WEBHOOK_KEY_PROP = 'DAILY_CHECK_WEBHOOK_KEY';
var DAILY_CHECK_WEBHOOK_COOLDOWN_SECONDS = 600;

/**
 * reportKey 格式：row:<opening_checks列號>|ts:<送出時間顯示文字>
 * 對應 audit_results「原始列號或送出時間」（第N列｜YYYY-MM-DD HH:MM:SS）。
 * 早期列可能只有其中一段，故以「第N列」或送出時間擇一相符即可。
 */
function makeAuditReportKey_(sheetRow, submittedAt) {
  var row = parseInt(sheetRow, 10);
  var ts = String(submittedAt || '').trim();
  return 'row:' + (isFinite(row) && row > 0 ? row : '') + '|ts:' + ts;
}

function parseAuditReportKey_(reportKey) {
  var raw = String(reportKey || '').trim();
  if (!raw) return null;
  if (raw.charAt(0) === '{') {
    try {
      var obj = JSON.parse(raw);
      return parseAuditReportKey_(makeAuditReportKey_(obj.row || obj.sheetRow, obj.submitted_at || obj.submitted || obj.ts));
    } catch (e) {}
  }
  var row = 0;
  var ts = '';
  var m = raw.match(/row:(\d*)\|ts:(.*)$/);
  if (m) {
    row = parseInt(m[1], 10);
    ts = String(m[2] || '').trim();
  } else {
    var m2 = raw.match(/第\s*(\d+)\s*列/);
    if (m2) row = parseInt(m2[1], 10);
    var m3 = raw.match(/(\d{4}[-\/]\d{1,2}[-\/]\d{1,2}\s+\d{2}:\d{2}(?::\d{2})?)/);
    if (m3) ts = m3[1];
  }
  if (!isFinite(row) || row <= 0) row = 0;
  if (!row && !ts) return null;
  return { row: row, submitted: ts, reportKey: makeAuditReportKey_(row, ts) };
}

function auditSourceMatchesReport_(sourceCell, sheetRow, submittedAt) {
  var s = String(sourceCell == null ? '' : sourceCell).trim();
  if (!s) return false;
  var rowOk = false;
  var timeOk = false;
  var n = parseInt(sheetRow, 10);
  if (isFinite(n) && n > 0) {
    var rm = s.match(/第\s*(\d+)\s*列/);
    if (rm && Number(rm[1]) === n) rowOk = true;
    if (rm) return rowOk;   // v89：來源寫了列號就只認列號（同一秒送出的兩份不會共用稽核／判定列）
  }
  if (submittedTimeMatches_(s, submittedAt)) timeOk = true;
  return rowOk || timeOk;
}

function submittedTimeMatches_(cell, submitted) {
  var a = String(cell == null ? '' : cell).trim();
  var b = String(submitted == null ? '' : submitted).trim();
  if (!a || !b) return false;
  function norm(v) {
    return String(v).replace(/[T]/g, ' ').replace(/\//g, '-').replace(/\s+/g, ' ').trim();
  }
  var na = norm(a);
  var nb = norm(b);
  if (na.indexOf(nb) >= 0 || nb.indexOf(na) >= 0) return true;
  var mb = nb.match(/(\d{4}-\d{1,2}-\d{1,2}\s+\d{2}:\d{2})(?::\d{2})?/);
  if (mb) {
    var prefix = mb[1];
    // also allow zero-padded vs unpadded dates
    if (na.indexOf(prefix) >= 0) return true;
    var compact = prefix.replace(/-(\d)(?!\d)/g, '-0$1');
    if (compact !== prefix && na.indexOf(compact) >= 0) return true;
  }
  return false;
}

function readAuditResultsSheetValues_() {
  return readAuditTabValues_(AUDIT_RESULTS_TAB_NAME);
}

/** v89：audit_results／cash_audit_results → Mac＋試算表舊列合併表（readAuditMergedValues_）；其他分頁照舊只讀試算表。 */
function readAuditTabValues_(tabName) {
  var kind = auditPgKind_(tabName);
  if (kind) return readAuditMergedValues_(String(tabName).trim(), kind);
  return null;   // v90：其他分頁不讀試算表
}

/** v90：12/9 以前的舊稽核列（原試算表 audit_results／cash_audit_results 原樣，列號不變）從 Mac 讀。唯讀。 */
function readAuditTabValuesLegacy_(tabName) {
  var name = String(tabName || '').trim();
  if (name !== AUDIT_RESULTS_TAB_NAME && name !== CASH_AUDIT_TAB_NAME) return null;
  var sh;
  try { sh = macTabSheet_(name); } catch (eM) { throw new Error('DAILY_DB_READ_UNAVAILABLE'); }   // v90：Mac audit_results／cash_audit_results（12/9 搬遷表）；連不上 → 不退回試算表
  var lastRow = sh.getLastRow();
  var lastCol = sh.getLastColumn();
  if (lastRow < 2 || lastCol < 1) return { headers: [], values: [], displays: [] };
  var range = sh.getRange(1, 1, lastRow, lastCol);
  var tabValues = range.getValues();
  var tabDisplays = range.getDisplayValues();
  // v58：Audit Bot 分頁只把「稽核時間」「原始列號或送出時間」兩欄的 Date 換成顯示文字；
  // 其他欄（例如審核開始時間，isReviewActive_ 會拿來跟 Date.now() 比）維持原樣，不改變審核鎖的行為。
  var tabHeaders = tabValues[0] || [];
  for (var wc = 0; wc < tabHeaders.length; wc++) {
    var wname = String(tabHeaders[wc] || '').trim();
    if (wname !== '稽核時間' && wname !== '原始列號或送出時間') continue;
    for (var wr = 1; wr < tabValues.length; wr++) {
      if (tabValues[wr][wc] instanceof Date) {
        var wtxt = wallClockDisplayText_(tabDisplays[wr][wc]);
        if (wtxt) tabValues[wr][wc] = wtxt;
      }
    }
  }
  return { headers: tabValues[0], values: tabValues, displays: tabDisplays };
}

function auditResultsTabForCheckType_(checkType) {
  var kind = String(checkType || '').trim();
  if (kind === XLB_NIGHT_CHECK_TYPE) return XLB_AUDIT_TAB_NAME;
  if (kind === 'nightly_closing' || kind === 'closing') return CASH_AUDIT_TAB_NAME;
  return AUDIT_RESULTS_TAB_NAME;
}

/**
 * Audit Bot 區域名 → 表單區域。舊值「兩槽洗手槽區」「二槽水槽區」與新值「水槽區」「水槽」都對到 sink_2comp（v94 顯示名「水槽」）。
 * 無法對應時回 null，item 維持原字。
 */
function xlbNightAreaInfo_(name) {
  var raw = String(name || '').trim();
  if (!raw) return null;
  if (raw === '兩槽洗手槽區' || raw === '二槽水槽區' || raw === '兩槽洗手槽' || raw === '二槽水槽' ||
      raw === '水槽區' || raw === '水槽') {   // v94：Audit Bot 新區域名「水槽區」
    return { id: 'sink_2comp', label: '水槽', raw: raw };
  }
  return null;
}

function auditReasonIsTest_(reason) {
  return String(reason || '').trim().indexOf('【測試】') === 0;
}

function auditResultsColIndex_(headers) {
  var item = auditHeaderIndex_(headers, '項目');
  if (item < 0) item = auditHeaderIndex_(headers, '區域');
  var score = auditHeaderIndex_(headers, '得分');
  var cleanliness = auditHeaderIndex_(headers, '乾淨度分數(0-10)');
  if (score < 0) score = cleanliness;
  var maxScore = auditHeaderIndex_(headers, '項目滿分');
  return {
    time: auditHeaderIndex_(headers, '稽核時間'),
    store: auditHeaderIndex_(headers, '店'),
    source: auditHeaderIndex_(headers, '原始列號或送出時間'),
    inspector: auditHeaderIndex_(headers, '檢查人'),
    item: item,
    manager: auditHeaderIndex_(headers, '主管評分'),
    photo: auditHeaderIndex_(headers, '照片連結'),
    result: auditHeaderIndex_(headers, '稽核結果'),
    reason: auditHeaderIndex_(headers, '理由'),
    ocr: auditHeaderIndex_(headers, '照片中讀到的文字'),
    status: auditHeaderIndex_(headers, '狀態'),
    eta: auditHeaderIndex_(headers, '預估完成時間'),
    maxScore: maxScore,
    score: score,
    defaultMaxScore: (maxScore < 0 && cleanliness >= 0) ? 10 : null,
    preScreen: auditHeaderIndex_(headers, '項目初篩(pass/fail)'),
    itemCode: auditHeaderIndex_(headers, '項目代碼'),
    submissionId: auditHeaderIndex_(headers, 'submission_id'),
    resultEn: auditHeaderIndex_(headers, 'audit_result_en'),   // v104
    resultEs: auditHeaderIndex_(headers, 'audit_result_es'),
    reasonEn: auditHeaderIndex_(headers, 'reason_en'),
    reasonEs: auditHeaderIndex_(headers, 'reason_es')
  };
}

function isOverallAuditItem_(item) {
  return String(item || '').trim() === '整體';
}

/** 空白狀態（舊列）視為已完成。 */
function normalizeAuditStatusK_(value) {
  var s = String(value == null ? '' : value).trim();
  if (!s) return '已完成';
  return s;
}

function auditDisplayCell_(row, displayRow, col) {
  if (col < 0) return '';
  displayRow = displayRow || row;
  var raw = displayRow && displayRow[col] != null ? displayRow[col] : (row ? row[col] : '');
  var s = String(raw == null ? '' : raw).trim();
  if (s) return s;
  return auditCellText_(row, col);
}

function mapAuditResultRow_(row, displayRow, idx) {
  displayRow = displayRow || row;
  var source = auditDisplayCell_(row, displayRow, idx.source);
  var eta = '';
  if (idx.eta >= 0) {
    eta = auditDisplayCell_(row, displayRow, idx.eta);
    if (!eta && row) eta = formatAuditTime_(row[idx.eta]);
  }
  var itemRaw = auditCellText_(row, idx.item);
  var areaInfo = xlbNightAreaInfo_(itemRaw);
  var reason = auditCellText_(row, idx.reason);
  return {
    auditTime: formatAuditTime_(idx.time >= 0 ? row[idx.time] : ''),
    store: auditCellText_(row, idx.store),
    sourceRef: source,
    inspector: auditCellText_(row, idx.inspector),
    item: areaInfo ? areaInfo.label : itemRaw,
    itemRaw: itemRaw,
    areaId: areaInfo ? areaInfo.id : '',
    managerRating: auditCellText_(row, idx.manager),
    photoUrl: auditCellText_(row, idx.photo),
    auditResult: auditCellText_(row, idx.result),
    reason: reason,
    auditResultEn: (idx.resultEn >= 0) ? auditI18nText_(auditCellText_(row, idx.resultEn)) : '',   // v104：沒有這欄（舊伺服器）→ 空字串 → 畫面退回中文；佔位字也當空
    auditResultEs: (idx.resultEs >= 0) ? auditI18nText_(auditCellText_(row, idx.resultEs)) : '',
    reasonEn: (idx.reasonEn >= 0) ? auditI18nText_(auditCellText_(row, idx.reasonEn)) : '',
    reasonEs: (idx.reasonEs >= 0) ? auditI18nText_(auditCellText_(row, idx.reasonEs)) : '',
    photoText: auditCellText_(row, idx.ocr),
    status: idx.status >= 0 ? auditDisplayCell_(row, displayRow, idx.status) : '',
    eta: eta,
    maxScore: (idx.maxScore >= 0) ? auditScoreField_(row, displayRow, idx.maxScore).value : (idx.defaultMaxScore != null ? idx.defaultMaxScore : null),
    maxScoreText: (idx.maxScore >= 0) ? auditScoreField_(row, displayRow, idx.maxScore).text : (idx.defaultMaxScore != null ? String(idx.defaultMaxScore) : '待補'),
    score: auditScoreField_(row, displayRow, idx.score).value,
    scoreText: auditScoreField_(row, displayRow, idx.score).text,
    preScreen: (idx.preScreen >= 0) ? auditCellText_(row, idx.preScreen) : '',
    itemCode: (idx.itemCode >= 0) ? auditCellText_(row, idx.itemCode) : '',
    submissionId: (idx.submissionId >= 0) ? auditCellText_(row, idx.submissionId) : '',
    isTest: auditReasonIsTest_(reason),
    flaggedPending: (function () {
      var r = String(auditCellText_(row, idx.result) || '').trim();
      return r === '待人確認' || r === '待補';
    })()
  };
}

/** 得分／滿分：空白或無法解析一律「待補」，絕不推估。 */
function auditScoreField_(row, displayRow, col) {
  if (col == null || col < 0) return { value: null, text: '待補' };
  var raw = auditDisplayCell_(row, displayRow, col);
  if (weeklyPendingToken_(raw) || !String(raw || '').trim()) return { value: null, text: '待補' };
  var n = Number(String(raw).replace(/[,，]/g, '').trim());
  if (!isFinite(n)) return { value: null, text: '待補' };
  return { value: n, text: String(n) };
}

function isCompletedOverallRow_(mapped) {
  if (!mapped || !isOverallAuditItem_(mapped.item)) return false;
  var k = normalizeAuditStatusK_(mapped.status);
  return k === '已完成';
}

/** 每日分組日期：優先解析 C「第N列｜送出時間」的送出日期，否則用 A 稽核時間。 */
function auditGroupingDateYmd_(mapped) {
  mapped = mapped || {};
  var fromSource = weeklyDateYmd_('', mapped.sourceRef || '');
  if (fromSource) return fromSource;
  return weeklyDateYmd_('', mapped.auditTime || '');
}


/** 重跑稽核為新增列時，同一張照片只留最新一列（依稽核時間；時間相同則後列覆蓋前列）。整體列同樣只留最新。 */
function auditPhotoDedupeKey_(rec) {
  var item = String((rec && rec.item) || '').trim();
  var url = String((rec && rec.photoUrl) || '').trim();
  if (url === '待補') url = '';
  return item + '\0' + url;
}

function newestAuditMappedRows_(mapped) {
  mapped = mapped || [];
  var list = [];
  var i;
  for (i = 0; i < mapped.length; i++) {
    if (mapped[i]) list.push(mapped[i]);
  }
  list.sort(function (a, b) {
    var ta = auditTimeMs_(a.auditTime);
    var tb = auditTimeMs_(b.auditTime);
    if (ta !== tb) return ta - tb;
    return 0;
  });
  var overall = null;
  var byKey = {};
  var order = [];
  for (i = 0; i < list.length; i++) {
    var rec = list[i];
    if (isOverallAuditItem_(rec.item)) {
      overall = rec;
      continue;
    }
    var key = auditPhotoDedupeKey_(rec);
    if (!Object.prototype.hasOwnProperty.call(byKey, key)) order.push(key);
    byKey[key] = rec;
  }
  var out = [];
  if (overall) out.push(overall);
  for (i = 0; i < order.length; i++) out.push(byKey[order[i]]);
  return out;
}

function classifyAuditMappedRows_(mapped) {
  var overall = null;
  var photos = [];
  mapped = newestAuditMappedRows_(mapped || []);
  for (var i = 0; i < mapped.length; i++) {
    var rec = mapped[i];
    if (!rec) continue;
    if (isOverallAuditItem_(rec.item)) overall = rec;
    else photos.push(rec);
  }
  var state = 'none';
  if (overall) {
    var k = normalizeAuditStatusK_(overall.status);
    if (k === '進行中') state = 'running';
    else if (k === '失敗') state = 'failed';
    else state = 'done';
  } else if (photos.length) {
    state = 'legacy_done';
  }
  return {
    state: state,
    overall: overall,
    photos: photos,
    photoCount: photos.length,
    itemCount: photos.length
  };
}

function isTerminalAuditState_(state) {
  return state === 'done' || state === 'failed' || state === 'legacy_done';
}

/**
 * v52：Audit Bot 稽核分頁的整列 pass/fail（唯讀，只加欄位，不改既有欄位）。
 * 每個項目：Audit Bot 的「項目初篩(pass/fail)」有值（Pass／Fail）就用它；否則用「稽核結果」。
 *  - pass：符合／通過／合格／pass
 *  - fail：其他全部（失敗、不符、不合格、待人確認、待補、空白…）。Todd：「判斷不了就是 fail」。
 * 整列：任一「評分項」fail → fail（botFailCount＝fail 的項目數）；全部 pass → pass；沒有評分項 → none（尚未稽核）。
 * 人數項不列入（見 BOT_VERDICT_EXCLUDED_ITEM_CODES_V52_）。「整體」「主管判定」也不是評分項，略過。
 */
var BOT_VERDICT_EXCLUDED_ITEM_CODES_V52_ = ['servers', 'cashier', 'fullrun', 'busgirl', 'xlb_kitchen', 'stirfry_kitchen'];

function botItemExcludedFromVerdictV52_(rec) {
  var code = String((rec && rec.itemCode) || '').trim().toLowerCase();
  var i;
  if (code) {
    for (i = 0; i < BOT_VERDICT_EXCLUDED_ITEM_CODES_V52_.length; i++) {
      if (BOT_VERDICT_EXCLUDED_ITEM_CODES_V52_[i] === code) return true;
    }
  }
  var item = String((rec && rec.item) || '').trim();
  if (isOverallAuditItem_(item) || item === AUDIT_VERDICT_ITEM) return true;
  if (!code && item.indexOf('人數') >= 0) return true;
  return false;
}

function botItemVerdictV52_(rec) {
  var pre = String((rec && rec.preScreen) || '').trim().toLowerCase();
  if (pre === 'pass' || pre === 'fail') return pre;
  var r = String((rec && rec.auditResult) || '').trim();
  var rl = r.toLowerCase();
  if (r === '符合' || r === '通過' || r === '合格' || rl === 'pass') return 'pass';
  return 'fail';
}

function summarizeBotVerdictV52_(classified) {
  var photos = (classified && classified.photos) || [];
  var pass = 0, fail = 0;
  for (var i = 0; i < photos.length; i++) {
    var p = photos[i];
    if (!p || botItemExcludedFromVerdictV52_(p)) continue;
    if (botItemVerdictV52_(p) === 'pass') pass++;
    else fail++;
  }
  var n = pass + fail;
  return {
    botVerdict: n ? (fail ? 'fail' : 'pass') : 'none',
    botFailCount: fail,
    botPassCount: pass,
    botItemCount: n
  };
}

function applyBotVerdictV52_(rec, classified) {
  var b = summarizeBotVerdictV52_(classified);
  rec.botVerdict = b.botVerdict;
  rec.botFailCount = b.botFailCount;
  rec.botPassCount = b.botPassCount;
  rec.botItemCount = b.botItemCount;
}

/** 一次讀取 audit_results，為清單列標上 auditState／audited（不逐列呼叫）。 */
function attachOpeningCheckAuditFlags_(rows) {
  if (!rows || !rows.length) return;
  var pack;
  try { pack = readAuditResultsSheetValues_(); } catch (err) {
    Logger.log('attachOpeningCheckAuditFlags_ error: %s', errMsg_(err));
    return;
  }
  if (!pack || !pack.values || pack.values.length < 2) return;
  var idx = auditResultsColIndex_(pack.headers);
  if (idx.source < 0) return;
  var mapped = [];
  var sources = [];
  for (var r = 1; r < pack.values.length; r++) {
    var row = pack.values[r];
    if (auditRowEmpty_(row)) continue;
    var disp = pack.displays && pack.displays[r] ? pack.displays[r] : row;
    mapped.push(mapAuditResultRow_(row, disp, idx));
    sources.push(idx.source >= 0 ? String((disp[idx.source] != null ? disp[idx.source] : row[idx.source]) || '').trim() : '');
  }
  for (var i = 0; i < rows.length; i++) {
    var rec = rows[i];
    var group = [];
    for (var j = 0; j < mapped.length; j++) {
      if (auditSourceMatchesReport_(sources[j], rec.sheetRow, rec.submitted)) group.push(mapped[j]);
    }
    var classified = classifyAuditMappedRows_(group);
    rec.auditState = classified.state;
    rec.audited = isTerminalAuditState_(classified.state);
    rec.auditOverall = classified.overall || null;
    rec.auditPhotoCount = classified.itemCount || classified.photoCount || 0;
    rec.auditItemCount = rec.auditPhotoCount;
    applyBotVerdictV52_(rec, classified);
    applyAuditOutcomeV97_(rec, classified);   // v97
  }
}

/**
 * 讀取某份 opening_checks 送出對應的 Audit Bot 狀態（唯讀）。
 * 成功：{ok, state, overall, photos, photoCount, itemCount, reportKey, sheetRow, submittedAt}
 * state: none | running | done | failed | legacy_done
 */
function getAuditStatusForReport(token, reportKey, checkType) {
  var session = loadSession_(token);
  if (!session) return fail_('NO_SESSION');
  var parsed = parseAuditReportKey_(reportKey);
  var statusTab = auditResultsTabForCheckType_(checkType);
  if (!parsed) {
    return {
      ok: true,
      found: false,
      state: 'none',
      overall: null,
      photos: [],
      photoCount: 0,
      itemCount: 0,
      reportKey: String(reportKey || '')
    };
  }
  try {
    var classified;
    var kind96 = String(checkType || '').trim();
    if (kind96 === XLB_NIGHT_CHECK_TYPE) {
      try { classified = xlbAuditStatusPg_(parsed); } catch (eX) { return fail_('XLB_DB_READ_UNAVAILABLE'); }   // v83
    } else if (kind96 === INNER_KITCHEN_CHECK_TYPE) {
      try { classified = innerKitchenAuditStatusPg_(parsed); } catch (eK) { return fail_('XLB_DB_READ_UNAVAILABLE'); }   // v93
    } else if (kind96 === PRE_OPEN_CHECK_TYPE) {
      try { classified = preOpenAuditStatusPg_(parsed); } catch (eP) { return fail_('XLB_DB_READ_UNAVAILABLE'); }   // v99
    } else if (kind96 === '' || kind96 === 'opening' || kind96 === 'morning' || kind96 === 'evening') {
      classified = openingAuditStatusForPoll_(parsed);   // v96：先用 submission_id 直接讀 /audit/opening_list（含測試列），沒有才走原本合併表
    } else {
      classified = findAuditStatusInTab_(statusTab, parsed.row, parsed.submitted);
    }
    return {
      ok: true,
      auditOutcome: auditOutcomeV97_(classified).outcome,
      auditOutcomeReason: auditOutcomeV97_(classified).reason,
      auditOutcomeReasonEn: auditOutcomeV97_(classified).reasonEn,   // v104
      auditOutcomeReasonEs: auditOutcomeV97_(classified).reasonEs,
      found: classified.state !== 'none',
      state: classified.state,
      overall: classified.overall || null,
      photos: classified.photos || [],
      photoCount: classified.itemCount || classified.photoCount || 0,
      itemCount: classified.itemCount || classified.photoCount || 0,
      reportKey: parsed.reportKey,
      sheetRow: parsed.row,
      submittedAt: parsed.submitted
    };
  } catch (err) {
    Logger.log('getAuditStatusForReport error: %s', errMsg_(err));
    return fail_('SERVER_ERROR', errMsg_(err));
  }
}

function findAuditResultsForReport_(sheetRow, submittedAt) {
  return findAuditStatusForReport_(sheetRow, submittedAt).photos;
}

function findAuditStatusForReport_(sheetRow, submittedAt) {
  return findAuditStatusInTab_(AUDIT_RESULTS_TAB_NAME, sheetRow, submittedAt);
}

function findAuditStatusInTab_(tabName, sheetRow, submittedAt) {
  var pack;
  try { pack = readAuditTabValues_(tabName); } catch (err) {
    Logger.log('findAuditStatusInTab_ %s: %s', tabName, errMsg_(err));
    pack = null;
  }
  if (!pack || !pack.values || pack.values.length < 2) {
    return { state: 'none', overall: null, photos: [], photoCount: 0, itemCount: 0 };
  }
  var idx = auditResultsColIndex_(pack.headers);
  var mapped = [];
  for (var r = 1; r < pack.values.length; r++) {
    var row = pack.values[r];
    if (auditRowEmpty_(row)) continue;
    var disp = pack.displays && pack.displays[r] ? pack.displays[r] : row;
    var source = idx.source >= 0 ? String((disp[idx.source] != null ? disp[idx.source] : row[idx.source]) || '').trim() : '';
    if (!auditSourceMatchesReport_(source, sheetRow, submittedAt)) continue;
    mapped.push(mapAuditResultRow_(row, disp, idx));
  }
  return classifyAuditMappedRows_(mapped);
}

/**
 * 觸發 Audit Bot 稽核。POST 至 Script Property AUDIT_BOT_WEBHOOK_URL，
 * Authorization: Bearer <AUDIT_BOT_WEBHOOK_KEY>，JSON 內亦帶 key。
 * 同一 reportKey 10 分鐘內不重送（CacheService）。進行中亦不重送。不寫入任何分頁。
 */
function triggerAuditForReport(token, reportKey, checkType) {
  var session = loadSession_(token);
  if (!session) return fail_('NO_SESSION');
  var parsed = parseAuditReportKey_(reportKey);
  if (!parsed) return { ok: false, reason: '無效的報告編號' };
  var kind = String(checkType || '').trim();

  try {
    var current = kind === XLB_NIGHT_CHECK_TYPE ? xlbAuditStatusPg_(parsed) : (kind === INNER_KITCHEN_CHECK_TYPE ? innerKitchenAuditStatusPg_(parsed) : (kind === PRE_OPEN_CHECK_TYPE ? preOpenAuditStatusPg_(parsed) : ((kind === '' || kind === 'opening' || kind === 'morning' || kind === 'evening') ? openingAuditStatusForPoll_(parsed) : findAuditStatusForReport_(parsed.row, parsed.submitted))));   // v83／v93／v96／v99
    if (current && current.state !== 'none' && current.state !== 'running') {   // v97：已有稽核結果 → 不再重送 audit_request，直接回結果（頁面顯示 OK 或 失敗）
      var oc97 = auditOutcomeV97_(current);
      return { ok: true, triggered: false, state: current.state, auditOutcome: oc97.outcome, auditOutcomeReason: oc97.reason, auditOutcomeReasonEn: oc97.reasonEn, auditOutcomeReasonEs: oc97.reasonEs, overall: current.overall || null,   /* v104 */
        photos: current.photos || [], photoCount: current.itemCount || current.photoCount || 0, itemCount: current.itemCount || current.photoCount || 0, reportKey: parsed.reportKey };
    }
    if (current && current.state === 'running') {
      return {
        ok: true,
        triggered: false,
        running: true,
        state: 'running',
        overall: current.overall || null,
        photos: current.photos || [],
        photoCount: current.itemCount || current.photoCount || 0,
        itemCount: current.itemCount || current.photoCount || 0,
        reportKey: parsed.reportKey
      };
    }
  } catch (statusErr) {
    Logger.log('triggerAuditForReport status check: %s', errMsg_(statusErr));
  }

  var rec;
  if (kind === XLB_NIGHT_CHECK_TYPE) {
    try { rec = lookupXlbNightForAudit_(parsed); } catch (eX) { return fail_('XLB_DB_READ_UNAVAILABLE'); }   // v83
  } else if (kind === INNER_KITCHEN_CHECK_TYPE) {
    try { var ikRow = innerKitchenFindByReport_(parsed); rec = ikRow ? innerKitchenAuditRecFromRow_(ikRow) : null; } catch (eI) { return fail_('XLB_DB_READ_UNAVAILABLE'); }   // v93
  } else if (kind === PRE_OPEN_CHECK_TYPE) {
    try { var poRow = preOpenFindByReport_(parsed); rec = poRow ? preOpenAuditRecFromRow_(poRow) : null; } catch (eO) { return fail_('XLB_DB_READ_UNAVAILABLE'); }   // v99
  } else {
    try { rec = lookupOpeningCheckForAudit_(parsed); } catch (eD) { return fail_('DAILY_DB_READ_UNAVAILABLE'); }   // v86
    if (rec) { var dmeta = dailyPgRowMeta_('opening', rec.sheetRow); rec.dailyStorage = true; rec.dailySubmissionId = dmeta.submissionId; rec.dailyAppVersion = dmeta.appVersion; }
  }
  if (!rec) return { ok: false, reason: '找不到對應的檢查紀錄' };
  return sendAuditRequestWebhook_(rec);
}

function auditTriggerCacheKey_(reportKey, checkType) {
  var prefix = String(checkType || '').trim();
  // 早上檢查沒有 checkType，鍵與 v39 相同；夜間加上類型，避免與 opening_checks 同一列號互擋。
  return 'wwd_audit_trig_' + sha256Hex_((prefix ? prefix + '|' : '') + String(reportKey || ''));
}

function lookupOpeningCheckForAudit_(parsed) {
  var sh = dailyPgSheet_('opening');   // v86：只讀 Mac Postgres（opening_checks）
  if (!sh) return null;
  var lastRow = sh.getLastRow();
  var lastCol = sh.getLastColumn();
  if (lastRow < 2 || lastCol < 1) return null;

  if (parsed.row >= 2 && parsed.row <= lastRow) {
    var rec = openingCheckAuditLookupRow_(sh, parsed.row, lastCol);
    if (rec && (!parsed.submitted || submittedTimeMatches_(rec.submittedAt, parsed.submitted) || rec.submittedAt === parsed.submitted)) {
      return rec;
    }
    if (rec && !parsed.submitted) return rec;
  }

  if (!parsed.submitted) return null;
  var range = sh.getRange(1, 1, lastRow, lastCol);
  var values = range.getValues();
  var displays = range.getDisplayValues();
  wallClockMergeValues_(values, displays); // v58
  var idx = openingCheckListIndexes_(values[0]);
  for (var r = 1; r < values.length; r++) {
    var displayRow = displays[r] || values[r];
    var submittedDisplay = idx.submitted >= 0 ? String(displayRow[idx.submitted] == null ? '' : displayRow[idx.submitted]).trim() : '';
    if (!submittedDisplay && idx.submitted >= 0) submittedDisplay = formatAuditTime_(values[r][idx.submitted]);
    if (submittedTimeMatches_(submittedDisplay, parsed.submitted)) {
      return openingCheckAuditLookupFromValues_(values[r], displayRow, idx, r + 1);
    }
  }
  return null;
}

function openingCheckAuditLookupRow_(sh, sheetRow, lastCol) {
  var values = sh.getRange(sheetRow, 1, 1, lastCol).getValues()[0];
  var displays = sh.getRange(sheetRow, 1, 1, lastCol).getDisplayValues()[0];
  wallClockMergeRow_(values, displays); // v58：audit_request 的 check_time 也用顯示文字
  var headers = sh.getRange(1, 1, 1, lastCol).getValues()[0];
  return openingCheckAuditLookupFromValues_(values, displays, openingCheckListIndexes_(headers), sheetRow);
}

function openingCheckAuditLookupFromValues_(row, displayRow, idx, sheetRow) {
  if (auditRowEmpty_(row)) return null;
  displayRow = displayRow || row;
  var submittedAt = '';
  if (idx.submitted >= 0) {
    submittedAt = String(displayRow[idx.submitted] == null ? '' : displayRow[idx.submitted]).trim();
    if (!submittedAt) submittedAt = formatAuditTime_(row[idx.submitted]);
  }
  var ymd = openingCheckRowDateYmd_(displayRow, idx) || openingCheckRowDateYmd_(row, idx);
  return {
    sheetRow: sheetRow,
    store: auditCellText_(row, idx.store),
    date: ymd,
    checker: auditCellText_(row, idx.inspector),
    checkTime: formatCheckTimeCell_(idx.checkTime >= 0 ? row[idx.checkTime] : ''),
    submittedAt: submittedAt,
    reportKey: makeAuditReportKey_(sheetRow, submittedAt)
  };
}

/**
 * 送出 audit_request webhook，並寫入 10 分鐘冷卻鍵。
 * 缺少 URL、回應非 2xx、或網路錯誤時只 Logger.log，不丟出例外。
 */
/**
 * 組成 audit_request JSON。有 checkType 才附加 check_type／check_name／sheet；早上檢查呼叫不帶 checkType，本體與 v39 相同。
 */
function buildAuditRequestPayload_(rec, reportKey, hookKey) {
  rec = rec || {};
  if (rec.preOpen) {   // v99：開店前檢查（check_type pre_opening，Mac 表 pre_opening_checks；照內廚房規格）
    return { type: 'audit_request', check_type: PRE_OPEN_MAC_CHECK_TYPE, sheet: 'pre_opening_checks', submission_id: String(rec.submissionId || ''), row_no: rec.sheetRow,
      store: rec.store, checker: rec.checker, submitted_at: rec.submittedAt, app_version: String(rec.appVersion || ''), key: hookKey };
  }
  if (rec.innerKitchen) {   // v93：Audit Bot 的內廚房規格（12/10）
    return { type: 'audit_request', check_type: 'inner_kitchen_night', sheet: 'inner_kitchen_checks', submission_id: String(rec.submissionId || ''), row_no: rec.sheetRow,
      store: rec.store, checker: rec.checker, submitted_at: rec.submittedAt, app_version: String(rec.appVersion || ''), key: hookKey };
  }
  var body = {
    type: 'audit_request',
    store: rec.store,
    date: rec.date,
    checker: rec.checker,
    check_time: rec.checkTime,
    submitted_at: rec.submittedAt,
    reportKey: reportKey,
    row: rec.sheetRow,
    key: hookKey
  };
  if (rec.checkType) {
    body.check_type = String(rec.checkType);
    body.check_name = String(rec.checkName || '');
    body.sheet = String(rec.sheetName || '');
  }
  // v86：早上檢查（Postgres opening_checks）多帶 submission_id／app_version／storage；row 保留（＝row_no＝第N列）。稽核結果照舊寫試算表 audit_results。
  if (rec.dailyStorage && !rec.submissionId) {
    body.submission_id = String(rec.dailySubmissionId || '');
    body.app_version = String(rec.dailyAppVersion || '');
    body.storage = 'postgres';
  }
  // v83：夜間檢查（Postgres）多帶 submission_id／app_version／照片；Audit Bot 用 POST /xlb/audit_write 寫結果（不寫試算表）。
  if (rec.submissionId) {
    body.submission_id = String(rec.submissionId);
    body.app_version = String(rec.appVersion || '');
    body.storage = 'postgres';
    body.results_write = '/xlb/audit_write';
    body.photos = rec.photos || [];
  }
  return body;
}

function sendAuditRequestWebhook_(rec) {
  rec = rec || {};
  try {
    var url = getProp_(AUDIT_BOT_WEBHOOK_URL_PROP);
    if (!url) {
      Logger.log('sendAuditRequestWebhook_: webhook 未設定');
      return { ok: false, reason: 'webhook 未設定' };
    }
    var hookKey = getProp_(AUDIT_BOT_WEBHOOK_KEY_PROP);
    var reportKey = rec.reportKey || makeAuditReportKey_(rec.sheetRow, rec.submittedAt);
    var cache = null;
    try { cache = CacheService.getScriptCache(); } catch (e0) { cache = null; }
    var ck = auditTriggerCacheKey_(reportKey, rec.checkType);
    if (cache) {
      try {
        if (cache.get(ck)) {
          return { ok: true, triggered: false, cooldown: true, reportKey: reportKey, row: rec.sheetRow };
        }
      } catch (e1) {}
    }
    var body = buildAuditRequestPayload_(rec, reportKey, hookKey);
    var resp = UrlFetchApp.fetch(url, {
      method: 'post',
      contentType: 'application/json',
      headers: {
        'Authorization': 'Bearer ' + hookKey,
        'Accept': 'application/json'
      },
      payload: JSON.stringify(body),
      muteHttpExceptions: true
    });
    var code = resp.getResponseCode();
    if (code < 200 || code >= 300) {
      Logger.log('sendAuditRequestWebhook_: webhook 回應 %s', code);
      return { ok: false, reason: 'webhook 回應 ' + code, reportKey: reportKey, row: rec.sheetRow };
    }
    if (cache) {
      try { cache.put(ck, '1', AUDIT_TRIGGER_COOLDOWN_SECONDS); } catch (e2) {}
    }
    return { ok: true, triggered: true, reportKey: reportKey, row: rec.sheetRow };
  } catch (err) {
    Logger.log('sendAuditRequestWebhook_ error: %s', errMsg_(err));
    return { ok: false, reason: errMsg_(err) };
  }
}

function dailyCheckTriggerCacheKey_(reportKey) {
  return 'wwd_daily_trig_' + sha256Hex_(String(reportKey || ''));
}

function dailyCheckStoreLabel_(store) {
  var name = String((store && (store.shortName || store.name)) || '').trim();
  var addr = String((store && store.address) || '').trim();
  if (name && addr) return name + ', ' + addr;
  return name || addr || '';
}

function dailyCheckPending_(v) {
  var s = String(v == null ? '' : v).trim();
  return s ? s : PENDING;
}

function dailyCheckPhotoCount_(payload, key) {
  var arr = photosOf_(payload, key) || [];
  var n = 0;
  for (var i = 0; i < arr.length; i++) {
    if (photoOrPending_(arr, i) !== PENDING) n++;
  }
  return n;
}

function dailyCheckNote_(notes, id) {
  return dailyCheckPending_(notes && notes[id]);
}

/**
 * 主管網頁接收用的短摘要：先列異常（或「無異常」），再逐項結果、備註、金額、照片數、人數。空白為待補。
 */
function buildDailyCheckMessage_(payload) {
  payload = payload || {};
  var items = payload.items || {};
  var notes = payload.notes || {};
  var anomalies = collectAnomalies_(items, notes);
  var lines = [];
  lines.push('異常：' + (anomalies.count ? anomalies.list : '無異常'));

  function ratingLine(label, id, photoKey, photoMax) {
    var result = dailyCheckPending_(ratingOrPending_(items[id]));
    var note = dailyCheckNote_(notes, id);
    var part = label + '：' + result + '，備註：' + note;
    if (photoKey) part += '，照片 ' + dailyCheckPhotoCount_(payload, photoKey) + ' 張';
    lines.push(part);
  }

  ratingLine('門口招牌燈箱', 'signage');
  ratingLine('玻璃門入口', 'glass');
  ratingLine('點餐機螢幕讀卡機', 'pos_boot');

  var cash = items.cash_drawer || {};
  var cashCheck = (cash && isTruthy_(cash.checked)) ? '已勾選' : PENDING;
  var cashAmt = moneyOrPending_(cash);
  lines.push('錢箱：' + cashCheck + '，金額 ' + dailyCheckPending_(cashAmt) + '，備註：' + dailyCheckNote_(notes, 'cash_drawer'));

  ratingLine('POS印表機', 'pos_print');
  ratingLine('前台Cashier桌面ToGo', 'counter');
  ratingLine('可樂機水與冰', 'soda_ice');
  ratingLine('廁所', 'restroom', 'restroom_log');
  ratingLine('桌面桌椅地', 'tables', 'tables');
  ratingLine('地面已掃、已擦', 'floor_sweep_mop', 'floor_sweep_mop');

  var staff = [
    { id: 'servers', label: '前台服務生人數' },
    { id: 'cashier', label: 'Cashier人數' },
    { id: 'fullrun', label: 'Full run人數' },
    { id: 'busgirl', label: 'Bus girl人數' },
    { id: 'xlb_kitchen', label: '小籠包廚房人數' },
    { id: 'stirfry_kitchen', label: '後面炒菜廚房人數' }
  ];
  for (var i = 0; i < staff.length; i++) {
    var st = staff[i];
    lines.push(st.label + '：' + dailyCheckPending_(countOrPending_(items[st.id])) + '，備註：' + dailyCheckNote_(notes, st.id));
  }

  ratingLine('菜單價目表', 'menu_board', 'menu_board');

  // v34d-local：必拍照片行（煮麵區：照片 2/2 …）移到夜間檢查通知（buildXlbNightMessage_）。
  return lines.join('\n');
}

/**
 * 送出 Daily Check 主管網頁接收 webhook。
 * POST 至 Script Property DAILY_CHECK_WEBHOOK_URL，
 * Authorization: Bearer <DAILY_CHECK_WEBHOOK_KEY>。JSON 與 log 都不帶 key。
 * 同一 reportKey 10 分鐘內不重送（CacheService，鍵與 Audit Bot 分開）。
 * 缺少 URL、非 2xx、或網路錯誤時只 Logger.log，不丟出例外，不影響送出。
 */
function sendDailyCheckWebhook_(payload) {
  payload = payload || {};
  try {
    var url = getProp_(DAILY_CHECK_WEBHOOK_URL_PROP);
    if (!url) {
      Logger.log('sendDailyCheckWebhook_: webhook 未設定');
      return { ok: false, skipped: 'no_url' };
    }
    var hookKey = getProp_(DAILY_CHECK_WEBHOOK_KEY_PROP);
    var reportKey = payload.reportKey || makeAuditReportKey_(payload.sheetRow || payload.row, payload.submittedAt || payload.time);
    var cache = null;
    try { cache = CacheService.getScriptCache(); } catch (e0) { cache = null; }
    // v34d-local：夜間檢查列號與 opening_checks 各自編號，冷卻鍵加上檢查類型避免互相擋掉；早上檢查的鍵不變。
    var ck = dailyCheckTriggerCacheKey_((payload.checkType ? payload.checkType + '|' : '') + reportKey);
    if (cache) {
      try {
        if (cache.get(ck)) {
          return { ok: true, triggered: false, cooldown: true, reportKey: reportKey, row: payload.sheetRow || payload.row };
        }
      } catch (e1) {}
    }
    var submittedAt = String(payload.submittedAt || payload.time || '').trim();
    var body = {
      type: 'daily_check_submit',
      store: String(payload.storeLabel || payload.store || '').trim(),
      checker: payload.checker || '',
      time: submittedAt,
      date: payload.date || '',
      check_time: payload.checkTime || payload.check_time || '',
      row: payload.sheetRow || payload.row || '',
      reportKey: reportKey,
      role: payload.role || '',
      message: payload.message || buildDailyCheckMessage_(payload)
    };
    // v34d-local：夜間檢查加上檢查類型欄位；早上檢查的 JSON 不變。
    if (payload.checkType) {
      body.check_type = String(payload.checkType);
      body.check_name = String(payload.checkName || '');
      body.sheet = String(payload.sheetName || '');
    }
    var resp = UrlFetchApp.fetch(url, {
      method: 'post',
      contentType: 'application/json',
      headers: {
        'Authorization': 'Bearer ' + hookKey,
        'Accept': 'application/json'
      },
      payload: JSON.stringify(body),
      muteHttpExceptions: true
    });
    var code = resp.getResponseCode();
    if (code < 200 || code >= 300) {
      Logger.log('sendDailyCheckWebhook_: webhook 回應 %s', code);
      return { ok: false, reason: 'webhook 回應 ' + code, reportKey: reportKey, row: body.row };
    }
    if (cache) {
      try { cache.put(ck, '1', DAILY_CHECK_WEBHOOK_COOLDOWN_SECONDS); } catch (e2) {}
    }
    return { ok: true, triggered: true, reportKey: reportKey, row: body.row };
  } catch (err) {
    Logger.log('sendDailyCheckWebhook_ error: %s', errMsg_(err));
    return { ok: false, reason: errMsg_(err) };
  }
}

var WEEKLY_REPORT_TAB_NAME = '週報';
/** v54：儀表板角色由 FEATURE_ROLES_V54.dashboard 決定（此物件只供舊註解參照）。 */
var WEEKLY_REPORT_ROLES = { owner: 1, manager: 1, fo_manager: 1, bo_manager: 1 };

function canViewWeeklyReport_(session) {
  return featureAllowedV54_('dashboard', session && session.role);
}

function requireWeeklyReportSession_(token) {
  var session = loadSession_(token);
  if (!session) return null;
  if (!permLoadedV110_(session) && !canViewWeeklyReport_(session)) return { forbidden: true };   // v110：權重表讀得到時只看權重（下面 canOpenHomeItem_）
  // 主畫面非 owner 不再顯示儀表板；一併擋住直接呼叫 API。
  // WEEKLY_REPORT_ROLES / canViewWeeklyReport_ / 店別範圍邏輯本身不變。
  if (!canOpenHomeItem_(session, 'dashboard')) return { forbidden: true };
  return session;
}

function weeklyPendingToken_(v) {
  var s = String(v == null ? '' : v).trim();
  return !s || s === '待補' || s === '待訽' || s === '待詢';
}

function weeklyDateYmd_(value, display) {
  var s = String(display == null ? '' : display).trim();
  var m = s.match(/(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})/);
  if (m) {
    var mm = Number(m[2]);
    var dd = Number(m[3]);
    return m[1] + '-' + (mm < 10 ? '0' : '') + mm + '-' + (dd < 10 ? '0' : '') + dd;
  }
  if (value instanceof Date && !isNaN(value.getTime())) {
    return formatDateInTz_(value, spreadsheetTimeZone_(), 'yyyy-MM-dd');
  }
  s = String(value == null ? '' : value).trim();
  m = s.match(/(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})/);
  if (m) {
    var mm2 = Number(m[2]);
    var dd2 = Number(m[3]);
    return m[1] + '-' + (mm2 < 10 ? '0' : '') + mm2 + '-' + (dd2 < 10 ? '0' : '') + dd2;
  }
  return '';
}

function weeklyIntOrText_(value, display) {
  var d = String(display == null ? '' : display).trim();
  if (weeklyPendingToken_(d) && (value === '' || value == null)) {
    return { text: d || '待補', value: null };
  }
  if (value instanceof Date && !isNaN(value.getTime())) {
    return { text: weeklyDateYmd_(value, display) || d, value: null };
  }
  if (typeof value === 'number' && isFinite(value)) {
    return { text: String(Math.round(value)), value: Math.round(value) };
  }
  var raw = d || String(value == null ? '' : value).trim();
  if (weeklyPendingToken_(raw)) return { text: raw || '待補', value: null };
  var n = parseInt(raw.replace(/[+]/g, ''), 10);
  if (isFinite(n)) return { text: String(n), value: n };
  return { text: raw, value: null };
}

function weeklyScoreChange_(value, display) {
  var raw = String(display == null || String(display).trim() === '' ? (value == null ? '' : value) : display).trim();
  if (weeklyPendingToken_(raw)) return { text: raw || '待補', delta: null, direction: 'none' };
  var m = raw.match(/^([+-]?)(\d+)$/);
  var n;
  if (m) n = parseInt((m[1] === '-' ? '-' : '') + m[2], 10);
  else if (typeof value === 'number' && isFinite(value)) n = Math.round(value);
  if (!isFinite(n)) return { text: raw, delta: null, direction: 'none' };
  var text = (n > 0 ? '+' : '') + String(n);
  var direction = n > 0 ? 'up' : (n < 0 ? 'down' : 'flat');
  return { text: text, delta: n, direction: direction };
}

function splitWeeklyList_(v) {
  var s = String(v == null ? '' : v).trim();
  if (weeklyPendingToken_(s) || s === '無') return [];
  return s.split(/[；;]/).map(function(x){ return String(x || '').trim(); }).filter(Boolean);
}

function parseWeeklyDetailRows_(v) {
  var s = String(v == null ? '' : v).trim();
  if (weeklyPendingToken_(s)) return [];
  var parts = s.split(/[,，]/);
  var out = [];
  var seen = {};
  for (var i = 0; i < parts.length; i++) {
    var t = String(parts[i] || '').trim();
    if (!t) continue;
    if (!/^\d+$/.test(t)) continue;
    var n = parseInt(t, 10);
    if (!isFinite(n) || n < 2) continue;
    if (seen[n]) continue;
    seen[n] = 1;
    out.push(n);
  }
  return out;
}

function weeklyColIndex_(headers) {
  return {
    weekStart: auditHeaderIndex_(headers, '週次起'),
    weekEnd: auditHeaderIndex_(headers, '週次迄'),
    store: auditHeaderIndex_(headers, '店'),
    auditCount: auditHeaderIndex_(headers, '稽核筆數'),
    itemCount: auditHeaderIndex_(headers, '項目數'),
    pass: auditHeaderIndex_(headers, '符合'),
    fail: auditHeaderIndex_(headers, '不符'),
    pending: auditHeaderIndex_(headers, '待人確認'),
    score: auditHeaderIndex_(headers, '平均分數'),
    rank: auditHeaderIndex_(headers, '排名'),
    repeatFail: auditHeaderIndex_(headers, '重複不符項目'),
    detailRows: auditHeaderIndex_(headers, '明細列號'),
    generatedAt: auditHeaderIndex_(headers, '產生時間'),
    rowType: auditHeaderIndex_(headers, '列類型'),
    prevScore: auditHeaderIndex_(headers, '上週分數'),
    scoreChange: auditHeaderIndex_(headers, '分數變化'),
    streakFail: auditHeaderIndex_(headers, '連續兩週不符項目'),
    planoScore: auditHeaderIndex_(headers, 'Plano 1505 分數'),
    lewisvilleScore: auditHeaderIndex_(headers, 'Lewisville 2505 分數'),
    fortworthScore: auditHeaderIndex_(headers, 'Fort Worth 3840 分數')
  };
}

function weeklyDisplay_(row, displayRow, col) {
  if (col == null || col < 0) return '';
  displayRow = displayRow || row;
  var d = displayRow && displayRow[col] != null ? String(displayRow[col]).trim() : '';
  if (d) return d;
  return auditCellText_(row, col);
}

function inferWeeklyRowType_(type, storeOrItem) {
  var t = String(type || '').trim();
  if (t === '店' || t === '項目比較') return t;
  if (findStore_(storeOrItem)) return '店';
  if (String(storeOrItem || '').trim()) return '項目比較';
  return '';
}

function readWeeklyReportPack_() {
  var sh = macWeeklySheet_();   // v90：週報在 Mac weekly_audit_reports（Audit Bot 寫；這裡用 /audit/weekly_list 唯讀，不含 TEST-auditbot- 列）；連不上 → 丟 MAC_DB_READ_UNAVAILABLE
  if (!sh) return { headers: [], values: [], displays: [], idx: weeklyColIndex_([]) };
  var lastRow = sh.getLastRow();
  var lastCol = sh.getLastColumn();
  if (lastRow < 1 || lastCol < 1) return { headers: [], values: [], displays: [], idx: weeklyColIndex_([]) };
  var range = sh.getRange(1, 1, lastRow, lastCol);
  var values = range.getValues();
  var displays = range.getDisplayValues();
  return { headers: values[0] || [], values: values, displays: displays, idx: weeklyColIndex_(values[0] || []) };
}

function mapWeeklyStoreRow_(row, displayRow, idx) {
  var name = weeklyDisplay_(row, displayRow, idx.store);
  var storeObj = findStore_(name);
  var score = weeklyIntOrText_(idx.score >= 0 ? row[idx.score] : '', weeklyDisplay_(row, displayRow, idx.score));
  var prev = weeklyIntOrText_(idx.prevScore >= 0 ? row[idx.prevScore] : '', weeklyDisplay_(row, displayRow, idx.prevScore));
  var change = weeklyScoreChange_(idx.scoreChange >= 0 ? row[idx.scoreChange] : '', weeklyDisplay_(row, displayRow, idx.scoreChange));
  var rank = weeklyIntOrText_(idx.rank >= 0 ? row[idx.rank] : '', weeklyDisplay_(row, displayRow, idx.rank));
  var auditCount = weeklyIntOrText_(idx.auditCount >= 0 ? row[idx.auditCount] : '', weeklyDisplay_(row, displayRow, idx.auditCount));
  var itemCount = weeklyIntOrText_(idx.itemCount >= 0 ? row[idx.itemCount] : '', weeklyDisplay_(row, displayRow, idx.itemCount));
  var pass = weeklyIntOrText_(idx.pass >= 0 ? row[idx.pass] : '', weeklyDisplay_(row, displayRow, idx.pass));
  var fail = weeklyIntOrText_(idx.fail >= 0 ? row[idx.fail] : '', weeklyDisplay_(row, displayRow, idx.fail));
  var pending = weeklyIntOrText_(idx.pending >= 0 ? row[idx.pending] : '', weeklyDisplay_(row, displayRow, idx.pending));
  return {
    store: (storeObj && storeObj.shortName) || name,
    storeId: storeObj ? storeObj.id : '',
    auditCount: auditCount.value,
    auditCountText: auditCount.text,
    itemCount: itemCount.value,
    itemCountText: itemCount.text,
    pass: pass.value,
    passText: pass.text,
    fail: fail.value,
    failText: fail.text,
    pending: pending.value,
    pendingText: pending.text,
    score: score.value,
    scoreText: score.text || '待補',
    rank: rank.value,
    rankText: rank.text || '待補',
    prevScore: prev.value,
    prevScoreText: prev.text || '待補',
    scoreChange: change.text,
    scoreChangeDelta: change.delta,
    scoreChangeDirection: change.direction,
    repeatFailItems: splitWeeklyList_(weeklyDisplay_(row, displayRow, idx.repeatFail)),
    streakFailItems: splitWeeklyList_(weeklyDisplay_(row, displayRow, idx.streakFail)),
    detailRows: parseWeeklyDetailRows_(weeklyDisplay_(row, displayRow, idx.detailRows)),
    weekStart: weeklyDateYmd_(idx.weekStart >= 0 ? row[idx.weekStart] : '', weeklyDisplay_(row, displayRow, idx.weekStart)),
    weekEnd: weeklyDateYmd_(idx.weekEnd >= 0 ? row[idx.weekEnd] : '', weeklyDisplay_(row, displayRow, idx.weekEnd)),
    generatedAt: weeklyDisplay_(row, displayRow, idx.generatedAt)
  };
}

function mapWeeklyItemRow_(row, displayRow, idx) {
  var plano = weeklyIntOrText_(idx.planoScore >= 0 ? row[idx.planoScore] : '', weeklyDisplay_(row, displayRow, idx.planoScore));
  var lew = weeklyIntOrText_(idx.lewisvilleScore >= 0 ? row[idx.lewisvilleScore] : '', weeklyDisplay_(row, displayRow, idx.lewisvilleScore));
  var fw = weeklyIntOrText_(idx.fortworthScore >= 0 ? row[idx.fortworthScore] : '', weeklyDisplay_(row, displayRow, idx.fortworthScore));
  var pass = weeklyIntOrText_(idx.pass >= 0 ? row[idx.pass] : '', weeklyDisplay_(row, displayRow, idx.pass));
  var fail = weeklyIntOrText_(idx.fail >= 0 ? row[idx.fail] : '', weeklyDisplay_(row, displayRow, idx.fail));
  var pending = weeklyIntOrText_(idx.pending >= 0 ? row[idx.pending] : '', weeklyDisplay_(row, displayRow, idx.pending));
  return {
    item: weeklyDisplay_(row, displayRow, idx.store),
    planoScore: plano.value,
    planoScoreText: plano.text || '待補',
    lewisvilleScore: lew.value,
    lewisvilleScoreText: lew.text || '待補',
    fortworthScore: fw.value,
    fortworthScoreText: fw.text || '待補',
    pass: pass.value,
    passText: pass.text,
    fail: fail.value,
    failText: fail.text,
    pending: pending.value,
    pendingText: pending.text,
    weekStart: weeklyDateYmd_(idx.weekStart >= 0 ? row[idx.weekStart] : '', weeklyDisplay_(row, displayRow, idx.weekStart)),
    weekEnd: weeklyDateYmd_(idx.weekEnd >= 0 ? row[idx.weekEnd] : '', weeklyDisplay_(row, displayRow, idx.weekEnd))
  };
}

function groupWeeklyReportPack_(pack) {
  var weeksMap = {};
  var order = [];
  if (!pack || !pack.values || pack.values.length < 2) return [];
  var idx = pack.idx;
  for (var r = 1; r < pack.values.length; r++) {
    var row = pack.values[r];
    if (auditRowEmpty_(row)) continue;
    var disp = pack.displays && pack.displays[r] ? pack.displays[r] : row;
    var weekStart = weeklyDateYmd_(idx.weekStart >= 0 ? row[idx.weekStart] : '', weeklyDisplay_(row, disp, idx.weekStart));
    var weekEnd = weeklyDateYmd_(idx.weekEnd >= 0 ? row[idx.weekEnd] : '', weeklyDisplay_(row, disp, idx.weekEnd));
    if (!weekStart) continue;
    var type = inferWeeklyRowType_(weeklyDisplay_(row, disp, idx.rowType), weeklyDisplay_(row, disp, idx.store));
    if (!weeksMap[weekStart]) {
      weeksMap[weekStart] = { weekStart: weekStart, weekEnd: weekEnd, generatedAt: weeklyDisplay_(row, disp, idx.generatedAt), storeRows: [], itemRows: [] };
      order.push(weekStart);
    }
    var rec = weeksMap[weekStart];
    if (weekEnd && !rec.weekEnd) rec.weekEnd = weekEnd;
    var gen = weeklyDisplay_(row, disp, idx.generatedAt);
    if (gen) rec.generatedAt = gen;
    if (type === '項目比較') rec.itemRows.push(mapWeeklyItemRow_(row, disp, idx));
    else if (type === '店') rec.storeRows.push(mapWeeklyStoreRow_(row, disp, idx));
  }
  order.sort(function(a, b){ return a < b ? 1 : (a > b ? -1 : 0); });
  var out = [];
  for (var i = 0; i < order.length; i++) out.push(weeksMap[order[i]]);
  return out;
}

function weeklyStorePlaceholders_() {
  var out = [];
  for (var i = 0; i < STORES.length; i++) {
    var s = STORES[i];
    out.push({
      store: s.shortName,
      storeId: s.id,
      auditCount: null, auditCountText: '待補',
      itemCount: null, itemCountText: '待補',
      pass: null, passText: '待補',
      fail: null, failText: '待補',
      pending: null, pendingText: '待補',
      score: null, scoreText: '待補',
      rank: null, rankText: '待補',
      prevScore: null, prevScoreText: '待補',
      scoreChange: '待補', scoreChangeDelta: null, scoreChangeDirection: 'none',
      repeatFailItems: [], streakFailItems: [], detailRows: []
    });
  }
  return out;
}

function mergeWeeklyStores_(rows) {
  var cards = weeklyStorePlaceholders_();
  rows = rows || [];
  for (var i = 0; i < rows.length; i++) {
    var rec = rows[i];
    var placed = false;
    for (var j = 0; j < cards.length; j++) {
      if ((rec.storeId && rec.storeId === cards[j].storeId) || rec.store === cards[j].store) {
        rec.store = cards[j].store;
        rec.storeId = cards[j].storeId;
        cards[j] = rec;
        placed = true;
        break;
      }
    }
    if (!placed) cards.push(rec);
  }
  return cards;
}

function weeklyTrendFromGroups_(groups) {
  var weeks = [];
  var chronological = (groups || []).slice().sort(function(a, b){ return a.weekStart < b.weekStart ? -1 : (a.weekStart > b.weekStart ? 1 : 0); });
  for (var i = 0; i < chronological.length; i++) {
    var g = chronological[i];
    var stores = mergeWeeklyStores_(g.storeRows).map(function(s){
      return { store: s.store, storeId: s.storeId, score: s.score, scoreText: s.scoreText, rank: s.rank, scoreChange: s.scoreChange, scoreChangeDirection: s.scoreChangeDirection };
    });
    weeks.push({ weekStart: g.weekStart, weekEnd: g.weekEnd, generatedAt: g.generatedAt, stores: stores });
  }
  return weeks;
}

function weeklyFlagsFromStores_(stores) {
  var flags = [];
  stores = stores || [];
  for (var i = 0; i < stores.length; i++) {
    var s = stores[i];
    if (s.streakFailItems && s.streakFailItems.length) {
      flags.push({ store: s.store, storeId: s.storeId, items: s.streakFailItems.slice() });
    }
  }
  return flags;
}

/**
 * 週報週次清單（由「店」列彙整）。成功：{ok, weeks:[{weekStart,weekEnd,generatedAt,stores:[...]}]}
 * 僅 owner / manager / supervisor。唯讀，不寫入。
 */
function getWeeklyReportWeeks(token) {
  var gate = requireWeeklyReportSession_(token);
  if (!gate) return fail_('NO_SESSION');
  if (gate.forbidden) return fail_('FORBIDDEN');
  var deniedV110 = permDenyDashViewV110_(gate, 'dash_weekly'); if (deniedV110) return deniedV110;   // v110
  try {
    var scope = dashboardStoreScope_(gate);
    var groups = groupWeeklyReportPack_(readWeeklyReportPack_());
    var weeks = weeklyTrendFromGroups_(groups).slice().sort(function(a, b){ return a.weekStart < b.weekStart ? 1 : -1; });
    weeks = filterWeeklyTrendWeeks_(weeks, scope);
    return { ok: true, weeks: weeks, scope: publicDashboardScope_(scope) };
  } catch (err) {
    Logger.log('getWeeklyReportWeeks error: %s', errMsg_(err));
    return fail_('SERVER_ERROR', errMsg_(err));
  }
}

/**
 * 指定週次的週報（店卡片、紅旗、項目比較）。成功：{ok, weekStart, weekEnd, stores, items, flags, weeks}
 * 僅 owner / manager / supervisor。唯讀，不寫入。
 */
function getWeeklyReport(token, weekStart) {
  var gate = requireWeeklyReportSession_(token);
  if (!gate) return fail_('NO_SESSION');
  if (gate.forbidden) return fail_('FORBIDDEN');
  var deniedV110 = permDenyDashViewV110_(gate, 'dash_weekly'); if (deniedV110) return deniedV110;   // v110
  try {
    var want = weeklyDateYmd_(weekStart, weekStart);
    var groups = groupWeeklyReportPack_(readWeeklyReportPack_());
    var weeks = weeklyTrendFromGroups_(groups).slice().sort(function(a, b){ return a.weekStart < b.weekStart ? 1 : -1; });
    var scope = dashboardStoreScope_(gate);
    if (!groups.length) {
      return { ok: true, weekStart: want, weekEnd: '', stores: filterWeeklyStores_(weeklyStorePlaceholders_(), scope), items: [], flags: [], weeks: [], scope: publicDashboardScope_(scope) };
    }
    var g = null;
    if (want) {
      for (var i = 0; i < groups.length; i++) {
        if (groups[i].weekStart === want) { g = groups[i]; break; }
      }
    }
    if (!g) g = groups[0];
    var stores = filterWeeklyStores_(mergeWeeklyStores_(g.storeRows), scope);
    return {
      ok: true,
      weekStart: g.weekStart,
      weekEnd: g.weekEnd,
      generatedAt: g.generatedAt,
      stores: stores,
      items: filterWeeklyItems_(g.itemRows || [], scope),
      flags: weeklyFlagsFromStores_(stores),
      weeks: filterWeeklyTrendWeeks_(weeks, scope),
      scope: publicDashboardScope_(scope)
    };
  } catch (err) {
    Logger.log('getWeeklyReport error: %s', errMsg_(err));
    return fail_('SERVER_ERROR', errMsg_(err));
  }
}

function auditDetailSortKey_(rec) {
  var s = String((rec && rec.auditResult) || '').trim();
  if (s === '不符') return 0;
  if (s === '待人確認') return 1;
  return 2;
}

/**
 * 週報門市明細：依該週「店」列的「明細列號」讀取 audit_results（驗證整數列號、略過整體列）。
 * 不符／待人確認列在前。僅 owner / manager / supervisor。唯讀，不寫入。
 */
function getWeeklyReportDetail(token, weekStart, store) {
  var gate = requireWeeklyReportSession_(token);
  if (!gate) return fail_('NO_SESSION');
  if (gate.forbidden) return fail_('FORBIDDEN');
  var deniedV110 = permDenyDashViewV110_(gate, 'dash_weekly'); if (deniedV110) return deniedV110;   // v110
  try {
    var want = weeklyDateYmd_(weekStart, weekStart);
    var storeObj = findStore_(store);
    var groups = groupWeeklyReportPack_(readWeeklyReportPack_());
    var g = null;
    for (var i = 0; i < groups.length; i++) {
      if (!want || groups[i].weekStart === want) { g = groups[i]; if (want) break; }
    }
    var scope = dashboardStoreScope_(gate);
    if (!scope.all && scope.storeId && storeObj && storeObj.id !== scope.storeId) return fail_('FORBIDDEN');
    if (!g) return { ok: true, weekStart: want, weekEnd: '', store: storeObj ? storeObj.shortName : String(store || ''), items: [], scope: publicDashboardScope_(scope) };
    var stores = filterWeeklyStores_(mergeWeeklyStores_(g.storeRows), scope);
    var rec = null;
    for (var s = 0; s < stores.length; s++) {
      if ((storeObj && stores[s].storeId === storeObj.id) || stores[s].store === String(store || '').trim() || auditStoreMatches_(storeObj, stores[s].store)) {
        rec = stores[s];
        break;
      }
    }
    if (!rec) return { ok: true, weekStart: g.weekStart, weekEnd: g.weekEnd, store: storeObj ? storeObj.shortName : String(store || ''), items: [] };
    var nums = rec.detailRows || [];
    var items = [];
    if (nums.length) {
      var pack = readAuditResultsSheetValues_();
      if (pack && pack.values && pack.values.length >= 2) {
        var idx = auditResultsColIndex_(pack.headers);
        var last = pack.sheetLastRow != null ? pack.sheetLastRow : pack.values.length;   // v89：明細列號只指試算表列
        for (var n = 0; n < nums.length; n++) {
          var rowNum = nums[n];
          if (rowNum < 2 || rowNum > last) continue;
          var row = pack.values[rowNum - 1];
          if (!row || auditRowEmpty_(row)) continue;
          var disp = pack.displays && pack.displays[rowNum - 1] ? pack.displays[rowNum - 1] : row;
          var mapped = mapAuditResultRow_(row, disp, idx);
          if (isOverallAuditItem_(mapped.item)) continue;
          items.push(mapped);
        }
      }
    }
    items.sort(function(a, b){
      var ka = auditDetailSortKey_(a);
      var kb = auditDetailSortKey_(b);
      if (ka !== kb) return ka - kb;
      return 0;
    });
    return {
      ok: true,
      weekStart: g.weekStart,
      weekEnd: g.weekEnd,
      store: rec.store,
      storeId: rec.storeId,
      items: items
    };
  } catch (err) {
    Logger.log('getWeeklyReportDetail error: %s', errMsg_(err));
    return fail_('SERVER_ERROR', errMsg_(err));
  }
}

/**
 * 產生 README 分頁列（含第 17 項與週報欄位說明）。供日後部署時同步，本環境不寫入試算表。
 */
function buildDailyCheckReadmeRows_() {
  var rows = [
    ['欄', '說明'],
    ['submission_id', '每筆送出的唯一編號（UUID）。'],
    ['送出時間', '伺服器寫入的送出時間，時區 America/Chicago，格式 yyyy-MM-dd HH:mm:ss。'],
    ['店名', '短店名，三選一：Plano 1505、Lewisville 2505、Fort Worth 3840 NE Loop 820。'],
    ['店內位置', '該店完整地址。'],
    ['日期', '檢查日期（yyyy-MM-dd）。'],
    ['檢查人', '登入帳號的 display_name，來自伺服器工作階段。'],
    ['登入帳號', 'account_id，來自伺服器工作階段。'],
    ['角色', '職稱（v54）：老闆、經理、supervisor、員工。v53 以前的列可能是 Supervisor／店員。'],
    ['角色代碼', 'role 代碼（v54）：owner / manager / fo_manager / bo_manager / front_supervisor / kitchen_supervisor。v53 以前的列可能是 supervisor／user。'],
    ['異常項目', '不良評分（Bad／Failed）的檢查項（第 1–10 項及第 17 項菜單價目表），以及錢箱金額低於 200。以「、」分隔；沒有則為「無」。第 11–16 項人數不列入異常。'],
    ['異常數', '列入異常的項目數量。'],
    ['門口招牌燈箱', '第 1 項評分：Excellent／Good／Normal／Bad／Failed。未評為 待補。Bad／Failed 列入異常。'],
    ['玻璃門入口', '第 2 項評分。規則同上。'],
    ['點餐機螢幕讀卡機', '第 3 項評分。規則同上。'],
    ['錢箱勾選', '第 5 項勾選狀態。✓ 或 待補。欄位位置不變。'],
    ['錢箱金額', '第 5 項金額（美元）。未填為 待補。低於 200 列入異常。'],
    ['POS印表機', '第 4 項評分（POS、印表機連線正常、測試印單、電話是否能撥通）。欄名不變。'],
    ['前台Cashier桌面ToGo', '第 6 項評分。'],
    ['可樂機水與冰', '第 7 項評分（可樂機的水與冰：機內的冰和冰桶的冰都已補好）。欄名不變。'],
    ['廁所', '第 8 項評分。'],
    ['廁所清潔紀錄照', '第 8 項清潔紀錄照片的 Drive 連結（1 張）。缺照為 待補。'],
    ['桌面桌椅地', '第 9 項評分。'],
    ['桌面照片1', '第 9 項照片 1 的 Drive 連結。缺照為 待補。'],
    ['桌面照片2', '第 9 項照片 2。缺照為 待補。'],
    ['桌面照片3', '第 9 項照片 3。缺照為 待補。'],
    ['地面已掃', '舊第 10 項子檢「地面已掃」評分。欄位保留不刪不改名；新送出留空。舊列仍依此欄顯示。'],
    ['地面已擦', '舊第 10 項子檢「地面已擦」評分。欄位保留不刪不改名；新送出留空。舊列仍依此欄顯示。'],
    ['地面掃照片1', '舊「地面已掃」照片 1。新送出留空。缺照為 待補。'],
    ['地面掃照片2', '舊「地面已掃」照片 2。新送出留空。'],
    ['地面掃照片3', '舊「地面已掃」照片 3。新送出留空。'],
    ['地面擦照片1', '舊「地面已擦」照片 1。新送出留空。'],
    ['地面擦照片2', '舊「地面已擦」照片 2。新送出留空。'],
    ['地面擦照片3', '舊「地面已擦」照片 3。新送出留空。'],
    ['前台服務生人數', '第 11 項人數。不列入異常。'],
    ['Cashier人數', '第 12 項人數。不列入異常。'],
    ['Full run人數', '第 13 項人數。不列入異常。'],
    ['Bus girl人數', '第 14 項人數。不列入異常。'],
    ['小籠包廚房人數', '第 15 項人數。不列入異常。'],
    ['後面炒菜廚房人數', '第 16 項人數。不列入異常。'],
    ['GPS緯度', '瀏覽器定位緯度。無定位為 待補。'],
    ['GPS經度', '瀏覽器定位經度。無定位為 待補。'],
    ['距離店家(公尺)', '與最近店家的距離（公尺）。無定位為 待補。'],
    ['定位方式', 'GPS 或 手動。'],
    ['簽名', '簽名檔 Drive 連結。'],
    ['門市來源', 'GPS 定位 或 選單選擇。'],
    ['檢查時間', '檢查時間（HH:mm）。'],
    ['菜單價目表', '第 17 項評分（菜單和價目表完整且無破損）：Excellent／Good／Normal／Bad／Failed。未評為 待補。Bad／Failed 列入異常。欄位於表尾，由 ensureOpeningChecksHeaders_ 追加。'],
    ['菜單價目表照片', '第 17 項選用照片（1 張）的 Drive 連結。缺照為 待補。'],
    ['菜單價目表 備註', '第 17 項備註（選填）。'],
    ['地面掃擦', '第 10 項合併後評分（地面已掃、已擦）：Excellent／Good／Normal／Bad／Failed。須 3 張照片才能評分。Bad／Failed 列入異常。欄位於表尾，由 ensureOpeningChecksHeaders_ 追加。新送出寫入此欄，舊「地面已掃／已擦」欄留空。'],
    ['地面掃擦 備註', '第 10 項合併後備註（選填）。'],
    ['地面掃擦照片1', '第 10 項合併後照片 1 的 Drive 連結。缺照為 待補。'],
    ['地面掃擦照片2', '第 10 項合併後照片 2。缺照為 待補。'],
    ['地面掃擦照片3', '第 10 項合併後照片 3。缺照為 待補。'],
    ['', ''],
    ['使用規則', ''],
    ['空白值', '任何未填欄位一律寫「待補」，絕不推估。'],
    ['評分項', '第 1–10 項（第 10 項為合併後的「地面已掃、已擦」）及第 17 項記評分。Bad／Failed 列入異常。錢箱不依評分列入，僅金額低於 200（或未勾選）列入異常。'],
    ['人數與金額', '第 11–16 項僅記人數，不列入異常。錢箱金額低於 200 列入異常。'],
    ['照片', '前端壓縮後存入 Drive photos 子資料夾，本欄寫入檔案連結；缺照為 待補。'],
    ['週報分頁', '分頁名稱「週報」。A–T：週次起、週次迄、店、稽核筆數、項目數、符合、不符、待人確認、平均分數、排名、重複不符項目、明細列號、產生時間、列類型、上週分數、分數變化、連續兩週不符項目、Plano 1505 分數、Lewisville 2505 分數、Fort Worth 3840 分數。列類型為「店」（每店一列）或「項目比較」（每項目一列）。第一份資料預計週一早上產生。'],
    ['週報權限', '網頁應用程式雖為 Anyone 存取，但週報 API 僅允許工作階段角色 owner、manager、supervisor（店員 user 不可）。']
  ];
  return rows;
}


var AUDIT_SCORE_DATA_START = '2026-11-12';
var DASHBOARD_STORE_MAP_PROP = 'DASHBOARD_STORE_MAP';

function resolveSessionStoreId_(session) {
  session = session || {};
  if (session.storeId) {
    var direct = findStore_(session.storeId);
    if (direct) return direct.id;
  }
  try {
    var raw = getProp_(DASHBOARD_STORE_MAP_PROP);
    if (raw) {
      var map = JSON.parse(raw);
      var key = String(session.account_id || '');
      var v = map[key] || map[key.toLowerCase()] || '';
      var mapped = findStore_(v);
      if (mapped) return mapped.id;
    }
  } catch (err) {
    Logger.log('resolveSessionStoreId_ map error: %s', errMsg_(err));
  }
  return '';
}

/**
 * owner（Todd／admin）看全部門市；manager／supervisor 僅看已對應的自家門市。
 * 目前帳號／工作階段沒有門市欄，對應來源見 DASHBOARD_STORE_MAP 或未來 verifyLogin 的 store 欄。
 */
function dashboardStoreScope_(session) {
  var role = sessionRoleV54_(session);
  if (role === 'owner' || dcReqTest_()) return { all: true, role: role, storeId: '', store: '', assigned: true };   // v70：有效 testToken → 三間店都可選
  var id = resolveSessionStoreId_(session);
  var store = id ? findStore_(id) : null;
  return {
    all: false,
    role: role,
    storeId: store ? store.id : '',
    store: store ? store.shortName : '',
    assigned: !!store
  };
}

function publicDashboardScope_(scope) {
  scope = scope || {};
  return { all: !!scope.all, role: scope.role || '', storeId: scope.storeId || '', store: scope.store || '', assigned: !!scope.assigned };
}

function storeAllowedByScope_(scope, storeVal) {
  if (!scope || scope.all) return true;
  if (!scope.assigned || !scope.storeId) return false;
  var obj = findStore_(scope.storeId);
  return !!(obj && auditStoreMatches_(obj, storeVal));
}

function filterWeeklyStores_(stores, scope) {
  stores = stores || [];
  if (!scope || scope.all) return stores;
  if (!scope.assigned) return [];
  var out = [];
  for (var i = 0; i < stores.length; i++) {
    if (storeAllowedByScope_(scope, stores[i].store) || stores[i].storeId === scope.storeId) out.push(stores[i]);
  }
  return out;
}

function filterWeeklyItems_(items, scope) {
  items = items || [];
  if (!scope || scope.all) return items;
  if (!scope.assigned) return [];
  var key = scope.storeId;
  var out = [];
  for (var i = 0; i < items.length; i++) {
    var rec = items[i];
    var copy = {
      item: rec.item,
      pass: rec.pass, passText: rec.passText,
      fail: rec.fail, failText: rec.failText,
      pending: rec.pending, pendingText: rec.pendingText,
      weekStart: rec.weekStart, weekEnd: rec.weekEnd
    };
    if (key === 'plano') { copy.planoScore = rec.planoScore; copy.planoScoreText = rec.planoScoreText; }
    else if (key === 'lewisville') { copy.lewisvilleScore = rec.lewisvilleScore; copy.lewisvilleScoreText = rec.lewisvilleScoreText; }
    else if (key === 'fortworth') { copy.fortworthScore = rec.fortworthScore; copy.fortworthScoreText = rec.fortworthScoreText; }
    out.push(copy);
  }
  return out;
}

function filterWeeklyTrendWeeks_(weeks, scope) {
  weeks = weeks || [];
  var out = [];
  for (var i = 0; i < weeks.length; i++) {
    var w = weeks[i];
    out.push({
      weekStart: w.weekStart,
      weekEnd: w.weekEnd,
      generatedAt: w.generatedAt,
      stores: filterWeeklyStores_(w.stores || [], scope)
    });
  }
  return out;
}

function chicagoTodayYmd_() {
  return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
}

function daysInMonth_(year, month) {
  return new Date(year, month, 0).getDate();
}

function pad2_(n) {
  return (n < 10 ? '0' : '') + n;
}

function dashboardParseYmd_(v) {
  if (v instanceof Date && !isNaN(v.getTime())) {
    return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  }
  return weeklyDateYmd_(v, v);
}

/** 自訂區間：須同時有合法 start、end（YYYY-MM-DD，America/Chicago／顯示文字優先）。 */
function dashboardCustomBounds_(custom) {
  if (!custom || typeof custom !== 'object') return null;
  var start = dashboardParseYmd_(custom.start != null ? custom.start : custom.startDate);
  var end = dashboardParseYmd_(custom.end != null ? custom.end : custom.endDate);
  if (!start || !end) return null;
  if (start > end) {
    var tmp = start;
    start = end;
    end = tmp;
  }
  return { key: 'custom', start: start, end: end };
}

function dashboardResolveBounds_(rangeKey, custom) {
  var customBounds = dashboardCustomBounds_(custom);
  if (customBounds) return customBounds;
  return dashboardRangeBounds_(rangeKey);
}

function dashboardRangeBounds_(rangeKey) {
  var today = chicagoTodayYmd_();
  var parts = today.split('-');
  var y = Number(parts[0]);
  var m = Number(parts[1]);
  var key = String(rangeKey || 'ytd').trim();
  if (key === 'last_month') {
    var pm = m - 1;
    var py = y;
    if (pm < 1) { pm = 12; py--; }
    return { key: key, start: py + '-' + pad2_(pm) + '-01', end: py + '-' + pad2_(pm) + '-' + pad2_(daysInMonth_(py, pm)) };
  }
  if (key === 'prev_month') {
    var pm2 = m - 2;
    var py2 = y;
    while (pm2 < 1) { pm2 += 12; py2--; }
    return { key: key, start: py2 + '-' + pad2_(pm2) + '-01', end: py2 + '-' + pad2_(pm2) + '-' + pad2_(daysInMonth_(py2, pm2)) };
  }
  return { key: 'ytd', start: y + '-01-01', end: today };
}

function ymdInRange_(ymd, start, end) {
  if (!ymd) return false;
  if (start && ymd < start) return false;
  if (end && ymd > end) return false;
  return true;
}

function collectCompletedAuditScores_(scope) {
  var pack = readAuditResultsSheetValues_();
  if (!pack || !pack.values || pack.values.length < 2) return [];
  var idx = auditResultsColIndex_(pack.headers);
  var out = [];
  for (var r = 1; r < pack.values.length; r++) {
    var row = pack.values[r];
    if (auditRowEmpty_(row)) continue;
    var disp = pack.displays && pack.displays[r] ? pack.displays[r] : row;
    var mapped = mapAuditResultRow_(row, disp, idx);
    if (!isCompletedOverallRow_(mapped)) continue;
    if (!storeAllowedByScope_(scope, mapped.store)) continue;
    var storeObj = findStore_(mapped.store);
    var ymd = auditGroupingDateYmd_(mapped);
    out.push({
      date: ymd,
      store: storeObj ? storeObj.shortName : mapped.store,
      storeId: storeObj ? storeObj.id : '',
      score: mapped.score,
      scoreText: mapped.scoreText || '待補',
      auditTime: mapped.auditTime,
      sourceRef: mapped.sourceRef,
      inspector: mapped.inspector
    });
  }
  out.sort(function(a, b){
    if (a.date < b.date) return -1;
    if (a.date > b.date) return 1;
    if (a.auditTime < b.auditTime) return -1;
    if (a.auditTime > b.auditTime) return 1;
    return 0;
  });
  return out;
}

function allowedDashboardStores_(scope) {
  if (!scope || scope.all) return STORES.slice();
  if (!scope.assigned) return [];
  var found = findStore_(scope.storeId);
  return found ? [found] : [];
}

/**
 * 儀表板權限與門市範圍。成功：{ok, scope, stores, dataStart}
 */
function getDashboardMeta(token) {
  var gate = requireWeeklyReportSession_(token);
  if (!gate) return fail_('NO_SESSION');
  if (gate.forbidden) return fail_('FORBIDDEN');
  var scope = dashboardStoreScope_(gate);
  var stores = allowedDashboardStores_(scope).map(function(s){ return { id: s.id, shortName: s.shortName, name: s.name }; });
  return { ok: true, scope: publicDashboardScope_(scope), stores: stores, dataStart: AUDIT_SCORE_DATA_START };
}

/**
 * 每日比較：已完成整體列的得分（N），依送出日期分組。空白得分為待補，不推估。
 */
function getDailyComparison(token, rangeKey, custom) {
  var gate = requireWeeklyReportSession_(token);
  if (!gate) return fail_('NO_SESSION');
  if (gate.forbidden) return fail_('FORBIDDEN');
  var deniedV110 = permDenyDashViewV110_(gate, 'dash_daily'); if (deniedV110) return deniedV110;   // v110
  try {
    var scope = dashboardStoreScope_(gate);
    var bounds = dashboardResolveBounds_(rangeKey, custom);
    var rows = collectCompletedAuditScores_(scope);
    var daysMap = {};
    var dayOrder = [];
    for (var i = 0; i < rows.length; i++) {
      var rec = rows[i];
      if (!ymdInRange_(rec.date, bounds.start, bounds.end)) continue;
      if (!rec.date) continue;
      if (rec.date < AUDIT_SCORE_DATA_START) continue;
      if (!daysMap[rec.date]) {
        daysMap[rec.date] = { date: rec.date, audits: [] };
        dayOrder.push(rec.date);
      }
      daysMap[rec.date].audits.push(rec);
    }
    dayOrder.sort();
    var days = [];
    for (var d = 0; d < dayOrder.length; d++) days.push(daysMap[dayOrder[d]]);
    return {
      ok: true,
      range: bounds.key,
      start: bounds.start,
      end: bounds.end,
      dataStart: AUDIT_SCORE_DATA_START,
      days: days,
      points: rows.filter(function(r){ return r.date && r.date >= AUDIT_SCORE_DATA_START && ymdInRange_(r.date, bounds.start, bounds.end); }),
      stores: allowedDashboardStores_(scope).map(function(s){ return { id: s.id, shortName: s.shortName }; }),
      scope: publicDashboardScope_(scope),
      empty: days.length === 0
    };
  } catch (err) {
    Logger.log('getDailyComparison error: %s', errMsg_(err));
    return fail_('SERVER_ERROR', errMsg_(err));
  }
}

function seriesForStore_(rows, storeId, start, end) {
  var out = [];
  for (var i = 0; i < rows.length; i++) {
    var rec = rows[i];
    if (storeId && rec.storeId !== storeId) continue;
    if (!rec.date || rec.date < AUDIT_SCORE_DATA_START) continue;
    if (!ymdInRange_(rec.date, start, end)) continue;
    out.push({ date: rec.date, score: rec.score, scoreText: rec.scoreText || '待補', auditTime: rec.auditTime, sourceRef: rec.sourceRef });
  }
  return out;
}

/**
 * 單店趨勢。rangeKey: last_month | prev_month | ytd
 */
function getStoreTrend(token, store, rangeKey, custom) {
  var gate = requireWeeklyReportSession_(token);
  if (!gate) return fail_('NO_SESSION');
  if (gate.forbidden) return fail_('FORBIDDEN');
  var deniedV110 = permDenyDashViewV110_(gate, 'dash_store'); if (deniedV110) return deniedV110;   // v110
  try {
    var scope = dashboardStoreScope_(gate);
    var storeObj = findStore_(store) || (scope.storeId ? findStore_(scope.storeId) : null);
    if (!storeObj && allowedDashboardStores_(scope).length === 1) storeObj = allowedDashboardStores_(scope)[0];
    if (!storeObj) {
      var emptyBounds = dashboardResolveBounds_(rangeKey, custom);
      return { ok: true, range: emptyBounds.key, start: emptyBounds.start, end: emptyBounds.end, store: '', storeId: '', points: [], empty: true, scope: publicDashboardScope_(scope), dataStart: AUDIT_SCORE_DATA_START };
    }
    if (!storeAllowedByScope_(scope, storeObj.shortName)) return fail_('FORBIDDEN');
    var bounds = dashboardResolveBounds_(rangeKey, custom);
    var rows = collectCompletedAuditScores_(scope);
    var points = seriesForStore_(rows, storeObj.id, bounds.start, bounds.end);
    return {
      ok: true,
      range: bounds.key,
      start: bounds.start,
      end: bounds.end,
      dataStart: AUDIT_SCORE_DATA_START,
      store: storeObj.shortName,
      storeId: storeObj.id,
      points: points,
      empty: points.length === 0,
      scope: publicDashboardScope_(scope)
    };
  } catch (err) {
    Logger.log('getStoreTrend error: %s', errMsg_(err));
    return fail_('SERVER_ERROR', errMsg_(err));
  }
}

/**
 * 三店比較（權限範圍內的門市）。rangeKey 同單店趨勢。
 */
function getThreeStoreComparison(token, rangeKey, custom) {
  var gate = requireWeeklyReportSession_(token);
  if (!gate) return fail_('NO_SESSION');
  if (gate.forbidden) return fail_('FORBIDDEN');
  var deniedV110 = permDenyDashViewV110_(gate, 'dash_compare'); if (deniedV110) return deniedV110;   // v110
  try {
    var scope = dashboardStoreScope_(gate);
    var bounds = dashboardResolveBounds_(rangeKey, custom);
    var rows = collectCompletedAuditScores_(scope);
    var allowed = allowedDashboardStores_(scope);
    var stores = [];
    for (var i = 0; i < allowed.length; i++) {
      var st = allowed[i];
      var points = seriesForStore_(rows, st.id, bounds.start, bounds.end);
      stores.push({ store: st.shortName, storeId: st.id, points: points });
    }
    var any = false;
    for (var j = 0; j < stores.length; j++) if (stores[j].points.length) any = true;
    return {
      ok: true,
      range: bounds.key,
      start: bounds.start,
      end: bounds.end,
      dataStart: AUDIT_SCORE_DATA_START,
      stores: stores,
      empty: !any,
      scope: publicDashboardScope_(scope)
    };
  } catch (err) {
    Logger.log('getThreeStoreComparison error: %s', errMsg_(err));
    return fail_('SERVER_ERROR', errMsg_(err));
  }
}



var AUDIT_VERDICT_HEADERS = ['主管判定', '判定主管', '判定時間'];
var AUDIT_VERDICT_VALUES = { Pass: 1, Fail: 1 };
var AUDIT_VERDICT_ITEM = '主管判定';
var AUDIT_REVIEW_HEADERS = ['審核狀態', '審核人', '審核開始時間'];
var AUDIT_REVIEW_STATUS = '審核中';
var AUDIT_REVIEW_TTL_MS = 30 * 60 * 1000;
var PHOTO_DATA_URL_MAX_BYTES = 4 * 1024 * 1024;


function requireAuditResultsAccess_(token) {
  var session = loadSession_(token);
  if (!session) return fail_('NO_SESSION');
  // owner／manager：home-item allowlist 含 audit_results 或 restaurant_audit。
  // supervisor／user：兩者皆無，會被拒絕。
  if (canOpenHomeItem_(session, 'audit_results') || canOpenHomeItem_(session, 'restaurant_audit')) return session;
  var denied = denyUnlessHomeItem_(session, 'audit_results');
  if (denied) return denied;
  return session;
}

function isAllowedVerdictStore_(storeVal) {
  var obj = findStore_(storeVal);
  return !!(obj && (obj.id === 'plano' || obj.id === 'lewisville' || obj.id === 'fortworth'));
}

function verdictStoreFilter_(store) {
  var key = String(store || '').trim();
  if (!key || key === 'all' || key === '全部門市') return null;
  var obj = findStore_(key);
  if (!obj || !isAllowedVerdictStore_(obj.shortName || obj.id)) return false;
  return obj;
}

function normalizeManagerVerdict_(v) {
  var s = String(v == null ? '' : v).trim();
  return AUDIT_VERDICT_VALUES[s] ? s : '';
}

function openingCheckSourceRef_(sheetRow, submittedAt) {
  var row = parseInt(sheetRow, 10);
  var ts = String(submittedAt || '').trim();
  if (isFinite(row) && row > 0 && ts) return '第' + row + '列｜' + ts;
  if (isFinite(row) && row > 0) return '第' + row + '列';
  return ts;
}

function auditItemMatchKey_(name) {
  return String(name || '').replace(/（[^）]*）/g, '').replace(/\([^)]*\)/g, '').replace(/\s+/g, '').trim();
}

function auditRecMatchesCheckItem_(rec, item) {
  if (!rec || !item) return false;
  var itemName = String(rec.item || '').trim();
  if (!itemName || isOverallAuditItem_(itemName) || itemName === AUDIT_VERDICT_ITEM) return false;
  var a = auditItemMatchKey_(itemName);
  var keys = [item.key, item.label, auditItemMatchKey_(item.label)];
  if (item.key === '錢箱勾選' || item.key === '錢箱金額' || (item.label && String(item.label).indexOf('錢箱') >= 0) || item.amount !== '' || item.checked) {
    keys.push('錢箱');
  }
  for (var i = 0; i < keys.length; i++) {
    var k = auditItemMatchKey_(keys[i]);
    if (!k || !a) continue;
    if (k === a || k.indexOf(a) >= 0 || a.indexOf(k) >= 0) return true;
  }
  return false;
}

/**
 * 讀取 opening_checks 送出清單（僅三家門市），並附上 audit_results 的主管判定。
 * 現有 稽核結果 篩選（目前為所選店別；無日期篩選）維持不變，只在通過篩選的列上分組。
 * 唯讀，不呼叫 ensure*Headers_。
 */
function readOpeningCheckVerdictList_(store, limit) {
  limit = parseInt(limit, 10);
  if (!isFinite(limit) || limit <= 0) limit = AUDIT_RESULTS_LIMIT_DEFAULT;
  if (limit > 200) limit = 200;

  var storeFilter = verdictStoreFilter_(store);
  if (storeFilter === false) return [];

  var sh = dailyPgSheet_('opening');   // v86：只讀 Mac Postgres（opening_checks）
  if (!sh) return [];
  var lastRow = sh.getLastRow();
  var lastCol = sh.getLastColumn();
  if (lastRow < 2 || lastCol < 1) return [];

  var dataRange = sh.getRange(1, 1, lastRow, lastCol);
  var values = dataRange.getValues();
  var displays = dataRange.getDisplayValues();
  wallClockMergeValues_(values, displays); // v58
  if (!values || values.length < 2) return [];
  var idx = openingCheckListIndexes_(values[0]);
  var out = [];
  for (var r = 1; r < values.length; r++) {
    var row = values[r];
    if (auditRowEmpty_(row)) continue;
    var storeVal = auditCellText_(row, idx.store);
    if (!isAllowedVerdictStore_(storeVal)) continue;
    if (storeFilter && !auditStoreMatches_(storeFilter, storeVal)) continue;
    var displayRow = displays[r] || row;
    var ymd = openingCheckRowDateYmd_(displayRow, idx) || openingCheckRowDateYmd_(row, idx);
    var submittedDisplay = '';
    if (idx.submitted >= 0) {
      submittedDisplay = String(displayRow[idx.submitted] == null ? '' : displayRow[idx.submitted]).trim();
      if (!submittedDisplay) submittedDisplay = formatAuditTime_(row[idx.submitted]);
    }
    var countRaw = idx.anomalyCount >= 0 ? row[idx.anomalyCount] : '';
    var count = parseInt(countRaw, 10);
    if (!isFinite(count)) count = 0;
    var sheetRow = r + 1;
    out.push({
      sheetRow: sheetRow,
      store: storeVal,
      location: auditCellText_(row, idx.location),
      date: ymd || '',
      inspector: auditCellText_(row, idx.inspector),
      role: auditCellText_(row, idx.role),
      submitted: submittedDisplay,
      checkTime: formatCheckTimeCell_(idx.checkTime >= 0 ? row[idx.checkTime] : ''),
      anomalyCount: count,
      anomalies: auditCellText_(row, idx.anomalies),
      reportKey: makeAuditReportKey_(sheetRow, submittedDisplay),
      sourceRef: openingCheckSourceRef_(sheetRow, submittedDisplay),
      verdict: '',
      verdictBy: '',
      verdictAt: '',
      reviewStatus: '',
      reviewBy: '',
      reviewAt: '',
      reviewActive: false
    });
  }
  out.sort(function(a, b) {
    var da = String(a.date || '');
    var db = String(b.date || '');
    if (db !== da) return db < da ? -1 : 1;
    var ta = String(a.submitted || a.checkTime || '');
    var tb = String(b.submitted || b.checkTime || '');
    if (tb !== ta) return tb < ta ? -1 : 1;
    return (b.sheetRow || 0) - (a.sheetRow || 0);
  });
  if (out.length > limit) out = out.slice(0, limit);
  attachOpeningCheckAuditFlags_(out);
  attachOpeningCheckVerdicts_(out);
  return out;
}

function attachOpeningCheckVerdicts_(rows) {
  if (!rows || !rows.length) return;
  var pack;
  try { pack = readAuditResultsSheetValues_(); } catch (err) {
    Logger.log('attachOpeningCheckVerdicts_ error: %s', errMsg_(err));
    return;
  }
  if (!pack || !pack.values || pack.values.length < 2) return;
  var idx = auditResultsColIndex_(pack.headers);
  var vIdx = auditVerdictColIndex_(pack.headers);
  var rIdx = auditReviewColIndex_(pack.headers);
  if (idx.source < 0 && idx.item < 0) return;
  for (var i = 0; i < rows.length; i++) {
    var rec = rows[i];
    var picked = pickVerdictRowForReport_(pack, idx, rec.sheetRow, rec.submitted);
    if (!picked) continue;
    rec.verdict = normalizeManagerVerdict_(auditCellText_(picked.row, vIdx.verdict));
    rec.verdictBy = vIdx.by >= 0 ? auditCellText_(picked.row, vIdx.by) : '';
    rec.verdictAt = vIdx.at >= 0 ? (auditDisplayCell_(picked.row, picked.disp, vIdx.at) || formatAuditTime_(picked.row[vIdx.at])) : '';
    rec.verdictRow = picked.sheetRow;
    rec.reviewStatus = rIdx.status >= 0 ? auditCellText_(picked.row, rIdx.status) : '';
    rec.reviewBy = rIdx.by >= 0 ? auditCellText_(picked.row, rIdx.by) : '';
    rec.reviewAt = rIdx.at >= 0 ? (auditDisplayCell_(picked.row, picked.disp, rIdx.at) || formatAuditTime_(picked.row[rIdx.at])) : '';
    rec.reviewActive = isReviewActive_(rec.reviewStatus, (rIdx.at >= 0 && picked.row[rIdx.at] != null && String(picked.row[rIdx.at]).trim() !== '') ? picked.row[rIdx.at] : rec.reviewAt);
  }
}

function auditVerdictColIndex_(headers) {
  return {
    verdict: auditHeaderIndex_(headers, '主管判定'),
    by: auditHeaderIndex_(headers, '判定主管'),
    at: auditHeaderIndex_(headers, '判定時間')
  };
}

function pickVerdictRowForReport_(pack, idx, sheetRow, submittedAt) {
  var overall = null;
  var fallback = null;
  for (var r = 1; r < pack.values.length; r++) {
    var row = pack.values[r];
    if (auditRowEmpty_(row)) continue;
    var disp = pack.displays && pack.displays[r] ? pack.displays[r] : row;
    var source = idx.source >= 0 ? String((disp[idx.source] != null ? disp[idx.source] : row[idx.source]) || '').trim() : '';
    if (!auditSourceMatchesReport_(source, sheetRow, submittedAt)) continue;
    var item = idx.item >= 0 ? auditCellText_(row, idx.item) : '';
    var found = { row: row, disp: disp, sheetRow: r + 1, item: item };
    if (isOverallAuditItem_(item)) overall = found;
    else if (item === AUDIT_VERDICT_ITEM) fallback = found;
  }
  return overall || fallback;
}

function matchAuditResultsToItems_(items, auditRecs) {
  items = items || [];
  auditRecs = auditRecs || [];
  var used = {};
  for (var i = 0; i < items.length; i++) {
    var item = items[i];
    item.audit = null;
    for (var j = 0; j < auditRecs.length; j++) {
      if (used[j]) continue;
      if (auditRecMatchesCheckItem_(auditRecs[j], item)) {
        item.audit = auditRecs[j];
        used[j] = true;
        break;
      }
    }
  }
  var extra = [];
  for (var k = 0; k < auditRecs.length; k++) {
    if (used[k]) continue;
    var rec = auditRecs[k];
    var name = String((rec && rec.item) || '').trim();
    if (!name || isOverallAuditItem_(name) || name === AUDIT_VERDICT_ITEM) continue;
    extra.push(rec);
  }
  return extra;
}

function readOpeningCheckDetailRow_(sheetRow) {
  var n = parseInt(sheetRow, 10);
  if (!isFinite(n) || n < 2) return null;
  var sh = dailyPgSheet_('opening');   // v86：只讀 Mac Postgres（opening_checks）
  if (!sh) return null;
  var lastRow = sh.getLastRow();
  var lastCol = sh.getLastColumn();
  if (n > lastRow || lastCol < 1) return null;
  var values = sh.getRange(1, 1, n, lastCol).getValues();
  var displays = sh.getRange(1, 1, n, lastCol).getDisplayValues();
  wallClockMergeValues_(values, displays); // v58
  var headers = values[0];
  var row = values[n - 1];
  if (auditRowEmpty_(row)) return null;
  var idx = openingCheckListIndexes_(headers);
  var displayRow = displays[n - 1] || row;
  var storeVal = auditCellText_(row, idx.store);
  if (!isAllowedVerdictStore_(storeVal)) return null;
  var ymd = openingCheckRowDateYmd_(displayRow, idx) || openingCheckRowDateYmd_(row, idx);
  var submittedDisplay = '';
  if (idx.submitted >= 0) {
    submittedDisplay = String(displayRow[idx.submitted] == null ? '' : displayRow[idx.submitted]).trim();
    if (!submittedDisplay) submittedDisplay = formatAuditTime_(row[idx.submitted]);
  }
  var report = openingCheckReportFromRow_(row, idx, ymd, storeVal, {
    sheetRow: n,
    submittedDisplay: submittedDisplay
  });
  report.sourceRef = openingCheckSourceRef_(n, submittedDisplay);
  attachOpeningCheckAuditFlags_([report]);
  attachOpeningCheckVerdicts_([report]);
  var auditRecs = [];
  if (report.auditOverall) auditRecs.push(report.auditOverall);
  // flags do not attach item rows; load them
  var classified = findAuditStatusForReport_(n, submittedDisplay);
  if (classified) {
    report.auditState = classified.state || report.auditState;
    report.auditOverall = classified.overall || report.auditOverall;
    report.auditItemCount = classified.itemCount || classified.photoCount || 0;
    report.auditExtra = matchAuditResultsToItems_(report.items, classified.photos || []);
  } else {
    report.auditExtra = matchAuditResultsToItems_(report.items, []);
  }
  return report;
}

/**
 * 讀取一份 opening_checks 完整報告，並附上 Audit Bot 各項結果與主管判定。
 * 僅 owner／manager（與稽核結果／餐館 Audit 頁相同權限），且僅三家門市。
 * 開啟時先在 audit_results 的整體／主管判定列寫入 R/S/T 審核中標記（不使用欄 K）。
 * 若他人持有未過期標記，仍回傳報告供檢視，並標示 reviewHeldByOther。
 * 成功：{ok:true, report:{...}}
 */
function getOpeningCheckDetail(token, row) {
  var session = requireAuditResultsAccess_(token);
  if (!session || session.ok === false) return session;
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return fail_('BUSY');
  try {
    var report = readOpeningCheckDetailRow_(row);
    if (!report) return fail_('BAD_REQUEST', '找不到這份檢查紀錄');
    var review = claimOpeningCheckReviewLocked_(session, report);
    if (review && review.ok === false) return review;
    applyReviewFields_(report, review);
    return { ok: true, report: report };
  } catch (err) {
    Logger.log('getOpeningCheckDetail error: %s', errMsg_(err));
    return fail_('SERVER_ERROR', errMsg_(err));
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}

/**
 * 在 audit_results 表頭列尾端追加判定欄（若尚未存在）。不重排、不改名、不改 A–N 既有欄。
 */
function ensureAuditVerdictHeaders_(sh) {
  var last = Math.max(sh.getLastColumn(), 1);
  var existing = sh.getRange(1, 1, 1, last).getValues()[0];
  var len = existing.length;
  while (len > 0 && String(existing[len - 1] || '') === '') len--;
  var allHeaders = AUDIT_VERDICT_HEADERS.concat(AUDIT_REVIEW_HEADERS);
  var missing = [];
  for (var i = 0; i < allHeaders.length; i++) {
    if (auditHeaderIndex_(existing, allHeaders[i]) < 0) missing.push(allHeaders[i]);
  }
  if (!missing.length) return;
  sh.getRange(1, len + 1, 1, missing.length).setValues([missing]);
  Logger.log('ensureAuditVerdictHeaders_ appended columns from %s: %s', len + 1, missing.join(','));
}

/**
 * 寫入主管判定（Pass／Fail）到 audit_results。
 * 優先寫在 C 相符且 E=整體 的列；若尚無整體列則追加一列 E=主管判定。
 * 再判定時覆寫同一列的三個新欄，不動 A–N 既有值與格式。
 */
function setManagerVerdict(token, row, verdict) {
  var session = requireAuditResultsAccess_(token);
  if (!session || session.ok === false) return session;
  var want = normalizeManagerVerdict_(verdict);
  if (!want) return fail_('BAD_REQUEST', '判定必須是 Pass 或 Fail');
  var sheetRow = parseInt(row, 10);
  if (!isFinite(sheetRow) || sheetRow < 2) return fail_('BAD_REQUEST', '無效的檢查列號');

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return fail_('BUSY');
  try {
    var report = readOpeningCheckDetailRow_(sheetRow);
    if (!report) return fail_('BAD_REQUEST', '找不到這份檢查紀錄');
    var when = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
    var who = String(session.display_name || session.account_id || '').trim();
    var sourceRef = report.sourceRef || openingCheckSourceRef_(sheetRow, report.submitted);

    // v89：只寫 Mac（/audit/verdict_write 只改既有列的判定欄）；試算表 audit_results 不再寫入、不新增列。
    var pack = readAuditTabValues_(AUDIT_RESULTS_TAB_NAME);
    var idx = auditResultsColIndex_(pack.headers);
    var picked = pickVerdictRowForReport_(pack, idx, sheetRow, report.submitted);
    var key = picked ? auditMacKeyForRow_(pack, picked.sheetRow) : null;
    if (!key) return fail_(picked ? 'AUDIT_ROW_READ_ONLY' : 'AUDIT_NOT_READY');
    var wr = auditVerdictWrite_(key, { manager_verdict: want, verdict_manager: who, verdict_at: when, review_status: '' });
    if (!wr.ok) return fail_(wr.code);
    if (wr.updated !== 1) return fail_('AUDIT_NOT_READY');
    return {
      ok: true,
      sheetRow: sheetRow,
      sourceRef: sourceRef,
      verdict: want,
      verdictBy: who,
      verdictAt: when,
      reviewStatus: '',
      reviewActive: false,
      reviewHeldByOther: false,
      reviewMine: false
    };
  } catch (err) {
    Logger.log('setManagerVerdict error: %s', errMsg_(err));
    return fail_('SERVER_ERROR', errMsg_(err));
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}

function auditReviewColIndex_(headers) {
  return {
    status: auditHeaderIndex_(headers, '審核狀態'),
    by: auditHeaderIndex_(headers, '審核人'),
    at: auditHeaderIndex_(headers, '審核開始時間')
  };
}

function reviewerDisplayName_(session) {
  session = session || {};
  return String(session.display_name || session.account_id || '').trim();
}

function isSameReviewer_(session, name) {
  var held = String(name == null ? '' : name).trim();
  if (!held) return false;
  session = session || {};
  var names = [session.display_name, session.account_id];
  for (var i = 0; i < names.length; i++) {
    if (String(names[i] == null ? '' : names[i]).trim() === held) return true;
  }
  return false;
}

function reviewStartMs_(v) {
  if (v instanceof Date && !isNaN(v.getTime())) return v.getTime();
  var s = String(v == null ? '' : v).trim();
  if (!s) return 0;
  var m = s.match(/^(\d{4})-(\d{2})-(\d{2})[ T](\d{2}):(\d{2})(?::(\d{2}))?/);
  if (m) {
    return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]), Number(m[4]), Number(m[5]), Number(m[6] || 0)).getTime();
  }
  var t = typeof auditTimeMs_ === 'function' ? auditTimeMs_(v) : 0;
  return t || 0;
}

function isReviewActive_(status, startedAt) {
  if (String(status || '').trim() !== AUDIT_REVIEW_STATUS) return false;
  var ms = reviewStartMs_(startedAt);
  if (!ms) return false;
  var age = Date.now() - ms;
  if (age < 0) return true;
  return age < AUDIT_REVIEW_TTL_MS;
}

function reviewPayload_(status, by, at, mine, heldByOther, targetRow) {
  return {
    ok: true,
    reviewStatus: status || '',
    reviewBy: by || '',
    reviewAt: at || '',
    reviewActive: isReviewActive_(status, at),
    reviewMine: !!mine,
    reviewHeldByOther: !!heldByOther,
    reviewRow: targetRow || 0
  };
}

function applyReviewFields_(report, review) {
  if (!report || !review) return report;
  report.reviewStatus = review.reviewStatus || '';
  report.reviewBy = review.reviewBy || '';
  report.reviewAt = review.reviewAt || '';
  report.reviewActive = !!review.reviewActive;
  report.reviewMine = !!review.reviewMine;
  report.reviewHeldByOther = !!review.reviewHeldByOther;
  if (review.reviewRow) report.reviewRow = review.reviewRow;
  return report;
}

/**
 * 在整體列或主管判定列寫入審核中標記。若列不存在，以 setManagerVerdict 相同方式新增 E=主管判定。
 * 呼叫端必須已取得 LockService。不使用欄 K。
 */
function claimOpeningCheckReviewLocked_(session, report) {
  // v89：審核鎖寫在 Mac 的整體（或主管判定）列；沒有 Mac 列（稽核還沒寫進來）就不上鎖、不新增列；試算表舊列只讀。
  var pack;
  try { pack = readAuditTabValues_(AUDIT_RESULTS_TAB_NAME); } catch (eP) {
    Logger.log('claimOpeningCheckReviewLocked_ read: %s', errMsg_(eP));
    return reviewPayload_('', '', '', false, false, 0);
  }
  if (!pack || !pack.values || !pack.values.length) return reviewPayload_('', '', '', false, false, 0);
  var headers = pack.headers;
  var idx = auditResultsColIndex_(headers);
  var rIdx = auditReviewColIndex_(headers);
  if (rIdx.status < 0 || rIdx.by < 0 || rIdx.at < 0) return reviewPayload_('', '', '', false, false, 0);

  var sheetRow = report.sheetRow;
  var picked = pickVerdictRowForReport_(pack, idx, sheetRow, report.submitted);
  var nowStr = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
  var who = reviewerDisplayName_(session);
  var sourceRef = report.sourceRef || openingCheckSourceRef_(sheetRow, report.submitted);

  if (picked) {
    var status = auditCellText_(picked.row, rIdx.status);
    var by = auditCellText_(picked.row, rIdx.by);
    var atRaw = picked.row[rIdx.at];
    var atDisp = auditDisplayCell_(picked.row, picked.disp, rIdx.at) || formatAuditTime_(atRaw);
    var started = (atRaw != null && String(atRaw).trim() !== '') ? atRaw : atDisp;
    if (isReviewActive_(status, started) && !isSameReviewer_(session, by)) {
      return reviewPayload_(status, by, atDisp, false, true, picked.sheetRow);
    }
    if (isReviewActive_(status, started) && isSameReviewer_(session, by)) {
      return reviewPayload_(status, by, atDisp, true, false, picked.sheetRow);
    }
    var key = auditMacKeyForRow_(pack, picked.sheetRow);
    if (!key) return reviewPayload_(status, by, atDisp, false, false, picked.sheetRow);   // 試算表舊列：唯讀，不上鎖
    var atText = (atRaw == null) ? '' : String(atRaw).trim();
    var wr = auditVerdictWrite_(key, { review_status: AUDIT_REVIEW_STATUS, reviewer: who, review_started_at: nowStr },
                                { review_status: status, reviewer: by, review_started_at: atText });
    if (!wr.ok) return reviewPayload_(status, by, atDisp, false, false, picked.sheetRow);
    if (wr.updated !== 1) {   // 讀完到寫入之間別人先上鎖了
      var cur = wr.row || {};
      var mineNow = isSameReviewer_(session, cur.reviewer);
      var activeNow = isReviewActive_(cur.review_status, cur.review_started_at);
      return reviewPayload_(cur.review_status || '', cur.reviewer || '', cur.review_started_at || '', activeNow && mineNow, activeNow && !mineNow, picked.sheetRow);
    }
    return reviewPayload_(AUDIT_REVIEW_STATUS, who, nowStr, true, false, picked.sheetRow);
  }
  return reviewPayload_('', '', '', false, false, 0);   // v89：還沒有稽核列 → 不新增「主管判定」列、不上鎖
}

/**
 * 離開報告時釋放審核中標記。僅當同一使用者持有時清除 R/S/T。
 * 成功：{ok:true, released:true|false}
 */
function releaseOpeningCheckReview(token, row) {
  var session = requireAuditResultsAccess_(token);
  if (!session || session.ok === false) return session;
  var sheetRow = parseInt(row, 10);
  if (!isFinite(sheetRow) || sheetRow < 2) return fail_('BAD_REQUEST', '無效的檢查列號');

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return fail_('BUSY');
  try {
    var report = readOpeningCheckDetailRow_(sheetRow);
    if (!report) return fail_('BAD_REQUEST', '找不到這份檢查紀錄');
    var pack = readAuditTabValues_(AUDIT_RESULTS_TAB_NAME);   // v89：審核鎖在 Mac
    var headers = pack.headers;
    var idx = auditResultsColIndex_(headers);
    var rIdx = auditReviewColIndex_(headers);
    if (rIdx.status < 0) return { ok: true, released: false, sheetRow: sheetRow };
    var picked = pickVerdictRowForReport_(pack, idx, sheetRow, report.submitted);
    if (!picked) return { ok: true, released: false, sheetRow: sheetRow };
    var status = auditCellText_(picked.row, rIdx.status);
    var by = rIdx.by >= 0 ? auditCellText_(picked.row, rIdx.by) : '';
    if (String(status || '').trim() !== AUDIT_REVIEW_STATUS) return { ok: true, released: false, sheetRow: sheetRow };
    if (!isSameReviewer_(session, by)) return { ok: true, released: false, sheetRow: sheetRow };
    var key = auditMacKeyForRow_(pack, picked.sheetRow);
    if (!key) return { ok: true, released: false, sheetRow: sheetRow };
    var wr = auditVerdictWrite_(key, { review_status: '', reviewer: '', review_started_at: '' }, { review_status: AUDIT_REVIEW_STATUS, reviewer: by });
    return { ok: true, released: !!(wr.ok && wr.updated === 1), sheetRow: sheetRow };
  } catch (err) {
    Logger.log('releaseOpeningCheckReview error: %s', errMsg_(err));
    return fail_('SERVER_ERROR', errMsg_(err));
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}

function extractDriveFileId_(s) {
  var t = String(s == null ? '' : s).trim();
  if (!t || /^data:/i.test(t)) return '';
  var m = t.match(/\/d\/([a-zA-Z0-9_-]{10,})/) || t.match(/[?&]id=([a-zA-Z0-9_-]{10,})/);
  if (m) return m[1];
  if (/^[a-zA-Z0-9_-]{25,}$/.test(t)) return t;
  return '';
}

function splitPhotoCellValues_(raw) {
  var s = String(raw == null ? '' : raw).trim();
  if (!s || s === PENDING) return [];
  if (/^data:/i.test(s)) return [s];
  var parts = s.split(/[\r\n]+/);
  var out = [];
  for (var i = 0; i < parts.length; i++) {
    var part = parts[i].trim();
    if (!part || part === PENDING) continue;
    if (/^data:/i.test(part)) { out.push(part); continue; }
    var segs = part.split(/[;]+/);
    for (var k = 0; k < segs.length; k++) {
      var seg = segs[k].trim();
      if (!seg || seg === PENDING) continue;
      var bits = seg.split(/\s+/);
      var cleaned = [];
      for (var b = 0; b < bits.length; b++) {
        var bit = String(bits[b] || '').trim();
        if (bit && bit !== PENDING) cleaned.push(bit);
      }
      if (cleaned.length > 1 && cleaned.every(function(x) {
        return /^https?:\/\//i.test(x) || /\/d\/|[?&]id=/.test(x);
      })) {
        for (var j = 0; j < cleaned.length; j++) out.push(cleaned[j]);
      } else if (/^https?:\/\//i.test(seg) || /\/d\/|[?&]id=/.test(seg) || /^data:/i.test(seg) || /^[a-zA-Z0-9_-]{25,}$/.test(seg)) {
        out.push(seg);
      }
    }
  }
  return out;
}

function addPhotoIdsFromRaw_(ids, raw) {
  var parts = splitPhotoCellValues_(raw);
  for (var i = 0; i < parts.length; i++) {
    var id = extractDriveFileId_(parts[i]);
    if (id) ids[id] = true;
  }
}

function collectSubmissionPhotoIds_(report) {
  var ids = {};
  if (!report) return ids;
  addPhotoIdsFromRaw_(ids, report.signatureUrl);
  var items = report.items || [];
  for (var i = 0; i < items.length; i++) {
    var photos = (items[i] && items[i].photos) || [];
    for (var p = 0; p < photos.length; p++) addPhotoIdsFromRaw_(ids, photos[p]);
    if (items[i] && items[i].audit) addPhotoIdsFromRaw_(ids, items[i].audit.photoUrl);
  }
  var extra = report.auditExtra || [];
  for (var e = 0; e < extra.length; e++) addPhotoIdsFromRaw_(ids, extra[e] && extra[e].photoUrl);
  if (report.auditOverall) addPhotoIdsFromRaw_(ids, report.auditOverall.photoUrl);
  return ids;
}

/**
 * 以 data URL 回傳檢查報告中的一張照片。權限與報告 modal／餐館 Audit 相同（owner／manager allowlist）。
 * 僅允許該送出紀錄照片欄（含簽名與 Audit Bot 照片連結）實際出現的 Drive 檔案。
 * size='thumb' 時一律回傳 Drive 縮圖；否則檔案大於約 4MB 時改用縮圖。
 * 成功：{ok:true, dataUrl:'data:image/…;base64,…', size:'thumb'|'full'}
 */
/**
 * v51：小籠包夜間檢查的照片授權。row＝xlb_night_checks 的列號。
 * 允許：該列各照片欄（含簽名）與 xlb_night_audit_results 中來源為「第N列｜…」的照片連結。
 * 回傳 null 表示該列不存在。只讀。
 */
function collectXlbNightPhotoIds_(sheetRow) {
  // v83：row＝Postgres row_no。照片欄（含簽名）＋同一筆送件的稽核照片連結。連不上 → 丟例外（getPhotoDataUrl 回「照片載入失敗」）。
  var got = xlbPgList_({ row_no: sheetRow, include_audits: true, limit: 1 });
  if (!got.ok) throw new Error('XLB_DB_READ_UNAVAILABLE');
  var t = got.table;
  if (t.values.length < 2) return null;
  var headers = t.headers, row = t.values[1];
  var ids = {};
  for (var c = 0; c < headers.length; c++) {
    var h = String(headers[c] || '').trim();
    if (/照片/.test(h) || h === '簽名') addPhotoIdsFromRaw_(ids, row[c]);
  }
  var rec = { sheetRow: t.rowNos[1], submitted: '', xlbSubmissionId: row[0] };
  var pack = got.audits;
  var idx = auditResultsColIndex_(pack.headers);
  for (var r = 1; r < pack.values.length; r++) {
    if (!xlbAuditMatches_(pack.values[r][idx.submissionId], pack.values[r][idx.source], rec)) continue;
    if (idx.photo >= 0) addPhotoIdsFromRaw_(ids, pack.values[r][idx.photo]);
  }
  return ids;
}

function getPhotoDataUrl(token, fileIdOrUrl, row, photoKey, size, checkType) {
  var session = requireAuditResultsAccess_(token);
  if (!session || session.ok === false) return session;
  var sheetRow = parseInt(row, 10);
  if (!isFinite(sheetRow) || sheetRow < 2) return fail_('BAD_REQUEST', '無效的檢查列號');
  var want = extractDriveFileId_(fileIdOrUrl);
  if (!want) return fail_('BAD_REQUEST', '無效的照片');
  var wantThumb = String(size || '').toLowerCase() === 'thumb';
  try {
    var allowed;
    if (String(checkType || '') === XLB_NIGHT_CHECK_TYPE) {
      allowed = collectXlbNightPhotoIds_(sheetRow);
      if (!allowed) return fail_('BAD_REQUEST', '找不到這份檢查紀錄');
    } else if (String(checkType || '') === INNER_KITCHEN_CHECK_TYPE) {
      allowed = collectInnerKitchenPhotoIds_(sheetRow);   // v93
      if (!allowed) return fail_('BAD_REQUEST', '找不到這份檢查紀錄');
    } else if (String(checkType || '') === PRE_OPEN_CHECK_TYPE) {
      allowed = collectPreOpenPhotoIds_(sheetRow);   // v99
      if (!allowed) return fail_('BAD_REQUEST', '找不到這份檢查紀錄');
    } else {
      var report = readOpeningCheckDetailRow_(sheetRow);
      if (!report) return fail_('BAD_REQUEST', '找不到這份檢查紀錄');
      allowed = collectSubmissionPhotoIds_(report);
    }
    if (!allowed[want]) return fail_('FORBIDDEN', '照片不屬於這份檢查紀錄');
    var file = DriveApp.getFileById(want);
    var blob = null;
    if (wantThumb) {
      try { blob = file.getThumbnail(); } catch (thErr) {
        Logger.log('getPhotoDataUrl thumb error: %s', errMsg_(thErr));
        return fail_('SERVER_ERROR', '照片載入失敗');
      }
    } else {
      var bytes = 0;
      try { bytes = Number(file.getSize()) || 0; } catch (szErr) { bytes = 0; }
      if (bytes > PHOTO_DATA_URL_MAX_BYTES) {
        try { blob = file.getThumbnail(); } catch (thErr2) {
          Logger.log('getPhotoDataUrl thumbnail error: %s', errMsg_(thErr2));
          return fail_('SERVER_ERROR', '照片載入失敗');
        }
      } else {
        blob = file.getBlob();
      }
    }
    if (!blob) return fail_('SERVER_ERROR', '照片載入失敗');
    var mime = String(blob.getContentType() || '').trim() || 'image/jpeg';
    if (mime.indexOf('image/') !== 0) mime = 'image/jpeg';
    var b64 = Utilities.base64Encode(blob.getBytes());
    return { ok: true, dataUrl: 'data:' + mime + ';base64,' + b64, fileId: want, photoKey: photoKey || '', size: wantThumb ? 'thumb' : 'full' };
  } catch (err) {
    Logger.log('getPhotoDataUrl error: %s', errMsg_(err));
    return fail_('SERVER_ERROR', '照片載入失敗');
  }
}


var NIGHTLY_CLOSING_TAB_NAME = 'nightly_closing';
var SERVER_ROSTER_TAB_NAME = 'server_roster';
var SERVER_ROSTER_DAILY_TAB_NAME = 'server_roster_daily';
var SERVER_ROSTER_MANUAL_SOURCE = 'manual v32a';
var SERVER_ROSTER_DAILY_HEADERS = ['日期', '店別分組', 'POS帳號', '開單數', '跨店', '資料來源', '讀取時間', '備註'];
var SERVER_TIPS_TAB_NAME = 'server_tips';
var NIGHTLY_CLOSING_MAX_SERVERS = 10;
/** server_tips 表頭。新分頁依此建立；既有分頁只把缺漏欄附加在列尾，不刪不搬。 */
var SERVER_TIPS_HEADERS = [
  '日期', '店名', '服務生姓名', '全天/半天', '金額', 'submission_id', '送出時間', '上傳人'
];
var SERVER_TIPS_WRITE_WARNING = '已送出 Nightly Closing。分潤明細尚未寫入 server_tips，請通知主管檢查。';
/**
 * nightly_closing 邏輯表頭（v31s，33 欄，新分頁用 Totals Report 名稱）。
 * 既有活頁可能仍含舊欄「服務生簽名1–10」或中文／Drawer Cash 舊表頭；
 * 讀寫依表頭名稱對欄，不刪、不搬、不改名既有欄，也不因欄位順序不同而重寫表頭。
 * 缺漏的邏輯欄僅附加在列尾（含 # of Voided Items 與 Voided Item Amount）。
 * 別名：先用新名稱，若活頁只有舊名稱則回退舊名稱。舊名稱已存在時，不附加新名稱。
 */
var NIGHTLY_CLOSING_HEADERS = [
  'submission_id', '送出時間', '店名', '日期', '檢查人', '登入帳號', '角色',
  'Net Sales', 'Total Tax', 'Order Discount', 'Cash Net Income', '實點現金', 'Credit Sales', '現金溢短', '異常備註',
  'Cash Tips', 'Credit Tips', 'Tips', '支援員工10%', '信用卡手續費4%', '小費淨額',
  '服務生人數', '每人金額', '服務生姓名',
  '# of Voided Orders', 'Voided Order Amount', 'POS照片', '對應開店檢查', 'POS辨識狀態',
  '服務生分潤明細',
  '上傳人簽名',
  '# of Voided Items', 'Voided Item Amount',
  'POS&Other', 'Online Order',   // v69：Credit Tips 拆成兩格（只附加在列尾）
  'Cash Tips 2'                  // v69：服務生直接收到、不在 POS／PDF 的現金小費（手動填，不計入小費合計）
];
/** New header first, then older names still found on live / earlier sheets. */
var NIGHTLY_CLOSING_HEADER_ALIASES = {
  'Net Sales': ['淨銷售總額'],
  'Total Tax': ['稅額'],
  'Order Discount': ['折扣金額', 'Discount Total'],
  'Cash Net Income': ['Drawer Cash', '應有現金', 'Expected Cash in Drawers', 'Expected Cash'],
  'Credit Sales': ['信用卡批次總額'],
  'Cash Tips': ['現金小費'],
  'Credit Tips': ['信用卡小費', 'Credit Card Tips'],
  'Tips': ['小費合計', 'Total Tips'],
  '# of Voided Orders': ['作廢張數', '# of Void'],
  'Voided Order Amount': ['作廢總金額', 'Total Void']
};
// '# of Voided Items' and 'Voided Item Amount' have no legacy aliases; they are appended at the end.
var NIGHTLY_DRAWER_CASH_HEADER = 'Cash Net Income';
var NIGHTLY_DRAWER_CASH_HEADER_LEGACY = '應有現金';
var NIGHTLY_DRAWER_CASH_HEADER_PREV = 'Drawer Cash';

function nightlyMoney2_(n) {
  var x = Number(n);
  if (!isFinite(x)) return 0;
  return Math.round(x * 100) / 100;
}

/** v69：小費合計的公式只在這一個地方（目前＝Cash Tips＋Credit Tips；Cash Tips 2 不計入，Todd 12/6 23:15）。 */
function nightlyTipsTotal_(cashTips, ccTips) {
  return (cashTips != null && ccTips != null) ? nightlyMoney2_(cashTips + ccTips) : null;
}

/** v69：Credit Tips ＝ POS&Other ＋ Online Order（任一格有值就算；只有舊報表沒有這兩行時才回 null，Credit Tips 維持原本的值）。 */
function nightlyCreditTipsFromSplit_(pos, online) {
  var a = nightlyOcrNumberOrNull_(pos), b = nightlyOcrNumberOrNull_(online);
  if (a == null && b == null) return null;
  return nightlyMoney2_((a || 0) + (b || 0));
}

function computeNightlyClosingFigures_(input) {
  input = input || {};
  var cashTips = nightlyOcrNumberOrNull_(input.cashTips);
  var ccTips = nightlyOcrNumberOrNull_(input.ccTips);
  var ccTipsPos = nightlyOcrNumberOrNull_(input.ccTipsPos);
  var ccTipsOnline = nightlyOcrNumberOrNull_(input.ccTipsOnline);
  var ccSplit = nightlyCreditTipsFromSplit_(ccTipsPos, ccTipsOnline);
  if (ccSplit != null) ccTips = ccSplit;   // 伺服端自己重算，不採信前端送來的 ccTips
  var cashTips2 = nightlyOcrNumberOrNull_(input.cashTips2);
  var tipReady = (cashTips != null && ccTips != null);
  var total = nightlyTipsTotal_(cashTips, ccTips);
  var support = tipReady ? nightlyMoney2_(total * 0.10) : null;
  var fee = (ccTips != null) ? nightlyMoney2_(ccTips * 0.04) : null; // 手續費只依信用卡小費，不以小費合計
  var net = (tipReady && support != null && fee != null) ? nightlyMoney2_(total - support - fee) : null;
  var count = parseInt(input.serverCount, 10);
  if (!isFinite(count) || count < 1) count = 0;
  var perPerson = (net != null && count >= 1) ? nightlyMoney2_(net / count) : null;
  var expectedCash = nightlyOcrNumberOrNull_(input.drawerCash != null ? input.drawerCash : input.expectedCash);
  var actualCash = nightlyMoney2_(input.actualCash);
  var overShort = (expectedCash == null) ? null : nightlyMoney2_(actualCash - expectedCash);
  return {
    cashTips: cashTips,
    ccTips: ccTips,
    ccTipsPos: ccTipsPos,
    ccTipsOnline: ccTipsOnline,
    cashTips2: cashTips2,
    total: total,
    support: support,
    fee: fee,
    net: net,
    serverCount: count,
    perPerson: perPerson,
    overShort: overShort,
    netSales: nightlyOcrNumberOrNull_(input.netSales),
    taxAmount: nightlyOcrNumberOrNull_(input.taxAmount),
    discountAmount: nightlyOcrNumberOrNull_(input.discountAmount),
    expectedCash: expectedCash,
    actualCash: actualCash,
    ccBatchTotal: nightlyOcrNumberOrNull_(input.ccBatchTotal),
    voidCount: nightlyOcrIntOrNull_(input.voidCount),
    voidAmount: nightlyOcrNumberOrNull_(input.voidAmount),
    voidItemCount: nightlyOcrIntOrNull_(input.voidItemCount),
    voidItemAmount: nightlyOcrNumberOrNull_(input.voidItemAmount)
  };
}

function nightlyOcrNumberOrNull_(v) {
  if (v == null) return null;
  var s = String(v).trim();
  if (!s || s === PENDING) return null;
  var n = Number(s);
  if (!isFinite(n)) return null;
  return nightlyMoney2_(n);
}

function nightlyOcrIntOrNull_(v) {
  if (v == null) return null;
  var s = String(v).trim();
  if (!s || s === PENDING) return null;
  if (!/^\d+$/.test(s) && !isFinite(Number(s))) return null;
  var n = parseInt(s, 10);
  if (!isFinite(n) || n < 0) return null;
  return n;
}

function nightlySheetValue_(v) {
  return (v == null || v === PENDING) ? '' : v;
}

/** Unread/unedited numeric fields are saved as 待補, never as 0. */
function nightlySheetPendingOrNumber_(v) {
  if (v == null || v === '' || v === PENDING) return PENDING;
  return v;
}

function nightlyOptionalMoneyOrPending_(raw, label, allowNegative) {
  var s = String(raw == null ? '' : raw).trim();
  if (!s || s === PENDING) return { pending: true, value: null };
  var n = Number(s);
  if (!isFinite(n) || (!allowNegative && n < 0)) {
    return { error: label + (allowNegative ? '須為數字，或待補' : '須為 0 或正數，或待補') };
  }
  return { value: nightlyMoney2_(n) };
}

function nightlyOptionalIntOrPending_(raw, label, min, max) {
  var s = String(raw == null ? '' : raw).trim();
  if (!s || s === PENDING) return { pending: true, value: null };
  if (!/^\d+$/.test(s)) return { error: label + '須為整數，或待補' };
  var n = parseInt(s, 10);
  if (!isFinite(n) || n < min) return { error: label + '須為 ' + min + ' 以上的整數，或待補' };
  if (max != null && n > max) return { error: label + '最多 ' + max };
  return { value: n };
}

function nightlyRequireMoney_(raw, label) {
  var s = String(raw == null ? '' : raw).trim();
  if (s === PENDING) return { error: label + '不可填待補' };
  if (s === '') return { error: '請填寫' + label };
  var n = Number(s);
  if (!isFinite(n) || n < 0) return { error: label + '須為 0 或正數' };
  return { value: nightlyMoney2_(n) };
}

function nightlyRequireInt_(raw, label, min, max) {
  var s = String(raw == null ? '' : raw).trim();
  if (s === PENDING) return { error: label + '不可填待補' };
  if (s === '') return { error: '請填寫' + label };
  if (!/^\d+$/.test(s)) return { error: label + '須為整數' };
  var n = parseInt(s, 10);
  if (!isFinite(n) || n < min) return { error: label + '須為 ' + min + ' 以上的整數' };
  if (max != null && n > max) return { error: label + '最多 ' + max };
  return { value: n };
}

function nightlyIsDriveUrl_(v) {
  var s = String(v || '').trim();
  if (!s || s === PENDING) return false;
  return /^https:\/\/drive\.google\.com\/file\/d\/[A-Za-z0-9_-]+/i.test(s);
}

function ensureNightlyClosingHeaders_(sh) {
  var last = Math.max(sh.getLastColumn(), 1);
  var existing = sh.getRange(1, 1, 1, last).getValues()[0];
  var plan = nightlyClosingHeaderPlan_(existing);
  if (plan.emptySheet) {
    sh.getRange(1, 1, 1, plan.headers.length).setValues([plan.headers]);
    try { sh.setFrozenRows(1); } catch (e0) {}
    return plan;
  }
  if (plan.append.length) {
    sh.getRange(1, plan.existingLen + 1, 1, plan.append.length).setValues([plan.append]);
  }
  return plan;
}

function nightlyTrimHeaderRow_(headers) {
  var list = (headers || []).map(function(h){ return String(h == null ? '' : h).trim(); });
  var len = list.length;
  while (len > 0 && list[len - 1] === '') len--;
  return list.slice(0, len);
}

function nightlyHeaderIndex_(headers, name) {
  var want = String(name || '').trim();
  if (!want || !headers) return -1;
  for (var i = 0; i < headers.length; i++) {
    if (String(headers[i] || '').trim() === want) return i;
  }
  return -1;
}

/**
 * 依表頭名稱規劃寫入。不刪、不搬、不改名既有欄（含舊「服務生簽名1–10」）。
 * 空分頁才寫入完整 31 欄邏輯表頭；既有分頁僅把缺漏的邏輯欄附加在列尾。
 * 不會因為舊 41 欄佈局與新 31 欄順序不同而丟錯或重複附加表頭。
 */
function sheetHeaderPlan_(existingHeaders, neededHeaders) {
  neededHeaders = neededHeaders || [];
  var existing = nightlyTrimHeaderRow_(existingHeaders);
  if (!existing.length) {
    return {
      emptySheet: true,
      existingLen: 0,
      headers: neededHeaders.slice(),
      append: neededHeaders.slice()
    };
  }
  var missing = [];
  var i;
  for (i = 0; i < neededHeaders.length; i++) {
    if (nightlyHeaderIndex_(existing, neededHeaders[i]) < 0) {
      missing.push(neededHeaders[i]);
    }
  }
  return {
    emptySheet: false,
    existingLen: existing.length,
    headers: existing.concat(missing),
    append: missing
  };
}

function sheetBuildRow_(sheetHeaders, neededHeaders, valuesByName, tabLabel) {
  var headers = nightlyTrimHeaderRow_(sheetHeaders);
  var row = [];
  var i;
  for (i = 0; i < headers.length; i++) row.push('');
  valuesByName = valuesByName || {};
  neededHeaders = neededHeaders || [];
  var missing = [];
  for (i = 0; i < neededHeaders.length; i++) {
    var name = neededHeaders[i];
    var idx = nightlyHeaderIndex_(headers, name);
    if (idx < 0) missing.push(name);
    else row[idx] = valuesByName[name] == null ? '' : valuesByName[name];
  }
  if (missing.length) {
    throw new Error((tabLabel || 'sheet') + ' missing headers: ' + missing.join(', '));
  }
  return row;
}

/**
 * Canonical name first, then older aliases. Does not invent names that are not
 * in NIGHTLY_CLOSING_HEADERS or NIGHTLY_CLOSING_HEADER_ALIASES.
 */
function nightlyAliasNames_(canonical) {
  var name = String(canonical || '').trim();
  var out = [];
  if (name) out.push(name);
  var extra = NIGHTLY_CLOSING_HEADER_ALIASES[name];
  var i;
  if (extra && extra.length) {
    for (i = 0; i < extra.length; i++) {
      var alias = String(extra[i] || '').trim();
      if (alias && out.indexOf(alias) < 0) out.push(alias);
    }
  }
  return out;
}

function nightlyCanonicalHeaderName_(name) {
  var want = String(name || '').trim();
  if (!want) return '';
  if (nightlyHeaderIndex_(NIGHTLY_CLOSING_HEADERS, want) >= 0) return want;
  var i, aliases, a;
  for (i = 0; i < NIGHTLY_CLOSING_HEADERS.length; i++) {
    aliases = nightlyAliasNames_(NIGHTLY_CLOSING_HEADERS[i]);
    for (a = 0; a < aliases.length; a++) {
      if (aliases[a] === want) return NIGHTLY_CLOSING_HEADERS[i];
    }
  }
  return want;
}

function nightlyHeaderPresentAliases_(sheetHeaders, canonical) {
  var headers = nightlyTrimHeaderRow_(sheetHeaders);
  var aliases = nightlyAliasNames_(nightlyCanonicalHeaderName_(canonical) || canonical);
  var out = [];
  var i;
  for (i = 0; i < aliases.length; i++) {
    if (nightlyHeaderIndex_(headers, aliases[i]) >= 0 && out.indexOf(aliases[i]) < 0) {
      out.push(aliases[i]);
    }
  }
  return out;
}

/** Prefer the new Totals Report name when it exists on the sheet; else the first old alias present. */
function nightlyResolveHeader_(sheetHeaders, canonical) {
  var present = nightlyHeaderPresentAliases_(sheetHeaders, canonical);
  return present.length ? present[0] : String(canonical || '').trim();
}

function nightlyReadAliased_(row, idxMap, canonical) {
  row = row || [];
  idxMap = idxMap || {};
  var aliases = nightlyAliasNames_(nightlyCanonicalHeaderName_(canonical) || canonical);
  var i, name;
  for (i = 0; i < aliases.length; i++) {
    name = aliases[i];
    if (idxMap[name] != null) return row[idxMap[name]];
  }
  return '';
}

/**
 * Copy a logical value onto every alias actually present on the sheet
 * (or onto the canonical name if none is present yet).
 */
function nightlyAssignAliasedValue_(valuesByName, sheetHeaders, canonical, value) {
  valuesByName = valuesByName || {};
  var present = nightlyHeaderPresentAliases_(sheetHeaders, canonical);
  var targets = present.length ? present : [nightlyCanonicalHeaderName_(canonical) || canonical];
  var i;
  for (i = 0; i < targets.length; i++) {
    valuesByName[targets[i]] = value;
  }
  return valuesByName;
}

function nightlyClosingExpandValuesByName_(valuesByName, sheetHeaders) {
  var map = valuesByName || {};
  var out = {};
  var key;
  for (key in map) {
    if (Object.prototype.hasOwnProperty.call(map, key)) out[key] = map[key];
  }
  var i, aliases, a, found, val, canonical;
  for (i = 0; i < NIGHTLY_CLOSING_HEADERS.length; i++) {
    canonical = NIGHTLY_CLOSING_HEADERS[i];
    aliases = nightlyAliasNames_(canonical);
    found = false;
    val = '';
    for (a = 0; a < aliases.length; a++) {
      if (Object.prototype.hasOwnProperty.call(map, aliases[a])) {
        val = map[aliases[a]];
        found = true;
        break;
      }
    }
    if (!found) continue;
    nightlyAssignAliasedValue_(out, sheetHeaders, canonical, val);
  }
  return out;
}

function nightlyDrawerCashHeaderIn_(sheetHeaders) {
  return nightlyResolveHeader_(sheetHeaders, NIGHTLY_DRAWER_CASH_HEADER);
}

function nightlyClosingNeededHeaders_(sheetHeaders) {
  var out = [];
  var i, j, canonical, present;
  for (i = 0; i < NIGHTLY_CLOSING_HEADERS.length; i++) {
    canonical = NIGHTLY_CLOSING_HEADERS[i];
    present = nightlyHeaderPresentAliases_(sheetHeaders, canonical);
    if (present.length) {
      for (j = 0; j < present.length; j++) {
        if (out.indexOf(present[j]) < 0) out.push(present[j]);
      }
    } else {
      out.push(canonical);
    }
  }
  return out;
}

function nightlyAssignDrawerCashValue_(valuesByName, sheetHeaders, value) {
  return nightlyAssignAliasedValue_(valuesByName || {}, sheetHeaders, NIGHTLY_DRAWER_CASH_HEADER, nightlySheetPendingOrNumber_(value));
}

/** Read-side alias: prefer Cash Net Income, then Drawer Cash, then 應有現金. */
function nightlyReadDrawerCash_(row, idxMap) {
  return nightlyReadAliased_(row, idxMap, NIGHTLY_DRAWER_CASH_HEADER);
}

function nightlyClosingHeaderPlan_(existingHeaders) {
  return sheetHeaderPlan_(existingHeaders, nightlyClosingNeededHeaders_(existingHeaders));
}

function nightlyClosingValuesByName_(fields) {
  fields = fields || {};
  var map = {};
  var i, aliases, a, name, found, val;
  for (i = 0; i < NIGHTLY_CLOSING_HEADERS.length; i++) {
    name = NIGHTLY_CLOSING_HEADERS[i];
    aliases = nightlyAliasNames_(name);
    found = false;
    val = '';
    for (a = 0; a < aliases.length; a++) {
      if (Object.prototype.hasOwnProperty.call(fields, aliases[a]) && fields[aliases[a]] != null) {
        val = fields[aliases[a]];
        found = true;
        break;
      }
    }
    map[name] = found ? val : '';
  }
  return map;
}

/** 依活頁實際表頭名稱填列；未出現在 valuesByName 的既有欄（如舊服務生簽名）寫空字串。 */
function nightlyClosingBuildRow_(sheetHeaders, valuesByName) {
  return sheetBuildRow_(sheetHeaders, nightlyClosingNeededHeaders_(sheetHeaders), nightlyClosingExpandValuesByName_(valuesByName, sheetHeaders), 'nightly_closing');
}

function nightlyClosingHeaders_() {
  return NIGHTLY_CLOSING_HEADERS.slice();
}

function serverTipsHeaders_() {
  return SERVER_TIPS_HEADERS.slice();
}

function serverTipsHeaderPlan_(existingHeaders) {
  return sheetHeaderPlan_(existingHeaders, SERVER_TIPS_HEADERS);
}

function serverTipsBuildRow_(sheetHeaders, valuesByName) {
  return sheetBuildRow_(sheetHeaders, SERVER_TIPS_HEADERS, valuesByName, 'server_tips');
}

function ensureServerTipsHeaders_(sh) {
  var last = Math.max(sh.getLastColumn(), 1);
  var existing = sh.getRange(1, 1, 1, last).getValues()[0];
  var plan = serverTipsHeaderPlan_(existing);
  if (plan.emptySheet) {
    sh.getRange(1, 1, 1, plan.headers.length).setValues([plan.headers]);
    try { sh.setFrozenRows(1); } catch (e0) {}
    return plan;
  }
  if (plan.append.length) {
    sh.getRange(1, plan.existingLen + 1, 1, plan.append.length).setValues([plan.append]);
  }
  return plan;
}

/**
 * 依伺服端已驗證的分潤（非客戶端金額）組出 server_tips 列。每位服務生一列。
 */
function buildServerTipsRecords_(opts) {
  opts = opts || {};
  var shares = opts.shares || [];
  var out = [];
  var i;
  for (i = 0; i < shares.length; i++) {
    var rec = shares[i] || {};
    out.push({
      '日期': opts.date || '',
      '店名': opts.storeName || '',
      '服務生姓名': String(rec.name || '').trim(),
      '全天/半天': rec.shareType === '半天' ? '半天' : '全天',
      '金額': rec.amount == null ? '' : nightlyMoney2_(rec.amount),
      'submission_id': opts.submissionId || '',
      '送出時間': opts.submittedAt || '',
      '上傳人': opts.uploader || ''
    });
  }
  return out;
}

function tipPad2_(n) {
  n = Number(n);
  return (n < 10 ? '0' : '') + n;
}

function tipDaysInMonth_(year, month) {
  year = Number(year);
  month = Number(month);
  if (month === 2) {
    var leap = (year % 4 === 0 && year % 100 !== 0) || (year % 400 === 0);
    return leap ? 29 : 28;
  }
  var days = [0, 31, 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];
  return days[month] || 0;
}

function tipYmdLabel_(ymd) {
  var p = String(ymd || '').split('-');
  if (p.length < 3) return String(ymd || '');
  return p[0] + '/' + p[1] + '/' + p[2];
}

function tipPeriodLabel_(start, end) {
  return tipYmdLabel_(start) + ' – ' + tipYmdLabel_(end);
}

function tipPeriodBounds_(year, month, half) {
  year = Number(year);
  month = Number(month);
  var key = String(half || '').trim().toLowerCase();
  var second = (key === 'second' || key === '2' || half === 2 || half === '下半月');
  var first = (key === 'first' || key === '1' || half === 1 || half === '上半月');
  if (first === second) return null;
  if (!isFinite(year) || year < 2000 || year > 2100 || month < 1 || month > 12) return null;
  var last = tipDaysInMonth_(year, month);
  if (!last) return null;
  var ym = year + '-' + tipPad2_(month);
  var start = first && !second ? ym + '-01' : ym + '-16';
  var end = first && !second ? ym + '-15' : ym + '-' + tipPad2_(last);
  var halfKey = (first && !second) ? 'first' : 'second';
  return {
    year: year,
    month: month,
    half: halfKey,
    start: start,
    end: end,
    label: tipPeriodLabel_(start, end)
  };
}

function tipPeriodForYmd_(ymd) {
  var s = parseTipDateYmd_(ymd);
  if (!s) return null;
  var parts = s.split('-');
  var y = Number(parts[0]);
  var m = Number(parts[1]);
  var d = Number(parts[2]);
  if (!isFinite(d) || d < 1) return null;
  return tipPeriodBounds_(y, m, d <= 15 ? 'first' : 'second');
}

function isTipDateObj_(v) {
  return !!(v && typeof v === 'object' && typeof v.getTime === 'function' && Object.prototype.toString.call(v) === '[object Date]' && !isNaN(v.getTime()));
}

function chicagoFormatYmd_(date) {
  if (!isTipDateObj_(date)) return '';
  try {
    if (typeof Utilities !== 'undefined' && Utilities.formatDate) {
      return Utilities.formatDate(date, (typeof TZ === 'string' && TZ) ? TZ : 'America/Chicago', 'yyyy-MM-dd');
    }
  } catch (e0) {}
  try {
    var parts = new Intl.DateTimeFormat('en-US', {
      timeZone: 'America/Chicago',
      year: 'numeric',
      month: '2-digit',
      day: '2-digit'
    }).formatToParts(date);
    var map = {};
    var i;
    for (i = 0; i < parts.length; i++) map[parts[i].type] = parts[i].value;
    if (map.year && map.month && map.day) return map.year + '-' + map.month + '-' + map.day;
  } catch (e1) {}
  return '';
}

function chicagoTodayYmdSafe_() {
  try {
    if (typeof chicagoTodayYmd_ === 'function') {
      var t = chicagoTodayYmd_();
      if (t) return t;
    }
  } catch (e0) {}
  return chicagoFormatYmd_(new Date());
}

/** Date 物件或 'yyyy-MM-dd'／'yyyy/MM/dd' 字串，一律轉成 America/Chicago 的 yyyy-MM-dd。 */
function parseTipDateYmd_(value, display) {
  var s = String(display == null ? '' : display).trim();
  var m = s.match(/(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})/);
  if (m) return m[1] + '-' + tipPad2_(Number(m[2])) + '-' + tipPad2_(Number(m[3]));
  if (isTipDateObj_(value)) {
    return chicagoFormatYmd_(value);
  }
  s = String(value == null ? '' : value).trim();
  m = s.match(/(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})/);
  if (m) return m[1] + '-' + tipPad2_(Number(m[2])) + '-' + tipPad2_(Number(m[3]));
  return '';
}

function parseTipAmount_(v) {
  if (typeof v === 'number' && isFinite(v)) return nightlyMoney2_(v);
  var s = String(v == null ? '' : v).replace(/[$\s,]/g, '').trim();
  if (!s || s === '待補') return null;
  var n = Number(s);
  if (!isFinite(n)) return null;
  return nightlyMoney2_(n);
}

function resolveTipPeriod_(payload, todayYmd) {
  payload = payload || {};
  if (payload.year != null && payload.month != null && payload.half != null && String(payload.half).trim() !== '') {
    var fromParts = tipPeriodBounds_(payload.year, payload.month, payload.half);
    if (!fromParts) return { error: '期間不正確' };
    return fromParts;
  }
  var start = parseTipDateYmd_(payload.start || payload.startDate);
  var end = parseTipDateYmd_(payload.end || payload.endDate);
  if (start && end) {
    var canon = tipPeriodForYmd_(start);
    if (canon && canon.start === start && canon.end === end) return canon;
    return { error: '期間不正確' };
  }
  var today = parseTipDateYmd_(todayYmd) || chicagoTodayYmdSafe_();
  var def = tipPeriodForYmd_(today);
  if (!def) return { error: '期間不正確' };
  return def;
}

function tipRowStoreMatches_(store, name) {
  if (!store) return false;
  var n = String(name || '').trim();
  if (!n) return false;
  return n === store.id || n === store.shortName || n === store.name;
}

/**
 * owner 可用 payload 選店；manager／supervisor 只用工作階段門市，忽略客戶端店別。
 */
function tipQueryStoreScope_(session, requestedStoreId) {
  session = session || {};
  var role = sessionRoleV54_(session);
  if (role === 'owner') {
    var want = findStore_(requestedStoreId);
    if (!want) return { error: '請選擇門市' };
    return { store: want, role: role };
  }
  if (!featureAllowedV54_('server_tips', role)) {
    return { error: '無權使用此功能' };
  }
  if (dcReqTest_()) {   // v70：有效 testToken → 可選三間店（沒選到有效店別才退回自家店）
    var wantT = findStore_(requestedStoreId);
    if (wantT) return { store: wantT, role: role };
  }
  var sid = resolveSessionStoreId_(session);
  var assigned = sid ? findStore_(sid) : null;
  if (!assigned) return { error: '尚未指定門市' };
  return { store: assigned, role: role };
}

function formatTipMoney_(n) {
  var v = nightlyMoney2_(isFinite(n) ? n : 0);
  var sign = v < 0 ? '-' : '';
  return sign + '$' + Math.abs(v).toFixed(2);
}

function tipShareType_(v) {
  return String(v || '').trim() === '半天' ? '半天' : '全天';
}

function tipMergeShareType_(a, b) {
  a = tipShareType_(a);
  b = tipShareType_(b);
  if (a === b) return a;
  return '全天／半天';
}

function tipNextYmd_(ymd) {
  var p = String(ymd || '').split('-');
  if (p.length < 3) return '';
  var y = Number(p[0]);
  var m = Number(p[1]);
  var d = Number(p[2]) + 1;
  if (!isFinite(y) || !isFinite(m) || !isFinite(d)) return '';
  var last = tipDaysInMonth_(y, m);
  if (d > last) {
    d = 1;
    m += 1;
    if (m > 12) {
      m = 1;
      y += 1;
    }
  }
  return y + '-' + tipPad2_(m) + '-' + tipPad2_(d);
}

function tipYmdsInPeriod_(period) {
  var out = [];
  var start = period && period.start;
  var end = period && period.end;
  if (!start || !end || String(start) > String(end)) return out;
  var cur = String(start);
  var guard = 0;
  while (cur && cur <= String(end) && guard < 40) {
    out.push(cur);
    cur = tipNextYmd_(cur);
    guard++;
  }
  return out;
}
function aggregateServerTipRecords_(records, period, store) {
  records = records || [];
  var start = period && period.start;
  var end = period && period.end;
  var byName = {};
  var byDate = {};
  var i;
  for (i = 0; i < records.length; i++) {
    var rec = records[i] || {};
    if (store && !tipRowStoreMatches_(store, rec['店名'])) continue;
    var ymd = parseTipDateYmd_(rec['日期'], rec['日期顯示']);
    if (!ymd || !start || !end || ymd < start || ymd > end) continue;
    var name = String(rec['服務生姓名'] || '').trim();
    if (!name) continue;
    var amt = parseTipAmount_(rec['金額']);
    if (amt == null) amt = 0;
    var typ = tipShareType_(rec['全天/半天']);
    if (!byName[name]) byName[name] = { name: name, amount: 0, fullDays: 0, halfDays: 0, byDate: {} };
    byName[name].amount = nightlyMoney2_(byName[name].amount + amt);
    if (typ === '半天') byName[name].halfDays += 1;
    else byName[name].fullDays += 1;
    if (!byName[name].byDate[ymd]) {
      byName[name].byDate[ymd] = { date: ymd, dateLabel: tipYmdLabel_(ymd), amount: 0, shareType: typ };
    } else {
      byName[name].byDate[ymd].shareType = tipMergeShareType_(byName[name].byDate[ymd].shareType, typ);
    }
    byName[name].byDate[ymd].amount = nightlyMoney2_(byName[name].byDate[ymd].amount + amt);
    if (!byDate[ymd]) byDate[ymd] = { date: ymd, dateLabel: tipYmdLabel_(ymd), amount: 0, byName: {} };
    byDate[ymd].amount = nightlyMoney2_(byDate[ymd].amount + amt);
    if (!byDate[ymd].byName[name]) {
      byDate[ymd].byName[name] = { name: name, amount: 0, shareType: typ };
    } else {
      byDate[ymd].byName[name].shareType = tipMergeShareType_(byDate[ymd].byName[name].shareType, typ);
    }
    byDate[ymd].byName[name].amount = nightlyMoney2_(byDate[ymd].byName[name].amount + amt);
  }
  var servers = [];
  var total = 0;
  var key;
  for (key in byName) {
    if (!byName.hasOwnProperty(key)) continue;
    var row = byName[key];
    row.amountText = formatTipMoney_(row.amount);
    row.days = [];
    var dk;
    for (dk in row.byDate) {
      if (!row.byDate.hasOwnProperty(dk)) continue;
      var day = row.byDate[dk];
      day.amountText = formatTipMoney_(day.amount);
      row.days.push(day);
    }
    row.days.sort(function(a, b) { return String(a.date).localeCompare(String(b.date)); });
    delete row.byDate;
    servers.push(row);
    total = nightlyMoney2_(total + row.amount);
  }
  servers.sort(function(a, b) {
    if (b.amount !== a.amount) return b.amount - a.amount;
    return String(a.name).localeCompare(String(b.name), 'zh-Hant');
  });
  var dates = [];
  var ymds = tipYmdsInPeriod_(period);
  for (i = 0; i < ymds.length; i++) {
    var ymd = ymds[i];
    var drow = byDate[ymd];
    if (!drow) {
      dates.push({
        date: ymd,
        dateLabel: tipYmdLabel_(ymd),
        amount: 0,
        amountText: formatTipMoney_(0),
        servers: []
      });
      continue;
    }
    drow.amountText = formatTipMoney_(drow.amount);
    drow.servers = [];
    var nk;
    for (nk in drow.byName) {
      if (!drow.byName.hasOwnProperty(nk)) continue;
      var srow = drow.byName[nk];
      srow.amountText = formatTipMoney_(srow.amount);
      drow.servers.push(srow);
    }
    drow.servers.sort(function(a, b) {
      if (b.amount !== a.amount) return b.amount - a.amount;
      return String(a.name).localeCompare(String(b.name), 'zh-Hant');
    });
    delete drow.byName;
    dates.push(drow);
  }
  return { servers: servers, dates: dates, total: total, totalText: formatTipMoney_(total) };
}

function getServerTipsSheetIfExists_() {
  return dailyPgSheet_('tips');   // v86：server_tips 只在 Mac Postgres；連不上 → 丟 DAILY_DB_READ_UNAVAILABLE
}

function readServerTipsRecords_(sh) {
  if (!sh) return [];
  var lastRow = sh.getLastRow();
  var lastCol = Math.max(sh.getLastColumn(), 1);
  if (lastRow < 2) return [];
  var values = sh.getRange(1, 1, lastRow, lastCol).getValues();
  var displays = sh.getRange(1, 1, lastRow, lastCol).getDisplayValues();
  var headers = nightlyTrimHeaderRow_(values[0] || []);
  var idx = {};
  var h;
  for (h = 0; h < headers.length; h++) idx[headers[h]] = h;
  var needed = ['日期', '店名', '服務生姓名', '全天/半天', '金額'];
  for (h = 0; h < needed.length; h++) {
    if (idx[needed[h]] == null) return [];
  }
  var out = [];
  var r;
  for (r = 1; r < values.length; r++) {
    var row = values[r] || [];
    var disp = displays[r] || [];
    var dateIdx = idx['日期'];
    out.push({
      '日期': row[dateIdx],
      '日期顯示': disp[dateIdx],
      '店名': row[idx['店名']],
      '服務生姓名': row[idx['服務生姓名']],
      '全天/半天': row[idx['全天/半天']],
      '金額': row[idx['金額']],
      'submission_id': idx['submission_id'] != null ? row[idx['submission_id']] : '',
      '送出時間': idx['送出時間'] != null ? row[idx['送出時間']] : '',
      '上傳人': idx['上傳人'] != null ? row[idx['上傳人']] : ''
    });
  }
  return out;
}

/**
 * 服務生小費查詢。只讀 server_tips，分頁不存在時不建立。
 * manager／supervisor 只用工作階段門市；owner 可選店。
 */
function getServerTipsSummary(token, payload) {
  var session = loadSession_(token);
  if (!session) return fail_('NO_SESSION');
  var denied = denyUnlessHomeItem_(session, 'server_tips');
  if (denied) return denied;
  payload = payload || {};
  var period = resolveTipPeriod_(payload);
  if (period.error) return fail_('BAD_REQUEST', period.error);
  var scope = tipQueryStoreScope_(session, payload.storeId || payload.store);
  if (scope.error) return fail_('BAD_REQUEST', scope.error);
  var publicPeriod = {
    year: period.year,
    month: period.month,
    half: period.half,
    start: period.start,
    end: period.end,
    label: period.label
  };
  var publicStore = {
    storeId: scope.store.id,
    store: scope.store.shortName,
    name: scope.store.name
  };
  var sh = null;
  try { sh = getServerTipsSheetIfExists_(); } catch (e0) {
    Logger.log('getServerTipsSheetIfExists_ error: %s', errMsg_(e0));
    return fail_('DAILY_DB_READ_UNAVAILABLE');   // v86：不再顯示「尚無分潤資料」掩蓋連線問題
  }
  if (!sh) {
    return {
      ok: true,
      missingTab: true,
      message: '尚無分潤資料',
      period: publicPeriod,
      store: publicStore,
      servers: [],
      dates: [],
      total: 0,
      totalText: formatTipMoney_(0)
    };
  }
  var records = readServerTipsRecords_(sh);
  var agg = aggregateServerTipRecords_(records, period, scope.store);
  var empty = !agg.servers.length;
  return {
    ok: true,
    missingTab: false,
    message: empty ? '此期間沒有分潤資料' : '',
    period: publicPeriod,
    store: publicStore,
    servers: agg.servers,
    dates: agg.dates,
    total: agg.total,
    totalText: agg.totalText
  };
}


function nightlyUploaderSignerName_(session) {
  session = session || {};
  var name = String(session.display_name || session.displayName || session.account_id || '').trim();
  return name;
}

function nightlyUploaderSignatureFileName_(datePart, store, signer) {
  var storePart = fileNamePart_((store && (store.shortName || store.name)) || 'store');
  return [String(datePart || ''), storePart, '上傳人簽名', fileNamePart_(signer || 'uploader')].join('_') + '.png';
}

function nightlyRequireUploaderSignatureUrl_(payload) {
  payload = payload || {};
  var url = String(payload.uploaderSignatureUrl || payload.uploader_signature_url || '').trim();
  if (!nightlyIsDriveUrl_(url)) return { error: '請完成上傳人確認簽名' };
  return { url: url };
}

function findOpeningCheckLinkForNightly_(store, dateStr) {
  var wantDate = sanitizeDate_(dateStr);
  var wantName = String((store && (store.shortName || store.name)) || '').trim();
  if (!wantDate || !wantName) return '';
  try {
    var sh = dailyPgSheet_('opening');   // v86：只讀 Mac Postgres（連不上 → 空白，送出時會因寫入失敗而整筆不存）
    if (!sh) return '';
    var lastRow = sh.getLastRow();
    var lastCol = sh.getLastColumn();
    if (lastRow < 2 || lastCol < 5) return '';
    var linkRange = sh.getRange(1, 1, lastRow, lastCol);
    var values = linkRange.getValues();
    wallClockMergeValues_(values, linkRange.getDisplayValues()); // v58：日期／送出時間用顯示文字，不再用 TZ 換算 Date
    var headers = values[0];
    var storeCol = -1;
    var dateCol = -1;
    var timeCol = -1;
    for (var h = 0; h < headers.length; h++) {
      var name = String(headers[h] || '').trim();
      if (name === '店名' && storeCol < 0) storeCol = h;
      if (name === '日期' && dateCol < 0) dateCol = h;
      if (name === '送出時間' && timeCol < 0) timeCol = h;
    }
    if (storeCol < 0) storeCol = 2;
    if (dateCol < 0) dateCol = 4;
    if (timeCol < 0) timeCol = 1;
    var bestRow = 0;
    var bestTime = '';
    for (var r = 1; r < values.length; r++) {
      var row = values[r];
      var storeCell = String(row[storeCol] == null ? '' : row[storeCol]).trim();
      if (storeCell !== wantName) continue;
      var dateCell = row[dateCol];
      var dateYmd = '';
      if (dateCell instanceof Date) {
        dateYmd = Utilities.formatDate(dateCell, TZ, 'yyyy-MM-dd');
      } else {
        dateYmd = sanitizeDate_(dateCell) || String(dateCell || '').trim().slice(0, 10);
      }
      if (dateYmd !== wantDate) continue;
      var submitted = row[timeCol];
      var submittedStr = '';
      if (submitted instanceof Date) {
        submittedStr = Utilities.formatDate(submitted, TZ, 'yyyy-MM-dd HH:mm:ss');
      } else {
        submittedStr = String(submitted || '').trim();
      }
      if (!bestRow || submittedStr >= bestTime) {
        bestRow = r + 1;
        bestTime = submittedStr;
      }
    }
    if (!bestRow) return '';
    return '第' + bestRow + '列｜' + (bestTime || wantDate);
  } catch (err) {
    Logger.log('findOpeningCheckLinkForNightly_ error: %s', errMsg_(err));
    return '';
  }
}

function nightlyMsgMoney_(v) {
  if (v == null || v === '' || v === PENDING) return PENDING;
  return nightlyMoney2_(v).toFixed(2);
}

function nightlyMsgOver_(v) {
  if (v == null || v === '' || v === PENDING) return PENDING;
  var n = nightlyMoney2_(v);
  return (n > 0 ? '+' : '') + n.toFixed(2);
}

function buildNightlyClosingMessage_(store, dateStr, figures, checker) {
  var storeLabel = dailyCheckStoreLabel_(store);
  return [
    'Nightly Closing 已送出',
    '店別：' + storeLabel,
    '日期：' + dateStr,
    '檢查人：' + (checker || ''),
    '實點現金：' + figures.actualCash.toFixed(2) + '／Drawer Cash：' + nightlyMsgMoney_(figures.expectedCash) + '／溢短：' + nightlyMsgOver_(figures.overShort),
    '小費合計：' + nightlyMsgMoney_(figures.total) + '／淨額：' + nightlyMsgMoney_(figures.net) + '／每人：' + nightlyMsgMoney_(figures.perPerson) + '（' + figures.serverCount + ' 人）'
  ].join('\n');
}

/**
 * 依門市讀取服務生名單（唯讀，不寫入）。
 * 若帶日期，先讀 server_roster_daily（當日該店 POS 開單帳號）；沒有該日資料時
 * 回退完整 server_roster，並標記 dailyMissing，前端顯示「今日名單未到，先顯示全部服務生」。
 * 店名對應：Plano 1505、Lewisville 2505、Fort Worth 3840。
 * 略過 POS帳號為 待補、online、kiosklite 的列。
 */
function getServerRoster(token, store) {
  try {
    var session = loadSession_(token);
    if (!session) return fail_('NO_SESSION');
    var denied = denyUnlessHomeItem_(session, 'closing');
    if (denied) return denied;
    var payload = store;
    var dateStr = '';
    if (payload && typeof payload === 'object') {
      dateStr = sanitizeDate_(payload.date || payload.dateStr || '') || '';
      store = payload.storeId || payload.store || payload;
    }
    var st = findStore_(store && store.storeId ? store.storeId : store);
    if (!st) return fail_('STORE_REQUIRED');
    var label = serverRosterLabelForStore_(st);
    if (dateStr) {
      var daily = readServerRosterDailyNames_(label, dateStr);
      if (daily && daily.found) {
        return {
          ok: true,
          storeId: st.id,
          rosterLabel: label,
          date: dateStr,
          names: daily.names,
          source: 'daily',
          dailyMissing: false
        };
      }
      return {
        ok: true,
        storeId: st.id,
        rosterLabel: label,
        date: dateStr,
        names: readServerRosterNames_(label),
        source: 'roster',
        dailyMissing: true
      };
    }
    var names = readServerRosterNames_(label);
    return { ok: true, storeId: st.id, rosterLabel: label, names: names, source: 'roster', dailyMissing: false };
  } catch (err) {
    Logger.log('getServerRoster error: %s', errMsg_(err));
    if (/MAC_DB_/.test(errMsg_(err))) return fail_('MAC_DB_READ_UNAVAILABLE');   // v90
    return fail_('SERVER_ERROR', '無法讀取服務生名單');
  }
}

function nightlyNormalizeYmd_(v) {
  var s = String(v == null ? '' : v).trim();
  var m = s.match(/^(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})/);
  if (!m) return '';
  function pad(n){ n = Number(n); return (n < 10 ? '0' : '') + n; }
  return m[1] + '-' + pad(m[2]) + '-' + pad(m[3]);
}

/**
 * Pure filter used by readServerRosterDailyNames_ and tests.
 * rows: array of {日期, 店別分組, POS帳號, 開單數, ...} or parallel arrays by header.
 * Returns { found, names } — found is true if any row matches store+date (even 開單數 0).
 * Names are unique, sorted by 開單數 desc then name, skipping 待補/online/kiosklite.
 */
function filterServerRosterDailyRows_(records, label, dateStr) {
  var want = String(label || '').trim();
  var ymd = nightlyNormalizeYmd_(dateStr);
  var found = false;
  var items = [];
  var seen = {};
  var i;
  records = records || [];
  for (i = 0; i < records.length; i++) {
    var rec = records[i] || {};
    var rowDate = nightlyNormalizeYmd_(rec['日期'] != null ? rec['日期'] : rec.date);
    var group = String(rec['店別分組'] != null ? rec['店別分組'] : (rec.store || rec.group || '')).trim();
    if (!ymd || rowDate !== ymd) continue;
    if (group !== want) continue;
    found = true;
    var pos = String(rec['POS帳號'] != null ? rec['POS帳號'] : (rec.name || rec.pos || '')).trim();
    if (!pos) continue;
    var lower = pos.toLowerCase();
    if (pos === PENDING || lower === 'online' || lower === 'kiosklite') continue;
    if (seen[lower]) continue;
    seen[lower] = true;
    var orders = rec['開單數'] != null ? rec['開單數'] : rec.orders;
    var n = Number(orders);
    items.push({ name: pos, orders: isFinite(n) ? n : 0 });
  }
  items.sort(function(a, b) {
    if (b.orders !== a.orders) return b.orders - a.orders;
    return String(a.name).localeCompare(String(b.name), 'zh-Hant');
  });
  var names = [];
  for (i = 0; i < items.length; i++) names.push(items[i].name);
  return { found: found, names: names };
}

/** 唯讀（v90：Mac server_roster_daily），不寫入。 */
function readServerRosterDailyNames_(label, dateStr) {
  var want = String(label || '').trim();
  var ymd = nightlyNormalizeYmd_(dateStr);
  if (!want || !ymd) return { found: false, names: [] };
  var sh = macTabSheet_(SERVER_ROSTER_DAILY_TAB_NAME);   // v90：Mac server_roster_daily；連不上 → 丟 MAC_DB_READ_UNAVAILABLE
  if (!sh) return { found: false, names: [] };
  var lastRow = sh.getLastRow();
  if (lastRow < 2) return { found: false, names: [] };
  var lastCol = Math.max(sh.getLastColumn(), 1);
  var values = sh.getRange(1, 1, lastRow, lastCol).getDisplayValues();
  var headers = (values[0] || []).map(function(h){ return String(h == null ? '' : h).trim(); });
  var idx = {};
  var h;
  for (h = 0; h < headers.length; h++) if (headers[h]) idx[headers[h]] = h;
  if (idx['日期'] == null || idx['店別分組'] == null || idx['POS帳號'] == null) {
    return { found: false, names: [] };
  }
  var records = [];
  var r;
  for (r = 1; r < values.length; r++) {
    var row = values[r] || [];
    records.push({
      '日期': row[idx['日期']],
      '店別分組': row[idx['店別分組']],
      'POS帳號': row[idx['POS帳號']],
      '開單數': idx['開單數'] != null ? row[idx['開單數']] : ''
    });
  }
  return filterServerRosterDailyRows_(records, label, ymd);
}

function serverRosterLabelForStore_(store) {
  if (!store) return '';
  if (store.id === 'plano') return 'Plano 1505';
  if (store.id === 'lewisville') return 'Lewisville 2505';
  if (store.id === 'fortworth') return 'Fort Worth 3840';
  return String(store.shortName || store.name || '').trim();
}

/** 唯讀（v90：Mac server_roster），不寫入。 */
function readServerRosterNames_(label) {
  var want = String(label || '').trim();
  if (!want) return [];
  var sh = macTabSheet_(SERVER_ROSTER_TAB_NAME);   // v90：Mac server_roster；連不上 → 丟 MAC_DB_READ_UNAVAILABLE
  if (!sh) return [];
  var lastRow = sh.getLastRow();
  if (lastRow < 2) return [];
  var lastCol = Math.max(3, Math.min(10, sh.getLastColumn() || 1));
  var values = sh.getRange(2, 1, lastRow - 1, lastCol).getDisplayValues();
  var seen = {};
  var names = [];
  var i;
  for (i = 0; i < values.length; i++) {
    var row = values[i] || [];
    var group = String(row[0] == null ? '' : row[0]).trim();
    var pos = String(row[1] == null ? '' : row[1]).trim();
    var allStores = String(row[2] == null ? '' : row[2]).trim();
    if (!pos) continue;
    var lower = pos.toLowerCase();
    if (pos === PENDING || lower === 'online' || lower === 'kiosklite') continue;
    if (group !== want && !serverRosterAllStoresHas_(allStores, want)) continue;
    if (seen[lower]) continue;
    seen[lower] = true;
    names.push(pos);
  }
  return names;
}

function serverRosterAllStoresHas_(raw, label) {
  var s = String(raw || '').trim();
  var want = String(label || '').trim();
  if (!s || !want) return false;
  if (s === want) return true;
  var parts = s.split(/[、／\/,，;；|]/);
  var i;
  for (i = 0; i < parts.length; i++) {
    if (String(parts[i] || '').trim() === want) return true;
  }
  return false;
}


function nightlyRosterHeaderIndex_(idx, names) {
  names = names || [];
  var i;
  var k;
  var keys;
  for (i = 0; i < names.length; i++) {
    if (idx[names[i]] != null) return idx[names[i]];
  }
  keys = [];
  for (k in idx) if (idx.hasOwnProperty(k)) keys.push(k);
  for (i = 0; i < names.length; i++) {
    var want = String(names[i] || '');
    if (!want) continue;
    for (k = 0; k < keys.length; k++) {
      if (keys[k].indexOf(want) === 0) return idx[keys[k]];
    }
  }
  return null;
}

function nightlyRosterSheetHeaders_(sh) {
  if (!sh) return [];
  var lastCol = Math.max(sh.getLastColumn(), 1);
  return (sh.getRange(1, 1, 1, lastCol).getDisplayValues()[0] || []).map(function(h){
    return String(h == null ? '' : h).trim();
  });
}

function nightlyRosterHeaderMap_(headers) {
  var idx = {};
  var i;
  for (i = 0; i < headers.length; i++) if (headers[i]) idx[headers[i]] = i;
  return idx;
}

function nightlyRosterBuildRow_(headers, valuesByName) {
  var row = [];
  var i;
  for (i = 0; i < headers.length; i++) {
    var h = headers[i];
    row.push(h && Object.prototype.hasOwnProperty.call(valuesByName, h) ? valuesByName[h] : '');
  }
  return row;
}

function nightlyRosterNowRoster_() {
  try {
    return Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd h:mm a") + ' CT';
  } catch (e0) {
    return '';
  }
}

function nightlyRosterNowDaily_() {
  try {
    return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm');
  } catch (e0) {
    return '';
  }
}

/**
 * After a successful Totals Report submit, append any submitted server names
 * that are not already on server_roster for that store (trim, case-insensitive).
 * Also append to server_roster_daily for the same store/date when that tab exists,
 * because the picker prefers the daily list.
 * Never modifies existing rows or headers. Missing tabs are skipped (not created).
 * Source column 資料來源 is set to 'manual v32a' only when that column already exists.
 */
function appendManualServersToRoster_(store, dateStr, serverNames) {
  var out = { ok: true, rosterAdded: [], dailyAdded: [] };
  var label = serverRosterLabelForStore_(store && store.id ? store : findStore_(store));
  dateStr = nightlyNormalizeYmd_(dateStr);
  serverNames = serverNames || [];
  var unique = [];
  var seenWant = {};
  var i;
  for (i = 0; i < serverNames.length; i++) {
    var nm = String(serverNames[i] == null ? '' : serverNames[i]).trim();
    if (!nm || nm === PENDING) continue;
    var low = nm.toLowerCase();
    if (seenWant[low]) continue;
    seenWant[low] = true;
    unique.push(nm);
  }
  if (!label || !unique.length) return out;
  var ss = null;   // v90：寫 Mac（/dctab/write append），不開試算表
  out.rosterAdded = appendManualNamesToRosterSheet_(ss, label, unique);
  if (dateStr) out.dailyAdded = appendManualNamesToRosterDailySheet_(ss, label, dateStr, unique);
  return out;
}

function appendManualNamesToRosterSheet_(ss, label, names) {
  var added = [];
  var sh = macTabSheet_(SERVER_ROSTER_TAB_NAME);   // v90
  if (!sh) return added;
  var pending = [];
  var headers = nightlyRosterSheetHeaders_(sh);
  var idx = nightlyRosterHeaderMap_(headers);
  var groupI = nightlyRosterHeaderIndex_(idx, ['店別分組']);
  var nameI = nightlyRosterHeaderIndex_(idx, ['POS帳號']);
  if (groupI == null || nameI == null) return added;
  var allI = nightlyRosterHeaderIndex_(idx, ['所有店別']);
  var lastRow = sh.getLastRow();
  var lastCol = Math.max(sh.getLastColumn(), headers.length, 1);
  var existing = {};
  if (lastRow >= 2) {
    var values = sh.getRange(2, 1, lastRow - 1, lastCol).getDisplayValues();
    var r;
    for (r = 0; r < values.length; r++) {
      var row = values[r] || [];
      var group = String(row[groupI] == null ? '' : row[groupI]).trim();
      var pos = String(row[nameI] == null ? '' : row[nameI]).trim();
      var allStores = allI != null ? String(row[allI] == null ? '' : row[allI]).trim() : '';
      if (!pos) continue;
      if (group !== label && !serverRosterAllStoresHas_(allStores, label)) continue;
      existing[pos.toLowerCase()] = true;
    }
  }
  var sourceKey = idx['資料來源'] != null ? '資料來源' : '';
  var now = nightlyRosterNowRoster_();
  var n;
  for (n = 0; n < names.length; n++) {
    var name = names[n];
    if (existing[name.toLowerCase()]) continue;
    var valuesByName = {};
    valuesByName['店別分組'] = label;
    valuesByName['POS帳號'] = name;
    if (idx['所有店別'] != null) valuesByName['所有店別'] = label;
    if (idx['跨店'] != null) valuesByName['跨店'] = '否';
    if (idx['開單數(依讀取時間)'] != null) valuesByName['開單數(依讀取時間)'] = 0;
    else if (idx['開單數'] != null) valuesByName['開單數'] = 0;
    if (idx['角色'] != null) valuesByName['角色'] = PENDING;
    if (idx['啟用狀態'] != null) valuesByName['啟用狀態'] = PENDING;
    if (sourceKey) valuesByName[sourceKey] = SERVER_ROSTER_MANUAL_SOURCE;
    if (idx['讀取時間'] != null) valuesByName['讀取時間'] = now;
    if (idx['備註'] != null) valuesByName['備註'] = 'Totals Report 手動新增';
    pending.push({ values: valuesByName });
    existing[name.toLowerCase()] = true;
    added.push(name);
  }
  if (pending.length) macTabWrite_(SERVER_ROSTER_TAB_NAME, 'append', pending);   // v90：Mac server_roster
  return added;
}

function appendManualNamesToRosterDailySheet_(ss, label, dateStr, names) {
  var added = [];
  var sh = macTabSheet_(SERVER_ROSTER_DAILY_TAB_NAME);   // v90
  if (!sh) return added;
  var pending = [];
  var headers = nightlyRosterSheetHeaders_(sh);
  var idx = nightlyRosterHeaderMap_(headers);
  var dateI = nightlyRosterHeaderIndex_(idx, ['日期']);
  var groupI = nightlyRosterHeaderIndex_(idx, ['店別分組']);
  var nameI = nightlyRosterHeaderIndex_(idx, ['POS帳號']);
  if (dateI == null || groupI == null || nameI == null) return added;
  var lastRow = sh.getLastRow();
  var lastCol = Math.max(sh.getLastColumn(), headers.length, 1);
  var existing = {};
  if (lastRow >= 2) {
    var values = sh.getRange(2, 1, lastRow - 1, lastCol).getDisplayValues();
    var r;
    for (r = 0; r < values.length; r++) {
      var row = values[r] || [];
      var rowDate = nightlyNormalizeYmd_(row[dateI]);
      var group = String(row[groupI] == null ? '' : row[groupI]).trim();
      var pos = String(row[nameI] == null ? '' : row[nameI]).trim();
      if (!pos || rowDate !== dateStr || group !== label) continue;
      existing[pos.toLowerCase()] = true;
    }
  }
  var sourceKey = idx['資料來源'] != null ? '資料來源' : '';
  var now = nightlyRosterNowDaily_();
  var n;
  for (n = 0; n < names.length; n++) {
    var name = names[n];
    if (existing[name.toLowerCase()]) continue;
    var valuesByName = {};
    valuesByName['日期'] = dateStr;
    valuesByName['店別分組'] = label;
    valuesByName['POS帳號'] = name;
    if (idx['開單數'] != null) valuesByName['開單數'] = 0;
    if (idx['跨店'] != null) valuesByName['跨店'] = '否';
    if (sourceKey) valuesByName[sourceKey] = SERVER_ROSTER_MANUAL_SOURCE;
    if (idx['讀取時間'] != null) valuesByName['讀取時間'] = now;
    if (idx['備註'] != null) valuesByName['備註'] = 'Totals Report 手動新增';
    pending.push({ values: valuesByName });
    existing[name.toLowerCase()] = true;
    added.push(name);
  }
  if (pending.length) macTabWrite_(SERVER_ROSTER_DAILY_TAB_NAME, 'append', pending);   // v90：Mac server_roster_daily
  return added;
}

function nightlyTruthy_(v) {
  if (v === true || v === 1) return true;
  var s = String(v == null ? '' : v).trim().toLowerCase();
  return s === 'true' || s === '1' || s === 'yes';
}

function nightlyPrefixTestNote_(notes) {
  var s = String(notes == null ? '' : notes).trim();
  if (!s) return '測試';
  if (s.indexOf('測試') === 0) return s;
  return '測試' + s;
}

function nightlyAppendTestPhotoStatus_(status) {
  var s = String(status == null ? '' : status).trim();
  if (s.indexOf('測試照片') >= 0) return s;
  return s ? ('測試照片｜' + s) : '測試照片';
}

function nightlyAppendTestModeStatus_(status) {
  var s = String(status == null ? '' : status).trim();
  if (s.indexOf('測試模式') >= 0) return s;
  return s ? ('測試模式｜' + s) : '測試模式';
}

/**
 * 上傳 Nightly Closing 的 POS 報表照片或上傳人確認簽名 PNG。
 * 寫入該店 photos 子資料夾，不覆寫工作階段的開店檢查簽名。
 * meta: { date, storeId, kind: 'pos'|'signature'|'uploader_signature', n, serverName, source, capturedAt }
 */
function uploadNightlyClosingFile(token, meta, dataUrl) {
  var reason = '';
  try {
    var session = loadSession_(token);
    if (!session) {
      return logFail_('NO_SESSION', '', 'no session for token (len=' + String(token || '').length + ')');
    }
    var denied = denyUnlessHomeItem_(session, 'closing');
    if (denied) return denied;

    meta = parseMeta_(meta);
    var dataInfo = describeDataUrl_(dataUrl);
    Logger.log('uploadNightlyClosingFile start kind=%s n=%s store=%s dataUrl=%s',
      meta.kind, meta.n, meta.storeId || meta.store, dataInfo);

    var store = findStore_(meta.storeId || meta.store);
    if (!store) {
      return logFail_('STORE_REQUIRED', '', 'store not found: ' + String(meta.storeId || meta.store || ''));
    }

    var kind = String(meta.kind || '').trim().toLowerCase();
    if (kind !== 'pos' && kind !== 'signature' && kind !== 'uploader_signature') {
      return logFail_('BAD_REQUEST', '無效的上傳類型', 'bad kind=' + kind);
    }
    var n = Number(meta.n);
    if (kind === 'pos') {
      if (!isFinite(n) || n < 1 || n > 1) {
        return logFail_('BAD_REQUEST', '無效的照片序號', 'bad n=' + meta.n + ' for pos');
      }
    } else if (kind === 'uploader_signature') {
      n = 1;
    } else if (!isFinite(n) || n < 1 || n > NIGHTLY_CLOSING_MAX_SERVERS) {
      return logFail_('BAD_REQUEST', '無效的簽名序號', 'bad n=' + meta.n);
    }

    var blob;
    try {
      blob = blobFromDataUrl_(dataUrl, (kind === 'signature' || kind === 'uploader_signature') ? 'image/png' : 'image/jpeg');
    } catch (decErr) {
      return logFail_('PHOTO_FAILED', '無法讀取檔案：' + errMsg_(decErr), 'decode threw: ' + errMsg_(decErr));
    }
    if (!blob) {
      return logFail_('PHOTO_FAILED', '無法讀取檔案', 'blobFromDataUrl_ returned null; ' + dataInfo);
    }
    if (kind === 'pos') {
      blob = posNormalizeImageBlob_(blob);
    }

    var datePart = sanitizeDate_(meta.date) || Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
    var source = String(meta.source || '').trim().toLowerCase();
    if (source !== 'camera' && source !== 'gallery') source = '';
    var fname;
    if (kind === 'uploader_signature') {
      var signer = nightlyUploaderSignerName_(session);
      if (!signer) {
        return logFail_('BAD_REQUEST', '請完成上傳人確認簽名', 'no session signer name');
      }
      fname = nightlyUploaderSignatureFileName_(datePart, store, signer);
    } else if (kind === 'signature') {
      fname = [datePart, fileNamePart_(store.shortName), '小費簽名', String(Math.floor(n)), fileNamePart_(meta.serverName || 'server')].join('_') + '.png';
    } else {
      var nameParts = [datePart, fileNamePart_(store.shortName), 'POS報表', String(Math.floor(n))];
      if (source) nameParts.push(fileNamePart_(source));
      fname = nameParts.join('_') + '.jpg';
    }

    var folder;
    try {
      folder = storePhotosFolder_(store);
    } catch (folderErr) {
      return logFail_('PHOTO_FAILED', errMsg_(folderErr), 'storePhotosFolder_ failed: ' + errMsg_(folderErr));
    }

    var file;
    try {
      file = folder.createFile(blob.setName(fname));
    } catch (createErr) {
      return logFail_('PHOTO_FAILED', '無法寫入 Drive：' + errMsg_(createErr), 'createFile failed: ' + errMsg_(createErr));
    }

    var capturedAt = String(meta.capturedAt || '').trim();
    var desc = [];
    if (capturedAt) desc.push('captured_at=' + capturedAt);
    if (source) desc.push('source=' + source);
    desc.push('kind=' + kind);
    desc.push('tz=America/Chicago');
    try { file.setDescription(desc.join('; ')); } catch (e2) {}

    var out = {
      ok: true,
      fileId: String(file.getId()),
      name: String(file.getName()),
      url: 'https://drive.google.com/file/d/' + file.getId() + '/view'
    };
    Logger.log('uploadNightlyClosingFile success fileId=%s name=%s', out.fileId, out.name);
    return out;
  } catch (err) {
    return logFail_('PHOTO_FAILED', errMsg_(err), 'uncaught: ' + errMsg_(err));
  }
}

function nightlyCents_(n) {
  return Math.round(Number(n) * 100);
}

/**
 * 依小費淨額與各列「全天／半天」計算分潤。
 * 自動半天為全天份額的一半；手改的半天金額固定，其餘依權重重算。
 * unit = (net - 手改半天合計) / (nFull + 0.5 * nAutoHalf)；全天 = unit，自動半天 = unit/2。
 * 餘數分加在最後一位全天（若無全天則最後一位自動半天）。
 * 全為手改半天且合計不等於淨額時回未分配錯誤。
 */
function computeNightlyServerShares_(net, rows) {
  rows = rows || [];
  if (net == null || !isFinite(Number(net))) {
    return { ok: false, error: '請先完成小費合計', shares: [], perPerson: null };
  }
  net = nightlyMoney2_(net);
  var shares = [];
  var halfSum = 0;
  var fullIdx = [];
  var autoHalfIdx = [];
  var i;
  for (i = 0; i < rows.length; i++) {
    var rec = rows[i] || {};
    var typ = String(rec.shareType || rec.type || '全天').trim();
    if (typ !== '半天') typ = '全天';
    var item = { name: String(rec.name || '').trim(), shareType: typ, amount: null };
    if (typ === '半天') {
      var manual = false;
      if (rec.halfManual === true || rec.halfManual === 'true') manual = true;
      else if (rec.halfManual === false || rec.halfManual === 'false' || rec.autoHalf === true) manual = false;
      else {
        var peek = rec.amount != null ? rec.amount : rec.tipAmount;
        manual = !(peek == null || String(peek).trim() === '');
      }
      if (manual) {
        var raw = rec.amount != null ? rec.amount : rec.tipAmount;
        var n = Number(raw);
        if (raw == null || String(raw).trim() === '' || !isFinite(n) || n < 0) {
          return { ok: false, error: '半天金額須為 0 或正數', shares: [], perPerson: null };
        }
        item.amount = nightlyMoney2_(n);
        item.halfManual = true;
        halfSum = nightlyMoney2_(halfSum + item.amount);
      } else {
        item.halfManual = false;
        autoHalfIdx.push(i);
      }
    } else {
      fullIdx.push(i);
    }
    shares.push(item);
  }
  if (nightlyCents_(halfSum) > nightlyCents_(net)) {
    return { ok: false, error: '半天金額合計不可超過小費淨額', shares: shares, perPerson: null, halfSum: halfSum };
  }
  var pool = nightlyMoney2_(net - halfSum);
  var nFull = fullIdx.length;
  var nAuto = autoHalfIdx.length;
  if (!nFull && !nAuto) {
    if (Math.abs(halfSum - net) > 0.01) {
      var leftover = nightlyMoney2_(net - halfSum);
      return { ok: false, error: '尚有未分配小費 $' + leftover.toFixed(2), shares: shares, perPerson: null, unallocated: leftover };
    }
    return { ok: true, shares: shares, perPerson: null, halfSum: halfSum };
  }
  var poolCents = nightlyCents_(pool);
  var denomHalves = nFull * 2 + nAuto;
  if (denomHalves < 1) {
    return { ok: false, error: '分潤計算失敗', shares: shares, perPerson: null };
  }
  var halfUnit = Math.floor(poolCents / denomHalves);
  var fullUnit = Math.floor((poolCents * 2) / denomHalves);
  var assigned = 0;
  for (i = 0; i < nAuto; i++) {
    shares[autoHalfIdx[i]].amount = halfUnit / 100;
    assigned += halfUnit;
  }
  for (i = 0; i < nFull; i++) {
    shares[fullIdx[i]].amount = fullUnit / 100;
    assigned += fullUnit;
  }
  var rem = poolCents - assigned;
  if (rem) {
    if (nFull) {
      var lastF = fullIdx[nFull - 1];
      shares[lastF].amount = nightlyMoney2_(shares[lastF].amount + rem / 100);
    } else {
      var lastH = autoHalfIdx[nAuto - 1];
      shares[lastH].amount = nightlyMoney2_(shares[lastH].amount + rem / 100);
    }
  }
  return { ok: true, shares: shares, perPerson: nFull ? fullUnit / 100 : null, halfSum: halfSum, pool: pool };
}

function formatNightlyShareDetail_(shares) {
  shares = shares || [];
  var parts = [];
  var i;
  for (i = 0; i < shares.length; i++) {
    var rec = shares[i] || {};
    var amt = rec.amount == null ? '' : nightlyMoney2_(rec.amount).toFixed(2);
    parts.push(String(rec.name || '') + '｜' + String(rec.shareType || '全天') + '｜' + amt);
  }
  return parts.join('；');
}

function nightlyRowConfirmed_(sv) {
  var st = String((sv && (sv.status || sv.shareStatus)) || '').trim();
  if (st === '已確認') return true;
  return false;
}

function validateNightlyClosingShares_(net, serversIn) {
  serversIn = serversIn || [];
  var i;
  for (i = 0; i < serversIn.length; i++) {
    if (!nightlyRowConfirmed_(serversIn[i])) {
      return { error: '請先按「確認」鎖定結帳內容' };
    }
  }
  var computed = computeNightlyServerShares_(net, serversIn);
  if (!computed.ok) return { error: computed.error };
  var sum = 0;
  for (i = 0; i < computed.shares.length; i++) {
    var got = computed.shares[i];
    var sent = serversIn[i] || {};
    var sentAmt = sent.amount != null ? sent.amount : sent.tipAmount;
    if (sentAmt == null || !isFinite(Number(sentAmt)) || Math.abs(nightlyMoney2_(sentAmt) - got.amount) > 0.01) {
      return { error: '全天／半天金額與伺服端重算不符，請重新確認' };
    }
    if (got.shareType === '半天' && got.amount < 0) {
      return { error: '半天金額須為 0 或正數' };
    }
    sum = nightlyMoney2_(sum + got.amount);
  }
  if (net != null && Math.abs(sum - nightlyMoney2_(net)) > 0.01) {
    return { error: '分潤合計須等於小費淨額' };
  }
  return { ok: true, shares: computed.shares, perPerson: computed.perPerson, detail: formatNightlyShareDetail_(computed.shares) };
}


var NIGHTLY_CLOSING_EMAIL_MAX_RECIPIENTS = 5;
var NIGHTLY_CLOSING_EMAIL_FROM_NAME = '五味鼎 Daily Check';

function nightlyClosingStoreShortName_(storeId) {
  var id = String(storeId || '').trim().toLowerCase();
  if (id === 'plano') return 'Plano 1505';
  if (id === 'lewisville') return 'Lewisville 2505';
  if (id === 'fortworth') return 'Fort Worth 3840';
  return '';
}

function nightlyClosingEmailFmtMoney_(v) {
  if (v == null || v === '' || v === PENDING) return PENDING;
  var n = Number(v);
  if (!isFinite(n)) return PENDING;
  n = nightlyMoney2_(n);
  var sign = n < 0 ? '-' : '';
  return sign + '$' + Math.abs(n).toFixed(2);
}

function nightlyClosingEmailFmtCount_(v) {
  if (v == null || v === '' || v === PENDING) return PENDING;
  var n = Number(v);
  if (!isFinite(n)) return PENDING;
  return String(Math.floor(n));
}

function nightlyClosingEmailSubject_(storeName, dateStr) {
  var store = String(storeName || '').trim() || PENDING;
  var date = String(dateStr || '').trim() || PENDING;
  return '五味鼎 ' + store + ' 日結 ' + date;
}

function nightlyClosingEmailServerLines_(info) {
  info = info || {};
  var rows = info.servers || info.serverShares || [];
  var lines = [];
  var i;
  for (i = 0; i < rows.length; i++) {
    var rec = rows[i] || {};
    var name = String(rec.name || '').trim() || ('服務生 ' + (i + 1));
    var amt = nightlyClosingEmailFmtMoney_(rec.amount != null ? rec.amount : rec.tipAmount);
    var typ = String(rec.shareType || rec.type || '').trim();
    var line = name + ' ' + amt;
    if (typ === '半天') line += '（半天）';
    lines.push(line);
  }
  return lines;
}

function nightlyClosingEmailBody_(info) {
  info = info || {};
  var store = String(info.storeName || nightlyClosingStoreShortName_(info.storeId) || '').trim() || PENDING;
  var date = String(info.date || '').trim() || PENDING;
  var servers = (info.serverCount == null || info.serverCount === '') ? PENDING : String(info.serverCount);
  var checker = String(info.checker == null ? '' : info.checker).trim() || PENDING;
  var lines = [
    '五味鼎 ' + store + ' 日結單 ' + date,
    '折扣 ' + nightlyClosingEmailFmtMoney_(info.discount),
    'Drawer Cash ' + nightlyClosingEmailFmtMoney_(info.drawerCash) + '｜實際現金 ' + nightlyClosingEmailFmtMoney_(info.actualCash) + '｜Over/Short ' + nightlyClosingEmailFmtMoney_(info.overShort),
    '信用卡批次 ' + nightlyClosingEmailFmtMoney_(info.ccBatch),
    '小費總額 ' + nightlyClosingEmailFmtMoney_(info.tipsTotal) + '（淨額 ' + nightlyClosingEmailFmtMoney_(info.tipsNet) + '）｜服務生 ' + servers + ' 人'
  ];
  var shareLines = nightlyClosingEmailServerLines_(info);
  var i;
  for (i = 0; i < shareLines.length; i++) lines.push(shareLines[i]);
  lines.push('填寫人 ' + checker);
  return lines.join('\n');
}

function nightlyIsValidEmail_(s) {
  s = String(s == null ? '' : s).trim();
  if (!s || s.length > 254) return false;
  if (s.indexOf('..') >= 0) return false;
  return /^[^\s@,;，；]+@[^\s@,;，；]+\.[^\s@,;，；]+$/.test(s);
}

/** Split a comma-separated recipient string. Max 5 addresses. */
function nightlyParseEmailRecipients_(raw) {
  var s = String(raw == null ? '' : raw).trim();
  if (!s) return { error: '請輸入收件人 Email', emails: [] };
  var parts = s.split(/[,，]+/);
  var emails = [];
  var seen = {};
  var i;
  for (i = 0; i < parts.length; i++) {
    var e = String(parts[i] || '').trim();
    if (!e) continue;
    if (!nightlyIsValidEmail_(e)) return { error: '收件人 Email 格式不正確', emails: [] };
    var key = e.toLowerCase();
    if (seen[key]) continue;
    seen[key] = true;
    emails.push(e);
  }
  if (!emails.length) return { error: '請輸入收件人 Email', emails: [] };
  if (emails.length > NIGHTLY_CLOSING_EMAIL_MAX_RECIPIENTS) {
    return { error: '收件人最多 5 個', emails: [] };
  }
  return { error: '', emails: emails };
}

function nightlyEmailErrorMessage_(err) {
  var s = errMsg_(err);
  if (!s) s = String(err == null ? '' : err);
  if (/quota|limit exceeded|service invoked too many times|daily sending|sending quota|rate.?limit/i.test(s)) {
    return '今日寄信次數已用完，請稍後再試';
  }
  return '寄送失敗，請稍後再試';
}

/**
 * Send the nightly-closing summary email. Does not write to any sheet.
 * Uses MailApp (script.send_mail only), not GmailApp.
 * Success: {ok:true, sentTo}
 */
function sendClosingEmail(token, payload) {
  try {
    var session = loadSession_(token);
    if (!session) return fail_('NO_SESSION');
    var denied = denyUnlessHomeItem_(session, 'closing');
    if (denied) return denied;
    payload = payload || {};
    var parsed = nightlyParseEmailRecipients_(payload.to || payload.recipients || payload.email || '');
    if (parsed.error) return fail_('BAD_REQUEST', parsed.error);
    var store = findStore_(payload.storeId || payload.store);
    if (!store) return fail_('STORE_REQUIRED');
    var dateStr = sanitizeDate_(payload.date) || '';
    if (!dateStr) return fail_('DATE_REQUIRED');
    var storeName = nightlyClosingStoreShortName_(store.id);
    var checker = String(payload.checker || session.display_name || session.account_id || '').trim();
    var info = {
      storeId: store.id,
      storeName: storeName,
      date: dateStr,
      netSales: payload.netSales,
      tax: payload.tax,
      discount: payload.discount,
      drawerCash: (payload.drawerCash != null) ? payload.drawerCash : payload.expectedCash,
      actualCash: payload.actualCash,
      overShort: payload.overShort,
      ccBatch: payload.ccBatch,
      tipsTotal: payload.tipsTotal,
      tipsNet: payload.tipsNet,
      serverCount: payload.serverCount,
      voidCount: payload.voidCount,
      voidAmount: payload.voidAmount,
      voidItemCount: payload.voidItemCount,
      voidItemAmount: payload.voidItemAmount,
      servers: payload.servers || payload.serverShares || [],
      checker: checker
    };
    var subject = nightlyClosingEmailSubject_(storeName, dateStr);
    var body = nightlyClosingEmailBody_(info);
    var to = parsed.emails.join(',');
    MailApp.sendEmail({
      to: to,
      subject: subject,
      body: body,
      name: NIGHTLY_CLOSING_EMAIL_FROM_NAME
    });
    return { ok: true, sentTo: to };
  } catch (err) {
    Logger.log('sendClosingEmail error: %s', errMsg_(err));
    return fail_('SERVER_ERROR', nightlyEmailErrorMessage_(err));
  }
}


var NIGHTLY_DRIVE_PDF_LIMIT = 50;

function nightlySanitizeDrivePdfQuery_(query) {
  var s = String(query == null ? '' : query).trim();
  s = s.replace(/['"\\]/g, ' ').replace(/\s+/g, ' ').trim();
  if (s.length > 80) s = s.slice(0, 80);
  return s;
}

/**
 * v33c: the Drive picker lists PDFs AND image files (photos of the Totals Report saved to Drive).
 * Images go through the same OCR.space photo path (engine 2, engine 3 on retry).
 */
var NIGHTLY_DRIVE_IMAGE_MIMES = ['image/jpeg', 'image/jpg', 'image/png', 'image/heic', 'image/heif', 'image/webp', 'image/gif', 'image/bmp', 'image/tiff'];

function nightlyIsDriveImageMime_(mime) {
  var m = String(mime || '').trim().toLowerCase();
  return NIGHTLY_DRIVE_IMAGE_MIMES.indexOf(m) >= 0;
}

function nightlyDrivePdfSearchQuery_(filter) {
  var mimes = ["mimeType = 'application/pdf'"];
  for (var mi = 0; mi < NIGHTLY_DRIVE_IMAGE_MIMES.length; mi++) {
    if (NIGHTLY_DRIVE_IMAGE_MIMES[mi] === 'image/jpg') continue;
    mimes.push("mimeType = '" + NIGHTLY_DRIVE_IMAGE_MIMES[mi] + "'");
  }
  var q = '(' + mimes.join(' or ') + ') and trashed = false';
  var title = nightlySanitizeDrivePdfQuery_(filter);
  if (title) q += " and title contains '" + title + "'";
  return q;
}

function nightlyFormatDrivePdfModified_(date) {
  if (!date) return '';
  try {
    if (typeof Utilities !== 'undefined' && Utilities.formatDate) {
      return Utilities.formatDate(date, TZ, 'yyyy-MM-dd HH:mm');
    }
  } catch (e) {}
  try {
    var d = (date instanceof Date) ? date : new Date(date);
    if (isNaN(d.getTime())) return '';
    function pad(n) { n = Number(n); return (n < 10 ? '0' : '') + n; }
    return d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate()) + ' ' + pad(d.getHours()) + ':' + pad(d.getMinutes());
  } catch (e2) {
    return '';
  }
}

/** Pull up to `limit` files from a DriveApp iterator, newest first. Does not open or read file bytes. */
function nightlyCollectDrivePdfs_(iterator, limit) {
  var cap = (limit > 0) ? limit : NIGHTLY_DRIVE_PDF_LIMIT;
  var recs = [];
  if (!iterator) return [];
  while (iterator.hasNext() && recs.length < cap) {
    var f = iterator.next();
    var updated = null;
    try { updated = f.getLastUpdated ? f.getLastUpdated() : null; } catch (e1) { updated = null; }
    var ms = 0;
    try { if (updated) ms = updated.getTime(); } catch (e2) { ms = 0; }
    var fMime = '';
    try { fMime = String((f.getMimeType && f.getMimeType()) || '').toLowerCase(); } catch (e3) { fMime = ''; }
    recs.push({
      id: String((f.getId && f.getId()) || ''),
      name: String((f.getName && f.getName()) || ''),
      modified: nightlyFormatDrivePdfModified_(updated),
      kind: nightlyIsDriveImageMime_(fMime) ? 'image' : 'pdf',
      _ms: isFinite(ms) ? ms : 0
    });
  }
  recs.sort(function(a, b) {
    if (b._ms !== a._ms) return b._ms - a._ms;
    return String(a.name).localeCompare(String(b.name), 'zh-Hant');
  });
  var out = [];
  var i;
  for (i = 0; i < recs.length; i++) {
    out.push({ id: recs[i].id, name: recs[i].name, modified: recs[i].modified, kind: recs[i].kind });
  }
  return out;
}

/**
 * List PDFs and image files (v33c) in the script user's Drive (no download/open/OCR).
 * Session gate matches other closing calls. Uses DriveApp.searchFiles only.
 * Success: {ok:true, files:[{id,name,modified}], query}
 */
function listDrivePdfs(token, query) {
  try {
    var session = loadSession_(token);
    if (!session) return fail_('NO_SESSION');
    var denied = denyUnlessHomeItem_(session, 'closing');
    if (denied) return denied;
    var filter = '';
    if (query && typeof query === 'object') {
      filter = query.query != null ? query.query : (query.q != null ? query.q : (query.title || ''));
    } else {
      filter = query;
    }
    var q = nightlyDrivePdfSearchQuery_(filter);
    var files = nightlyCollectDrivePdfs_(DriveApp.searchFiles(q), NIGHTLY_DRIVE_PDF_LIMIT);
    return { ok: true, files: files, query: nightlySanitizeDrivePdfQuery_(filter) };
  } catch (err) {
    Logger.log('listDrivePdfs error: %s', errMsg_(err));
    return fail_('SERVER_ERROR', '無法讀取 Drive 的 PDF／照片清單，請稍後再試');
  }
}


/**
 * v33c: NO LONGER CALLED (the Drive PDF OCR fallback is OCR.space now). Kept unreferenced for rollback/tests.
 * Convert a Drive PDF to a temporary Google Doc with OCR (copy, then insert fallback),
 * using the same rate-limit retry as photo OCR. Caller must trash the returned doc id.
 */
function posOcrConvertPdfWithRetry_(srcFile, fileId, opts) {
  opts = opts || {};
  var copyFn = opts.copyFn || function(resource, id, params) {
    return Drive.Files.copy(resource, id, params);
  };
  var insertFn = opts.insertFn || function(resource, media, params) {
    return Drive.Files.insert(resource, media, params);
  };
  var sleepFn = opts.sleepFn || function(ms) { Utilities.sleep(ms); };
  var uuidFn = opts.uuidFn || function() { return Utilities.getUuid(); };
  var delays = opts.delays || [3000, 6000];
  var lastErr = null;
  var attempt = 0;
  var maxAttempts = 1 + delays.length;
  while (attempt < maxAttempts) {
    try {
      var title = 'wwd-pos-ocr-tmp-' + uuidFn();
      var copied = null;
      var copyFailed = null;
      try {
        copied = copyFn(
          { title: title, mimeType: 'application/vnd.google-apps.document' },
          fileId,
          { convert: true, ocr: true, ocrLanguage: 'en' }
        );
      } catch (copyErr) {
        copyFailed = copyErr;
        posOcrLogError_('posOcrConvertPdfWithRetry_ copy attempt ' + (attempt + 1), copyErr);
        if (isPosOcrRateLimitError_(copyErr)) throw copyErr;
      }
      if (copied && copied.id) {
        return { ok: true, id: String(copied.id), method: 'copy', attempts: attempt + 1 };
      }
      var blob = srcFile.getBlob();
      if (blob && blob.setContentType) {
        try { blob.setContentType('application/pdf'); } catch (eMime) {}
      }
      var inserted = insertFn({ title: title }, blob, { ocr: true, ocrLanguage: 'en', convert: true });
      var newId = inserted && inserted.id ? String(inserted.id) : '';
      if (!newId) throw new Error('OCR 未回傳文件');
      return { ok: true, id: newId, method: 'insert', attempts: attempt + 1 };
    } catch (err) {
      lastErr = err;
      posOcrLogError_('posOcrConvertPdfWithRetry_ attempt ' + (attempt + 1) + '/' + maxAttempts, err);
      if (!isPosOcrRateLimitError_(err) || attempt >= delays.length) {
        return { ok: false, error: err, attempts: attempt + 1 };
      }
      try { sleepFn(delays[attempt]); } catch (eSleep) {}
      attempt++;
    }
  }
  return { ok: false, error: lastErr, attempts: attempt };
}

/* ===== v59：原生 PDF 文字讀取補上 ASCII85 + Flate（zlib）解碼，純 JS，不呼叫任何外部服務 =====
 * 原因：Email Bot 存進 Drive 的 Totals PDF 是 ReportLab 產生的（Filter [/ASCII85Decode /FlateDecode]），
 * v58 的原生讀取器遇到 Flate 就丟錯，只能退回 OCR.space（有次數與 1 MB／3 頁上限）。解得開就先走原生，解不開才退回 OCR。
 * nightlyInflateBytes_ 是 puff.c 的移植（RFC 1951）；輸入／輸出都是 0–255 的數字陣列。 */
var NIGHTLY_INFLATE_MAX_OUT = 8 * 1024 * 1024;
var NIGHTLY_INFLATE_LBASE = [3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 15, 17, 19, 23, 27, 31, 35, 43, 51, 59, 67, 83, 99, 115, 131, 163, 195, 227, 258];
var NIGHTLY_INFLATE_LEXT = [0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1, 1, 2, 2, 2, 2, 3, 3, 3, 3, 4, 4, 4, 4, 5, 5, 5, 5, 0];
var NIGHTLY_INFLATE_DBASE = [1, 2, 3, 4, 5, 7, 9, 13, 17, 25, 33, 49, 65, 97, 129, 193, 257, 385, 513, 769, 1025, 1537, 2049, 3073, 4097, 6145, 8193, 12289, 16385, 24577];
var NIGHTLY_INFLATE_DEXT = [0, 0, 0, 0, 1, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6, 6, 7, 7, 8, 8, 9, 9, 10, 10, 11, 11, 12, 12, 13, 13];
var NIGHTLY_INFLATE_CLORDER = [16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15];

function nightlyInflateBytes_(inp) {
  var pos = 0;
  if (inp.length >= 2 && (inp[0] & 0x0f) === 8 && (((inp[0] << 8) | inp[1]) % 31) === 0) {
    if (inp[1] & 0x20) throw new Error('zlib preset dictionary is not supported');
    pos = 2;
  }
  var out = [], bitBuf = 0, bitCnt = 0;
  function bits(n) {
    var v = bitBuf;
    while (bitCnt < n) {
      if (pos >= inp.length) throw new Error('inflate: ran out of input');
      v |= inp[pos++] << bitCnt;
      bitCnt += 8;
    }
    bitBuf = v >>> n;
    bitCnt -= n;
    return v & ((1 << n) - 1);
  }
  function build(lengths, n) {
    var count = [], symbol = [], i, len, offs = [];
    for (len = 0; len <= 15; len++) count[len] = 0;
    for (i = 0; i < n; i++) count[lengths[i]]++;
    offs[1] = 0;
    for (len = 1; len < 15; len++) offs[len + 1] = offs[len] + count[len];
    for (i = 0; i < n; i++) if (lengths[i] !== 0) symbol[offs[lengths[i]]++] = i;
    return { count: count, symbol: symbol };
  }
  function decode(h) {
    var code = 0, first = 0, index = 0, len, c;
    for (len = 1; len <= 15; len++) {
      code |= bits(1);
      c = h.count[len];
      if (code - c < first) return h.symbol[index + (code - first)];
      index += c;
      first += c;
      first <<= 1;
      code <<= 1;
    }
    throw new Error('inflate: bad Huffman code');
  }
  function codes(lencode, distcode) {
    var sym, len, dist, k;
    for (;;) {
      sym = decode(lencode);
      if (sym < 256) {
        out.push(sym);
      } else if (sym === 256) {
        return;
      } else {
        sym -= 257;
        if (sym >= 29) throw new Error('inflate: bad length symbol');
        len = NIGHTLY_INFLATE_LBASE[sym] + bits(NIGHTLY_INFLATE_LEXT[sym]);
        sym = decode(distcode);
        if (sym >= 30) throw new Error('inflate: bad distance symbol');
        dist = NIGHTLY_INFLATE_DBASE[sym] + bits(NIGHTLY_INFLATE_DEXT[sym]);
        if (dist > out.length) throw new Error('inflate: distance too far back');
        for (k = 0; k < len; k++) out.push(out[out.length - dist]);
      }
      if (out.length > NIGHTLY_INFLATE_MAX_OUT) throw new Error('inflate: output too large');
    }
  }
  var fixedL = null, fixedD = null;
  function fixedTables() {
    if (fixedL) return;
    var l = [], i;
    for (i = 0; i < 144; i++) l[i] = 8;
    for (; i < 256; i++) l[i] = 9;
    for (; i < 280; i++) l[i] = 7;
    for (; i < 288; i++) l[i] = 8;
    fixedL = build(l, 288);
    var d = [];
    for (i = 0; i < 30; i++) d[i] = 5;
    fixedD = build(d, 30);
  }
  var last, type, i;
  do {
    last = bits(1);
    type = bits(2);
    if (type === 0) {
      bitBuf = 0; bitCnt = 0;
      if (pos + 4 > inp.length) throw new Error('inflate: truncated stored block');
      var slen = inp[pos] | (inp[pos + 1] << 8);
      var nlen = inp[pos + 2] | (inp[pos + 3] << 8);
      if ((slen ^ 0xffff) !== nlen) throw new Error('inflate: bad stored block length');
      pos += 4;
      if (pos + slen > inp.length) throw new Error('inflate: truncated stored data');
      for (i = 0; i < slen; i++) out.push(inp[pos++]);
    } else if (type === 1) {
      fixedTables();
      codes(fixedL, fixedD);
    } else if (type === 2) {
      var nlenC = bits(5) + 257, ndist = bits(5) + 1, ncode = bits(4) + 4;
      if (nlenC > 286 || ndist > 30) throw new Error('inflate: bad counts');
      var lengths = [];
      for (i = 0; i < 19; i++) lengths[i] = 0;
      for (i = 0; i < ncode; i++) lengths[NIGHTLY_INFLATE_CLORDER[i]] = bits(3);
      var lencodeCl = build(lengths, 19);
      var idx = 0, sym, rep, prev;
      lengths = [];
      while (idx < nlenC + ndist) {
        sym = decode(lencodeCl);
        if (sym < 16) {
          lengths[idx++] = sym;
        } else {
          prev = 0;
          if (sym === 16) {
            if (idx === 0) throw new Error('inflate: repeat with no previous length');
            prev = lengths[idx - 1];
            rep = 3 + bits(2);
          } else if (sym === 17) {
            rep = 3 + bits(3);
          } else {
            rep = 11 + bits(7);
          }
          if (idx + rep > nlenC + ndist) throw new Error('inflate: too many lengths');
          while (rep--) lengths[idx++] = prev;
        }
      }
      var ll = lengths.slice(0, nlenC), dl = lengths.slice(nlenC, nlenC + ndist);
      codes(build(ll, nlenC), build(dl, ndist));
    } else {
      throw new Error('inflate: bad block type');
    }
  } while (!last);
  return out;
}

/** ASCII85（含 <~ ~> 與 z 縮寫）。輸入／輸出都是 latin1 字串。 */
function nightlyAscii85Decode_(s) {
  s = String(s || '');
  var start = s.indexOf('<~');
  if (start >= 0) s = s.substring(start + 2);
  var end = s.indexOf('~>');
  if (end >= 0) s = s.substring(0, end);
  var out = [], group = [], i, c, v, k, n;
  for (i = 0; i < s.length; i++) {
    c = s.charCodeAt(i);
    if (c === 32 || c === 10 || c === 13 || c === 9 || c === 12 || c === 0) continue;
    if (c === 122 && group.length === 0) { out.push(0, 0, 0, 0); continue; }
    if (c < 33 || c > 117) throw new Error('ascii85: bad character');
    group.push(c - 33);
    if (group.length === 5) {
      v = 0;
      for (k = 0; k < 5; k++) v = v * 85 + group[k];
      out.push((v >>> 24) & 255, (v >>> 16) & 255, (v >>> 8) & 255, v & 255);
      group = [];
    }
  }
  if (group.length === 1) throw new Error('ascii85: dangling character');
  if (group.length > 1) {
    n = group.length;
    while (group.length < 5) group.push(84);
    v = 0;
    for (k = 0; k < 5; k++) v = v * 85 + group[k];
    var tail = [(v >>> 24) & 255, (v >>> 16) & 255, (v >>> 8) & 255, v & 255];
    for (k = 0; k < n - 1; k++) out.push(tail[k]);
  }
  return nightlyBytesToLatin1_(out);
}

function nightlyBytesToLatin1_(arr) {
  var parts = [], i, step = 8192;
  for (i = 0; i < arr.length; i += step) parts.push(String.fromCharCode.apply(null, arr.slice(i, i + step)));
  return parts.join('');
}

function nightlyLatin1ToBytes_(s) {
  var out = new Array(s.length), i;
  for (i = 0; i < s.length; i++) out[i] = s.charCodeAt(i) & 255;
  return out;
}

/** Flate（zlib 或 raw deflate）解碼：latin1 字串 → latin1 字串。 */
function nightlyInflateLatin1_(s) {
  return nightlyBytesToLatin1_(nightlyInflateBytes_(nightlyLatin1ToBytes_(String(s || ''))));
}

function extractPdfTextNative_(bytes) {
  function bytesToLatin1_(raw) {
    if (raw == null) return '';
    var n = raw.length;
    var out = [];
    var i, j, b, chunk, step = 16384;
    for (i = 0; i < n; i += step) {
      chunk = [];
      for (j = i; j < n && j < i + step; j++) {
        b = raw[j];
        if (b < 0) b += 256;
        chunk.push(b);
      }
      out.push(String.fromCharCode.apply(null, chunk));
    }
    return out.join('');
  }

  function skipWs_(s, i) {
    var n = s.length, c;
    while (i < n) {
      c = s.charAt(i);
      if (c === ' ' || c === '\n' || c === '\r' || c === '\t' || c === '\f' || c === '\x00') { i++; continue; }
      if (c === '%') {
        i++;
        while (i < n && s.charAt(i) !== '\n' && s.charAt(i) !== '\r') i++;
        continue;
      }
      break;
    }
    return i;
  }

  function isDelim_(c) {
    return c === '(' || c === ')' || c === '<' || c === '>' || c === '[' || c === ']' || c === '{' || c === '}' || c === '/' || c === '%';
  }

  function parseName_(s, i) {
    i++;
    var n = s.length, c, out = '';
    while (i < n) {
      c = s.charAt(i);
      if (c === ' ' || c === '\n' || c === '\r' || c === '\t' || c === '\f' || c === '\x00' || isDelim_(c)) break;
      if (c === '#' && i + 2 < n) {
        out += String.fromCharCode(parseInt(s.substring(i + 1, i + 3), 16));
        i += 3;
        continue;
      }
      out += c;
      i++;
    }
    return { v: out, i: i };
  }

  function parseLiteralString_(s, i) {
    i++;
    var n = s.length, depth = 1, out = '', c, j, oct, code;
    while (i < n) {
      c = s.charAt(i);
      if (c === '(') { depth++; out += c; i++; continue; }
      if (c === ')') {
        depth--;
        if (depth === 0) return { v: out, i: i + 1 };
        out += c;
        i++;
        continue;
      }
      if (c === '\\') {
        i++;
        if (i >= n) break;
        c = s.charAt(i);
        if (c === 'n') out += '\n';
        else if (c === 'r') out += '\r';
        else if (c === 't') out += '\t';
        else if (c === 'b') out += '\b';
        else if (c === 'f') out += '\f';
        else if (c === '(' || c === ')' || c === '\\') out += c;
        else if (c === '\n') { i++; continue; }
        else if (c === '\r') { i++; if (s.charAt(i) === '\n') i++; continue; }
        else if (c >= '0' && c <= '7') {
          oct = c;
          j = 1;
          while (j < 3 && i + j < n && s.charAt(i + j) >= '0' && s.charAt(i + j) <= '7') {
            oct += s.charAt(i + j);
            j++;
          }
          code = parseInt(oct, 8);
          if (code > 255) code = 255;
          out += String.fromCharCode(code);
          i += j;
          continue;
        } else {
          out += c;
        }
        i++;
        continue;
      }
      out += c;
      i++;
    }
    return { v: out, i: i };
  }

  function parseHexString_(s, i) {
    i++;
    var n = s.length, hex = '', c;
    while (i < n) {
      c = s.charAt(i);
      if (c === '>') return { v: hex, i: i + 1 };
      if ((c >= '0' && c <= '9') || (c >= 'a' && c <= 'f') || (c >= 'A' && c <= 'F')) hex += c;
      i++;
    }
    return { v: hex, i: i };
  }

  function parseNumberOrRef_(s, i) {
    var n = s.length, start = i, c;
    if (s.charAt(i) === '+' || s.charAt(i) === '-') i++;
    while (i < n && s.charAt(i) >= '0' && s.charAt(i) <= '9') i++;
    if (i < n && s.charAt(i) === '.') {
      i++;
      while (i < n && s.charAt(i) >= '0' && s.charAt(i) <= '9') i++;
    }
    var num = parseFloat(s.substring(start, i));
    var j = skipWs_(s, i);
    var k = j;
    while (k < n && s.charAt(k) >= '0' && s.charAt(k) <= '9') k++;
    if (k > j) {
      var j2 = skipWs_(s, k);
      if (s.charAt(j2) === 'R' && (j2 + 1 >= n || /[\s<>\[\]\/]/.test(s.charAt(j2 + 1)) || s.charAt(j2 + 1) === '')) {
        // only treat as ref if first number was an integer (no dot) and second is int
        if (s.indexOf('.', start) >= start && s.indexOf('.', start) < i) {
          return { typ: 'num', v: num, i: i };
        }
        if (start < i && s.charAt(start) !== '.' && s.substring(start, i).indexOf('.') === -1) {
          return { typ: 'ref', num: parseInt(s.substring(start, i), 10), gen: parseInt(s.substring(j, k), 10), i: j2 + 1 };
        }
      }
    }
    return { typ: 'num', v: num, i: i };
  }

  function parseValue_(s, i) {
    i = skipWs_(s, i);
    var c = s.charAt(i);
    if (c === '/') {
      var nm = parseName_(s, i);
      return { typ: 'name', v: nm.v, i: nm.i };
    }
    if (c === '(') {
      var lit = parseLiteralString_(s, i);
      return { typ: 'str', v: lit.v, i: lit.i };
    }
    if (c === '<' && s.charAt(i + 1) === '<') {
      return parseDict_(s, i);
    }
    if (c === '<') {
      var hx = parseHexString_(s, i);
      return { typ: 'hex', v: hx.v, i: hx.i };
    }
    if (c === '[') return parseArray_(s, i);
    if (c === 't' && s.substring(i, i + 4) === 'true') return { typ: 'bool', v: true, i: i + 4 };
    if (c === 'f' && s.substring(i, i + 5) === 'false') return { typ: 'bool', v: false, i: i + 5 };
    if (c === 'n' && s.substring(i, i + 4) === 'null') return { typ: 'null', v: null, i: i + 4 };
    if (c === '+' || c === '-' || c === '.' || (c >= '0' && c <= '9')) return parseNumberOrRef_(s, i);
    var j = i;
    while (j < s.length && s.charAt(j) !== ' ' && s.charAt(j) !== '\n' && s.charAt(j) !== '\r' && s.charAt(j) !== '\t' && !isDelim_(s.charAt(j))) j++;
    return { typ: 'word', v: s.substring(i, j), i: j };
  }

  function parseArray_(s, i) {
    i += 1;
    var arr = [];
    while (true) {
      i = skipWs_(s, i);
      if (s.charAt(i) === ']') return { typ: 'array', v: arr, i: i + 1 };
      if (i >= s.length) return { typ: 'array', v: arr, i: i };
      var val = parseValue_(s, i);
      arr.push(val);
      i = val.i;
    }
  }

  function parseDict_(s, i) {
    i += 2;
    var dict = {};
    while (true) {
      i = skipWs_(s, i);
      if (s.substring(i, i + 2) === '>>') return { typ: 'dict', v: dict, i: i + 2 };
      if (s.charAt(i) !== '/') return { typ: 'dict', v: dict, i: i };
      var key = parseName_(s, i);
      var val = parseValue_(s, key.i);
      dict[key.v] = val;
      i = val.i;
    }
  }

  function dictVal_(d, k) {
    return d && d[k] ? d[k] : null;
  }

  function dictName_(d, k) {
    var v = dictVal_(d, k);
    return (v && v.typ === 'name') ? v.v : '';
  }

  function dictNum_(d, k) {
    var v = dictVal_(d, k);
    return (v && v.typ === 'num') ? v.v : null;
  }

  function dictRef_(d, k) {
    var v = dictVal_(d, k);
    return (v && v.typ === 'ref') ? v.num : null;
  }

  function filterIsFlate_(filt) {
    if (!filt) return false;
    if (filt.typ === 'name') return filt.v === 'FlateDecode' || filt.v === 'Fl';
    if (filt.typ === 'array') {
      var i;
      for (i = 0; i < filt.v.length; i++) {
        if (filt.v[i].typ === 'name' && (filt.v[i].v === 'FlateDecode' || filt.v[i].v === 'Fl')) return true;
      }
    }
    return false;
  }

  /** v59：把 /Filter 裡的 ASCII85Decode、ASCIIHexDecode、FlateDecode 依序解開；遇到不支援的濾鏡（圖片、LZW…）或 Predictor 就保持原樣（flate 旗標不變 → 後面照舊丟錯、退回 OCR）。 */
  function decodeStreamFilters_(rec) {
    var filt = rec.v.Filter;
    if (!filt) return;
    var names = [], k;
    if (filt.typ === 'name') names = [filt.v];
    else if (filt.typ === 'array') {
      for (k = 0; k < filt.v.length; k++) { if (filt.v[k].typ === 'name') names.push(filt.v[k].v); else return; }
    } else return;
    if (!names.length) return;
    var sub = dictName_(rec.v, 'Subtype');
    if (sub === 'Image') return;
    var parms = rec.v.DecodeParms;
    if (parms) return; // Predictor 等參數：不處理
    if (rec.stream.length > 900000) return;
    var s = rec.stream, nm;
    try {
      for (k = 0; k < names.length; k++) {
        nm = names[k];
        if (nm === 'ASCII85Decode' || nm === 'A85') s = nightlyAscii85Decode_(s);
        else if (nm === 'ASCIIHexDecode' || nm === 'AHx') {
          var hx = s.replace(/[^0-9A-Fa-f]/g, '').replace(/>.*$/, '');
          if (hx.length % 2) hx += '0';
          var hb = [], q;
          for (q = 0; q < hx.length; q += 2) hb.push(parseInt(hx.substring(q, q + 2), 16));
          s = nightlyBytesToLatin1_(hb);
        } else if (nm === 'FlateDecode' || nm === 'Fl') s = nightlyInflateLatin1_(s);
        else return;
      }
    } catch (eDec) {
      return;
    }
    rec.stream = s;
    rec.flate = false;
  }

  function parseObjects_(src) {
    var map = {};
    var re = /(\d+)\s+(\d+)\s+obj\b/g;
    var m;
    while ((m = re.exec(src))) {
      var num = parseInt(m[1], 10);
      var after = m.index + m[0].length;
      var body = parseValue_(src, after);
      var rec = { num: num, gen: parseInt(m[2], 10), typ: body.typ, v: body.v, stream: null, flate: false };
      var i = skipWs_(src, body.i);
      if (src.substring(i, i + 6) === 'stream') {
        rec.flate = filterIsFlate_(rec.typ === 'dict' ? rec.v.Filter : null);
        var len = rec.typ === 'dict' ? dictNum_(rec.v, 'Length') : null;
        if (len == null && rec.typ === 'dict' && dictRef_(rec.v, 'Length') != null) {
          // Length as a ref is not resolved until later; try to find endstream
          len = null;
        }
        i += 6;
        if (src.charAt(i) === '\r') i++;
        if (src.charAt(i) === '\n') i++;
        if (len != null && isFinite(len) && len >= 0) {
          rec.stream = src.substring(i, i + len);
          i = i + len;
          i = skipWs_(src, i);
          if (src.substring(i, i + 9) !== 'endstream') {
            var found = src.indexOf('endstream', i - 8 > m.index ? i - 8 : i);
            if (found < 0) found = src.indexOf('endstream', i);
            if (found >= 0) {
              rec.stream = src.substring((src.charAt(i - rec.stream.length) ? i - rec.stream.length : i), found);
              // simpler: from after stream newline to endstream
              var streamStart = i - (len);
              rec.stream = src.substring(streamStart, found);
              // trim one trailing CR/LF that Length may have excluded or included
              i = found;
            }
          }
        } else {
          var es = src.indexOf('endstream', i);
          if (es < 0) break;
          rec.stream = src.substring(i, es);
          i = es;
        }
        if (src.substring(i, i + 9) === 'endstream') i += 9;
        i = skipWs_(src, i);
      }
      if (rec.stream != null && rec.typ === 'dict') decodeStreamFilters_(rec); // v59：ASCII85 / Flate
      if (src.substring(i, i + 6) === 'endobj') i += 6;
      rec.end = i;
      map[num] = rec;
      re.lastIndex = i;
    }
    return map;
  }

  function resolveRef_(objs, tok) {
    if (!tok) return null;
    if (tok.typ === 'ref') return objs[tok.num] || null;
    return null;
  }

  function deref_(objs, tok) {
    var seen = 0;
    while (tok && tok.typ === 'ref' && seen < 10) {
      var obj = objs[tok.num];
      if (!obj) return tok;
      if (obj.typ === 'ref') { tok = obj; seen++; continue; }
      return obj;
    }
    return tok;
  }

  function hexToUtf16_(hex) {
    if (!hex) return '';
    if (hex.length % 2 === 1) hex += '0';
    var out = '', i, unit, hi, lo;
    for (i = 0; i < hex.length; i += 4) {
      if (i + 4 <= hex.length) unit = parseInt(hex.substring(i, i + 4), 16);
      else unit = parseInt(hex.substring(i) + '00', 16);
      if (unit >= 0xD800 && unit <= 0xDBFF && i + 8 <= hex.length) {
        var unit2 = parseInt(hex.substring(i + 4, i + 8), 16);
        if (unit2 >= 0xDC00 && unit2 <= 0xDFFF) {
          out += String.fromCharCode(unit, unit2);
          i += 4;
          continue;
        }
      }
      out += String.fromCharCode(unit);
    }
    return out;
  }

  function parseCMap_(stream) {
    var map = {};
    var twoByte = true;
    var s = String(stream || '');
    var m, re, i, a, b, c, src, end, dst, start, last, k, arr, chs;
    re = /begincodespacerange\s*([\s\S]*?)endcodespacerange/g;
    while ((m = re.exec(s))) {
      var pair = m[1].match(/<([0-9a-fA-F]+)>\s*<([0-9a-fA-F]+)>/);
      if (pair && pair[1].length <= 2) twoByte = false;
    }
    re = /beginbfchar\s*([\s\S]*?)endbfchar/g;
    while ((m = re.exec(s))) {
      var body = m[1];
      var cm = /<([0-9a-fA-F]+)>\s*<([0-9a-fA-F]+)>/g;
      var pm;
      while ((pm = cm.exec(body))) {
        map[parseInt(pm[1], 16)] = hexToUtf16_(pm[2]);
      }
    }
    re = /beginbfrange\s*([\s\S]*?)endbfrange/g;
    while ((m = re.exec(s))) {
      var rbody = m[1];
      var rm = /<([0-9a-fA-F]+)>\s*<([0-9a-fA-F]+)>\s*(?:<([0-9a-fA-F]+)>|\[([^\]]+)\])/g;
      var q;
      while ((q = rm.exec(rbody))) {
        start = parseInt(q[1], 16);
        last = parseInt(q[2], 16);
        if (q[3]) {
          var baseHex = q[3];
          var baseCode = parseInt(baseHex, 16);
          var prefix = baseHex.length > 4 ? baseHex.substring(0, baseHex.length - 4) : '';
          for (k = 0; k <= last - start; k++) {
            if (prefix) map[start + k] = hexToUtf16_(prefix + ('0000' + (baseCode + k).toString(16)).slice(-4));
            else map[start + k] = hexToUtf16_(('0000' + (baseCode + k).toString(16)).slice(-4));
          }
        } else if (q[4]) {
          chs = [];
          var hm = /<([0-9a-fA-F]+)>/g;
          var h;
          while ((h = hm.exec(q[4]))) chs.push(hexToUtf16_(h[1]));
          for (k = 0; k < chs.length && start + k <= last; k++) map[start + k] = chs[k];
        }
      }
    }
    return { map: map, twoByte: twoByte };
  }

  function loadFont_(objs, refNum, cache) {
    if (cache[refNum]) return cache[refNum];
    var obj = objs[refNum];
    var font = { cmap: null, twoByte: false, encoding: '', name: '', sizeHint: 0 };
    cache[refNum] = font;
    if (!obj || obj.typ !== 'dict') return font;
    var d = obj.v;
    font.name = dictName_(d, 'BaseFont') || dictName_(d, 'Name');
    font.encoding = dictName_(d, 'Encoding');
    var tu = dictVal_(d, 'ToUnicode');
    var tuObj = null;
    if (tu && tu.typ === 'ref') tuObj = objs[tu.num];
    else if (tu && tu.typ === 'dict' && tu.stream) tuObj = tu;
    if (tu && tu.typ === 'ref') {
      tuObj = objs[tu.num];
    }
    if (tuObj && tuObj.flate) {
      throw new Error('PDF ToUnicode stream is Flate-compressed; native extractor cannot inflate');
    }
    if (tuObj && tuObj.stream != null) {
      var cm = parseCMap_(tuObj.stream);
      font.cmap = cm.map;
      font.twoByte = cm.twoByte;
    } else if (font.encoding === 'Identity-H' || font.encoding === 'Identity-V' || /UCS2/i.test(String(font.encoding || ''))) {
      font.twoByte = true; // v59：UniGB-UCS2-H 等 UCS2 編碼：每 2 位元組就是一個 Unicode 字元（ReportLab 的 STSong-Light）
    }
    return font;
  }

  function decodePdfString_(tok, font) {
    var bytes = '';
    var i, hex, b0, b1, cid, ch, out = '';
    if (tok.typ === 'hex') {
      hex = tok.v;
      if (hex.length % 2 === 1) hex += '0';
      for (i = 0; i < hex.length; i += 2) bytes += String.fromCharCode(parseInt(hex.substring(i, i + 2), 16));
    } else if (tok.typ === 'str') {
      bytes = tok.v;
    } else {
      return '';
    }
    var twoByte = !!(font && font.twoByte);
    if (twoByte) {
      for (i = 0; i + 1 < bytes.length; i += 2) {
        cid = (bytes.charCodeAt(i) << 8) | bytes.charCodeAt(i + 1);
        if (font.cmap && Object.prototype.hasOwnProperty.call(font.cmap, cid)) out += font.cmap[cid];
        else if (cid) out += String.fromCharCode(cid);
      }
      return out;
    }
    for (i = 0; i < bytes.length; i++) {
      cid = bytes.charCodeAt(i);
      if (font && font.cmap && Object.prototype.hasOwnProperty.call(font.cmap, cid)) out += font.cmap[cid];
      else out += String.fromCharCode(cid);
    }
    return out;
  }

  function tokenizeContent_(s) {
    var toks = [];
    var i = 0, n = s.length;
    while (i < n) {
      i = skipWs_(s, i);
      if (i >= n) break;
      if (s.substring(i, i + 2) === '>>' || s.charAt(i) === ']') { i++; continue; }
      var tok = parseValue_(s, i);
      if (tok.i === i) { i++; continue; }
      toks.push(tok);
      i = tok.i;
    }
    return toks;
  }

  function matId_() { return [1, 0, 0, 1, 0, 0]; }

  function matMulTd_(tlm, tx, ty) {
    return [
      tlm[0], tlm[1], tlm[2], tlm[3],
      tlm[0] * tx + tlm[2] * ty + tlm[4],
      tlm[1] * tx + tlm[3] * ty + tlm[5]
    ];
  }

  function extractRuns_(stream, fontsByName, objs, fontCache) {
    if (stream == null) return [];
    var toks = tokenizeContent_(stream);
    var runs = [];
    var i, op, k, a, b, c, d, e, f;
    var inText = false;
    var fontName = '';
    var fontSize = 0;
    var leading = 0;
    var tm = matId_();
    var tlm = matId_();
    var font = null;
    var ctm = matId_();      // v59：圖形狀態的 cm（ReportLab 的表格／段落靠 q … cm … Q 定位，沒有它所有文字會疊在同一點）
    var ctmStack = [];

    function ctmMul_(m, n) {
      return [
        m[0] * n[0] + m[1] * n[2], m[0] * n[1] + m[1] * n[3],
        m[2] * n[0] + m[3] * n[2], m[2] * n[1] + m[3] * n[3],
        m[4] * n[0] + m[5] * n[2] + n[4], m[4] * n[1] + m[5] * n[3] + n[5]
      ];
    }

    function currentFont_() {
      if (font) return font;
      var rec = fontsByName[fontName];
      if (!rec) return { cmap: null, twoByte: false };
      if (rec.typ === 'ref') font = loadFont_(objs, rec.num, fontCache);
      else if (rec.typ === 'dict') font = loadFont_(objs, rec.num || -1, fontCache);
      return font || { cmap: null, twoByte: false };
    }

    function show_(tok) {
      var fr = currentFont_();
      var text = decodePdfString_(tok, fr);
      if (text == null) text = '';
      var devX = tm[4] * ctm[0] + tm[5] * ctm[2] + ctm[4];
      var devY = tm[4] * ctm[1] + tm[5] * ctm[3] + ctm[5];
      var devScale = Math.sqrt(ctm[2] * ctm[2] + ctm[3] * ctm[3]) || 1;
      runs.push({ x: devX, y: devY, text: text, fontSize: (fontSize || 10) * devScale });
      var w = text.length * (fontSize || 10) * 0.5;
      tm = [tm[0], tm[1], tm[2], tm[3], tm[4] + w * tm[0], tm[5] + w * tm[1]];
    }

    function setFontFromStack_(stack) {
      if (stack.length < 2) return;
      var sz = stack[stack.length - 1];
      var nm = stack[stack.length - 2];
      if (nm.typ === 'name') fontName = nm.v;
      if (sz.typ === 'num') fontSize = sz.v;
      font = null;
    }

    for (i = 0; i < toks.length; i++) {
      if (toks[i].typ !== 'word') continue;
      op = toks[i].v;
      function args(n) {
        var out = [];
        var j = i - n;
        if (j < 0) j = 0;
        while (j < i) { out.push(toks[j]); j++; }
        return out;
      }
      if (op === 'q') { ctmStack.push(ctm.slice()); continue; }
      if (op === 'Q') { if (ctmStack.length) ctm = ctmStack.pop(); continue; }
      if (op === 'cm') {
        a = args(6);
        if (a.length === 6 && a[0].typ === 'num' && a[1].typ === 'num' && a[2].typ === 'num' && a[3].typ === 'num' && a[4].typ === 'num' && a[5].typ === 'num') {
          ctm = ctmMul_([a[0].v, a[1].v, a[2].v, a[3].v, a[4].v, a[5].v], ctm);
        }
        continue;
      }
      if (op === 'BT') {
        inText = true;
        tm = matId_();
        tlm = matId_();
        continue;
      }
      if (op === 'ET') { inText = false; continue; }
      if (op === 'Tf') {
        setFontFromStack_(args(2));
        continue;
      }
      if (op === 'TL') {
        a = args(1);
        if (a[0] && a[0].typ === 'num') leading = a[0].v;
        continue;
      }
      if (op === 'Tm') {
        a = args(6);
        if (a.length === 6 && a[0].typ === 'num') {
          tm = [a[0].v, a[1].v, a[2].v, a[3].v, a[4].v, a[5].v];
          tlm = tm.slice();
        }
        continue;
      }
      if (op === 'Td' || op === 'TD') {
        a = args(2);
        if (a.length === 2 && a[0].typ === 'num' && a[1].typ === 'num') {
          if (op === 'TD') leading = -a[1].v;
          tm = matMulTd_(tlm, a[0].v, a[1].v);
          tlm = tm.slice();
        }
        continue;
      }
      if (op === 'T*') {
        tm = matMulTd_(tlm, 0, -leading);
        tlm = tm.slice();
        continue;
      }
      if (op === 'Tj') {
        a = args(1);
        if (a[0] && (a[0].typ === 'str' || a[0].typ === 'hex')) show_(a[0]);
        continue;
      }
      if (op === "'") {
        tm = matMulTd_(tlm, 0, -leading);
        tlm = tm.slice();
        a = args(1);
        if (a[0] && (a[0].typ === 'str' || a[0].typ === 'hex')) show_(a[0]);
        continue;
      }
      if (op === '"') {
        a = args(3);
        tm = matMulTd_(tlm, 0, -leading);
        tlm = tm.slice();
        if (a[2] && (a[2].typ === 'str' || a[2].typ === 'hex')) show_(a[2]);
        continue;
      }
      if (op === 'TJ') {
        a = args(1);
        if (a[0] && a[0].typ === 'array') {
          for (k = 0; k < a[0].v.length; k++) {
            var el = a[0].v[k];
            if (el.typ === 'str' || el.typ === 'hex') show_(el);
            else if (el.typ === 'num') {
              var adj = (-el.v / 1000) * (fontSize || 10);
              tm = [tm[0], tm[1], tm[2], tm[3], tm[4] + adj * tm[0], tm[5] + adj * tm[1]];
            }
          }
        }
        continue;
      }
    }
    return runs;
  }

  function joinLine_(runs, gapMin) {
    runs = runs.slice().sort(function(a, b) { return a.x - b.x; });
    var parts = [];
    var i, gap, width, prevEnd = null, r;
    for (i = 0; i < runs.length; i++) {
      r = runs[i];
      if (!r.text) continue;
      if (prevEnd == null) parts.push(r.text);
      else {
        gap = r.x - prevEnd;
        if (gap >= gapMin) parts.push('\t' + r.text);
        else if (gap > 1.5) parts.push(' ' + r.text);
        else parts.push(r.text);
      }
      width = r.text.length * (r.fontSize || 10) * 0.5;
      prevEnd = r.x + width;
    }
    return parts.join('');
  }

  function groupLines_(runs) {
    var yTol = 3;
    var gapMin = 18;
    var items = runs.filter(function(r) { return r && r.text; }).slice().sort(function(a, b) {
      if (Math.abs(a.y - b.y) > yTol) return b.y - a.y;
      return a.x - b.x;
    });
    var lines = [];
    var cur = [];
    var i;
    for (i = 0; i < items.length; i++) {
      if (!cur.length) { cur = [items[i]]; continue; }
      var y0 = 0, k;
      for (k = 0; k < cur.length; k++) y0 += cur[k].y;
      y0 = y0 / cur.length;
      if (Math.abs(items[i].y - y0) <= yTol) cur.push(items[i]);
      else {
        lines.push(joinLine_(cur, gapMin));
        cur = [items[i]];
      }
    }
    if (cur.length) lines.push(joinLine_(cur, gapMin));
    return lines;
  }

  function collectPages_(objs, src) {
    var rootNum = null;
    var tr = src.lastIndexOf('\ntrailer');
    if (tr < 0) tr = src.lastIndexOf('trailer');
    if (tr >= 0) {
      var d = parseValue_(src, tr + (src.charAt(tr) === '\n' ? 8 : 7));
      if (d.typ === 'dict' && d.v.Root && d.v.Root.typ === 'ref') rootNum = d.v.Root.num;
    }
    var pages = [];
    function walk(obj, inherited) {
      if (!obj || obj.typ !== 'dict') return;
      var typ = dictName_(obj.v, 'Type');
      var res = dictVal_(obj.v, 'Resources');
      var nextInh = inherited;
      if (res) nextInh = res;
      if (typ === 'Pages' || (!typ && dictVal_(obj.v, 'Kids'))) {
        var kids = dictVal_(obj.v, 'Kids');
        if (kids && kids.typ === 'array') {
          var i;
          for (i = 0; i < kids.v.length; i++) {
            if (kids.v[i].typ === 'ref') walk(objs[kids.v[i].num], nextInh);
          }
        }
        return;
      }
      if (typ === 'Page') {
        pages.push({ obj: obj, resources: dictVal_(obj.v, 'Resources') || nextInh, contents: dictVal_(obj.v, 'Contents') });
      }
    }
    if (rootNum && objs[rootNum]) {
      var cat = objs[rootNum];
      var pagesRef = cat.typ === 'dict' ? dictRef_(cat.v, 'Pages') : null;
      if (pagesRef && objs[pagesRef]) walk(objs[pagesRef], null);
    }
    if (!pages.length) {
      var nums = Object.keys(objs).map(function(k) { return parseInt(k, 10); }).sort(function(a, b) { return a - b; });
      var i;
      for (i = 0; i < nums.length; i++) {
        var o = objs[nums[i]];
        if (o && o.typ === 'dict' && dictName_(o.v, 'Type') === 'Page') {
          pages.push({ obj: o, resources: dictVal_(o.v, 'Resources'), contents: dictVal_(o.v, 'Contents') });
        }
      }
    }
    return pages;
  }

  function contentStreams_(objs, tok, out, needed) {
    if (!tok) return;
    if (tok.typ === 'array') {
      var i;
      for (i = 0; i < tok.v.length; i++) contentStreams_(objs, tok.v[i], out, needed);
      return;
    }
    if (tok.typ === 'ref') {
      var obj = objs[tok.num];
      if (!obj) return;
      if (obj.flate) throw new Error('PDF content stream is Flate-compressed; native extractor cannot inflate');
      if (obj.stream != null) out.push(obj.stream);
      else if (obj.typ === 'array') contentStreams_(objs, obj, out, needed);
      else if (obj.typ === 'dict' && obj.stream != null) out.push(obj.stream);
      return;
    }
    if (tok.typ === 'dict' && tok.stream != null) {
      if (tok.flate) throw new Error('PDF content stream is Flate-compressed; native extractor cannot inflate');
      out.push(tok.stream);
    }
  }

  function fontMapFromResources_(objs, resTok, fontCache) {
    var map = {};
    var res = resTok;
    if (res && res.typ === 'ref') res = objs[res.num];
    if (!res) return map;
    var dict = res.typ === 'dict' ? res.v : null;
    if (!dict) return map;
    var fonts = dict.Font;
    if (fonts && fonts.typ === 'ref') {
      var fo = objs[fonts.num];
      fonts = fo && fo.typ === 'dict' ? { typ: 'dict', v: fo.v } : fonts;
    }
    if (!fonts || fonts.typ !== 'dict') return map;
    var k;
    for (k in fonts.v) {
      if (!Object.prototype.hasOwnProperty.call(fonts.v, k)) continue;
      map[k] = fonts.v[k];
    }
    return map;
  }

  try {
    var src = bytesToLatin1_(bytes);
    if (!src || src.indexOf('%PDF') < 0) {
      return { ok: false, text: '', error: 'Not a PDF' };
    }
    var objs = parseObjects_(src);
    var pages = collectPages_(objs, src);
    if (!pages.length) return { ok: false, text: '', error: 'PDF has no pages' };
    var fontCache = {};
    var allLines = [];
    var p, c, streams, fonts, runs, lines;
    for (p = 0; p < pages.length; p++) {
      streams = [];
      contentStreams_(objs, pages[p].contents, streams);
      fonts = fontMapFromResources_(objs, pages[p].resources, fontCache);
      runs = [];
      for (c = 0; c < streams.length; c++) {
        var part = extractRuns_(streams[c], fonts, objs, fontCache);
        runs = runs.concat(part);
      }
      lines = groupLines_(runs);
      if (allLines.length && lines.length) allLines.push('');
      allLines = allLines.concat(lines);
    }
    var text = allLines.join('\n');
    if (!String(text).trim()) return { ok: false, text: '', error: 'Native PDF text extraction produced no text' };
    return { ok: true, text: text, error: '' };
  } catch (err) {
    return { ok: false, text: '', error: String(err && err.message ? err.message : err) };
  }
}


function extractPdfNativeFromDriveFile_(srcFile) {
  var fields = emptyPosOcrFields_();
  try {
    var blob = srcFile.getBlob();
    var bytes = (blob && blob.getBytes) ? blob.getBytes() : null;
    if (!bytes || !bytes.length) {
      return { ok: false, fields: fields, text: '', error: 'PDF bytes were empty' };
    }
    var extracted = extractPdfTextNative_(bytes);
    // Bytes stay in memory for this execution only. Do not write them (or the
    // extracted text) to CacheService, PropertiesService, or a Drive file.
    if (!extracted || !extracted.ok) {
      return { ok: false, fields: fields, text: '', error: (extracted && extracted.error) || 'native extract failed' };
    }
    nightlyLogOcrText_(extracted.text);
    fields = parseMenuSifuPosReport_(extracted.text);
    return { ok: true, fields: fields, text: extracted.text, error: '' };
  } catch (err) {
    posOcrLogError_('extractPdfNativeFromDriveFile_', err);
    return { ok: false, fields: fields, text: '', error: errMsg_(err) || String(err) };
  }
}


function nightlyPad2_(n) {
  n = parseInt(n, 10);
  if (!isFinite(n) || n < 0) return '00';
  return n < 10 ? '0' + n : String(n);
}

function nightlyYmdFromParts_(y, m, d) {
  y = parseInt(y, 10);
  m = parseInt(m, 10);
  d = parseInt(d, 10);
  if (!isFinite(y) || !isFinite(m) || !isFinite(d) || y < 1990 || y > 2100 || m < 1 || m > 12 || d < 1 || d > 31) return '';
  var dt = new Date(y, m - 1, d);
  if (dt.getFullYear() !== y || dt.getMonth() !== (m - 1) || dt.getDate() !== d) return '';
  return String(y) + '-' + nightlyPad2_(m) + '-' + nightlyPad2_(d);
}

function nightlyParseYmdToken_(s) {
  s = String(s || '').trim();
  var m = s.match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})$/);
  if (m) return nightlyYmdFromParts_(m[1], m[2], m[3]);
  m = s.match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})$/);
  if (m) return nightlyYmdFromParts_(m[3], m[1], m[2]);
  return '';
}

function nightlyMerchantLinesFromText_(text) {
  var lines = nightlyNormalizeOcrLines_(text);
  var out = [];
  var i, line, m, rest, next;
  for (i = 0; i < lines.length; i++) {
    line = lines[i];
    m = String(line || '').match(/^Merchants?\b[:\s]*(.*)$/i);
    if (!m) continue;
    rest = String(m[1] || '').trim();
    if (!rest && i + 1 < lines.length) {
      next = String(lines[i + 1] || '').trim();
      if (next && !/^(Time|Printed|Total\s*Reports?|Title|Merchants?|Order\s*Types)\b/i.test(next)) rest = next;
    }
    if (rest) out.push(rest);
  }
  return out;
}

function nightlyDetectStoreFromMerchants_(text) {
  var lines = nightlyMerchantLinesFromText_(text);
  var blob = lines.join(' ');
  var fail = { storeId: '', storeName: '', note: '無法從報表判斷門市，請手動選' };
  if (!blob) return fail;
  // ZIP first, then city. Never map 1509 or any other street address.
  var zipMap = { '75075': 'plano', '75067': 'lewisville', '76137': 'fortworth' };
  var zipRe = /\b(75075|75067|76137)\b/g;
  var zipIds = [];
  var seen = {};
  var zm, id;
  while ((zm = zipRe.exec(blob))) {
    id = zipMap[zm[1]];
    if (id && !seen[id]) {
      seen[id] = true;
      zipIds.push(id);
    }
  }
  var storeId = '';
  if (zipIds.length === 1) {
    storeId = zipIds[0];
  } else if (zipIds.length > 1) {
    return fail;
  } else {
    var cities = [
      { re: /\bFort\s*Worth\b/i, id: 'fortworth' },
      { re: /\bLewisville\b/i, id: 'lewisville' },
      { re: /\bPlano\b/i, id: 'plano' }
    ];
    var cityIds = [];
    var c;
    for (c = 0; c < cities.length; c++) {
      if (cities[c].re.test(blob)) cityIds.push(cities[c].id);
    }
    if (cityIds.length === 1) storeId = cityIds[0];
    else return fail;
  }
  var store = findStore_(storeId);
  if (!store) return fail;
  return { storeId: store.id, storeName: store.shortName || store.name, note: '' };
}

function nightlyTimeBlobsFromText_(text) {
  var lines = nightlyNormalizeOcrLines_(text);
  var out = [];
  var i, line, m, rest;
  for (i = 0; i < lines.length; i++) {
    line = lines[i];
    m = String(line || '').match(/^Time\b[:\s]*(.*)$/i);
    if (!m) continue;
    rest = String(m[1] || '').trim();
    if (!rest && i + 1 < lines.length) rest = String(lines[i + 1] || '').trim();
    if (rest) out.push(rest);
  }
  return out;
}

function nightlyParseReportDateRange_(text) {
  var blobs = nightlyTimeBlobsFromText_(text);
  var fail = { start: '', end: '', reportDate: '', note: '報表日期範圍不是單日，請手動選' };
  if (!blobs.length) return fail;
  var tokenRe = /(\d{4}[-/.]\d{1,2}[-/.]\d{1,2}|\d{1,2}[-/.]\d{1,2}[-/.]\d{4})(?:\s*\(\s*[A-Za-z]{2,9}\s*\))?/g;
  var rangeRe = /(\d{4}[-/.]\d{1,2}[-/.]\d{1,2}|\d{1,2}[-/.]\d{1,2}[-/.]\d{4})(?:\s*\(\s*[A-Za-z]{2,9}\s*\))?\s*(?:~|–|—|-|to)\s*(\d{4}[-/.]\d{1,2}[-/.]\d{1,2}|\d{1,2}[-/.]\d{1,2}[-/.]\d{4})(?:\s*\(\s*[A-Za-z]{2,9}\s*\))?/i;
  var i, blob, rm, tokens, start, end, one;
  for (i = 0; i < blobs.length; i++) {
    blob = blobs[i];
    rm = blob.match(rangeRe);
    if (rm) {
      start = nightlyParseYmdToken_(rm[1]);
      end = nightlyParseYmdToken_(rm[2]);
      if (start && end && start === end) return { start: start, end: end, reportDate: start, note: '' };
      return fail;
    }
    tokens = blob.match(tokenRe);
    if (tokens && tokens.length === 1) {
      one = String(tokens[0]).replace(/\s*\([^)]*\)\s*$/, '');
      start = nightlyParseYmdToken_(one);
      if (start) return { start: start, end: start, reportDate: start, note: '' };
    }
  }
  return fail;
}

function nightlyWithReportMeta_(rec, text) {
  rec = rec || {};
  var merch = nightlyDetectStoreFromMerchants_(text || rec.text || '');
  var dates = nightlyParseReportDateRange_(text || rec.text || '');
  rec.storeDetected = merch.storeId || '';
  rec.storeDetectedName = merch.storeName || '';
  rec.storeDetectNote = merch.note || '';
  rec.reportDate = dates.reportDate || '';
  rec.reportDateNote = dates.note || '';
  return rec;
}

function nightlyNativeParseLooksUsable_(fields, text) {
  var lines = nightlyNormalizeOcrLines_(text || '');
  if (nightlyIsMenuSifuTotalReport_(lines)) return true;
  if (fields && (fields.netSales != null || fields.taxAmount != null)) return true;
  if (fields && fields.byLabel && (fields.byLabel['Gross Sales'] != null || fields.byLabel['Net Sales'] != null || fields.byLabel['Total Tax'] != null)) return true;
  return false;
}

/**
 * v33c: blob for a Drive image. JPEG/PNG under 1 MB go as-is; anything larger, or HEIC/WEBP/GIF/BMP/TIFF
 * (OCR.space does not read HEIC/WEBP), is fetched as a Drive-rendered JPEG thumbnail at a long side
 * of 4000 → 3000 → 2200 → 1600 px until it is under 1 MB. No Drive file is created.
 * opts.thumbFn(fileId, longSide) is a test hook. Returns {blob, via, bytes} or {blob:null, tooBig:true}.
 */
var NIGHTLY_DRIVE_IMAGE_THUMB_SIZES = [4000, 3000, 2200, 1600];

function nightlyDriveImageBlobForOcr_(src, fileId, mime, opts) {
  opts = opts || {};
  var m = String(mime || '').toLowerCase();
  var size = 0;
  try { size = Number(src.getSize()) || 0; } catch (eSize) { size = 0; }
  if ((m === 'image/jpeg' || m === 'image/jpg' || m === 'image/png') && size > 0 && size <= OCRSPACE_MAX_BYTES) {
    return { blob: posOcrImageBlob_(src), via: 'original', bytes: size };
  }
  var thumbFn = opts.thumbFn || nightlyDriveThumbnailBlob_;
  for (var i = 0; i < NIGHTLY_DRIVE_IMAGE_THUMB_SIZES.length; i++) {
    var side = NIGHTLY_DRIVE_IMAGE_THUMB_SIZES[i];
    try {
      var b = thumbFn(fileId, side);
      var n = b ? b.getBytes().length : 0;
      if (b && n > 1000 && n <= OCRSPACE_MAX_BYTES) return { blob: b, via: 'thumbnail-s' + side, bytes: n };
    } catch (eThumb) {
      posOcrLogError_('nightlyDriveImageBlobForOcr_ thumbnail s' + side, eThumb);
    }
  }
  return { blob: null, tooBig: true, via: 'none', bytes: size };
}

/** Drive's own rendered JPEG of an image file (Drive API v2 thumbnailLink, resized with =s<longSide>). */
function nightlyDriveThumbnailBlob_(fileId, longSide) {
  var meta = Drive.Files.get(fileId);
  var link = meta && meta.thumbnailLink ? String(meta.thumbnailLink) : '';
  if (!link) return null;
  link = link.replace(/=s\d+(-c)?$/, '') + '=s' + Number(longSide);
  var resp = UrlFetchApp.fetch(link, { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
  if (resp.getResponseCode() !== 200) return null;
  var b = resp.getBlob();
  var ct = String(b.getContentType() || '').toLowerCase();
  if (ct !== 'image/png') { try { b.setContentType('image/jpeg'); } catch (eCt) {} }
  return b;
}

/** v33c: Drive image chosen in the PDF picker → same OCR.space photo recognition. */
function extractDriveImageFromFile_(src, fileId, mime, opts) {
  opts = opts || {};
  var prep = nightlyDriveImageBlobForOcr_(src, fileId, mime, opts);
  Logger.log('Drive image for OCR: mime=' + mime + ' via=' + prep.via + ' bytes=' + prep.bytes);
  if (!prep.blob) {
    var want = ocrSpaceEngineChoice_(opts);
    return { ok: false, fields: emptyPosOcrFields_(), status: ocrSpaceSizeMsg_('drive-image'), text: '', method: 'ocrspace-e' + want,
      engine: want, requestedEngine: want, retry: want === OCRSPACE_ENGINE_RETRY, fallback: null, poor: false, poorReasons: [],
      nextEngine: OCRSPACE_ENGINE_PRIMARY, tooBig: true, errorKind: 'size' };
  }
  var rec = ocrSpaceRecognize_(prep.blob, { engine: opts.engine, where: 'drive-image' });
  if (rec.ok) nightlyLogOcrText_(rec.text);
  return rec;
}

function extractDrivePdfFromFile_(fileId, opts) {
  opts = opts || {};
  var fields = emptyPosOcrFields_();
  function finish_(rec) {
    return nightlyWithReportMeta_(rec, (rec && rec.text) || '');
  }
  if (!fileId) {
    return finish_({ ok: false, fields: fields, status: '請先選擇 PDF', text: '', method: '' });
  }
  var src;
  try {
    src = DriveApp.getFileById(fileId);
  } catch (openErr) {
    posOcrLogError_('extractDrivePdfFromFile_ open', openErr);
    return finish_({ ok: false, fields: fields, status: posOcrCashierFailStatus_(openErr), text: '', method: '' });
  }
  var mime = String(src.getMimeType() || '').trim().toLowerCase();
  if (nightlyIsDriveImageMime_(mime)) {
    try {
      return finish_(extractDriveImageFromFile_(src, fileId, mime, opts));
    } catch (imgErr) {
      posOcrLogError_('extractDrivePdfFromFile_ image', imgErr);
      return finish_({ ok: false, fields: fields, status: posOcrStatusOf_(fields, false, imgErr), text: '', method: 'ocrspace-e' + ocrSpaceEngineChoice_(opts),
        engine: ocrSpaceEngineChoice_(opts), requestedEngine: ocrSpaceEngineChoice_(opts), poor: true, poorReasons: ['failed'], nextEngine: OCRSPACE_ENGINE_RETRY });
    }
  }
  if (mime !== 'application/pdf') {
    return finish_({ ok: false, fields: fields, status: '此檔案不是 PDF 或照片，請重新選擇', text: '', method: '' });
  }

  // Native first: parse the original PDF bytes in memory. This path must not
  // create a Drive file or temp Doc, and must not write PDF bytes or text
  // into CacheService or PropertiesService.
  var nativeRec = null;
  try {
    nativeRec = extractPdfNativeFromDriveFile_(src);
  } catch (nativeErr) {
    posOcrLogError_('extractDrivePdfFromFile_ native', nativeErr);
    nativeRec = { ok: false, fields: fields, text: '', error: errMsg_(nativeErr) || String(nativeErr) };
  }
  if (nativeRec && nativeRec.ok && nightlyNativeParseLooksUsable_(nativeRec.fields, nativeRec.text)) {
    return finish_({
      ok: true,
      fields: nativeRec.fields,
      status: posOcrStatusOf_(nativeRec.fields, true, ''),
      text: nativeRec.text || '',
      method: 'pdf-native'
    });
  }
  posOcrLogError_(
    'extractDrivePdfFromFile_ native',
    (nativeRec && nativeRec.error) || 'no Total Report labels'
  );

  // OCR fallback only if native extraction failed or yielded no Total Report labels.
  // v33c: the fallback is OCR.space engine 2 on the PDF bytes (filetype=PDF, free tier ≤ 1 MB and
  // 3 pages); engine 3 when the cashier re-picks after an incomplete result. The old Google Drive
  // OCR temp-Doc conversion (posOcrConvertPdfWithRetry_ + posOcrDocText_) is no longer called here
  // and creates no Drive file.
  try {
    var pdfBlob = src.getBlob();
    if (pdfBlob && pdfBlob.setContentType) {
      try { pdfBlob.setContentType('application/pdf'); } catch (eMime) {}
    }
    var rec = ocrSpaceRecognize_(pdfBlob, { engine: opts.engine, where: 'drive-pdf' });
    if (rec.ok) nightlyLogOcrText_(rec.text);
    return finish_(rec);
  } catch (err) {
    posOcrLogError_('extractDrivePdfFromFile_ OCR.space error', err);
    var want = ocrSpaceEngineChoice_(opts);
    return finish_({ ok: false, fields: fields, status: posOcrStatusOf_(fields, false, err), text: '', method: 'ocrspace-e' + want,
      engine: want, requestedEngine: want, poor: true, poorReasons: ['failed'], nextEngine: OCRSPACE_ENGINE_RETRY });
  }
}

/**
 * Extract text from a Drive PDF and parse it with the same MenuSifu Total
 * Report parser as POS photo OCR. Tries a native in-memory PDF text extract
 * first (no Drive file, no temp Doc, no cache of bytes/text). Falls back to
 * OCR only if native extraction fails or yields no Total Report labels — v33c: OCR.space
 * engine 2 (engine 3 when fileId is {fileId, engine: 3}); no temp Doc. v33c also accepts Drive
 * image files (same OCR.space photo path).
 * Success: {ok, fields, status, text, fileId, method, engine, fallback, poor, poorReasons, nextEngine}
 * method is 'pdf-native', 'ocrspace-e2' or 'ocrspace-e3'.
 */
function extractDrivePdf(token, fileId) {
  try {
    var session = loadSession_(token);
    if (!session) return fail_('NO_SESSION');
    var denied = denyUnlessHomeItem_(session, 'closing');
    if (denied) return denied;
    var raw = fileId;
    var reqOpts = {};
    if (raw && typeof raw === 'object') {
      reqOpts = { engine: raw.engine, retry: raw.retry };
      raw = raw.fileId || raw.id || raw.file || '';
    }
    var id = nightlyDriveFileId_(raw);
    if (!id) return fail_('BAD_REQUEST', '請先選擇 PDF');
    var rec = extractDrivePdfFromFile_(id, reqOpts);
    if (rec && rec.ok) writePosOcrCache_(id, rec);
    var info = posOcrEngineInfo_(rec);
    return {
      ok: rec.ok,
      fields: rec.fields,
      status: rec.status,
      text: rec.text || '',
      fileId: id,
      method: rec.method || '',
      engine: info.engine,
      requestedEngine: info.requestedEngine,
      fallback: info.fallback,
      poor: info.poor,
      poorReasons: info.poorReasons,
      nextEngine: info.nextEngine,
      storeDetected: rec.storeDetected || '',
      storeDetectedName: rec.storeDetectedName || '',
      storeDetectNote: rec.storeDetectNote || '',
      reportDate: rec.reportDate || '',
      reportDateNote: rec.reportDateNote || ''
    };
  } catch (err) {
    posOcrLogError_('extractDrivePdf error', err);
    return {
      ok: false,
      fields: emptyPosOcrFields_(),
      status: posOcrCashierFailStatus_(err),
      text: '',
      fileId: '',
      method: '',
      storeDetected: '',
      storeDetectedName: '',
      storeDetectNote: '',
      reportDate: '',
      reportDateNote: ''
    };
  }
}


/* ===== v61：測試模式（鏡射員工打卡 checkin-master-c24）=====
 * 解鎖：頁尾版本字 3 秒內連點 5 下 → 密碼送到 unlockTestMode。
 * 密碼比對：指令碼屬性 DC_TEST_PASSCODE，兩邊各自 SHA-256 後再以固定時間逐位元比對（不把密碼寫進程式）。
 * 沒設 DC_TEST_PASSCODE → 測試模式未開放。同一帳號（或 none）每小時錯 5 次就擋。
 * 成功回傳簽章權杖：base64url(JSON{v,exp}) + '.' + base64url(HMAC-SHA256)，金鑰 DC_TEST_SECRET
 * （沒有就自動產生並存屬性），12 小時後失效。前端存在 localStorage。
 * Totals Report：有效權杖才可以送店別（僅 plano／lewisville），略過 GPS。沒權杖卻送 storeId → 拒絕。
 * 送出：有效權杖時沿用既有「異常備註」前綴「測試」＋ POS辨識狀態前綴「測試模式｜」，不新增欄。
 */
var DC_TEST_TOKEN_TTL_MS = 12 * 3600 * 1000;
var DC_TEST_UNLOCK_MAX_FAILS = 5;
var DC_TEST_UNLOCK_WINDOW_S = 3600;
var DC_TEST_PASSCODE_PROP = 'DC_TEST_PASSCODE';
var DC_TEST_SECRET_PROP = 'DC_TEST_SECRET';
var DC_TEST_STORE_IDS = { plano: 1, lewisville: 1, fortworth: 1 };   // v70：Fort Worth 也能在測試模式選（Todd 12/6 23:59）

/** v70：這一次 dc API 請求有沒有帶「有效」的 testToken（頂層 body.testToken，由 dcApiHandle_ 驗證後設定；每次請求開始都先歸零）。沒帶或無效＝false，所有規則照舊。 */
var DC_REQ_TEST_ = false;
function dcReqTest_() { return DC_REQ_TEST_ === true; }

function getPropSafe_(k) {
  try { return String(PropertiesService.getScriptProperties().getProperty(k) || '').trim(); } catch (e) { return ''; }
}

function bytesEqualConstTime_(a, b) {
  if (!a || !b || a.length !== b.length) return false;
  var diff = 0, i;
  for (i = 0; i < a.length; i++) diff |= ((a[i] & 0xff) ^ (b[i] & 0xff));
  return diff === 0;
}

function sha256Bytes_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(s), Utilities.Charset.UTF_8);
}

function dcTestSecret_() {
  var props = PropertiesService.getScriptProperties();
  var s = String(props.getProperty(DC_TEST_SECRET_PROP) || '').trim();
  if (s.length < 32) {
    s = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
    props.setProperty(DC_TEST_SECRET_PROP, s);
  }
  return s;
}

function b64url_(bytesOrString) {
  return Utilities.base64EncodeWebSafe(bytesOrString).replace(/=+$/, '');
}

function dcTestTokenSign_(body) {
  return b64url_(Utilities.computeHmacSha256Signature(body, dcTestSecret_()));
}

function makeDcTestToken_(nowMs) {
  var body = b64url_(JSON.stringify({ v: 1, exp: nowMs + DC_TEST_TOKEN_TTL_MS }));
  return { token: body + '.' + dcTestTokenSign_(body), exp: nowMs + DC_TEST_TOKEN_TTL_MS };
}

function verifyDcTestToken_(token, nowMs) {
  if (!getPropSafe_(DC_TEST_PASSCODE_PROP)) return false;
  var t = String(token || '');
  var parts = t.split('.');
  if (parts.length !== 2 || !parts[0] || !parts[1] || t.length > 400) return false;
  var want = dcTestTokenSign_(parts[0]);
  var a = Utilities.newBlob(want).getBytes(), b = Utilities.newBlob(parts[1]).getBytes();
  if (!bytesEqualConstTime_(a, b)) return false;
  try {
    var pad = parts[0] + '==='.slice((parts[0].length + 3) % 4);
    var o = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(pad)).getDataAsString());
    return !!(o && o.v === 1 && Number(o.exp) > (nowMs == null ? Date.now() : nowMs));
  } catch (e) { return false; }
}

/** 頁尾連點 5 下後呼叫。p = { passcode, account }。不需登入（與打卡系統相同）。 */
function unlockTestMode(p) {
  p = p || {};
  var configured = getPropSafe_(DC_TEST_PASSCODE_PROP);
  if (!configured) return fail_('TEST_MODE_DISABLED');
  var who = String(p.account || p.account_id || 'none').trim() || 'none';
  var key = 'dc_test_fail_' + who;
  var cache = CacheService.getScriptCache();
  var rec = null;
  try { rec = JSON.parse(cache.get(key) || 'null'); } catch (e) { rec = null; }
  var now = Date.now();
  if (rec && rec.n >= DC_TEST_UNLOCK_MAX_FAILS && now - rec.t0 < DC_TEST_UNLOCK_WINDOW_S * 1000) {
    return fail_('TEST_UNLOCK_BLOCKED');
  }
  var given = String(p.passcode == null ? '' : p.passcode);
  var good = given.length > 0 && given.length <= 200 && bytesEqualConstTime_(sha256Bytes_(given), sha256Bytes_(configured));
  if (!good) {
    if (!rec || now - rec.t0 >= DC_TEST_UNLOCK_WINDOW_S * 1000) rec = { n: 0, t0: now };
    rec.n++;
    var left = Math.max(1, DC_TEST_UNLOCK_WINDOW_S - Math.floor((now - rec.t0) / 1000));
    cache.put(key, JSON.stringify(rec), left);
    return fail_('TEST_PASSCODE_WRONG');
  }
  try { cache.remove(key); } catch (e2) {}
  var tk = makeDcTestToken_(now);
  return { ok: true, token: tk.token, exp: tk.exp };
}

/** 有帶 testToken：有效回傳 true；無效回傳錯誤物件；沒帶回傳 false。 */
function testModeCheck_(p) {
  if (!p || p.testToken == null || p.testToken === '') return false;
  return verifyDcTestToken_(p.testToken) ? true : fail_('TEST_TOKEN_INVALID');
}

/**
 * v68（Todd 12/6 21:45）：App 一載入就問「手機裡存的測試權杖還有效嗎」，過期或無效就立刻清掉、回到一般模式（不用等連點 5 下）。
 * 只驗簽章與到期時間（不讀 Drive／Sheet、不需登入、不寫任何東西、不回傳權杖或密碼）。回傳 {ok:true, valid:boolean, exp?:ms}。
 * 測試模式沒有設定密碼（DC_TEST_PASSCODE 空）時一律 valid:false。
 */
function validateTestToken(token) {
  try {
    var t = String(token == null ? '' : token);
    if (!t || t.length > 400) return { ok: true, valid: false };
    if (!verifyDcTestToken_(t)) return { ok: true, valid: false };
    var exp = 0;
    try {
      var b = t.split('.')[0];
      var pad = b + '==='.slice((b.length + 3) % 4);
      exp = Number(JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(pad)).getDataAsString()).exp) || 0;
    } catch (e1) { exp = 0; }
    return { ok: true, valid: true, exp: exp };
  } catch (err) {
    return { ok: true, valid: false };
  }
}

function isDcTestStoreId_(id) {
  return !!DC_TEST_STORE_IDS[String(id || '')];
}

/**
 * Totals Report 店別來源。正常模式：只信 GPS（忽略前端 storeId）。
 * 測試模式：必須同時帶有效 testToken + 允許的店別（plano／lewisville）。
 * 有送 storeId 但沒有權杖 → 忽略店別、改走 GPS（與 v60 相同，不能靠改請求略過定位）。
 * 有送無效權杖 → 拒絕。
 */
function totalsResolveStore_(geo) {
  geo = (geo && typeof geo === 'object') ? geo : {};
  var want = String(geo.storeId || geo.store || '').trim();
  if (want) {
    var tm = testModeCheck_(geo);
    if (tm && tm.ok === false) return tm;
    if (tm === true) {
    if (!isDcTestStoreId_(want)) return fail_('TEST_STORE_NOT_ALLOWED');
    var store = findStore_(want);
    if (!store) return fail_('TEST_STORE_NOT_ALLOWED');
    return {
      ok: true,
      testMode: true,
      gps: {
        ok: true,
        status: 'matched',
        storeId: store.id,
        storeName: store.shortName || store.name,
        nearestId: store.id,
        nearestName: store.shortName || store.name,
        distanceM: null,
        accuracyM: null,
        allowedM: null,
        source: 'test'
      }
    };
    }
    // 沒有權杖：忽略前端店別，只用 GPS
  }
  return { ok: true, testMode: false, gps: totalsGpsMatch_(geo) };
}

/**
 * v62：Totals Report 的業務日期。正常模式一律用 America/Chicago 的今天，忽略前端送來的 date。
 * 測試模式（有效 testToken）才採信 date；無效權杖 → 拒絕；沒有權杖 → 忽略 date、改用今天。
 * 未來日期與無法解析／不存在的曆日一律拒絕。沒有下限（任何過去的曆日都可以）。
 */
function totalsStrictYmd_(s) {
  var ymd = parseYmd_(s);
  if (!ymd || !/^\d{4}-\d{2}-\d{2}$/.test(ymd)) return '';
  var m = ymd.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  var y = parseInt(m[1], 10), mo = parseInt(m[2], 10), d = parseInt(m[3], 10);
  if (!isFinite(y) || !isFinite(mo) || !isFinite(d) || mo < 1 || mo > 12 || d < 1 || d > 31) return '';
  var dt = new Date(Date.UTC(y, mo - 1, d));
  if (dt.getUTCFullYear() !== y || (dt.getUTCMonth() + 1) !== mo || dt.getUTCDate() !== d) return '';
  return ymd;
}

function totalsResolveDate_(geo) {
  geo = (geo && typeof geo === 'object') ? geo : {};
  var today = totalsTodayYmd_();
  var raw = String(geo.date || geo.ymd || '').trim();
  if (!raw) return { ok: true, testModeDate: false, date: today };
  var tm = testModeCheck_(geo);
  if (tm && tm.ok === false) return tm;
  if (tm !== true) return { ok: true, testModeDate: false, date: today };
  var ymd = totalsStrictYmd_(raw);
  if (!ymd) return fail_('TEST_DATE_INVALID');
  // v69（Todd 12/6 23:13）：測試模式可選過去或未來的日期（不再擋未來）；已送出報表的日期由 nightlyDateSubmitted_ 擋。
  return { ok: true, testModeDate: true, date: ymd };
}

/** v69：這家店這一天在 nightly_closing 分頁已經有送出的報表嗎？只讀（不建立分頁、不補表頭、不寫任何東西）。讀不到分頁／試算表＝false。 */
function nightlyDateSubmitted_(storeOrId, ymd) {
  var store = (storeOrId && typeof storeOrId === 'object') ? storeOrId : findStore_(storeOrId);
  var want = sanitizeDate_(ymd);
  var wantName = String((store && (store.shortName || store.name)) || '').trim();
  if (!want || !wantName) return false;
  var sh = dailyPgSheet_('closing');   // v86：只讀 Mac Postgres；連不上 → 丟 DAILY_DB_READ_UNAVAILABLE
  if (!sh) return false;
  var lastRow = sh.getLastRow(), lastCol = sh.getLastColumn();
  if (lastRow < 2 || lastCol < 1) return false;
  var rng = sh.getRange(1, 1, lastRow, lastCol);
  var values = rng.getValues();
  wallClockMergeValues_(values, rng.getDisplayValues());
  var headers = values[0], storeCol = -1, dateCol = -1, h;
  for (h = 0; h < headers.length; h++) {
    var nm = String(headers[h] || '').trim();
    if (nm === '店名' && storeCol < 0) storeCol = h;
    if (nm === '日期' && dateCol < 0) dateCol = h;
  }
  if (storeCol < 0 || dateCol < 0) return false;
  for (var r = 1; r < values.length; r++) {
    if (String(values[r][storeCol] == null ? '' : values[r][storeCol]).trim() !== wantName) continue;
    var dc = values[r][dateCol];
    var dy = (dc instanceof Date) ? Utilities.formatDate(dc, TZ, 'yyyy-MM-dd') : (sanitizeDate_(dc) || String(dc || '').trim().slice(0, 10));
    if (dy === want) return true;
  }
  return false;
}

/** v69：測試模式換日期／換店時，前端問「這一天這家店送出過了嗎」。只讀。payload = {testToken, storeId, date}。 */
function checkNightlyDateSubmitted(token, payload) {
  try {
    var session = loadSession_(token);
    if (!session) return fail_('NO_SESSION');
    var denied = denyUnlessHomeItem_(session, 'closing');
    if (denied) return denied;
    payload = payload || {};
    var lane = nightlyClosingTestLane_({ testToken: payload.testToken });
    if (lane && lane.ok === false) return lane;
    if (!lane || !lane.testLane) return fail_('TEST_TOKEN_INVALID');
    var store = findStore_(payload.storeId || payload.store);
    if (!store || !isDcTestStoreId_(store.id)) return fail_('TEST_STORE_NOT_ALLOWED');
    var ymd = totalsStrictYmd_(payload.date);
    if (!ymd) return fail_('TEST_DATE_INVALID');
    return { ok: true, submitted: nightlyDateSubmitted_(store, ymd), storeId: store.id, date: ymd };
  } catch (err) {
    Logger.log('checkNightlyDateSubmitted error: %s', errMsg_(err));
    return fail_('SERVER_ERROR', /DAILY_DB_/.test(errMsg_(err)) ? errMsg_(err) : undefined);   // v86
  }
}

function nightlyClosingTestLane_(payload) {
  payload = payload || {};
  var hasTok = payload.testToken != null && String(payload.testToken) !== '';
  var flagged = payload.testMode === true || payload.testMode === 'true' || payload.testMode === 1;
  if (!hasTok && !flagged) return { ok: true, testLane: false };
  var tm = testModeCheck_(payload);
  if (tm !== true) return (tm && tm.ok === false) ? tm : fail_('TEST_TOKEN_INVALID');
  return { ok: true, testLane: true };
}

/* ===== v59：Totals Report 頁「analyze today's report」=====
 * 店別只由 GPS 決定（前端送 lat/lng/accuracy，伺服端自己重算，不採信前端送來的店別）。
 * 再到 Google Drive「Wu Wei Din/Daily reports/<店別資料夾>/<YYYY-MM>」找該店「今天」（America/Chicago）的 MenuSifu Totals PDF（v74）。
 * 店別資料夾：Plano_1505、Lewisville_2505、Fort Worth 3840（也接受 Fort_Worth_FW3840；底線／空格／大小寫不分）。
 * 舊路徑 Daily reports/<YYYY-MM>/ 與 Daily reports 根目錄直接放的檔案，仍保留當後備（新路徑找不到才看）。
 * 只讀：只用 DriveApp 的 get/search/iterate，不改名、不移動、不刪除、不分享、不建立檔案。不碰 LLC 資料夾。
 * 座標沿用本檔 STORES（與首頁 GPS 自動帶店同一份）。
 */
var TOTALS_GPS_RADIUS_M = 200;                 // 店址半徑（公尺）。三家店彼此相距 > 15 公里，半徑放寬不會誤判
var TOTALS_GPS_ACCURACY_MARGIN_MAX_M = 150;    // 再加上定位誤差（accuracy），最多加這麼多
var TOTALS_GPS_MAX_ACCURACY_M = 500;           // accuracy 超過這個值（例如只靠 Wi-Fi／基地台）一律不採用
var TOTALS_REPORTS_FOLDER_PROP = 'TOTALS_REPORTS_FOLDER_ID'; // Script Property：Daily reports 資料夾 id（有設就直接用）
var TOTALS_REPORTS_FOLDER_NAME = 'Daily reports';             // 沒設 property 時，用名稱找（且必須在 Wu Wei Din 底下、不在 LLC 底下）
var TOTALS_REPORTS_CACHE_KEY = 'totals_reports_root_v59';
var TOTALS_REPORTS_CACHE_SECONDS = 21600;
var TOTALS_REPORT_STORE_MATCH = [
  { id: 'plano', codes: ['1505'], word: /plano/i },
  { id: 'lewisville', codes: ['2505'], word: /lewisville/i },
  { id: 'fortworth', codes: ['3840'], word: /fort[\s_\-]*worth|(?:^|[^A-Za-z])FW(?:[^A-Za-z]|$)/i }
];

function totalsTodayYmd_() {
  return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
}

function totalsHaversineM_(lat1, lng1, lat2, lng2) {
  var R = 6371000, toR = Math.PI / 180;
  var dLat = (lat2 - lat1) * toR, dLng = (lng2 - lng1) * toR;
  var a = Math.sin(dLat / 2) * Math.sin(dLat / 2) +
    Math.cos(lat1 * toR) * Math.cos(lat2 * toR) * Math.sin(dLng / 2) * Math.sin(dLng / 2);
  return 2 * R * Math.asin(Math.min(1, Math.sqrt(a)));
}

/**
 * GPS → 店。回傳 {ok, status: 'matched'|'outside'|'low_accuracy'|'bad_coords', storeId (only when matched), storeName,
 * nearestId, nearestName, distanceM, accuracyM, allowedM}。只有 matched 才有 storeId。
 */
function totalsGpsMatch_(geo) {
  geo = (geo && typeof geo === 'object') ? geo : {};
  var lat = Number(geo.lat != null ? geo.lat : geo.latitude);
  var lng = Number(geo.lng != null ? geo.lng : geo.longitude);
  var acc = Number(geo.accuracy);
  if (geo.lat == null && geo.latitude == null) lat = NaN;
  if (geo.lng == null && geo.longitude == null) lng = NaN;
  if (!isFinite(lat) || !isFinite(lng) || Math.abs(lat) > 90 || Math.abs(lng) > 180) {
    return { ok: false, status: 'bad_coords', storeId: '', distanceM: null, accuracyM: null };
  }
  var accuracyM = (isFinite(acc) && acc >= 0) ? Math.round(acc) : null;
  var best = null, i, d;
  for (i = 0; i < STORES.length; i++) {
    d = totalsHaversineM_(lat, lng, STORES[i].lat, STORES[i].lng);
    if (!best || d < best.d) best = { store: STORES[i], d: d };
  }
  var margin = Math.min(accuracyM == null ? 0 : accuracyM, TOTALS_GPS_ACCURACY_MARGIN_MAX_M);
  var allowed = TOTALS_GPS_RADIUS_M + margin;
  var out = {
    ok: true,
    status: 'outside',
    storeId: '',
    storeName: '',
    nearestId: best.store.id,
    nearestName: best.store.shortName || best.store.name,
    distanceM: Math.round(best.d),
    accuracyM: accuracyM,
    allowedM: allowed
  };
  if (accuracyM != null && accuracyM > TOTALS_GPS_MAX_ACCURACY_M) {
    out.status = 'low_accuracy';
    return out;
  }
  if (best.d <= allowed) {
    out.status = 'matched';
    out.storeId = best.store.id;
    out.storeName = best.store.shortName || best.store.name;
  }
  return out;
}

/** 檔名裡的所有日期（yyyy-mm-dd、yyyy_mm_dd、yyyymmdd）。 */
function totalsDatesInName_(name) {
  var s = String(name || '');
  var re = /(?:^|[^0-9])(\d{4})[-_.]?(\d{2})[-_.]?(\d{2})(?![0-9])/g;
  var out = [], m;
  while ((m = re.exec(s))) {
    out.push(m[1] + '-' + m[2] + '-' + m[3]);
  }
  return out;
}

/** 檔名只對得上「這一家」才算（代號 1505/2505/3840 或店名字樣；出現別家的代號／名字就排除）。 */
function totalsNameMatchesStore_(name, storeId) {
  var s = String(name || '');
  var hits = [], i, j, st, hit;
  for (i = 0; i < TOTALS_REPORT_STORE_MATCH.length; i++) {
    st = TOTALS_REPORT_STORE_MATCH[i];
    hit = st.word.test(s);
    for (j = 0; j < st.codes.length && !hit; j++) {
      hit = new RegExp('(?:^|[^0-9])' + st.codes[j] + '(?![0-9])').test(s);
    }
    if (hit) hits.push(st.id);
  }
  return hits.length === 1 && hits[0] === storeId;
}

function totalsFileMatches_(name, mime, storeId, ymd) {
  var n = String(name || '');
  var mt = String(mime || '').toLowerCase();
  if (!(mt === 'application/pdf' || /\.pdf$/i.test(n))) return false;
  if (!/total/i.test(n)) return false;
  if (totalsDatesInName_(n).indexOf(ymd) < 0) return false;
  return totalsNameMatchesStore_(n, storeId);
}

function totalsFolderChainNames_(folder) {
  var names = [];
  var cur = folder, depth = 0;
  try { names.push(String(cur.getName())); } catch (e0) {}
  while (cur && depth < 12) {
    var it = null;
    try { it = cur.getParents(); } catch (e1) { it = null; }
    if (!it || !it.hasNext()) break;
    cur = it.next();
    try { names.push(String(cur.getName())); } catch (e2) {}
    depth++;
  }
  return names;
}

function totalsFolderChainOk_(folder, requireWuWeiDin) {
  var names = totalsFolderChainNames_(folder), i, hasWwd = false;
  for (i = 0; i < names.length; i++) {
    if (/llc/i.test(names[i])) return false;               // 絕不碰 LLC 資料夾
    if (/wu\s*wei\s*din|五味鼎/i.test(names[i])) hasWwd = true;
  }
  return requireWuWeiDin ? hasWwd : true;
}

/** Daily reports 根資料夾：Script Property 優先；否則用名稱找（Wu Wei Din 底下、非 LLC），結果快取 6 小時。 */
function totalsReportsRootFolder_() {
  var id = '';
  try { id = String(PropertiesService.getScriptProperties().getProperty(TOTALS_REPORTS_FOLDER_PROP) || '').trim(); } catch (e0) { id = ''; }
  var f = null;
  if (id) {
    try { f = DriveApp.getFolderById(id); } catch (e1) { f = null; }
    if (f && totalsFolderChainOk_(f, false)) return f;
    f = null;
  }
  var cache = null, cached = '';
  try { cache = CacheService.getScriptCache(); cached = String(cache.get(TOTALS_REPORTS_CACHE_KEY) || ''); } catch (e2) { cache = null; cached = ''; }
  if (cached) {
    try { f = DriveApp.getFolderById(cached); } catch (e3) { f = null; }
    if (f && totalsFolderChainOk_(f, true)) return f;
    f = null;
  }
  var it = DriveApp.getFoldersByName(TOTALS_REPORTS_FOLDER_NAME);
  var guard = 0;
  while (it.hasNext() && guard < 20) {
    guard++;
    var cand = it.next();
    if (totalsFolderChainOk_(cand, true)) {
      try { if (cache) cache.put(TOTALS_REPORTS_CACHE_KEY, cand.getId(), TOTALS_REPORTS_CACHE_SECONDS); } catch (e4) {}
      return cand;
    }
  }
  return null;
}

/**
 * v74：每家店的 Totals PDF 資料夾（Daily reports 底下）。名稱比對時，大小寫、空格、底線、連字號視為相同（先轉成小寫、連續的 空格／_／- 換成一個空格）。
 * 順序＝優先順序（越前面越優先）。三個資料夾名稱現況不一致：Plano_1505、Lewisville_2505 用底線，Fort Worth 3840 用空格
 * （Fort Worth 舊名 Fort_Worth_FW3840 也接受）。Plano／Lewisville 的空格寫法（Plano 1505／Lewisville 2505，11 月留下的舊資料夾）同樣算同一家店。
 * 只認自己這家店的名字：別家店的資料夾絕不會被拿來找這家店的檔案。
 */
var TOTALS_STORE_FOLDER_KEYS = {
  plano: ['plano 1505'],
  lewisville: ['lewisville 2505'],
  fortworth: ['fort worth 3840', 'fort worth fw3840', 'fort worth fw 3840', 'fortworth 3840']
};

function totalsFolderNameKey_(name) {
  return String(name == null ? '' : name).toLowerCase().replace(/[\s_\-]+/g, ' ').replace(/^\s+|\s+$/g, '');
}

/** v74：Daily reports 底下屬於 storeId 的店別資料夾（唯讀；排除 LLC 路徑）。回傳 [folder, ...]，依 TOTALS_STORE_FOLDER_KEYS 的順序，同名次序以 Drive 回傳為準。 */
function totalsStoreFolders_(root, storeId) {
  var keys = TOTALS_STORE_FOLDER_KEYS[storeId];
  if (!root || !keys) return [];
  var it = null;
  try { it = root.getFolders(); } catch (e0) { it = null; }
  var ranked = [], n = 0, f, nm, rank;
  while (it && it.hasNext() && n < 500) {
    n++;
    f = it.next();
    try { nm = String(f.getName()); } catch (e1) { continue; }
    rank = keys.indexOf(totalsFolderNameKey_(nm));
    if (rank < 0) continue;
    if (!totalsFolderChainOk_(f, false)) continue;           // 絕不碰 LLC 資料夾
    ranked.push({ rank: rank, seq: n, folder: f });
  }
  ranked.sort(function(a, b) { return a.rank !== b.rank ? a.rank - b.rank : a.seq - b.seq; });
  var out = [], i;
  for (i = 0; i < ranked.length; i++) out.push(ranked[i].folder);
  return out;
}

/**
 * 找 storeId 在 ymd（America/Chicago 日期）的 Totals PDF。回傳 {found, file, name, via, note}。唯讀。
 * v74 查找順序（前面找到就不再往後）：
 *   1. Daily reports/<這家店的資料夾>/<YYYY-MM>/（新路徑，只看這家店自己的資料夾）
 *   2. Daily reports/<YYYY-MM>/（舊路徑，後備）
 *   3. Daily reports 根目錄直接放的檔案（舊路徑，後備）
 * 每個資料夾裡的檔案仍要通過 totalsFileMatches_（PDF、檔名有 total、檔名日期＝今天、檔名只對得上這一家店），所以放錯店資料夾的別家 PDF 也不會被選。
 * 找不到＝{found:false, note:'NO_FILE'}（呼叫端顯示「還沒有…」／狀態維持 received），不會退而求其次拿別的檔案。via：store-folder／old-month-folder／old-root。
 */
function totalsFindTodayReport_(storeId, ymd) {
  var root = totalsReportsRootFolder_();
  if (!root) return { found: false, note: 'NO_FOLDER' };
  var ym = String(ymd).slice(0, 7);
  var groups = [];
  var sfs = totalsStoreFolders_(root, storeId), si, sit, sg, smf;
  for (si = 0; si < sfs.length; si++) {
    sit = sfs[si].getFoldersByName(ym);
    sg = 0;
    while (sit.hasNext() && sg < 5) { sg++; smf = sit.next(); if (totalsFolderChainOk_(smf, false)) groups.push({ via: 'store-folder', folder: smf }); }
  }
  var fit = root.getFoldersByName(ym);
  var g = 0;
  while (fit.hasNext() && g < 5) { g++; var mf = fit.next(); if (totalsFolderChainOk_(mf, false)) groups.push({ via: 'old-month-folder', folder: mf }); }
  groups.push({ via: 'old-root', folder: root }); // 舊路徑後備：Daily reports 根目錄底下直接放的檔案
  var best = null, i, fi, f, nm, mime, ms;
  for (i = 0; i < groups.length; i++) {
    fi = groups[i].folder.getFiles();
    var n = 0;
    while (fi.hasNext() && n < 2000) {
      n++;
      f = fi.next();
      try { nm = String(f.getName()); mime = String(f.getMimeType()); } catch (e0) { continue; }
      if (!totalsFileMatches_(nm, mime, storeId, ymd)) continue;
      ms = 0;
      try { ms = f.getLastUpdated().getTime(); } catch (e1) { ms = 0; }
      if (!best || ms > best.ms) best = { file: f, name: nm, ms: ms, via: groups[i].via };
    }
    if (best) break;
  }
  if (!best) return { found: false, note: 'NO_FILE' };
  return { found: true, file: best.file, name: best.name, via: best.via };
}

/**
 * v59：從報表全文（原生 PDF 文字或 OCR 文字）找「門市」與「單日日期」，只用來跟定位店別／今天核對。
 * 門市：全文只出現一個店的郵遞區號（75075 Plano／75067 Lewisville／76137 Fort Worth）才算；日期：From 與 To 同一天才算。
 * 讀不到就回空字串（不猜）。
 */
function totalsDetectFromText_(text) {
  var s = String(text || '');
  var out = { storeId: '', storeName: '', date: '' };
  var zips = { '75075': 'plano', '75067': 'lewisville', '76137': 'fortworth' };
  var found = {}, m, re = /(?:^|[^0-9])(75075|75067|76137)(?![0-9])/g;
  while ((m = re.exec(s))) found[zips[m[1]]] = true;
  var ids = Object.keys(found);
  if (ids.length === 1) {
    var st = findStore_(ids[0]);
    if (st) { out.storeId = st.id; out.storeName = st.shortName || st.name; }
  }
  var from = s.match(/(?:^|[\r\n])\s*From\s+(\d{4}-\d{2}-\d{2})/i);
  var to = s.match(/(?:^|[\r\n])\s*To\s+(\d{4}-\d{2}-\d{2})/i);
  if (from && to && from[1] === to[1]) out.date = from[1];
  return out;
}

function totalsGpsPublic_(gps) {
  return {
    status: gps.status,
    storeId: gps.storeId || '',
    storeName: gps.storeName || '',
    nearestId: gps.nearestId || '',
    nearestName: gps.nearestName || '',
    distanceM: gps.distanceM,
    accuracyM: gps.accuracyM,
    allowedM: gps.allowedM
  };
}

function totalsLogGps_(what, session, gps, ymd, extra) {
  try {
    Logger.log('%s user=%s store=%s status=%s distanceM=%s accuracyM=%s date=%s %s', what,
      String((session && (session.account_id || session.display_name)) || ''), gps.storeId || '-', gps.status,
      gps.distanceM, gps.accuracyM, ymd, extra || '');
  } catch (e) {}
}

/* ===== v68：Totals Report 紀錄（資料庫分頁 totals_report_log）＝「今天的報表到了沒」的唯一依據 =====
 * Todd 12/6 21:28–21:34：
 *  - Email Bot 通知 Daily Check「經理送來 MenuSifu Totals Report」→ Daily Check 確認 PDF 在 Drive 資料夾 → 在這個分頁寫／更新一列狀態（received／ready）。
 *  - Totals Report 頁打開時只讀這個狀態：今天是 ready → analyze 按鈕可按；否則維持灰色。頁面不掃 Drive 資料夾、不定時輪詢。
 *  - 頁面開著、狀態還沒 ready：按鈕灰色並顯示「等待報表中…」；改用「掛住的請求」（waitTotalsReportReady）等狀態改變，
 *    伺服端只看一個便宜的快取旗標（CacheService），不讀 Drive、不讀 Sheet；寫紀錄的路徑在同一把鎖內、寫完那一列之後才設旗標。
 * 每店每個營業日一列（store_id + business_date）。狀態只升不降：received → ready；ready 不會被降回 received。
 * Drive 只在「寫紀錄的路徑」查一次（totalsFindTodayReport_，與 v59 同一個查找）；按下 analyze 時 analyzeTodayTotalsReport 仍會自己再找一次檔案。
 * 不新增 OAuth 權限（本檔早就用 SpreadsheetApp／CacheService／LockService／DriveApp）。 */
var TOTALS_LOG_TAB_NAME = 'totals_report_log';
var TOTALS_LOG_HEADERS = ['log_id', 'store_id', 'store', 'business_date', 'status', 'received_at_ct', 'source', 'pdf_confirmed', 'file_id', 'file_name', 'confirmed_at_ct', 'note', 'updated_at_ct'];
var TOTALS_LOG_SOURCES = { email_bot: 1, drive_scan: 1 };
var TOTALS_LOG_READ_ROWS = 400;                 // 只讀分頁最後這麼多列（每店每天一列，足夠）
var TOTALS_FLAG_PREFIX = 'totals_ready_v68_';
var TOTALS_FLAG_TTL_S = 21600;
var TOTALS_WAIT_MAX_MS = 45000;                 // 一次掛住最久 45 秒（遠低於 Apps Script 6 分鐘上限）
var TOTALS_WAIT_STEP_MS = 1000;
var TOTALS_NOTIFY_KEY_PROP = 'TOTALS_NOTIFY_KEY'; // Script Property；沒設定＝通知入口關閉
var TOTALS_NOTIFY_KEY_MIN_LEN = 24;

function totalsStatusRank_(st) { return st === 'ready' ? 2 : (st === 'received' ? 1 : 0); }

function totalsCtText_(d) {
  return Utilities.formatDate(d, TZ, 'yyyy-MM-dd HH:mm:ss');
}

function totalsLogCellText_(v, withTime) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, withTime ? 'yyyy-MM-dd HH:mm:ss' : 'yyyy-MM-dd');
  return String(v == null ? '' : v).trim();
}

/** v90：totals_report_log 在 Mac public.totals_report_log（Email Bot 與本 App 共用）。讀這店這天的列（由舊到新）。連不上 → 丟 MAC_DB_READ_UNAVAILABLE。 */
function totalsLogMacRows_(storeId, ymd) {
  var r = dailyMacCall_('/totals/log_list', { store_id: storeId, business_date: ymd, limit: 200 });
  if (!r.ok || !r.body || !r.body.rows) throw new Error('MAC_DB_READ_UNAVAILABLE');
  return r.body.rows;
}

/* ===== v103（Todd 12/10 21:15 電話）：Drive 後備 =====
 * Mac totals_report_log 這店這天沒有 ready 的列（Email Bot 還沒寫、或只有 received）時，改在 Drive
 * Wu Wei Din/Daily reports/<店別資料夾>/<YYYY-MM> 找這天的 Totals PDF（唯讀；同一個 totalsFindTodayReport_／totalsFileMatches_ 查找）。
 * 找到 → 視同 ready（source＝drive_scan），頁面亮起、可按 analyze；沒找到 → 狀態不變（頁面繼續等，不報錯）。
 * 節流：同店同日期 60 秒內只查一次 Drive（CacheService）；找到的結果快取 6 小時。
 * 這裡「不寫」Mac 紀錄（只回給頁面）；要不要順便用 totalsLogUpsert_（source=drive_scan）補寫 Mac，由 Todd 決定。 */
var TOTALS_FB_PREFIX = 'totals_drive_fb_v103_';
var TOTALS_FB_MISS_TTL_S = 60;
var TOTALS_FB_HIT_TTL_S = 21600;
function totalsDriveFallback_(storeId, ymd, fresh) {
  var cache = null, key = TOTALS_FB_PREFIX + storeId + '_' + ymd, raw = '';
  try { cache = CacheService.getScriptCache(); raw = String(cache.get(key) || ''); } catch (e0) { cache = null; raw = ''; }
  if (raw) {
    try { var c = JSON.parse(raw); if (c && typeof c === 'object' && !(fresh && !c.found)) return c; } catch (e1) {}   // v112：fresh＝略過「沒找到」的 60 秒快取（找到的快取照用）
  }
  var out = { found: false, fileId: '', fileName: '', note: '' };
  try {
    var hit = totalsFindTodayReport_(storeId, ymd);
    if (hit && hit.found) {
      out.found = true;
      out.fileName = String(hit.name || '');
      try { out.fileId = String(hit.file.getId()); } catch (e2) { out.fileId = ''; }
    } else {
      out.note = (hit && hit.note) || 'NO_FILE';
    }
  } catch (e3) {
    Logger.log('totals drive fallback error: %s', errMsg_(e3));
    out.note = 'LOOKUP_ERROR';
  }
  try { if (cache) cache.put(key, JSON.stringify(out), out.found ? TOTALS_FB_HIT_TTL_S : TOTALS_FB_MISS_TTL_S); } catch (e4) {}
  return out;
}

/** 這店這天的狀態（讀一次分頁；分頁不存在＝none）。多列（例如有人手動多貼一列）時 ready 優先、同級取最新。 */
function totalsLogStatusFor_(storeId, ymd, fresh) {
  var res = { status: 'none', fileName: '', fileId: '', receivedAt: '', confirmedAt: '', source: '' };
  var rows = totalsLogMacRows_(storeId, ymd), i, best = null;   // v90：Mac
  for (i = 0; i < rows.length; i++) {
    var r = rows[i], st = String(r.status || '').toLowerCase();
    if (st !== 'ready' && st !== 'received') continue;
    if (!best || totalsStatusRank_(st) >= totalsStatusRank_(best.status)) best = { status: st, rec: r };
  }
  if (!best || best.status !== 'ready') {   // v103：Mac 沒有 ready 的列 → Drive 後備（唯讀、60 秒節流）
    var fb = totalsDriveFallback_(storeId, ymd, fresh);   // v112
    if (fb.found) {
      res.status = 'ready';
      res.fileName = fb.fileName || '';
      res.fileId = fb.fileId || '';
      res.source = 'drive_scan';
      res.receivedAt = best ? (best.rec.received_at_ct || '') : '';
      return res;
    }
  }
  if (!best) return res;
  res.status = best.status;
  res.fileName = best.rec.file_name || '';
  res.fileId = best.rec.file_id || '';
  res.receivedAt = best.rec.received_at_ct || '';
  res.confirmedAt = best.rec.confirmed_at_ct || '';
  res.source = best.rec.source || '';
  return res;
}

function totalsFlagKey_(storeId, ymd) { return TOTALS_FLAG_PREFIX + storeId + '_' + ymd; }

function totalsFlagRead_(storeId, ymd) {
  try {
    var raw = CacheService.getScriptCache().get(totalsFlagKey_(storeId, ymd));
    if (!raw) return null;
    var o = JSON.parse(raw);
    return (o && typeof o === 'object') ? o : null;
  } catch (e) { return null; }
}

/**
 * 寫／更新「這店這天」的紀錄並設旗標（同一把 script lock 內：先寫列、再設旗標）。
 * opts: { storeId, ymd, source, receivedAt: Date, hit: {found,name,file}|null, note }
 * 回傳 { ok, action: 'created'|'upgraded'|'replaced'|'duplicate', status, row } 或 { ok:false, code }。
 */
function totalsLogUpsert_(opts) {
  var store = findStore_(opts.storeId);
  if (!store) return fail_('BAD_REQUEST', 'unknown store');
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return fail_('BUSY');
  try {
    var now = new Date();
    var found = !!(opts.hit && opts.hit.found);
    var fileId = '', fileName = '';
    if (found) {
      try { fileId = String(opts.hit.file.getId()); } catch (e0) { fileId = ''; }
      fileName = String(opts.hit.name || '');
    }
    // v90：Mac 端在同一個交易裡（鎖表）做 upsert：沒有 → created；received → ready ＝ upgraded；ready 換檔 ＝ replaced；其他 ＝ duplicate（不降級）
    var r = dailyMacCall_('/totals/log_write', {
      store_id: store.id, business_date: opts.ymd, status: found ? 'ready' : 'received', source: opts.source,
      received_at_ct: totalsCtText_(opts.receivedAt || now), file_id: fileId, file_name: fileName, note: opts.note || ''
    });
    if (!r.ok || !r.body || !r.body.action) throw new Error('MAC_DB_UNAVAILABLE' + (r.serverError ? ' ' + r.serverError : ''));
    var w = r.body;
    // 旗標：在列寫完之後、鎖還沒放開之前設定（重複通知也重設一次，快取被清掉時等待端仍能被叫醒）
    var flag = { s: w.status, n: w.file_name || '', r: w.received_at_ct || totalsCtText_(opts.receivedAt || now), v: now.getTime() };
    try { CacheService.getScriptCache().put(totalsFlagKey_(store.id, opts.ymd), JSON.stringify(flag), TOTALS_FLAG_TTL_S); } catch (e2) {}
    return { ok: true, action: w.action, status: w.status, row: w.sheet_row, storeId: store.id, date: opts.ymd, fileName: flag.n, receivedAt: flag.r };
  } catch (err) {
    Logger.log('totalsLogUpsert_ error: %s', errMsg_(err));
    if (/MAC_DB_/.test(errMsg_(err))) return fail_('MAC_DB_UNAVAILABLE');   // v90
    return fail_('SERVER_ERROR');
  } finally {
    try { lock.releaseLock(); } catch (e3) {}
  }
}

/** 文字（店名／代號）→ 店 id；只認 Plano 1505、Lewisville 2505、Fort Worth 3840。其他一律 ''。 */
function totalsStoreFromText_(text) {
  var s = String(text == null ? '' : text).trim();
  if (!s) return '';
  if (/(?:^|[^0-9])1509(?![0-9])/.test(s)) return '';   // 不在範圍內的地址一律拒絕
  var hits = [], i, st, j, hit;
  for (i = 0; i < TOTALS_REPORT_STORE_MATCH.length; i++) {
    st = TOTALS_REPORT_STORE_MATCH[i];
    hit = (st.id === s.toLowerCase()) || st.word.test(s);
    for (j = 0; j < st.codes.length && !hit; j++) hit = new RegExp('(?:^|[^0-9])' + st.codes[j] + '(?![0-9])').test(s);
    if (hit) hits.push(st.id);
  }
  return hits.length === 1 ? hits[0] : '';
}

function totalsConstEq_(a, b) {
  a = String(a); b = String(b);
  var diff = a.length ^ b.length, i, n = Math.max(a.length, b.length);
  for (i = 0; i < n; i++) diff |= (a.charCodeAt(i % (a.length || 1)) || 0) ^ (b.charCodeAt(i % (b.length || 1)) || 0);
  return diff === 0;
}

/**
 * v68：機器對機器入口 {api:'totals', method:'notify', key, store, date?, receivedAt?, source?, note?}。
 * 給 Daily Check agent 在收到 Email Bot 通知後呼叫（或之後 PDF 進資料夾時再呼叫一次升級成 ready）。
 *  - key 必須等於 Script Property TOTALS_NOTIFY_KEY（至少 24 字）；沒設定＝入口關閉（NOT_CONFIGURED）。key 不寫進 log、不回傳。
 *  - store：Plano 1505／Lewisville 2505／Fort Worth 3840（id 或名稱／代號）；其他店（含 1509、Waco…）一律拒絕。
 *  - date：營業日 yyyy-MM-dd（America/Chicago），預設今天；不可是未來日期。
 *  - receivedAt：Email Bot 通知到達時間（ISO 8601 含時區，或毫秒）；沒給＝現在。不可超過現在 5 分鐘以後。
 *  - source：email_bot（預設）或 drive_scan。
 *  - 伺服器自己用 v59 同一個查找（totalsFindTodayReport_）確認 PDF 在 Daily reports/<店別資料夾>/<YYYY-MM>（v74；舊路徑 Daily reports/<YYYY-MM> 與根目錄當後備）；找到＝ready、沒找到＝received。
 */
function totalsApiHandle_(body) {
  var method = String(body && body.method || '');
  if (method !== 'notify') return apiError_('NO_METHOD', 'Unknown method');
  var want = getProp_(TOTALS_NOTIFY_KEY_PROP);
  if (!want || want.length < TOTALS_NOTIFY_KEY_MIN_LEN) return apiError_('NOT_CONFIGURED', 'notify is not enabled');
  if (!totalsConstEq_(body.key == null ? '' : body.key, want)) return apiError_('FORBIDDEN', 'bad key');
  var storeId = totalsStoreFromText_(body.store);
  if (!storeId) return apiError_('BAD_STORE', 'store must be Plano 1505, Lewisville 2505 or Fort Worth 3840');
  var today = totalsTodayYmd_();
  var ymd = today;
  if (body.date != null && String(body.date).trim() !== '') {
    ymd = /^\d{4}-\d{2}-\d{2}$/.test(String(body.date).trim()) ? totalsStrictYmd_(String(body.date).trim()) : '';
    if (!ymd) return apiError_('BAD_DATE', 'date must be yyyy-MM-dd');
    if (ymd > today) return apiError_('BAD_DATE', 'date is in the future');
  }
  var source = String(body.source == null || body.source === '' ? 'email_bot' : body.source);
  if (!TOTALS_LOG_SOURCES[source]) return apiError_('BAD_SOURCE', 'source must be email_bot or drive_scan');
  var receivedAt = null;
  if (body.receivedAt != null && String(body.receivedAt).trim() !== '') {
    var ra = body.receivedAt;
    var ms = (typeof ra === 'number') ? ra : (/^\d{12,14}$/.test(String(ra).trim()) ? Number(String(ra).trim()) : Date.parse(String(ra)));
    if (!isFinite(ms)) return apiError_('BAD_RECEIVED_AT', 'receivedAt must be ISO 8601 with a time zone, or epoch milliseconds');
    if (ms > new Date().getTime() + 5 * 60 * 1000) return apiError_('BAD_RECEIVED_AT', 'receivedAt is in the future');
    receivedAt = new Date(ms);
  }
  var hit = { found: false };
  try { hit = totalsFindTodayReport_(storeId, ymd); } catch (e) { Logger.log('totals notify lookup error: %s', errMsg_(e)); hit = { found: false, note: 'LOOKUP_ERROR' }; }
  var note = String(body.note == null ? '' : body.note).replace(/[\r\n]+/g, ' ').slice(0, 200);
  var r = totalsLogUpsert_({ storeId: storeId, ymd: ymd, source: source, receivedAt: receivedAt, hit: hit, note: note });
  if (!r || r.ok === false) return apiError_(r && r.code || 'SERVER_ERROR', r && r.error || 'log write failed');
  return { rpc: 1, result: { ok: true, action: r.action, status: r.status, store: storeId, date: ymd, receivedAt: r.receivedAt, pdfConfirmed: r.status === 'ready', fileName: r.fileName } };
}

/** 共用：驗 session、角色、店別、營業日。成功回 {session, gps, ymd, resolved, dated}；失敗回 {err}。 */
function totalsPageContext_(token, geo) {
  var session = loadSession_(token);
  if (!session) return { err: fail_('NO_SESSION') };
  var denied = denyUnlessHomeItem_(session, 'closing');      // Kitchen Manager 等沒有 closing 的角色在這裡被擋
  if (denied) return { err: denied };
  var resolved = totalsResolveStore_(geo);
  if (!resolved || resolved.ok === false) return { err: resolved };
  var dated = totalsResolveDate_(geo);
  if (!dated || dated.ok === false) return { err: dated };
  return { session: session, resolved: resolved, dated: dated, gps: resolved.gps, ymd: dated.date };
}

function totalsStatusOut_(ctx, st) {
  var ready = st.status === 'ready';
  return {
    ok: true, date: ctx.ymd, gps: totalsGpsPublic_(ctx.gps), testMode: !!ctx.resolved.testMode, testModeDate: !!ctx.dated.testModeDate,
    found: ready, fileName: ready ? (st.fileName || '') : '', logStatus: st.status || 'none',
    noticeAt: (st.status === 'received' || st.status === 'ready') ? (st.receivedAt || '') : '',
    source: ready ? (st.source || '') : ''   // v103：drive_scan＝Mac 沒有 ready 列、由 Drive 後備找到
  };
}

/**
 * v68：Totals Report 頁打開時的檢查。讀 Mac 紀錄（totals_report_log）；v103 起 Mac 沒有 ready 列時會用 Drive 後備（唯讀、60 秒節流）找今天的 PDF；不開 PDF。
 * geo = {lat, lng, accuracy}（測試模式另有 testToken／storeId／date）。成功：{ok:true, date, gps, found, fileName, logStatus, noticeAt}
 * found 只有在今天這店的狀態是 ready 才是 true（按鈕才會亮）。
 */
function checkTodayTotalsReport(token, geo) {
  try {
    var ctx = totalsPageContext_(token, geo);
    if (ctx.err) return ctx.err;
    var gps = ctx.gps;
    if (gps.status !== 'matched') {
      totalsLogGps_('checkTodayTotalsReport', ctx.session, gps, ctx.ymd, 'no-store');
      return totalsStatusOut_(ctx, { status: 'none' });
    }
    var st = { status: 'none' };
    var out;
    var freshV112 = !!(geo && geo.fresh === true);   // v112：頁面載入／回到前景／重新檢查 → 兩條路都查，Drive 略過「沒找到」的 60 秒快取
    var macErrV112 = false;
    try { st = totalsLogStatusFor_(gps.storeId, ctx.ymd, freshV112); out = totalsStatusOut_(ctx, st); }
    catch (e) {
      Logger.log('totals log read error: %s', errMsg_(e));
      if (!freshV112) return fail_('MAC_DB_READ_UNAVAILABLE');   // v90：Mac 連不上 → 清楚的錯誤（不退回試算表）
      macErrV112 = true;   // v112：Mac 讀不到 → 仍查 Drive；Drive 也沒有才回原本的錯誤
      st = { status: 'none' };
      var fbV112 = totalsDriveFallback_(gps.storeId, ctx.ymd, true);
      if (fbV112 && fbV112.found) st = { status: 'ready', fileName: fbV112.fileName || '', fileId: fbV112.fileId || '', source: 'drive_scan' };
      out = totalsStatusOut_(ctx, st);
    }
    if (freshV112 && macErrV112 && !out.found) return fail_('MAC_DB_READ_UNAVAILABLE');
    if (freshV112) { out.macOk = !macErrV112; out.fresh = true; }   // v112
    if (!out.found && !out.note) out.note = 'NOT_READY';
    totalsLogGps_('checkTodayTotalsReport', ctx.session, gps, ctx.ymd, 'status=' + out.logStatus);
    return out;
  } catch (err) {
    Logger.log('checkTodayTotalsReport error: %s', errMsg_(err));
    return fail_('SERVER_ERROR');
  }
}

/**
 * v68：掛住的請求（long-poll）。頁面開著、狀態還不是 ready 時呼叫；伺服器最多等 TOTALS_WAIT_MAX_MS，
 * 迴圈裡只看一個快取旗標（totalsFlagKey_），不讀 Drive、不讀 Sheet、不拿鎖。旗標由 totalsLogUpsert_ 在寫完那一列之後設定。
 * 進來時先讀一次紀錄（旗標被清掉、或有人直接改試算表時，最慢下一次重新掛住就會看到）。
 * geo 與 checkTodayTotalsReport 相同，另加 known = 頁面目前知道的狀態（'none' | 'received'）。
 * 狀態比 known 更前進（none→received、→ready）就立刻回傳；逾時回 {ok:true, found:false, timedOut:true}，頁面再掛一次新的。
 */
function waitTotalsReportReady(token, geo) {
  try {
    var ctx = totalsPageContext_(token, geo);
    if (ctx.err) return ctx.err;
    var gps = ctx.gps;
    if (gps.status !== 'matched') { var o0 = totalsStatusOut_(ctx, { status: 'none' }); o0.timedOut = false; return o0; }
    var known = totalsStatusRank_(String((geo && geo.known) || 'none').toLowerCase());
    var st = totalsLogStatusFor_(gps.storeId, ctx.ymd);
    if (st.status === 'ready' || totalsStatusRank_(st.status) > known) { var o1 = totalsStatusOut_(ctx, st); o1.timedOut = false; return o1; }
    var t0 = new Date().getTime(), guard = 0;
    while ((new Date().getTime() - t0) < TOTALS_WAIT_MAX_MS && guard < (TOTALS_WAIT_MAX_MS / TOTALS_WAIT_STEP_MS) + 5) {
      guard++;
      var f = totalsFlagRead_(gps.storeId, ctx.ymd);
      if (f && (f.s === 'ready' || totalsStatusRank_(f.s) > known)) {
        var o2 = totalsStatusOut_(ctx, { status: f.s, fileName: f.n || '', receivedAt: f.r || '' });
        o2.timedOut = false;
        return o2;
      }
      if (guard % 10 === 0) {   // v90：Email Bot 直接寫 Mac 時沒有旗標 → 每 10 秒再讀一次 Mac 紀錄
        try {
          var s2 = totalsLogStatusFor_(gps.storeId, ctx.ymd);
          if (s2.status === 'ready' || totalsStatusRank_(s2.status) > known) { var o4 = totalsStatusOut_(ctx, s2); o4.timedOut = false; return o4; }
        } catch (eR) {}
      }
      Utilities.sleep(TOTALS_WAIT_STEP_MS);
    }
    var o3 = totalsStatusOut_(ctx, st);
    o3.timedOut = true;
    return o3;
  } catch (err) {
    Logger.log('waitTotalsReportReady error: %s', errMsg_(err));
    if (/MAC_DB_/.test(errMsg_(err))) return fail_('MAC_DB_READ_UNAVAILABLE');   // v90
    return fail_('SERVER_ERROR');
  }
}

/**
 * Analyze the GPS store's today Totals PDF. Same extraction path as extractDrivePdf (native PDF text first, OCR.space
 * fallback) and the same result shape, plus fileId/fileName/storeId/date/gps. The store and the file are chosen here,
 * never by the client. Refuses if the report's own store/date contradicts the GPS store/today.
 */
function analyzeTodayTotalsReport(token, geo) {
  try {
    var session = loadSession_(token);
    if (!session) return fail_('NO_SESSION');
    var denied = denyUnlessHomeItem_(session, 'closing');
    if (denied) return denied;
    var reqOpts = {};
    if (geo && typeof geo === 'object') reqOpts = { engine: geo.engine, retry: geo.retry };
    var resolved = totalsResolveStore_(geo);
    if (!resolved || resolved.ok === false) return resolved;
    var dated = totalsResolveDate_(geo);
    if (!dated || dated.ok === false) return dated;
    var ymd = dated.date;
    var gps = resolved.gps;
    var base = { date: ymd, gps: totalsGpsPublic_(gps), testMode: !!resolved.testMode, testModeDate: !!dated.testModeDate };
    function bad_(code, msg) {
      var r = fail_(code, msg);
      r.date = base.date; r.gps = base.gps; r.fields = emptyPosOcrFields_(); r.status = msg; r.fileId = ''; r.method = '';
      return r;
    }
    if (gps.status !== 'matched') {
      totalsLogGps_('analyzeTodayTotalsReport', session, gps, ymd, 'refused');
      return bad_('NOT_AT_STORE', 'Not at a Wu Wei Din store; cannot analyze');
    }
    if (resolved.testMode && nightlyDateSubmitted_(gps.storeId, ymd)) {   // v69
      totalsLogGps_('analyzeTodayTotalsReport', session, gps, ymd, 'date-already-submitted');
      return bad_('DATE_ALREADY_SUBMITTED', '這家店這一天已送出報表，不能再分析');
    }
    var hit = totalsFindTodayReport_(gps.storeId, ymd);
    if (!hit.found) {
      totalsLogGps_('analyzeTodayTotalsReport', session, gps, ymd, 'no-file');
      return bad_('REPORT_NOT_FOUND', '還沒有 ' + gps.storeName + (ymd === totalsTodayYmd_() ? ' 今天（' + ymd + '）' : '（' + ymd + '）') + '的 Totals Report PDF');
    }
    var id = '';
    try { id = String(hit.file.getId()); } catch (e0) { id = ''; }
    var rec = extractDrivePdfFromFile_(id, reqOpts);
    if (rec && rec.ok) {
      var det = totalsDetectFromText_(rec.text);
      if (!rec.storeDetected && det.storeId) { rec.storeDetected = det.storeId; rec.storeDetectedName = det.storeName; rec.storeDetectNote = ''; }
      if (!rec.reportDate && det.date) { rec.reportDate = det.date; rec.reportDateNote = ''; }
      if (rec.storeDetected && rec.storeDetected !== gps.storeId) {
        totalsLogGps_('analyzeTodayTotalsReport', session, gps, ymd, 'report-store-mismatch=' + rec.storeDetected);
        return bad_('REPORT_STORE_MISMATCH', '報表內容是 ' + (rec.storeDetectedName || rec.storeDetected) + '，與定位到的 ' + gps.storeName + ' 不同，不採用');
      }
      if (rec.reportDate && rec.reportDate !== ymd) {
        totalsLogGps_('analyzeTodayTotalsReport', session, gps, ymd, 'report-date-mismatch=' + rec.reportDate);
        return bad_('REPORT_DATE_MISMATCH', '報表日期是 ' + rec.reportDate + '，不是' + (ymd === totalsTodayYmd_() ? '今天（' + ymd + '）' : ymd) + '，不採用');
      }
      writePosOcrCache_(id, rec);
    }
    var info = posOcrEngineInfo_(rec);
    totalsLogGps_('analyzeTodayTotalsReport', session, gps, ymd, 'file=' + hit.name + ' ok=' + !!(rec && rec.ok));
    return {
      ok: !!(rec && rec.ok),
      fields: (rec && rec.fields) || emptyPosOcrFields_(),
      status: (rec && rec.status) || '',
      text: '',
      fileId: id,
      fileName: hit.name,
      storeId: gps.storeId,
      storeName: gps.storeName,
      date: ymd,
      gps: base.gps,
      method: (rec && rec.method) || '',
      engine: info.engine,
      requestedEngine: info.requestedEngine,
      fallback: info.fallback,
      poor: info.poor,
      poorReasons: info.poorReasons,
      nextEngine: info.nextEngine,
      storeDetected: (rec && rec.storeDetected) || '',
      storeDetectedName: (rec && rec.storeDetectedName) || '',
      storeDetectNote: (rec && rec.storeDetectNote) || '',
      reportDate: (rec && rec.reportDate) || '',
      reportDateNote: (rec && rec.reportDateNote) || ''
    };
  } catch (err) {
    posOcrLogError_('analyzeTodayTotalsReport error', err);
    return {
      ok: false, fields: emptyPosOcrFields_(), status: posOcrCashierFailStatus_(err), text: '', fileId: '', method: '',
      storeDetected: '', storeDetectedName: '', storeDetectNote: '', reportDate: '', reportDateNote: ''
    };
  }
}

function submitNightlyClosing(token, payload) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return fail_('BUSY');
  var hook = null;
  try {
    var session = loadSession_(token);
    if (!session) return fail_('NO_SESSION');
    var denied = denyUnlessHomeItem_(session, 'closing');
    if (denied) return denied;

    payload = payload || {};
    var testLaneGot = nightlyClosingTestLane_(payload);
    if (testLaneGot && testLaneGot.ok === false) return testLaneGot;
    var store = findStore_(payload.storeId || payload.store);
    if (!store) return fail_('STORE_REQUIRED');
    if (testLaneGot && testLaneGot.testLane && !isDcTestStoreId_(store.id)) return fail_('TEST_STORE_NOT_ALLOWED');

    var dateStr = sanitizeDate_(payload.date);
    if (!dateStr) return fail_('DATE_REQUIRED');
    // v103（Todd 12/10 電話）：只能確認／送出「當天（America/Chicago）」的 Totals Report；過去或未來日期一律拒絕（測試模式也一樣）。
    if (dateStr !== totalsTodayYmd_()) return fail_('DATE_NOT_TODAY');
    // v69：測試模式不能對「這家店這一天已經送出過」的日期再送（伺服端擋，前端繞不過）
    if (testLaneGot && testLaneGot.testLane && nightlyDateSubmitted_(store, dateStr)) return fail_('DATE_ALREADY_SUBMITTED');

    var actualGot = nightlyRequireMoney_(payload.actualCash, 'Actual counted cash');
    if (actualGot.error) return fail_('BAD_REQUEST', actualGot.error);
    var parsed = { actualCash: actualGot.value };
    var countGot = nightlyRequireInt_(payload.serverCount, '服務生人數', 1, NIGHTLY_CLOSING_MAX_SERVERS);
    if (countGot.error) return fail_('BAD_REQUEST', countGot.error);
    parsed.serverCount = countGot.value;

    var notes = String(payload.notes == null ? '' : payload.notes).trim();
    var posPhotoUrl = String(payload.posPhotoUrl || '').trim();
    var drivePdfId = nightlyDriveFileId_(payload.drivePdfFileId || payload.posPdfFileId || '');
    // v32j: a POS photo (saved to Drive by uploadNightlyClosingFile, read by OCR.space)
    // OR a Drive PDF satisfies the report requirement.
    var photoFileId = nightlyDriveFileId_(payload.posPhotoFileId || posPhotoUrl);
    if (!drivePdfId && !photoFileId) return fail_('BAD_REQUEST', '請先拍結帳報表或選取 PDF');

    var serversIn = payload.servers;
    if (typeof serversIn === 'string') {
      try { serversIn = JSON.parse(serversIn); } catch (e0) { serversIn = null; }
    }
    if (!serversIn || !serversIn.length) return fail_('BAD_REQUEST', '請填寫服務生姓名');
    if (serversIn.length !== parsed.serverCount) {
      return fail_('BAD_REQUEST', '服務生列數須與人數一致');
    }
    var names = [];
    for (var s = 0; s < serversIn.length; s++) {
      var sv = serversIn[s] || {};
      var nm = String(sv.name == null ? '' : sv.name).trim();
      if (!nm || nm === PENDING) return fail_('BAD_REQUEST', '請填寫第 ' + (s + 1) + ' 位服務生姓名');
      names.push(nm);
    }
    var uploaderSig = nightlyRequireUploaderSignatureUrl_(payload);
    if (uploaderSig.error) return fail_('BAD_REQUEST', uploaderSig.error);
    var uploaderSigUrl = uploaderSig.url;

    var ocr = getOrRefreshPosOcr_(photoFileId || drivePdfId);
    var editable = {
      netSales: nightlyClientOrOcrMoney_(payload.netSales, ocr.fields.netSales, 'Net Sales', true),
      taxAmount: nightlyClientOrOcrMoney_(payload.taxAmount, ocr.fields.taxAmount, 'Total Tax', true),
      discountAmount: nightlyClientOrOcrMoney_(payload.discountAmount, ocr.fields.discountAmount, 'Order Discount', true),
      expectedCash: nightlyClientOrOcrMoney_((payload.drawerCash != null) ? payload.drawerCash : payload.expectedCash, ocr.fields.expectedCash, 'Cash Net Income', true),
      ccBatchTotal: nightlyClientOrOcrMoney_(payload.ccBatchTotal, ocr.fields.ccBatchTotal, 'Credit Sales'),
      cashTips: nightlyClientOrOcrMoney_(payload.cashTips, ocr.fields.cashTips, 'Cash Tips'),
      ccTips: nightlyClientOrOcrMoney_(payload.ccTips, ocr.fields.ccTips, 'Credit Tips'),
      ccTipsPos: nightlyClientOrOcrMoney_(payload.ccTipsPos, ocr.fields.ccTipsPos, 'POS&Other'),
      ccTipsOnline: nightlyClientOrOcrMoney_(payload.ccTipsOnline, ocr.fields.ccTipsOnline, 'Online Order'),
      voidCount: nightlyClientOrOcrInt_(payload.voidCount, ocr.fields.voidCount, '# of Voided Orders', 0, 9999),
      voidAmount: nightlyClientOrOcrMoney_(payload.voidAmount, ocr.fields.voidAmount, 'Voided Order Amount'),
      // v69：Number of Void／Total Void 鎖定＝只採 PDF 辨識值，前端送來的（可能被改過的）值一律忽略；PDF 沒有 → 待補（不擋送出）
      voidItemCount: nightlyOcrOnly_(ocr.fields.voidItemCount),
      voidItemAmount: nightlyOcrOnly_(ocr.fields.voidItemAmount)
    };
    var ek;
    for (ek in editable) {
      if (editable[ek].error) return fail_('BAD_REQUEST', editable[ek].error);
      parsed[ek] = editable[ek].value;
    }
    // v69：POS&Other／Online Order 任一格有值 → Credit Tips 由伺服端相加（前端送的 ccTips 不採信）；都沒有（舊報表）→ 維持原本的 Credit Tips
    var ccSplitSrv = nightlyCreditTipsFromSplit_(parsed.ccTipsPos, parsed.ccTipsOnline);
    if (ccSplitSrv != null) {
      parsed.ccTips = ccSplitSrv;
      var ccOcrV = ocr.fields.ccTips;
      editable.ccTips = { value: ccSplitSrv, source: (ccOcrV != null && nightlySameMoney_(ccSplitSrv, ccOcrV)) ? 'ocr' : (ccOcrV == null ? 'typed' : 'edited') };
    }
    // v69：Cash Tips 2 只能手動填（不讀 PDF、不從 OCR 帶）、可空白、不計入小費合計
    var ct2Got = nightlyOptionalMoneyOrPending_(payload.cashTips2, 'Cash Tips 2');
    if (ct2Got.error) return fail_('BAD_REQUEST', ct2Got.error);
    parsed.cashTips2 = ct2Got.pending ? null : ct2Got.value;

    var figures = computeNightlyClosingFigures_(parsed);
    var ocrStatus = buildPosOcrSubmitStatus_(ocr, editable);
    if (ENABLE_TEST_PHOTO_PICKER && nightlyTruthy_(payload.testPhoto)) {
      notes = nightlyPrefixTestNote_(notes);
      ocrStatus = nightlyAppendTestPhotoStatus_(ocrStatus);
    }
    if (testLaneGot && testLaneGot.testLane) {
      notes = nightlyPrefixTestNote_(notes);
      ocrStatus = nightlyAppendTestModeStatus_(ocrStatus);
    }
    var shareGot = validateNightlyClosingShares_(figures.net, serversIn);
    if (shareGot.error) return fail_('BAD_REQUEST', shareGot.error);
    figures.perPerson = shareGot.perPerson;
    var shareDetail = shareGot.detail || formatNightlyShareDetail_(shareGot.shares);
    var openingLink = findOpeningCheckLinkForNightly_(store, dateStr);
    var roleRaw = sessionRoleV54_(session);
    var submittedAt = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
    var submissionId = Utilities.getUuid();
    var valuesByName = nightlyClosingValuesByName_({
      submission_id: submissionId,
      '送出時間': submittedAt,
      '店名': store.shortName || store.name,
      '日期': dateStr,
      '檢查人': String(session.display_name || '').trim(),
      '登入帳號': String(session.account_id || '').trim(),
      '角色': roleLabel_(roleRaw),
      'Net Sales': nightlySheetPendingOrNumber_(figures.netSales),
      'Total Tax': nightlySheetPendingOrNumber_(figures.taxAmount),
      'Order Discount': nightlySheetPendingOrNumber_(figures.discountAmount),
      'Cash Net Income': nightlySheetPendingOrNumber_(figures.expectedCash),
      '實點現金': figures.actualCash,
      'Credit Sales': nightlySheetPendingOrNumber_(figures.ccBatchTotal),
      '現金溢短': nightlySheetPendingOrNumber_(figures.overShort),
      '異常備註': notes,
      'Cash Tips': nightlySheetPendingOrNumber_(figures.cashTips),
      'Credit Tips': nightlySheetPendingOrNumber_(figures.ccTips),
      'POS&Other': (figures.ccTipsPos == null ? '' : figures.ccTipsPos),
      'Online Order': (figures.ccTipsOnline == null ? '' : figures.ccTipsOnline),
      'Cash Tips 2': (figures.cashTips2 == null ? '' : figures.cashTips2),
      'Tips': nightlySheetPendingOrNumber_(figures.total),
      '支援員工10%': nightlySheetPendingOrNumber_(figures.support),
      '信用卡手續費4%': nightlySheetPendingOrNumber_(figures.fee),
      '小費淨額': nightlySheetPendingOrNumber_(figures.net),
      '服務生人數': figures.serverCount,
      '每人金額': nightlySheetPendingOrNumber_(figures.perPerson),
      '服務生姓名': names.join('／'),
      '# of Voided Orders': nightlySheetPendingOrNumber_(figures.voidCount),
      'Voided Order Amount': nightlySheetPendingOrNumber_(figures.voidAmount),
      '# of Voided Items': nightlySheetPendingOrNumber_(figures.voidItemCount),
      'Voided Item Amount': nightlySheetPendingOrNumber_(figures.voidItemAmount),
      'POS照片': posPhotoUrl,
      '對應開店檢查': openingLink,
      'POS辨識狀態': ocrStatus,
      '服務生分潤明細': shareDetail,
      '上傳人簽名': uploaderSigUrl
    });

    // v86：nightly_closing＋server_tips 只寫 Mac Postgres，同一個交易（分潤列和報表一起成功或一起不存），列號接續試算表。連不上 → 失敗、什麼都不存、不送通知。
    var sheetHeaders = DAILY_PG_CLOSING_HEADERS.slice();
    nightlyAssignDrawerCashValue_(valuesByName, sheetHeaders, figures.expectedCash);
    var row = nightlyClosingBuildRow_(sheetHeaders, valuesByName);
    var tipObjs = buildServerTipsRecords_({ date: dateStr, storeName: store.shortName || store.name, shares: shareGot.shares,
      submissionId: submissionId, submittedAt: submittedAt, uploader: nightlyUploaderSignerName_(session) })
      .map(function (rec) { return dailyRowObject_(SERVER_TIPS_HEADERS, serverTipsBuildRow_(SERVER_TIPS_HEADERS, rec)); });
    var put = dailyPgSubmit_('closing', dailyRowObject_(sheetHeaders, row), tipObjs);
    if (!put.ok) return dailyFail_(put.r, 'write');
    var sheetRow = put.rowNo;
    var reportKey = 'nightly:' + (sheetRow || '') + ':' + submittedAt;
    hook = {
      store: store.shortName || store.name,
      storeLabel: dailyCheckStoreLabel_(store),
      date: dateStr,
      checker: String(session.display_name || '').trim(),
      checkTime: '',
      submittedAt: submittedAt,
      reportKey: reportKey,
      sheetRow: sheetRow,
      role: roleRaw,
      dailyStorage: true, dailySubmissionId: submissionId, dailyAppVersion: APP_VERSION,   // v86
      message: buildNightlyClosingMessage_(store, dateStr, figures, String(session.display_name || '').trim())
    };
    var tipsResult = { ok: true, rows: put.tipsRows };   // v86：分潤列已和報表在同一個交易寫進 Postgres server_tips
    var result = {
      ok: true,
      submission_id: submissionId,
      row: sheetRow,
      sheetRow: sheetRow,
      storage: 'postgres', appVersion: APP_VERSION,   // v86
      reportKey: reportKey,
      figures: figures,
      openingLink: openingLink,
      serverTipsOk: !!(tipsResult && tipsResult.ok),
      serverTipsRows: tipsResult && tipsResult.rows ? tipsResult.rows : 0
    };
    if (!tipsResult || !tipsResult.ok) {
      result.warning = (tipsResult && tipsResult.warning) || SERVER_TIPS_WRITE_WARNING;
    }
    try {
      var rosterAdd = appendManualServersToRoster_(store, dateStr, names);
      result.rosterAdded = (rosterAdd && rosterAdd.rosterAdded) ? rosterAdd.rosterAdded : [];
      result.rosterDailyAdded = (rosterAdd && rosterAdd.dailyAdded) ? rosterAdd.dailyAdded : [];
    } catch (rosterErr) {
      Logger.log('appendManualServersToRoster_ failed: %s', errMsg_(rosterErr));
    }
    return result;
  } catch (err) {
    Logger.log('submitNightlyClosing error: %s', errMsg_(err));
    return fail_('SERVER_ERROR', errMsg_(err));
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
    if (hook) {
      try { sendNightlyClosingWebhooks_(hook); } catch (hookErr) {
        Logger.log('submitNightlyClosing webhooks failed: %s', errMsg_(hookErr));
      }
    }
  }
}

function nightlyAuditTriggerCacheKey_(reportKey) {
  return 'wwd_nightly_aud_trig_' + sha256Hex_(String(reportKey || ''));
}

function nightlyDailyTriggerCacheKey_(reportKey) {
  return 'wwd_nightly_dly_trig_' + sha256Hex_(String(reportKey || ''));
}

/**
 * Nightly Closing 專用薄封裝：對既有 Audit Bot／Daily Check 網址送出
 * type=nightly_closing_submit。不修改 sendAuditRequestWebhook_ 與 sendDailyCheckWebhook_。
 * 冷卻鍵與開店檢查分開。失敗只記 log，不影響送出。
 */
function sendNightlyClosingWebhooks_(payload) {
  try { sendNightlyClosingAuditWebhook_(payload); } catch (e1) {
    Logger.log('sendNightlyClosingAuditWebhook_ failed: %s', errMsg_(e1));
  }
  try { sendNightlyClosingDailyWebhook_(payload); } catch (e2) {
    Logger.log('sendNightlyClosingDailyWebhook_ failed: %s', errMsg_(e2));
  }
}

function sendNightlyClosingAuditWebhook_(rec) {
  rec = rec || {};
  try {
    var url = getProp_(AUDIT_BOT_WEBHOOK_URL_PROP);
    if (!url) {
      Logger.log('sendNightlyClosingAuditWebhook_: webhook 未設定');
      return { ok: false, reason: 'webhook 未設定' };
    }
    var hookKey = getProp_(AUDIT_BOT_WEBHOOK_KEY_PROP);
    var reportKey = rec.reportKey || ('nightly:' + (rec.sheetRow || '') + ':' + (rec.submittedAt || ''));
    var cache = null;
    try { cache = CacheService.getScriptCache(); } catch (e0) { cache = null; }
    var ck = nightlyAuditTriggerCacheKey_(reportKey);
    if (cache) {
      try {
        if (cache.get(ck)) {
          return { ok: true, triggered: false, cooldown: true, reportKey: reportKey, row: rec.sheetRow };
        }
      } catch (e1) {}
    }
    var body = {
      type: 'nightly_closing_submit',
      store: rec.store,
      date: rec.date,
      checker: rec.checker,
      check_time: rec.checkTime,
      submitted_at: rec.submittedAt,
      reportKey: reportKey,
      row: rec.sheetRow,
      key: hookKey
    };
    if (rec.dailyStorage) { body.submission_id = String(rec.dailySubmissionId || ''); body.app_version = String(rec.dailyAppVersion || ''); body.storage = 'postgres'; }   // v86
    var resp = UrlFetchApp.fetch(url, {
      method: 'post',
      contentType: 'application/json',
      headers: {
        'Authorization': 'Bearer ' + hookKey,
        'Accept': 'application/json'
      },
      payload: JSON.stringify(body),
      muteHttpExceptions: true
    });
    var code = resp.getResponseCode();
    if (code < 200 || code >= 300) {
      Logger.log('sendNightlyClosingAuditWebhook_: webhook 回應 %s', code);
      return { ok: false, reason: 'webhook 回應 ' + code, reportKey: reportKey, row: rec.sheetRow };
    }
    if (cache) {
      try { cache.put(ck, '1', AUDIT_TRIGGER_COOLDOWN_SECONDS); } catch (e2) {}
    }
    return { ok: true, triggered: true, reportKey: reportKey, row: rec.sheetRow };
  } catch (err) {
    Logger.log('sendNightlyClosingAuditWebhook_ error: %s', errMsg_(err));
    return { ok: false, reason: errMsg_(err) };
  }
}

function sendNightlyClosingDailyWebhook_(payload) {
  payload = payload || {};
  try {
    var url = getProp_(DAILY_CHECK_WEBHOOK_URL_PROP);
    if (!url) {
      Logger.log('sendNightlyClosingDailyWebhook_: webhook 未設定');
      return { ok: false, skipped: 'no_url' };
    }
    var hookKey = getProp_(DAILY_CHECK_WEBHOOK_KEY_PROP);
    var reportKey = payload.reportKey || ('nightly:' + (payload.sheetRow || payload.row || '') + ':' + (payload.submittedAt || payload.time || ''));
    var cache = null;
    try { cache = CacheService.getScriptCache(); } catch (e0) { cache = null; }
    var ck = nightlyDailyTriggerCacheKey_(reportKey);
    if (cache) {
      try {
        if (cache.get(ck)) {
          return { ok: true, triggered: false, cooldown: true, reportKey: reportKey, row: payload.sheetRow || payload.row };
        }
      } catch (e1) {}
    }
    var submittedAt = String(payload.submittedAt || payload.time || '').trim();
    var body = {
      type: 'nightly_closing_submit',
      store: String(payload.storeLabel || payload.store || '').trim(),
      checker: payload.checker || '',
      time: submittedAt,
      date: payload.date || '',
      check_time: payload.checkTime || payload.check_time || '',
      row: payload.sheetRow || payload.row || '',
      reportKey: reportKey,
      role: payload.role || '',
      message: payload.message || ''
    };
    if (payload.dailyStorage) { body.submission_id = String(payload.dailySubmissionId || ''); body.app_version = String(payload.dailyAppVersion || ''); body.storage = 'postgres'; }   // v86
    var resp = UrlFetchApp.fetch(url, {
      method: 'post',
      contentType: 'application/json',
      headers: {
        'Authorization': 'Bearer ' + hookKey,
        'Accept': 'application/json'
      },
      payload: JSON.stringify(body),
      muteHttpExceptions: true
    });
    var code = resp.getResponseCode();
    if (code < 200 || code >= 300) {
      Logger.log('sendNightlyClosingDailyWebhook_: webhook 回應 %s', code);
      return { ok: false, reason: 'webhook 回應 ' + code, reportKey: reportKey, row: body.row };
    }
    if (cache) {
      try { cache.put(ck, '1', DAILY_CHECK_WEBHOOK_COOLDOWN_SECONDS); } catch (e2) {}
    }
    return { ok: true, triggered: true, reportKey: reportKey, row: body.row };
  } catch (err) {
    Logger.log('sendNightlyClosingDailyWebhook_ error: %s', errMsg_(err));
    return { ok: false, reason: errMsg_(err) };
  }
}

var POS_OCR_CACHE_TTL_SECONDS = 21600;

function nightlyDriveFileId_(v) {
  var s = String(v || '').trim();
  if (!s || s === PENDING) return '';
  if (/^[A-Za-z0-9_-]{20,}$/.test(s) && s.indexOf('http') !== 0) return s;
  var m = s.match(/\/d\/([A-Za-z0-9_-]+)/) || s.match(/[?&]id=([A-Za-z0-9_-]+)/);
  return m ? m[1] : '';
}

function posOcrCacheKey_(fileId) {
  return 'wwd_pos_ocr_' + String(fileId || '');
}

function emptyPosOcrFields_() {
  return {
    netSales: null,
    taxAmount: null,
    discountAmount: null,
    expectedCash: null,
    ccBatchTotal: null,
    cashTips: null,
    ccTips: null,
    ccTipsPos: null,
    ccTipsOnline: null,
    voidCount: null,
    voidAmount: null,
    voidItemCount: null,
    voidItemAmount: null
  };
}

function posOcrFieldSpecs_() {
  return [
    { key: 'netSales', label: 'Net Sales', locked: false },
    { key: 'taxAmount', label: 'Total Tax', locked: false },
    { key: 'discountAmount', label: 'Order Discount', locked: false },
    { key: 'expectedCash', label: 'Cash Net Income', locked: false },
    { key: 'ccBatchTotal', label: 'Credit Sales', locked: false },
    { key: 'cashTips', label: 'Cash Tips', locked: false },
    { key: 'ccTips', label: 'Credit Tips', locked: false },
    { key: 'ccTipsPos', label: 'POS&Other', locked: false },
    { key: 'ccTipsOnline', label: 'Online Order', locked: false },
    { key: 'voidCount', label: '# of Voided Orders', locked: false },
    { key: 'voidAmount', label: 'Voided Order Amount', locked: false },
    { key: 'voidItemCount', label: 'Number of Void', locked: true },
    { key: 'voidItemAmount', label: 'Total Void', locked: true }
  ];
}

function posOcrRateLimitCashierMsg_() {
  return '辨識次數暫時用完，請稍後再重新上傳照片；相關欄位先為待補。';
}

function posOcrGenericFailCashierMsg_() {
  return '照片辨識未完成，相關欄位先為待補，可稍後重新上傳。';
}

function isPosOcrRateLimitError_(err) {
  var s = errMsg_(err);
  if (!s) s = String(err == null ? '' : err);
  s = String(s || '');
  var lower = s.toLowerCase();
  if (/user\s*rate\s*limit\s*exceeded/i.test(s)) return true;
  if (/rate\s*limit\s*exceeded/i.test(s)) return true;
  if (lower.indexOf('userratelimitexceeded') >= 0) return true;
  if (lower.indexOf('ratelimitexceeded') >= 0) return true;
  if (/\b429\b/.test(s)) return true;
  if (/\b403\b/.test(s) && /quota|rate\s*limit|limit\s*exceeded/i.test(s)) return true;
  if (/(quota|rate).{0,40}exceeded|exceeded.{0,40}(quota|rate)/i.test(s) && /ocr|drive|insert|403|429|limit/i.test(s)) return true;
  return false;
}

function posOcrCashierFailStatus_(err) {
  if (isPosOcrRateLimitError_(err)) return posOcrRateLimitCashierMsg_();
  var reason = String(err == null ? '' : (typeof err === 'string' ? err : errMsg_(err) || '')).trim();
  if (reason === '無照片') return '無照片';
  if (reason.indexOf('OCR未啟用') === 0) return reason;
  return posOcrGenericFailCashierMsg_();
}

function posOcrLogError_(where, err) {
  try {
    var msg = errMsg_(err);
    Logger.log('%s: %s', where, msg);
    if (typeof console !== 'undefined' && console.log) console.log(String(where || 'POS OCR') + ': ' + msg);
  } catch (e0) {}
}

/** v32i: no longer used by the photo path (OCR.space replaced Drive OCR for photos); kept for tests/rollback. */
function posOcrInsertWithRetry_(blob, opts) {
  opts = opts || {};
  var insertFn = opts.insertFn || function(resource, media, params) {
    return Drive.Files.insert(resource, media, params);
  };
  var sleepFn = opts.sleepFn || function(ms) { Utilities.sleep(ms); };
  var uuidFn = opts.uuidFn || function() { return Utilities.getUuid(); };
  var delays = opts.delays || [3000, 6000];
  var lastErr = null;
  var attempt = 0;
  var maxAttempts = 1 + delays.length;
  while (attempt < maxAttempts) {
    try {
      var inserted = insertFn({ title: 'wwd-pos-ocr-tmp-' + uuidFn() }, blob, { ocr: true, ocrLanguage: 'en' });
      return { ok: true, inserted: inserted, attempts: attempt + 1 };
    } catch (err) {
      lastErr = err;
      posOcrLogError_('posOcrInsertWithRetry_ attempt ' + (attempt + 1) + '/' + maxAttempts, err);
      if (!isPosOcrRateLimitError_(err) || attempt >= delays.length) {
        return { ok: false, error: err, attempts: attempt + 1 };
      }
      try { sleepFn(delays[attempt]); } catch (eSleep) {}
      attempt++;
    }
  }
  return { ok: false, error: lastErr, attempts: attempt };
}

function posOcrStatusOf_(fields, ocrOk, err) {
  if (!ocrOk) {
    return posOcrCashierFailStatus_(err);
  }
  var missing = [];
  var specs = posOcrFieldSpecs_();
  for (var i = 0; i < specs.length; i++) {
    if (fields[specs[i].key] == null) missing.push(specs[i].label);
  }
  if (!missing.length) return '完成';
  return '待補：' + missing.join('、');
}

function nightlySameMoney_(a, b) {
  if (a == null && b == null) return true;
  if (a == null || b == null) return false;
  return nightlyMoney2_(a) === nightlyMoney2_(b);
}

function nightlyClientOrOcrMoney_(raw, ocrVal, label, allowNegative) {
  var got = nightlyOptionalMoneyOrPending_(raw, label, allowNegative);
  if (got.error) return got;
  if (got.pending) {
    return { value: ocrVal, source: (ocrVal == null ? 'pending' : 'ocr') };
  }
  return { value: got.value, source: (ocrVal != null && nightlySameMoney_(got.value, ocrVal)) ? 'ocr' : (ocrVal == null ? 'typed' : 'edited') };
}

/** v69：鎖定欄位（posOcrFieldSpecs_ 的 locked:true）只採 OCR 值；沒有就是 pending。 */
function nightlyOcrOnly_(ocrVal) {
  return { value: (ocrVal == null || ocrVal === '' ? null : ocrVal), source: (ocrVal == null || ocrVal === '' ? 'pending' : 'ocr') };
}

function nightlyClientOrOcrInt_(raw, ocrVal, label, min, max) {
  var got = nightlyOptionalIntOrPending_(raw, label, min, max);
  if (got.error) return got;
  if (got.pending) {
    return { value: ocrVal, source: (ocrVal == null ? 'pending' : 'ocr') };
  }
  return { value: got.value, source: (ocrVal != null && Number(got.value) === Number(ocrVal)) ? 'ocr' : (ocrVal == null ? 'typed' : 'edited') };
}

function buildPosOcrSubmitStatus_(ocr, sources) {
  sources = sources || {};
  var fields = (ocr && ocr.fields) || emptyPosOcrFields_();
  var specs = posOcrFieldSpecs_();
  var filled = [];
  var edited = [];
  var typed = [];
  var pending = [];
  for (var i = 0; i < specs.length; i++) {
    var spec = specs[i];
    var src = sources[spec.key] && sources[spec.key].source;
    if (spec.locked) {
      if (fields[spec.key] == null) pending.push(spec.label);
      else filled.push(spec.label);
      continue;
    }
    if (src === 'edited') edited.push(spec.label);
    else if (src === 'typed') typed.push(spec.label);
    else if (src === 'ocr' || (fields[spec.key] != null && src !== 'pending')) filled.push(spec.label);
    else pending.push(spec.label);
  }
  var parts = [];
  if (!ocr || !ocr.ok) parts.push(ocr && ocr.status ? ocr.status : '辨識失敗');
  else if (pending.length) parts.push('待補：' + pending.join('、'));
  else parts.push('完成');
  if (filled.length) parts.push('OCR填入：' + filled.join('、'));
  if (edited.length) parts.push('自行更正：' + edited.join('、'));
  if (typed.length) parts.push('自行填寫：' + typed.join('、'));
  return parts.join('｜');
}

function writePosOcrCache_(fileId, rec) {
  if (!fileId || !rec || !rec.ok) return;
  try {
    // Fields and status only. Never persist PDF bytes or extracted text.
    var slim = { ok: rec.ok, fields: rec.fields, status: rec.status, method: rec.method || '', storeDetected: rec.storeDetected || '', storeDetectedName: rec.storeDetectedName || '', storeDetectNote: rec.storeDetectNote || '', reportDate: rec.reportDate || '', reportDateNote: rec.reportDateNote || '' };
    CacheService.getScriptCache().put(posOcrCacheKey_(fileId), JSON.stringify(slim), POS_OCR_CACHE_TTL_SECONDS);
  } catch (e) {}
}

function readPosOcrCache_(fileId) {
  if (!fileId) return null;
  try {
    var raw = CacheService.getScriptCache().get(posOcrCacheKey_(fileId));
    if (!raw) return null;
    var rec = JSON.parse(raw);
    if (rec && rec.ok && rec.fields) return rec;
  } catch (e) {}
  return null;
}

function getOrRefreshPosOcr_(fileId) {
  if (!fileId) {
    return { ok: false, fields: emptyPosOcrFields_(), status: '無照片' };
  }
  var cached = readPosOcrCache_(fileId);
  if (cached) return cached;
  var rec;
  var mime = '';
  try {
    mime = String(DriveApp.getFileById(fileId).getMimeType() || '').trim().toLowerCase();
  } catch (eMime) {
    mime = '';
  }
  // Drive PDFs: native in-memory parse (OCR only if native fails). Never
  // re-run Drive OCR as the first choice — that path creates a temp Doc and
  // can overwrite correct client-filled numbers when a field is still 待補.
  if (mime === 'application/pdf') rec = extractDrivePdfFromFile_(fileId);
  else rec = ocrPosReportFromFile_(fileId);
  writePosOcrCache_(fileId, rec);
  return rec;
}

/**
 * 上傳 POS 報表照片後由前端呼叫。v33c 起以 OCR.space 引擎 2 讀取 MenuSifu 結帳數字（只送一次）；
 * photo.engine === 3（上一次不完整後的重拍）改用引擎 3，失敗自動改回引擎 2。
 * 不採信前端送來的四個唯讀欄位值。
 */
function readPosReport(token, photo) {
  try {
    var session = loadSession_(token);
    if (!session) return fail_('NO_SESSION');
    var denied = denyUnlessHomeItem_(session, 'closing');
    if (denied) return denied;
    photo = parseMeta_(photo);
    var fileId = nightlyDriveFileId_(photo.fileId || photo.id || photo.url || photo);
    if (!fileId) return fail_('BAD_REQUEST', '請先上傳 POS 報表照片');
    var rec = ocrPosReportFromFile_(fileId, { engine: photo && photo.engine, retry: photo && photo.retry });
    writePosOcrCache_(fileId, rec);
    var info = posOcrEngineInfo_(rec);
    return {
      ok: rec.ok,
      fields: rec.fields,
      status: rec.status,
      fileId: fileId,
      engine: info.engine,
      requestedEngine: info.requestedEngine,
      fallback: info.fallback,
      poor: info.poor,
      poorReasons: info.poorReasons,
      nextEngine: info.nextEngine
    };
  } catch (err) {
    posOcrLogError_('readPosReport error', err);
    return {
      ok: false,
      fields: emptyPosOcrFields_(),
      status: posOcrStatusOf_(emptyPosOcrFields_(), false, err),
      fileId: ''
    };
  }
}

function posNormalizeImageBlob_(blob, fallbackName) {
  if (!blob) return blob;
  var mime = String(blob.getContentType() || '').trim().toLowerCase();
  if (mime.indexOf('google-apps') >= 0) {
    mime = '';
    if (blob.setContentType) {
      try { blob.setContentType('image/jpeg'); } catch (e0) {}
    }
  }
  if (mime === 'image/jpeg' || mime === 'image/jpg' || mime === 'image/png') {
    if (mime === 'image/jpg' && blob.setContentType) blob.setContentType('image/jpeg');
    return blob;
  }
  try {
    return blob.getAs('image/jpeg');
  } catch (e) {
    Logger.log('posNormalizeImageBlob_ getAs failed: %s', errMsg_(e));
    try {
      var bytes = blob.getBytes();
      return Utilities.newBlob(bytes, 'image/jpeg', fallbackName || 'photo.jpg');
    } catch (e2) {
      Logger.log('posNormalizeImageBlob_ raw fallback failed: %s', errMsg_(e2));
      if (blob.setContentType) {
        try { blob.setContentType('image/jpeg'); } catch (e3) {}
      }
      return blob;
    }
  }
}

function posOcrImageBlob_(src) {
  var blob = src.getBlob();
  return posNormalizeImageBlob_(blob, 'photo.jpg');
}


function nightlyOcrDebugPreview_(rawText) {
  var s = String(rawText || '');
  if (s.length > 5000) s = s.slice(0, 5000) + '\n…';
  return s;
}

function nightlyLogOcrText_(rawText) {
  try {
    var preview = nightlyOcrDebugPreview_(rawText);
    Logger.log('POS OCR text (%s chars): %s', String(rawText || '').length, preview);
    if (typeof console !== 'undefined' && console.log) {
      console.log('POS OCR text (' + String(rawText || '').length + ' chars): ' + preview);
    }
  } catch (eLog) {}
}

/* ===== v32i: OCR.space photo OCR (POS / Totals Report photos only) ===== */
var OCRSPACE_ENDPOINT = 'https://api.ocr.space/parse/image';
/**
 * 公開共用測試金鑰（每個 IP 每天約 500 次、檔案 1 MB）。正式金鑰不用改程式：
 * Apps Script 編輯器 → 專案設定 → 指令碼屬性 → 新增 OCRSPACE_API_KEY = <金鑰>。
 */
var OCRSPACE_DEMO_KEY = 'helloworld';
/**
 * v33c（比照外購收據 App r9）：OCR.space 已把引擎 1 退役（送引擎 1 其實由引擎 2 處理），
 * v32i–v33b 的「引擎 1＋引擎 2 比對」等於引擎 2 讀兩次，沒有意義，所以改成：
 *  - 平常每張照片／每個 PDF 只送引擎 2 一次（OCRSPACE_ENGINE_PRIMARY）。
 *  - 結果不完整（見 posOcrPoorReasons_）時，畫面提示「再拍一次會改用加強辨識（引擎 3）」，
 *    下一次「重拍」／重新選 Drive 檔才送引擎 3（OCRSPACE_ENGINE_RETRY，較慢約 5–20 秒）。
 *  - 引擎 3 失敗（錯誤、忙碌、逾時、讀不到字、每月次數用完 E58x／429）時自動改送引擎 2，回傳 fallback。
 *  - 注意：引擎 3 的免費額度每月只有 1,000 次，而且與外購收據 App（Outside Receipt Scanner）
 *    共用同一把 OCR.space 金鑰的額度（兩個 App 的 OCRSPACE_API_KEY 是同一把）。
 */
var OCRSPACE_ENGINE_PRIMARY = 2;
var OCRSPACE_ENGINE_RETRY = 3;
/** v32i–v33b 是 [1, 2]（平行送兩次再逐欄比對）；v33c 起正常流程只送引擎 2。自我測試另外可送 2＋3。 */
var OCRSPACE_ENGINES = [2];
var OCRSPACE_LANGUAGE = 'eng';
/** 前端已壓到 1,000,000 bytes 以下；伺服端再擋一次，不送超過的檔。 */
var OCRSPACE_MAX_BYTES = 1000000;
/**
 * isTable=true 會把 MenuSifu 付款區多欄合成一行，2026-11-22 本機實測 Credit Sales
 * 被讀成 Cash 的 $798.88（錯）；isTable=false 11/11 欄全對。要改回 true 只改這行。
 */
var OCRSPACE_IS_TABLE = false;
/** ?selftest=ocr&t=<token> 線上自我測試（唯讀，不寫任何工作表）。 */
var OCR_SELFTEST_TOKEN = 'cS25QWmVm8GbqrluEECxjKL2';
/** _selftest daily-check OCR / selftest-totals-report-v31f-q92.jpg（MenuSifu Totals Report，724,675 bytes）。 */
var OCR_SELFTEST_FILE_ID = '11_G4-DBJcv9e3rWj00-KJTQkFPaoLROK';

function ocrSpaceApiKey_() {
  try {
    var k = PropertiesService.getScriptProperties().getProperty('OCRSPACE_API_KEY');
    if (k && String(k).trim()) return { key: String(k).trim(), source: 'script-property' };
  } catch (e) {}
  return { key: OCRSPACE_DEMO_KEY, source: 'demo-helloworld' };
}

function ocrSpaceRequest_(b64, mime, engine, apiKey, isTable) {
  var payload = {
    apikey: apiKey,
    language: OCRSPACE_LANGUAGE,
    isTable: isTable ? 'true' : 'false',
    scale: 'true',
    OCREngine: String(engine),
    base64Image: 'data:' + mime + ';base64,' + b64
  };
  // v33c: Drive PDF fallback sends the PDF itself; OCR.space needs filetype=PDF for a base64 PDF.
  if (mime === 'application/pdf') payload.filetype = 'PDF';
  return {
    url: OCRSPACE_ENDPOINT,
    method: 'post',
    payload: payload,
    muteHttpExceptions: true
  };
}

function ocrSpaceErrorText_(d) {
  var parts = [];
  function add(v) {
    if (v == null) return;
    if (Object.prototype.toString.call(v) === '[object Array]') {
      for (var i = 0; i < v.length; i++) add(v[i]);
      return;
    }
    var t = String(v).trim();
    if (t && parts.indexOf(t) < 0) parts.push(t);
  }
  if (d && typeof d === 'object') {
    add(d.ErrorMessage);
    add(d.ErrorDetails);
    var pr = d.ParsedResults || [];
    for (var j = 0; j < pr.length; j++) {
      if (pr[j]) { add(pr[j].ErrorMessage); add(pr[j].ErrorDetails); }
    }
  } else if (d != null) {
    add(d);
  }
  return parts.join(' | ');
}

/** rate | size | key | timeout | other */
function ocrSpaceErrorKind_(httpCode, raw) {
  var s = String(raw || '').toLowerCase();
  var code = Number(httpCode) || 0;
  if (/file size|maximum permissible|size limit|exceeds the maximum|too large|1024\s*kb/.test(s)) return 'size';
  if (/api\s*key|apikey|unauthori[sz]ed|invalid key/.test(s) || code === 401) return 'key';
  if (code === 429 || /rate\s*limit|maximum\s+\d+\s+number of times|upto maximum|too many|quota|limit (reached|exceeded)/.test(s)) return 'rate';
  // v33c: monthly quota (E581–E584), daily/hour caps (E553/E554) and "server busy" (E551/E571, HTTP 503)
  // are all "rate" — same cashier message; for engine 3 they trigger the engine-2 fallback.
  if (/\be55[134]\b|\be571\b|\be58[1-4]\b|\bbusy\b|per month|monthly/.test(s) || code === 503) return 'rate';
  if (/timed?\s*out|timeout|deadline/.test(s) || code === 504 || code === 408) return 'timeout';
  if (code === 403) return 'rate';
  return 'other';
}

function ocrSpaceCashierMsg_(kind) {
  if (kind === 'rate') return posOcrRateLimitCashierMsg_();
  if (kind === 'size') return '照片檔案太大，無法辨識；請重新拍一張再上傳（App 會自動縮小），相關欄位先為待補。';
  if (kind === 'key') return '辨識服務設定有誤，請通知店長；相關欄位先為待補。';
  if (kind === 'timeout') return '辨識服務回應太慢，請稍後重新上傳照片；相關欄位先為待補。';
  return posOcrGenericFailCashierMsg_();
}

/** Drops the demo-key banner OCR.space may inject, e.g. "[Note: the 'helloworld' demo key ...]". */
function ocrSpaceCleanText_(t) {
  var lines = String(t || '').replace(/\r\n?/g, '\n').split('\n');
  var out = [];
  for (var i = 0; i < lines.length; i++) {
    if (/^\s*\[note:.*(demo key|ocr\.space|ocrapi).*\]\s*$/i.test(lines[i])) continue;
    out.push(lines[i]);
  }
  return out.join('\n');
}

function ocrSpaceParseResponse_(engine, httpCode, body, ms) {
  var out = { engine: engine, ok: false, ms: ms, http: Number(httpCode) || 0, exitCode: null, serverMs: null, text: '', errorKind: '', error: '' };
  var d = null;
  try { d = JSON.parse(String(body == null ? '' : body)); } catch (e) { d = null; }
  if (!d || typeof d !== 'object') {
    var raw = (typeof d === 'string') ? d : String(body == null ? '' : body);
    out.error = ('HTTP ' + out.http + ' ' + raw).slice(0, 300);
    out.errorKind = ocrSpaceErrorKind_(out.http, raw);
    return out;
  }
  out.exitCode = d.OCRExitCode == null ? null : Number(d.OCRExitCode);
  out.serverMs = d.ProcessingTimeInMilliseconds == null ? null : Number(d.ProcessingTimeInMilliseconds);
  var texts = [];
  var pr = d.ParsedResults || [];
  for (var i = 0; i < pr.length; i++) {
    var fe = pr[i] ? Number(pr[i].FileParseExitCode) : 0;
    if (pr[i] && fe === 1 && String(pr[i].ParsedText || '').trim()) texts.push(String(pr[i].ParsedText));
  }
  var errText = ocrSpaceErrorText_(d);
  var exitOk = out.exitCode === 1 || out.exitCode === 2;
  if (out.http >= 200 && out.http < 300 && exitOk && !d.IsErroredOnProcessing && texts.length) {
    out.ok = true;
    out.text = ocrSpaceCleanText_(texts.join('\n'));
    return out;
  }
  out.error = (errText || ('HTTP ' + out.http + ' OCRExitCode ' + out.exitCode + (texts.length ? '' : ' (no text)'))).slice(0, 300);
  out.errorKind = ocrSpaceErrorKind_(out.http, errText);
  return out;
}

function ocrSpaceThrownResult_(engine, err, ms) {
  var msg = errMsg_(err) || String(err);
  return { engine: engine, ok: false, ms: ms, http: 0, exitCode: null, serverMs: null, text: '', errorKind: ocrSpaceErrorKind_(0, msg), error: String(msg).slice(0, 300) };
}

function ocrSpaceLogCall_(r) {
  try {
    var line = 'OCR.space engine ' + r.engine + ': ' + r.ms + 'ms' +
      (r.serverMs != null ? ' (server ' + r.serverMs + 'ms)' : '') +
      ' http=' + r.http + ' exit=' + r.exitCode + ' ' +
      (r.ok ? ('ok chars=' + String(r.text || '').length) : ('error[' + r.errorKind + '] ' + r.error));
    Logger.log(line);
    if (typeof console !== 'undefined' && console.log) console.log(line);
  } catch (e) {}
}

/**
 * Sends the same image to every engine in OCRSPACE_ENGINES. Default: UrlFetchApp.fetchAll
 * (parallel; per-engine ms = shared wall time, serverMs from OCR.space). opts.sequential
 * runs one by one so each engine's own wall ms is measured (self-test only).
 * Test hooks: opts.fetchAllFn, opts.fetchFn, opts.nowFn, opts.keyInfo, opts.base64Fn.
 */
function ocrSpaceRunEngines_(blob, opts) {
  opts = opts || {};
  var engines = opts.engines || OCRSPACE_ENGINES;
  var keyInfo = opts.keyInfo || ocrSpaceApiKey_();
  var isTable = (opts.isTable === true || opts.isTable === false) ? opts.isTable : OCRSPACE_IS_TABLE;
  var nowFn = opts.nowFn || function() { return new Date().getTime(); };
  var fetchAllFn = opts.fetchAllFn || function(reqs) { return UrlFetchApp.fetchAll(reqs); };
  var fetchFn = opts.fetchFn || function(req) { return UrlFetchApp.fetch(req.url, req); };
  var base64Fn = opts.base64Fn || function(bytes) { return Utilities.base64Encode(bytes); };
  var mime = String((blob && blob.getContentType && blob.getContentType()) || 'image/jpeg').toLowerCase();
  if (mime !== 'image/png' && mime !== 'application/pdf') mime = 'image/jpeg';
  var bytes = blob.getBytes();
  var size = bytes.length;
  var run = { size: size, mime: mime, keySource: keyInfo.source, isTable: isTable, mode: opts.sequential ? 'sequential' : 'fetchAll', results: [], wallMs: 0, tooBig: false };
  if (size > OCRSPACE_MAX_BYTES) { run.tooBig = true; return run; }
  var b64 = base64Fn(bytes);
  var reqs = [];
  var i;
  for (i = 0; i < engines.length; i++) reqs.push(ocrSpaceRequest_(b64, mime, engines[i], keyInfo.key, isTable));
  var t0 = nowFn();
  function oneByOne() {
    var out = [];
    for (var k = 0; k < reqs.length; k++) {
      var s0 = nowFn();
      try {
        var r = fetchFn(reqs[k]);
        out.push(ocrSpaceParseResponse_(engines[k], r.getResponseCode(), r.getContentText(), nowFn() - s0));
      } catch (errOne) {
        out.push(ocrSpaceThrownResult_(engines[k], errOne, nowFn() - s0));
      }
    }
    return out;
  }
  if (opts.sequential) {
    run.results = oneByOne();
  } else {
    var resps = null;
    try {
      resps = fetchAllFn(reqs);
    } catch (errAll) {
      // fetchAll throws if any request fails at the network level; retry each alone.
      posOcrLogError_('OCR.space fetchAll', errAll);
      resps = null;
    }
    if (resps) {
      var ms = nowFn() - t0;
      for (i = 0; i < engines.length; i++) {
        var resp = resps[i];
        if (!resp) { run.results.push(ocrSpaceThrownResult_(engines[i], 'no response', ms)); continue; }
        run.results.push(ocrSpaceParseResponse_(engines[i], resp.getResponseCode(), resp.getContentText(), ms));
      }
    } else {
      run.results = oneByOne();
    }
  }
  run.wallMs = nowFn() - t0;
  for (i = 0; i < run.results.length; i++) ocrSpaceLogCall_(run.results[i]);
  return run;
}

/** v33c：手機送來的引擎選擇。只認 {engine: 3}（或 retry: true）；其他一律用引擎 2。 */
function ocrSpaceEngineChoice_(opts) {
  if (opts && typeof opts === 'object' && (Number(opts.engine) === OCRSPACE_ENGINE_RETRY || opts.retry === true || opts.retry === 'true' || opts.retry === 1)) return OCRSPACE_ENGINE_RETRY;
  return OCRSPACE_ENGINE_PRIMARY;
}

/**
 * v33c（r9 同邏輯）：只跑一個引擎。要求引擎 3 但沒有成功（錯誤、忙碌、逾時、讀不到字、
 * 每月次數用完）時自動改跑引擎 2；照片／PDF 太大時不改跑（引擎 2 一樣太大）。
 * 回傳 {requestedEngine, engine（實際採用）, result（採用的那一次）, results（全部）, fallback:{from,to,kind}|null, tooBig, size, wallMs}
 */
function ocrSpaceRunEngine_(blob, engine, opts) {
  opts = opts || {};
  var want = Number(engine) === OCRSPACE_ENGINE_RETRY ? OCRSPACE_ENGINE_RETRY : OCRSPACE_ENGINE_PRIMARY;
  var o = {};
  var k;
  for (k in opts) { if (Object.prototype.hasOwnProperty.call(opts, k)) o[k] = opts[k]; }
  o.engines = [want];
  var run = ocrSpaceRunEngines_(blob, o);
  var out = { requestedEngine: want, engine: want, result: run.results[0] || null, results: run.results.slice(),
    fallback: null, tooBig: !!run.tooBig, size: run.size, keySource: run.keySource, isTable: run.isTable, wallMs: run.wallMs };
  if (want !== OCRSPACE_ENGINE_PRIMARY && !run.tooBig && !(out.result && out.result.ok)) {
    var first = out.result;
    o.engines = [OCRSPACE_ENGINE_PRIMARY];
    var run2 = ocrSpaceRunEngines_(blob, o);
    out.engine = OCRSPACE_ENGINE_PRIMARY;
    out.result = run2.results[0] || null;
    out.results = out.results.concat(run2.results);
    out.wallMs = (run.wallMs || 0) + (run2.wallMs || 0);
    out.fallback = { from: want, to: OCRSPACE_ENGINE_PRIMARY, kind: (first && first.errorKind) || 'other' };
  }
  return out;
}

/**
 * v33c：「辨識結果不完整」的唯一定義（伺服端判斷，畫面只看 poor / nextEngine）。任一項就算不完整：
 *   failed    辨識失敗（次數上限、逾時、讀不到字…；照片／PDF 太大除外，換引擎也沒用）
 *   netSales  Net Sales（營業額）待補
 *   ccTips    Credit Tips（信用卡小費；舊 Totals Report 是 Total Tips 下的 Credit Card）待補
 * 只用這兩個主要欄位：Cash Tips 不列入，因為 MenuSifu Total(s) Report 本身沒有印 Cash Tips
 * （2026-11-14 實際報表的正確答案也是 null），列入的話每張都會被判不完整、白白用掉引擎 3 次數；
 * Credit Sales／Total Tax 等其他欄位待補時，畫面照舊標「未讀到」，由人手動補。
 */
var POS_OCR_MAIN_FIELDS = ['netSales', 'ccTips'];
function posOcrPoorReasons_(rec) {
  if (!rec || !rec.ok) return (rec && (rec.tooBig || rec.errorKind === 'size')) ? [] : ['failed'];
  var f = rec.fields || {};
  var r = [];
  for (var i = 0; i < POS_OCR_MAIN_FIELDS.length; i++) {
    var v = f[POS_OCR_MAIN_FIELDS[i]];
    if (v == null || v === '' || v === PENDING) r.push(POS_OCR_MAIN_FIELDS[i]);
  }
  return r;
}

/**
 * v33c：這次是否不完整、下一次「重拍」／重新選檔該用哪個引擎。
 * 不完整 → 下一次用引擎 3；但這次引擎 3 已經碰到次數上限／忙碌（fallback kind=rate）時，下一次回到引擎 2，免得一直撞上限。
 */
function posOcrQuality_(rec) {
  var reasons = posOcrPoorReasons_(rec);
  var poor = reasons.length > 0;
  var e3Limited = !!(rec && rec.fallback && rec.fallback.from === OCRSPACE_ENGINE_RETRY && rec.fallback.kind === 'rate');
  return { poor: poor, poorReasons: reasons, nextEngine: (poor && !e3Limited) ? OCRSPACE_ENGINE_RETRY : OCRSPACE_ENGINE_PRIMARY, e3Limited: e3Limited };
}

/**
 * v33c：引擎 3 會把表格以 Markdown 回傳（| 標籤 | 值 |，下一行 |---|---|），標題寫成「### Breakdown by …」。
 * 只有「看起來真的是 Markdown 表格」時才轉換（至少一行含 | 的分隔線，或至少兩行以 | 開頭結尾且有兩格以上），
 * 引擎 2 的文字不會被動到。轉換成和引擎 2 一樣的「標籤<TAB>值」一行一對，parseMenuSifuPosReport_ 照舊讀：
 *  - 一列有值：每個「標籤＋後面的值」各成一行（4 格的付款區也拆成兩行）；
 *  - 一列都沒有值（例如表頭 | Menu Group | Net Sales |）：整列接成一行，不拆成單獨的「Net Sales」標籤；
 *  - 拿掉 |---| 分隔線、**粗體**；「# of Orders」的 # 不動。
 * 引擎 3 的「# 標題」「---」在 engine===3 時另外清掉（ocrSpacePrepareText_）。
 */
var POS_MD_SEP_ROW_RE = /^\s*\|?\s*:?-{3,}:?\s*(\|\s*:?-{3,}:?\s*)*\|?\s*$/;
var POS_MD_TABLE_ROW_RE = /^\s*\|.*\|\s*$/;
function ocrSpaceLooksLikeMarkdownTable_(lines) {
  var sep = 0, rows = 0;
  for (var i = 0; i < lines.length; i++) {
    var l = String(lines[i] || '');
    if (POS_MD_SEP_ROW_RE.test(l) && /\|/.test(l)) sep++;
    else if (POS_MD_TABLE_ROW_RE.test(l) && (l.match(/\|/g) || []).length >= 3) rows++;
  }
  return sep >= 1 || rows >= 2;
}

function ocrSpaceMdCellIsValue_(c) {
  var t = String(c || '').trim();
  return /\d/.test(t) && !/[A-Za-z\u4e00-\u9fff]/.test(t);
}

function ocrSpaceMdRowToLines_(cells) {
  var c = [];
  for (var i = 0; i < cells.length; i++) {
    var x = String(cells[i] || '').replace(/\*\*([^*]*)\*\*/g, '$1').replace(/__([^_]+)__/g, '$1').trim();
    if (x) c.push(x);
  }
  if (!c.length) return [];
  var hasValue = false;
  for (i = 0; i < c.length; i++) { if (ocrSpaceMdCellIsValue_(c[i])) { hasValue = true; break; } }
  if (!hasValue) return [c.join('\t')];
  var out = [];
  i = 0;
  while (i < c.length) {
    if (!ocrSpaceMdCellIsValue_(c[i]) && i + 1 < c.length && ocrSpaceMdCellIsValue_(c[i + 1])) {
      out.push(c[i] + '\t' + c[i + 1]);
      i += 2;
    } else {
      out.push(c[i]);
      i++;
    }
  }
  return out;
}

function ocrSpaceStripMarkdownTable_(text) {
  var src = String(text == null ? '' : text);
  var lines = src.replace(/\r\n?/g, '\n').split('\n');
  if (!ocrSpaceLooksLikeMarkdownTable_(lines)) return src;
  var out = [];
  for (var i = 0; i < lines.length; i++) {
    var l = lines[i];
    if (POS_MD_SEP_ROW_RE.test(l) && /-{3,}/.test(l)) continue;
    if (POS_MD_TABLE_ROW_RE.test(l)) {
      var cells = String(l).trim().replace(/^\|/, '').replace(/\|$/, '').split('|');
      var rows = ocrSpaceMdRowToLines_(cells);
      for (var r = 0; r < rows.length; r++) out.push(rows[r]);
      continue;
    }
    out.push(String(l).replace(/\*\*([^*]*)\*\*/g, '$1').replace(/__([^_]+)__/g, '$1'));
  }
  return out.join('\n');
}

/** v33c：解析前整理文字。引擎 3：去掉 Markdown 標題的 #（「# of Orders」不動）與 --- 分隔線；任何引擎：真的像表格才轉 Markdown 表格。 */
function ocrSpacePrepareText_(text, engine) {
  var t = String(text == null ? '' : text);
  if (Number(engine) === OCRSPACE_ENGINE_RETRY) {
    var ls = t.replace(/\r\n?/g, '\n').split('\n');
    var keep = [];
    for (var i = 0; i < ls.length; i++) {
      var l = ls[i];
      if (/^\s*(?:-{3,}|\*{3,}|_{3,})\s*$/.test(l)) continue;
      l = l.replace(/^\s*#{1,6}\s+(?!of\b)/i, '');
      keep.push(l);
    }
    t = keep.join('\n');
  }
  return ocrSpaceStripMarkdownTable_(t);
}

/** v33c：單一引擎的結果 → MenuSifu 欄位（正常流程不再做兩引擎比對）。 */
function ocrSpaceParseSingle_(result, parseFn) {
  parseFn = parseFn || parseMenuSifuPosReport_;
  var text = ocrSpacePrepareText_(result && result.text, result && result.engine);
  return { text: text, fields: parseFn(text) || emptyPosOcrFields_() };
}

function ocrSpaceSizeMsg_(kind) {
  if (kind === 'pdf') return 'PDF 檔案超過 1 MB，辨識服務無法讀取；請改拍結帳報表照片，或手動填寫，相關欄位先為待補。';
  if (kind === 'drive-image') return '這張照片檔案太大，無法辨識；請改用「拍今天的結帳報表」（App 會自動縮小），相關欄位先為待補。';
  return ocrSpaceCashierMsg_('size');
}

/**
 * v33c：POS 照片、Drive 照片、Drive PDF（原生解析失敗時）共用的 OCR.space 辨識。
 * opts.engine：2（預設）或 3（加強辨識）；opts.where：photo | drive-image | drive-pdf（記錄用、決定太大時的訊息）。
 * 回傳 {ok, fields, status, text, method:'ocrspace-e2'|'ocrspace-e3', engine, requestedEngine, retry, fallback,
 *       poor, poorReasons, nextEngine, tooBig, errorKind, ms}
 */
function ocrSpaceRecognize_(blob, opts) {
  opts = opts || {};
  var want = ocrSpaceEngineChoice_(opts);
  var runOpts = {};
  var k;
  for (k in opts) { if (Object.prototype.hasOwnProperty.call(opts, k) && k !== 'engine' && k !== 'retry' && k !== 'where') runOpts[k] = opts[k]; }
  var one = ocrSpaceRunEngine_(blob, want, runOpts);
  var rec = { ok: false, fields: emptyPosOcrFields_(), status: '', text: '', method: 'ocrspace-e' + one.engine,
    engine: one.engine, requestedEngine: want, retry: want === OCRSPACE_ENGINE_RETRY, fallback: one.fallback,
    poor: false, poorReasons: [], nextEngine: OCRSPACE_ENGINE_PRIMARY, tooBig: one.tooBig, errorKind: '', ms: one.wallMs };
  if (one.tooBig) {
    rec.errorKind = 'size';
    rec.status = ocrSpaceSizeMsg_(opts.where === 'drive-pdf' ? 'pdf' : (opts.where === 'drive-image' ? 'drive-image' : 'photo'));
    posOcrLogError_('OCR.space ' + (opts.where || 'photo'), 'too big: ' + one.size + ' bytes > ' + OCRSPACE_MAX_BYTES);
  } else if (!one.result || !one.result.ok) {
    rec.errorKind = (one.result && one.result.errorKind) || 'other';
    rec.status = ocrSpaceCashierMsg_(rec.errorKind);
  } else {
    var p = ocrSpaceParseSingle_(one.result);
    rec.ok = true;
    rec.text = p.text;
    rec.fields = p.fields;
    rec.status = posOcrStatusOf_(rec.fields, true, '');
  }
  var q = posOcrQuality_(rec);
  rec.poor = q.poor;
  rec.poorReasons = q.poorReasons;
  rec.nextEngine = q.nextEngine;
  ocrSpaceLogPick_(rec, one, opts.where);
  return rec;
}

/** v33c：每次辨識一行總結（實際引擎、要求的引擎、是否重試、fallback、不完整原因、下一次引擎）。 */
function ocrSpaceLogPick_(rec, one, where) {
  try {
    var line = 'OCR.space pick (' + (where || 'photo') + '): engine=' + (rec.engine || '-') + ' requested=' + rec.requestedEngine +
      (rec.retry ? ' retry=1' : '') +
      (rec.fallback ? ' fallback=e' + rec.fallback.from + '>e' + rec.fallback.to + '(' + rec.fallback.kind + ')' : '') +
      ' ok=' + (rec.ok ? 1 : 0) + (rec.ok ? '' : ' error=' + (rec.errorKind || '-')) +
      ' poor=' + (rec.poor ? rec.poorReasons.join(',') : 'no') + ' next=e' + rec.nextEngine +
      ' bytes=' + (one ? one.size : '-') + ' ms=' + (one ? one.wallMs : '-') + ' key=' + (one ? one.keySource : '-') +
      (rec.ok ? ' netSales=' + rec.fields.netSales + ' ccTips=' + rec.fields.ccTips : '');
    Logger.log(line);
    if (typeof console !== 'undefined' && console.log) console.log(line);
  } catch (e) {}
}

/** readPosReport／extractDrivePdf 回傳給手機的引擎資訊（不含文字）。 */
function posOcrEngineInfo_(rec) {
  if (!rec || !/^ocrspace-e\d$/.test(String(rec.method || ''))) return { engine: null, requestedEngine: null, fallback: null, poor: false, poorReasons: [], nextEngine: OCRSPACE_ENGINE_PRIMARY };
  return { engine: rec.engine, requestedEngine: rec.requestedEngine, fallback: rec.fallback || null, poor: !!rec.poor,
    poorReasons: rec.poorReasons || [], nextEngine: rec.nextEngine || OCRSPACE_ENGINE_PRIMARY };
}

function ocrSpaceSameValue_(key, a, b) {
  if (key === 'voidCount' || key === 'voidItemCount') return Number(a) === Number(b);
  return nightlySameMoney_(a, b);
}

/**
 * Parses each successful engine with parseMenuSifuPosReport_ and merges field by field,
 * same convention as nightlyMergeLegacyPosFields_ (the existing two-method rule):
 *  - all engines that read a value agree -> use it ('agree')
 *  - engines read different values -> null / 待補 ('disagree'); never pick one
 *  - only one engine read a value -> use it ('only-e<N>')
 *  - only one engine succeeded at all -> its values ('single-e<N>')
 */
function ocrSpaceCompareFields_(results, parseFn) {
  // v33c: only the self-test compares engines now (engine 2 vs engine 3); the normal flow uses ocrSpaceRecognize_.
  parseFn = parseFn || parseMenuSifuPosReport_;
  var parsed = [];
  var i, j;
  for (i = 0; i < (results || []).length; i++) {
    if (results[i] && results[i].ok) {
      var prepped = ocrSpacePrepareText_(results[i].text, results[i].engine);
      parsed.push({ engine: results[i].engine, fields: parseFn(prepped) || emptyPosOcrFields_(), text: prepped });
    }
  }
  var fields = emptyPosOcrFields_();
  var out = { ok: parsed.length > 0, fields: fields, agreement: {}, byEngine: {}, disagreed: [], engineCount: parsed.length, text: parsed.length ? parsed[0].text : '' };
  if (!parsed.length) return out;
  fields.byLabel = parsed[0].fields.byLabel || {};
  var specs = posOcrFieldSpecs_();
  for (i = 0; i < specs.length; i++) {
    var key = specs[i].key;
    var per = {};
    var have = [];
    for (j = 0; j < parsed.length; j++) {
      var v = parsed[j].fields[key];
      per['e' + parsed[j].engine] = (v == null ? null : v);
      if (v != null) have.push({ engine: parsed[j].engine, value: v });
    }
    out.byEngine[key] = per;
    if (!have.length) { out.agreement[key] = 'none'; continue; }
    var same = true;
    for (j = 1; j < have.length; j++) {
      if (!ocrSpaceSameValue_(key, have[0].value, have[j].value)) { same = false; break; }
    }
    if (!same) {
      fields[key] = null;
      out.agreement[key] = 'disagree';
      out.disagreed.push(specs[i].label);
      continue;
    }
    fields[key] = have[0].value;
    if (parsed.length === 1) out.agreement[key] = 'single-e' + parsed[0].engine;
    else if (have.length === parsed.length) out.agreement[key] = 'agree';
    else out.agreement[key] = 'only-e' + have[0].engine;
  }
  return out;
}

function ocrSpaceStatusOf_(cmp) {
  var status = posOcrStatusOf_(cmp.fields, true, '');
  if (cmp.disagreed && cmp.disagreed.length) status += '｜兩次辨識不一致，已留待補：' + cmp.disagreed.join('、');
  return status;
}

function ocrSpacePickErrorKind_(results) {
  var order = ['rate', 'size', 'key', 'timeout', 'other'];
  for (var o = 0; o < order.length; o++) {
    for (var i = 0; i < (results || []).length; i++) {
      if (results[i] && !results[i].ok && results[i].errorKind === order[o]) return order[o];
    }
  }
  return 'other';
}

function ocrSpaceLogCompare_(cmp, run) {
  try {
    var parts = [];
    var k;
    for (k in cmp.byEngine) {
      if (!Object.prototype.hasOwnProperty.call(cmp.byEngine, k)) continue;
      parts.push(k + '=' + JSON.stringify(cmp.byEngine[k]) + ':' + cmp.agreement[k]);
    }
    var line = 'OCR.space compare (' + (run ? run.mode + ' ' + run.wallMs + 'ms key=' + run.keySource + ' isTable=' + run.isTable : '') +
      ', engines ok=' + cmp.engineCount + '): ' + parts.join(' ') +
      (cmp.disagreed.length ? ' DISAGREE=' + cmp.disagreed.join(',') : '');
    Logger.log(line);
    if (typeof console !== 'undefined' && console.log) console.log(line);
  } catch (e) {}
}

function ocrSelfTestTokenOk_(t) {
  var want = String(OCR_SELFTEST_TOKEN || '');
  var got = String(t || '');
  if (want.length < 16 || got.length !== want.length) return false;
  var diff = 0;
  for (var i = 0; i < want.length; i++) diff |= (want.charCodeAt(i) ^ got.charCodeAt(i));
  return diff === 0;
}

/**
 * Read-only online proof that Apps Script calls OCR.space. Loads OCR_SELFTEST_FILE_ID,
 * runs the engines + parser + compare. Writes no sheet, no cache, no Drive file.
 * v33c: default runs engine 2 and engine 3 once each (uses 1 of engine 3's 1,000 free calls/month,
 * shared with the Outside Receipt App); &e=2 or &e=3 runs only that engine.
 */
function ocrSelfTestEngines_(e) {
  var s = String(e == null ? '' : e).trim();
  if (s === String(OCRSPACE_ENGINE_PRIMARY)) return [OCRSPACE_ENGINE_PRIMARY];
  if (s === String(OCRSPACE_ENGINE_RETRY)) return [OCRSPACE_ENGINE_RETRY];
  return [OCRSPACE_ENGINE_PRIMARY, OCRSPACE_ENGINE_RETRY];
}

function runOcrSpaceSelfTest_(opts) {
  opts = opts || {};
  var t0 = new Date().getTime();
  var engines = opts.engines || ocrSelfTestEngines_('');
  var res = { ok: false, selftest: 'ocr', version: APP_VERSION, endpoint: OCRSPACE_ENDPOINT, fileId: OCR_SELFTEST_FILE_ID, enginesRequested: engines,
    fileName: '', bytes: 0, keySource: '', isTable: null, mode: '', engines: [], fields: {}, agreement: {}, byEngine: {},
    disagreed: [], status: '', fetchWallMs: 0, totalMs: 0, wroteData: false, error: '' };
  try {
    var src = DriveApp.getFileById(OCR_SELFTEST_FILE_ID);
    res.fileName = src.getName();
    var blob = posOcrImageBlob_(src);
    var run = ocrSpaceRunEngines_(blob, { sequential: !!opts.sequential, isTable: opts.isTable, engines: engines });
    res.bytes = run.size;
    res.keySource = run.keySource;
    res.isTable = run.isTable;
    res.mode = run.mode;
    res.fetchWallMs = run.wallMs;
    if (run.tooBig) {
      res.error = 'image too big: ' + run.size + ' bytes';
    } else {
      for (var i = 0; i < run.results.length; i++) {
        var r = run.results[i];
        var one = r.ok ? ocrSpaceParseSingle_(r) : null;
        var oneRec = { ok: !!r.ok, fields: one ? one.fields : emptyPosOcrFields_(), errorKind: r.errorKind };
        res.engines.push({ engine: r.engine, ok: r.ok, ms: r.ms, serverMs: r.serverMs, http: r.http, OCRExitCode: r.exitCode,
          errorKind: r.errorKind, error: r.error, textChars: String(r.text || '').length, textHead: String(r.text || '').slice(0, 300),
          poorReasons: posOcrPoorReasons_(oneRec) });
      }
      var cmp = ocrSpaceCompareFields_(run.results);
      ocrSpaceLogCompare_(cmp, run);
      var f = {};
      var specs = posOcrFieldSpecs_();
      for (var s = 0; s < specs.length; s++) f[specs[s].key] = cmp.fields[specs[s].key];
      res.fields = f;
      res.agreement = cmp.agreement;
      res.byEngine = cmp.byEngine;
      res.disagreed = cmp.disagreed;
      res.status = cmp.ok ? ocrSpaceStatusOf_(cmp) : ocrSpaceCashierMsg_(ocrSpacePickErrorKind_(run.results));
      res.ok = cmp.ok;
    }
  } catch (err) {
    res.error = errMsg_(err) || String(err);
  }
  res.totalMs = new Date().getTime() - t0;
  return res;
}

function ocrSelfTestResponse_(params) {
  params = params || {};
  var out;
  if (!ocrSelfTestTokenOk_(params.t)) {
    out = { ok: false, selftest: 'ocr', error: 'FORBIDDEN' };
  } else {
    var tbl = String(params.table == null ? '' : params.table);
    out = runOcrSpaceSelfTest_({
      sequential: String(params.seq || '') === '1',
      isTable: tbl === '1' ? true : (tbl === '0' ? false : null),
      engines: ocrSelfTestEngines_(params.e)
    });
  }
  return ContentService.createTextOutput(JSON.stringify(out, null, 2)).setMimeType(ContentService.MimeType.JSON);
}

function ocrPosReportFromFile_(fileId, opts) {
  opts = opts || {};
  var fields = emptyPosOcrFields_();
  var rawText = '';
  if (!fileId) {
    return { ok: false, fields: fields, status: posOcrStatusOf_(fields, false, '無照片') };
  }
  var src;
  try {
    src = DriveApp.getFileById(fileId);
  } catch (openErr) {
    posOcrLogError_('ocrPosReportFromFile_ open', openErr);
    return { ok: false, fields: fields, status: posOcrStatusOf_(fields, false, openErr) };
  }
  var srcMime = String(src.getMimeType() || '').trim().toLowerCase();
  if (srcMime === 'application/pdf') {
    return extractDrivePdfFromFile_(fileId);
  }
  if (srcMime === 'application/vnd.google-apps.document') {
    try {
      rawText = posOcrDocText_(fileId);
      nightlyLogOcrText_(rawText);
      fields = parseMenuSifuPosReport_(rawText);
      return { ok: true, fields: fields, status: posOcrStatusOf_(fields, true, '') };
    } catch (docErr) {
      posOcrLogError_('ocrPosReportFromFile_ existing doc', docErr);
      return { ok: false, fields: fields, status: posOcrStatusOf_(fields, false, docErr) };
    }
  }
  // v33c: POS photos are read by OCR.space engine 2 (one request). opts.engine === 3
  // (the cashier's retake after an incomplete result) uses engine 3, falling back to
  // engine 2 when engine 3 fails. Drive OCR is not used for photos.
  try {
    var blob = posOcrImageBlob_(src);
    var rec = ocrSpaceRecognize_(blob, { engine: opts.engine, where: opts.where || 'photo' });
    if (rec.ok) nightlyLogOcrText_(rec.text);
    return rec;
  } catch (err) {
    posOcrLogError_('ocrPosReportFromFile_ OCR.space error', err);
    var want = ocrSpaceEngineChoice_(opts);
    return { ok: false, fields: fields, status: posOcrStatusOf_(fields, false, err), method: 'ocrspace-e' + want,
      engine: want, requestedEngine: want, retry: want === OCRSPACE_ENGINE_RETRY, fallback: null,
      poor: true, poorReasons: ['failed'], nextEngine: OCRSPACE_ENGINE_RETRY };
  }
}

function posOcrDocText_(ocrId) {
  try {
    if (typeof DocumentApp !== 'undefined' && DocumentApp.openById) {
      var doc = DocumentApp.openById(ocrId);
      var t = String(doc.getBody().getText() || '');
      try { doc.saveAndClose(); } catch (e0) {}
      if (t) return t;
    }
  } catch (e1) {
    Logger.log('posOcr DocumentApp: %s', errMsg_(e1));
  }
  try {
    var token = ScriptApp.getOAuthToken();
    var url = 'https://www.googleapis.com/drive/v2/files/' + encodeURIComponent(ocrId) + '/export?mimeType=' + encodeURIComponent('text/plain');
    var resp = UrlFetchApp.fetch(url, {
      method: 'get',
      headers: { 'Authorization': 'Bearer ' + token },
      muteHttpExceptions: true
    });
    var code = resp.getResponseCode();
    if (code >= 200 && code < 300) return String(resp.getContentText() || '');
    Logger.log('posOcr export HTTP %s', code);
  } catch (e2) {
    Logger.log('posOcr export: %s', errMsg_(e2));
  }
  return '';
}

function nightlyFindMoneySpans_(s) {
  var str = String(s || '');
  str = str.replace(/[–—−]/g, '-').replace(/~/g, '-');
  var out = [];
  var re = /\(?\s*(?:([+-])\s*\$\s*|\$\s*([+-])\s*|\$\s*|([+-])\s+(?=\$?\s*\d)|([+-])(?=\d))?/g;
  var i = 0;
  while (i < str.length) {
    re.lastIndex = i;
    var prefix = re.exec(str);
    if (!prefix) break;
    var start = prefix.index;
    if (prefix[3] != null || prefix[4] != null) {
      if (start > 0 && /\d/.test(str.charAt(start - 1))) {
        i = start + 1;
        continue;
      }
    }
    var after = str.slice(re.lastIndex);
    var num = after.match(/^(\d{1,3}(?:,\d{3})+)(\d{2})(?!\d)|^(\d{1,3}(?:,\d{3})+|\d+)(?:\.(\d{1,2})|\s+(\d{2})(?!\d))?/);
    if (!num) {
      i = start + 1;
      continue;
    }
    var intPart, frac;
    if (num[1] != null) {
      intPart = num[1];
      frac = num[2];
    } else {
      intPart = num[3];
      frac = num[4] != null ? num[4] : num[5];
      if (frac == null && /,\d{3}\d{2}$/.test(intPart)) {
        frac = intPart.slice(-2);
        intPart = intPart.slice(0, -2);
      }
    }
    var consumed = num[0].length;
    // Join split thousands: "$ 22, 428 99" or "$ 22. 428 99" or "22, 428.99"
    if (intPart.indexOf(',') < 0 && /^\d{1,3}$/.test(intPart)) {
      var rest = after.slice(consumed);
      var join = rest.match(/^\s*[.,]\s*(\d{3})(?:[.\s](\d{2})(?!\d))?/);
      if (join) {
        intPart = intPart + ',' + join[1];
        if (join[2] != null) frac = join[2];
        consumed += join[0].length;
      }
    }
    var n = Number(String(intPart).replace(/,/g, '') + (frac != null ? '.' + frac : ''));
    if (!isFinite(n)) {
      i = start + 1;
      continue;
    }
    var tokenEnd = re.lastIndex + consumed;
    var token = str.slice(start, tokenEnd);
    var restAfter = str.slice(tokenEnd);
    var opened = token.indexOf('(') >= 0 || (start > 0 && str.charAt(start - 1) === '(');
    var closed = /^\s*\)/.test(restAfter) || token.indexOf(')') >= 0;
    var looksLikeCount = opened && closed && token.indexOf('$') < 0 && frac == null && intPart.indexOf(',') < 0;
    if (looksLikeCount) {
      var skipClose = restAfter.match(/^\s*\)/);
      i = tokenEnd + (skipClose ? skipClose[0].length : 1);
      continue;
    }
    if (opened && !closed && token.indexOf('$') < 0 && frac == null && intPart.indexOf(',') < 0) {
      i = start + 1;
      continue;
    }
    var negative = false;
    if (prefix[1] === '-' || prefix[2] === '-' || prefix[3] === '-' || prefix[4] === '-') negative = true;
    if (opened && closed) {
      if (/\$/.test(token) || frac != null || /,/.test(intPart)) negative = true;
      else {
        i = start + 1;
        continue;
      }
    }
    // trailing leftover paren from OCR, e.g. "$ 798 88)"
    var extra = 0;
    if (/^\s*\)/.test(restAfter) && token.indexOf('(') < 0) {
      extra = restAfter.match(/^\s*\)/)[0].length;
    }
    if (negative) n = -Math.abs(n);
    else n = Math.abs(n);
    n = nightlyMoney2_(n);
    if (n === 0) n = 0;
    out.push({ n: n, start: start, end: tokenEnd + extra, raw: str.slice(start, tokenEnd + extra) });
    i = tokenEnd + extra;
  }
  return out;
}

function nightlyFindMoneyTokens_(s) {
  var spans = nightlyFindMoneySpans_(s);
  var out = [];
  for (var i = 0; i < spans.length; i++) out.push(spans[i].n);
  return out;
}

function nightlyExtractMoneyToken_(s, fromEnd) {
  var tokens = nightlyFindMoneyTokens_(s);
  if (!tokens.length) return null;
  return fromEnd ? tokens[tokens.length - 1] : tokens[0];
}

function nightlyExtractIntToken_(s, fromEnd) {
  var str = String(s || '');
  var re = /\d{1,6}/g;
  var last = null;
  var m;
  while ((m = re.exec(str))) {
    if (m.index > 0 && str.charAt(m.index - 1) === '-') continue;
    var n = parseInt(m[0], 10);
    if (!isFinite(n)) continue;
    if (!fromEnd) return n;
    last = n;
  }
  return last;
}

function nightlyLineIsBareInt_(s) {
  return /^\d{1,6}$/.test(String(s || '').trim());
}

function nightlyLineIsValueOnly_(s) {
  var t = String(s || '').trim();
  if (!t) return false;
  if (nightlyLineIsBareInt_(t)) return true;
  var spans = nightlyFindMoneySpans_(t);
  if (!spans.length) return false;
  var rest = t;
  for (var i = spans.length - 1; i >= 0; i--) {
    rest = rest.slice(0, spans[i].start) + ' ' + rest.slice(spans[i].end);
  }
  rest = rest.replace(/[\$+\-–—~(),.:·\s]/g, '');
  return rest.length === 0;
}

function nightlyLineIsSection_(s) {
  return /breakdown\s*by\s*payment\s*type|breakdown\s*by\s*order\s*type|menu\s*group\s*sales|breakdown\s*by\s*terminal|^totals?\s*report$/i.test(String(s || '').trim());
}

function nightlyLineIsContinuation_(s) {
  return /^(pay|drawers?|loss|delivery)$/i.test(String(s || '').trim());
}

function nightlyLabelType_(s) {
  var t = String(s || '');
  if (/#\s*of\b|\bvoid(?:ed)?\s*count\b|\bnumber\s*of\s*guests\b|voids?\s*#|人數|張數|筆數/i.test(t) && !/amount|total\s*void|void(?:ed)?\s*(amount|total)|總金額/i.test(t)) return 'int';
  return 'money';
}

function nightlyValueType_(s) {
  var t = String(s || '').trim();
  if (nightlyLineIsBareInt_(t)) return 'int';
  if (nightlyFindMoneyTokens_(t).length) return 'money';
  return null;
}

function nightlyTypesCompatible_(labelType, valueType) {
  if (!labelType || !valueType) return false;
  if (labelType === 'int') return valueType === 'int';
  if (labelType === 'money') return valueType === 'money';
  return false;
}

function nightlySplitCompoundLabels_(s) {
  var t = String(s || '').trim();
  var re = /([^()]+?\(\s*\d+\s*\))/g;
  var parts = [];
  var m;
  var last = 0;
  while ((m = re.exec(t))) {
    var chunk = String(m[0] || '').trim();
    if (chunk) parts.push(chunk);
    last = re.lastIndex;
  }
  if (parts.length >= 2 && last >= t.length - 1) return parts;
  return [t];
}

function nightlyLooksLikeLabelLine_(s) {
  var t = String(s || '').trim();
  if (!t) return false;
  if (nightlyLineIsSection_(t)) return true;
  if (nightlyLineIsValueOnly_(t)) return false;
  if (nightlyLineIsContinuation_(t)) return true;
  if (/[A-Za-z\u4e00-\u9fff]/.test(t) && !nightlyLineIsValueOnly_(t)) return true;
  return false;
}

function nightlyExpandOcrItems_(lines) {
  var items = [];
  var i;
  for (i = 0; i < lines.length; i++) {
    var line = String(lines[i] || '').trim();
    if (!line) continue;
    if (/^[·•]/i.test(line) || (nightlyLineIsValueOnly_(line) && nightlyFindMoneySpans_(line).length >= 3 && line.indexOf('$') < 0)) {
      continue;
    }
    if (/^from$|^to$/i.test(line) || /\d{4}[-/.]\d{1,2}[-/.]\d{1,2}/.test(line)) {
      items.push({ kind: 'other', text: line });
      continue;
    }
    if (/^\(\s*\d+\s*\)$/.test(line)) {
      items.push({ kind: 'cont', text: line });
      continue;
    }
    if (nightlyLineIsSection_(line)) {
      items.push({ kind: 'section', text: line });
      continue;
    }
    if (nightlyLineIsContinuation_(line)) {
      items.push({ kind: 'cont', text: line });
      continue;
    }
    if (nightlyLineIsValueOnly_(line)) {
      var spans = nightlyFindMoneySpans_(line);
      if (spans.length >= 2) {
        var si;
        for (si = 0; si < spans.length; si++) {
          items.push({ kind: 'value', text: spans[si].raw, value: spans[si].n, valueType: 'money' });
        }
      } else if (spans.length === 1 && !nightlyLineIsBareInt_(line)) {
        items.push({ kind: 'value', text: line, value: spans[0].n, valueType: 'money' });
      } else if (nightlyLineIsBareInt_(line)) {
        items.push({ kind: 'value', text: line, value: parseInt(line, 10), valueType: 'int' });
      } else {
        items.push({ kind: 'value', text: line, value: nightlyExtractMoneyToken_(line, true), valueType: nightlyValueType_(line) });
      }
      continue;
    }
    var labels = nightlySplitCompoundLabels_(line);
    if (labels.length > 1) {
      var li;
      for (li = 0; li < labels.length; li++) {
        items.push({ kind: 'label', text: labels[li], labelType: nightlyLabelType_(labels[li]) });
      }
      continue;
    }
    var mon = nightlyFindMoneyTokens_(line);
    if (mon.length && nightlyLooksLikeLabelLine_(line.replace(/\$[\s\d,.\-()]+/g, ' '))) {
      items.push({ kind: 'mixed', text: line, labelType: nightlyLabelType_(line) });
      continue;
    }
    items.push({ kind: 'label', text: line, labelType: nightlyLabelType_(line) });
  }
  return items;
}

function nightlyPairLabelValueRuns_(labels, values) {
  var out = [];
  var li = 0;
  var vi = 0;
  while (li < labels.length && vi < values.length) {
    if (nightlyTypesCompatible_(labels[li].labelType, values[vi].valueType)) {
      out.push(labels[li].text + '  ' + values[vi].text);
      li++;
      vi++;
    } else {
      return null;
    }
  }
  var unpairedLabels = [];
  while (li < labels.length) {
    unpairedLabels.push(labels[li]);
    li++;
  }
  if (vi < values.length) {
    return { lines: out, leftover: values.slice(vi), unpairedLabels: unpairedLabels };
  }
  return { lines: out, leftover: [], unpairedLabels: unpairedLabels };
}


function nightlyMergeWrappedLabels_(items) {
  var fieldRe = /gross\s*sales|net\s*sales|tax\s*amount|total\s*tax|tax\s*exempt|discount\s*total|order\s*discount|item\s*discount|expected\s*cash|cash\s*due|cash\s*in\s*drawers?|credit\s*card\s*tips|cash\s*tips?|credit\s*card\s*(?:batch\s*)?total|(?:credit\s*)?card\s*total|batch\s*total|void(?:ed)?\s*count|#\s*of\s*(?:voids?|orders)|total\s*void|void(?:ed)?\s*amount|grand\s*total|paid\s*out\s*total|tip\s*out\s*total|account\s*receivable|作廢|淨銷售|應有現金|信用卡/i;
  var out = [];
  var i;
  for (i = 0; i < items.length; i++) {
    if (items[i].kind !== 'label') {
      out.push(items[i]);
      continue;
    }
    var two = (i + 1 < items.length && items[i + 1].kind === 'label') ? (items[i].text + ' ' + items[i + 1].text) : '';
    var three = (i + 2 < items.length && items[i + 1].kind === 'label' && items[i + 2].kind === 'label') ? (items[i].text + ' ' + items[i + 1].text + ' ' + items[i + 2].text) : '';
    var part0 = fieldRe.test(items[i].text);
    var part1 = (i + 1 < items.length) ? fieldRe.test(items[i + 1].text) : true;
    var part2 = (i + 2 < items.length) ? fieldRe.test(items[i + 2].text) : true;
    if (three && fieldRe.test(three) && !part0 && !part1 && !part2) {
      out.push({ kind: 'label', text: three, labelType: nightlyLabelType_(three) });
      i += 2;
    } else if (two && fieldRe.test(two) && !part0 && !part1) {
      out.push({ kind: 'label', text: two, labelType: nightlyLabelType_(two) });
      i += 1;
    } else {
      out.push(items[i]);
    }
  }
  return out;
}

function nightlyRebuildOcrLines_(lines) {
  var items = nightlyMergeWrappedLabels_(nightlyExpandOcrItems_(lines));
  var out = [];
  var pendingLabels = [];
  var i = 0;

  function flushPair(labels, values) {
    if (!labels.length && !values.length) return;
    if (labels.length && values.length) {
      var paired = nightlyPairLabelValueRuns_(labels, values);
      if (paired) {
        var p;
        for (p = 0; p < paired.lines.length; p++) out.push(paired.lines[p]);
        pendingLabels = paired.unpairedLabels || [];
        if (paired.leftover && paired.leftover.length) {
          var lv;
          for (lv = 0; lv < paired.leftover.length; lv++) out.push(paired.leftover[lv].text);
        }
        return;
      }
    }
    var a, b;
    for (a = 0; a < labels.length; a++) out.push(labels[a].text);
    for (b = 0; b < values.length; b++) out.push(values[b].text);
    pendingLabels = [];
  }

  while (i < items.length) {
    var it = items[i];
    if (it.kind === 'section' || it.kind === 'other') {
      if (pendingLabels.length) {
        var pl;
        for (pl = 0; pl < pendingLabels.length; pl++) out.push(pendingLabels[pl].text);
        pendingLabels = [];
      }
      out.push(it.text);
      i++;
      continue;
    }
    if (it.kind === 'mixed') {
      if (pendingLabels.length) flushPair(pendingLabels, []);
      out.push(it.text);
      i++;
      continue;
    }
    if (it.kind === 'cont') {
      if (pendingLabels.length) {
        pendingLabels[pendingLabels.length - 1].text += ' ' + it.text;
      } else if (out.length && !nightlyLineIsSection_(out[out.length - 1]) && nightlyFindMoneyTokens_(out[out.length - 1]).length === 0) {
        out[out.length - 1] = out[out.length - 1] + ' ' + it.text;
      } else {
        out.push(it.text);
      }
      i++;
      continue;
    }
    if (it.kind === 'label') {
      if (!pendingLabels.length && i + 1 < items.length && items[i + 1].kind === 'value') {
        // often a single label immediately followed by its value
        var one = nightlyPairLabelValueRuns_([it], [items[i + 1]]);
        if (one && one.leftover.length === 0 && one.lines.length === 1) {
          out.push(one.lines[0]);
          i += 2;
          continue;
        }
      }
      pendingLabels.push(it);
      i++;
      continue;
    }
    if (it.kind === 'value') {
      var vals = [];
      while (i < items.length && items[i].kind === 'value') {
        vals.push(items[i]);
        i++;
      }
      var labs = pendingLabels.slice();
      pendingLabels = [];
      flushPair(labs, vals);
      continue;
    }
    out.push(it.text);
    i++;
  }
  if (pendingLabels.length) flushPair(pendingLabels, []);
  return out;
}

function nightlyValueFromMatch_(line, m, nextLines, extractFn) {
  var after = line.slice(m.index + m[0].length);
  var before = line.slice(0, m.index);
  var val = extractFn(after, true);
  if (val != null) return val;
  val = extractFn(after, false);
  if (val != null) return val;
  val = extractFn(before, true);
  if (val != null) return val;
  if (nextLines && nextLines.length) {
    var nxt0 = nextLines[0] == null ? '' : String(nextLines[0]);
    var nxt1 = nextLines.length > 1 && nextLines[1] != null ? String(nextLines[1]) : '';
    if (nightlyLooksLikeLabelLine_(nxt0) && !nightlyLineIsValueOnly_(nxt0)) return null;
    if (nightlyLineIsValueOnly_(nxt0) && nxt1 && nightlyLineIsValueOnly_(nxt1)) return null;
    val = extractFn(nxt0, true);
    if (val != null) return val;
  }
  return null;
}

function nightlyValueNearLabel_(lines, re, skipRe, extractFn) {
  var i, line, m, val, joined, nexts;
  for (i = 0; i < lines.length; i++) {
    line = String(lines[i] || '');
    if (skipRe && skipRe.test(line)) continue;
    m = line.match(re);
    if (!m) continue;
    nexts = [];
    if (i + 1 < lines.length) nexts.push(lines[i + 1]);
    if (i + 2 < lines.length) nexts.push(lines[i + 2]);
    val = nightlyValueFromMatch_(line, m, nexts, extractFn);
    if (val != null) return val;
  }
  for (i = 0; i < lines.length - 1; i++) {
    var a = String(lines[i] || '');
    var b = String(lines[i + 1] || '');
    // Only join two label-like lines (wrapped names). Never join a label to a value line here.
    if (nightlyLineIsValueOnly_(b) || !nightlyLooksLikeLabelLine_(b)) continue;
    joined = a + ' ' + b;
    if (skipRe && skipRe.test(joined)) continue;
    m = joined.match(re);
    if (!m) continue;
    nexts = [];
    if (i + 2 < lines.length) nexts.push(lines[i + 2]);
    if (i + 3 < lines.length) nexts.push(lines[i + 3]);
    val = nightlyValueFromMatch_(joined, m, nexts, extractFn);
    if (val != null) return val;
  }
  return null;
}

function nightlyNormalizeOcrLines_(text) {
  var raw = String(text || '').replace(/\r/g, '\n').replace(/[\u00A0\u2000-\u200B\u3000]/g, ' ');
  raw = raw.replace(/-\s*\n\s*/g, '-');
  var lines = raw.split(/\n+/);
  var cleaned = [];
  for (var i = 0; i < lines.length; i++) {
    var line = String(lines[i] || '').replace(/[ \t]+/g, ' ').trim();
    if (line) cleaned.push(line);
  }
  return cleaned;
}

function nightlySectionIndex_(lines, re) {
  for (var i = 0; i < lines.length; i++) {
    if (re.test(String(lines[i] || ''))) return i;
  }
  return -1;
}

function nightlySliceLines_(lines, start, end) {
  if (start < 0) return [];
  if (end == null || end < 0 || end > lines.length) end = lines.length;
  if (end <= start) return [];
  return lines.slice(start, end);
}

function nightlyHeaderLines_(lines) {
  var cut = nightlySectionIndex_(lines, /breakdown\s*by\s*payment\s*type|breakdown\s*by\s*order\s*type|menu\s*group\s*sales|breakdown\s*by\s*terminal/i);
  return cut < 0 ? lines.slice() : lines.slice(0, cut);
}

function nightlyPaymentLines_(lines) {
  var start = nightlySectionIndex_(lines, /breakdown\s*by\s*payment\s*type/i);
  if (start < 0) return [];
  var end = -1;
  var i;
  for (i = start + 1; i < lines.length; i++) {
    if (/breakdown\s*by\s*order\s*type|menu\s*group\s*sales|breakdown\s*by\s*terminal/i.test(String(lines[i] || ''))) {
      end = i;
      break;
    }
  }
  return nightlySliceLines_(lines, start, end);
}

function nightlyTipsSectionLines_(lines) {
  var start = -1;
  var i;
  for (i = 0; i < lines.length; i++) {
    if (/total\s*tips/i.test(String(lines[i] || ''))) { start = i; break; }
  }
  if (start < 0) return [];
  var endRe = /account\s*receivable|#\s*of\s*orders|other\s*discount|total\s*void|paid\s*out|expected\s*cash|tip\s*out|breakdown\s*by/i;
  var out = [];
  for (i = start; i < lines.length; i++) {
    if (i > start && endRe.test(String(lines[i] || ''))) break;
    out.push(lines[i]);
  }
  return out;
}

function nightlyNormalizeLabel_(s) {
  return String(s || '').replace(/[\u00A0\u2000-\u200B\u3000]/g, ' ').replace(/[ \t]+/g, ' ').trim();
}

function nightlyLabelKey_(s) {
  return nightlyNormalizeLabel_(s).toLowerCase();
}

function nightlyIsColumnHeaderLabel_(s) {
  var k = nightlyLabelKey_(s);
  return k === 'title' || k === 'value';
}

function nightlyIsTotalReportMetadata_(s) {
  var t = nightlyNormalizeLabel_(s);
  var k = nightlyLabelKey_(t);
  if (!t) return true;
  if (nightlyIsColumnHeaderLabel_(t)) return true;
  if (/^printed\s*at\b/.test(k)) return true;
  if (k === 'time' || k === 'merchant' || k === 'merchants') return true;
  if (k === 'total report' || k === 'totals report') return true;
  if (/^powered\s*by\b/.test(k) || /^©/.test(t) || /^copyright\b/i.test(t)) return true;
  if (/^\d{4}[-/.]\d{1,2}[-/.]\d{1,2}/.test(t)) return true;
  if (k === 'from' || k === 'to' || k === 'from to') return true;
  // Order-type lists without an amount, and the header "Order Types" when it has no value.
  if (/\b(DINE_IN|DOORDASH_|UBER_EATS_|GRUBHUB_|ONLINE_PICKUP)\b/.test(t) && nightlyFindMoneyTokens_(t).length === 0 && !nightlyLineIsBareInt_(t)) return true;
  if (/\b[A-Z]{2}\s+\d{5}(?:-\d{4})?\b/.test(t) && nightlyFindMoneyTokens_(t).length === 0) return true;
  if (t.length >= 40 && nightlyFindMoneyTokens_(t).length === 0 && !/^#\s*of\b/i.test(t) && nightlyFindMoneySpans_(t).length === 0) return true;
  return false;
}

function nightlyLabelTakesInt_(s) {
  var k = nightlyLabelKey_(s);
  if (/#\s*of\b/.test(k)) return true;
  if (/(^|\b)(orders?|guests?|voids?|items?)\s*$/.test(k)) return true;
  if (k === 'prepaid card orders' || k === '# of void' || k === 'voided count') return true;
  return false;
}

function nightlyMatchingWrapName_(head, tail) {
  var h = nightlyLabelKey_(head);
  var t = nightlyLabelKey_(tail);
  if (h === 'tax remitted by other' && t === 'platforms') return 'Tax Remitted by Other Platforms';
  if (h === 'voided order' && t === 'amount') return 'Voided Order Amount';
  if (h === 'credit card payment' && t === 'status') return 'Credit Card Payment Status';
  if (h === 'expected cash in' && t === 'drawers') return 'Expected Cash in Drawers';
  return '';
}

function nightlySplitLineToLabelItems_(line) {
  var t = nightlyNormalizeLabel_(line);
  var out = [];
  if (!t) return out;
  if (nightlyIsTotalReportMetadata_(t) && nightlyFindMoneyTokens_(t).length === 0 && !nightlyLineIsBareInt_(t)) {
    return out;
  }
  if (nightlyLineIsValueOnly_(t)) {
    var spans = nightlyFindMoneySpans_(t);
    if (spans.length >= 2) {
      var si;
      for (si = 0; si < spans.length; si++) out.push({ label: '', value: spans[si].n, valueType: 'money' });
      return out;
    }
    if (spans.length === 1 && !nightlyLineIsBareInt_(t)) {
      out.push({ label: '', value: spans[0].n, valueType: 'money' });
      return out;
    }
    if (nightlyLineIsBareInt_(t)) {
      out.push({ label: '', value: parseInt(t, 10), valueType: 'int' });
      return out;
    }
  }
  var moneySpans = nightlyFindMoneySpans_(t);
  if (moneySpans.length === 1) {
    var label = nightlyNormalizeLabel_(t.slice(0, moneySpans[0].start));
    if (label && /[A-Za-z#\u4e00-\u9fff]/.test(label) && !nightlyIsColumnHeaderLabel_(label)) {
      out.push({ label: label, value: moneySpans[0].n, valueType: 'money' });
      return out;
    }
  }
  var intM = t.match(/^(.*[#A-Za-z\u4e00-\u9fff].*?)\s+(\d{1,6})$/);
  if (intM && nightlyFindMoneyTokens_(t).length === 0 && nightlyLooksLikeLabelLine_(intM[1]) && !/^\d{4}[-/.]/.test(intM[1])) {
    var intLabel = nightlyNormalizeLabel_(intM[1]);
    if (!nightlyIsTotalReportMetadata_(intLabel) && !nightlyIsColumnHeaderLabel_(intLabel) && nightlyLabelTakesInt_(intLabel)) {
      out.push({ label: intLabel, value: parseInt(intM[2], 10), valueType: 'int' });
      return out;
    }
  }
  if (nightlyLooksLikeLabelLine_(t) && !nightlyIsColumnHeaderLabel_(t) && !nightlyIsTotalReportMetadata_(t)) {
    out.push({ label: t, value: null, valueType: null });
  }
  return out;
}

function nightlyMergeKnownWrapItems_(items) {
  var out = [];
  var i;
  for (i = 0; i < items.length; i++) {
    var it = items[i];
    var next = (i + 1 < items.length) ? items[i + 1] : null;
    if (it.label && next && next.label) {
      var name = nightlyMatchingWrapName_(it.label, next.label);
      if (name) {
        var val = (it.value != null) ? it.value : next.value;
        var typ = (it.value != null) ? it.valueType : next.valueType;
        var consumed = 1;
        if (val == null && i + 2 < items.length && !items[i + 2].label && items[i + 2].value != null) {
          var after = (i + 3 < items.length) ? items[i + 3] : null;
          // Only attach a following value when it is a single value, not a values run
          // (otherwise Nth-label/Nth-value pairing of the whole equal-count block is used).
          if (!after || after.label) {
            val = items[i + 2].value;
            typ = items[i + 2].valueType;
            consumed = 2;
          }
        }
        out.push({ label: name, value: val, valueType: typ });
        i += consumed;
        continue;
      }
    }
    out.push(it);
  }
  return out;
}

function nightlyDropHeaderOnlyLabels_(items) {
  var out = [];
  var i;
  for (i = 0; i < items.length; i++) {
    var it = items[i];
    var k = it && it.label ? nightlyLabelKey_(it.label) : '';
    // "Order Types" is a header at the top (followed by a type list) and a valued field later.
    if (k === 'order types' && it.value == null) {
      var next = (i + 1 < items.length) ? items[i + 1] : null;
      if (!next || next.label) continue;
    }
    out.push(it);
  }
  return out;
}

function nightlyExactLabelMap_(lines) {
  var items = [];
  var i;
  for (i = 0; i < lines.length; i++) {
    var part = nightlySplitLineToLabelItems_(lines[i]);
    var p;
    for (p = 0; p < part.length; p++) items.push(part[p]);
  }
  items = nightlyDropHeaderOnlyLabels_(items);
  items = nightlyMergeKnownWrapItems_(items);
  var map = {};
  function setLabel_(label, value) {
    if (!label || value == null || value === '') return;
    if (nightlyIsColumnHeaderLabel_(label) || nightlyIsTotalReportMetadata_(label)) return;
    var k = nightlyLabelKey_(label);
    if (Object.prototype.hasOwnProperty.call(map, k)) return;
    map[k] = { label: nightlyNormalizeLabel_(label), value: value };
  }
  i = 0;
  while (i < items.length) {
    var it = items[i];
    if (it.label && it.value != null) {
      setLabel_(it.label, it.value);
      i++;
      continue;
    }
    if (it.label && it.value == null) {
      var labs = [];
      var j = i;
      while (j < items.length && items[j].label && items[j].value == null) {
        labs.push(items[j].label);
        j++;
      }
      var vals = [];
      var k = j;
      while (k < items.length && !items[k].label && items[k].value != null) {
        vals.push(items[k].value);
        k++;
      }
      if (labs.length && vals.length && labs.length === vals.length) {
        var n;
        for (n = 0; n < labs.length; n++) setLabel_(labs[n], vals[n]);
        i = k;
        continue;
      }
      // Unequal label/value block: do not guess. Leave those labels unread.
      i = (vals.length ? k : j);
      continue;
    }
    i++;
  }
  return map;
}

function nightlyMapGet_(map, names) {
  if (!map || !names) return null;
  var i, e;
  for (i = 0; i < names.length; i++) {
    e = map[nightlyLabelKey_(names[i])];
    if (e && e.value != null) return e.value;
  }
  return null;
}

function nightlyIsMenuSifuTotalReport_(lines) {
  var i, t, k;
  for (i = 0; i < (lines || []).length; i++) {
    t = nightlyNormalizeLabel_(lines[i]);
    k = t.toLowerCase();
    if (k === 'total report') return true;
    if (k === 'credit tips' || /^credit\s*tips\b/.test(k)) return true;
    if (/#\s*of\s*voided\s*orders/i.test(t)) return true;
    if (/cash\s*net\s*income/i.test(t)) return true;
    if (/voided\s*item\s*amount/i.test(t)) return true;
    if (/voided\s*order\s*amount/i.test(t)) return true;
  }
  return false;
}

function nightlyByLabelFromMap_(map) {
  var out = {};
  var k;
  for (k in map) {
    if (Object.prototype.hasOwnProperty.call(map, k) && map[k] && map[k].label) out[map[k].label] = map[k].value;
  }
  return out;
}

function parseMenuSifuPosReport_(text) {
  var original = nightlyNormalizeOcrLines_(text);
  var map = nightlyExactLabelMap_(original);
  var fields = emptyPosOcrFields_();
  fields.byLabel = nightlyByLabelFromMap_(map);

  fields.netSales = nightlyMapGet_(map, ['Net Sales', '淨銷售總額', '淨銷售']);
  fields.taxAmount = nightlyMapGet_(map, ['Total Tax', '稅額', '營業稅']);
  fields.discountAmount = nightlyMapGet_(map, ['Order Discount', 'Discount Total', '折扣金額']);
  fields.expectedCash = nightlyMapGet_(map, ['Cash Net Income', 'Expected Cash in Drawers', 'Expected Cash', 'Drawer Cash', '應有現金']);
  fields.ccBatchTotal = nightlyMapGet_(map, ['Credit Sales', '信用卡批次總額']);
  // v59：Email Bot 存進 Drive 的 PDF 把 MenuSifu 原信「Total Tips 底下的 Credit Card」攤平成「Total Tips — Credit Card」，這個標籤也算 Credit Tips。
  fields.ccTips = nightlyMapGet_(map, ['Credit Tips', 'Credit Card Tips', '信用卡小費', 'Total Tips — Credit Card', 'Total Tips - Credit Card', 'Total Tips – Credit Card']);
  // v69（Todd 12/6 23:12）：Cash Tips 也認「Total Tips — Cash」（—、–、- 都可以）；「Total Tips — Cash Drawer」是另一行，不算。
  fields.cashTips = nightlyMapGet_(map, ['Cash Tips', '現金小費', 'Total Tips — Cash', 'Total Tips – Cash', 'Total Tips - Cash']);
  fields.ccTipsPos = nightlyMapGet_(map, ['Total Tips — POS&Other', 'Total Tips – POS&Other', 'Total Tips - POS&Other', 'Total Tips — POS & Other', 'Total Tips - POS & Other']);
  fields.ccTipsOnline = nightlyMapGet_(map, ['Total Tips — Online Order', 'Total Tips – Online Order', 'Total Tips - Online Order']);
  fields.voidCount = nightlyMapGet_(map, ['# of Voided Orders', '# of Void', '作廢張數']);
  fields.voidAmount = nightlyMapGet_(map, ['Voided Order Amount', 'Total Void', '作廢總金額']);
  // v69（Todd 12/6 23:08）：畫面上只留一組 Void。Number of Void ＝ PDF 的「# of Void」或「Number of Void」（舊的「# of Voided Items」當備援）；
  // Total Void ＝ PDF 的「Total Void」（舊的「Voided Item Amount」當備援）。上面的 voidCount／voidAmount 解析不動（照舊寫進原本的欄位）。
  fields.voidItemCount = nightlyMapGet_(map, ['# of Void', 'Number of Void', '# of Voided Items']);
  fields.voidItemAmount = nightlyMapGet_(map, ['Total Void', 'Voided Item Amount']);

  // Old Totals Report / messy photo OCR: keep the previous near-label + rebuild path
  // only to fill keys the exact-label map did not find. Never used for the new Total Report
  // (positional rebuild must not slide another label's value into a field).
  if (!nightlyIsMenuSifuTotalReport_(original)) {
    var rebuilt = nightlyRebuildOcrLines_(original);
    var legacy = nightlyMergeLegacyPosFields_(nightlyParsePosFieldsLegacy_(rebuilt), nightlyParsePosFieldsLegacy_(original));
    var keys = ['netSales','taxAmount','discountAmount','expectedCash','ccBatchTotal','cashTips','ccTips','ccTipsPos','ccTipsOnline','voidCount','voidAmount','voidItemCount','voidItemAmount'];
    var ki, key;
    for (ki = 0; ki < keys.length; ki++) {
      key = keys[ki];
      if (fields[key] == null && legacy[key] != null) fields[key] = legacy[key];
    }
  }
  nightlyApplyTipsSliceFallbacks_(fields, original);
  return fields;
}

/** v69：前面的查法都沒找到時，才到「Total Tips」那一小段（nightlyTipsSectionLines_）找 Cash／POS&Other／Online Order；Cash Drawer 排除。
 *  有 POS&Other／Online Order 任一行 → Credit Tips ＝ 兩者相加；都沒有（舊報表）→ Credit Tips 維持前面解析到的（Total Tips — Credit Card），兩格留空。 */
function nightlyApplyTipsSliceFallbacks_(fields, lines) {
  var tips = nightlyTipsSectionLines_(lines || []);
  if (tips.length) {
    if (fields.cashTips == null) {
      fields.cashTips = nightlyValueNearLabel_(tips, /total\s*tips\s*[\u2014\u2013-]\s*cash\b(?!\s*drawer)/i, /cash\s*drawer/i, nightlyExtractMoneyToken_);
    }
    if (fields.cashTips == null) {
      fields.cashTips = nightlyValueNearLabel_(tips, /^\s*cash(?![\w(])(?!\s*drawer)/i, /drawer|tips|credit/i, nightlyExtractMoneyToken_);
    }
    if (fields.ccTipsPos == null) {
      fields.ccTipsPos = nightlyValueNearLabel_(tips, /pos\s*&\s*other/i, null, nightlyExtractMoneyToken_);
    }
    if (fields.ccTipsOnline == null) {
      fields.ccTipsOnline = nightlyValueNearLabel_(tips, /online\s*order/i, null, nightlyExtractMoneyToken_);
    }
  }
  var split = nightlyCreditTipsFromSplit_(fields.ccTipsPos, fields.ccTipsOnline);
  if (split != null) fields.ccTips = split;
}

function nightlyMergeLegacyPosFields_(primary, fallback) {
  var keys = ['netSales','taxAmount','discountAmount','expectedCash','ccBatchTotal','cashTips','ccTips','ccTipsPos','ccTipsOnline','voidCount','voidAmount','voidItemCount','voidItemAmount'];
  var out = emptyPosOcrFields_();
  var k;
  for (k = 0; k < keys.length; k++) {
    var key = keys[k];
    var a = primary && primary[key];
    var b = fallback && fallback[key];
    if (a != null && b != null && a !== b) {
      out[key] = null;
    } else if (a != null) {
      out[key] = a;
    } else {
      out[key] = b;
    }
  }
  return out;
}

function nightlyParsePosFieldsLegacy_(lines) {
    var header = nightlyHeaderLines_(lines);
    var payment = nightlyPaymentLines_(lines);
    var tips = nightlyTipsSectionLines_(header.length ? header : lines);
    var fields = emptyPosOcrFields_();

    fields.netSales = nightlyValueNearLabel_(header, /(?:total\s+)?net\s*sales?(?:\s*total)?/i, /menu\s*group/i, nightlyExtractMoneyToken_);
    if (fields.netSales == null) {
      fields.netSales = nightlyValueNearLabel_(header, /淨銷售(?:總額)?/i, null, nightlyExtractMoneyToken_);
    }

    fields.taxAmount = nightlyValueNearLabel_(header, /total\s*tax|tax\s*amount|sales\s*tax|tax\s*total/i, /taxable|tax\s*exempt|tax\s*rate|tax\s*id|pre[\s-]*tax/i, nightlyExtractMoneyToken_);
    if (fields.taxAmount == null) {
      fields.taxAmount = nightlyValueNearLabel_(header, /(^|[^A-Za-z])tax([^A-Za-z]|$)/i, /taxable|tax\s*exempt|tax\s*rate|tax\s*id|pre[\s-]*tax/i, nightlyExtractMoneyToken_);
    }
    if (fields.taxAmount == null) {
      fields.taxAmount = nightlyValueNearLabel_(header, /稅額|營業稅/i, /稅率/i, nightlyExtractMoneyToken_);
    }

    fields.discountAmount = nightlyValueNearLabel_(header, /discount\s*total|total\s*discount/i, /order\s*discount|item\s*discount|other\s*discount|discount\s*reason/i, nightlyExtractMoneyToken_);
    if (fields.discountAmount == null) {
      fields.discountAmount = nightlyValueNearLabel_(header, /discounts?(?:\s*amount)?/i, /order\s*discount|item\s*discount|other\s*discount|discount\s*reason/i, nightlyExtractMoneyToken_);
    }
    if (fields.discountAmount == null) {
      fields.discountAmount = nightlyValueNearLabel_(header, /折扣(?:金額|總額)?/i, /折扣原因/i, nightlyExtractMoneyToken_);
    }

    fields.expectedCash = nightlyValueNearLabel_(header, /expected\s*cash(?:\s*in)?(?:\s*drawers?)?/i, null, nightlyExtractMoneyToken_);
    if (fields.expectedCash == null) {
      fields.expectedCash = nightlyValueNearLabel_(header, /cash\s*due(?:\s*amount)?/i, null, nightlyExtractMoneyToken_);
    }
    if (fields.expectedCash == null) {
      fields.expectedCash = nightlyValueNearLabel_(header, /cash\s*in\s*drawers?/i, null, nightlyExtractMoneyToken_);
    }
    if (fields.expectedCash == null) {
      fields.expectedCash = nightlyValueNearLabel_(header, /expected\s*drawers?/i, null, nightlyExtractMoneyToken_);
    }
    if (fields.expectedCash == null) {
      fields.expectedCash = nightlyValueNearLabel_(header, /應有現金|現金應收/i, null, nightlyExtractMoneyToken_);
    }
    if (fields.expectedCash == null) {
      fields.expectedCash = nightlyValueNearLabel_(header, /cash\s*net\s*income/i, null, nightlyExtractMoneyToken_);
    }

    fields.ccTips = nightlyValueNearLabel_(header, /credit\s*card\s*tips/i, null, nightlyExtractMoneyToken_);
    if (fields.ccTips == null) {
      fields.ccTips = nightlyValueNearLabel_(header, /cc\s*tips/i, null, nightlyExtractMoneyToken_);
    }
    if (fields.ccTips == null) {
      fields.ccTips = nightlyValueNearLabel_(header, /card\s*tips/i, null, nightlyExtractMoneyToken_);
    }
    if (fields.ccTips == null) {
      fields.ccTips = nightlyValueNearLabel_(header, /tips\s*\(\s*credit\s*\)/i, null, nightlyExtractMoneyToken_);
    }
    if (fields.ccTips == null) {
      fields.ccTips = nightlyValueNearLabel_(header, /charged\s*tips/i, null, nightlyExtractMoneyToken_);
    }
    if (fields.ccTips == null) {
      fields.ccTips = nightlyValueNearLabel_(header, /信用卡小費/i, null, nightlyExtractMoneyToken_);
    }
    if (fields.ccTips == null) {
      fields.ccTips = nightlyValueNearLabel_(header, /credit\s*tips/i, null, nightlyExtractMoneyToken_);
    }
    if (fields.ccTips == null && tips.length) {
      fields.ccTips = nightlyValueNearLabel_(tips, /credit\s*card(?!\s*\(\s*\d+)/i, /total\s*tips|pos\s*&\s*other|online\s*order|gift\s*card|shared\s*tips/i, nightlyExtractMoneyToken_);
    }

    fields.cashTips = nightlyValueNearLabel_(header, /cash\s*tips?/i, /cash\s*due|cash\s*in\s*drawer|cash\s*drawer|\bcash\s*\(/i, nightlyExtractMoneyToken_);
    if (fields.cashTips == null) {
      fields.cashTips = nightlyValueNearLabel_(header, /現金小費/i, /應有現金|現金應收/i, nightlyExtractMoneyToken_);
    }

    var batchLines = payment.length ? payment : lines;
    fields.ccBatchTotal = nightlyValueNearLabel_(batchLines, /credit\s*card\s*\(\s*\d+\s*\)/i, /tips/i, nightlyExtractMoneyToken_);
    if (fields.ccBatchTotal == null) {
      fields.ccBatchTotal = nightlyValueNearLabel_(batchLines, /credit\s*card\s*(?:batch\s*)?total/i, /tips/i, nightlyExtractMoneyToken_);
    }
    if (fields.ccBatchTotal == null) {
      fields.ccBatchTotal = nightlyValueNearLabel_(batchLines, /(?:credit\s*)?card\s*total/i, /tips/i, nightlyExtractMoneyToken_);
    }
    if (fields.ccBatchTotal == null) {
      fields.ccBatchTotal = nightlyValueNearLabel_(batchLines, /(?:cc|credit)\s*total/i, /tips/i, nightlyExtractMoneyToken_);
    }
    if (fields.ccBatchTotal == null) {
      fields.ccBatchTotal = nightlyValueNearLabel_(batchLines, /batch\s*total/i, /tips/i, nightlyExtractMoneyToken_);
    }
    if (fields.ccBatchTotal == null) {
      fields.ccBatchTotal = nightlyValueNearLabel_(batchLines, /credit\s*sales/i, /tips/i, nightlyExtractMoneyToken_);
    }
    if (fields.ccBatchTotal == null) {
      fields.ccBatchTotal = nightlyValueNearLabel_(batchLines, /信用卡(?:批次)?總額|刷卡總額/i, /小費/i, nightlyExtractMoneyToken_);
    }

    fields.voidCount = nightlyValueNearLabel_(header, /#\s*of\s*voided\s*orders/i, /#\s*of\s*voided\s*items/i, nightlyExtractIntToken_);
    if (fields.voidCount == null) {
      fields.voidCount = nightlyValueNearLabel_(header, /#\s*of\s*voids?|voids?\s*#|#\s*voids?/i, /#\s*of\s*orders|#\s*of\s*voided\s*items/i, nightlyExtractIntToken_);
    }
    if (fields.voidCount == null) {
      fields.voidCount = nightlyValueNearLabel_(header, /void(?:ed)?\s*count/i, /#\s*of\s*orders|#\s*of\s*voided\s*items/i, nightlyExtractIntToken_);
    }
    if (fields.voidCount == null) {
      fields.voidCount = nightlyValueNearLabel_(header, /作廢(?:張數|筆數)/i, /作廢(?:總)?金額/i, nightlyExtractIntToken_);
    }
    if (fields.voidCount == null) {
      fields.voidCount = nightlyValueNearLabel_(header, /(^|[^A-Za-z])void(?:ed)?s?([^A-Za-z]|$)/i, /void(?:ed)?\s*amount|void(?:ed)?\s*total|total\s*void|void(?:ed)?\s*reason|#\s*of\s*orders|#\s*of\s*voided\s*items/i, nightlyExtractIntToken_);
    }

    // v69：「# of Void」「Number of Void」要用字界（\b）——不能吃到「# of Voided Orders／Items」。
    fields.voidItemCount = nightlyValueNearLabel_(header, /(?:#|number)\s*of\s*void\b/i, /#\s*of\s*orders|(?:#|number)\s*of\s*voided/i, nightlyExtractIntToken_);
    if (fields.voidItemCount == null) {
      fields.voidItemCount = nightlyValueNearLabel_(header, /#\s*of\s*voided\s*items/i, /#\s*of\s*voided\s*orders/i, nightlyExtractIntToken_);
    }

    fields.voidAmount = nightlyValueNearLabel_(header, /voided\s*order(?:\s*amount)?/i, /voided\s*item|#\s*of\s*voided\s*orders/i, nightlyExtractMoneyToken_);
    if (fields.voidAmount == null) {
      fields.voidAmount = nightlyValueNearLabel_(header, /total\s*void/i, /voided\s*item/i, nightlyExtractMoneyToken_);
    }
    if (fields.voidAmount == null) {
      fields.voidAmount = nightlyValueNearLabel_(header, /void(?:ed)?\s*amount/i, /voided\s*item/i, nightlyExtractMoneyToken_);
    }
    if (fields.voidAmount == null) {
      fields.voidAmount = nightlyValueNearLabel_(header, /void(?:ed)?\s*total/i, /voided\s*item/i, nightlyExtractMoneyToken_);
    }
    if (fields.voidAmount == null) {
      fields.voidAmount = nightlyValueNearLabel_(header, /作廢(?:總)?金額/i, null, nightlyExtractMoneyToken_);
    }
    fields.voidItemAmount = nightlyValueNearLabel_(header, /total\s*void\b/i, /voided\s*(?:item|order)/i, nightlyExtractMoneyToken_);
    if (fields.voidItemAmount == null) {
      fields.voidItemAmount = nightlyValueNearLabel_(header, /voided\s*item\s*amount/i, /voided\s*order/i, nightlyExtractMoneyToken_);
    }
    return fields;
}


// ===================== v37 出勤系統：補打卡、半月工時、新增員工 =====================
/**
 * 員工自己打卡在獨立的「五味鼎 員工打卡」App（獨立 Apps Script 專案），但它寫的是同一個資料庫「五味鼎 Daily Check 資料庫」的
 * 「員工」「打卡」分頁（v37 當時兩邊是同一份資料庫試算表；v90 起本檔不再開那份試算表，打卡改用 Employee Master／Check-in Record），所以 Daily Check 後端可以直接讀寫，不用另開分頁。
 * 出勤系統只給 owner／manager／supervisor（沿用主畫面項目 id 'checkin'；每個函式都在伺服器檢查，不只是隱藏按鈕）：
 *   - 補打卡 submitManualPunch：主管替員工補一筆上班／下班。員工必須在「員工名單」裡（員工分頁＋打卡分頁出現過的人）。
 *     寫入「打卡」分頁新的一列：結果＝補登、驗證方式＝補打卡、原因＝補打卡原因、補登人、補登時間。只新增列，不改、不刪既有打卡。
 *   - 半月工時 getHalfMonthHours：讀「員工」「打卡」（唯讀）。期間＝每月 1–15 日（第一期）、16 日–月底（第二期）。
 *     每人把打卡依時間順序「上班→下班」配對（可跨午夜；上班與下班相隔超過 MAX_SHIFT_HOURS 小時不配對），配不到的列「待補」，不猜。
 *   - 新增員工 saveAttendanceEmployee（c8 改；v91 起寫 Mac checkin_employees）：只新增一列（見下方 c8 區塊）。
 *   - 登入帳號下拉 listLoginAccounts：叫貨系統（登入資料庫）沒有給 Daily Check 的帳號清單端點（listAccounts 只限叫貨系統主管工作階段），
 *     所以這裡只列「Daily Check 看得到的帳號」：opening_checks 裡出現過的登入帳號＋指令碼屬性 DASHBOARD_STORE_MAP 的帳號。唯讀。
 * 依表頭名稱讀寫；缺的表頭補在最後，不重排、不刪既有欄與分頁。
 */
var PUNCH_TAB_NAME = '打卡';
var EMPLOYEE_TAB_NAME = '員工';
var PUNCH_HEADERS = ['日期', '時間', '店別', '工號', '員工姓名', '類型', '結果', '原因', '臉部比對', '定位', '裝置備註', '測試', '驗證方式', '補登人', '補登時間'];
var ATT_EMPLOYEE_HEADERS = ['登錄時間', '店別', '工號', '名', '姓', '員工姓名', '語言', '動作', '裝置備註', '測試', '性別', '登錄者', '對應登入帳號'];
var PUNCH_TYPES = { '上班': '上班', '下班': '下班' };
var PUNCH_OK_RESULTS = { '成功': 1, '補登': 1 };
var MANUAL_PUNCH_MAX_DAYS_BACK = 45;
var MANUAL_PUNCH_METHOD = '補打卡';
var MAX_SHIFT_HOURS = 16;
var ATT_LANGS = { zh: 1, en: 1, es: 1 };

function punchSanitizeText_(v, maxLen) {
  var s = String(v == null ? '' : v).replace(/[\u0000-\u001f\u007f]/g, ' ').replace(/\s+/g, ' ').trim();
  while (s && /^[=+\-@]/.test(s)) s = s.slice(1).trim();
  if (maxLen && s.length > maxLen) s = s.slice(0, maxLen);
  return s;
}

function punchNormalizeTime_(v) {
  var m = String(v == null ? '' : v).trim().match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?$/);
  if (!m) return '';
  var h = Number(m[1]), mi = Number(m[2]), s = Number(m[3] || 0);
  if (h > 23 || mi > 59 || s > 59) return '';
  function z(n) { return (n < 10 ? '0' : '') + n; }
  return z(h) + ':' + z(mi) + ':' + z(s);
}

function punchDayDiff_(a, b) {
  var pa = a.split('-'), pb = b.split('-');
  return Math.round((Date.UTC(+pb[0], +pb[1] - 1, +pb[2]) - Date.UTC(+pa[0], +pa[1] - 1, +pa[2])) / 86400000);
}

/** 店名正規化成 Daily Check 店 id（plano／lewisville／fortworth），認不得回傳 ''。 */
function punchStoreId_(label) {
  var s = String(label || '').trim().toLowerCase();
  if (s.indexOf('plano') === 0) return 'plano';
  if (s.indexOf('lewisville') === 0) return 'lewisville';
  if (s.indexOf('fort worth') === 0 || s.indexOf('fortworth') === 0) return 'fortworth';
  return '';
}

function punchSeconds_(t) {
  var m = String(t || '').match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?$/);
  return m ? Number(m[1]) * 3600 + Number(m[2]) * 60 + Number(m[3] || 0) : null;
}

function punchGenderValue_(g) {
  var s = String(g == null ? '' : g).trim().toUpperCase();
  if (s === 'M' || s === '男') return '男';
  if (s === 'F' || s === '女') return '女';
  return '';
}

/**
 * 純函式：員工名單（打卡 App 的員工）。員工分頁每次登錄／更新都是新的一列 → 同店同工號取最後一列；
 * 欄位空白時沿用較早一列的值（例如舊版沒有性別）。員工分頁沒有、但在打卡分頁出現過的人也列入（source = 'punch'）。
 * 「測試」欄有值的列一律略過。
 */
function attendanceRoster_(employees, punches) {
  var map = {}, order = [];
  function get(sid, id) {
    var k = sid + '|' + id;
    if (!map[k]) { map[k] = { store: sid, employeeId: id, name: '', firstName: '', lastName: '', gender: '', lang: '', account: '', source: '', lastAction: '' }; order.push(k); }
    return map[k];
  }
  (employees || []).forEach(function (e) {
    if (String(e['測試'] || '').trim()) return;
    var id = punchSanitizeText_(e['工號'], 40);
    var sid = punchStoreId_(e['店別']);
    if (!id || !sid) return;
    var r = get(sid, id);
    r.source = 'employee';
    if (e._required != null) r.required = e._required;
    if (e['店別']) r.storeLabel = String(e['店別']).trim();
    var first = String(e['名'] || '').trim(), last = String(e['姓'] || '').trim();
    if (first) r.firstName = first;
    if (last) r.lastName = last;
    var nm = String(e['員工姓名'] || ((first + ' ' + last).trim())).trim();
    if (nm) r.name = nm;
    var g = punchGenderValue_(e['性別']);
    if (g) r.gender = g;
    if (ATT_LANGS[String(e['語言'] || '').trim()]) r.lang = String(e['語言']).trim();
    if (String(e['對應登入帳號'] || '').trim()) r.account = String(e['對應登入帳號']).trim();
    if (String(e['動作'] || '').trim()) r.lastAction = String(e['動作']).trim();
  });
  (punches || []).forEach(function (p) {
    if (String(p['測試'] || '').trim()) return;
    var id = punchSanitizeText_(p['工號'], 40);
    var sid = punchStoreId_(p['店別']);
    if (!id || !sid) return;
    var k = sid + '|' + id;
    if (!map[k]) get(sid, id).source = 'punch';
    if (!map[k].name && p['員工姓名']) map[k].name = String(p['員工姓名']).trim();
  });
  return order.map(function (k) {
    var r = map[k];
    if (!r.name) r.name = (r.firstName + ' ' + r.lastName).trim();
    return r;
  }).sort(function (a, b) {
    return a.store.localeCompare(b.store) || String(a.name).localeCompare(String(b.name), 'zh-Hant') || a.employeeId.localeCompare(b.employeeId);
  });
}

function attendanceStoresList_() {
  return STORES.map(function (s) { return { id: s.id, name: s.shortName || s.name }; });
}

/** 出勤系統開啟時一次讀：員工名單（補打卡下拉、新增員工的重複檢查）＋伺服器的今天（America/Chicago）。owner／manager／supervisor。 */
function getAttendanceRoster(token) {
  try {
    var session = loadSession_(token);
    if (!session) return fail_('NO_SESSION');
    var denied = denyUnlessHomeItem_(session, 'checkin');
    if (denied) return denied;
    var roster = attendanceRoster_(attendanceEmployeesFromMaster_(), ckrReadPunches_(ckrOpen_()));   // v91：兩者都讀 Mac；任一讀不到 → 錯誤（不顯示少一半的名單）
    return { ok: true, stores: attendanceStoresList_(), employees: roster, today: Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd') };
  } catch (err) {
    Logger.log('getAttendanceRoster error: %s', errMsg_(err));
    return attMacFail_(err, '無法讀取員工名單');
  }
}

/**
 * 純函式：Daily Check 看得到的登入帳號。rows = opening_checks 的 {登入帳號, 檢查人, 角色, 店名}（舊到新）；storeMap = DASHBOARD_STORE_MAP（帳號→店）。
 * 同帳號取最後一列。回傳 [{account_id, display_name, role, storeId, storeName}]。
 */
function loginAccountsFromRows_(rows, storeMap) {
  var map = {}, order = [];
  function get(id) { if (!map[id]) { map[id] = { account_id: id, display_name: '', role: '', storeId: '', storeName: '' }; order.push(id); } return map[id]; }
  (rows || []).forEach(function (r) {
    var id = punchSanitizeText_(r['登入帳號'], 40);
    if (!id) return;
    var a = get(id);
    var nm = punchSanitizeText_(r['檢查人'], 60);
    if (nm) a.display_name = nm;
    var role = String(r['角色'] || '').trim().toLowerCase();
    if (role) a.role = role;
    var st = findStore_(String(r['店名'] || '').trim());
    if (st) { a.storeId = st.id; a.storeName = st.shortName || st.name; }
  });
  Object.keys(storeMap || {}).forEach(function (k) {
    var id = punchSanitizeText_(k, 40);
    if (!id) return;
    var a = get(id);
    var st = findStore_(String(storeMap[k] || '').trim());
    if (st && !a.storeId) { a.storeId = st.id; a.storeName = st.shortName || st.name; }
  });
  return order.map(function (id) { return map[id]; }).sort(function (a, b) { return a.account_id.localeCompare(b.account_id); });
}

/** 登入帳號原始列（資料庫 opening_checks 分頁的 登入帳號／檢查人／角色／店名，舊到新）。只讀。v37 新增員工下拉與 v38 會議秘書與會者共用。 */
function loginAccountRowsFromSheet_(ss) {
  var sh = null;   // v86：opening_checks 只在 Mac Postgres；連不上 → 當作沒有資料（登入／會議功能照常）
  try { sh = dailyPgSheet_('opening'); } catch (eV86) { Logger.log('loginAccountRowsFromSheet_ v86: %s', errMsg_(eV86)); sh = null; }
  var rows = [];
  if (sh && sh.getLastRow() >= 2) {
    var n = sh.getLastRow() - 1;
    var hdr = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getDisplayValues()[0].map(function (h) { return String(h || '').trim(); });
    var cols = {};
    ['登入帳號', '檢查人', '角色', '店名'].forEach(function (h) {
      var i = hdr.indexOf(h);
      if (i >= 0) cols[h] = sh.getRange(2, i + 1, n, 1).getDisplayValues();
    });
    if (cols['登入帳號']) {
      for (var r = 0; r < n; r++) {
        var o = {};
        Object.keys(cols).forEach(function (h) { o[h] = cols[h][r][0]; });
        rows.push(o);
      }
    }
  }
  return rows;
}

/** 新增員工的「登入資料庫」下拉。唯讀。 */
function listLoginAccounts(token) {
  try {
    var session = loadSession_(token);
    if (!session) return fail_('NO_SESSION');
    var denied = denyUnlessHomeItem_(session, 'checkin');
    if (denied) return denied;
    var rows = loginAccountRowsFromSheet_(null);   // v90：只讀 Mac（不開試算表）
    var storeMap = {};
    try { var raw = getProp_(DASHBOARD_STORE_MAP_PROP); if (raw) storeMap = JSON.parse(raw) || {}; } catch (e0) { storeMap = {}; }
    return { ok: true, accounts: loginAccountsFromRows_(rows, storeMap), source: 'opening_checks + DASHBOARD_STORE_MAP' };
  } catch (err) {
    Logger.log('listLoginAccounts error: %s', errMsg_(err));
    return fail_('SERVER_ERROR', '無法讀取登入帳號');
  }
}

// ===================== v91：出勤系統改讀寫 Mac（Todd 2026-12-10：Daily Check 出勤系統停用 Google Sheet，和員工打卡 App c30 一起上線）=====================
// 讀：/checkin/employees、/checkin/punches（c30 的端點，原樣）。寫：/checkin/dc_employee_add、/checkin/dc_employee_required、/checkin/dc_punch_add（v91 新增，只給本 App）。
// 網址／token：和本檔其他 Mac 功能相同（xlbMacConfig_：XLB_MAC_URL → MEETING_MAC_RECEIVER_URL；X-Receiver-Token = MEETING_MAC_RECEIVER_TOKEN）。不需要新的指令碼屬性。
// Mac 回傳的 row_nos／rows 排成「和試算表一樣」的二維陣列（第 1 列表頭、第 N 列＝row_no N），既有的解析程式（empMasterParse_、ckrRowsToPunches_…）照用，結果和 v90 讀試算表相同。
// Mac 連不上 → 丟 MAC_DB_READ_UNAVAILABLE（讀）／MAC_DB_UNAVAILABLE（寫，什麼都沒存）。絕不改讀試算表。
function checkinMacGrid_(path, body) {
  var r = dailyMacCall_(path, body || {});
  if (!r.ok) throw new Error(r.code === 'DAILY_DB_NOT_CONFIGURED' ? 'MAC_DB_READ_UNAVAILABLE (not configured)' : 'MAC_DB_READ_UNAVAILABLE');
  var b = r.body || {};
  if (!Array.isArray(b.headers) || !Array.isArray(b.rows) || !Array.isArray(b.row_nos) || b.rows.length !== b.row_nos.length) throw new Error('MAC_DB_READ_UNAVAILABLE (bad shape)');
  var headers = b.headers.map(function (h) { return String(h == null ? '' : h).trim(); });
  var values = [headers], lastRow = 1;
  for (var i = 0; i < b.rows.length; i++) {
    var n = parseInt(b.row_nos[i], 10);
    if (!(n >= 2)) continue;
    values[n - 1] = (b.rows[i] || []).map(function (v) { return v == null ? '' : String(v); });
    if (n > lastRow) lastRow = n;
  }
  for (var k = 1; k < lastRow; k++) if (!values[k]) values[k] = [];
  return { headers: headers, values: values, lastRow: lastRow };
}

/** 出勤系統的錯誤 → 前端訊息：Mac 連不上用固定三語訊息（MAC_DB_READ_UNAVAILABLE／MAC_DB_UNAVAILABLE），其他用原本的中文訊息。 */
function attMacFail_(err, fallbackMsg) {
  var m = String(errMsg_(err) || '').match(/\bMAC_DB_(READ_UNAVAILABLE|UNAVAILABLE)\b/);
  return m ? fail_('MAC_DB_' + m[1], 'MAC_DB_' + m[1]) : fail_('SERVER_ERROR', fallbackMsg);
}

/** Mac 寫入（/checkin/dc_*）。回 {ok:true, body} 或 {ok:false, http, serverError}。永遠不丟例外。 */
function checkinMacWrite_(path, body) {
  var payload = body || {};
  payload.app_version = APP_VERSION;
  return dailyMacCall_(path, payload);
}
// ===================== end v91 helpers =====================

// ===================== c8：新增員工 → 員工名單（v91 起在 Mac checkin_employees；v90 以前是 Employee Master 試算表）=====================
/**
 * 「新增員工」不再寫 Daily Check 資料庫的「員工」分頁，改成「只新增一列」到 Employee Master（員工打卡 App c7 讀的同一份名單）。
 * 規則（Mango／Todd 2026-12-03）：
 *  - 只在最後新增一列，只寫 A–J 十欄；絕不改、不刪既有列；不碰「Check-in Record」（打卡紀錄表）。
 *  - 員工編號（Employee ID）＝該店既有編號的下一號（同店編號前綴由名單資料推得，不寫死；數字 = 該前綴目前最大 +1，沿用 4 位數）。
 *    伺服器在 LockService 鎖內重新計算，表單顯示的只是預覽，使用者不能改。
 *  - 可選的店 = 名單裡已經有編號的店（資料推得）；名單裡沒有列的店（例如 Fort Worth）不能選，等名單有該店的列就自動開放。
 *  - Check-in Required 一律 'Y'；Location 空白；不知道的欄位寫「待補」。
 * 要換成別的寫法（欄位、編號規則）只需改這一段的常數與 empMasterBuildRow_ / empMasterNextIds_。
 */
// v91：員工名單在 Mac Postgres public.checkin_employees（和員工打卡 App c30 共用；欄名＝原 Employee Master 表頭）。本檔不再開 Employee Master 試算表。
var EMP_MASTER_HEADERS = ['Employee ID', 'First Name', 'Last Name', 'Gender', 'Date of Birth', 'Start Date', 'Store', 'Location', 'Check-in Required', 'Job Title'];
var EMP_MASTER_GENDERS = ['Male', 'Female', '待補'];
var EMP_MASTER_TITLES = ['boss', 'manager', 'supervisor', 'employee', 'waiter', '待補'];
var EMP_MASTER_REQUIRED_VALUE = 'Y';
var EMP_MASTER_UNKNOWN = '待補';
var EMP_MASTER_DOB_NOYEAR_SUFFIX = '（年份待補）';
/** 完整出生日期寫法：'MM/DD/YYYY'（與既有「MM/DD（年份待補）」一致；Mango 若要別的寫法只改這一行）。 */
var EMP_MASTER_DOB_FULL_FORMAT = 'MM/DD/YYYY';

function empMasterPad_(n, w) { var s = String(n); while (s.length < w) s = '0' + s; return s; }

/** 解析 Employee Master 二維陣列（含表頭）。表頭十欄必須都在、且都在 A–J 內。 */
function empMasterParse_(values) {
  if (!values || !values.length) return { ok: false, error: 'EMPTY' };
  var hdr = values[0].map(function (h) { return String(h == null ? '' : h).trim(); });
  var idx = {}, missing = [];
  EMP_MASTER_HEADERS.forEach(function (h, i) {
    var at = hdr.indexOf(h);
    if (at < 0 || at > 9) missing.push(h); else idx[h] = at;
  });
  if (missing.length) return { ok: false, error: 'MISSING_HEADERS: ' + missing.join(', ') };
  var rows = [];
  for (var r = 1; r < values.length; r++) {
    var row = values[r] || [];
    var id = String(row[idx['Employee ID']] == null ? '' : row[idx['Employee ID']]).trim();
    var store = String(row[idx['Store']] == null ? '' : row[idx['Store']]).trim();
    if (!id && !store && !String(row[idx['First Name']] || '').trim()) continue;
    rows.push({ row: r + 1, id: id, store: store });
  }
  return { ok: true, idx: idx, rows: rows };
}

/**
 * 從名單資料推出「可新增的店」：同一個 Store 文字、所有編號都長得像 'PP-NNNN' 且前綴只有一種、前綴不與別的店共用。
 * 回傳 [{ label, storeId, prefix, count, max, next }]（next 是下一個編號字串）。有問題的店不列入，原因放在 skipped。
 */
function empMasterNextIds_(parsed) {
  var byStore = {}, order = [], prefixStores = {}, maxByPrefix = {}, widthByPrefix = {};
  parsed.rows.forEach(function (r) {
    var m = r.id.match(/^(.+)-(\d+)$/);
    if (r.store && !byStore[r.store]) { byStore[r.store] = { label: r.store, prefixes: {}, count: 0, bad: 0 }; order.push(r.store); }
    if (!m) { if (r.store) byStore[r.store].bad++; return; }
    var p = m[1], n = Number(m[2]);
    maxByPrefix[p] = Math.max(maxByPrefix[p] || 0, n);
    widthByPrefix[p] = Math.max(widthByPrefix[p] || 0, m[2].length);
    if (r.store) { byStore[r.store].prefixes[p] = 1; byStore[r.store].count++; (prefixStores[p] = prefixStores[p] || {})[r.store] = 1; }
  });
  var stores = [], skipped = [];
  order.forEach(function (label) {
    var s = byStore[label], ps = Object.keys(s.prefixes);
    if (ps.length !== 1) { skipped.push({ label: label, reason: ps.length ? 'MULTIPLE_PREFIXES' : 'NO_IDS' }); return; }
    var p = ps[0];
    if (Object.keys(prefixStores[p]).length !== 1) { skipped.push({ label: label, reason: 'PREFIX_SHARED' }); return; }
    var w = Math.max(4, widthByPrefix[p]);
    stores.push({ label: label, storeId: punchStoreId_(label), prefix: p, count: s.count, max: maxByPrefix[p], next: p + '-' + empMasterPad_(maxByPrefix[p] + 1, w) });
  });
  return { stores: stores, skipped: skipped };
}

function empMasterGender_(g) {
  var s = String(g == null ? '' : g).trim().toLowerCase();
  if (s === 'male' || s === 'm' || s === '男') return 'Male';
  if (s === 'female' || s === 'f' || s === '女') return 'Female';
  return EMP_MASTER_UNKNOWN;
}

function empMasterDaysIn_(m, y) { return [31, (y && ((y % 4 === 0 && y % 100 !== 0) || y % 400 === 0)) || !y ? 29 : 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31][m - 1]; }

/** 出生日期：月日年全空 → 待補；月日有、年空 → 'MM/DD（年份待補）'；全有 → 完整日期。回傳 { value } 或 { error }。 */
function empMasterDob_(p, todayYear) {
  var m = String(p.dobMonth == null ? '' : p.dobMonth).trim(), d = String(p.dobDay == null ? '' : p.dobDay).trim(), y = String(p.dobYear == null ? '' : p.dobYear).trim();
  if (!m && !d && !y) return { value: EMP_MASTER_UNKNOWN };
  if (!m || !d) return { error: '出生日期請同時選月和日（不知道就都不要選）' };
  if (!/^\d{1,2}$/.test(m) || !/^\d{1,2}$/.test(d)) return { error: '出生日期格式不對' };
  var mi = Number(m), di = Number(d), yi = 0;
  if (mi < 1 || mi > 12) return { error: '出生月份不對' };
  if (y) {
    if (!/^\d{4}$/.test(y)) return { error: '出生年份請輸入 4 位數字' };
    yi = Number(y);
    if (yi < 1900 || yi > todayYear) return { error: '出生年份不對' };
  }
  if (di < 1 || di > empMasterDaysIn_(mi, yi)) return { error: '出生日不對' };
  var mm = empMasterPad_(mi, 2), dd = empMasterPad_(di, 2);
  if (!y) return { value: mm + '/' + dd + EMP_MASTER_DOB_NOYEAR_SUFFIX };
  return { value: EMP_MASTER_DOB_FULL_FORMAT.replace('MM', mm).replace('DD', dd).replace('YYYY', y) };
}

/** 組出要新增的那一列（A–J，照 EMP_MASTER_HEADERS 順序）。storeInfo = empMasterNextIds_ 的一個店。回傳 { values, summary } 或 { error }。 */
function empMasterBuildRow_(p, storeInfo, todayYmd) {
  p = p || {};
  if (!storeInfo) return { error: '這家店還不能新增員工（員工名單裡沒有這家店的編號）' };
  var first = punchSanitizeText_(p.firstName, 40), last = punchSanitizeText_(p.lastName, 60);
  if (!first || !last) return { error: '請輸入名字和姓氏' };
  var dob = empMasterDob_(p, Number(String(todayYmd).slice(0, 4)));
  if (dob.error) return { error: dob.error };
  var start = String(p.startDate == null ? '' : p.startDate).trim();
  if (start && !/^\d{4}-\d{2}-\d{2}$/.test(start)) return { error: '到職日格式不對' };
  if (start) {
    var sp = start.split('-').map(Number);
    if (sp[1] < 1 || sp[1] > 12 || sp[2] < 1 || sp[2] > empMasterDaysIn_(sp[1], sp[0]) || sp[0] < 2000 || sp[0] > Number(todayYmd.slice(0, 4)) + 1) return { error: '到職日不對' };
  }
  var title = String(p.jobTitle == null ? '' : p.jobTitle).trim();
  if (title && EMP_MASTER_TITLES.indexOf(title) < 0) return { error: '職稱不對' };
  var values = [storeInfo.next, first, last, empMasterGender_(p.gender), dob.value, start || EMP_MASTER_UNKNOWN, storeInfo.label, '', EMP_MASTER_REQUIRED_VALUE, title || EMP_MASTER_UNKNOWN];
  return { values: values, summary: { employeeId: values[0], name: first + ' ' + last, store: storeInfo.label, gender: values[3], dob: values[4], startDate: values[5], jobTitle: values[9], checkinRequired: values[8] } };
}

function empMasterReadAll_() {
  var g = checkinMacGrid_('/checkin/employees', {});   // v91：Mac checkin_employees（不開試算表；連不上 → 丟 MAC_DB_READ_UNAVAILABLE）
  return { values: g.values, lastRow: g.lastRow };
}

/** 新增員工頁開啟時：唯讀。回傳可選的店與各店「下一個員工編號」（只是預覽，儲存時伺服器會重算）。 */
function getEmployeeMasterPreview(token) {
  try {
    var session = loadSession_(token);
    if (!session) return fail_('NO_SESSION');
    var denied = denyUnlessHomeItem_(session, 'checkin');
    if (denied) return denied;
    var data = empMasterReadAll_();
    if (data.error) return fail_('MAC_DB_READ_UNAVAILABLE');
    var parsed = empMasterParse_(data.values);
    if (!parsed.ok) return fail_('SERVER_ERROR', '員工名單（Mac checkin_employees）表頭不對：' + parsed.error);
    var res = empMasterNextIds_(parsed);
    return { ok: true, stores: res.stores.map(function (s) { return { label: s.label, storeId: s.storeId, prefix: s.prefix, next: s.next }; }), skipped: res.skipped, count: parsed.rows.length };
  } catch (err) {
    Logger.log('getEmployeeMasterPreview error: %s', errMsg_(err));
    return attMacFail_(err, '讀不到員工名單，請稍後再試');
  }
}

/** 新增員工（owner／manager／supervisor）：只在 Employee Master「Employees」最後新增一列（A–J）。不改、不刪既有列；不寫 Check-in Record。 */
function saveAttendanceEmployee(token, payload) {
  var session = loadSession_(token);
  if (!session) return fail_('NO_SESSION');
  var denied = denyUnlessHomeItem_(session, 'checkin');
  if (denied) return denied;
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return fail_('BUSY');
  try {
    var data = empMasterReadAll_();
    if (data.error) return fail_('MAC_DB_READ_UNAVAILABLE');
    var parsed = empMasterParse_(data.values);
    if (!parsed.ok) return fail_('SERVER_ERROR', '員工名單（Mac checkin_employees）表頭不對，沒有新增：' + parsed.error);
    var want = String((payload && (payload.store || payload.storeLabel)) || '').trim();
    var storeInfo = null;
    empMasterNextIds_(parsed).stores.forEach(function (s) { if (s.label === want) storeInfo = s; });
    var built = empMasterBuildRow_(payload, storeInfo, Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'));
    if (built.error) return fail_('BAD_REQUEST', built.error);
    var rowObj = {};   // v91：寫 Mac checkin_employees（欄名＝原表頭；伺服器在表鎖內再檢查 Employee ID 沒被用過）
    EMP_MASTER_HEADERS.forEach(function (h, i) { rowObj[h] = built.values[i]; });
    var w = checkinMacWrite_('/checkin/dc_employee_add', { request_id: 'dc-emp-' + Utilities.getUuid(), row: rowObj });
    if (!w.ok) {
      if (w.http === 409) return fail_('BAD_REQUEST', '這個員工編號剛剛被用掉了，沒有新增。請關掉再打開「新增員工」重試');
      if (w.http === 400) return fail_('BAD_REQUEST', '員工資料格式不對，沒有新增（' + (w.serverError || '') + '）');
      return fail_('MAC_DB_UNAVAILABLE');
    }
    var out = built.summary; out.ok = true; out.row = parseInt(w.body.row_no, 10);
    return out;
  } catch (err) {
    Logger.log('saveAttendanceEmployee error: %s', errMsg_(err));
    return attMacFail_(err, '員工資料寫入失敗，請稍後再試');
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}

/**
 * 驗證補打卡資料。today = 'yyyy-MM-dd'（伺服器 America/Chicago）。roster = attendanceRoster_() 結果：
 * 有給就強制「店＋工號」要在員工名單裡，姓名一律用名單上的（不信任前端）。回傳 { values } 或 { error }。
 */
function buildManualPunchValues_(p, session, today, nowStr, roster) {
  p = p || {};
  var store = findStore_(p.storeId || p.store);
  if (!store) return { error: '請選擇店別' };
  var empId = punchSanitizeText_(p.employeeId, 40);
  if (!empId) return { error: '請選擇員工' };
  var name = punchSanitizeText_(p.employeeName, 60);
  if (roster) {
    var found = null;
    roster.forEach(function (r) { if (r.store === store.id && r.employeeId === empId) found = r; });
    if (!found) return { error: '這位員工不在這家店的員工名單裡' };
    name = found.name;
  }
  var type = PUNCH_TYPES[String(p.type || '').trim()];
  if (!type) return { error: '請選擇上班或下班' };
  var date = sanitizeDate_(p.date);
  if (!date) return { error: '請選擇日期' };
  var back = punchDayDiff_(date, today);
  if (back < 0) return { error: '不能補登未來的日期' };
  if (back > MANUAL_PUNCH_MAX_DAYS_BACK) return { error: '只能補登 ' + MANUAL_PUNCH_MAX_DAYS_BACK + ' 天內的打卡' };
  var time = punchNormalizeTime_(p.time);
  if (!time) return { error: '請填寫時間（例如 09:30）' };
  if (back === 0 && time > nowStr.slice(11)) return { error: '不能補登未來的時間' };
  var reason = punchSanitizeText_(p.reason, 120);
  if (!reason) return { error: '請填寫補登原因' };
  var who = punchSanitizeText_((session && (session.display_name || session.account_id)) || '', 40);
  var acct = punchSanitizeText_((session && session.account_id) || '', 40);
  return { values: {
    '日期': date, '時間': time, '店別': store.shortName, '工號': empId, '員工姓名': name, '類型': type,
    '結果': '補登', '原因': reason, '臉部比對': '補登（未比對）', '定位': '補登（未定位）',
    '裝置備註': 'Daily Check 補打卡', '測試': '', '驗證方式': MANUAL_PUNCH_METHOD,
    '補登人': who + (acct && acct !== who ? '（' + acct + '）' : ''), '補登時間': nowStr
  } };
}

/** 補刷卡（owner／manager／supervisor）。v43：員工名單 = Employee Master，紀錄寫進 Check-in Record（只新增一列；表頭缺稽核欄就拒寫）。 */
function submitManualPunch(token, payload) {
  var session = loadSession_(token);
  if (!session) return fail_('NO_SESSION');
  var denied = denyUnlessHomeItem_(session, 'checkin');
  if (denied) return denied;
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return fail_('BUSY');
  try {
    var now = new Date();
    var info = ckrOpen_();
    var missingCols = CKR_MANUAL_AUDIT.filter(function (k) { return info.opt[k] == null; }).map(function (k) { return ckrHeaderNames_(CKR_OPTIONAL[k]).join(' / '); });
    if (missingCols.length) return fail_('BAD_REQUEST', '打卡紀錄（Mac checkin_punches）還沒有稽核欄位（' + missingCols.join('、') + '），補刷卡暫時不能寫入。需要 Todd 同意後新增欄位');
    var punches = ckrReadPunches_(info);
    var roster = attendanceRoster_(attendanceEmployeesFromMaster_(), punches);
    var built = buildManualPunchValues_(payload, session, Utilities.formatDate(now, TZ, 'yyyy-MM-dd'), Utilities.formatDate(now, TZ, 'yyyy-MM-dd HH:mm:ss'), roster);
    if (built.error) return fail_('BAD_REQUEST', built.error);
    var v = built.values;
    var emp = null;
    roster.forEach(function (r) { if (r.employeeId === v['工號'] && r.store === punchStoreId_(v['店別'])) emp = r; });
    if (MANUAL_PUNCH_REQUIRES_CHECKIN && !(emp && emp.required === 'Y')) return fail_('BAD_REQUEST', '這位員工的 Check-in Required 不是 Y');
    var dup = false;
    punches.forEach(function (r) {
      if (r['日期'] === v['日期'] && punchNormalizeTime_(r['時間']) === v['時間'] && r['類型'] === v['類型'] &&
          r['工號'] === v['工號'] && punchStoreId_(r['店別']) === punchStoreId_(v['店別'])) dup = true;
    });
    if (dup) return fail_('BAD_REQUEST', '已經有同一時間的同類型打卡');
    var rec = { date: v['日期'], time: v['時間'], store: (emp && emp.storeLabel) || v['店別'], id: v['工號'], name: v['員工姓名'], type: v['類型'],
      source: CKR_SOURCE_MANUAL, recordedBy: v['補登人'], recordedAt: v['補登時間'], note: v['原因'] };
    var row = ckrBuildRow_(info, rec);
    var rowObj = {};   // v91：寫 Mac checkin_punches（欄名＝原表頭，來源＝補刷卡）
    info.headers.forEach(function (h, i) { if (h) rowObj[h] = row[i]; });
    var w = checkinMacWrite_('/checkin/dc_punch_add', { request_id: 'dc-punch-' + Utilities.getUuid(), row: rowObj });
    if (!w.ok) {
      if (w.http === 400) return fail_('BAD_REQUEST', '補登資料格式不對，沒有寫入（' + (w.serverError || '') + '）');
      return fail_('MAC_DB_UNAVAILABLE');
    }
    var rowNum = parseInt(w.body.row_no, 10);
    return { ok: true, row: rowNum, date: v['日期'], time: v['時間'], store: rec.store, employeeId: v['工號'], employeeName: v['員工姓名'], type: v['類型'], by: v['補登人'], at: v['補登時間'] };
  } catch (err) {
    Logger.log('submitManualPunch error: %s', errMsg_(err));
    return attMacFail_(err, '補登寫入失敗，請稍後再試');
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}

/** 期間：half = 1（第一期，1–15 日）或 2（第二期，16 日–月底；28／29／30／31 天都照該月實際天數）。 */
function halfMonthRange_(year, month, half) {
  year = Number(year); month = Number(month); half = Number(half);
  if (!(year >= 2020 && year <= 2100) || !(month >= 1 && month <= 12) || (half !== 1 && half !== 2)) return null;
  var last = new Date(Date.UTC(year, month, 0)).getUTCDate();
  function z(n) { return (n < 10 ? '0' : '') + n; }
  var ym = year + '-' + z(month) + '-';
  return half === 1 ? { from: ym + '01', to: ym + '15', label: year + '年' + month + '月 第一期 1–15 日' }
                    : { from: ym + '16', to: ym + z(last), label: year + '年' + month + '月 第二期 16–' + last + ' 日' };
}

function punchDayIndex_(ymd) {
  var p = String(ymd).split('-');
  return Math.round(Date.UTC(+p[0], +p[1] - 1, +p[2]) / 86400000);
}

/**
 * 純函式：員工列＋打卡列 → 每人的班次與總工時。
 * employees / punches：以表頭為鍵的物件陣列（getDisplayValues）。storeFilter：'all' 或店 id。
 * 規則：
 *   - 「測試」欄有任何值（TEST、TEST-MODE…）的列、結果不是 成功／補登 的列、時間或類型看不懂的列一律略過。補登列（結果＝補登或驗證方式＝補打卡）標「補」。
 *   - 每人（同店同工號）把略過後的打卡依「日期＋時間」排序，由前往後配對：上班→下一筆下班。可跨午夜（下班在隔天）。
 *     上班與下班相隔超過 MAX_SHIFT_HOURS 小時，或下班比上班早，都不配對。
 *   - 連續兩筆上班：前一筆上班配不到；下班前沒有上班：這筆下班配不到。配不到的一律列「待補」，工時 0、不猜。
 *   - 班次算在「上班那天」所屬的期間（跨期的夜班算在上班那一期）。期間前一天、後一天的打卡也會讀進來配對，但只顯示屬於本期的班次。
 *   - 總工時＝本期配對成功的班次相加（下班−上班，小數 2 位）。出勤天數＝本期有上班打卡（含待補）的不同日期數。
 *   - 名單＝員工分頁登錄在該店的人＋本期有打卡的人。沒打卡的人 0 小時、0 天。
 */
function computeHalfMonthHours_(employees, punches, range, storeFilter) {
  var all = !storeFilter || storeFilter === 'all';
  var people = {}, order = [];
  function person(sid, id) {
    var k = sid + '|' + id;
    if (!people[k]) { people[k] = { employeeId: id, name: '', stores: {}, events: [] }; order.push(k); }
    return people[k];
  }
  var roster = attendanceRoster_(employees, []);
  roster.forEach(function (r) {
    if (r.source !== 'employee') return;
    if (!all && r.store !== storeFilter) return;
    var p = person(r.store, r.employeeId);
    if (r.name) p.name = r.name;
    var st = findStore_(r.store);
    if (st) p.stores[st.shortName] = 1;
  });
  var winFrom = punchDayIndex_(range.from) - 1, winTo = punchDayIndex_(range.to) + 1;
  (punches || []).forEach(function (r, idx) {
    if (String(r['測試'] || '').trim()) return;
    if (!PUNCH_OK_RESULTS[String(r['結果'] || '').trim()]) return;
    var date = nightlyNormalizeYmd_(r['日期']);
    if (!date) return;
    var di = punchDayIndex_(date);
    if (di < winFrom || di > winTo) return;
    var sid = punchStoreId_(r['店別']);
    if (!sid || (!all && sid !== storeFilter)) return;
    var id = punchSanitizeText_(r['工號'], 40);
    if (!id) return;
    var type = String(r['類型'] || '').trim();
    var sec = punchSeconds_(r['時間']);
    if (sec == null || (type !== '上班' && type !== '下班')) return;
    var p = person(sid, id);
    if (!p.name && r['員工姓名']) p.name = String(r['員工姓名']).trim();
    var st = findStore_(sid);
    if (st) p.stores[st.shortName] = 1;
    p.events.push({ date: date, sec: sec, t: di * 86400 + sec, type: type, idx: idx,
      manual: String(r['結果'] || '').trim() === '補登' || String(r['驗證方式'] || '').trim() === MANUAL_PUNCH_METHOD });
  });
  function hm(sec) { var h = Math.floor(sec / 3600) % 24, m = Math.floor(sec % 3600 / 60); return (h < 10 ? '0' : '') + h + ':' + (m < 10 ? '0' : '') + m; }
  function inRange(d) { return d >= range.from && d <= range.to; }
  var rows = order.map(function (k) {
    var p = people[k];
    p.events.sort(function (a, b) { return a.t - b.t || a.idx - b.idx; });
    var open = null, shifts = [];
    function pending(ev, why) {
      shifts.push({ date: ev.date, sortT: ev.t, checkIn: ev.type === '上班' ? hm(ev.sec) : '', checkOut: ev.type === '下班' ? hm(ev.sec) : '',
        inManual: ev.type === '上班' && ev.manual, outManual: ev.type === '下班' && ev.manual, hours: 0, overnight: false, pending: true, note: '待補（' + why + '）', hasIn: ev.type === '上班' });
    }
    p.events.forEach(function (ev) {
      if (ev.type === '上班') {
        if (open) pending(open, '缺下班');
        open = ev;
      } else if (open && ev.t >= open.t && ev.t - open.t <= MAX_SHIFT_HOURS * 3600) {
        shifts.push({ date: open.date, sortT: open.t, checkIn: hm(open.sec), checkOut: hm(ev.sec), inManual: open.manual, outManual: ev.manual,
          hours: Math.round((ev.t - open.t) / 36) / 100, overnight: ev.date !== open.date, pending: false, note: '', hasIn: true });
        open = null;
      } else {
        if (open) { pending(open, '缺下班'); open = null; }
        pending(ev, '缺上班');
      }
    });
    if (open) pending(open, '缺下班');
    shifts = shifts.filter(function (s) { return inRange(s.date); }).sort(function (a, b) { return a.sortT - b.sortT; });
    var total = 0, pend = 0, manualN = 0, attendDates = {};
    var days = shifts.map(function (s) {
      if (s.pending) pend++; else total += s.hours;
      if (s.inManual || s.outManual) manualN++;
      if (s.hasIn) attendDates[s.date] = 1;
      return { date: s.date, checkIn: s.checkIn, checkOut: s.checkOut, inManual: s.inManual, outManual: s.outManual, hours: s.hours,
        overnight: s.overnight, pending: s.pending, note: s.note };
    });
    return { employeeId: p.employeeId, name: p.name || '待補', store: Object.keys(p.stores).sort().join('、') || '待補', days: days,
      totalHours: Math.round(total * 100) / 100, attendanceDays: Object.keys(attendDates).length, pendingCount: pend, manualCount: manualN };
  });
  rows.sort(function (a, b) { return String(a.store).localeCompare(String(b.store)) || String(a.name).localeCompare(String(b.name), 'zh-Hant') || String(a.employeeId).localeCompare(String(b.employeeId)); });
  return rows;
}

/** 半月工時（唯讀，owner／manager／supervisor）。q = { store: 'all'|'plano'|'lewisville'|'fortworth', year, month, half: 1|2 }。 */
function getHalfMonthHours(token, q) {
  try {
    var session = loadSession_(token);
    if (!session) return fail_('NO_SESSION');
    var denied = denyUnlessHomeItem_(session, 'checkin');
    if (denied) return denied;
    q = q || {};
    var storeFilter = String(q.store || 'all');
    if (storeFilter !== 'all' && !findStore_(storeFilter)) return fail_('STORE_REQUIRED');
    var range = halfMonthRange_(q.year, q.month, q.half);
    if (!range) return fail_('BAD_REQUEST', '請選擇期間');
    var punches = attendancePunchesSafe_();
    if (punches === null) return fail_('MAC_DB_READ_UNAVAILABLE');   // v91：Mac checkin_punches 讀不到
    var rows = computeHalfMonthHours_(attendanceEmployeesFromMaster_(), punches, range, storeFilter);
    var pend = 0;
    rows.forEach(function (r) { pend += r.pendingCount; });
    return { ok: true, store: storeFilter, from: range.from, to: range.to, label: range.label, tz: TZ, pendingTotal: pend, employees: rows };
  } catch (err) {
    Logger.log('getHalfMonthHours error: %s', errMsg_(err));
    return attMacFail_(err, '無法讀取打卡資料');
  }
}
// ===================== v43：補刷卡／半月工時改讀 Employee Master + Check-in Record =====================
/**
 * v43（Todd 2026-12-03）：出勤系統的「員工名單」改讀 Employee Master（Employees 分頁，唯讀），「打卡紀錄」改讀寫 Check-in Record（員工打卡 App c7 同一張表）。
 * 不再讀寫 Daily Check 資料庫的「員工」「打卡」分頁。
 *  - 員工名單：Employee Master 全部員工（不依 Check-in Required 過濾）。原因：半月工時／統計的邏輯不看 Check-in Required；
 *    補刷卡的對象正是「該打卡卻沒打到」的人；而且今天 75 人全是 N，過濾會變成空名單。Check-in Required 只回傳給畫面當標記。
 *  - 讀紀錄：Check-in Record 欄位 Date, Time, Store, Employee ID, Employee Name, Check-in/Check-out type（＋選填 來源／Source）。
 *    type 含 out/下班 → 下班；含 in/上班 → 上班。來源／Source = 補刷卡 → 標「補」。
 *  - 補刷卡寫入：只在最後新增一列，依表頭名稱寫 A–J。必要欄 Date, Time, Store, Employee ID, Employee Name, Check-in/Check-out type（值為 Check-in／Check-out）。
 *    稽核欄接受中文表頭 來源／登記人／登記時間／原因，也接受英文 Source／Recorded By／Recorded At／Note（2026-12-03 實際表頭是中文）。
 *    寫入：來源=補刷卡、登記人、登記時間、原因。缺 來源／登記人／登記時間（或其英文別名）任何一欄就拒寫；程式不會自己加欄。
 *    加欄要 Todd 同意，用 setupCheckinRecordColumnsOnce（需要指令碼屬性 ALLOW_RECORD_COLUMN_SETUP = YES，這個版本不會自動執行）。
 */
// v91：打卡紀錄在 Mac Postgres public.checkin_punches（和員工打卡 App c30 共用；欄名＝原 Check-in Record 表頭）。本檔不再開 Check-in Record 試算表。
var CKR_HEADERS = { date: 'Date', time: 'Time', store: 'Store', id: 'Employee ID', name: 'Employee Name', type: 'Check-in/Check-out type' };
var CKR_OPTIONAL = { source: ['來源', 'Source'], recordedBy: ['登記人', 'Recorded By'], recordedAt: ['登記時間', 'Recorded At'], note: ['原因', 'Note'] };
var CKR_MANUAL_AUDIT = ['source', 'recordedBy', 'recordedAt'];
var CKR_TYPE_IN = 'Check-in';
var CKR_TYPE_OUT = 'Check-out';
var CKR_SOURCE_MANUAL = '補刷卡';
/** 補刷卡是否要求 Check-in Required = Y。false = 不要求（今天全員 N；要改成 c7 的嚴格規則只改這一行）。 */
var MANUAL_PUNCH_REQUIRES_CHECKIN = false;

function ckrNorm_(h) { return String(h == null ? '' : h).trim().toLowerCase().replace(/\s+/g, ' '); }

/** spec 值可以是一個表頭字，或別名陣列（例如 ['來源','Source']）；先寫的優先，缺了才試下一個。 */
function ckrHeaderNames_(specVal) { return Array.isArray(specVal) ? specVal : [specVal]; }

function ckrIndex_(headers, spec) {
  var norm = headers.map(ckrNorm_), idx = {}, missing = [];
  Object.keys(spec).forEach(function (k) {
    var names = ckrHeaderNames_(spec[k]), at = -1, i;
    for (i = 0; i < names.length; i++) { at = norm.indexOf(ckrNorm_(names[i])); if (at >= 0) break; }
    if (at < 0) missing.push(names.join(' / ')); else idx[k] = at;
  });
  return { idx: idx, missing: missing };
}

/** 打開 Check-in Record（只讀表頭）。回傳 { sheet, headers, idx, opt }；必要表頭缺 → throw。 */
function ckrOpen_() {
  var g = checkinMacGrid_('/checkin/punches', { last: 0 });   // v91：Mac checkin_punches（不開試算表）
  var headers = g.headers.slice();
  while (headers.length && !headers[headers.length - 1]) headers.pop();
  var need = ckrIndex_(headers, CKR_HEADERS);
  if (need.missing.length) throw new Error('MAC_DB_READ_UNAVAILABLE (checkin_punches header missing: ' + need.missing.join(', ') + ')');
  return { headers: headers, idx: need.idx, opt: ckrIndex_(headers, CKR_OPTIONAL).idx, values: g.values, lastRow: g.lastRow };
}

/** 純函式：Check-in Record 的資料列 → 出勤系統用的打卡物件（欄名沿用舊「打卡」分頁，computeHalfMonthHours_ 不用改）。 */
function ckrRowsToPunches_(rows, info) {
  var out = [];
  for (var i = 0; i < rows.length; i++) {
    var row = rows[i];
    var g = function (ix) { return ix == null ? '' : String(row[ix] == null ? '' : row[ix]).trim(); };
    var t = g(info.idx.type).toLowerCase();
    var type = /out|下班/.test(t) ? '下班' : (/in|上班/.test(t) ? '上班' : '');
    var date = g(info.idx.date), id = g(info.idx.id);
    if (!date && !id) continue;
    var manual = info.opt.source != null && g(info.opt.source) === CKR_SOURCE_MANUAL;
    out.push({ '日期': date, '時間': g(info.idx.time), '店別': g(info.idx.store), '工號': id, '員工姓名': g(info.idx.name), '類型': type,
      '結果': manual ? '補登' : '成功', '驗證方式': manual ? MANUAL_PUNCH_METHOD : '', '測試': '', _row: i + 2 });
  }
  return out;
}

function ckrReadPunches_(info) {
  if (info.lastRow < 2) return [];
  return ckrRowsToPunches_(info.values.slice(1, info.lastRow), info);
}

/** 純函式：Employee Master 二維陣列 → attendanceRoster_ 吃的「員工」物件（只含 Employee Master 的人；不過濾 Check-in Required）。 */
function empMasterToRosterRows_(values) {
  var parsed = empMasterParse_(values);
  if (!parsed.ok) return { ok: false, error: parsed.error, rows: [] };
  var ix = parsed.idx, out = [];
  for (var r = 1; r < values.length; r++) {
    var row = values[r] || [];
    var g = function (h) { return String(row[ix[h]] == null ? '' : row[ix[h]]).trim(); };
    var id = g('Employee ID');
    if (!id) continue;
    var gender = empMasterGender_(g('Gender'));
    out.push({ '工號': id, '店別': g('Store'), '名': g('First Name'), '姓': g('Last Name'), '員工姓名': (g('First Name') + ' ' + g('Last Name')).trim(),
      '性別': gender === 'Male' ? '男' : (gender === 'Female' ? '女' : ''), '語言': '', '動作': '', '測試': '', _required: g('Check-in Required').toUpperCase() === 'Y' ? 'Y' : 'N', _title: g('Job Title'), _row: r + 1 });
  }
  return { ok: true, rows: out };
}

function attendanceEmployeesFromMaster_() {
  var data = empMasterReadAll_();
  var res = empMasterToRosterRows_(data.values);
  if (!res.ok) throw new Error('MAC_DB_READ_UNAVAILABLE (checkin_employees header: ' + res.error + ')');
  return res.rows;
}

function attendancePunchesSafe_() {
  try { return ckrReadPunches_(ckrOpen_()); } catch (e) { Logger.log('checkin_punches read failed: %s', errMsg_(e)); return null; }
}

/** 純函式：Check-in Record 要新增的一列（依表頭順序）。info = { headers, opt }。 */
function ckrBuildRow_(info, v) {
  var by = {};
  by[CKR_HEADERS.date] = v.date; by[CKR_HEADERS.time] = v.time; by[CKR_HEADERS.store] = v.store; by[CKR_HEADERS.id] = v.id; by[CKR_HEADERS.name] = v.name;
  by[CKR_HEADERS.type] = v.type === '下班' ? CKR_TYPE_OUT : CKR_TYPE_IN;
  var extra = { source: v.source, recordedBy: v.recordedBy, recordedAt: v.recordedAt, note: v.note };
  Object.keys(extra).forEach(function (k) { if (info.opt[k] != null && extra[k] != null) by[info.headers[info.opt[k]]] = extra[k]; });
  return info.headers.map(function (h) { return Object.prototype.hasOwnProperty.call(by, h) ? by[h] : ''; });
}

/** 【只有 Todd 同意後才執行，一次】在 Check-in Record 表頭後面加稽核欄 來源／登記人／登記時間／原因（已有中文或英文別名的不重複加）。要先設指令碼屬性 ALLOW_RECORD_COLUMN_SETUP = YES。這個版本不會自動執行。 */
function setupCheckinRecordColumnsOnce() {
  throw new Error('retired in v91: the Check-in Record sheet is no longer used (打卡紀錄在 Mac checkin_punches，稽核欄已存在).');
}

/** 「要打卡」清單（唯讀）：Employee Master 的人＋Check-in Required。不回傳列號。 */
function getEmployeeMasterList(token) {
  try {
    var session = loadSession_(token);
    if (!session) return fail_('NO_SESSION');
    var denied = denyUnlessHomeItem_(session, 'checkin');
    if (denied) return denied;
    var rows = attendanceEmployeesFromMaster_();
    var list = rows.map(function (e) { return { employeeId: e['工號'], name: e['員工姓名'], store: e['店別'], storeId: punchStoreId_(e['店別']), required: e._required === 'Y', title: e._title }; });
    return { ok: true, employees: list };
  } catch (err) {
    Logger.log('getEmployeeMasterList error: %s', errMsg_(err));
    return attMacFail_(err, '讀不到員工名單，請稍後再試');
  }
}

/**
 * 把勾選的員工設成「要打卡」：只把 Employee Master 該列的 I 欄（Check-in Required）改成 Y。
 * payload = { ids: ['03-0001', …] }（只送「這次新勾選」的）。伺服器在鎖內：重讀名單 → 依 Employee ID 找列（重複或找不到就拒絕那一個）→ 寫之前再讀該列 A 欄確認還是同一個 ID → 只寫 I 欄 = 'Y'。
 * 已經是 Y 的不寫；絕不寫 N；不動其他欄、不新增列、不刪除。
 */
function setEmployeeCheckinRequired(token, payload) {
  var session = loadSession_(token);
  if (!session) return fail_('NO_SESSION');
  var denied = denyUnlessHomeItem_(session, 'checkin');
  if (denied) return denied;
  var ids = (payload && Array.isArray(payload.ids)) ? payload.ids : [];
  var seen = {}, want = [];
  ids.forEach(function (x) { var s = punchSanitizeText_(x, 40); if (s && !seen[s]) { seen[s] = 1; want.push(s); } });
  if (!want.length) return fail_('BAD_REQUEST', '沒有要更新的員工');
  if (want.length > 100) return fail_('BAD_REQUEST', '一次最多更新 100 位');
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return fail_('BUSY');
  try {
    var data = empMasterReadAll_();
    if (data.error) return fail_('MAC_DB_READ_UNAVAILABLE');
    var parsed = empMasterParse_(data.values);
    if (!parsed.ok) return fail_('SERVER_ERROR', '員工名單（Mac checkin_employees）表頭不對，沒有更新：' + parsed.error);
    var colI = parsed.idx['Check-in Required'];
    if (colI !== 8) return fail_('SERVER_ERROR', 'Check-in Required 不在 I 欄，沒有更新');
    var idCol = parsed.idx['Employee ID'];
    var updated = [], unchanged = [], refused = [], writeFailed = false;
    var who = punchSanitizeText_((session && (session.display_name || session.account_id)) || '', 40);
    want.forEach(function (id) {
      var hits = [];
      for (var r = 1; r < data.values.length; r++) if (String((data.values[r] || [])[idCol] == null ? '' : data.values[r][idCol]).trim() === id) hits.push(r + 1);
      if (hits.length !== 1) { refused.push({ id: id, reason: hits.length ? 'DUPLICATE_ID' : 'NOT_FOUND' }); return; }
      var rowNum = hits[0];
      var cur = String((data.values[rowNum - 1] || [])[colI] == null ? '' : data.values[rowNum - 1][colI]).trim().toUpperCase();
      if (cur === 'Y') { unchanged.push(id); return; }
      if (writeFailed) return;
      var w = checkinMacWrite_('/checkin/dc_employee_required', { row_no: rowNum, employee_id: id, value: 'Y', updated_by: who });   // v91：Mac 在同一個交易裡確認該列還是這個 ID 才改
      if (w.ok) { if (parseInt(w.body.updated, 10) === 1) updated.push(id); else unchanged.push(id); return; }
      if (w.http === 409) { refused.push({ id: id, reason: 'ID_MISMATCH' }); return; }
      if (w.http === 404) { refused.push({ id: id, reason: 'NOT_FOUND' }); return; }
      writeFailed = true;
    });
    if (writeFailed) { var f = fail_('MAC_DB_UNAVAILABLE'); f.updated = updated; f.unchanged = unchanged; f.refused = refused; return f; }
    return { ok: true, updated: updated, unchanged: unchanged, refused: refused };
  } catch (err) {
    Logger.log('setEmployeeCheckinRequired error: %s', errMsg_(err));
    return attMacFail_(err, '更新失敗，請稍後再試');
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}
// =================== end v37 出勤系統 ===================


function authorizeDrive() {
  var f = DriveApp.getFolderById('1ssm84lAppM_fvmb4szR2rmRY7cDGYu8u');
  var t = f.createFile('auth_test.txt', 'ok');
  Logger.log('Drive write OK: ' + t.getId());
  t.setTrashed(true);
}

// =====================================================================================
// v38-local：會議秘書 Meeting secretary（後端；v35a 每週會議的後端改版）
// 頁面在 Daily Check 獨立網站（dailycheck.wuweidinchinesecuisine.com，最上層頁面、不在 Apps Script iframe 裡）→ iOS Safari 的 getUserMedia 可用。
// 網站用既有的 {api:'dc', method:'meetingApi', args:[token, 'meeting.xxx', {…}]} 呼叫（與其他功能同一條路、同一個工作階段）。
// 流程（v64，Todd 12/6 電話）：meeting.create（草稿）→ meeting.chunk（錄音中每 30 秒傳一小段，每次呼叫只寫一個小檔）
//   → 每 6 分鐘一個「段」（segment）：前端換一個新的 MediaRecorder 接著錄，舊的那段結束後呼叫 meeting.segment，
//     伺服器把該段的小檔接成一個可獨立播放的音檔存進 Drive（每段約 1.5–3 megabytes，一次呼叫幾秒內完成），
//     並（MEETING_MINUTES_SEGMENT_MODE=on 時）把這段的資訊 POST 給 Meeting Minutes 讓它在背景先處理；
//   → 最多 10 段＝60 分鐘，到 60 分鐘自動結束 → meeting.end（補存最後一段、整場完成，送「meeting_complete」給 Meeting Minutes）。
//   Apps Script 不再轉逐字稿／做摘要／建「Transcript」Google 文件（Todd 12/6 18:40：停建 Transcript Doc；v63 以前的 Gemini 流程停用）；meeting.process 只做「交給 Meeting Minutes」。即時字幕存在列上的 transcript 欄（過長另存 .txt）。
// 儲存位置只由 MEETING_STORAGE 一個設定決定（★ 待 Todd），預設＝早先計畫。
// Drive 資料夾與試算表分頁都只在第一次寫入時才建立（讀取不建立）。絕不碰 LLC 資料夾、不改任何分享設定。Gemini 金鑰只從 Script Properties「GEMINI_API_KEY」讀取。
// =====================================================================================

// ---- 設定（★ = 待 Todd 決定，先用預設值）----
var MEETING_ITEM = 'weekly_meeting';
/** Daily Check 獨立網站（會議秘書頁面所在）。主畫面在 Apps Script 版點「會議秘書」時，用交接碼開這個網址。可用 Script Property DAILYCHECK_SITE_URL 覆寫。 */
var DAILYCHECK_SITE_URL = 'https://dailycheck.wuweidinchinesecuisine.com/';
/**
 * 儲存位置（Todd 12/2 5:39 PM 決定；全部由這個物件決定，要換地方只改這裡）：
 *   Daily Check app 資料夾（parentFolderId，與 photos/ reports/ 同層）底下的「meeting minutes」資料夾，
 *   裡面每個月一個子資料夾（YYYY-MM，例如 2026-12）；每場會議的 錄音、逐字稿（Google 文件）、摘要（Google 文件）都放該月份子資料夾。
 *   索引：獨立的新 Google 試算表「WuWeiDin Meeting Minutes Database」（放在同一個 Daily Check 資料夾，不是 Daily Check 資料庫的分頁），
 *   分頁 Meetings，每場會議一列（日期、店別、與會者、音檔／逐字稿／摘要連結、狀態）；「會議紀錄」分頁（manager／owner）就是讀這份試算表。
 *   找法：先看 Script Property MEETING_INDEX_SHEET_ID，沒有就在 parentFolderId 資料夾裡依名稱找，還沒有才在第一次錄音時建立（讀取不會建立）。
 *   layout: 'month' = meeting minutes/YYYY-MM；'store-month' = meeting minutes/<店名>/YYYY-MM；'flat' = meeting minutes 底下直接放。
 *   saveAudio: false → 音檔只留在 _tmp、處理完丟垃圾桶。saveDoc: false → 不建立逐字稿／摘要 Google 文件（只存在索引列）。
 *   parentFolderId 也可用 Script Property MEETING_PARENT_FOLDER_ID 覆寫（不用改程式）。
 */
var MEETING_STORAGE = {
  parentFolderId: '1inWqA7matlpTG41aA-qZ5TrJpChvbe7F',
  folderName: 'meeting minutes',
  tmpFolderName: '_tmp',
  layout: 'month',
  saveAudio: true,
  saveDoc: true,
  indexSheetName: 'WuWeiDin Meeting Minutes Database',
  indexTab: 'Meetings'
};
var MEETING_TAB_NAME = MEETING_STORAGE.indexTab;
/**
 * v64（Todd 12/6 電話）：會議最長 60 分鐘、絕不超過；分成每段 6 分鐘、最多 10 段；剩 5 分鐘提醒、最後 30 秒倒數、到 60 分鐘自動結束。
 * （v38–v63 是 15 分鐘、剩 2 分鐘提醒。）每段在自己的一次短呼叫裡存檔，所以任何一次 Apps Script 呼叫都遠低於 6 分鐘上限。
 */
var MEETING_MAX_MIN = 60;
var MEETING_WARN_MIN = 5;
var MEETING_SEGMENT_MIN = 6;
var MEETING_MAX_SEGMENTS = 10;
/** v66：測試模式（有效 testToken 建的會議）每段 1 分鐘、最多 6 段（約 6 分鐘自動結束）；一般模式仍是 6 分鐘、最多 10 段。 */
var MEETING_TEST_SEGMENT_MIN = 1;
var MEETING_TEST_MAX_SEGMENTS = 6;
/** 測試模式：在 6 段上限的前 1 分鐘提醒（約第 5 分鐘）。 */
var MEETING_TEST_WARN_MIN = 1;
var MEETING_SEGMENTS_TAB_DEFAULT = 'MeetingSegments';
var MEETING_SEGMENTS_SHEET_ID_PROP = 'MEETING_SEGMENTS_SPREADSHEET_ID';
var MEETING_SEGMENTS_TAB_PROP = 'MEETING_SEGMENTS_TAB';
/** 伺服器容許的錄音長度誤差（毫秒；最後一段 chunk 的時間差）。 */
var MEETING_MAX_GRACE_MS = 45000;
/** ★ 待 Todd：誰可以用會議秘書（owner／manager／supervisor；v35a 起一直是這樣）。 */
var MEETING_VIEW_ROLES = FEATURE_ROLES_V54.weekly_meeting.slice(); // v54：由功能表推導
/** 「會議紀錄」分頁（讀索引分頁）：只有 owner／manager 看得到（Todd 12/2 決定；supervisor 不行）。 */
var MEETING_RECORDS_ROLES = FEATURE_ROLES_V54.meeting_records.slice(); // v54：經理級（manager／fo_manager／bo_manager）推論，待確認
/** ★ 待 Todd：manager 在「會議紀錄」是否看得到三間店（true＝全部；false＝只有自己的店）。owner 一律全部。 */
var MEETING_RECORDS_ALL_STORES = true;
/** ★ 待 Todd：誰可以開始錄音。 */
var MEETING_CREATE_ROLES = FEATURE_ROLES_V54.weekly_meeting.slice(); // v54：由功能表推導
/** ★ 待 Todd：非 owner 是否只看／只建自己的店（owner 建的「全部店」會議非 owner 也看得到）。 */
var MEETING_OWN_STORE_ONLY = true;
/** 錄音分段：前端每 30 秒送一段。 */
var MEETING_CHUNK_MS = 30000;
var MEETING_CHUNK_MAX_BYTES = 8 * 1024 * 1024;
var MEETING_LIST_LIMIT_DEFAULT = 50;
var MEETING_LIST_LIMIT_MAX = 200;
var MEETING_DEFAULT_DAYS = 90;
var MEETING_PROCESS_STALE_MS = 5 * 60 * 1000;
var MEETING_CELL_MAX = 49000;
var MEETING_STORE_ALL = 'all';
/** Gemini（Todd 決定）。模型名稱可用 Script Property GEMINI_MODEL 覆寫。 */
var GEMINI_MODEL = 'gemini-2.5-flash';
var GEMINI_API_BASE = 'https://generativelanguage.googleapis.com';
/** 超過這個大小改用 File API 斷點續傳上傳（inline 請求上限 20 megabytes，base64 會放大約 1.33 倍）。 */
var GEMINI_INLINE_MAX_BYTES = 14 * 1024 * 1024;
var GEMINI_KEY_PROP = 'GEMINI_API_KEY';

var MEETING_HEADERS = [
  // 前 9 欄是給人看的索引（日期、店別、與會者、連結、狀態）；其餘是系統欄位
  'date', 'store', 'name', 'attendees', 'audio_url', 'transcript_url', 'summary_url', 'status_text', 'status',
  'meeting_id', 'created_at', 'start_time', 'store_id', 'source', 'creator_account', 'creator_name', 'creator_role',
  'audio_mime', 'audio_ms', 'chunk_count', 'tmp_folder_id', 'process_state', 'process_error', 'process_started',
  'audio_file_id', 'doc_id', 'transcript_doc_id', 'confirmed_by', 'confirmed_at', 'updated_at', 'diag',
  'summary_json', 'transcript',
  // v39：即時字幕逐字稿＋送去 Meeting Minutes 的 webhook 狀態（舊的索引分頁會自動在右側補上這幾欄）
  'transcript_source', 'caption_meta', 'webhook_status', 'webhook_run', 'webhook_at', 'webhook_error',
  // v64：每 6 分鐘一段的音檔清單（JSON：[{segment, fileId, url, mime, startMs, durationMs, bytes, chunks, isFinal, savedAt, webhook, webhookRun, webhookError}]）
  'segments_json',
  // v66：只附加在最右側，不插入。segment_min／meeting_test 在建立時依 testToken 寫入；app_status_text 是 app 自己的狀態說明（F～I 由 Meeting Minutes 擁有後不再覆寫）。
  'segment_min', 'meeting_test', 'app_status_text'
];

var MEETING_DOC_LABELS = {
  title: '會議秘書 Meeting secretary',
  meta: '會議資訊 Meeting info',
  name: '會議名稱 Name',
  date: '日期 Date',
  time: '開始時間 Start time',
  store: '店別 Store',
  attendees: '與會者 Attendees',
  source: '來源 Source',
  confirmedBy: '儲存人 Saved by',
  keyPoints: '重點 Key points',
  decisions: '決議 Decisions',
  actions: '待辦事項 Action items',
  storeIssues: '各店問題 Per-store issues',
  transcript: '逐字稿 Transcript',
  zh: '中文',
  en: 'English',
  who: '負責人 Who',
  what: '事項 What',
  due: '期限 Due',
  allStores: '全部店 All stores'
};

// ---- 權限 ----
function meetingRole_(session) { return sessionRoleV54_(session); }
function meetingRoleIn_(session, list) { return (list || []).indexOf(meetingRole_(session)) >= 0; }
function meetingCanView_(session) { return !!session && permMeetingAllowedV110_(session, 'weekly_meeting'); }   // v110：原本 meetingRoleIn_(session, MEETING_VIEW_ROLES)
function meetingCanRecords_(session) { return meetingCanView_(session) && permMeetingAllowedV110_(session, 'meeting_records'); }   // v110：原本再看 MEETING_RECORDS_ROLES
function meetingCanCreate_(session) { return meetingCanView_(session); }   // v110：原本再看 MEETING_CREATE_ROLES
function meetingHomeStore_(session) { return findStore_((session && session.storeId) || resolveSessionStoreId_(session) || ''); }
function meetingOwnStoreOnly_(session) { return !isOwnerRole_(meetingRole_(session)) && !!MEETING_OWN_STORE_ONLY; }

/** 這筆會議這個人看得到嗎？owner 全部；非 owner 只限自己的店（加上「全部店」會議），除非 MEETING_OWN_STORE_ONLY=false。 */
function meetingCanSeeRow_(session, rec, req) {
  if (!meetingCanView_(session)) return false;
  if (!meetingOwnStoreOnly_(session)) return true;
  // v70：有效 testToken 的請求 → 三間店的會議都看得到；自己用測試模式建的會議（meeting_test，建立者是自己），之後不帶權杖的分段／結束／處理也照常
  if (req && meetingReqIsTest_(req)) return true;
  if (meetingRecIsTest_(rec) && rec.creator_account && rec.creator_account === (session.account_id || '')) return true;
  var home = meetingHomeStore_(session);
  if (!home) return false;
  return rec.store_id === home.id || rec.store_id === MEETING_STORE_ALL;
}

/** 可以修改（錄音、補登、確認、捨棄）這筆草稿嗎？需有新增權限，且看得到；非 owner 不能改「全部店」會議。 */
function meetingCanEditRow_(session, rec, req) {
  if (!meetingCanCreate_(session) || !meetingCanSeeRow_(session, rec, req)) return false;
  if (isOwnerRole_(meetingRole_(session))) return true;
  if (rec.store_id === MEETING_STORE_ALL) return false;
  return true;
}

function meetingReqIsTest_(req) {
  return !!(req && String(req.testToken || '') && verifyDcTestToken_(req.testToken));
}
function meetingRecIsTest_(rec) {
  var v = rec && rec.meeting_test;
  return v === '1' || v === 'true' || v === 'TRUE';
}
function meetingTimingForTest_(isTest) {
  if (isTest) {
    var seg = MEETING_TEST_SEGMENT_MIN;
    var maxSegs = MEETING_TEST_MAX_SEGMENTS;
    var maxMin = Math.min(MEETING_MAX_MIN, maxSegs * seg);
    if (!(maxMin > 0)) maxMin = MEETING_MAX_MIN;
    return { segmentMin: seg, maxMin: maxMin, warnMin: MEETING_TEST_WARN_MIN, maxSegments: maxSegs };
  }
  return { segmentMin: MEETING_SEGMENT_MIN, maxMin: MEETING_MAX_MIN, warnMin: MEETING_WARN_MIN, maxSegments: MEETING_MAX_SEGMENTS };
}
function meetingMaxSegmentsOf_(rec) { return meetingTimingOf_(rec).maxSegments; }
function meetingTimingOf_(rec) { return meetingTimingForTest_(meetingRecIsTest_(rec)); }
function meetingSegmentMinOf_(rec) {
  var n = Number(rec && rec.segment_min);
  if (isFinite(n) && n > 0) return n;
  return meetingTimingOf_(rec).segmentMin;
}
function meetingShouldPostSegment_(rec) { return meetingSegmentModeOn_() || meetingRecIsTest_(rec); }

function meetingPermsForSession_(session, req) {
  var home = meetingHomeStore_(session);
  var t = meetingTimingForTest_(meetingReqIsTest_(req));
  return {
    canView: meetingCanView_(session),
    canCreate: meetingCanCreate_(session),
    canRecords: meetingCanRecords_(session),
    ownStoreOnly: meetingOwnStoreOnly_(session) && !meetingReqIsTest_(req),   // v70：有效 testToken → 不限自家店
    isOwner: isOwnerRole_(meetingRole_(session)),
    storeId: home ? home.id : '',
    store: home ? (home.shortName || home.name) : '',
    maxMin: t.maxMin,
    warnMin: t.warnMin,
    chunkMs: MEETING_CHUNK_MS,
    segmentMin: t.segmentMin,
    maxSegments: t.maxSegments,
    saveAudio: !!MEETING_STORAGE.saveAudio,
    saveDoc: !!MEETING_STORAGE.saveDoc,
    stores: STORES.map(function (s) { return { id: s.id, name: s.shortName || s.name }; })
  };
}

function meetingFail_(code, detail) {
  var out = { ok: false, code: code, error: detail ? String(detail) : code };
  return out;
}

function meetingSiteUrl_() { return getProp_('DAILYCHECK_SITE_URL') || DAILYCHECK_SITE_URL; }
function meetingNowMs_() { return new Date().getTime(); }

/**
 * Apps Script 版（Google iframe 裡麥克風被擋）的主畫面「會議秘書」按鈕用：回傳 Daily Check 獨立網站的網址，
 * 帶 #h=<一次性交接碼（120 秒、只能用一次，沿用 createHandoff／redeemHandoff）>&go=meeting。網址裡不放工作階段權杖。
 */
function createMeetingHandoff(token) {
  try {
    var session = loadSession_(token);
    if (!session) return meetingFail_('NO_SESSION');
    if (!meetingCanView_(session)) return meetingFail_('FORBIDDEN');
    var h = createHandoff(token, 'meeting');
    if (!h || !h.ok || !h.code) return meetingFail_('SERVER_ERROR');
    var base = meetingSiteUrl_();
    return { ok: true, url: base + (base.indexOf('#') >= 0 ? '&' : '#') + 'h=' + encodeURIComponent(h.code) + '&go=meeting', expiresInSec: HANDOFF_TTL_SECONDS };
  } catch (err) {
    return meetingFail_('SERVER_ERROR', errMsg_(err));
  }
}

/** 獨立網站用（dc API，google.script.run 也能呼叫）：args = [token, 'meeting.xxx', {…}]。只轉給需要工作階段的 meeting.* 動作。 */
function meetingApi(token, action, data) {
  action = String(action || '');
  if (action.indexOf('meeting.') !== 0 || MEETING_PUBLIC_ACTIONS[action]) return meetingFail_('UNKNOWN_ACTION');
  var req = {};
  if (data && typeof data === 'object') Object.keys(data).forEach(function (k) { req[k] = data[k]; });
  req.action = action;
  req.token = token;
  return meetingRoute_(req);
}

// ---- doPost JSON router（v36b：已合併到檔案前段的 doPost；刪掉了 v35a 的第二個 doPost）----
// v38：主要走 dc API 的 meetingApi（獨立網站）；POST {action:'meeting.xxx', token, …} 仍由上方 doPost 轉給 meetingRoute_。


var MEETING_ACTIONS = {
  'meeting.ping': function () { return { ok: true, version: APP_VERSION }; },
  'meeting.list': function (req, s) { return meetingList_(s, req); },
  'meeting.get': function (req, s) { return meetingGet_(s, req); },
  'meeting.records': function (req, s) { return meetingRecords_(s, req); },
  'meeting.people': function (req, s) { return meetingPeople_(s, req); },
  'meeting.create': function (req, s) { return meetingCreate_(s, req); },
  'meeting.chunk': function (req, s) { return meetingChunk_(s, req); },
  'meeting.diag': function (req, s) { return meetingDiag_(s, req); },
  'meeting.end': function (req, s) { return meetingEnd_(s, req); },
  'meeting.process': function (req, s) { return meetingProcess_(s, req); },
  'meeting.status': function (req, s) { return meetingStatus_(s, req); },
  'meeting.discard': function (req, s) { return meetingDiscard_(s, req); },
  'meeting.webhook': function (req, s) { return meetingWebhookRetry_(s, req); },
  'meeting.finish': function (req, s) { return meetingFinish_(s, req); },
  'meeting.resume': function (req, s) { return meetingResume_(s, req); },
  'meeting.segment': function (req, s) { return meetingSegmentSave_(s, req); },
  'meeting.segments': function (req, s) { return meetingSegments_(s, req); },
  'meeting.doc': function (req, s) { return meetingDoc_(s, req); },
  'meeting.audio': function (req, s) { return meetingAudio_(s, req); },
  // v75：Mac 寫完 transcript_full 後通知（不需要登入；金鑰在 meetingTranscriptNotify_ 裡檢查，不對就不處理）
  'meeting.transcriptNotify': function (req) { return meetingTranscriptNotify_(req); }
};
var MEETING_PUBLIC_ACTIONS = { 'meeting.ping': 1, 'meeting.transcriptNotify': 1 };
/** v68：這三個呼叫決定「測試模式」與每段分鐘數（畫面設定／清單／建立會議）。帶了壞掉或過期的 testToken → TEST_TOKEN_INVALID，前端會清掉權杖、回到一般模式再重試。
 *  其他呼叫（分段上傳、結束、處理…）的測試與否一律看那場會議那一列（meeting_test），過期的權杖不會讓進行中的會議失敗。 */
var MEETING_TEST_TOKEN_GUARDED = { 'meeting.people': 1, 'meeting.list': 1, 'meeting.create': 1 };

function meetingRoute_(req) {
  var action = String(req.action || '');
  if (action.indexOf('meeting.') !== 0 || !Object.prototype.hasOwnProperty.call(MEETING_ACTIONS, action)) return meetingFail_('UNKNOWN_ACTION');
  if (MEETING_PUBLIC_ACTIONS[action]) return MEETING_ACTIONS[action](req, null);
  var session = loadSession_(req.token);
  if (!session) return meetingFail_('NO_SESSION');
  if (!meetingCanView_(session)) return meetingFail_('FORBIDDEN');
  if (MEETING_TEST_TOKEN_GUARDED[action] && req.testToken != null && String(req.testToken) !== '' && !meetingReqIsTest_(req)) return meetingFail_('TEST_TOKEN_INVALID');
  try {
    return MEETING_ACTIONS[action](req, session);
  } catch (err) {
    if (meetingIsBusy_(err)) return meetingFail_('BUSY');   // v65：等鎖逾時 → 前端退避重試
    if (err && err.meetingDb) { Logger.log('meeting action %s: database unavailable (%s)', action, errMsg_(err)); return meetingFail_('SERVER_ERROR', 'DB_UNAVAILABLE'); }   // v77：Postgres／Mac 連不上（不退回試算表）
    Logger.log('meeting action %s error: %s', action, errMsg_(err));
    return meetingFail_('SERVER_ERROR', errMsg_(err));
  }
}

// ---- 索引試算表：獨立的 Google 試算表（MEETING_STORAGE.indexSheetName，放在 Daily Check 資料夾）----
/** create=false：只找、不建立（讀取用）；create=true：找不到就建立並放進 Daily Check 資料夾。 */
function meetingIndexSpreadsheet_(create) {
  // v77（Todd 12/9 電話：「計算表不能用啊，全部都要用 PostgreSQL」）：會議秘書不再開啟、建立或讀寫 Meeting Minutes 試算表。資料在 Postgres wuweidin（經 Mac 接收程式）。
  return null;
}

function meetingSheet_(create) {
  return null;   // v77：不再使用試算表 Meetings 分頁
}

function meetingRowToRec_(row, rowIndex) {
  var rec = { _row: rowIndex };
  for (var i = 0; i < MEETING_HEADERS.length; i++) {
    var v = row[i];
    if (v instanceof Date) v = Utilities.formatDate(v, TZ, MEETING_HEADERS[i] === 'date' ? 'yyyy-MM-dd' : 'yyyy-MM-dd HH:mm:ss');
    rec[MEETING_HEADERS[i]] = v == null ? '' : String(v);
  }
  // v75：summary_meta 是用標題名稱找的延伸欄（meetingReadBlock_ 讀好放在 row.__meta）；_origMeta 用來判斷要不要寫回
  rec.summary_meta = row && row.__meta != null ? String(row.__meta) : '';
  rec._origMeta = rec.summary_meta;
  return rec;
}

function meetingRecToRow_(rec) {
  return MEETING_HEADERS.map(function (h) {
    var v = rec[h] == null ? '' : String(rec[h]);
    if (v.length <= MEETING_CELL_MAX) return v;
    // v64（Todd 12/6 18:40）：試算表儲存格上限 50,000 字。transcript 欄截斷時加標記；完整字幕應已由 meetingStoreTranscriptText_ 另存 .txt。
    if (h === 'transcript') {
      var mark = MEETING_TRANSCRIPT_TRUNC_MARK;
      return v.slice(0, Math.max(0, MEETING_CELL_MAX - mark.length)) + mark;
    }
    return v.slice(0, MEETING_CELL_MAX);
  });
}

function meetingReadAll_(opt) {
  // v77：POST <Mac>/meetings/list → Postgres wuweidin.meetings（全部店；權限、店別、日期在 Apps Script 這邊照舊篩）
  opt = opt || {};
  var body = { limit: MEETING_DB_LIST_MAX };
  if (opt.from) body.from = String(opt.from);
  if (opt.to) body.to = String(opt.to);
  var r = meetingMacDbCall_('/meetings/list', body);
  if (!r.ok) throw meetingDbErr_(r);
  return (r.body.rows || []).filter(function (x) { return x && String(x.meeting_id || x.id || '').trim(); }).map(meetingDbRecFrom_);
}

// =====================================================================================
// v70：結束後「音檔已存，會議紀錄在背景製作」。
// 前端只等到每個小檔（meeting.chunk）都回 ok（音檔在那之前只存在手機上），之後把最後一段（meeting.segment）和 meeting.end 合成
// 一個小請求 meeting.finish 丟出去（fetch keepalive／sendBeacon），不等回應。伺服器照順序做完：存段 → 結束 → 通知 Meeting Minutes（跟以前同一批程式，
// 通知內容、順序不變），即使手機頁面已經關掉也會執行完。
// 「待處理」記號放在既有的 process_started 欄（錄音中的列本來是空的）：'finish:<要求時間ms>:<總長ms>'，不新增欄位。
// 沒做完（鎖忙、Drive 失敗…）→ 記號留著；下次有人打開 app／會議頁時 meeting.resume 把它補完（每場只做一次，已存的段、已送的通知不重做）。
// =====================================================================================
var MEETING_FINISH_STALE_MS = 2 * 60 * 1000;
var MEETING_RESUME_MAX_ROWS = 2;
var MEETING_RESUME_DAYS = 3;
var MEETING_RESUME_SCAN_ROWS = 80;

function meetingFinishMarker_(rec) {
  var m = /^finish:(\d+):(\d+)$/.exec(String((rec && rec.process_started) || ''));
  return m ? { atMs: parseInt(m[1], 10), durationMs: parseInt(m[2], 10) || 0 } : null;
}
function meetingSetFinishMarker_(meetingId, durationMs) {
  return meetingWithLock_(function () {
    var cur = meetingFind_(meetingId);
    if (!cur || cur.status !== 'draft' || cur.audio_file_id) return false;
    cur.process_started = 'finish:' + meetingNowMs_() + ':' + (parseInt(durationMs, 10) || 0);
    meetingWrite_(cur);
    return true;
  });
}
function meetingCopyReq_(src, meetingId) {
  var o = {};
  Object.keys(src || {}).forEach(function (k) { o[k] = src[k]; });
  o.meetingId = meetingId;
  return o;
}

/** meeting.finish：req = {meetingId, segments:[meeting.segment 的參數…], end:{meeting.end 的參數}}。按順序跑，每一步都是冪等的。 */
function meetingFinish_(session, req) {
  req = req || {};
  var id = String(req.meetingId || '').trim();
  var got = meetingLoadFor_(session, id, true);
  if (got.err) {
    var d0 = meetingFind_(id);
    if (d0 && d0.status === 'saved' && meetingCanSeeRow_(session, d0)) return { ok: true, finish: true, state: 'done', already: true, audioUrl: d0.audio_url };
    return got.err;
  }
  var endIn = (req.end && typeof req.end === 'object') ? req.end : {};
  var dur = parseInt(endIn.durationMs, 10) || 0;
  meetingSetFinishMarker_(id, dur);   // 待處理記號：先記，再做事
  var segIn = Array.isArray(req.segments) ? req.segments.slice(0, 12) : [];
  var segRes = [];
  segIn.forEach(function (sr) {
    var r;
    try { r = meetingSegmentSave_(session, meetingCopyReq_(sr, id)); }
    catch (e) { r = meetingIsBusy_(e) ? meetingFail_('BUSY') : { ok: false, code: 'SERVER_ERROR' }; }
    segRes.push({ segment: sr && sr.segment, ok: !!(r && r.ok), code: (r && r.code) || '' });
  });
  var er;
  try { er = meetingEnd_(session, meetingCopyReq_(endIn, id)); }
  catch (e2) { er = meetingIsBusy_(e2) ? meetingFail_('BUSY') : { ok: false, code: 'SERVER_ERROR' }; }
  var out = { ok: true, finish: true, segments: segRes, end: { ok: !!(er && er.ok), code: (er && er.code) || '', state: (er && er.state) || '' } };
  if (er && er.ok) { out.state = er.state; out.audioUrl = er.audioUrl; out.webhook = er.webhook; return out; }
  out.state = 'pending';
  if (er && (er.code === 'MISSING_CHUNKS' || er.code === 'NO_AUDIO')) {
    // 手機以外沒有辦法補回來 → 記成「失敗」並清掉待處理記號（列表看得到：失敗：存音檔（MISSING_CHUNKS）），不靜靜消失
    meetingSetState_(id, 'error', 'audio:' + er.code, '');
    out.end.missing = er.missing || [];
    out.state = 'failed';
  } else {
    // 鎖忙／Drive 失敗：整場字幕先記進列（補完時整場通知還帶得出逐字稿）；待處理記號留著（重設計時），下次打開 app 時 meeting.resume 補完
    try { meetingWithLock_(function () { var cur = meetingFind_(id); if (cur && cur.status === 'draft' && !cur.transcript_source && meetingApplyCaptions_(cur, endIn)) meetingWrite_(cur); }); } catch (eC) {}
    meetingSetFinishMarker_(id, dur);
  }
  return out;
}

function meetingSystemSessionFor_(rec) {
  // 補完用：以建立者的名義、owner 權限做內部收尾（只處理伺服器自己留下記號的那一場，不接受前端指定內容）
  return { role: 'owner', account_id: rec.creator_account || '', display_name: rec.creator_name || rec.creator_account || '', storeId: '' };
}

/** 把還沒送出的段通知與整場通知補送（依序；已送出的不重送——meetingForward*Webhook_ 本身有認領／已送檢查）。 */
function meetingDeliverWebhooks_(meetingId) {
  // v73：不再補送 Meeting Minutes 段／整場通知（原 v72 第 14029、14031 行）。改成「會議紀錄還沒做就試一次」。名稱保留，呼叫端（meeting.resume）不變。
  var rec = meetingFind_(meetingId);
  if (!meetingSummaryEnded_(rec)) return { sent: false };
  meetingSummaryMark_(meetingId);
  var r = meetingSummaryTry_(meetingId, { via: 'resume' });
  return { sent: false, summary: r.state || '' };
}

function meetingNotifyNeedsRetry_(rec) {
  // v73：webhook 停用 → 改成「v73 結束的會議，會議紀錄還在等 Mac 逐字稿或可以重試」
  return meetingSummaryNeedsTry_(rec, meetingNowMs_(), false);
}

function meetingResumeFinish_(rec) {
  var id = rec.meeting_id;
  var nowMs = meetingNowMs_();
  var claimed = meetingWithLock_(function () {
    var cur = meetingFind_(id);
    var m = cur && cur.status === 'draft' ? meetingFinishMarker_(cur) : null;
    if (!m || nowMs - m.atMs < MEETING_FINISH_STALE_MS) return null;   // 還在做（或剛被另一個人認領）→ 不碰
    cur.process_started = 'finish:' + nowMs + ':' + m.durationMs;
    meetingWrite_(cur);
    return m;
  });
  if (!claimed) return { meetingId: id, skipped: true };
  var er;
  try { er = meetingEnd_(meetingSystemSessionFor_(rec), { meetingId: id, durationMs: claimed.durationMs, deferNotify: true }); }
  catch (e) { er = meetingIsBusy_(e) ? meetingFail_('BUSY') : { ok: false, code: 'SERVER_ERROR' }; }
  if (er && er.ok) { meetingDeliverWebhooks_(id); return { meetingId: id, resumed: true, state: 'done' }; }
  if (er && (er.code === 'MISSING_CHUNKS' || er.code === 'NO_AUDIO')) { meetingSetState_(id, 'error', 'audio:' + er.code, ''); return { meetingId: id, resumed: false, state: 'failed', code: er.code }; }
  meetingSetFinishMarker_(id, claimed.durationMs);   // 這次也沒成功 → 記號留著，下次打開 app 再試一次
  return { meetingId: id, resumed: false, state: 'pending', code: (er && er.code) || '' };
}

/** meeting.resume：打開 app／會議頁時前端丟一次（不等回應）。補完「結束到一半」的會議，並補送失敗的 Meeting Minutes 通知。每次最多處理 2 場、只看最近 3 天。 */
function meetingResume_(session, req) {
  var out = { ok: true, handled: [] };
  var nowMs = meetingNowMs_();
  var minDate = Utilities.formatDate(new Date(nowMs - MEETING_RESUME_DAYS * 86400000), TZ, 'yyyy-MM-dd');
  var vals = meetingReadAll_({ from: minDate }).slice(-MEETING_RESUME_SCAN_ROWS);   // v77：Postgres（最近 3 天）
  var finishing = [], notify = [];
  for (var i = vals.length - 1; i >= 0; i--) {
    var rec = vals[i];
    if (rec.status === 'discarded' || String(rec.date || '') < minDate) continue;
    var m = rec.status === 'draft' ? meetingFinishMarker_(rec) : null;
    if (m && nowMs - m.atMs >= MEETING_FINISH_STALE_MS) finishing.push(rec);
    else if (meetingNotifyNeedsRetry_(rec)) notify.push(rec);
  }
  finishing.concat(notify).slice(0, MEETING_RESUME_MAX_ROWS).forEach(function (rec) {
    try {
      if (rec.status === 'draft') out.handled.push(meetingResumeFinish_(rec));
      else { meetingDeliverWebhooks_(rec.meeting_id); out.handled.push({ meetingId: rec.meeting_id, notified: true }); }
    } catch (e) {
      out.handled.push({ meetingId: rec.meeting_id, error: meetingIsBusy_(e) ? 'BUSY' : 'SERVER_ERROR' });
    }
  });
  return out;
}

/** v65：用 meetingId 找列。只讀 meeting_id 這一欄，再讀那一列（不再每次把整張表、含 5 萬字的逐字稿欄全部讀出來）。 */
function meetingFind_(meetingId) {
  // v77：POST <Mac>/meetings/get → Postgres wuweidin.meetings 那一列（含 summary_meta）。讀不到資料庫 → 丟 DB_UNAVAILABLE（不回 null，免得被當成「沒有這場會議」）
  var id = String(meetingId || '').trim();
  if (!id) return null;
  var r = meetingMacDbCall_('/meetings/get', { meeting_id: id });
  if (!r.ok) throw meetingDbErr_(r);
  if (!r.body.found || !r.body.meeting) return null;
  return meetingDbRecFrom_(r.body.meeting);
}

/** 索引分頁「狀態」欄的人看得懂文字（中英）。沒有 Gemini 金鑰時音檔已存、逐字稿／摘要＝待補。 */
function meetingStatusText_(rec) {
  var base = meetingStatusTextBase_(rec);
  if (rec.status === 'discarded') return base;
  var ws = String(rec.webhook_status || '');
  if (!ws) return base;
  var wt = ws === 'sent' ? '已送出 sent' : (ws === 'failed' ? '送出失敗 failed' : (ws === 'sending' ? '傳送中 sending' : '待補 pending'));
  return base + '；Meeting Minutes：' + wt;
}
function meetingStatusTextBase_(rec) {
  var ep = meetingErrParts_(rec.process_error);
  var st = String(rec.process_state || '');
  if (rec.status === 'discarded') return '已捨棄 Discarded';
  var segN = meetingSegmentsOf_(rec).length;
  if ((rec.status === 'saved' || st === 'done') && segN && !meetingHasSummary_(rec)) return meetingSummaryStatusText_(rec, segN);   // v73
  if (rec.status === 'draft' && st !== 'error' && st !== 'done' && meetingFinishMarker_(rec)) return '結束中：音檔正在背景存檔 Finishing: saving the audio in the background';
  if (st === 'recording' && segN) return '錄音中：已存 ' + segN + ' 段 Recording: ' + segN + ' parts saved';
  if ((rec.status === 'saved' || st === 'done') && rec.transcript_source === 'live-captions' && !meetingHasSummary_(rec)) return '完成：即時字幕逐字稿已存；摘要由 Meeting Minutes 處理（待補）Done: live-caption transcript saved; summary pending (Meeting Minutes)';
  if (rec.status === 'saved' || st === 'done') return '完成 Done';
  if (st === 'error') {
    if (ep.code === 'NO_API_KEY') return '音檔已儲存；逐字稿／摘要待補（尚未設定 Gemini 金鑰）Audio saved; transcript/summary pending (no Gemini key)';
    var where = { stt: '逐字稿 transcript', summary: '摘要 summary', doc: '文件 docs', audio: '存音檔 audio save' }[ep.stage] || '處理 processing';
    return '失敗：' + where + '（' + ep.code + '）' + (rec.audio_file_id ? '；音檔已儲存' : '') + ' Failed';
  }
  if (st === 'transcribing') return '轉逐字稿中 Transcribing';
  if (st === 'summarizing') return '產生摘要中 Summarizing';
  if (st === 'saving') return '存文件中 Saving docs';
  if (st === 'audio_saved') return '音檔已儲存；逐字稿／摘要待處理 Audio saved; transcript/summary pending';
  if (st === 'recording') return '錄音中／未結束 Recording (not ended)';
  return '草稿（尚未錄音）Draft (no recording)';
}

/**
 * v65：只寫這一列、只寫有變的欄位（一段一段連續寫）。寫之前先確認該列的 meeting_id 還是同一場；
 * 對不上（例如有人手動排序或插入列）就用 meetingId 重新找列再寫，絕不寫到別場會議的列。呼叫端必須在 meetingWithLock_ 裡。
 */
var MEETING_APP_STATUS = { '': 1, 'draft': 1, 'saved': 1, 'discarded': 1 };
function meetingAppOwnsStatus_(v) { return !!MEETING_APP_STATUS[String(v == null ? '' : v)]; }
function meetingOrigCell_(orig, h) {
  var i = MEETING_HEADERS.indexOf(h);
  if (!orig || i < 0 || i >= orig.length) return '';
  return orig[i] == null ? '' : String(orig[i]);
}
/**
 * v66：Meetings 分頁 F～I（transcript_url、summary_url、status_text、status）在 Meeting Minutes 填入後歸它所有。
 * 非空的逐字稿／會議紀錄網址永遠不覆寫。status／status_text 只在仍是空的、或仍是 app 自己的預完成值（draft／saved／discarded，以及 app 上次寫的 status_text）時才寫。
 * app 自己的狀態說明另外寫在最右側 app_status_text，不插入欄位。
 */
function meetingProtectMmCols_(rec, orig) {
  rec.app_status_text = meetingStatusText_(rec);
  if (!orig || !orig.length) {
    rec.status_text = rec.app_status_text;
    return rec;
  }
  var oTu = meetingOrigCell_(orig, 'transcript_url');
  var oSu = meetingOrigCell_(orig, 'summary_url');
  var oSt = meetingOrigCell_(orig, 'status');
  var oTx = meetingOrigCell_(orig, 'status_text');
  var oApp = meetingOrigCell_(orig, 'app_status_text');
  if (String(oTu || '').trim()) rec.transcript_url = oTu;
  if (String(oSu || '').trim()) rec.summary_url = oSu;
  if (!meetingAppOwnsStatus_(oSt)) rec.status = oSt;
  if (!meetingAppOwnsStatus_(oSt) || (oTx && oTx !== oApp)) rec.status_text = oTx;
  else rec.status_text = rec.app_status_text;
  return rec;
}

function meetingWrite_(rec) {
  // v77：只把有變的欄位送 POST <Mac>/meetings/upsert {mode:'update'}（Postgres）。F～I 欄（transcript_url、summary_url、status、status_text）的保護規則照 v66。
  rec.updated_at = chicagoNowParts_().datetime;
  var orig = rec._orig, origMeta = rec._origMeta;
  if (!orig) {
    var again = meetingFind_(rec.meeting_id);
    if (!again) throw new Error('meeting row not found: ' + rec.meeting_id);
    orig = again._orig; origMeta = again._origMeta;
  }
  meetingProtectMmCols_(rec, orig);
  var vals = meetingRecToRow_(rec);
  var fields = {}, n = 0;
  for (var i = 0; i < MEETING_HEADERS.length; i++) {
    if (MEETING_HEADERS[i] === 'meeting_id') continue;
    if (!orig || vals[i] !== (orig[i] == null ? '' : String(orig[i]))) { fields[MEETING_HEADERS[i]] = vals[i]; n++; }
  }
  var newMeta = rec.summary_meta == null ? '' : String(rec.summary_meta);
  if (newMeta !== String(origMeta == null ? '' : origMeta)) { fields.summary_meta = newMeta; n++; }
  if (n) {
    var r = meetingMacDbCall_('/meetings/upsert', { meeting_id: String(rec.meeting_id || '').trim(), mode: 'update', fields: fields });
    if (!r.ok) throw meetingDbErr_(r);
  }
  rec._orig = vals; rec._origMeta = newMeta;
  return rec;
}
// =====================================================================================
// v77：會議資料只存 Postgres wuweidin（經 Mac 接收程式；Apps Script 連不到 Mac 的 localhost）。端點（Mac 要提供，見 MAC-PATCH-v77.md）：
//   POST /meetings/get     {meeting_id}                                → {ok, found, meeting:{<MEETING_HEADERS 各欄>, summary_meta}}
//   POST /meetings/list    {from?, to?, limit}                         → {ok, rows:[meeting…]}（含 discarded，Apps Script 自己篩）
//   POST /meetings/upsert  {meeting_id, mode:'insert'|'update', fields} → {ok}（insert：已存在 → 409 EXISTS；update：不存在 → 404 NOT_FOUND）
//   POST /segments/list    {meeting_id}                                → {ok, rows:[{meeting_id, segment, segment_start_sec, duration_sec, status, text, summary, doc_url, engine, processed_at, error}]}
//   全部帶 X-Receiver-Token；受 MEETING_MAC_RECEIVER_ENABLED／URL 開關控制。關閉或連不上 → 會議功能回 SERVER_ERROR（detail DB_UNAVAILABLE），不會退回試算表。
// =====================================================================================
var MEETING_DB_LIST_MAX = 2000;
var MEETING_DB_FIELDS = MEETING_HEADERS.concat(['summary_meta']);
function meetingDbErr_(r) {
  var e = new Error('DB_UNAVAILABLE:' + String((r && r.error) || '').slice(0, 80));
  e.meetingDb = true;
  return e;
}
/** Mac 回來的 meeting 物件 → app 的 rec（全部轉成字串；物件／陣列＝JSON 文字）。 */
function meetingDbRecFrom_(obj) {
  obj = obj || {};
  var rec = {};
  MEETING_DB_FIELDS.forEach(function (h) {
    var v = obj[h];
    if (h === 'meeting_id' && (v == null || v === '')) v = obj.id;
    rec[h] = v == null ? '' : (typeof v === 'object' ? JSON.stringify(v) : String(v));
  });
  rec._orig = meetingRecToRow_(rec);
  rec._origMeta = rec.summary_meta;
  return rec;
}
function meetingDbInsert_(rec) {
  var fields = {};
  MEETING_DB_FIELDS.forEach(function (h) { fields[h] = rec[h] == null ? '' : String(rec[h]); });
  var r = meetingMacDbCall_('/meetings/upsert', { meeting_id: String(rec.meeting_id || '').trim(), mode: 'insert', fields: fields });
  if (!r.ok) throw meetingDbErr_(r);
  rec._orig = meetingRecToRow_(rec); rec._origMeta = rec.summary_meta || '';
  return rec;
}

/** 讀一筆並檢查權限。edit=true 時要求可修改且為草稿。 */
function meetingLoadFor_(session, meetingId, edit, req) {
  var rec = meetingFind_(meetingId);
  if (!rec || rec.status === 'discarded') return { err: meetingFail_('NOT_FOUND') };
  if (!meetingCanSeeRow_(session, rec, req)) return { err: meetingFail_('FORBIDDEN') };
  if (edit) {
    if (!meetingCanEditRow_(session, rec, req)) return { err: meetingFail_('FORBIDDEN') };
    if (rec.status !== 'draft') return { err: meetingFail_('NOT_DRAFT') };
  }
  return { rec: rec };
}

/**
 * v65（Todd 12/6 18:54 CT：多人同時使用）：會議模組的鎖。
 * Apps Script 對「以擁有者身分執行、匿名可用」的網頁，唯一有文件保證、跨執行有效的互斥鎖是 getScriptLock()
 * （getDocumentLock() 在網頁裡回 null；getUserLock() 以「目前使用者」區分，匿名訪客的身分沒有文件說明；
 *  CacheService／PropertiesService 沒有原子的比較後寫入，自己做的鎖不可靠）。
 * 所以 v65 不另造鎖，而是把工作移出鎖外：鎖裡只做「用 meetingId 重新讀那一列 → 改 → 只寫那一列有變的欄位」，通常 1 秒內。
 * 等鎖最多 MEETING_LOCK_WAIT_MS（5 秒），拿不到就丟 BUSY（meetingRoute_ 回 {ok:false, code:'BUSY'}，前端退避重試，不會掉資料）。
 * 每 30 秒的錄音小檔（meeting.chunk）完全不拿鎖、不寫試算表。
 */
function meetingWithLock_(fn, waitMs) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(waitMs || MEETING_LOCK_WAIT_MS)) throw meetingBusyErr_();
  try { return fn(); } finally { try { lock.releaseLock(); } catch (e) {} }
}
var MEETING_LOCK_WAIT_MS = 5000;
/** webhook 已經送出後，寫回結果時可以多等一點（避免結果沒記到、之後又重送）。 */
var MEETING_LOCK_RESULT_WAIT_MS = 15000;
/** 「傳送中」超過這個時間（大於 Apps Script 單次 6 分鐘上限）就視為那次執行已經死掉，可以重新送。 */
var MEETING_WEBHOOK_STALE_MS = 7 * 60 * 1000;
function meetingBusyErr_() { var e = new Error('BUSY'); e.meetingCode = 'BUSY'; return e; }
function meetingIsBusy_(e) { return !!(e && e.meetingCode === 'BUSY'); }

function meetingJson_(s, dflt) {
  if (!s) return dflt;
  try { return JSON.parse(s); } catch (e) { return dflt; }
}

function meetingErrParts_(raw) {
  var s = String(raw || '');
  var i = s.indexOf(':');
  if (i > 0 && /^(key|stt|summary|doc|audio)$/.test(s.slice(0, i))) return { stage: s.slice(0, i), code: s.slice(i + 1) };
  return { stage: '', code: s };
}

function meetingPublic_(rec, full) {
  var ep = meetingErrParts_(rec.process_error);
  var out = {
    meetingId: rec.meeting_id, status: rec.status, source: rec.source, name: rec.name, date: rec.date,
    startTime: rec.start_time, storeId: rec.store_id, store: rec.store, attendees: rec.attendees,
    creator: rec.creator_name, createdAt: rec.created_at,
    creatorAccount: rec.creator_account == null ? '' : String(rec.creator_account),   // v80：開會人＝建立者帳號（Postgres app_json.creator_account，Mac /meetings/list、/meetings/get 已攤平回傳）
    processState: rec.process_state, errorStage: ep.stage, errorCode: ep.code,
    audioMs: parseInt(rec.audio_ms, 10) || 0, chunkCount: parseInt(rec.chunk_count, 10) || 0,
    hasTranscript: !!rec.transcript, hasSummary: meetingHasSummary_(rec), hasAudioSaved: !!rec.audio_file_id,
    summaryUrl: rec.summary_url, transcriptUrl: rec.transcript_url, audioUrl: rec.audio_url, statusText: rec.status_text, savedBy: rec.confirmed_by, savedAt: rec.confirmed_at,
    transcriptSource: rec.transcript_source || '', webhookStatus: rec.webhook_status || '',
    summaryState: meetingSummaryMeta_(rec).state || '', summaryMissing: (meetingSummaryMeta_(rec).missing || []).slice(0, 20), summaryReason: meetingSummaryMeta_(rec).reason || '',
    parts: meetingSegmentsOf_(rec).map(function (g) { return { segment: g.segment, url: g.url, durationMs: g.durationMs, isFinal: !!g.isFinal, webhook: g.webhook || '' }; }),
    segmentMin: meetingSegmentMinOf_(rec),
    maxMin: meetingTimingOf_(rec).maxMin,
    warnMin: meetingTimingOf_(rec).warnMin,
    maxSegments: meetingMaxSegmentsOf_(rec),
    test: meetingRecIsTest_(rec)
  };
  if (full) {
    out.summary = meetingJson_(rec.summary_json, null) || (meetingSummaryMeta_(rec).state === 'done' ? meetingSummaryFromDb_(rec) : null);   // v76：摘要從 Postgres 讀
    out.transcript = rec.transcript;
    out.segments = meetingSegmentCounts_(rec);
    // v65：小檔不再逐個記到列上 → 未存成段的小檔數從暫存資料夾算
    var pend = 0; Object.keys(out.segments).forEach(function (k) { pend += parseInt(out.segments[k], 10) || 0; });
    if (pend > out.chunkCount) out.chunkCount = pend;
    var capMeta = meetingJson_(rec.caption_meta, {}) || {};
    if (capMeta.captionTxtUrl) out.captionTxtUrl = capMeta.captionTxtUrl;
  }
  return out;
}

/** 已上傳的分段：{<segment>: <最大序號>}（只讀；沒有暫存資料夾就回空，不建立）。 */
function meetingSegmentCounts_(rec) {
  var out = {};
  if (!rec.tmp_folder_id) return out;
  try {
    var listed = meetingListChunks_(rec);
    Object.keys(listed.segments).forEach(function (k) {
      var arr = listed.segments[k];
      out[k] = arr.length ? arr[arr.length - 1].seq : 0;
    });
  } catch (e) {}
  return out;
}

// ---- list / get / create ----
function meetingList_(session, req) {
  req = req || {};
  var today = chicagoNowParts_().date;
  var from = parseYmd_(req.from) || addDaysYmd_(today, 1 - MEETING_DEFAULT_DAYS);
  var to = parseYmd_(req.to) || today;
  if (from > to) { var t = from; from = to; to = t; }
  var limit = parseInt(req.limit, 10);
  if (!isFinite(limit) || limit <= 0) limit = MEETING_LIST_LIMIT_DEFAULT;
  if (limit > MEETING_LIST_LIMIT_MAX) limit = MEETING_LIST_LIMIT_MAX;
  var wantStore = String(req.storeId || '').trim();
  if (meetingOwnStoreOnly_(session) && !meetingReqIsTest_(req)) wantStore = '';
  var rows = meetingReadAll_({ from: from, to: to }).filter(function (r) {
    if (r.status === 'discarded') return false;
    if (!meetingCanSeeRow_(session, r, req)) return false;
    if (r.date && (r.date < from || r.date > to)) return false;
    if (wantStore && r.store_id !== wantStore) return false;
    return true;
  });
  rows.sort(function (a, b) {
    var ka = a.date + 'T' + (a.start_time || '') + '|' + a.created_at;
    var kb = b.date + 'T' + (b.start_time || '') + '|' + b.created_at;
    return ka < kb ? 1 : (ka > kb ? -1 : 0);
  });
  if (rows.length > limit) rows = rows.slice(0, limit);
  return { ok: true, from: from, to: to, rows: rows.map(function (r) { return meetingPublic_(r, false); }), perms: meetingPermsForSession_(session, req) };
}

/**
 * 「會議紀錄」分頁（owner／manager）：讀索引試算表（WuWeiDin Meeting Minutes Database），三間店的會議，可依店別、月份（YYYY-MM）、日期區間篩選；
 * 每列帶音檔／逐字稿／摘要連結與狀態。只讀。manager 是否看得到全部店由 MEETING_RECORDS_ALL_STORES 決定。
 * 沒有錄音／已捨棄的草稿：捨棄的不列；未錄音的草稿也不列（沒東西可看）。
 */
function meetingRecords_(session, req) {
  req = req || {};
  if (!meetingCanRecords_(session)) return meetingFail_('FORBIDDEN');
  var isOwner = isOwnerRole_(meetingRole_(session));
  var home = meetingHomeStore_(session);
  var scopeStore = (!isOwner && !MEETING_RECORDS_ALL_STORES && !meetingReqIsTest_(req)) ? (home ? home.id : '__none__') : '';   // v70：有效 testToken → 三間店
  var wantStore = String(req.storeId || '').trim();
  if (scopeStore) wantStore = scopeStore;
  var month = /^\d{4}-\d{2}$/.test(String(req.month || '').trim()) ? String(req.month).trim() : '';
  var from = parseYmd_(req.from) || '', to = parseYmd_(req.to) || '';
  if (from && to && from > to) { var t = from; from = to; to = t; }
  var limit = parseInt(req.limit, 10);
  if (!isFinite(limit) || limit <= 0 || limit > 300) limit = 300;
  var base = meetingReadAll_().filter(function (r) {
    if (r.status === 'discarded') return false;
    if (!r.audio_file_id && !r.transcript_url && !r.summary_url && r.process_state !== 'audio_saved' && r.status !== 'saved') return false;
    if (scopeStore && r.store_id !== scopeStore && r.store_id !== MEETING_STORE_ALL) return false;
    return true;
  });
  var months = {};
  base.forEach(function (r) { if (r.date) months[String(r.date).slice(0, 7)] = 1; });
  var rows = base.filter(function (r) {
    if (wantStore && r.store_id !== wantStore && r.store_id !== MEETING_STORE_ALL) return false;
    if (month && String(r.date).slice(0, 7) !== month) return false;
    if (from && r.date < from) return false;
    if (to && r.date > to) return false;
    return true;
  });
  rows.sort(function (a, b) {
    var ka = a.date + 'T' + (a.start_time || '') + '|' + a.created_at, kb = b.date + 'T' + (b.start_time || '') + '|' + b.created_at;
    return ka < kb ? 1 : (ka > kb ? -1 : 0);
  });
  var total = rows.length;
  if (rows.length > limit) rows = rows.slice(0, limit);
  return {
    ok: true, total: total, rows: rows.map(function (r) { return meetingPublic_(r, false); }),
    months: Object.keys(months).sort().reverse(),
    stores: STORES.map(function (s) { return { id: s.id, name: s.shortName || s.name }; }),
    storeLocked: scopeStore ? (home ? home.id : '') : ''
  };
}

function meetingGet_(session, req) {
  var got = meetingLoadFor_(session, req && req.meetingId, false, req);
  if (got.err) return got.err;
  var out = meetingPublic_(got.rec, true);
  out.canEdit = meetingCanEditRow_(session, got.rec);
  out.transcribed = meetingReadSegmentRows_(got.rec.meeting_id);
  return { ok: true, meeting: out, transcribed: out.transcribed };
}

function meetingValidTime_(s) { return /^([01]\d|2[0-3]):[0-5]\d$/.test(String(s || '')); }

function meetingCreate_(session, req) {
  if (!meetingCanCreate_(session)) return meetingFail_('FORBIDDEN');
  req = req || {};
  var nowP = chicagoNowParts_();
  var today = nowP.date;
  var rawDate = String(req.date || '').trim();
  var date = rawDate ? parseYmd_(rawDate) : today;
  if (!date || (rawDate && !/^\d{4}-\d{2}-\d{2}$/.test(rawDate))) return meetingFail_('DATE_REQUIRED');
  if (date > today) return meetingFail_('DATE_FUTURE');
  var startTime = String(req.startTime || '').trim() || (date === today ? nowP.time : '');
  if (startTime && !meetingValidTime_(startTime)) return meetingFail_('BAD_TIME');
  // v38：名稱選填，空白時自動命名（Meeting <日期> <時間>）
  var name = String(req.name || '').replace(/\s+/g, ' ').trim().slice(0, 120) || ('Meeting ' + date + (startTime ? ' ' + startTime : ''));
  var storeId = String(req.storeId || '').trim();
  var storeName;
  var home = meetingHomeStore_(session);
  if (isOwnerRole_(meetingRole_(session))) {
    if (storeId !== MEETING_STORE_ALL && !findStore_(storeId)) return meetingFail_('STORE_REQUIRED');
  } else if (meetingOwnStoreOnly_(session) && !meetingReqIsTest_(req)) {   // v70：有效 testToken → 可選三間店（'all' 仍只有 owner）
    if (!home) return meetingFail_('STORE_REQUIRED');
    storeId = home.id;
  } else if (storeId === MEETING_STORE_ALL || !findStore_(storeId)) {
    if (!home) return meetingFail_('STORE_REQUIRED');
    storeId = home.id;
  }
  if (storeId === MEETING_STORE_ALL) storeName = MEETING_DOC_LABELS.allStores;
  else {
    var st = findStore_(storeId);
    storeId = st.id;
    storeName = st.shortName || st.name;
  }
  var attendees = String(req.attendees || '').replace(/\s+/g, ' ').trim().slice(0, 500);
  // v65：不再把整個建立過程放在鎖裡。索引表第一次建立才拿鎖；appendRow 本身是一次原子的追加，
  // 而且不再用 getLastRow() 推算列號（同時有人追加時可能拿到別人的列）——之後每次都用 meetingId 找列。
  // 每場會議自己的暫存資料夾 _tmp/<meetingId> 在這裡先建好（名稱唯一，不會跟別場撞），之後每 30 秒的小檔不用拿鎖也不用寫試算表。
  var newId = 'mtg-' + Utilities.getUuid().replace(/-/g, '').slice(0, 16);
  var tmpId = '';
  try { var tmpRoot = meetingTmpRoot_(true); if (tmpRoot) tmpId = String(tmpRoot.createFolder(newId).getId()); }
  catch (eT) { Logger.log('meetingCreate_ tmp folder: %s', errMsg_(eT)); }   // 失敗也沒關係：第一個小檔會補建
  return (function () {
    var now = chicagoNowParts_().datetime;
    var rec = {
      meeting_id: newId,
      created_at: now, status: 'draft', source: '', name: name, date: date, start_time: startTime,
      store_id: storeId, store: storeName, attendees: attendees,
      creator_account: session.account_id || '', creator_name: session.display_name || '', creator_role: meetingRole_(session),
      audio_mime: '', audio_ms: '0', chunk_count: '0', tmp_folder_id: '', process_state: 'new', process_error: '', process_started: '',
      summary_json: '', transcript: '', summary_url: '', transcript_url: '', doc_id: '', transcript_doc_id: '', audio_url: '', audio_file_id: '', status_text: '',
      confirmed_by: '', confirmed_at: '', updated_at: now, diag: '',
      // v66：段長只依建立時的有效 testToken 決定，忽略前端傳來的 segmentMin／segmentMinutes。
      segment_min: '', meeting_test: '', app_status_text: ''
    };
    var isTest = meetingReqIsTest_(req);
    var timing = meetingTimingForTest_(isTest);
    rec.segment_min = String(timing.segmentMin);
    rec.meeting_test = isTest ? '1' : '';
    var pub = meetingPublic_(rec, true);
    rec.tmp_folder_id = tmpId;
    rec.summary_meta = '';
    meetingDbInsert_(rec);   // v77：新增到 Postgres wuweidin.meetings（store、store_id、start_time 從這裡就進資料庫）
    return { ok: true, meeting: pub, perms: meetingPermsForSession_(session, req) };
  })();
}

// ---- Drive：MEETING_STORAGE.folderName / _tmp / YYYY-MM（只在第一次寫入時建立）----
function meetingParentFolder_() {
  var id = getProp_('MEETING_PARENT_FOLDER_ID') || MEETING_STORAGE.parentFolderId || PHOTO_PARENT_FOLDER_ID;
  var f = DriveApp.getFolderById(id);
  meetingAssertNotLlc_(f);
  return f;
}

function meetingAssertNotLlc_(folder) {
  var n = String(folder && folder.getName ? folder.getName() : '');
  if (/\bLLC\b/i.test(n)) throw new Error('refusing to use an LLC folder');
}

/**
 * v65：同名資料夾的固定選法。之前同時建立而多出同名資料夾時，所有執行都選「最早建立（同時間再比 id）」的那個，
 * 檔案永遠進同一個資料夾；其餘同名資料夾保留不動（不刪、不搬）。剛建好的資料夾 ID 也記在 CacheService，
 * 避免 Drive 依名稱搜尋還沒看到剛建的資料夾時又建一個。
 */
function meetingPickFolder_(parent, name) {
  var ck = 'wwd_mtg_folder_' + String(parent.getId()) + '_' + name;
  var cache = null;
  try { cache = CacheService.getScriptCache(); } catch (e0) { cache = null; }
  var it = parent.getFoldersByName(name), best = null, bestT = 0, bestId = '';
  while (it.hasNext()) {
    var f = it.next();
    var t = 0; try { t = f.getDateCreated ? f.getDateCreated().getTime() : 0; } catch (e1) { t = 0; }
    var fid = String(f.getId());
    if (!best || t < bestT || (t === bestT && fid < bestId)) { best = f; bestT = t; bestId = fid; }
  }
  if (!best && cache) {
    var cid = '';
    try { cid = String(cache.get(ck) || ''); } catch (e2) { cid = ''; }
    if (cid) {
      try { var cf = DriveApp.getFolderById(cid); if (cf && !(cf.isTrashed && cf.isTrashed())) best = cf; } catch (e3) { best = null; }
    }
  }
  if (best && cache) { try { cache.put(ck, String(best.getId()), 21600); } catch (e4) {} }
  return best;
}
/** 找子資料夾；create=true 且找不到時，在鎖裡再找一次才建立（雙重檢查）。拿不到鎖也照建（不擋錄音），建好再對齊到固定選中的那個。 */
function meetingChildFolder_(parent, name, create) {
  var f = meetingPickFolder_(parent, name);
  if (f || !create) return f;
  var made = null;
  try {
    made = meetingWithLock_(function () {
      var again = meetingPickFolder_(parent, name);
      if (again) return again;
      var nf = parent.createFolder(name);
      try { CacheService.getScriptCache().put('wwd_mtg_folder_' + String(parent.getId()) + '_' + name, String(nf.getId()), 21600); } catch (e0) {}
      return nf;
    });
  } catch (e) {
    if (!meetingIsBusy_(e)) throw e;
    made = parent.createFolder(name);
  }
  var pick = meetingPickFolder_(parent, name) || made;
  if (made && pick && String(pick.getId()) !== String(made.getId())) {
    // 別的執行同時也建了同名資料夾，而且被選中的是那個 → 自己剛建、還是空的這個丟垃圾桶（只丟自己剛建的空資料夾）
    try {
      var empty = !made.getFiles().hasNext() && !(made.getFolders && made.getFolders().hasNext());
      if (empty) made.setTrashed(true);
    } catch (e2) {}
  }
  return pick;
}

function meetingRootFolder_(create) {
  return meetingChildFolder_(meetingParentFolder_(), MEETING_STORAGE.folderName, create);
}

/** v65：每場會議的暫存資料夾根目錄 meeting minutes/_tmp。 */
function meetingTmpRoot_(create) {
  var root = meetingRootFolder_(create);
  if (!root) return null;
  return meetingChildFolder_(root, MEETING_STORAGE.tmpFolderName, create);
}
function meetingTmpFolder_(rec, create) {
  if (rec.tmp_folder_id) {
    try { return DriveApp.getFolderById(rec.tmp_folder_id); } catch (e) {}
  }
  var tmp = meetingTmpRoot_(create);
  if (!tmp) return null;
  return meetingChildFolder_(tmp, rec.meeting_id, create);
}

/** 音檔與文件的最終資料夾（依 MEETING_STORAGE.layout）。 */
function meetingFinalFolder_(rec) {
  var folder = meetingRootFolder_(true);
  var layout = MEETING_STORAGE.layout;
  if (layout === 'flat') return folder;
  if (layout === 'store-month') {
    var st = rec.store_id === MEETING_STORE_ALL ? 'All stores' : String(rec.store || 'All stores').replace(/[\\\/:*?"<>|]/g, ' ').trim();
    folder = meetingChildFolder_(folder, st, true);
  }
  var ym = String(rec.date || chicagoNowParts_().date).slice(0, 7);
  return meetingChildFolder_(folder, ym, true);
}

function meetingExtForMime_(mime) {
  var m = String(mime || '').toLowerCase();
  if (m.indexOf('mp4') >= 0 || m.indexOf('m4a') >= 0 || m.indexOf('aac') >= 0) return 'm4a';
  if (m.indexOf('webm') >= 0) return 'webm';
  if (m.indexOf('ogg') >= 0) return 'ogg';
  if (m.indexOf('wav') >= 0) return 'wav';
  if (m.indexOf('mpeg') >= 0 || m.indexOf('mp3') >= 0) return 'mp3';
  return 'bin';
}

/** Gemini 用的 MIME：去掉 codecs 參數；Safari 的 audio/mp4 原樣送。 */
function meetingGeminiMime_(mime) {
  var m = String(mime || '').toLowerCase().split(';')[0].trim();
  if (m === 'audio/x-m4a' || m === 'audio/m4a') return 'audio/mp4';
  if (m === 'video/webm') return 'audio/webm';
  if (m === 'video/mp4') return 'audio/mp4';
  return m || 'audio/webm';
}

function meetingPad_(n, w) { var s = String(n); while (s.length < w) s = '0' + s; return s; }
function meetingChunkName_(segment, seq, mime) { return 'seg' + meetingPad_(segment, 3) + '-' + meetingPad_(seq, 6) + '.' + meetingExtForMime_(mime); }
var MEETING_CHUNK_RE = /^seg(\d{3})-(\d{6})\.([a-z0-9]+)$/;

/**
 * 收一段錄音（base64）。同名檔已存在就略過（重送安全）。依序號命名，合併時依序號排序，所以抵達順序不影響。
 * req: {meetingId, segment (1..), seq (1..), mime, data, elapsedMs, kind:'record'|'attach'}
 */
function meetingChunk_(session, req) {
  req = req || {};
  var got = meetingLoadFor_(session, req.meetingId, true);
  if (got.err) return got.err;
  var rec = got.rec;
  var segment = parseInt(req.segment, 10), seq = parseInt(req.seq, 10);
  var maxSegsChunk = meetingMaxSegmentsOf_(rec);
  if (!(segment >= 1 && segment <= maxSegsChunk && seq >= 1 && seq <= 999999)) return meetingFail_(segment > maxSegsChunk ? 'TOO_MANY_SEGMENTS' : 'BAD_REQUEST');
  var mime = String(req.mime || '').trim();
  if (!/^(audio|video)\/[a-z0-9.+-]+(;.*)?$/i.test(mime)) return meetingFail_('BAD_MIME');
  var elapsed = parseInt(req.elapsedMs, 10) || 0;
  if (elapsed > MEETING_MAX_MIN * 60000 + MEETING_MAX_GRACE_MS) return meetingFail_('TOO_LONG');
  var b64 = String(req.data || '');
  if (!b64) return meetingFail_('EMPTY_CHUNK');
  if (b64.length * 0.75 > MEETING_CHUNK_MAX_BYTES) return meetingFail_('CHUNK_TOO_BIG');
  var bytes;
  try { bytes = Utilities.base64Decode(b64); } catch (e) { return meetingFail_('BAD_CHUNK'); }
  if (rec.audio_file_id || ['new', 'recording', 'error'].indexOf(rec.process_state) < 0 || (rec.process_state === 'error' && rec.transcript)) return meetingFail_('ALREADY_ENDED');
  // v64：這一段已經存成音檔了（例如回應遺失後重送）→ 當作重複，不再寫小檔
  if (meetingSegmentFind_(rec, segment)) return { ok: true, segment: segment, seq: seq, duplicate: true, segmentSaved: true, chunkCount: parseInt(rec.chunk_count, 10) || 0 };
  // v65：小檔不拿鎖、不寫試算表。存在這場會議自己的 _tmp/<meetingId>/，檔名＝段號＋序號（segSSS-NNNNNN），
  // 所以不同會議不可能撞名；同名已存在＝重送（回 duplicate:true）。同時重送兩次而多一個同名檔也沒關係：合併時依序號去重。
  var folder = meetingTmpFolder_(rec, true);
  if (!folder) return meetingFail_('SERVER_ERROR', 'tmp folder');
  var name = meetingChunkName_(segment, seq, mime);
  var dup = folder.getFilesByName(name).hasNext();
  if (!dup) folder.createFile(Utilities.newBlob(bytes, mime.split(';')[0], name));
  // 只在這場會議第一次收到錄音（或出錯後重新收到）時寫一次列（短鎖）。拿不到鎖也不影響已經存好的小檔：段存檔時會再寫。
  var fid = String(folder.getId());
  if (rec.process_state === 'new' || rec.process_state === 'error' || String(rec.tmp_folder_id || '') !== fid || !rec.audio_mime) {
    try {
      meetingWithLock_(function () {
        var cur = meetingFind_(rec.meeting_id);
        if (!cur) return;
        cur.tmp_folder_id = fid;
        if (!cur.audio_mime) cur.audio_mime = mime;
        cur.source = 'recorded';
        if (elapsed > (parseInt(cur.audio_ms, 10) || 0)) cur.audio_ms = String(Math.min(elapsed, MEETING_MAX_MIN * 60000));
        if (cur.process_state === 'new' || cur.process_state === 'error') cur.process_state = 'recording';
        meetingWrite_(cur);
      });
    } catch (eM) { if (!meetingIsBusy_(eM)) throw eM; }
  }
  return { ok: true, segment: segment, seq: seq, duplicate: dup };
}

/** 前端診斷資訊（錄音失敗、麥克風測試）寫進 diag 欄（保留最近 10 筆）。 */
function meetingDiag_(session, req) {
  req = req || {};
  var got = meetingLoadFor_(session, req.meetingId, false);
  if (got.err) return got.err;
  var d = req.diag || {};
  var entry = {
    at: chicagoNowParts_().datetime,
    event: String(d.event || '').slice(0, 40),
    error: String(d.error || '').slice(0, 80),
    message: String(d.message || '').slice(0, 200),
    mimeType: String(d.mimeType || '').slice(0, 80),
    userAgent: String(d.userAgent || '').slice(0, 300),
    peak: d.peak == null ? '' : Number(d.peak),
    topLevel: d.topLevel === true
  };
  return meetingWithLock_(function () {
    var cur = meetingFind_(got.rec.meeting_id);
    var list = meetingJson_(cur.diag, []);
    if (!Array.isArray(list)) list = [];
    list.push(entry);
    if (list.length > 10) list = list.slice(list.length - 10);
    cur.diag = JSON.stringify(list);
    meetingWrite_(cur);
    return { ok: true };
  });
}

/** 依序號列出暫存音檔，分段（segment）分組。 */
function meetingListChunks_(rec) {
  var folder = meetingTmpFolder_(rec, false);
  if (!folder) return { folder: null, segments: {} };
  var it = folder.getFiles();
  var segs = {};
  while (it.hasNext()) {
    var f = it.next();
    var m = MEETING_CHUNK_RE.exec(f.getName());
    if (!m) continue;
    var sg = parseInt(m[1], 10), sq = parseInt(m[2], 10);
    var arr = (segs[sg] = segs[sg] || []);
    var seen = false;
    for (var q = 0; q < arr.length; q++) if (arr[q].seq === sq) { seen = true; break; }
    if (!seen) arr.push({ seq: sq, file: f });   // v65：同序號重複的檔只算一次
  }
  Object.keys(segs).forEach(function (k) { segs[k].sort(function (a, b) { return a.seq - b.seq; }); });
  return { folder: folder, segments: segs };
}

/**
 * 結束錄音：檢查分段都到齊 → 把各段接成音檔存進 Drive（先存音檔，之後 STT／摘要失敗也不會掉資料）→ process_state=audio_saved。
 * req.expected = {<segment>: <最後序號>}（前端記錄的）。缺的序號回 MISSING_CHUNKS 讓前端補送。可重複呼叫（已存過就直接回成功）。
 * 前端接著呼叫 meeting.process（可重試）並輪詢 meeting.status。
 */
function meetingEnd_(session, req) {
  req = req || {};
  var got = meetingLoadFor_(session, req.meetingId, true);
  if (got.err) {
    // v64：已完成（status=saved）的會議重送 meeting.end（回應遺失）→ 直接回成功
    var done0 = meetingFind_(req && req.meetingId);
    if (done0 && done0.status === 'saved' && meetingCanSeeRow_(session, done0) && meetingSegmentsOf_(done0).length) return { ok: true, state: 'done', audioUrl: done0.audio_url, already: true, parts: meetingSegmentsOf_(done0).length };
    return got.err;
  }
  var rec = got.rec;
  if (rec.audio_file_id || ['audio_saved', 'transcribing', 'summarizing', 'saving'].indexOf(rec.process_state) >= 0) {
    var already = { ok: true, state: rec.process_state === 'audio_saved' || rec.audio_file_id ? 'audio_saved' : rec.process_state, audioUrl: rec.audio_url, already: true };
    // v39：音檔先前已存（例如回應遺失後重試）但字幕還沒收到 → 這次補收並送出
    if (!rec.transcript_source && req.captions && typeof req.captions === 'object') {
      var got2 = meetingWithLock_(function () { var c0 = meetingFind_(rec.meeting_id); var has0 = meetingApplyCaptions_(c0, req); meetingWrite_(c0); return has0; });
      // v73：字幕照存，但不再送 Meeting Minutes webhook（原 v72 第 14703 行）
    }
    return already;
  }
  var listed = meetingListChunks_(rec);
  var missing = [];
  var expected = req.expected || {};
  Object.keys(expected).forEach(function (k) {
    if (meetingSegmentFind_(rec, parseInt(k, 10))) return;   // v64：這段已經存好（小檔已清掉），不用再檢查
    var last = parseInt(expected[k], 10) || 0;
    var have = {};
    (listed.segments[parseInt(k, 10)] || []).forEach(function (c) { have[c.seq] = 1; });
    for (var i = 1; i <= last; i++) if (!have[i]) missing.push({ segment: parseInt(k, 10), seq: i });
  });
  if (missing.length) return { ok: false, code: 'MISSING_CHUNKS', error: 'MISSING_CHUNKS', missing: missing };
  var segKeys = Object.keys(listed.segments).filter(function (k) { return !meetingSegmentFind_(rec, parseInt(k, 10)) && listed.segments[k].length; }).sort(function (a, b) { return a - b; });
  if (!segKeys.length && !meetingSegmentsOf_(rec).length) return meetingFail_('NO_AUDIO');
  var clientMs = parseInt(req.durationMs, 10) || 0;
  var endRes_hasCaptions = false;
  try {
    // v64：還沒存的段（通常沒有；舊版網頁或最後一段的 meeting.segment 沒送到時）在這裡逐段存，每段一個檔
    var lastKey = segKeys.length ? segKeys[segKeys.length - 1] : '';
    var segLen = meetingSegmentMinOf_(rec) * 60000;
    segKeys.forEach(function (k) {
      var n = parseInt(k, 10), st = (n - 1) * segLen;
      var dur = k === lastKey ? Math.max(0, clientMs - st) : segLen;   // v65：小檔不再逐個更新 audio_ms → 長度由前端的總長推算
      var savedEnt = meetingSaveSegmentFile_(rec, n, listed.segments[k], { isFinal: k === lastKey, startMs: st, durationMs: dur });
      if (savedEnt && !savedEnt.already) meetingMacForwardSegment_(rec.meeting_id, n, { captions: '', language: '' });   // v72：Mac 收音端點（開關關閉＝完全不呼叫；失敗只記錄，不影響存檔）
      rec = meetingFind_(rec.meeting_id);
    });
    try { var tf0 = meetingTmpFolder_(rec, false); if (tf0 && tf0.getName() === rec.meeting_id) tf0.setTrashed(true); } catch (e2) {}
    var endRes = meetingWithLock_(function () {
      var cur = meetingFind_(rec.meeting_id);
      var segs = meetingSegmentsOf_(cur);
      if (segs.length) segs[segs.length - 1].isFinal = true;
      cur.segments_json = JSON.stringify(segs);
      endRes_hasCaptions = meetingApplyCaptions_(cur, req);
      cur.audio_file_id = segs.map(function (g) { return g.fileId; }).join(',');
      cur.audio_url = segs.map(function (g) { return g.url; }).join(' ');
      cur.tmp_folder_id = '';
      var segMs = segs.reduce(function (a, g) { return a + (parseInt(g.durationMs, 10) || 0); }, 0);
      var ms = Math.max(clientMs, segMs, parseInt(cur.audio_ms, 10) || 0);
      cur.audio_ms = String(Math.min(ms, MEETING_MAX_MIN * 60000 + MEETING_MAX_GRACE_MS));
      // v64：Apps Script 不再處理音檔 → 音檔存好就算完成；逐字稿／摘要由 Meeting Minutes 在背景處理
      cur.status = 'saved';
      cur.process_state = 'done';
      cur.process_error = '';
      cur.process_started = '';
      cur.confirmed_by = session.display_name || session.account_id || '';
      cur.confirmed_at = chicagoNowParts_().datetime;
      if (!cur.summary_meta) cur.summary_meta = JSON.stringify({ state: 'waiting', since: cur.confirmed_at });   // v73：會議紀錄等 Mac 逐字稿
      meetingWrite_(cur);
      return { ok: true, state: 'done', audioUrl: cur.audio_url, saved: true, parts: segs.length };
    });
    // 整場完成 → webhook（在鎖外；失敗或沒設定都不影響音檔）。舊模式（沒開分段模式）跟 v39 一樣只在有字幕時送。
    // v73：整場完成不再送 Meeting Minutes webhook（原 v72 第 14758 行）。會議紀錄在 Mac 送完 /audio/complete 之後試一次（下面）。
    try { var macDone = meetingMacComplete_(rec.meeting_id); if (macDone) endRes.mac = { complete: macDone.status }; } catch (eMac) { Logger.log('mac complete error: %s', meetingMacRedact_(errMsg_(eMac))); }   // v72：整場結束 → POST <Mac>/audio/complete（開關關閉＝完全不呼叫；失敗只記錄）
    endRes.transcribed = meetingReadSegmentRows_(rec.meeting_id);
    // v73：試著產生會議紀錄。Mac 逐字稿通常還沒到 → 只記「等待」，之後由 meeting.segments／meeting.status／meeting.resume 再試。永遠不丟例外、不影響音檔與回應的其他欄位。
    if (req.deferNotify !== true) endRes.summary = meetingSummaryPublic_(meetingSummaryTry_(rec.meeting_id, { via: 'end', rows: endRes.transcribed }));
    return endRes;
  } catch (err) {
    if (meetingIsBusy_(err)) return meetingFail_('BUSY');   // v65：只是鎖忙，不算失敗；已存的段都記好了，前端退避後重送 meeting.end
    Logger.log('meetingEnd_ error: %s', errMsg_(err));
    try { meetingSetState_(rec.meeting_id, 'error', 'audio:' + 'DRIVE_SAVE_FAILED'); } catch (eS) {}
    return { ok: false, code: 'DRIVE_SAVE_FAILED', error: 'DRIVE_SAVE_FAILED', stage: 'audio', detail: errMsg_(err), state: 'error' };
  }
}

// =====================================================================================
// v64：每 6 分鐘一段（segment）
// 前端每 6 分鐘換一個新的 MediaRecorder 接著錄（新的先開、舊的再停 → 段與段之間不留空白，最多重疊不到 1 秒），
// 所以每段都有自己的檔頭、可以單獨播放（Safari＝audio/mp4，Chrome＝audio/webm;codecs=opus）。
// 舊的那段停下後（最後一個 30 秒小檔已送出），前端呼叫 meeting.segment：
//   ① 檢查這段 1..lastSeq 的小檔都到齊（缺的回 MISSING_CHUNKS，前端補送後重試）；
//   ② 把這段的小檔接成一個音檔存進 meeting minutes/YYYY-MM（檔名「… audio (part N).ext」），清掉這段的小檔；
//   ③ 記進索引列 segments_json；④ MEETING_MINUTES_SEGMENT_MODE=on 時把這段 POST 給 Meeting Minutes（kind:'segment'）。
// 一次呼叫只處理一段（6 分鐘 × 32 kbps ≈ 1.4 megabytes），幾秒內完成，遠低於 Apps Script 每次 6 分鐘的上限。
// 可以重送：同一段已存過就直接回成功（already:true），不會存兩份。
// =====================================================================================
var MEETING_SEGMENT_MODE_PROP = 'MEETING_MINUTES_SEGMENT_MODE';
function meetingSegmentModeOn_() { return /^(on|true|1|yes)$/i.test(String(getProp_(MEETING_SEGMENT_MODE_PROP) || '').trim()); }
function meetingSegmentsOf_(rec) {
  var arr = meetingJson_(rec && rec.segments_json, []);
  if (!Array.isArray(arr)) return [];
  return arr.filter(function (g) { return g && g.segment && g.fileId; }).sort(function (a, b) { return a.segment - b.segment; });
}
function meetingSegmentFind_(rec, segment) {
  var list = meetingSegmentsOf_(rec);
  for (var i = 0; i < list.length; i++) if (list[i].segment === segment) return list[i];
  return null;
}

/** 把一段的小檔接起來存成一個 Drive 音檔，記進 segments_json（在鎖裡寫列）。回傳該段的紀錄。 */
/**
 * 把一段的小檔接起來存成一個 Drive 音檔，記進 segments_json。
 * v65：合併、建檔都在鎖外；鎖裡只「重新讀列 → 這段還沒記過就記上 → 寫列」。
 * 同一段同時被存兩次（重送）：先記上的算數，後到的把自己剛建的檔丟垃圾桶並回 already:true。鎖拿不到 → 剛建的檔丟掉、小檔保留，丟 BUSY 讓前端重送。
 */
function meetingSaveSegmentFile_(rec, segment, chunks, opt) {
  opt = opt || {};
  var part = meetingCombineSegment_(chunks, rec.audio_mime);
  var ext = meetingExtForMime_(part.mime);
  var folder = meetingFinalFolder_(rec);
  var f = folder.createFile(Utilities.newBlob(part.bytes, part.mime, meetingAudioFileName_(rec, segment, ext)));
  var url = f.getUrl ? f.getUrl() : ('https://drive.google.com/file/d/' + f.getId() + '/view');
  var entry = {
    segment: segment, fileId: f.getId(), url: url, mime: part.mime, bytes: part.size, chunks: chunks.length,
    startMs: Math.max(0, parseInt(opt.startMs, 10) || (segment - 1) * meetingSegmentMinOf_(rec) * 60000),
    durationMs: Math.max(0, Math.min(parseInt(opt.durationMs, 10) || 0, meetingSegmentMinOf_(rec) * 60000 + MEETING_MAX_GRACE_MS)),
    isFinal: opt.isFinal === true, captionCount: parseInt(opt.captionCount, 10) || 0, savedAt: chicagoNowParts_().datetime, webhook: '', webhookRun: '', webhookError: ''
  };
  var res;
  try {
    res = meetingWithLock_(function () {
      var cur = meetingFind_(rec.meeting_id);
      if (!cur) throw new Error('meeting row not found: ' + rec.meeting_id);
      var prev = meetingSegmentFind_(cur, segment);
      if (prev) return { entry: prev, already: true };
      var segs = meetingSegmentsOf_(cur);
      if (!entry.durationMs) {
        var am = parseInt(cur.audio_ms, 10) || 0;
        entry.durationMs = Math.max(0, Math.min(am - entry.startMs, meetingSegmentMinOf_(cur) * 60000 + MEETING_MAX_GRACE_MS));
        if (!entry.durationMs) entry.durationMs = Math.min(chunks.length * MEETING_CHUNK_MS, meetingSegmentMinOf_(cur) * 60000 + MEETING_MAX_GRACE_MS);
      }
      segs.push(entry);
      segs.sort(function (a, b) { return a.segment - b.segment; });
      cur.segments_json = JSON.stringify(segs);
      cur.chunk_count = String((parseInt(cur.chunk_count, 10) || 0) + chunks.length);
      if (!cur.audio_mime) cur.audio_mime = part.mime;
      var endMs = entry.startMs + entry.durationMs;
      if (endMs > (parseInt(cur.audio_ms, 10) || 0)) cur.audio_ms = String(Math.min(endMs, MEETING_MAX_MIN * 60000 + MEETING_MAX_GRACE_MS));
      cur.source = cur.source || 'recorded';
      if (cur.process_state === 'new') cur.process_state = 'recording';
      meetingWrite_(cur);
      return { entry: entry, already: false };
    });
  } catch (err) {
    try { f.setTrashed(true); } catch (e1) {}
    throw err;
  }
  if (res.already) {
    try { f.setTrashed(true); } catch (e2) {}
    var copy = {}; Object.keys(res.entry).forEach(function (k) { copy[k] = res.entry[k]; }); copy.already = true;
    return copy;
  }
  chunks.forEach(function (c) { try { c.file.setTrashed(true); } catch (e) {} });
  return entry;
}

/**
 * meeting.segment：req = {meetingId, segment, lastSeq, startMs, durationMs, isFinal, captions:{segments:[{ms,text}], lang}, test}
 */
function meetingSegmentSave_(session, req) {
  req = req || {};
  var got = meetingLoadFor_(session, req.meetingId, true);
  if (got.err) return got.err;
  var rec = got.rec;
  var segment = parseInt(req.segment, 10), lastSeq = parseInt(req.lastSeq, 10);
  var maxSegs = meetingMaxSegmentsOf_(rec);
  if (!(segment >= 1 && segment <= maxSegs)) return meetingFail_(segment > maxSegs ? 'TOO_MANY_SEGMENTS' : 'BAD_REQUEST');
  if (!(lastSeq >= 1 && lastSeq <= 999999)) return meetingFail_('BAD_REQUEST');
  var startMs = parseInt(req.startMs, 10) || 0;
  if (startMs > MEETING_MAX_MIN * 60000 + MEETING_MAX_GRACE_MS) return meetingFail_('TOO_LONG');
  var prev = meetingSegmentFind_(rec, segment);
  if (prev) return { ok: true, already: true, segment: segment, fileId: prev.fileId, audioUrl: prev.url, webhook: { status: prev.webhook || '', runUuid: prev.webhookRun || '', error: prev.webhookError || '' } };
  if (rec.audio_file_id || ['new', 'recording', 'error'].indexOf(rec.process_state) < 0) return meetingFail_('ALREADY_ENDED');
  var listed = meetingListChunks_(rec);
  var have = {};
  (listed.segments[segment] || []).forEach(function (c) { have[c.seq] = 1; });
  var missing = [];
  for (var i = 1; i <= lastSeq; i++) if (!have[i]) missing.push({ segment: segment, seq: i });
  if (missing.length) return { ok: false, code: 'MISSING_CHUNKS', error: 'MISSING_CHUNKS', missing: missing };
  var chunks = (listed.segments[segment] || []).filter(function (c) { return c.seq <= lastSeq; });
  var capText = meetingFormatCaptions_(req.captions || {});
  var entry;
  try {
    entry = meetingSaveSegmentFile_(rec, segment, chunks, { startMs: startMs, durationMs: req.durationMs, isFinal: req.isFinal === true || segment === maxSegs, captionCount: capText.count });
  } catch (err) {
    if (meetingIsBusy_(err)) return meetingFail_('BUSY');   // v65：小檔還在，前端稍後重送這一段
    Logger.log('meetingSegmentSave_ error: %s', errMsg_(err));
    return { ok: false, code: 'DRIVE_SAVE_FAILED', error: 'DRIVE_SAVE_FAILED', stage: 'audio', detail: errMsg_(err) };
  }
  var out = { ok: true, segment: segment, fileId: entry.fileId, audioUrl: entry.url, isFinal: entry.isFinal };
  if (entry.already) { out.already = true; out.transcribed = meetingReadSegmentRows_(rec.meeting_id); return out; }   // v65：另一次同時的呼叫已經存好這段（也由它送 webhook）
  rec = meetingFind_(rec.meeting_id) || rec;
  // v66：一般會議仍完全遵守 MEETING_MINUTES_SEGMENT_MODE；測試模式會議即使開關關閉也送 kind:'segment'，且一定帶 test:true。
  var macLang = (req.captions && typeof req.captions === 'object' && MEETING_CAPTION_LANGS.indexOf(String(req.captions.lang || '')) >= 0) ? String(req.captions.lang) : '';
  try {
    // v73：分段不再送 Meeting Minutes webhook（原 v72 第 14891 行）。v72 的 Mac 收音轉送照舊（下面 finally）。
  } finally {
    // v72：存檔成功後，把「這一段接好的整段音檔」（不是 30 秒小檔）另外 POST 給 Mac 收音端點。開關關閉／網址空白＝回 null、完全不呼叫。永遠不丟例外。
    var macRes = meetingMacForwardSegment_(rec.meeting_id, segment, { captions: capText.text, language: macLang });
    if (macRes) out.mac = { status: macRes.status, jobId: macRes.jobId || '', error: macRes.error || '' };
  }
  out.transcribed = meetingReadSegmentRows_(rec.meeting_id);
  return out;
}

/** 分段 webhook payload（kind:'segment'）。鍵名固定；captions 只放這一段的字幕。 */
function meetingBuildSegmentPayload_(rec, g, captionText, test) {
  var meta = meetingJson_(rec.caption_meta, {}) || {};
  var baseMs = meetingValidMs_(meta.startedAtMs) || 0;
  var p = {
    kind: 'segment',
    meetingId: rec.meeting_id,
    segment: g.segment,
    maxSegments: meetingMaxSegmentsOf_(rec),
    segmentMinutes: meetingSegmentMinOf_(rec),
    isFinal: !!g.isFinal,
    store: rec.store || '',
    date: rec.date || '',
    name: rec.name || '',
    segmentStartSec: Math.round((g.startMs != null && g.startMs !== '' ? g.startMs : (g.segment - 1) * meetingSegmentMinOf_(rec) * 60000) / 1000),
    durationSec: Math.round((g.durationMs || 0) / 1000),
    attendees: meetingWebhookAttendees_(rec.attendees),
    recorder: rec.creator_name || rec.creator_account || '',
    language: String(meta.language || 'zh-TW'),
    driveFileId: g.fileId,
    audioFileUrl: g.url,
    mimeType: g.mime || '',
    sizeBytes: g.bytes || 0,
    captions: captionText || '',
    source: captionText ? 'live-captions' : 'audio',
    test: meetingRecIsTest_(rec)
  };
  if (baseMs) { p.startedAt = new Date(baseMs + (g.startMs || 0)).toISOString(); p.endedAt = new Date(baseMs + (g.startMs || 0) + (g.durationMs || 0)).toISOString(); }
  return p;
}
/** 送一段的 webhook，結果寫回 segments_json。永遠不丟例外。 */
/** 送一段的 webhook，結果寫回 segments_json。永遠不丟例外。v65：同樣先認領（該段 webhook=sending），同一段不會同時送兩次、送過的不再送。 */
function meetingForwardSegmentWebhook_(meetingId, segment, captionText, test) {
  if (!MEETING_MM_WEBHOOK_ENABLED) return { status: '', run: '', error: MEETING_MM_WEBHOOK_OFF };   // v73：停送 Meeting Minutes
  var rec = meetingFind_(meetingId);
  var g = rec && meetingSegmentFind_(rec, segment);
  if (!g) return { status: '', run: '', error: 'NO_SEGMENT' };
  var cfg = meetingWebhookConfig_();
  var nowMs = meetingNowMs_();
  var claimId = Utilities.getUuid().replace(/-/g, '').slice(0, 12);
  var setSeg = function (cur, fn) {
    var segs = meetingSegmentsOf_(cur), hit = null;
    segs.forEach(function (x) { if (x.segment === segment) { hit = x; } });
    if (!hit) return null;
    var r = fn(hit);
    cur.segments_json = JSON.stringify(segs);
    return r;
  };
  var claimed = meetingWithLock_(function () {
    var cur = meetingFind_(meetingId);
    var x = cur && meetingSegmentFind_(cur, segment);
    if (!x) return { skip: { status: '', run: '', error: 'NO_SEGMENT' } };
    if (x.webhook === 'sent') return { skip: { status: 'sent', run: x.webhookRun || '', error: '', already: true } };
    if (x.webhook === 'sending' && nowMs - (parseInt(x.webhookClaimAt, 10) || 0) < MEETING_WEBHOOK_STALE_MS) return { skip: { status: 'sending', run: '', error: '', already: true } };
    if (!cfg) {
      setSeg(cur, function (h) { h.webhook = MEETING_WEBHOOK_PENDING; h.webhookRun = ''; h.webhookError = 'WEBHOOK_NOT_CONFIGURED'; });
      meetingWrite_(cur);
      return { skip: { status: MEETING_WEBHOOK_PENDING, run: '', error: 'WEBHOOK_NOT_CONFIGURED' } };
    }
    setSeg(cur, function (h) { h.webhook = 'sending'; h.webhookClaim = claimId; h.webhookClaimAt = nowMs; });
    meetingWrite_(cur);
    return { rec: cur, g: meetingSegmentFind_(cur, segment) };
  });
  if (claimed.skip) return claimed.skip;
  var out = meetingPostWebhook_(cfg, meetingBuildSegmentPayload_(claimed.rec, claimed.g, captionText, test));
  var commit = function () {
    var cur = meetingFind_(meetingId);
    if (!cur) return;
    var x = meetingSegmentFind_(cur, segment);
    if (!x || x.webhook !== 'sending' || x.webhookClaim !== claimId) return;
    setSeg(cur, function (h) { h.webhook = out.status; h.webhookRun = out.run || ''; h.webhookError = out.error || ''; delete h.webhookClaim; delete h.webhookClaimAt; });
    meetingWrite_(cur);
  };
  try { meetingWithLock_(commit, MEETING_LOCK_RESULT_WAIT_MS); }
  catch (e) {
    if (!meetingIsBusy_(e)) throw e;
    try { meetingWithLock_(commit, MEETING_LOCK_RESULT_WAIT_MS); } catch (e2) { Logger.log('segment webhook result not recorded (lock busy)'); }
  }
  return out;
}

// =====================================================================================
// v72：把「存好的整段音檔」另外 POST 給 MacBook Air 收音端點（Todd 12/8 19:33 CT，經 Mango 轉達）
//   Script Properties（全部預設＝關閉／空白；沒設＝關閉）：
//     MEETING_MAC_RECEIVER_ENABLED  on/true/1/yes 才開（總開關）。關閉時完全不呼叫 Mac，行為與 v70 相同。
//     MEETING_MAC_RECEIVER_URL      Mac 端點的基底網址（例 https://xxx；程式會接 /audio 與 /audio/complete）。空白＝不呼叫。只接受 https://（本機測試的 http://127.0.0.1／localhost 例外）。
//     MEETING_MAC_RECEIVER_TOKEN    選填。有設就帶 X-Receiver-Token 標頭。絕不寫進 log／索引／回傳給瀏覽器。
//   送什麼：每一段「存進 Drive 成功」之後（meeting.segment 或 meeting.end 補存的段），把 Drive 上那個可單獨播放的整段檔 multipart/form-data POST 到 <URL>/audio。
//     欄位：audio（檔案）、meeting_id、segment_index（從 1 起算）、timestamp（送出當下的 UTC ISO 8601）、drive_folder_path（例 meeting minutes/2026-12）、captions（這一段的即時字幕，可為空）；
//     選填：language_hint、meeting_date、meeting_name、start_ms、duration_ms、is_final、test（true/false）。預期回 202＋{job_id, poll_url}。
//     整場結束（meeting.end 成功，含 meeting.finish／meeting.resume 補完）→ POST <URL>/audio/complete（JSON：meeting_id、meeting_date、meeting_name、drive_folder_path、segment_count、segments_accepted、duration_ms、test、timestamp）。
//   一般會議與測試會議都送。Drive 存檔照舊、永遠先做；Mac 的任何失敗（連不上、逾時、非 202、例外）只記在該段 segments_json 的 macStatus／macJobId／macPollUrl／macError／macAt，絕不丟例外、不影響 Drive 結果與 Meeting Minutes webhook。
//   不重複送：送之前先在鎖裡「認領」（macStatus 還是空的才送，先記 sending）；重送 meeting.segment／meeting.end 走 already 路徑，不會再送。失敗的段不會自動重送（Drive 仍有檔案）。
// =====================================================================================
var MEETING_MAC_ENABLED_PROP = 'MEETING_MAC_RECEIVER_ENABLED';
var MEETING_MAC_URL_PROP = 'MEETING_MAC_RECEIVER_URL';
var MEETING_MAC_TOKEN_PROP = 'MEETING_MAC_RECEIVER_TOKEN';

/** 設定；開關關閉或網址空白 → null（呼叫端完全不做事）。valid=false 表示網址不是 https（只記錄錯誤、不送）。 */
function meetingMacConfig_() {
  try {
    if (!/^(on|true|1|yes)$/i.test(String(getProp_(MEETING_MAC_ENABLED_PROP) || '').trim())) return null;
    var url = String(getProp_(MEETING_MAC_URL_PROP) || '').trim().replace(/\/+$/, '');
    if (!url) return null;
    var valid = /^https:\/\/[^\s\/]+/i.test(url) || /^http:\/\/(127\.0\.0\.1|localhost)(:\d+)?(\/|$)/i.test(url);
    return { base: url, token: String(getProp_(MEETING_MAC_TOKEN_PROP) || '').trim(), valid: valid };
  } catch (e) { return null; }
}
function meetingMacRedact_(text) {
  var out = String(text == null ? '' : text);
  try { var t = String(getProp_(MEETING_MAC_TOKEN_PROP) || ''); if (t && t.length >= 4) out = out.split(t).join('***'); } catch (e) {}
  return out;
}
/** 與 meetingFinalFolder_ 同規則的路徑文字（不碰 Drive）：meeting minutes/YYYY-MM（layout month）。 */
function meetingFinalFolderPath_(rec) {
  var parts = [MEETING_STORAGE.folderName];
  var layout = MEETING_STORAGE.layout;
  if (layout !== 'flat') {
    if (layout === 'store-month') parts.push(rec.store_id === MEETING_STORE_ALL ? 'All stores' : String(rec.store || 'All stores').replace(/[\\\/:*?"<>|]/g, ' ').trim());
    parts.push(String(rec.date || chicagoNowParts_().date).slice(0, 7));
  }
  return parts.join('/');
}
function meetingMacJson_(resp) { try { return JSON.parse(resp.getContentText()); } catch (e) { return null; } }
function meetingMacErrFrom_(code, body) {
  var d = body && (body.error || body.detail || body.message);
  return 'HTTP_' + code + (d ? ':' + String(typeof d === 'string' ? d : JSON.stringify(d)).slice(0, 80) : '');
}
// =====================================================================================
// v76（Todd 12/9 1:19–1:22 AM CT 同意；本檔是 v75 的本機副本，尚未部署）：逐字稿與會議紀錄改存／改讀本機 Postgres wuweidin，
//   經過 Mac 接收程式（Apps Script 連不到 Mac 的 localhost，Postgres 不對外開放）：
//     POST <MEETING_MAC_RECEIVER_URL>/minutes/read   { meeting_id, fields:['transcript'|'summary'] } → { found, transcript, summary_json, summary_state, summary_url, ... }
//     POST <MEETING_MAC_RECEIVER_URL>/minutes/write  { meeting_id, summary_json, summary_state, updated_at, [meeting_date, store, name, attendees, is_test] }
//   驗證：和 /audio 相同，標頭 X-Receiver-Token（Script Property MEETING_MAC_RECEIVER_TOKEN）。同樣受 MEETING_MAC_RECEIVER_ENABLED／URL 開關控制。
//   不再：讀試算表 transcript_full 欄；建 Google 會議紀錄文件（meetingBuildSummaryDoc_ 不再被呼叫）；把 summary_json／summary_url／doc_id 寫進試算表。
//   仍然寫試算表的只有狀態／協調欄 summary_meta（state、attempts、claim、transcriptSha…，沒有摘要內容）與原本的 Meetings 其他欄。
// =====================================================================================
/** 呼叫 Mac 接收程式的資料庫端點。永遠不丟例外。回 {ok:true, body} 或 {ok:false, error}（錯誤文字已遮掉 token）。 */
function meetingMacDbCall_(path, bodyObj) {
  var cfg = meetingMacConfig_();
  if (!cfg) return { ok: false, error: 'MAC_DISABLED' };
  if (!cfg.valid) return { ok: false, error: 'URL_NOT_HTTPS' };
  try {
    var headers = {};
    if (cfg.token) headers['X-Receiver-Token'] = cfg.token;
    var resp = UrlFetchApp.fetch(cfg.base + path, { method: 'post', contentType: 'application/json', headers: headers, payload: JSON.stringify(bodyObj), muteHttpExceptions: true, followRedirects: true });
    var code = resp.getResponseCode(), body = meetingMacJson_(resp);
    if (code >= 200 && code < 300 && body && body.ok) return { ok: true, body: body };
    return { ok: false, error: meetingMacErrFrom_(code, body) };
  } catch (e) {
    return { ok: false, error: meetingMacRedact_('EXCEPTION:' + errMsg_(e)).slice(0, 160) };
  }
}
/** v76：這場會議在 Postgres 的摘要（summary_json 物件）；沒有／讀不到 → null。 */
function meetingSummaryFromDb_(rec) {
  var r = meetingMacDbCall_('/minutes/read', { meeting_id: String(rec.meeting_id || '').trim(), fields: ['summary'] });
  if (!r.ok || !r.body.found || !r.body.summary_json || typeof r.body.summary_json !== 'object') return null;
  return r.body.summary_json;
}
/** v76：摘要是否已做好（Postgres 有摘要，試算表只留 summary_meta.state='done'；舊列仍可能有 summary_json）。 */
function meetingHasSummary_(rec) {
  return !!(rec && rec.summary_json) || meetingSummaryMeta_(rec).state === 'done';
}
function meetingMacSetSeg_(cur, segment, fn) {
  var segs = meetingSegmentsOf_(cur), hit = null;
  segs.forEach(function (x) { if (x.segment === segment) hit = x; });
  if (!hit) return false;
  fn(hit);
  cur.segments_json = JSON.stringify(segs);
  return true;
}

/**
 * 一段存好之後送給 Mac。回傳 null＝沒有呼叫（開關關閉／網址空白）；否則 {status:'accepted'|'failed'|'skipped', jobId, error}。永遠不丟例外。
 * opt = {captions:'這一段的字幕文字', language:'zh-TW…'}
 */
function meetingMacForwardSegment_(meetingId, segment, opt) {
  var cfg = meetingMacConfig_();
  if (!cfg) return null;
  opt = opt || {};
  try {
    var claimId = Utilities.getUuid().replace(/-/g, '').slice(0, 12);
    var nowMs = meetingNowMs_();
    var claimed;
    try {
      claimed = meetingWithLock_(function () {
        var cur = meetingFind_(meetingId);
        var x = cur && meetingSegmentFind_(cur, segment);
        if (!x) return { skip: { status: 'skipped', error: 'NO_SEGMENT' } };
        if (x.macStatus) return { skip: { status: 'skipped', jobId: x.macJobId || '', error: 'ALREADY_' + String(x.macStatus).toUpperCase() } };   // 送過／送出中／失敗過 → 不再送第二次
        meetingMacSetSeg_(cur, segment, function (h) { h.macStatus = 'sending'; h.macClaim = claimId; h.macClaimAt = nowMs; });
        meetingWrite_(cur);
        return { rec: cur, g: meetingSegmentFind_(cur, segment) };
      }, MEETING_LOCK_RESULT_WAIT_MS);
    } catch (eLock) {
      Logger.log('mac segment claim not recorded (%s)', meetingIsBusy_(eLock) ? 'lock busy' : meetingMacRedact_(errMsg_(eLock)));
      return { status: 'skipped', jobId: '', error: meetingIsBusy_(eLock) ? 'BUSY' : 'CLAIM_ERROR' };
    }
    if (claimed.skip) return claimed.skip;
    var rec = claimed.rec, g = claimed.g;
    var out = { status: 'failed', jobId: '', pollUrl: '', error: '' };
    if (!cfg.valid) {
      out.error = 'URL_NOT_HTTPS';
    } else {
      try {
        var meta = meetingJson_(rec.caption_meta, {}) || {};
        var f = {
          meeting_id: String(rec.meeting_id),
          segment_index: String(g.segment),
          timestamp: new Date(nowMs).toISOString(),
          drive_folder_path: meetingFinalFolderPath_(rec),
          captions: String(opt.captions || ''),
          meeting_date: String(rec.date || ''),
          meeting_name: String(rec.name || ''),
          start_ms: String(parseInt(g.startMs, 10) || 0),
          duration_ms: String(parseInt(g.durationMs, 10) || 0),
          is_final: g.isFinal ? 'true' : 'false',
          test: meetingRecIsTest_(rec) ? 'true' : 'false',
          store: String(rec.store || ''),             // v77：店別（例 Plano 1505）
          store_id: String(rec.store_id || ''),       // v77：店別代號（例 plano；全部店＝all）
          start_hhmm: meetingStartHhmm_(rec)          // v77：開始時間 HH:MM（美國中部時間；沒有＝空白）
        };
        var lang = String(opt.language || meta.language || '');
        if (lang) f.language_hint = lang;
        f.audio = DriveApp.getFileById(g.fileId).getBlob();   // Drive 上存好的那個整段檔（可單獨播放），不是 30 秒小檔
        var headers = {};
        if (cfg.token) headers['X-Receiver-Token'] = cfg.token;
        var resp = UrlFetchApp.fetch(cfg.base + '/audio', { method: 'post', payload: f, headers: headers, muteHttpExceptions: true, followRedirects: true });
        var code = resp.getResponseCode(), body = meetingMacJson_(resp);
        if (code === 202) {
          out.status = 'accepted';
          out.jobId = String((body && (body.job_id || body.jobId)) || '');
          out.pollUrl = String((body && (body.poll_url || body.pollUrl)) || '').slice(0, 300);
          if (!out.jobId) out.error = 'NO_JOB_ID';
        } else {
          out.error = meetingMacErrFrom_(code, body);
        }
      } catch (ePost) {
        out.status = 'failed';
        out.error = meetingMacRedact_('EXCEPTION:' + errMsg_(ePost)).slice(0, 160);
      }
    }
    var commit = function () {
      var cur = meetingFind_(meetingId);
      var x = cur && meetingSegmentFind_(cur, segment);
      if (!x || x.macStatus !== 'sending' || x.macClaim !== claimId) return;
      meetingMacSetSeg_(cur, segment, function (h) {
        h.macStatus = out.status; h.macJobId = out.jobId || ''; h.macPollUrl = out.pollUrl || ''; h.macError = out.error || ''; h.macAt = chicagoNowParts_().datetime;
        delete h.macClaim; delete h.macClaimAt;
      });
      meetingWrite_(cur);
    };
    try { meetingWithLock_(commit, MEETING_LOCK_RESULT_WAIT_MS); }
    catch (eC) {
      if (!meetingIsBusy_(eC)) Logger.log('mac segment result not recorded: %s', meetingMacRedact_(errMsg_(eC)));
      else { try { meetingWithLock_(commit, MEETING_LOCK_RESULT_WAIT_MS); } catch (eC2) { Logger.log('mac segment result not recorded (lock busy); stays sending'); } }
    }
    return out;
  } catch (eAll) {
    try { Logger.log('mac segment forward error: %s', meetingMacRedact_(errMsg_(eAll))); } catch (e0) {}
    return { status: 'failed', jobId: '', error: 'EXCEPTION' };
  }
}

/**
 * 整場結束 → POST <Mac>/audio/complete（JSON）。只在「這場至少有一段已經嘗試送過 Mac」時才送（開關是會議中途才打開、一段都沒送過 → 不送）。
 * 認領記在最後一段的 macComplete（{status, jobId, error, at}）；已有狀態就不再送。回傳 null＝沒有呼叫；永遠不丟例外。
 */
function meetingMacComplete_(meetingId) {
  var cfg = meetingMacConfig_();
  if (!cfg) return null;
  try {
    var claimId = Utilities.getUuid().replace(/-/g, '').slice(0, 12);
    var nowMs = meetingNowMs_();
    var claimed;
    try {
      claimed = meetingWithLock_(function () {
        var cur = meetingFind_(meetingId);
        if (!cur) return { skip: true };
        var segs = meetingSegmentsOf_(cur);
        if (!segs.length) return { skip: true };
        if (!segs.some(function (x) { return !!x.macStatus; })) return { skip: true };   // 這場一段都沒送過 Mac
        var last = segs[segs.length - 1];
        if (last.macComplete && last.macComplete.status) return { skip: true };         // 已送過／送出中
        last.macComplete = { status: 'sending', claim: claimId, claimAt: nowMs };
        cur.segments_json = JSON.stringify(segs);
        meetingWrite_(cur);
        return { rec: cur, segs: segs };
      }, MEETING_LOCK_RESULT_WAIT_MS);
    } catch (eLock) {
      Logger.log('mac complete claim not recorded (%s)', meetingIsBusy_(eLock) ? 'lock busy' : meetingMacRedact_(errMsg_(eLock)));
      return { status: 'skipped' };
    }
    if (claimed.skip) return null;
    var rec = claimed.rec, segs0 = claimed.segs;
    var out = { status: 'failed', jobId: '', error: '' };
    if (!cfg.valid) {
      out.error = 'URL_NOT_HTTPS';
    } else {
      try {
        var body0 = {
          meeting_id: String(rec.meeting_id),
          meeting_date: String(rec.date || ''),
          meeting_name: String(rec.name || ''),
          drive_folder_path: meetingFinalFolderPath_(rec),
          segment_count: segs0.length,
          segments_accepted: segs0.filter(function (x) { return x.macStatus === 'accepted'; }).length,
          duration_ms: parseInt(rec.audio_ms, 10) || 0,
          test: meetingRecIsTest_(rec),
          store: String(rec.store || ''), store_id: String(rec.store_id || ''), start_hhmm: meetingStartHhmm_(rec),   // v77
          timestamp: new Date(nowMs).toISOString()
        };
        var headers = {};
        if (cfg.token) headers['X-Receiver-Token'] = cfg.token;
        var resp = UrlFetchApp.fetch(cfg.base + '/audio/complete', { method: 'post', contentType: 'application/json', headers: headers, payload: JSON.stringify(body0), muteHttpExceptions: true, followRedirects: true });
        var code = resp.getResponseCode(), body = meetingMacJson_(resp);
        if (code >= 200 && code < 300) { out.status = 'accepted'; out.jobId = String((body && (body.job_id || body.jobId)) || ''); }
        else out.error = meetingMacErrFrom_(code, body);
      } catch (ePost) {
        out.error = meetingMacRedact_('EXCEPTION:' + errMsg_(ePost)).slice(0, 160);
      }
    }
    var commit = function () {
      var cur = meetingFind_(meetingId);
      if (!cur) return;
      var segs = meetingSegmentsOf_(cur);
      if (!segs.length) return;
      var last = segs[segs.length - 1];
      if (!last.macComplete || last.macComplete.status !== 'sending' || last.macComplete.claim !== claimId) return;
      last.macComplete = { status: out.status, jobId: out.jobId || '', error: out.error || '', at: chicagoNowParts_().datetime };
      cur.segments_json = JSON.stringify(segs);
      meetingWrite_(cur);
    };
    try { meetingWithLock_(commit, MEETING_LOCK_RESULT_WAIT_MS); }
    catch (eC) {
      if (!meetingIsBusy_(eC)) Logger.log('mac complete result not recorded: %s', meetingMacRedact_(errMsg_(eC)));
      else { try { meetingWithLock_(commit, MEETING_LOCK_RESULT_WAIT_MS); } catch (eC2) { Logger.log('mac complete result not recorded (lock busy)'); } }
    }
    return out;
  } catch (eAll) {
    try { Logger.log('mac complete error: %s', meetingMacRedact_(errMsg_(eAll))); } catch (e0) {}
    return { status: 'failed', jobId: '', error: 'EXCEPTION' };
  }
}

// =====================================================================================
// v39：即時字幕逐字稿 → Meeting Minutes webhook
// 前端（Web Speech API）把累積的字幕片段隨「結束錄音」(meeting.end) 的 captions 欄位一起送來；這裡
//   ① 存進索引列（transcript／transcript_source='live-captions'／caption_meta）——Gemini 沒設定時字幕就是逐字稿；
//   ② 用 UrlFetchApp POST JSON 到 Script Property MEETING_MINUTES_WEBHOOK_URL；驗證 header 名稱＝MEETING_MINUTES_WEBHOOK_HEADER（預設 Authorization），值＝MEETING_MINUTES_WEBHOOK_KEY。
//      Authorization 標頭的值若沒有 Bearer／Basic 前綴會自動補「Bearer 」。金鑰只在這裡讀、只放進 HTTP 標頭，絕不回傳給瀏覽器、不寫進 log／索引。
//   ③ 成功＝HTTP 2xx 且回應 JSON success:true → webhook_status='sent'，runUuid 存 webhook_run。屬性沒設定 → webhook_status='待補'（錄音與逐字稿照存）。送出失敗 → 'failed'（可用 meeting.webhook 重送）。
// =====================================================================================
var MEETING_WEBHOOK_URL_PROP = 'MEETING_MINUTES_WEBHOOK_URL';
var MEETING_WEBHOOK_HEADER_PROP = 'MEETING_MINUTES_WEBHOOK_HEADER';
var MEETING_WEBHOOK_KEY_PROP = 'MEETING_MINUTES_WEBHOOK_KEY';
var MEETING_CAPTION_MAX_SEGS = 3000;
var MEETING_CAPTION_SEG_MAX = 2000;
var MEETING_CAPTION_TEXT_MAX = 200000;
var MEETING_CAPTION_LANGS = ['zh-TW', 'zh-CN', 'zh-HK', 'en-US', 'es-US'];
var MEETING_WEBHOOK_PENDING = '待補';
/** v73（Todd 12/8 經 Mango：「同意把六項修改交給 Daily Check 開始改程式」）：會議結束後不再送 webhook 給 Meeting Minutes（整場 meeting_complete 與分段 segment 都停）。
 *  會議紀錄改由 app 自己用 Mac 完整逐字稿（v75：Meetings 該列 transcript_full）＋Gemini 產生（見 meetingSummaryTry_）。兩個送出函式在最前面就回傳，不呼叫 UrlFetchApp。 */
var MEETING_MM_WEBHOOK_ENABLED = false;
var MEETING_MM_WEBHOOK_OFF = 'MM_WEBHOOK_OFF';

function meetingMmss_(ms) {
  var s = Math.max(0, Math.floor((parseInt(ms, 10) || 0) / 1000));
  return meetingPad_(Math.floor(s / 60), 2) + ':' + meetingPad_(s % 60, 2);
}
function meetingValidMs_(v) {
  var n = Number(v);
  return isFinite(n) && n > 1500000000000 && n < 4102444800000 ? Math.floor(n) : 0;
}
/** captions.segments = [{ms, text}] → 逐字稿文字（每行「[mm:ss] 文字」）。 */
function meetingFormatCaptions_(caps) {
  var arr = (caps && caps.segments) || [];
  var segs = [], lines = [], total = 0;
  if (!Array.isArray(arr)) arr = [];
  for (var i = 0; i < arr.length && segs.length < MEETING_CAPTION_MAX_SEGS; i++) {
    var t = String((arr[i] && arr[i].text) || '').replace(/\s+/g, ' ').trim().slice(0, MEETING_CAPTION_SEG_MAX);
    if (!t) continue;
    var line = '[' + meetingMmss_(arr[i].ms) + '] ' + t;
    if (total + line.length + 1 > MEETING_CAPTION_TEXT_MAX) break;
    total += line.length + 1;
    segs.push({ ms: Math.max(0, parseInt(arr[i].ms, 10) || 0), text: t });
    lines.push(line);
  }
  return { segments: segs, count: segs.length, text: lines.join('\n') };
}
/** 在 meetingWithLock_ 裡呼叫：把字幕寫進 rec（尚未 meetingWrite_）。回傳是否有字幕文字。 */
function meetingApplyCaptions_(cur, req) {
  var caps = req && req.captions;
  if (!caps || typeof caps !== 'object' || Array.isArray(caps)) return false;
  var f = meetingFormatCaptions_(caps);
  var lang = MEETING_CAPTION_LANGS.indexOf(String(caps.lang || '')) >= 0 ? String(caps.lang) : 'zh-TW';
  cur.caption_meta = JSON.stringify({
    supported: caps.supported !== false, error: String(caps.error || '').replace(/[^\w\- ]/g, '').slice(0, 40), segments: f.count, language: lang,
    startedAtMs: meetingValidMs_(caps.startedAtMs), endedAtMs: meetingValidMs_(caps.endedAtMs), test: meetingRecIsTest_(cur)
  });
  if (!f.text) return false;
  if (!cur.transcript) { meetingStoreTranscriptText_(cur, f.text); cur.transcript_source = 'live-captions'; }
  return cur.transcript_source === 'live-captions';
}

/**
 * v64（Todd 12/6 18:40 CT：「請 app 停建 Transcript Doc」）：即時字幕只存在 Meetings 列的 transcript 欄，
 * 不再建成 Google 文件。試算表儲存格上限 50,000 字（程式用 MEETING_CELL_MAX=49000 預留標記）：
 * 超過就在該場會議的月份資料夾另存一份純文字檔（.txt，沿用既有 Drive 權限、不新增 oauthScopes），
 * 儲存格留下截斷文字＋標記；送 webhook 的 transcript 仍是完整原文（從 .txt 讀回）。
 * 不寫入 transcript_url／transcript_doc_id（留給既有的舊文件，或之後 Meeting Minutes 回寫的逐字稿／會議紀錄連結）。
 */
var MEETING_TRANSCRIPT_TRUNC_MARK = '\n…[已截斷：試算表儲存格上限 50,000 字；完整即時字幕已另存為純文字檔 Truncated: 50,000-character sheet limit; full captions saved as a .txt file]';
function meetingCaptionTxtName_(rec) {
  var nm = String(rec.name || 'meeting').replace(/[\\/*?:"<>|]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 80);
  return rec.date + ' ' + nm + ' ' + rec.meeting_id + ' captions.txt';
}
function meetingStoreTranscriptText_(cur, text) {
  text = String(text || '');
  if (text.length <= MEETING_CELL_MAX) { cur.transcript = text; return; }
  var meta = meetingJson_(cur.caption_meta, {}) || {};
  if (!meta.captionTxtId) {
    try {
      var folder = meetingFinalFolder_(cur);
      var file = folder.createFile(Utilities.newBlob(text, 'text/plain', meetingCaptionTxtName_(cur)));
      meta.captionTxtId = file.getId();
      meta.captionTxtUrl = file.getUrl ? file.getUrl() : ('https://drive.google.com/file/d/' + file.getId() + '/view');
      meta.captionChars = text.length;
      cur.caption_meta = JSON.stringify(meta);
    } catch (e) {
      Logger.log('meetingStoreTranscriptText_ error: %s', errMsg_(e));
    }
  }
  var mark = MEETING_TRANSCRIPT_TRUNC_MARK;
  cur.transcript = text.slice(0, Math.max(0, MEETING_CELL_MAX - mark.length)) + mark;
}
/** webhook／讀取用：有溢位 .txt 就讀完整原文，否則用列上的 transcript。既有 Transcript Doc 不在這裡讀（不改、不刪）。 */
function meetingTranscriptText_(rec) {
  var meta = meetingJson_(rec && rec.caption_meta, {}) || {};
  if (meta.captionTxtId) {
    try {
      var blob = DriveApp.getFileById(meta.captionTxtId).getBlob();
      if (blob.getDataAsString) return blob.getDataAsString();
      var bytes = blob.getBytes();
      return Utilities.newBlob(bytes, 'text/plain').getDataAsString();
    } catch (e) {
      Logger.log('meetingTranscriptText_ error: %s', errMsg_(e));
    }
  }
  return (rec && rec.transcript) || '';
}

function meetingWebhookConfig_() {
  var url = getProp_(MEETING_WEBHOOK_URL_PROP);
  var key = getProp_(MEETING_WEBHOOK_KEY_PROP);
  var header = getProp_(MEETING_WEBHOOK_HEADER_PROP) || 'Authorization';
  if (!url || !key || !/^https?:\/\//i.test(url) || !/^[A-Za-z0-9\-]+$/.test(header)) return null;
  var value = key;
  if (header.toLowerCase() === 'authorization' && !/^(Bearer|Basic)\s/i.test(value)) value = 'Bearer ' + value;
  return { url: url, header: header, value: value };
}
/** 錯誤文字裡不能出現金鑰。 */
function meetingRedact_(text) {
  var out = String(text == null ? '' : text);
  [getProp_(MEETING_WEBHOOK_KEY_PROP)].forEach(function (k) {
    if (!k) return;
    var bare = String(k).replace(/^(Bearer|Basic)\s+/i, '');
    [k, bare].forEach(function (x) { if (x && x.length >= 6) out = out.split(x).join('***'); });
  });
  return out;
}
function meetingWebhookAttendees_(csv) {
  return String(csv || '').split(/\s*[,，、;；]\s*/).map(function (x) { return x.trim(); }).filter(function (x) { return !!x; });
}
/** 送去 Meeting Minutes 的 payload（鍵名固定）。 */
function meetingBuildWebhookPayload_(rec) {
  var meta = meetingJson_(rec.caption_meta, {}) || {};
  var nowMs = meetingNowMs_();
  var durMs = parseInt(rec.audio_ms, 10) || 0;
  var endMs = meetingValidMs_(meta.endedAtMs) || nowMs;
  var startMs = meetingValidMs_(meta.startedAtMs);
  if (!startMs || startMs > endMs) startMs = endMs - durMs;
  if (!durMs) durMs = Math.max(0, endMs - startMs);
  var p = {
    meetingId: rec.meeting_id,
    store: rec.store || '',
    date: rec.date || '',
    startedAt: new Date(startMs).toISOString(),
    endedAt: new Date(endMs).toISOString(),
    durationSec: Math.round(durMs / 1000),
    attendees: meetingWebhookAttendees_(rec.attendees),
    recorder: rec.creator_name || rec.creator_account || '',
    language: String(meta.language || 'zh-TW'),
    transcript: meetingTranscriptText_(rec) || '',
    source: (rec.transcript || meetingTranscriptText_(rec)) ? 'live-captions' : 'audio',
    test: meetingRecIsTest_(rec)
  };
  var audio = String(rec.audio_url || '').split(' ')[0];
  if (audio) p.audioFileUrl = audio;
  // v64：整場完成（kind:'meeting_complete'）＋所有段的音檔清單（新增的鍵；舊鍵不變）
  var segs = meetingSegmentsOf_(rec);
  p.kind = 'meeting_complete';
  p.isFinal = true;
  p.segmentCount = segs.length;
  p.audioFiles = segs.map(function (g) { return { segment: g.segment, driveFileId: g.fileId, audioFileUrl: g.url, mimeType: g.mime || '', segmentStartSec: Math.round((g.startMs || 0) / 1000), durationSec: Math.round((g.durationMs || 0) / 1000) }; });
  return p;
}
function meetingPostWebhook_(cfg, payload) {
  try {
    var headers = {};
    headers[cfg.header] = cfg.value;
    var resp = UrlFetchApp.fetch(cfg.url, { method: 'post', contentType: 'application/json', headers: headers, payload: JSON.stringify(payload), muteHttpExceptions: true, followRedirects: true });
    var code = resp.getResponseCode();
    var body = null;
    try { body = JSON.parse(resp.getContentText()); } catch (e1) {}
    if (code >= 200 && code < 300 && body && body.success === true) return { status: 'sent', run: String(body.runUuid || body.runId || ''), error: '' };
    return { status: 'failed', run: '', error: 'HTTP_' + code + (body && body.error ? ':' + String(body.error).slice(0, 80) : (body && body.success === false ? ':success=false' : '')) };
  } catch (e) {
    return { status: 'failed', run: '', error: meetingRedact_('EXCEPTION:' + errMsg_(e)).slice(0, 160) };
  }
}
/** 讀列 → 組 payload → 送出 → 把結果寫回列。永遠不丟例外（沒設定＝待補）。 */
/**
 * 讀列 → 組 payload → 送出 → 把結果寫回列。永遠不丟例外以外的錯（沒設定＝待補）。
 * v65：送之前先在短鎖裡「認領」：列上 webhook_status 改成 sending，webhook_error 記 claim:<id>:<毫秒>。
 *   已經 sent（除非 force）或別人正在送（sending 且未逾時）→ 不送，直接回目前狀態 → 連按兩次結束／重試不會送兩次。
 *   送完在鎖裡寫回結果，只在認領還是自己的時候才寫。逾時的 sending（那次執行已死）可以重新認領。
 */
function meetingForwardWebhook_(meetingId, force) {
  if (!MEETING_MM_WEBHOOK_ENABLED) return { status: '', run: '', error: MEETING_MM_WEBHOOK_OFF };   // v73：停送 Meeting Minutes
  var rec = meetingFind_(meetingId);
  if (!rec || (!rec.transcript && !((meetingSegmentModeOn_() || meetingRecIsTest_(rec)) && meetingSegmentsOf_(rec).length))) return { status: '', run: '', error: 'NO_TRANSCRIPT' };
  var cfg = meetingWebhookConfig_();
  var nowMs = meetingNowMs_();
  var claimId = Utilities.getUuid().replace(/-/g, '').slice(0, 12);
  var claimed = meetingWithLock_(function () {
    var cur = meetingFind_(meetingId);
    if (!cur) return { skip: { status: '', run: '', error: 'NOT_FOUND' } };
    var c = meetingWebhookClaimOf_(cur.webhook_error);
    if (cur.webhook_status === 'sending' && c && nowMs - c.ms < MEETING_WEBHOOK_STALE_MS) return { skip: { status: 'sending', run: '', error: '', already: true } };
    if (cur.webhook_status === 'sent' && force !== true) return { skip: { status: 'sent', run: cur.webhook_run || '', error: '', already: true } };
    if (!cfg) {
      cur.webhook_status = MEETING_WEBHOOK_PENDING; cur.webhook_at = chicagoNowParts_().datetime; cur.webhook_error = 'WEBHOOK_NOT_CONFIGURED';
      meetingWrite_(cur);
      return { skip: { status: MEETING_WEBHOOK_PENDING, run: '', error: 'WEBHOOK_NOT_CONFIGURED' } };
    }
    cur.webhook_status = 'sending';
    cur.webhook_error = 'claim:' + claimId + ':' + nowMs;
    cur.webhook_at = chicagoNowParts_().datetime;
    meetingWrite_(cur);
    return { rec: cur };
  });
  if (claimed.skip) return claimed.skip;
  var out = meetingPostWebhook_(cfg, meetingBuildWebhookPayload_(claimed.rec));
  var commit = function () {
    var cur = meetingFind_(meetingId);
    if (!cur) return;
    var c = meetingWebhookClaimOf_(cur.webhook_error);
    if (cur.webhook_status !== 'sending' || !c || c.id !== claimId) return;   // 已被別人接手（逾時重送）→ 不蓋掉
    cur.webhook_status = out.status;
    if (out.run) cur.webhook_run = out.run;
    cur.webhook_at = chicagoNowParts_().datetime;
    cur.webhook_error = out.error || '';
    meetingWrite_(cur);
  };
  try { meetingWithLock_(commit, MEETING_LOCK_RESULT_WAIT_MS); }
  catch (e) {
    if (!meetingIsBusy_(e)) throw e;
    try { meetingWithLock_(commit, MEETING_LOCK_RESULT_WAIT_MS); } catch (e2) { Logger.log('meeting webhook result not recorded (lock busy); stays sending until stale'); }
  }
  return out;
}
/** claim:<id>:<毫秒> → {id, ms}；不是認領標記就回 null。 */
function meetingWebhookClaimOf_(s) {
  var m = /^claim:([A-Za-z0-9]+):(\d+)$/.exec(String(s || ''));
  return m ? { id: m[1], ms: parseInt(m[2], 10) } : null;
}
function meetingWebhookPublic_(r) {
  r = r || {};
  var err = r.error || '';
  if (meetingWebhookClaimOf_(err)) err = '';
  var out = { status: r.status || '', runUuid: r.run || '', error: err };
  if (r.already) out.already = true;
  return out;
}
/** 重送（result 畫面的按鈕）：已送出的不重複送，除非 force。 */
function meetingWebhookRetry_(session, req) {
  req = req || {};
  var got = meetingLoadFor_(session, req.meetingId, false);
  if (got.err) return got.err;
  var rec = got.rec;
  if (!meetingCanEditRow_(session, rec)) return meetingFail_('FORBIDDEN');
  if (!meetingSummaryEnded_(rec)) return meetingFail_('NOT_READY');
  // v73：不再送 Meeting Minutes（原 v72 第 15451、15453 行）。這個動作改成「再試一次產生會議紀錄」（Mac 逐字稿＋Gemini；強制＝不受自動重試次數／間隔限制，但正在做或已做好就不重做）。
  meetingSummaryMark_(rec.meeting_id);
  var r = meetingSummaryTry_(rec.meeting_id, { via: 'retry', force: true });
  return { ok: true, summary: meetingSummaryPublic_(r), webhook: { status: '', runUuid: '', error: MEETING_MM_WEBHOOK_OFF }, meeting: meetingPublic_(meetingFind_(rec.meeting_id), true) };
}

/** v65：檔名＝日期＋會議名稱＋會議編號＋段號（例如「2026-12-06 Weekly mtg-1a2b3c4d5e6f7a8b part 03.m4a」）。同名會議也不會撞名。 */
function meetingAudioFileName_(rec, part, ext) {
  var nm = String(rec.name || 'meeting').replace(/[\\\/:*?"<>|]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 80);
  return rec.date + ' ' + nm + ' ' + rec.meeting_id + (part ? ' part ' + meetingPad_(part, 2) : ' audio') + '.' + ext;
}

function meetingStatus_(session, req) {
  var got = meetingLoadFor_(session, req && req.meetingId, false);
  if (got.err) return got.err;
  var r = got.rec;
  var stRows = meetingReadSegmentRows_(r.meeting_id);
  if (meetingSummaryEnded_(r)) { meetingSummaryTry_(r.meeting_id, { via: 'status', auto: true, rows: stRows }); r = meetingFind_(r.meeting_id) || r; }   // v73
  var ep = meetingErrParts_(r.process_error);
  var out = { ok: true, state: r.process_state, summaryState: meetingSummaryMeta_(r).state || '', errorStage: ep.stage, errorCode: ep.code, status: r.status,
    hasTranscript: !!r.transcript, hasSummary: meetingHasSummary_(r), audioUrl: r.audio_url, summaryUrl: r.summary_url, transcriptUrl: r.transcript_url, statusText: r.status_text,
    transcribed: stRows };
  if (r.status === 'saved') out.meeting = meetingPublic_(r, true);
  return out;
}

function meetingGeminiKey_() { return getProp_(GEMINI_KEY_PROP); }
function meetingGeminiModel_() { return getProp_('GEMINI_MODEL') || GEMINI_MODEL; }

/** 該段音檔：已存到 Drive 就從 Drive 讀；沒存（saveAudio=false）就從暫存 chunk 接。 */
function meetingAudioParts_(rec) {
  var parts = [];
  if (rec.audio_file_id) {
    String(rec.audio_file_id).split(',').forEach(function (id) {
      var f = DriveApp.getFileById(id);
      var bytes = f.getBlob().getBytes();
      parts.push({ bytes: bytes, mime: meetingGeminiMime_(rec.audio_mime || (f.getMimeType && f.getMimeType())), size: bytes.length });
    });
    return parts;
  }
  var listed = meetingListChunks_(rec);
  Object.keys(listed.segments).sort(function (a, b) { return a - b; }).forEach(function (k) {
    parts.push(meetingCombineSegment_(listed.segments[k], rec.audio_mime));
  });
  return parts;
}

function meetingProcessFail_(rec, stage, code, detail) {
  meetingSetState_(rec.meeting_id, 'error', stage + ':' + code);
  return { ok: false, code: code, error: code, stage: stage, detail: detail || '', state: 'error' };
}

/** 合併主辦人勾選／輸入的與會者 + 摘要裡實際講到的名字（不分大小寫去重）。 */
function meetingMergeNames_(organizerCsv, spoken) {
  var seen = {}, out = [];
  String(organizerCsv || '').split(/[,，、;；\n]+/).concat(spoken || []).forEach(function (n) {
    n = String(n || '').trim();
    var k = n.toLowerCase();
    if (n && !seen[k]) { seen[k] = 1; out.push(n); }
  });
  return out;
}

/**
 * v64：Apps Script 不再處理會議音檔（不呼叫 Gemini、不建逐字稿／摘要文件）。meeting.process 只剩「交給 Meeting Minutes」：
 * 音檔已存 → 標成完成（status=saved），webhook 還沒送成功就送一次；回 {state:'done'}。舊版網頁（已開著的 v63 頁面）在 meeting.end 之後仍會呼叫這裡，所以保留。
 */
function meetingProcess_(session, req) {
  req = req || {};
  var got = meetingLoadFor_(session, req.meetingId, false);
  if (got.err) return got.err;
  var rec = got.rec;
  if (!meetingCanEditRow_(session, rec)) return meetingFail_('FORBIDDEN');
  if (rec.status === 'saved' || rec.process_state === 'done') return { ok: true, state: 'done', meeting: meetingPublic_(rec, true) };
  var hasAudio = !!rec.audio_file_id || meetingSegmentsOf_(rec).length > 0;
  if (!hasAudio) return meetingFail_('NOT_READY');
  meetingWithLock_(function () {
    var cur = meetingFind_(rec.meeting_id);
    cur.status = 'saved';
    cur.process_state = 'done';
    cur.process_error = '';
    cur.process_started = '';
    cur.confirmed_by = session.display_name || session.account_id || '';
    cur.confirmed_at = chicagoNowParts_().datetime;
    meetingWrite_(cur);
  });
  // v73：不再送 Meeting Minutes webhook（原 v72 第 15537 行）→ 記成等待會議紀錄並試一次
  meetingSummaryMark_(rec.meeting_id);
  meetingSummaryTry_(rec.meeting_id, { via: 'process' });
  return { ok: true, state: 'done', meeting: meetingPublic_(meetingFind_(rec.meeting_id), true) };
}

function meetingSetState_(meetingId, state, error, started) {
  return meetingWithLock_(function () {
    var cur = meetingFind_(meetingId);
    if (!cur) return;
    cur.process_state = state;
    cur.process_error = error || '';
    cur.process_started = started || '';
    meetingWrite_(cur);
  });
}

/** 同一段（同一個 MediaRecorder）的 chunk 依序號接起來就是完整檔。 */
function meetingCombineSegment_(chunks, mime) {
  var all = [];
  for (var i = 0; i < chunks.length; i++) {
    var b = chunks[i].file.getBlob().getBytes();
    for (var j = 0; j < b.length; j++) all.push(b[j]);
  }
  var ctype = (chunks.length && chunks[0].file.getMimeType && chunks[0].file.getMimeType()) || String(mime || '').split(';')[0] || 'audio/webm';
  return { bytes: all, mime: meetingGeminiMime_(mime || ctype), size: all.length };
}

var MEETING_PROMPT_SCHEMA =
  '{"language": "zh" | "en" | "mixed" (main language spoken),' +
  ' "attendees": [string] (only names actually spoken; otherwise []),' +
  ' "key_points": [{"zh": string, "en": string}],' +
  ' "decisions": [{"zh": string, "en": string}],' +
  ' "action_items": [{"who": string, "what_zh": string, "what_en": string, "due": string (YYYY-MM-DD or ' + JSON.stringify(PENDING) + ')}],' +
  ' "store_issues": [{"store": string (Plano 1505 | Lewisville 2505 | Fort Worth 3840 NE Loop 820 | All), "zh": string, "en": string}],' +
  ' "open_questions": [{"zh": string, "en": string}] (v73: questions raised in the meeting that were NOT answered or decided; never copy store_issues, decisions or action items here)}';

function meetingPromptHeader_(rec) {
  return 'Meeting: "' + rec.name + '", date ' + rec.date + (rec.store ? ', store ' + rec.store : '') + (rec.attendees ? ', attendees listed by the organizer: ' + rec.attendees : '') + '. ' +
    'The restaurants are Wu Wei Din Chinese restaurants (stores: Plano 1505, Lewisville 2505, Fort Worth 3840 NE Loop 820). ';
}

/** ① 逐字稿 prompt：原語言逐字，不翻譯、不摘要。 */
function meetingTranscribePrompt_(rec, idx, total) {
  return meetingPromptHeader_(rec) + 'Transcribe this meeting recording verbatim. Speech may be English, Mandarin Chinese, or a mix within the same sentence: keep every word in the language it was spoken ' +
    '(Traditional Chinese characters for Mandarin; keep English words, dish names and store names as spoken in English; do NOT translate or normalize). Do not summarize or add commentary. Start a new paragraph when the speaker or topic changes. ' +
    (total > 1 ? 'This is part ' + (idx + 1) + ' of ' + total + ' consecutive parts of the same meeting. ' : '') +
    'If there is no intelligible speech, output exactly: [no speech]';
}

function meetingGeminiTranscribe_(key, rec, part, idx, total) {
  var reqParts = [{ text: meetingTranscribePrompt_(rec, idx, total) }];
  if (part.size > GEMINI_INLINE_MAX_BYTES) {
    var up = meetingGeminiUpload_(key, part, rec.meeting_id + '-' + (idx + 1));
    if (!up.ok) return up;
    reqParts.push({ file_data: { mime_type: part.mime, file_uri: up.uri } });
  } else {
    reqParts.push({ inline_data: { mime_type: part.mime, data: Utilities.base64Encode(part.bytes) } });
  }
  var r = meetingGeminiCall_(key, reqParts, false);
  if (!r.ok) return r;
  return { ok: true, text: String(r.text || '').trim() };
}

/** ② 摘要 prompt：依逐字稿，輸出固定 JSON（中文為主；英文會議照樣有 en）。 */
function meetingGeminiSummarize_(key, rec, transcript) {
  var text = meetingPromptHeader_(rec) +
    'Below is the transcript of the meeting. Write the minutes. Return ONLY one JSON object, no markdown, with exactly this shape: ' + MEETING_PROMPT_SCHEMA + '. ' +
    'Every summary item must have BOTH Traditional Chinese (Taiwan usage) in "zh" and English in "en" with the same meaning (if the meeting was held in English, the English is the original and the Chinese is the translation). ' +
    '"open_questions" lists only questions or issues that were raised but left unresolved (no answer or decision in the meeting), each with "zh" and "en"; store problems belong in "store_issues", not in "open_questions". ' +
    'Do not invent facts. If something (owner of a task, due date, store) is not stated, write ' + JSON.stringify(PENDING) + '. Empty arrays are fine when nothing was said for a section.\n\nTRANSCRIPT:\n' + String(transcript || '');
  var r = meetingGeminiCall_(key, [{ text: text }], true);
  if (!r.ok) return r;
  var obj = meetingParseModelJson_(r.text);
  if (!obj) return { ok: false, code: 'GEMINI_BAD_JSON', detail: String(r.text || '').slice(0, 200) };
  var summary = meetingNormalizeSummary_(obj);
  summary.language = /^(zh|en|mixed)$/.test(String(obj.language || '')) ? obj.language : '';
  if (!summary.key_points.length && !summary.decisions.length && !summary.action_items.length && !summary.store_issues.length && !summary.open_questions.length) summary.empty = true;
  return { ok: true, summary: summary };
}

/** 呼叫 Gemini generateContent（金鑰放在 x-goog-api-key 標頭，不放網址）。429／5xx 重試一次。 */
function meetingGeminiCall_(key, parts, asJson) {
  var url = GEMINI_API_BASE + '/v1beta/models/' + encodeURIComponent(meetingGeminiModel_()) + ':generateContent';
  var gen = { temperature: 0.2 };
  if (asJson) gen.responseMimeType = 'application/json';
  var opts = {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { 'x-goog-api-key': key },
    payload: JSON.stringify({ contents: [{ role: 'user', parts: parts }], generationConfig: gen })
  };
  var res, code, body;
  for (var attempt = 0; attempt < 2; attempt++) {
    res = UrlFetchApp.fetch(url, opts);
    code = res.getResponseCode();
    body = res.getContentText();
    if (code === 429 || code >= 500) { if (attempt === 0) { Utilities.sleep(2000); continue; } }
    break;
  }
  if (code < 200 || code >= 300) return { ok: false, code: 'GEMINI_HTTP_' + code, detail: String(body || '').slice(0, 300) };
  var data = meetingJson_(body, null);
  var text = '';
  try {
    var cand = data.candidates[0].content.parts;
    for (var i = 0; i < cand.length; i++) if (cand[i].text) text += cand[i].text;
  } catch (e) { return { ok: false, code: 'GEMINI_BAD_RESPONSE' }; }
  return { ok: true, text: text };
}

function meetingParseModelJson_(text) {
  var t = String(text || '').trim().replace(/^```(?:json)?\s*/i, '').replace(/\s*```$/, '');
  var o = meetingJson_(t, null);
  if (!o) {
    var a = t.indexOf('{'), b = t.lastIndexOf('}');
    if (a >= 0 && b > a) o = meetingJson_(t.slice(a, b + 1), null);
  }
  return o && typeof o === 'object' && !Array.isArray(o) ? o : null;
}

function meetingPair_(x) {
  if (x == null) return null;
  if (typeof x === 'string') { var s = x.trim(); return s ? (CJK_RE_.test(s) ? { zh: s, en: PENDING } : { zh: PENDING, en: s }) : null; }
  var zh = String(x.zh || x.zh_tw || x.chinese || '').trim(), en = String(x.en || x.english || '').trim();
  if (!zh && !en) return null;
  return { zh: zh || PENDING, en: en || PENDING };
}
var CJK_RE_ = /[\u3400-\u9fff]/;

/** 把模型（或手動編輯）回來的內容整理成固定格式；缺的寫「待補」。 */
function meetingNormalizeSummary_(o) {
  o = o || {};
  function pairs(v) { return (Array.isArray(v) ? v : []).map(meetingPair_).filter(function (x) { return !!x; }).slice(0, 60); }
  var actions = (Array.isArray(o.action_items) ? o.action_items : []).map(function (a) {
    if (!a) return null;
    if (typeof a === 'string') a = { what_zh: CJK_RE_.test(a) ? a : '', what_en: CJK_RE_.test(a) ? '' : a };
    var wz = String(a.what_zh || (a.what && a.what.zh) || '').trim(), we = String(a.what_en || (a.what && a.what.en) || '').trim();
    if (!wz && !we && typeof a.what === 'string') { if (CJK_RE_.test(a.what)) wz = a.what; else we = a.what; }
    if (!wz && !we) return null;
    var due = String(a.due || '').trim();
    return { who: String(a.who || '').trim() || PENDING, what_zh: wz || PENDING, what_en: we || PENDING, due: parseYmd_(due) || PENDING };
  }).filter(function (x) { return !!x; }).slice(0, 60);
  var issues = (Array.isArray(o.store_issues) ? o.store_issues : []).map(function (x) {
    var p = meetingPair_(x);
    if (!p) return null;
    p.store = String((x && x.store) || '').trim() || PENDING;
    return p;
  }).filter(function (x) { return !!x; }).slice(0, 60);
  var att = (Array.isArray(o.attendees) ? o.attendees : []).map(function (x) { return String(x || '').trim(); }).filter(function (x) { return !!x; }).slice(0, 40);
  // v73：未決問題（中英對照），獨立欄位，不用 store_issues 代替
  return { key_points: pairs(o.key_points), decisions: pairs(o.decisions), action_items: actions, store_issues: issues, open_questions: pairs(o.open_questions), attendees: att };
}

/** File API 斷點續傳：start → upload, finalize → 等 ACTIVE。 */
function meetingGeminiUpload_(key, part, displayName) {
  var start = UrlFetchApp.fetch(GEMINI_API_BASE + '/upload/v1beta/files', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { 'x-goog-api-key': key, 'X-Goog-Upload-Protocol': 'resumable', 'X-Goog-Upload-Command': 'start',
      'X-Goog-Upload-Header-Content-Length': String(part.size), 'X-Goog-Upload-Header-Content-Type': part.mime },
    payload: JSON.stringify({ file: { display_name: displayName } })
  });
  var sc = start.getResponseCode();
  if (sc < 200 || sc >= 300) return { ok: false, code: 'GEMINI_HTTP_' + sc, detail: String(start.getContentText() || '').slice(0, 300) };
  var h = start.getHeaders() || {};
  var upUrl = h['x-goog-upload-url'] || h['X-Goog-Upload-URL'] || h['X-Goog-Upload-Url'];
  if (!upUrl) return { ok: false, code: 'GEMINI_UPLOAD_NO_URL' };
  var fin = UrlFetchApp.fetch(upUrl, {
    method: 'post', muteHttpExceptions: true, contentType: part.mime,
    headers: { 'X-Goog-Upload-Offset': '0', 'X-Goog-Upload-Command': 'upload, finalize' },
    payload: Utilities.newBlob(part.bytes, part.mime).getBytes()
  });
  var fc = fin.getResponseCode();
  if (fc < 200 || fc >= 300) return { ok: false, code: 'GEMINI_HTTP_' + fc, detail: String(fin.getContentText() || '').slice(0, 300) };
  var info = meetingJson_(fin.getContentText(), {}) || {};
  var file = info.file || {};
  for (var i = 0; i < 20 && file.state === 'PROCESSING'; i++) {
    Utilities.sleep(3000);
    var g = UrlFetchApp.fetch(GEMINI_API_BASE + '/v1beta/' + file.name, { method: 'get', muteHttpExceptions: true, headers: { 'x-goog-api-key': key } });
    file = meetingJson_(g.getContentText(), {}) || {};
  }
  if (!file.uri || (file.state && file.state !== 'ACTIVE')) return { ok: false, code: 'GEMINI_FILE_NOT_ACTIVE' };
  return { ok: true, uri: file.uri, name: file.name };
}

/** v73：標題「日期 店別 會議紀錄 開始時間」，例「2026-12-08 Plano 1505 會議紀錄 14:30」。
 *  日期＝該列 date（yyyy-MM-dd，美國中部時間）；店別＝該列 store（店的短名；全部店＝「全部店」）；開始時間＝該列 start_time 的 24 小時制 HH:mm（中部時間）。缺的寫「待補」。 */
function meetingMinutesDate_(rec) { var m = /(\d{4}-\d{2}-\d{2})/.exec(String((rec && rec.date) || '')); return m ? m[1] : PENDING; }
function meetingMinutesTime_(rec) {
  var s = String((rec && rec.start_time) || '').trim();
  var m = /(\d{1,2}):(\d{2})(?::\d{2})?\s*$/.exec(s) || /(\d{1,2}):(\d{2})/.exec(s);   // 「14:30」，或試算表把時間轉成日期後讀回的「1899-12-30 14:30:00」
  return m && parseInt(m[1], 10) < 24 ? meetingPad_(parseInt(m[1], 10), 2) + ':' + m[2] : PENDING;
}
/** v77：開始時間 HH:MM（沒有或格式不對 → 空字串，不送「待補」）。 */
function meetingStartHhmm_(rec) { var t = meetingMinutesTime_(rec); return t === PENDING ? '' : t; }
function meetingMinutesStore_(rec) { return rec && rec.store_id === MEETING_STORE_ALL ? '全部店' : (String((rec && rec.store) || '').trim() || PENDING); }
function meetingDocTitle_(rec) {
  return meetingMinutesDate_(rec) + ' ' + meetingMinutesStore_(rec) + ' 會議紀錄 ' + meetingMinutesTime_(rec);
}



/**
 * v73：會議紀錄 Google 文件，四段繁體中文：重點摘要、決議事項、待辦事項、未決問題（標題見 meetingDocTitle_）。放在該場會議的 meeting minutes/YYYY-MM 資料夾。
 * 每一項寫中文（zh）；模型只給英文時（zh＝待補）寫英文原文並標「（英文原文）」。英文對照仍完整存在該列 summary_json，app 裡看得到。
 * 段落沒有內容＝「（無）」；負責人／期限沒講＝「待補」。各店問題（store_issues）不另成一段（仍存在 summary_json）。
 */
var MEETING_MINUTES_SECTIONS = { keyPoints: '重點摘要', decisions: '決議事項', actions: '待辦事項', openQuestions: '未決問題' };
function meetingMinutesZh_(zh, en) {
  zh = String(zh || '').trim(); en = String(en || '').trim();
  if (zh && zh !== PENDING) return zh;
  if (en && en !== PENDING) return en + '（英文原文）';
  return PENDING;
}
function meetingWriteSummaryBody_(body, rec, summary, confirmedBy, info, firstPara) {
  summary = summary || {}; info = info || {};
  var S = MEETING_MINUTES_SECTIONS;
  var title = meetingDocTitle_(rec);
  if (firstPara) firstPara.setText(title).setHeading(DocumentApp.ParagraphHeading.TITLE);
  else body.appendParagraph(title).setHeading(DocumentApp.ParagraphHeading.TITLE);
  body.appendParagraph('日期：' + meetingMinutesDate_(rec) + '　店別：' + meetingMinutesStore_(rec) + '　開始時間：' + meetingMinutesTime_(rec) + '（美國中部時間）　會議名稱：' + (String(rec.name || '').trim() || PENDING));
  body.appendParagraph('與會者：' + (String(rec.attendees || '').trim() || (summary.attendees || []).join('、') || PENDING));
  body.appendParagraph('逐字稿來源：Mac 完整逐字稿（資料庫 cohere_transcript_full，' + (info.chars ? info.chars + ' 字' : PENDING) + '）；摘要：Gemini；產生：' + (confirmedBy || 'Daily Check') + ' ' + chicagoNowParts_().datetime + '（美國中部時間）');
  function bullets(heading, list) {
    body.appendParagraph(heading).setHeading(DocumentApp.ParagraphHeading.HEADING1);
    var n = 0;
    (list || []).forEach(function (p) { if (!p) return; body.appendParagraph('• ' + meetingMinutesZh_(p.zh, p.en)); n++; });
    if (!n) body.appendParagraph('（無）');
  }
  bullets(S.keyPoints, summary.key_points);
  bullets(S.decisions, summary.decisions);
  body.appendParagraph(S.actions).setHeading(DocumentApp.ParagraphHeading.HEADING1);
  var acts = (summary.action_items || []).filter(function (a) { return !!a; });
  if (acts.length) {
    var at = [['負責人', '事項', '期限']];
    acts.forEach(function (a) { at.push([String(a.who || '').trim() || PENDING, meetingMinutesZh_(a.what_zh, a.what_en), String(a.due || '').trim() || PENDING]); });
    body.appendTable(at);
  } else body.appendParagraph('（無）');
  bullets(S.openQuestions, summary.open_questions);
}
/** v73／v75 起的會議紀錄文件：檔名＝meetingDocTitle_（「2026-12-09 Plano 1505 會議紀錄 00:14」），放 meeting minutes/YYYY-MM。v77：Daily Check 是唯一建會議紀錄文件的一方。 */
function meetingBuildSummaryDoc_(rec, summary, folder, confirmedBy, info) {
  var title = meetingDocTitle_(rec);
  var doc = DocumentApp.create(title);
  meetingWriteSummaryBody_(doc.getBody(), rec, summary, confirmedBy, info, null);
  doc.saveAndClose();
  var file = DriveApp.getFileById(doc.getId());
  file.moveTo(folder);
  return { id: doc.getId(), url: doc.getUrl ? doc.getUrl() : meetingDocEditUrl_(doc.getId()) };
}
/** v77：把同一份（app 自己先前建的）文件內容換成新的四段會議紀錄。不改檔名、不移動、不刪除。 */
function meetingFillSummaryDoc_(docId, rec, summary, confirmedBy, info) {
  var doc = DocumentApp.openById(docId);
  var body = doc.getBody();
  body.clear();
  var ps = body.getParagraphs ? body.getParagraphs() : [];
  meetingWriteSummaryBody_(body, rec, summary, confirmedBy, info, ps && ps.length ? ps[0] : null);
  doc.saveAndClose();
}
function meetingDocEditUrl_(id) { return 'https://docs.google.com/document/d/' + id + '/edit'; }
/** v77：檢查一個文件 id：存在、沒丟垃圾桶、是 Google 文件 → {id, url, name}；否則 null。只讀。 */
function meetingDocProbe_(id) {
  id = String(id || '').trim();
  if (!/^[A-Za-z0-9_-]{10,}$/.test(id)) return null;
  try {
    var f = DriveApp.getFileById(id);
    if (f.isTrashed && f.isTrashed()) return null;
    if (String(f.getMimeType() || '') !== 'application/vnd.google-apps.document') return null;
    return { id: id, url: meetingDocEditUrl_(id), name: String(f.getName() || '') };
  } catch (e) { return null; }
}
/**
 * v77：這場會議已經有會議紀錄文件了嗎？（防重複；Daily Check 是唯一建會議紀錄文件的一方）
 *   1) Postgres meetings.doc_id（rec.doc_id，v77 起 rec 就是從 Postgres 讀的）
 *   2) summary_meta.docId（app 上次建的、但連結還沒寫成功）
 *   3) summary_url 裡的文件 id
 * 有 → 回 {id, url, name, own:(是 app 自己記下的)}；Mac 建的空白「會議紀錄」稿不在這裡找（不碰、不改名、不刪，只在 backfill 報告裡列出）。
 */
function meetingFindMinutesDoc_(rec, meta) {
  meta = meta || {};
  var c = [[rec && rec.doc_id, 'db_doc_id'], [meta.docId, 'meta_doc_id'], [meetingDocIdFromUrl_(rec && rec.summary_url), 'summary_url']];
  for (var i = 0; i < c.length; i++) {
    var p = meetingDocProbe_(c[i][0]);
    if (p) { p.source = c[i][1]; p.own = !!meta.docId && p.id === String(meta.docId); return p; }
  }
  return null;
}
/** v77：建立或沿用會議紀錄文件。已有且是 app 自己記下的 → 更新內容；已有但不是 app 記下的 → 只連結、不改內容；沒有 → 新建。 */
function meetingMinutesDocFor_(rec, summary, info, meta) {
  var hit = meetingFindMinutesDoc_(rec, meta);
  if (hit) {
    if (hit.own) meetingFillSummaryDoc_(hit.id, rec, summary, 'Daily Check', info);
    return { id: hit.id, url: hit.url, source: hit.source, reused: true, filled: !!hit.own };
  }
  var nd = meetingBuildSummaryDoc_(rec, summary, meetingFinalFolder_(rec), 'Daily Check', info);
  return { id: nd.id, url: nd.url, source: 'created', reused: false, filled: true };
}
/** v77：/minutes/write 的內容：會議紀錄欄位＋店別、開始時間（Mac 修改後空白欄才補）。doc 有 → 一併寫 summary_url、doc_id。 */
function meetingMinutesWriteBody_(rec, extra, doc) {
  var hhmm = meetingStartHhmm_(rec);
  var b = {
    meeting_id: String(rec.meeting_id || '').trim(), updated_at: new Date().toISOString(),
    meeting_date: String(rec.date || ''), store: String(rec.store || ''), store_id: String(rec.store_id || ''), name: String(rec.name || ''),
    attendees: String(rec.attendees || ''), is_test: meetingRecIsTest_(rec), start_time: hhmm, start_hhmm: hhmm
  };
  if (doc && doc.id) { b.summary_url = String(doc.url || meetingDocEditUrl_(doc.id)); b.doc_id = String(doc.id); }
  Object.keys(extra || {}).forEach(function (k) { b[k] = extra[k]; });
  return b;
}

/**
 * v64（Todd 12/6 18:40 CT：「請 app 停建 Transcript Doc」）：不再建立逐字稿 Google 文件。
 * 舊列已有的 transcript_doc_id／transcript_url 原樣回傳（不刪、不改、不移動既有文件）。
 * 若被舊路徑呼叫，只回傳既有連結或 null，絕不呼叫 DocumentApp.create。
 */
function meetingBuildTranscriptDoc_(rec, transcript, folder) {
  rec = rec || {};
  if (rec.transcript_doc_id || rec.transcript_url) {
    return {
      id: rec.transcript_doc_id || '',
      url: rec.transcript_url || (rec.transcript_doc_id ? ('https://docs.google.com/document/d/' + rec.transcript_doc_id + '/edit') : '')
    };
  }
  return null;
}

/** 捨棄草稿：只把這筆的 _tmp/<meetingId> 丟垃圾桶；列標記 discarded（不刪列）。 */
/**
 * 與會者選項：登入帳號（和 v37 新增員工下拉同一個來源：資料庫試算表 opening_checks 分頁 + DASHBOARD_STORE_MAP）＋打卡「員工」分頁（有的話）。
 * 非 owner（MEETING_OWN_STORE_ONLY）只看到自己店的人。只讀，不寫入任何東西。
 */
function meetingPeople_(session, req) {
  var ss = null;   // v90：帳號清單只讀 Mac（不開試算表）
  var ownOnly = meetingOwnStoreOnly_(session) && !meetingReqIsTest_(req);   // v70：有效 testToken → 三間店的人都列出（畫面依所選店篩）
  var home = meetingHomeStore_(session);
  var homeId = home ? home.id : '';
  var byKey = {};
  function add(name, storeId, source, role) {
    name = String(name || '').replace(/\s+/g, ' ').trim();
    if (!name) return;
    storeId = String(storeId || '');
    if (ownOnly && storeId !== homeId) return;
    var k = name.toLowerCase() + '|' + storeId;
    var p = byKey[k];
    if (!p) {
      var st = storeId ? findStore_(storeId) : null;
      p = byKey[k] = { name: name, storeId: storeId, store: st ? (st.shortName || st.name) : '', sources: [], role: '' };
    }
    if (p.sources.indexOf(source) < 0) p.sources.push(source);
    if (role && !p.role) p.role = String(role);
  }
  var accountsOk = true, rosterOk = true;
  try {
    var storeMap = {};
    try { var raw = getProp_(DASHBOARD_STORE_MAP_PROP); if (raw) storeMap = JSON.parse(raw) || {}; } catch (e0) { storeMap = {}; }
    loginAccountsFromRows_(loginAccountRowsFromSheet_(ss), storeMap).forEach(function (a) {
      add(a.display_name || a.account_id, a.storeId, 'account', a.role);
    });
  } catch (e) { accountsOk = false; Logger.log('meetingPeople_ accounts: %s', errMsg_(e)); }
  try {
    attendanceRoster_(attendanceEmployeesFromMaster_(), []).forEach(function (r) { if (r.name) add(r.name, r.store, 'employee', ''); });
  } catch (e2) { rosterOk = false; Logger.log('meetingPeople_ roster: %s', errMsg_(e2)); }
  var people = Object.keys(byKey).map(function (k) { return byKey[k]; });
  people.sort(function (a, b) { return a.name.toLowerCase() < b.name.toLowerCase() ? -1 : (a.name.toLowerCase() > b.name.toLowerCase() ? 1 : 0); });
  return { ok: true, people: people, partial: !accountsOk || !rosterOk, perms: meetingPermsForSession_(session, req) };
}


// =====================================================================================
// v75（Todd 12/8 23:07 CT 在 Mango 按確認卡：「同意送出這四項會議紀錄規格修正，Daily Check 直接實作不經評估，先不部署」）
//   v75 = 線上 v74 ＋ v73 的會議紀錄修改（webhook 停用、Gemini 在 Apps Script 產生、open_questions、四段繁中文件、按鈕一律顯示），
//   但 v73 的「拼接 MeetingSegments 各段」改成：只讀 Meetings 那一列的 transcript_full 欄（Mac finalize 寫入的完整 Cohere 逐字稿）。
//   ・不拼 MeetingSegments、不讀逐字稿 Google 文件、不送手機即時字幕。transcript_full 空白或沒有這一欄 → 不呼叫 Gemini，狀態維持「會議紀錄待補」（waiting）。
//   ・transcript_full 欄由 Mac 建立；app 只讀、絕不建立這一欄、絕不寫入。欄位一律用標題名稱找（不靠欄位位置）。
//   ・summary_meta 也改成「用標題名稱找」的延伸欄（不放進 MEETING_HEADERS 的固定位置）：第一次需要寫時才在最右側第一個空白標題格補上。
//     這樣不論 Mac 的 transcript_full 先加、還是 app 的 summary_meta 先加，都不會出現 v73 那種「第 44 欄名稱對不上 → schema mismatch」。
//   ・通知端點 meeting.transcriptNotify：Mac 寫完 transcript_full（或晚到的段 writeback 成功）後 POST {action, meetingId, key}，
//     金鑰在 Script Property MEETING_TRANSCRIPT_NOTIFY_KEY（不寫進程式碼）；SHA-256 後逐位元比對（固定時間）。
//   ・摘要＝meetingGeminiSummarize_（金鑰 GEMINI_API_KEY），文件＝meetingBuildSummaryDoc_（meeting minutes/YYYY-MM），寫回 summary_url（空白才寫）、summary_json、summary_meta。
//   ・不重複：鎖裡認領（state='sending'＋claim，7 分鐘內別人不碰）；重複通知只回目前狀態，不會再做第二份文件、不覆寫 summary_url。
//   ・晚到的段讓 transcript_full 變長但會議紀錄已做好 → 不重做、不覆寫（照 v73 規則）；通知回應帶 transcriptChanged=true 並記 log，供人工判斷。
// =====================================================================================
var MEETING_SUMMARY_MAX_ATTEMPTS = 3;
var MEETING_SUMMARY_RETRY_GAP_MS = 10 * 60 * 1000;
var MEETING_SUMMARY_STALE_MS = 7 * 60 * 1000;
var MEETING_SUMMARY_AUTO_DAYS = 3;
var MEETING_SUMMARY_SOURCE = 'transcript_full';
/** v75：Mac 寫的完整逐字稿欄、app 的會議紀錄狀態欄。都用標題名稱找，位置不固定（不在 MEETING_HEADERS 裡）。 */
var MEETING_EXT_COLS = ['summary_meta', 'transcript_full'];
var MEETING_TRANSCRIPT_FULL_COL = 'transcript_full';
/** v75：通知端點金鑰（Script Property 名稱；值不寫進程式碼）。少於 32 字元視為沒設定 → 一律拒絕。 */
var MEETING_NOTIFY_KEY_PROP = 'MEETING_TRANSCRIPT_NOTIFY_KEY';
var MEETING_NOTIFY_KEY_MIN = 32;
var MEETING_EXT_CACHE_ = null;

function meetingSummaryMeta_(rec) {
  var m = meetingJson_(rec && rec.summary_meta, null);
  return m && typeof m === 'object' && !Array.isArray(m) ? m : {};
}
function meetingSummaryPublic_(r) {
  r = r || {};
  var o = { state: r.state || '', error: r.error || '' };
  if (r.missing && r.missing.length) o.missing = r.missing.slice(0, 20);
  if (r.reason) o.reason = r.reason;
  if (r.url) o.url = r.url;
  if (r.already) o.already = true;
  return o;
}
function meetingSummaryRedact_(text) {
  var out = String(text == null ? '' : text);
  var k = '';
  try { k = String(meetingGeminiKey_() || ''); } catch (e) { k = ''; }
  if (k && k.length >= 6) out = out.split(k).join('***');
  return out;
}

// ---- v75：延伸欄（用標題名稱找）----
/** 回 {summary_meta: 欄號, transcript_full: 欄號}（1 起算；沒有＝不在物件裡）。只看 MEETING_HEADERS 右邊的標題。同一次執行內快取，欄數變了就重讀。 */
function meetingExtMap_(sh, fresh) {
  var W = MEETING_HEADERS.length, lastCol = sh.getLastColumn();
  if (!fresh && MEETING_EXT_CACHE_ && MEETING_EXT_CACHE_.sh === sh && MEETING_EXT_CACHE_.lastCol === lastCol) return MEETING_EXT_CACHE_.map;
  var map = {};
  if (lastCol > W) {
    var hdr = sh.getRange(1, W + 1, 1, lastCol - W).getValues()[0];
    for (var i = 0; i < hdr.length; i++) {
      var h = String(hdr[i] == null ? '' : hdr[i]).trim();
      if (MEETING_EXT_COLS.indexOf(h) >= 0 && !map[h]) map[h] = W + 1 + i;
    }
  }
  MEETING_EXT_CACHE_ = { sh: sh, lastCol: lastCol, map: map };
  return map;
}
/** 讀 n 列（固定欄位）＋ summary_meta（緊鄰固定欄位時同一次讀，否則另讀那一欄）。不讀 transcript_full（可能很長）。每列陣列帶 __meta。 */
function meetingReadBlock_(sh, first, n) {
  var W = MEETING_HEADERS.length, sm = meetingExtMap_(sh).summary_meta || 0, adj = sm === W + 1;
  var vals = sh.getRange(first, 1, n, adj ? W + 1 : W).getValues();
  var metas = (sm && !adj) ? sh.getRange(first, sm, n, 1).getValues() : null;
  for (var i = 0; i < vals.length; i++) {
    var v = !sm ? '' : (adj ? vals[i][W] : (metas[i] ? metas[i][0] : ''));
    vals[i].__meta = v == null ? '' : String(v);
  }
  return vals;
}
/** 寫一個延伸欄（呼叫端在鎖裡、列已確認是這場會議）。summary_meta 沒有欄 → 在最右側第一個空白標題格補上標題。transcript_full 屬於 Mac：app 絕不建立、絕不寫。 */
function meetingWriteExt_(sh, row, name, value) {
  throw new Error('meetingWriteExt_: v77 does not write spreadsheets');
}
/** v75：讀這一列的 transcript_full（只讀這一格；先確認列還是這場會議）。回 {col: 有沒有這一欄, text}。 */
function meetingReadTranscriptFull_(rec) {
  // v76：改讀 Postgres wuweidin.meetings.cohere_transcript_full（經 Mac 接收程式 /minutes/read），不再讀試算表 transcript_full 欄。
  var r = meetingMacDbCall_('/minutes/read', { meeting_id: String(rec.meeting_id || '').trim(), fields: ['transcript'] });
  if (!r.ok) return { col: false, text: '', error: r.error };
  if (!r.body.found) return { col: true, text: '' };
  return { col: true, text: r.body.transcript == null ? '' : String(r.body.transcript) };
}
function meetingShortSha_(text) {
  var b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(text || ''));
  var h = '';
  for (var i = 0; i < 8; i++) { var x = (b[i] + 256) % 256; h += (x < 16 ? '0' : '') + x.toString(16); }
  return h;
}
/** v75：會議紀錄的唯一來源＝該列 transcript_full。沒有這一欄＝NO_COLUMN，空白＝EMPTY（都不 ready、不呼叫 Gemini）。 */
function meetingTranscriptFull_(rec) {
  var got = meetingReadTranscriptFull_(rec);
  if (!got.col) return { ready: false, reason: got.error ? 'DB_UNAVAILABLE' : 'NO_COLUMN' };   // v76：DB_UNAVAILABLE＝Mac 接收程式／Postgres 讀不到（錯誤文字不記在列上）
  var t = String(got.text || '').trim();
  if (!t) return { ready: false, reason: 'EMPTY' };
  return { ready: true, text: t, chars: t.length, sha: meetingShortSha_(t) };
}

// ---- v75：Mac → Daily Check 通知端點（meeting.transcriptNotify）----
/** 金鑰比對：Script Property 的值與送來的值各做 SHA-256，再逐位元 XOR 累加（不提早結束 → 固定時間；也不洩漏長度）。沒設定／太短 → 一律 false。 */
function meetingNotifyKeyOk_(given) {
  var want = String(getProp_(MEETING_NOTIFY_KEY_PROP) || '');
  var g = String(given == null ? '' : given);
  if (want.length < MEETING_NOTIFY_KEY_MIN || !g) return false;
  var a = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, want), b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, g);
  var diff = a.length ^ b.length;
  for (var i = 0; i < a.length; i++) diff |= ((a[i] ^ b[i]) & 255);
  return diff === 0;
}
/**
 * POST <exec URL>  body（JSON）：{"action":"meeting.transcriptNotify","meetingId":"mtg-…","key":"<金鑰>","reason":"finalize"|"late_segment","segment":n}
 * 金鑰放 JSON body（不放網址參數，避免出現在網址紀錄）。不需要登入工作階段（MEETING_PUBLIC_ACTIONS），但金鑰不對就什麼都不做。
 * 回：{ok:true, meetingId, state: done|sending|waiting|failed|no_key|not_ended, reason?, already?, transcriptChanged?}
 *     {ok:false, code: FORBIDDEN|BAD_REQUEST|NOT_FOUND|BUSY|SERVER_ERROR, retryable?}。BUSY／SERVER_ERROR 可稍後重送（重送不會重做）。
 */
function meetingTranscriptNotify_(req) {
  req = req || {};
  if (!meetingNotifyKeyOk_(req.key)) { Logger.log('meeting.transcriptNotify rejected: missing or wrong key'); return { ok: false, code: 'FORBIDDEN', error: 'FORBIDDEN' }; }
  var id = String(req.meetingId || req.meeting_id || '').trim();
  if (!/^mtg-[A-Za-z0-9_-]{4,64}$/.test(id)) return { ok: false, code: 'BAD_REQUEST', error: 'BAD_MEETING_ID' };
  var rec;
  try { rec = meetingFind_(id); } catch (e0) { return { ok: false, code: 'SERVER_ERROR', error: 'SERVER_ERROR', retryable: true }; }
  if (!rec || rec.status === 'discarded') return { ok: false, code: 'NOT_FOUND', error: 'NOT_FOUND', meetingId: id };
  if (!meetingSummaryEnded_(rec)) return { ok: true, meetingId: id, state: 'not_ended' };
  var r = meetingSummaryTry_(id, { via: 'notify', notify: true });
  if (r.state === 'busy') return { ok: false, code: 'BUSY', error: 'BUSY', retryable: true, meetingId: id };
  if (r.state === 'error') return { ok: false, code: 'SERVER_ERROR', error: 'SERVER_ERROR', retryable: true, meetingId: id };
  var out = { ok: true, meetingId: id, state: r.state || '' };
  if (r.error) out.error = r.error;
  if (r.reason) out.reason = r.reason;
  if (r.already) out.already = true;
  if (r.transcriptChanged) out.transcriptChanged = true;
  return out;
}

/** 會議已結束、音檔已存：status=saved，或 Meeting Minutes／Mac 已把 status 欄改成自己的值（例「完成」）但 app 的 process_state 是 done。草稿／捨棄＝否。 */
function meetingSummaryEnded_(rec) {
  if (!rec) return false;
  var st = String(rec.status || '');
  if (st === 'draft' || st === 'discarded' || st === '') return false;
  return st === 'saved' || rec.process_state === 'done';
}

/** 這一列現在需不需要（再）試著產生會議紀錄。force＝按鈕（不受舊列／重試次數／間隔限制）。 */
function meetingSummaryNeedsTry_(rec, nowMs, force, notify) {
  if (!meetingSummaryEnded_(rec)) return false;
  if (String(rec.summary_url || '').trim()) return false;          // 已有會議紀錄連結（app 或別人寫的）→ 不做、不覆寫
  if (!meetingSegmentsOf_(rec).length) return false;
  var m = meetingSummaryMeta_(rec);
  if (m.state === 'done') return false;
  if (m.state === 'sending' && nowMs - (parseInt(m.claimAt, 10) || 0) < MEETING_SUMMARY_STALE_MS) return false;
  if (force === true) return true;
  if (!m.state) return false;                                       // v73 以前結束的舊列：只在按鈕時做
  if (m.state === 'failed') {
    if ((parseInt(m.attempts, 10) || 0) >= MEETING_SUMMARY_MAX_ATTEMPTS) return false;
    if (notify !== true && nowMs - (parseInt(m.atMs, 10) || 0) < MEETING_SUMMARY_RETRY_GAP_MS) return false;   // v75：Mac 通知＝有新逐字稿，不等 10 分鐘（但仍最多 3 次）
  }
  return true;
}

/** 在鎖裡改 summary_meta（fn 回 false＝不寫）。回 {rec, meta} 或 null。 */
function meetingSummarySetMeta_(meetingId, fn, waitMs) {
  return meetingWithLock_(function () {
    var cur = meetingFind_(meetingId);
    if (!cur) return null;
    var m = meetingSummaryMeta_(cur);
    if (fn(cur, m) === false) return null;
    cur.summary_meta = JSON.stringify(m);
    meetingWrite_(cur);
    return { rec: cur, meta: m };
  }, waitMs);
}

/** 已存好的會議（meetingSummaryEnded_）還沒有 summary_meta → 記成 waiting。永遠不丟例外。 */
function meetingSummaryMark_(meetingId) {
  try {
    return !!meetingSummarySetMeta_(meetingId, function (cur, m) {
      if (!meetingSummaryEnded_(cur) || m.state) return false;
      m.state = 'waiting'; m.since = chicagoNowParts_().datetime;
      return true;
    });
  } catch (e) { Logger.log('meetingSummaryMark_: %s', errMsg_(e)); return false; }
}

/** 試著產生會議紀錄。永遠不丟例外。回 {state: ''|waiting|sending|done|failed|no_key|busy|error, error, missing, url, already}。 */
function meetingSummaryTry_(meetingId, opt) {
  try { return meetingSummaryRun_(meetingId, opt || {}); }
  catch (e) {
    var busy = meetingIsBusy_(e);
    if (!busy) Logger.log('meeting summary error: %s', meetingSummaryRedact_(errMsg_(e)));
    return { state: busy ? 'busy' : 'error', error: busy ? 'BUSY' : 'SERVER_ERROR' };
  }
}
function meetingSummaryRun_(meetingId, opt) {
  var rec = meetingFind_(meetingId);
  if (!rec) return { state: '', error: 'NOT_FOUND' };
  var nowMs = meetingNowMs_();
  var m0 = meetingSummaryMeta_(rec);
  if (String(rec.summary_url || '').trim() || m0.state === 'done') {   // v76：摘要在 Postgres，試算表只剩 summary_meta.state
    var doneOut = { state: 'done', url: String(rec.summary_url || '').trim().split(/\s+/)[0] || '', already: true };
    if (opt.notify === true && m0.state === 'done' && m0.transcriptSha) {
      // v75：晚到的段讓 transcript_full 變了，但會議紀錄已經做好 → 不重做、不覆寫（照規則），只回報＋記 log
      try { var nowT = meetingTranscriptFull_(rec); if (nowT.ready && nowT.sha !== m0.transcriptSha) { doneOut.transcriptChanged = true; Logger.log('meeting %s: transcript_full changed after the minutes were made (%s → %s chars); minutes not redone', rec.meeting_id, m0.transcriptChars, nowT.chars); } } catch (eT) {}
    }
    return doneOut;
  }
  if (opt.auto === true && !m0.state) return { state: '', already: true };   // 輪詢路徑只碰 v73+ 結束的會議（有 summary_meta）
  if (opt.notify === true && !m0.state && meetingSummaryEnded_(rec)) { meetingSummaryMark_(meetingId); rec = meetingFind_(meetingId) || rec; m0 = meetingSummaryMeta_(rec); }   // v75：Mac 指名通知 → 舊列也記成 waiting 再做
  if (!meetingSummaryNeedsTry_(rec, nowMs, opt.force === true, opt.notify === true)) return { state: m0.state || '', error: m0.error || '', reason: m0.reason || '', already: true };
  var tr = meetingTranscriptFull_(rec);   // v75：只讀 transcript_full
  if (!tr.ready) {
    if (m0.state !== 'waiting' || m0.reason !== tr.reason) {
      meetingSummarySetMeta_(meetingId, function (cur, m) {
        if (m.state === 'sending' || m.state === 'done' || String(cur.summary_url || '').trim()) return false;
        m.state = 'waiting'; m.reason = tr.reason; delete m.missing; delete m.failedParts; m.checkedAt = chicagoNowParts_().datetime;
        if (!m.since) m.since = m.checkedAt;
        return true;
      });
    }
    return { state: 'waiting', reason: tr.reason };
  }
  var key = meetingGeminiKey_();
  if (!key) {
    if (m0.state !== 'no_key') meetingSummarySetMeta_(meetingId, function (cur, m) { if (m.state === 'sending' || m.state === 'done') return false; m.state = 'no_key'; delete m.missing; delete m.reason; m.error = 'NO_API_KEY'; return true; });
    return { state: 'no_key', error: 'NO_API_KEY' };
  }
  var claimId = Utilities.getUuid().replace(/-/g, '').slice(0, 12);
  var claimed = meetingSummarySetMeta_(meetingId, function (cur, m) {
    if (!meetingSummaryNeedsTry_(cur, nowMs, opt.force === true, opt.notify === true)) return false;
    m.state = 'sending'; m.claim = claimId; m.claimAt = nowMs; m.attempts = (parseInt(m.attempts, 10) || 0) + 1; delete m.missing; delete m.reason; m.error = '';
    return true;
  });
  if (!claimed) { var r0 = meetingFind_(meetingId), mm = meetingSummaryMeta_(r0); return { state: mm.state || '', error: mm.error || '', already: true }; }
  var cur0 = claimed.rec, res, stage = 'summary';
  try {
    res = meetingGeminiSummarize_(key, cur0, tr.text);
    if (res && res.ok) {
      stage = 'doc';   // v77：照 v75 建會議紀錄 Google 文件（meeting minutes/YYYY-MM）；已有 doc_id 就沿用，不重複建。建不起來也不丟掉 Gemini 摘要。
      try { res.doc = meetingMinutesDocFor_(cur0, res.summary, { chars: tr.chars }, meetingSummaryMeta_(cur0)); }
      catch (eDoc) { res.doc = null; res.docError = 'DOC_FAILED'; Logger.log('meeting %s: minutes doc not made: %s', cur0.meeting_id, meetingSummaryRedact_(errMsg_(eDoc)).slice(0, 160)); }
      stage = 'db';   // 摘要＋summary_url＋doc_id 一次寫進 Postgres（經 Mac /minutes/write）
      var wr = meetingMacDbCall_('/minutes/write', meetingMinutesWriteBody_(cur0, { summary_json: JSON.stringify(res.summary), summary_state: 'done' }, res.doc));
      if (!wr.ok) res = { ok: false, code: 'DB_WRITE_FAILED', detail: String(wr.error || '').slice(0, 200), doc: res.doc };
    }
  } catch (e) {
    res = { ok: false, code: stage === 'db' ? 'DB_WRITE_FAILED' : 'GEMINI_EXCEPTION', detail: String(errMsg_(e)).slice(0, 200) };
  }
  if (!res) res = { ok: false, code: 'GEMINI_NO_RESULT' };
  var out = { state: res.ok ? 'done' : 'failed', error: res.ok ? '' : String(res.code || 'FAILED') };
  var commit = function () {
    return meetingSummarySetMeta_(meetingId, function (cur, m) {
      if (m.state !== 'sending' || m.claim !== claimId) return false;   // 已被別人接手（逾時）→ 不蓋掉
      delete m.claim; delete m.claimAt;
      m.atMs = meetingNowMs_(); m.at = chicagoNowParts_().datetime;
      if (res.ok) {
        m.state = 'done'; m.error = ''; m.detail = ''; m.store = 'postgres'; m.source = MEETING_SUMMARY_SOURCE; m.transcriptChars = tr.chars; m.transcriptSha = tr.sha;
        m.docId = res.doc ? res.doc.id : ''; m.docSource = res.doc ? res.doc.source : '';
        if (res.docError) m.docError = res.docError; else delete m.docError;
        if (res.doc) {   // v77：連結寫回（Postgres 已經由 /minutes/write 寫好；這裡讓 app 的 rec 也一致）
          if (!String(cur.doc_id || '').trim()) cur.doc_id = res.doc.id;
          if (!String(cur.summary_url || '').trim()) cur.summary_url = res.doc.url;
          else if (String(cur.summary_url).trim().split(/\s+/)[0] !== res.doc.url) { m.conflict = 'SUMMARY_URL_ALREADY_SET'; m.docUrl = res.doc.url; }
        }
        out.url = String(cur.summary_url || '').trim().split(/\s+/)[0] || '';
      } else {
        m.state = 'failed'; m.error = out.error; m.detail = meetingSummaryRedact_(res.detail || '').slice(0, 200);
        if (res.doc && res.doc.id) { m.docId = res.doc.id; m.docSource = res.doc.source; }   // v77：重試時沿用同一份文件（不重複建）
      }
      return true;
    }, MEETING_LOCK_RESULT_WAIT_MS);
  };
  var done = null;
  try { done = commit(); }
  catch (e1) {
    if (!meetingIsBusy_(e1)) throw e1;
    try { done = commit(); } catch (e2) { Logger.log('meeting summary result not recorded (lock busy); stays sending until stale'); }
  }
  if (!done && res.ok) {
    // v77：結果沒記上（被別人接手）→ 文件不丟垃圾桶（Postgres 已指向它）；記 log 供人工判斷
    if (res.doc && res.doc.id) Logger.log('meeting %s: minutes result not recorded (claim taken over); doc %s kept', meetingId, res.doc.id);
    out = { state: 'sending', error: '', already: true };
  }
  return out;
}

// =====================================================================================
// v77：補做會議紀錄文件（已有 Postgres 摘要 summary_json、但沒有 summary_url 的會議，例 Plano11 mtg-3574dbe1929842ef）。
//   只能在 Apps Script 編輯器手動執行（目前登入的 Google 帳號＝執行身分才做；網頁呼叫一律拒絕）：
//     meetingMinutesBackfillDryRun()  只讀：列出每場要做什麼（沿用哪份文件或新建、檔名、資料夾、Mac 建的空白稿），不寫任何東西。
//     meetingMinutesBackfillApply()   真的做：建立（或沿用）會議紀錄文件 → Postgres 寫 summary_url、doc_id（＋空白的店別／開始時間，需 Mac 修改）。
//   對象：Script Property MEETING_MINUTES_BACKFILL_IDS（逗號分隔 meeting id）；沒設 → MEETING_BACKFILL_DEFAULT_IDS。
//   不改名、不移動、不刪除任何既有文件（包含 Mac 建的空白「會議紀錄」稿）。
// =====================================================================================
var MEETING_BACKFILL_IDS_PROP = 'MEETING_MINUTES_BACKFILL_IDS';
var MEETING_BACKFILL_UNTIL_PROP = 'MEETING_BACKFILL_ENABLE_UNTIL';   // v78：限時開關（毫秒時間戳）
var MEETING_BACKFILL_MAX_WINDOW_MS = 2 * 60 * 60 * 1000;
var MEETING_BACKFILL_DEFAULT_IDS = ['mtg-3574dbe1929842ef'];   // Plano11（12/9 01:46 CT）
function meetingMinutesBackfillDryRun() { return meetingMinutesBackfillEntry_(false); }
function meetingMinutesBackfillApply() { return meetingMinutesBackfillEntry_(true); }
/**
 * v78：補做函式的呼叫者檢查。v77 只認 getActiveUser==getEffectiveUser，但在編輯器裡 getActiveUser().getEmail() 會回空字串（個人帳號／網域政策），結果編輯器也被擋。
 * 注意：不能只靠 getEffectiveUser＝擁有者——網頁版以「我」的身分執行，任何人用 google.script.run 呼叫這些（名稱沒有底線的）函式時，有效使用者也是擁有者。
 * 規則：
 *   1) getActiveUser 有值且等於 getEffectiveUser → 允許（Google 有回報使用者的編輯器／擁有者）。
 *   2) getActiveUser 有值但不是擁有者 → 拒絕（別的登入者）。
 *   3) getActiveUser 是空的（編輯器、或匿名網頁）→ 只有「擁有者在編輯器先設定限時開關」才允許：
 *      Script Property MEETING_BACKFILL_ENABLE_UNTIL ＝ 到期時間（毫秒時間戳，最多 2 小時後）。預設沒有這個屬性＝關閉；匿名網頁使用者改不了屬性。
 *      meetingMinutesBackfillApply 做完會把這個屬性刪掉（開關用一次就關）。
 */
function meetingBackfillCallerOk_() {
  var a = '', e = '';
  try { a = String(Session.getActiveUser().getEmail() || '').toLowerCase(); } catch (x) {}
  try { e = String(Session.getEffectiveUser().getEmail() || '').toLowerCase(); } catch (y) {}
  if (a) return !!e && a === e;
  var until = parseInt(getProp_(MEETING_BACKFILL_UNTIL_PROP), 10) || 0, now = meetingNowMs_();
  return until > now && until - now <= MEETING_BACKFILL_MAX_WINDOW_MS;
}
function meetingBackfillCloseWindow_() {
  try { PropertiesService.getScriptProperties().deleteProperty(MEETING_BACKFILL_UNTIL_PROP); } catch (e) {}
}
function meetingMinutesBackfillIds_() {
  var raw = String(getProp_(MEETING_BACKFILL_IDS_PROP) || '');
  var ids = raw.split(/[\s,]+/).filter(function (x) { return /^mtg-[A-Za-z0-9_-]{4,64}$/.test(x); });
  return ids.length ? ids : MEETING_BACKFILL_DEFAULT_IDS.slice();
}
function meetingMinutesBackfillEntry_(apply) {
  if (!meetingBackfillCallerOk_()) { Logger.log('meeting minutes backfill: refused. In the editor, first set Script Property ' + MEETING_BACKFILL_UNTIL_PROP + ' to a millisecond timestamp within the next 2 hours (the switch closes itself after Apply).'); return { ok: false, error: 'FORBIDDEN', hint: 'set ' + MEETING_BACKFILL_UNTIL_PROP } }
  var results = meetingMinutesBackfillIds_().map(function (id) {
    try { return meetingMinutesBackfillOne_(id, apply); }
    catch (e) { return { meetingId: id, ok: false, error: meetingIsBusy_(e) ? 'BUSY' : (e && e.meetingDb ? 'DB_UNAVAILABLE' : 'EXCEPTION'), detail: meetingSummaryRedact_(errMsg_(e)).slice(0, 160) }; }
  });
  Logger.log(JSON.stringify(results));
  if (apply) meetingBackfillCloseWindow_();   // v78：用一次就關
  return { ok: true, apply: !!apply, results: results };
}
/** Mac 建的空白「會議紀錄」稿（只為了報告；不用、不改、不刪）：逐字稿文件旁邊、同名把「會議逐字稿」換成「會議紀錄」的文件。 */
function meetingMacPlaceholderReport_(rec) {
  try {
    var tid = String(rec.transcript_doc_id || '').trim() || meetingDocIdFromUrl_(rec.transcript_url);
    if (!tid) return [];
    var tf = DriveApp.getFileById(tid), tname = String(tf.getName() || '');
    if (tname.indexOf('會議逐字稿') < 0) return [];
    var want = tname.replace('會議逐字稿', '會議紀錄'), out = [], ps = tf.getParents();
    while (ps.hasNext()) { var it = ps.next().getFilesByName(want); while (it.hasNext()) { var f = it.next(); if (f.getId() !== tid) out.push({ id: f.getId(), name: String(f.getName() || '') }); } }
    return out;
  } catch (e) { return []; }
}
function meetingMinutesBackfillOne_(id, apply) {
  var r = { meetingId: id, apply: !!apply };
  var rec = meetingFind_(id);
  if (!rec || rec.status === 'discarded') { r.ok = false; r.error = 'NOT_FOUND'; return r; }
  r.name = rec.name; r.store = rec.store || PENDING; r.startTime = meetingStartHhmm_(rec) || PENDING;
  r.macPlaceholders = meetingMacPlaceholderReport_(rec);
  var url0 = String(rec.summary_url || '').trim().split(/\s+/)[0] || '';
  if (url0) { r.ok = true; r.action = 'skip_has_summary_url'; r.summaryUrl = url0; return r; }
  var rd = meetingMacDbCall_('/minutes/read', { meeting_id: id, fields: ['summary'] });
  if (!rd.ok) { r.ok = false; r.error = rd.error; return r; }
  var sj = rd.body.found ? rd.body.summary_json : null;
  if (!sj || typeof sj !== 'object') { r.ok = false; r.error = 'NO_SUMMARY_IN_DB'; return r; }
  var meta = meetingSummaryMeta_(rec);
  var hit = meetingFindMinutesDoc_(rec, meta);
  r.plan = hit ? { use: hit.id, source: hit.source, updateContent: !!hit.own } : { create: meetingDocTitle_(rec), folder: meetingFinalFolderPath_(rec) };
  if (!apply) { r.ok = true; r.dryRun = true; return r; }
  var claimId = Utilities.getUuid().replace(/-/g, '').slice(0, 12), nowMs = meetingNowMs_();
  var claimed = meetingSummarySetMeta_(id, function (cur, m) {
    if (String(cur.summary_url || '').trim()) return false;
    if (m.backfillClaim && nowMs - (parseInt(m.backfillClaimAt, 10) || 0) < MEETING_SUMMARY_STALE_MS) return false;
    m.backfillClaim = claimId; m.backfillClaimAt = nowMs;
    return true;
  }, MEETING_LOCK_RESULT_WAIT_MS);
  if (!claimed) { r.ok = false; r.error = 'SKIPPED_LINKED_OR_BUSY'; return r; }
  var doc = meetingMinutesDocFor_(claimed.rec, sj, { chars: parseInt(meta.transcriptChars, 10) || 0 }, meetingSummaryMeta_(claimed.rec));
  r.doc = doc;
  var w = meetingMacDbCall_('/minutes/write', meetingMinutesWriteBody_(claimed.rec, {}, doc));
  r.dbWrite = w.ok ? 'ok' : String(w.error || '');
  try {
    meetingSummarySetMeta_(id, function (cur, m) {
      if (m.backfillClaim !== claimId) return false;
      delete m.backfillClaim; delete m.backfillClaimAt;
      m.docId = doc.id; m.docSource = doc.source; m.backfillAt = chicagoNowParts_().datetime;
      if (!String(cur.doc_id || '').trim()) cur.doc_id = doc.id;
      if (!String(cur.summary_url || '').trim()) cur.summary_url = doc.url;
      return true;
    }, MEETING_LOCK_RESULT_WAIT_MS);
  } catch (eC) { r.metaNote = 'META_NOT_RECORDED'; }
  r.ok = w.ok;
  return r;
}

/** 狀態欄文字（音檔已存、還沒有 summary_json 時）。 */
function meetingSummaryStatusText_(rec, segN) {
  var m = meetingSummaryMeta_(rec);
  var head = '完成：音檔已存（' + segN + ' 段）；', en = 'Done: audio saved (' + segN + ' parts); ';
  if (!m.state) return head + '逐字稿／摘要待補 ' + en + 'transcript/summary pending';
  if (m.state === 'waiting') return head + '會議紀錄待補：等 Mac 完整逐字稿 ' + en + 'minutes pending: waiting for the full Mac transcript';
  if (m.state === 'sending') return head + '會議紀錄製作中 ' + en + 'making the minutes';
  if (m.state === 'no_key') return head + '會議紀錄待補：尚未設定 Gemini 金鑰 ' + en + 'minutes pending: no Gemini key';
  if (m.state === 'failed') return head + '會議紀錄失敗（' + (m.error || '') + '） ' + en + 'minutes failed (' + (m.error || '') + ')';
  return head + '會議紀錄已產生 ' + en + 'minutes ready';
}

/** 選用：時間觸發（不會自動安裝；Todd 要的話在 Apps Script 編輯器「觸發條件」加，例每 15 分鐘）。只處理最近 3 天、v73+ 結束、還在等的會議，每次最多 2 場。v75 有 Mac 通知後通常不需要。 */
function meetingSummaryTick() {
  var out = [];
  var nowMs = meetingNowMs_();
  var minDate = Utilities.formatDate(new Date(nowMs - MEETING_SUMMARY_AUTO_DAYS * 86400000), TZ, 'yyyy-MM-dd');
  var vals;
  try { vals = meetingReadAll_({ from: minDate }).slice(-MEETING_RESUME_SCAN_ROWS); } catch (eDb) { Logger.log('meetingSummaryTick: %s', errMsg_(eDb)); return out; }   // v77：Postgres
  for (var i = vals.length - 1; i >= 0 && out.length < MEETING_RESUME_MAX_ROWS; i--) {
    var rec = vals[i];
    if (String(rec.date || '') < minDate || !meetingSummaryNeedsTry_(rec, nowMs, false)) continue;
    var r = meetingSummaryTry_(rec.meeting_id, { via: 'tick', auto: true });
    out.push({ meetingId: rec.meeting_id, state: r.state, error: r.error || '' });
  }
  return out;
}

// =====================================================================================
// v66：MeetingSegments 唯讀。分頁由 Meeting Minutes 建立並只由它寫入（append-only）。
// 來源可設定：Script Property MEETING_SEGMENTS_SPREADSHEET_ID／MEETING_SEGMENTS_TAB；沒設就用索引試算表的 MeetingSegments 分頁。
// 分頁不存在或是空的：回空清單、不報錯、畫面不顯示。app 絕不建立這個分頁，也絕不寫入。
// =====================================================================================
function meetingSegmentsConfig_() {
  return {
    spreadsheetId: String(getProp_(MEETING_SEGMENTS_SHEET_ID_PROP) || '').trim(),
    tab: String(getProp_(MEETING_SEGMENTS_TAB_PROP) || MEETING_SEGMENTS_TAB_DEFAULT).trim() || MEETING_SEGMENTS_TAB_DEFAULT
  };
}
function meetingSegmentsSpreadsheet_() {
  return null;   // v77：MeetingSegments 改讀 Postgres wuweidin.meeting_segments（/segments/list），不再開試算表
}
function meetingReadSegmentRows_(meetingId) {
  // v77：POST <Mac>/segments/list → Postgres wuweidin.meeting_segments。讀不到 → 空清單（畫面不顯示，與 v66 分頁不存在時相同），不丟例外。
  meetingId = String(meetingId || '').trim();
  if (!meetingId) return [];
  var r = meetingMacDbCall_('/segments/list', { meeting_id: meetingId });
  if (!r.ok) return [];
  var latest = {};
  (r.body.rows || []).forEach(function (row) {
    if (!row || String(row.meeting_id || meetingId).trim() !== meetingId) return;
    var seg = parseInt(row.segment, 10);
    if (!(seg >= 1)) return;
    var c = function (k) { return row[k] == null ? '' : String(row[k]); };
    latest[seg] = {
      meetingId: meetingId, segment: seg,
      segmentStartSec: parseInt(c('segment_start_sec'), 10) || 0, durationSec: parseInt(c('duration_sec'), 10) || 0,
      status: c('status'), text: c('text'), summary: c('summary'), docUrl: c('doc_url'), engine: c('engine'), processedAt: c('processed_at'), error: c('error')
    };
  });
  return Object.keys(latest).map(function (k) { return parseInt(k, 10); }).sort(function (a, b) { return a - b; }).map(function (k) { return latest[k]; });
}
/**
 * v67（Todd 12/6 21:11）：在 app 裡顯示 Meeting Minutes 的「逐字稿」「會議紀錄」內容，不再連到 Google Docs／Drive。
 * meeting.doc { meetingId, kind: 'transcript' | 'summary' }：
 *  - 權限跟 meetingLoadFor_ 完全一樣（同樣的角色／店別規則；已捨棄的會議＝NOT_FOUND）。
 *  - 只讀「那一列」transcript_url（逐字稿）或 summary_url（會議紀錄）裡的文件 id；前端傳來的任何 id／網址一律忽略。
 *  - 唯讀：Google 文件用 DocumentApp.openById(id).getBody().getText()；純文字檔用 Drive blob 讀文字。
 *    不寫文件、不寫 Meetings 列、不拿鎖、不新增任何 OAuth 權限（專案本來就用 DriveApp／DocumentApp，既有 drive、documents 範圍）。
 *  - 網址是空的 → { ok:true, empty:true }（前端顯示「尚未產生」）。讀不到 → DOC_UNREADABLE（不回傳內部錯誤細節）。
 */
var MEETING_DOC_MAX_CHARS = 400000;
function meetingDocIdFromUrl_(u) {
  var first = String(u == null ? '' : u).trim().split(/\s+/)[0] || '';
  var m = /^https:\/\/(?:docs|drive)\.google\.com\/(?:[a-z]\/[^\/?#]+\/)?(?:document|file|spreadsheets|presentation)\/d\/([A-Za-z0-9_-]{10,})(?:[\/?#]|$)/.exec(first);
  if (m) return m[1];
  m = /^https:\/\/(?:docs|drive)\.google\.com\/(?:open|uc)\?(?:[^#]*&)?id=([A-Za-z0-9_-]{10,})(?:[&#]|$)/.exec(first);
  return m ? m[1] : '';
}
/** v76：把 summary_json 排成和 meetingBuildSummaryDoc_ 一樣的四段純文字（不建文件）。 */
function meetingSummaryPlainText_(rec, summary) {
  summary = summary || {};
  var S = MEETING_MINUTES_SECTIONS, L = [];
  L.push(meetingDocTitle_(rec));
  L.push('日期：' + meetingMinutesDate_(rec) + '　店別：' + meetingMinutesStore_(rec) + '　開始時間：' + meetingMinutesTime_(rec) + '（美國中部時間）');
  L.push('與會者：' + (String(rec.attendees || '').trim() || (summary.attendees || []).join('、') || PENDING));
  L.push('逐字稿來源：Mac 完整逐字稿（資料庫）；摘要：Gemini');
  function bullets(heading, list) {
    L.push('', heading);
    var n = 0;
    (list || []).forEach(function (p) { if (!p) return; L.push('• ' + meetingMinutesZh_(p.zh, p.en)); n++; });
    if (!n) L.push('（無）');
  }
  bullets(S.keyPoints, summary.key_points);
  bullets(S.decisions, summary.decisions);
  L.push('', S.actions);
  var acts = (summary.action_items || []).filter(function (a) { return !!a; });
  if (acts.length) acts.forEach(function (a) { L.push('• 負責人：' + (String(a.who || '').trim() || PENDING) + '；事項：' + meetingMinutesZh_(a.what_zh, a.what_en) + '；期限：' + (String(a.due || '').trim() || PENDING)); });
  else L.push('（無）');
  bullets(S.openQuestions, summary.open_questions);
  return L.join('\n');
}
function meetingDoc_(session, req) {
  req = req || {};
  var got = meetingLoadFor_(session, req.meetingId, false);
  if (got.err) return got.err;
  var rec = got.rec;
  var kind = String(req.kind || '').toLowerCase();
  if (kind !== 'transcript' && kind !== 'summary') return meetingFail_('BAD_REQUEST');
  var raw = String((kind === 'summary' ? rec.summary_url : rec.transcript_url) || '').trim().split(/\s+/)[0] || '';
  if (!raw && kind === 'summary' && meetingSummaryMeta_(rec).state === 'done') {   // v76：沒有 Google 文件 → 用 Postgres 的 summary_json 組同樣四段的文字
    var dbSum = meetingSummaryFromDb_(rec);
    if (dbSum) return { ok: true, meetingId: rec.meeting_id, kind: kind, empty: false, title: meetingDocTitle_(rec), text: meetingSummaryPlainText_(rec, dbSum), truncated: false };
    return meetingFail_('DOC_UNREADABLE');
  }
  if (!raw) return { ok: true, meetingId: rec.meeting_id, kind: kind, empty: true, text: '' };
  var id = meetingDocIdFromUrl_(raw);
  if (!id) return meetingFail_('DOC_UNREADABLE');
  var title = '', text = '';
  try {
    var mime = '';
    try { var f = DriveApp.getFileById(id); mime = String(f.getMimeType() || ''); title = String(f.getName() || ''); } catch (e1) { mime = ''; }
    if (mime && mime !== 'application/vnd.google-apps.document') {
      if (/^text\//.test(mime)) text = String(DriveApp.getFileById(id).getBlob().getDataAsString('UTF-8') || '');
      else return meetingFail_('DOC_UNSUPPORTED');
    } else {
      var doc = DocumentApp.openById(id);
      if (!title) { try { title = String(doc.getName() || ''); } catch (e2) {} }
      text = String(doc.getBody().getText() || '');
    }
  } catch (err) {
    Logger.log('meeting.doc read failed (%s %s): %s', rec.meeting_id, kind, errMsg_(err));
    return meetingFail_('DOC_UNREADABLE');
  }
  text = text.replace(/\r\n?/g, '\n');
  var truncated = false;
  if (text.length > MEETING_DOC_MAX_CHARS) { text = text.slice(0, MEETING_DOC_MAX_CHARS); truncated = true; }
  return { ok: true, meetingId: rec.meeting_id, kind: kind, empty: false, title: title, text: text, truncated: truncated };
}

/**
 * v69（Todd 12/6 22:51）：在 app 裡播放會議音檔（會議秘書），不再把人送到 Google／Drive 頁面。
 * meeting.audio { meetingId }                → 清單（manifest）：這場會議每一段音檔的 part、段號、長度、大小、格式。不讀 Drive、不回傳任何 Drive 檔案 id 或網址。
 * meeting.audio { meetingId, part, offset? } → 第 part 段（從 1 算）的位元組，從 offset 開始最多 MEETING_AUDIO_CHUNK_BYTES，base64（前端接成 Blob 網址給 <audio>）。
 *  - 權限跟 meetingLoadFor_ 完全一樣（同樣的角色／店別規則；已捨棄的會議＝NOT_FOUND；別家店＝FORBIDDEN）。
 *  - 檔案 id 只從「那一列」的 segments_json（v64 起每段一個檔）或 audio_file_id（舊的整場單檔）取；前端傳來的 fileId／url／id 一律忽略。part 超出範圍 → BAD_REQUEST。
 *  - 唯讀：只呼叫 DriveApp.getFileById().getBlob().getBytes()；不寫列、不拿鎖、不建檔、不分享、不新增任何 OAuth 權限（專案本來就用 DriveApp，既有 drive 範圍）。
 *  - 大小：單次回應最多約 4 megabytes（3 MiB 位元組 → base64 約 4 megabytes），遠小於 Apps Script 約 50 megabytes 的回應上限；
 *    單一檔案超過 MEETING_AUDIO_MAX_FILE_BYTES（40 MiB）就拒絕（AUDIO_TOO_LARGE），不會把整個檔案一次塞進一個回應。
 *    6 分鐘一段（約 1.4–3 megabytes）通常 1 次呼叫；舊的整場單檔（最長 60 分鐘）分多次呼叫。
 */
var MEETING_AUDIO_CHUNK_BYTES = 3 * 1024 * 1024;
var MEETING_AUDIO_MAX_FILE_BYTES = 40 * 1024 * 1024;
function meetingAudioMime_(m) {
  m = String(m == null ? '' : m).split(';')[0].trim().toLowerCase();
  return /^(audio|video)\/[a-z0-9.+-]{1,40}$/.test(m) ? m : '';
}
/** 這一列擁有的音檔清單。v64 起每段一個檔（segments_json）；舊列只有 audio_file_id（逗號分隔）。檔案 id 只從這裡來。 */
function meetingAudioTracks_(rec) {
  var out = [];
  var segs = meetingSegmentsOf_(rec);
  if (segs.length) {
    segs.forEach(function (g, i) {
      out.push({ part: i + 1, segment: parseInt(g.segment, 10) || (i + 1), fileId: String(g.fileId), mime: meetingAudioMime_(g.mime) || meetingAudioMime_(rec.audio_mime), bytes: parseInt(g.bytes, 10) || 0, durationMs: parseInt(g.durationMs, 10) || 0 });
    });
    return out;
  }
  var ids = String(rec.audio_file_id || '').split(',').map(function (x) { return String(x).trim(); }).filter(function (x) { return !!x; });
  ids.forEach(function (id, i) {
    out.push({ part: i + 1, segment: i + 1, fileId: id, mime: meetingAudioMime_(rec.audio_mime), bytes: 0, durationMs: ids.length === 1 ? (parseInt(rec.audio_ms, 10) || 0) : 0 });
  });
  return out;
}
function meetingAudio_(session, req) {
  req = req || {};
  var got = meetingLoadFor_(session, req.meetingId, false);
  if (got.err) return got.err;
  var rec = got.rec;
  var tracks = meetingAudioTracks_(rec);
  if (req.part == null || req.part === '') {
    return {
      ok: true, meetingId: rec.meeting_id, name: rec.name || '', empty: !tracks.length, chunkBytes: MEETING_AUDIO_CHUNK_BYTES,
      totalMs: tracks.reduce(function (a, t) { return a + t.durationMs; }, 0),
      tracks: tracks.map(function (t) { return { part: t.part, segment: t.segment, durationMs: t.durationMs, bytes: t.bytes, mime: t.mime }; })
    };
  }
  var part = Number(req.part);
  var offset = (req.offset == null || req.offset === '') ? 0 : Number(req.offset);
  if (!(part >= 1 && part <= tracks.length && Math.floor(part) === part)) return meetingFail_('BAD_REQUEST');
  if (!(offset >= 0 && Math.floor(offset) === offset && offset <= MEETING_AUDIO_MAX_FILE_BYTES)) return meetingFail_('BAD_REQUEST');
  var tr = tracks[part - 1];
  var bytes, mime = tr.mime;
  try {
    var f = DriveApp.getFileById(tr.fileId);
    if (f.isTrashed && f.isTrashed()) return meetingFail_('AUDIO_UNREADABLE');
    if (f.getSize && f.getSize() > MEETING_AUDIO_MAX_FILE_BYTES) return meetingFail_('AUDIO_TOO_LARGE');
    if (!mime) mime = meetingAudioMime_(f.getMimeType());
    if (!mime) return meetingFail_('AUDIO_UNSUPPORTED');
    bytes = f.getBlob().getBytes();
  } catch (err) {
    Logger.log('meeting.audio read failed (%s part %s): %s', rec.meeting_id, part, errMsg_(err));
    return meetingFail_('AUDIO_UNREADABLE');
  }
  if (!bytes || !bytes.length) return meetingFail_('AUDIO_UNREADABLE');
  if (bytes.length > MEETING_AUDIO_MAX_FILE_BYTES) return meetingFail_('AUDIO_TOO_LARGE');
  if (offset >= bytes.length) return meetingFail_('BAD_REQUEST');
  var end = Math.min(offset + MEETING_AUDIO_CHUNK_BYTES, bytes.length);
  return { ok: true, meetingId: rec.meeting_id, part: part, offset: offset, length: end - offset, total: bytes.length, mime: mime, done: end >= bytes.length, data: Utilities.base64Encode(bytes.slice(offset, end)) };
}

function meetingSegments_(session, req) {
  var got = meetingLoadFor_(session, req && req.meetingId, false);
  if (got.err) return got.err;
  var rec = got.rec;
  var rows = meetingReadSegmentRows_(rec.meeting_id);
  // v73：結果頁每 30 秒輪詢這裡 → Mac 逐字稿到齊時在這裡產生會議紀錄（只處理 v73 結束的會議；正在做／已做好就不重做）
  if (meetingSummaryEnded_(rec)) { meetingSummaryTry_(rec.meeting_id, { via: 'segments', auto: true, rows: rows }); rec = meetingFind_(rec.meeting_id) || rec; }
  return { ok: true, meetingId: rec.meeting_id, segments: rows, summaryUrl: String(rec.summary_url || '').trim().split(/\s+/)[0] || '', summaryState: meetingSummaryMeta_(rec).state || '' };
}

function meetingDiscard_(session, req) {
  req = req || {};
  var got = meetingLoadFor_(session, req.meetingId, true);
  if (got.err) return got.err;
  var rec = got.rec;
  var folder = meetingTmpFolder_(rec, false);
  if (folder) {
    if (folder.getName() !== rec.meeting_id) return meetingFail_('SERVER_ERROR', 'tmp folder name mismatch');
    folder.setTrashed(true);
  }
  return meetingWithLock_(function () {
    var cur = meetingFind_(rec.meeting_id);
    cur.status = 'discarded';
    cur.process_state = 'discarded';
    meetingWrite_(cur);
    return { ok: true };
  });
}

// ===================== v96：稽核輪詢一定要拿到「成功或失敗」結果；測試列／不在範圍的「未稽核：」列要看得到（Audit Bot 12/10 後端修正） =====================
/** Mac 回的物件列（英文鍵）→ 和試算表一樣的中文表頭二維陣列。 */
function macAuditObjectsPack_(rows, columns, headers) {
  columns = columns || []; headers = headers || [];
  var hdr = [];   // v104：翻譯欄的表頭一律用欄位名稱（Mac 回的表頭標題不管是什麼）
  for (var hc = 0; hc < Math.max(columns.length, headers.length); hc++) hdr.push(auditI18nCol_(columns[hc]) ? String(columns[hc]) : String(headers[hc] == null ? '' : headers[hc]));
  var values = [hdr];
  for (var i = 0; i < (rows || []).length; i++) {
    var src = rows[i] || {}, v = [];
    for (var c = 0; c < columns.length; c++) { var x = src[columns[c]]; v.push(x == null ? '' : String(x)); }
    values.push(v);
  }
  return { headers: values[0], values: values, displays: values };
}

function classifyAuditPack_(pack) {
  var idx = auditResultsColIndex_(pack.headers);
  var mapped = [];
  for (var r = 1; r < pack.values.length; r++) {
    if (auditRowEmpty_(pack.values[r])) continue;
    mapped.push(mapAuditResultRow_(pack.values[r], pack.values[r], idx));
  }
  return classifyAuditMappedRows_(mapped);
}

/**
 * 開店檢查單筆稽核狀態（v96）。先找這筆 opening_checks 的 submission_id（dailyPgRowMeta_），POST /audit/opening_list {submission_id}；
 * 沒有 submission_id 或沒有列 → POST {source_row_no}。這兩條都不排除 TEST-auditbot- 測試列。都沒有 → 原本的合併表（v90，排除 TEST-auditbot-）。
 */
function openingAuditStatusForPoll_(parsed) {
  try {
    var tries = [];
    var sid = parsed && parsed.row ? String(dailyPgRowMeta_('opening', parsed.row).submissionId || '').trim() : '';
    if (sid) tries.push({ submission_id: sid, limit: 500 });
    if (parsed && parsed.row) tries.push({ source_row_no: parsed.row, limit: 500 });
    for (var i = 0; i < tries.length; i++) {
      var r = dailyMacCall_('/audit/opening_list', tries[i]);
      if (!r.ok) continue;
      var b = r.body || {};
      var c = classifyAuditPack_(macAuditObjectsPack_(b.rows || [], b.columns || [], b.headers || []));
      if (c.state !== 'none') return c;
    }
  } catch (eO) {
    Logger.log('openingAuditStatusForPoll_: %s', errMsg_(eO));
  }
  return findAuditStatusInTab_(AUDIT_RESULTS_TAB_NAME, parsed.row, parsed.submitted);
}
// ===================== end v96 =====================

// ===================== v97（Todd 12/10 4:51 PM，經 Audit Bot）：稽核結果只顯示兩種：OK 或 失敗；失敗時理由要看得到 =====================
// 通過／符合／合格／pass／ok → OK；其他有結果的值（失敗、不符、待人確認、待補、測試…）或狀態「失敗」→ 失敗。
var AUDIT_OK_RESULTS_V97_ = ['通過', '符合', '合格', 'pass', 'ok'];
function auditRowOutcomeV97_(row) {
  if (!row) return '';
  var status = String(row.status || '').trim();
  if (status === '進行中') return '';
  if (status === '失敗') return 'fail';
  var r = String(row.auditResult || '').trim();
  if (!r) return status ? 'fail' : '';
  return AUDIT_OK_RESULTS_V97_.indexOf(r.toLowerCase()) >= 0 ? 'ok' : 'fail';
}
/** 一筆送件：沒有結果列 → ''；任一列（整體或逐張）失敗 → 'fail'；全部 OK → 'ok'。理由：整體列的理由（若整體失敗），否則第一個失敗列的理由。 */
function auditOutcomeV97_(classified) {
  var rows = [];
  if (classified && classified.overall) rows.push(classified.overall);
  var photos = (classified && classified.photos) || [];
  for (var i = 0; i < photos.length; i++) if (photos[i]) rows.push(photos[i]);
  var seen = 0, fail = false, reason = '', reasonEn = '', reasonEs = '';
  for (var j = 0; j < rows.length; j++) {
    var o = auditRowOutcomeV97_(rows[j]);
    if (!o) continue;
    seen++;
    if (o === 'fail') {
      fail = true;
      if (!reason) {
        reason = String(rows[j].reason || '').trim();
        reasonEn = String(rows[j].reasonEn || '').trim();   // v104：英文／西班牙文理由跟著同一列（空 → 畫面退回中文）
        reasonEs = String(rows[j].reasonEs || '').trim();
      }
    }
  }
  if (!seen) return { outcome: '', reason: '', reasonEn: '', reasonEs: '' };
  return { outcome: fail ? 'fail' : 'ok', reason: fail ? reason : '', reasonEn: fail ? reasonEn : '', reasonEs: fail ? reasonEs : '' };
}
function applyAuditOutcomeV97_(rec, classified) {
  var o = auditOutcomeV97_(classified);
  rec.auditOutcome = o.outcome;
  rec.auditOutcomeReason = o.reason;
  rec.auditOutcomeReasonEn = o.reasonEn;   // v104
  rec.auditOutcomeReasonEs = o.reasonEs;
}
// ===================== end v97 =====================

// ===================== v98（Todd 12/10 5:11 PM 電話）：餐館 Audit 刪除紀錄，只有「帳號代碼 999」（老闆）看得到、做得到 =========
// 帳號代碼：Mac dc_accounts 與叫貨系統 Accounts 都沒有獨立的數字欄位；數字只存在 ROLE_LEVELS_V54（v54 起定義，owner＝999、manager＝10 … user＝1）。
// 這裡用「數字」比對（=== 999），不比對角色字串；代碼由伺服器端工作階段的角色查表算出，前端傳什麼都不算。
var OWNER_ACCOUNT_CODE_V98_ = 999;
function accountCodeV98_(roleOrSession) {
  // v110b：用工作階段裡的 dc_accounts.role_weight。只傳角色字串、或沒有 role_weight 時：老闆 owner → 999（老闆一律允許），其他角色 → 0。
  var isObj = !!(roleOrSession && typeof roleOrSession === 'object');
  var role = canonicalRoleV54_(isObj ? roleOrSession.role : roleOrSession);
  if (isObj && typeof roleOrSession.acctWeight === 'number') return roleOrSession.acctWeight;
  return role === 'owner' ? OWNER_ACCOUNT_CODE_V98_ : 0;
}
function mayDeleteAuditRecordV98_(session) {
  return !!session && accountCodeV98_(session) === OWNER_ACCOUNT_CODE_V98_;
}
// 提議中的 Mac 端點（還不存在，要 Todd 同意才能在 Mac 新增）：POST /audit/record_delete
//   body {check_type:'opening'|'closing'|'xlb_night'|'inner_kitchen_night', submission_id, deleted_by, mode:'soft', app_version}
//   → {ok:true, mode:'soft', deleted:1}；軟刪除（deleted_at／deleted_by），清單端點之後要濾掉 deleted_at 不是空的列。
var AUDIT_DELETE_PATH_V98_ = '/audit/record_delete';
function auditDeleteKindV98_(checkType) {
  var k = String(checkType == null ? '' : checkType).trim();
  if (k === '' || k === 'opening' || k === 'morning') return 'opening';
  if (k === 'evening' || k === 'nightly_closing' || k === 'closing') return 'closing';
  if (k === 'xlb_night' || k === 'inner_kitchen_night' || k === PRE_OPEN_CHECK_TYPE) return k;
  return '';
}
function auditDeleteResolveSidV98_(kind, parsed) {
  if (kind === 'xlb_night') {
    var hit = xlbFindByReport_(parsed, false);
    if (!hit.r) return '';
    return String(xlbAuditRecFromTable_(hit.got.table, hit.r).submissionId || '').trim();
  }
  if (kind === 'inner_kitchen_night') {
    var ik = innerKitchenFindByReport_(parsed);
    return ik ? String(ik.submission_id || '').trim() : '';
  }
  if (kind === PRE_OPEN_CHECK_TYPE) {   // v99
    var po = preOpenFindByReport_(parsed);
    return po ? String(po.submission_id || '').trim() : '';
  }
  var sheet = dailyPgSheet_(kind);   // opening／closing：row_no 固定（不是依清單位置），送出時間要對得上才算同一筆
  var meta = sheet.dailyMeta[parseInt(parsed.row, 10)];
  if (!meta || !meta.submissionId) return '';
  var hdr = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  var ci = hdr.indexOf('送出時間');
  if (ci >= 0 && parsed.submitted) {
    var sub = String(sheet.getRange(parseInt(parsed.row, 10), ci + 1, 1, 1).getValue() || '');
    if (sub && !submittedTimeMatches_(sub, parsed.submitted)) return '';
  }
  return String(meta.submissionId).trim();
}
/**
 * 刪除一筆檢查紀錄（只有帳號代碼 999）。伺服器端重新檢查工作階段，不信任前端。
 * 成功 {ok:true, deleted:true, mode, checkType, reportKey, submissionId}；沒有權限 FORBIDDEN；Mac 還沒有刪除端點 AUDIT_DELETE_NOT_AVAILABLE（什麼都沒刪）。
 */
function deleteAuditRecord(token, reportKey, checkType) {
  var session = loadSession_(token);
  if (!session) return fail_('NO_SESSION');
  if (!mayDeleteAuditRecordV98_(session)) return fail_('FORBIDDEN', '沒有權限：只有帳號代碼 999（老闆）可以刪除稽核紀錄');
  var kind = auditDeleteKindV98_(checkType);
  if (!kind) return fail_('DELETE_BAD_TYPE', '無效的檢查類型');
  var parsed = parseAuditReportKey_(reportKey);
  if (!parsed) return fail_('DELETE_BAD_KEY', '無效的報告編號');
  var sid;
  try { sid = auditDeleteResolveSidV98_(kind, parsed); } catch (e) { return fail_('DAILY_DB_READ_UNAVAILABLE'); }
  if (!sid) return fail_('DELETE_NOT_FOUND', '找不到這筆紀錄（可能已經被刪除），沒有刪除任何資料');
  var r = dailyMacCall_(AUDIT_DELETE_PATH_V98_, { check_type: (kind === PRE_OPEN_CHECK_TYPE ? PRE_OPEN_MAC_CHECK_TYPE : kind), submission_id: sid, deleted_by: String(session.account_id || ''), mode: 'soft', app_version: APP_VERSION });
  if (!r.ok) {
    if (r.http === 404 || r.http === 405) return fail_('AUDIT_DELETE_NOT_AVAILABLE', '刪除功能還沒啟用（Mac 端尚未新增刪除功能），這筆沒有被刪除');
    return fail_('DAILY_DB_UNAVAILABLE');
  }
  dailyPgInvalidate_();
  auditMergedInvalidate_();
  return { ok: true, deleted: true, mode: String((r.body && r.body.mode) || 'soft'), checkType: kind, reportKey: parsed.reportKey, submissionId: sid };
}
// ===================== end v98 =====================

// ===== v105（Todd 12/10 11:15 PM CST 親自同意）：稽核照片上 Todd 口述的稽核標準 → Mac /standards/note_write（audit_standard_notes） =====
// 只有 owner 可以存（前端只給 owner 看到麥克風；這裡再檢查一次）。網址／token 與本檔其他 Mac 功能相同（dailyMacCall_ → xlbMacConfig_）。
// 不改任何既有功能；不呼叫任何 */audit_write；記錄不含 token、不含內容。
var STDNOTE_PATH_V105 = '/standards/note_write';
var STDNOTE_MAX_CHARS_V105 = 4000;
/** 前端的檢查類型（data-photo-check-type）→ audit_standard_notes.check_type（Mac CHECK 約束的 4 個值）。 */
var STDNOTE_TYPE_MAP_V105 = {
  pre_open: 'pre_opening', pre_opening: 'pre_opening',
  morning: 'opening', opening: 'opening',
  xlb_night: 'xlb_night',
  inner_kitchen_night: 'inner_kitchen', inner_kitchen: 'inner_kitchen'
};

function stdnoteText_(v, max) {
  return String(v == null ? '' : v).replace(/\r\n?/g, '\n').replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/g, '').trim().slice(0, max);
}

/** 0–100 分；空白 → null；不合法 → undefined。 */
function stdnoteScore_(v) {
  if (v === null || v === undefined || (typeof v === 'string' && v.trim() === '')) return null;
  if (typeof v === 'boolean') return undefined;
  var x = Number(typeof v === 'string' ? v.trim() : v);
  if (!isFinite(x) || x < 0 || x > 100) return undefined;
  return Math.round(x * 100) / 100;
}

/** AI 當時的分數換成 0–100：有滿分就換成百分比；本來就在 0–100 也可直接用。不合法 → null。 */
function stdnoteAiScore_(n) {
  var direct = stdnoteScore_(n.ai_score_at_time);
  if (direct !== undefined && direct !== null) return direct;
  var raw = Number(n.ai_score), max = Number(n.ai_max_score);
  if (n.ai_score === null || n.ai_score === undefined || n.ai_score === '' || !isFinite(raw)) return null;
  if (isFinite(max) && max > 0) {
    var pct = Math.round(raw / max * 1000) / 10;
    return pct >= 0 && pct <= 100 ? pct : null;
  }
  return raw >= 0 && raw <= 100 ? Math.round(raw * 100) / 100 : null;
}

function stdnoteLang_(v) {
  var s = String(v || '').trim();
  var map = { zh: 'zh-TW', en: 'en-US', es: 'es-US' };
  if (map[s.toLowerCase()]) return map[s.toLowerCase()];
  return /^[A-Za-z]{2,3}(-[A-Za-z0-9]{2,8})?$/.test(s) ? s : 'zh-TW';
}

/** 前端傳來的 note 物件 → Mac /standards/note_write 的 payload。回 {ok:true, body} 或 {ok:false, code}。 */
function stdnoteBuildPayload_(n, session) {
  if (!n || typeof n !== 'object' || Object.prototype.toString.call(n) === '[object Array]') return { ok: false, code: 'STDNOTE_TRANSCRIPT_REQUIRED' };
  var rawTr = String(n.transcript == null ? '' : n.transcript).replace(/\r\n?/g, '\n').trim();
  if (!rawTr) return { ok: false, code: 'STDNOTE_TRANSCRIPT_REQUIRED' };
  if (rawTr.length > STDNOTE_MAX_CHARS_V105) return { ok: false, code: 'STDNOTE_TOO_LONG' };
  var transcript = stdnoteText_(rawTr, STDNOTE_MAX_CHARS_V105);
  if (!transcript) return { ok: false, code: 'STDNOTE_TRANSCRIPT_REQUIRED' };
  var ct = STDNOTE_TYPE_MAP_V105[String(n.check_type || '').trim().toLowerCase()] || '';
  if (!ct) return { ok: false, code: 'STDNOTE_BAD_CHECK_TYPE' };
  var storeObj = findStore_(String(n.store_id || '').trim().toLowerCase()) || findStore_(punchStoreId_(n.store_id)) || findStore_(punchStoreId_(n.store));
  if (!storeObj) return { ok: false, code: 'STDNOTE_STORE_REQUIRED' };
  var itemCode = stdnoteText_(n.item_code, 120), item = stdnoteText_(n.item, 200);
  if (!itemCode && !item) return { ok: false, code: 'STDNOTE_ITEM_REQUIRED' };
  var todd = stdnoteScore_(n.todd_score);
  if (todd === undefined) return { ok: false, code: 'STDNOTE_BAD_SCORE' };
  var sub = stdnoteText_(n.submission_id, 120);
  if (sub && !/^[A-Za-z0-9_.:-]{3,120}$/.test(sub)) sub = '';   // Mac 只收這個格式；不合格就不帶（筆記照存）
  var url = stdnoteText_(n.photo_url, 1000);
  if (!/^https:\/\/[^\s]+$/i.test(url)) url = '';   // 不送 data: 或其他網址
  var aiRawText = (n.ai_score === null || n.ai_score === undefined || n.ai_score === '') ? '' : String(n.ai_score) + (n.ai_max_score ? '/' + String(n.ai_max_score) : '');
  var by = session ? String(session.account_id || session.display_name || '').slice(0, 60) : '';
  var note = ['daily-check ' + APP_VERSION, by ? 'by ' + by : '', aiRawText ? 'ai_raw ' + aiRawText.slice(0, 40) : ''].filter(function (x) { return !!x; }).join('; ');
  return { ok: true, body: {
    store_id: storeObj.id, store: storeObj.shortName, check_type: ct, item_code: itemCode, item: item,
    submission_id: sub, photo_field: stdnoteText_(n.photo_field, 120), photo_url: url,
    ai_score_at_time: stdnoteAiScore_(n), todd_score: todd, transcript: transcript, lang: stdnoteLang_(n.lang),
    note: note.slice(0, 1000)
  } };
}

/** v105：Todd（owner）在稽核照片上口述的稽核標準存到 Mac。回 {ok:true, noteId, createdAt} 或 fail_。 */
function saveAuditStandardNote(token, note) {
  try {
    var session = loadSession_(token);
    if (!session) return fail_('NO_SESSION');
    if (sessionRoleV54_(session) !== 'owner') return fail_('STDNOTE_FORBIDDEN');
    var built = stdnoteBuildPayload_(note, session);
    if (!built.ok) return fail_(built.code);
    var r = dailyMacCall_(STDNOTE_PATH_V105, built.body);
    if (!r.ok) {
      if (r.code === 'DAILY_DB_NOT_CONFIGURED') return fail_('STDNOTE_DB_UNAVAILABLE');
      return fail_(r.code === 'DAILY_BAD_REQUEST' ? 'STDNOTE_BAD_REQUEST' : 'STDNOTE_DB_UNAVAILABLE');
    }
    var b = r.body || {};
    return { ok: true, noteId: String(b.note_id || ''), createdAt: String(b.created_at_ct || ''), checkType: built.body.check_type, storeId: built.body.store_id };
  } catch (err) {
    Logger.log('saveAuditStandardNote error: %s', meetingMacRedact_(errMsg_(err)).slice(0, 120));
    return fail_('STDNOTE_DB_UNAVAILABLE');
  }
}
// ===== end v105 =====

// ===== v108：讀取這張照片以前存的稽核標準筆記（只有 owner；唯讀，Mac /standards/note_list）。不改 server.py；Mac 只依 store_id／check_type／submission_id 篩選，照片（photo_field／photo_url／item）在這裡再比對。
var STDNOTE_LIST_PATH_V108 = '/standards/note_list';
function stdnoteAuthor_(note) {
  var m = /(?:^|;\s*)by\s+([^;]+)/.exec(String(note || ''));
  return m ? m[1].trim().slice(0, 60) : '';
}
function stdnoteSamePhoto_(row, q) {
  var rf = stdnoteText_(row.photo_field, 120), qf = stdnoteText_(q.photo_field, 120);
  if (rf && qf) return rf === qf;
  var ru = stdnoteText_(row.photo_url, 1000), qu = stdnoteText_(q.photo_url, 1000);
  if (ru && qu) return ru === qu;
  var rc = stdnoteText_(row.item_code, 120), qc = stdnoteText_(q.item_code, 120);
  if (rc && qc) return rc === qc;
  return stdnoteText_(row.item, 200) === stdnoteText_(q.item, 200) && !!stdnoteText_(q.item, 200);
}
/** q: {store, store_id, check_type, submission_id, photo_field, photo_url, item_code, item} → {ok:true, notes:[{text, createdAt, author, applied}]} 新的在前。 */
function listAuditStandardNotes(token, q) {
  try {
    var session = loadSession_(token);
    if (!session) return fail_('NO_SESSION');
    if (sessionRoleV54_(session) !== 'owner') return fail_('STDNOTE_FORBIDDEN');
    if (!q || typeof q !== 'object') return fail_('STDNOTE_BAD_REQUEST');
    var ct = STDNOTE_TYPE_MAP_V105[String(q.check_type || '').trim().toLowerCase()] || '';
    if (!ct) return fail_('STDNOTE_BAD_CHECK_TYPE');
    var body = { check_type: ct, limit: 500 };
    var storeObj = findStore_(String(q.store_id || '').trim().toLowerCase()) || findStore_(punchStoreId_(q.store_id)) || findStore_(punchStoreId_(q.store));
    if (storeObj) body.store_id = storeObj.id;
    var sub = stdnoteText_(q.submission_id, 120);
    if (sub && /^[A-Za-z0-9_.:-]{3,120}$/.test(sub)) body.submission_id = sub;
    var r = dailyMacCall_(STDNOTE_LIST_PATH_V108, body);
    if (!r.ok) return fail_(r.code === 'DAILY_BAD_REQUEST' ? 'STDNOTE_BAD_REQUEST' : 'STDNOTE_DB_UNAVAILABLE');
    var rows = (r.body && r.body.rows) || [], out = [];
    for (var i = 0; i < rows.length; i++) {
      var row = rows[i] || {};
      if (!stdnoteSamePhoto_(row, q)) continue;
      out.push({ text: String(row.transcript || ''), createdAt: String(row.created_at_ct || ''), author: stdnoteAuthor_(row.note), applied: row.applied === true });
    }
    return { ok: true, notes: out, scanned: rows.length };
  } catch (err) {
    Logger.log('listAuditStandardNotes error: %s', meetingMacRedact_(errMsg_(err)).slice(0, 120));
    return fail_('STDNOTE_DB_UNAVAILABLE');
  }
}
// ===== end v108 =====


// ===== v110（Todd 12/15 電話）：權限權重系統 =====
// 權重表（Mac 已建立，12/15 7:12 PM CST）：public.function_permissions(function_name text PK, page_code text UNIQUE, description text, weight int 0..999)；page_code 是 NULL 的舊列不採用。
//   page_code 是固定編號，永不重用、不重編；程式只比對 page_code，description 只是顯示文字，可任意修改。
//   Daily Check 整個 app＝002；頁面：
//   002-1 morning 前台早上例行檢查｜002-2 pre_open 開店前檢查｜002-3 evening 前台晚上例行檢查｜002-4 xlb_night 小籠包廚房夜間衛生檢查
//   002-5 inner_kitchen_night 內廚房衛生檢查｜002-6 restaurant_audit 餐館 Audit｜002-7 check_records 集合紀錄｜002-8 weekly_meeting 會議秘書
//   002-9 closing Totals Report｜002-10 server_tips 服務生小費查詢｜002-11 audit_results 稽核結果｜002-12 checkin 出勤系統｜002-13 dashboard 集合結果
//   只有主畫面頁面有列；子頁沿用所屬頁面的 weight（Todd 12/15 簡化）。集合結果分頁（週報檢視、每日比較、單店趨勢、三店比較）沿用 002-13，不另設列。
//   001 範圍是叫貨系統（Food Court Processor 編），這裡不建；收據掃描器編號待補，不列入。
// v110b：帳號的等級＝Mac dc_accounts.role_weight（登入時 /auth/lookup 帶回，存在 session.acctWeight）。程式裡不寫死數字。
//   role_weight 缺少或 NULL → 沿用 v109 FEATURE_ROLES_V54 角色名單，老闆 owner 一律允許。
//   不另外存 login_weight。
// 規則：role_weight >= 該頁 weight 才能用；老闆 owner 一律允許；不夠的頁整個隱藏（主畫面按鈕、分頁、入口），伺服器端點也拒絕（FORBIDDEN）。
//   權重表讀得到時，這條規則取代 FEATURE_ROLES_V54 的角色名單（伺服器與前端）。
// 002-8 會議秘書 = 0 → 所有能登入的角色都能用。
// 表上沒有的頁（沒有這個 page_code）一律視為 999：只有 owner（999）看得到。
// weight 還沒填（NULL）：和「不在表上」一樣視為 999（只有 owner）；002-8 未填視為 0。
// 整個 app 002：只有表上有 002 且 weight 有填時才檢查。
// 權重表讀不到（Mac 連不上、端點不存在、回傳沒有 page_code，例如 Mac 上目前仍是舊格式 function_name 的表）：
//   沿用原本 FEATURE_ROLES_V54 角色名單（和 v109 相同），會議秘書對所有已登入者開放。下一次 checkSession 會再試讀。
// 登入本身不變：LOGIN_ROLES_V54 照舊，員工 user 仍然不能登入。
// 登入時讀一次權重表，存進工作階段（session.permV110 = {loaded, w:{page_code: weight|null}}；帳號等級在 session.acctWeight）。
// v110 以前發出、還沒過期的工作階段沒有 permV110：checkSession 時補讀一次。
var PERM_MISSING_FUNCTION_WEIGHT_V110 = 999;
var PERM_MEETING_DEFAULT_WEIGHT_V110 = 0;
var PERM_PAGE_CODES_V110 = {
  app: '002',
  morning: '002-1', pre_open: '002-2', evening: '002-3', xlb_night: '002-4', inner_kitchen_night: '002-5',
  restaurant_audit: '002-6', check_records: '002-7', weekly_meeting: '002-8', closing: '002-9', server_tips: '002-10',
  audit_results: '002-11', checkin: '002-12', dashboard: '002-13',
  dash_weekly: '002-13', dash_daily: '002-13', dash_store: '002-13', dash_compare: '002-13',   // 子分頁沿用 002-13（Todd 12/15：只有主畫面頁面有列）
  xlb_recent: '002-4', meeting_records: '002-8'   // 頁內子功能跟著所在頁面（推論：Todd 未另給編號）
};
var PERM_ALL_FUNCTIONS_V110 = ['morning', 'pre_open', 'evening', 'restaurant_audit', 'xlb_night', 'inner_kitchen_night', 'check_records',
  'weekly_meeting', 'closing', 'server_tips', 'audit_results', 'checkin', 'dashboard', 'xlb_recent', 'meeting_records',
  'dash_weekly', 'dash_daily', 'dash_store', 'dash_compare'];

function permReadTableV110_() {
  try {
    var r = loginMacCall_('/perm/functions', {});
    if (!r || !r.ok || !r.body || !Array.isArray(r.body.functions)) return null;
    var w = {}, sawCode = false;
    r.body.functions.forEach(function (f) {
      if (!f || f.page_code === null || f.page_code === undefined || String(f.page_code).trim() === '') return;   // page_code 是 NULL 的舊列不算；只認 page_code
      sawCode = true;
      var code = String(f.page_code).trim();
      if (f.weight === null || f.weight === undefined || f.weight === '') { w[code] = null; return; }
      var n = Number(f.weight);
      w[code] = isFinite(n) ? n : null;
    });
    return sawCode ? { w: w } : null;

  } catch (e) { return null; }
}

function permAcctWeightV110_(v) {
  if (v === null || v === undefined || v === '') return null;
  var n = Number(v);
  return (isFinite(n) && n >= 0 && n <= 999) ? n : null;
}

function permAttachAtLoginV110_(session) {
  var t = permReadTableV110_();
  if (!t) { delete session.permV110; return; }
  session.permV110 = { loaded: true, w: t.w };
}

function permEnsureV110_(token, session) {
  if (!session || (session.permV110 && session.permV110.loaded)) return;
  var t = permReadTableV110_();
  if (!t) return;
  session.permV110 = { loaded: true, w: t.w };
  try {
    var cache = CacheService.getScriptCache();
    var key = sessionCacheKey_(token);
    var raw = cache.get(key);
    if (raw) { var st = JSON.parse(raw); st.permV110 = session.permV110; cache.put(key, JSON.stringify(st), sessionTtlV109_(st)); }
  } catch (e2) {}
}

// 權重判斷只在「權重表讀得到」且「帳號有 role_weight」時使用；否則走 v109 舊角色名單（老闆 owner 一律允許）。
function permLoadedV110_(session) {
  return !!(session && session.permV110 && session.permV110.loaded && typeof session.acctWeight === 'number');
}

function permRoleLevelV110_(session) {
  // v110b：等級＝登入時存進工作階段的 dc_accounts.role_weight。沒有 → -1。
  var role = sessionRoleV54_(session);
  if (!roleMayLoginV54_(role)) return -1;   // 員工 user 不能登入，也不給任何頁
  return (typeof session.acctWeight === 'number') ? session.acctWeight : -1;
}

function permIsMeetingV110_(id) { return id === 'weekly_meeting' || id === 'meeting_records'; }

function permLegacyAllowsV110_(session, id) {
  var role = sessionRoleV54_(session);
  if (id === 'dash_weekly' || id === 'dash_daily' || id === 'dash_store' || id === 'dash_compare') return featureAllowedV54_('dashboard', role);
  return featureAllowedV54_(id, role);
}

/** 權重表讀得到時的判斷。 */
function permCodeAllowsV110_(session, id) {
  if (!session) return false;
  if (sessionRoleV54_(session) === 'owner') return true;   // v110b：老闆一律允許
  var level = permRoleLevelV110_(session);
  if (level < 0) return false;
  var w = session.permV110.w || {};
  var code = PERM_PAGE_CODES_V110[id];
  var allowed;
  if (!code || !Object.prototype.hasOwnProperty.call(w, code)) {
    allowed = permIsMeetingV110_(id) ? (PERM_MEETING_DEFAULT_WEIGHT_V110 <= level) : (PERM_MISSING_FUNCTION_WEIGHT_V110 <= level);   // 不在表上 → 999
  } else if (w[code] === null) {
    // 未填（NULL）：和「不在表上」一樣視為 999（只有 owner）；002-8 會議秘書未填視為 0。純數字比較，不加角色判斷。
    allowed = permIsMeetingV110_(id) ? (PERM_MEETING_DEFAULT_WEIGHT_V110 <= level) : (PERM_MISSING_FUNCTION_WEIGHT_V110 <= level);
  } else {
    allowed = level >= Number(w[code]);
  }
  // v111（Todd 12/15 7:49 PM 電話）：後廚經理、後廚 supervisor 一律不能看奇數權重頁面
  if (allowed) {
    var roleV111 = sessionRoleV54_(session);
    if (roleV111 === 'bo_manager' || roleV111 === 'kitchen_supervisor') {
      var pageW_V111;   // 只看這一頁自己的有效權重（表上的值；不在表上或未填 → 和上面比對用的預設值相同）；不看 002 上層權重
      if (!code || !Object.prototype.hasOwnProperty.call(w, code) || w[code] === null) {
        pageW_V111 = permIsMeetingV110_(id) ? PERM_MEETING_DEFAULT_WEIGHT_V110 : PERM_MISSING_FUNCTION_WEIGHT_V110;
      } else {
        pageW_V111 = Number(w[code]);
      }
      if (isFinite(pageW_V111) && Math.floor(pageW_V111) === pageW_V111 && Math.abs(pageW_V111 % 2) === 1) allowed = false;
    }
  }
  if (!allowed) return false;
  if (!permIsMeetingV110_(id) && Object.prototype.hasOwnProperty.call(w, '002') && w['002'] !== null && level < Number(w['002'])) return false;
  return true;
}

function permWeightAllowsV110_(session, id) {
  if (!session) return false;
  if (!permLoadedV110_(session)) return permLegacyAllowsV110_(session, id);
  return permCodeAllowsV110_(session, id);
}

/** 會議秘書：不看角色名單，只看權重；表讀不到 → 所有已登入者可用。 */
function permMeetingAllowedV110_(session, id) {
  if (!session) return false;
  if (!roleMayLoginV54_(sessionRoleV54_(session))) return false;
  if (!permLoadedV110_(session)) return true;
  return permCodeAllowsV110_(session, id || 'weekly_meeting');
}

/** 表讀不到時：原本角色名單，另加會議秘書（所有已登入角色）。 */
function permFilterHomeItemsV110_(session, items) {
  if (!session) return [];
  var out = (items || []).filter(function (id) { return id !== 'weekly_meeting'; });
  if (permMeetingAllowedV110_(session, 'weekly_meeting')) {
    var idx = HOME_MENU_ITEMS.indexOf('weekly_meeting');
    var pos = 0;
    for (var i = 0; i < out.length; i++) if (HOME_MENU_ITEMS.indexOf(out[i]) < idx) pos = i + 1;
    out.splice(pos, 0, 'weekly_meeting');
  }
  return out;
}

/** 表讀得到時：主畫面只看權重。 */
function permHomeItemsV110_(session) {
  var out = [];
  for (var i = 0; i < HOME_MENU_ITEMS.length; i++) {
    var id = HOME_MENU_ITEMS[i];
    if (id === 'weekly_meeting' ? permMeetingAllowedV110_(session, id) : permCodeAllowsV110_(session, id)) out.push(id);
  }
  return out;
}

/** 給前端的可用功能清單（含頁內子功能與集合結果分頁）；表讀不到 → null（前端沿用角色）。 */
function permAllowedListV110_(session) {
  if (!permLoadedV110_(session)) return null;
  return PERM_ALL_FUNCTIONS_V110.filter(function (id) {
    if (permIsMeetingV110_(id)) return permMeetingAllowedV110_(session, id);
    return permCodeAllowsV110_(session, id);
  });
}

function permDenyDashViewV110_(gate, viewId) {
  if (gate && !gate.forbidden && permLoadedV110_(gate) && !permCodeAllowsV110_(gate, viewId)) return fail_('FORBIDDEN', '無權使用此功能');
  return null;
}
// ===== end v110 =====
