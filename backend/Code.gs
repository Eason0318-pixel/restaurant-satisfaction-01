/**
 * 餐廳評分簿・後端（多餐廳版）
 * 貼在「綁定試算表」的 Apps Script（試算表 → 擴充功能 → Apps Script）。
 * 會自動建立五張工作表：restaurants（餐廳）、items（品項）、votes（評分與備註）、members（留言身分）、
 * places（「找餐廳」的餐廳資料；第一次由網頁自動把 places.json 匯入，之後詳情頁的修改直接寫在這裡）。
 * 舊版沒有餐廳欄位的品項，會自動歸入「茶六」。
 */

var DEFAULT_RID = "r_chaliu";
var DEFAULT_RNAME = "茶六";

var HEADERS = {
  restaurants: ["id", "name", "createdAt"],
  items: ["id", "name", "createdAt", "restaurantId"],
  votes: ["itemId", "member", "rating", "note", "updatedAt"],
  members: ["name"],
  // key＝「店名|縣市」；tags、picks 用「、」隔開；post1、post2 是原貼文網址（只收 https）；createdAt 越大越新；addedBy＝新增者身分名稱
  places: ["key", "name", "county", "district", "tags", "map", "rating", "ratingDate", "hours", "closed", "price", "address", "feature", "picks", "post1", "post2", "createdAt", "addedBy"],
  // 網頁「通知」：at＝時間（毫秒）；col＝1 新增/編輯、2 異常/刪除；tab＝find 找餐廳／review 寫評價；
  // msg＝內容；ref＝點下去要去哪（找餐廳＝店家 key「店名|縣市」，寫評價＝餐廳 id）。只留最近 NOTICE_KEEP 筆
  notices: ["at", "col", "tab", "msg", "ref"],
  // Google 帳號與固定留言身分組的綁定（只存 sub 與身分名稱，不存 email；shareOut/shareIn＝all 或 self）
  accounts: ["sub", "member", "updatedAt", "shareOut", "shareIn"]
};
// 這些欄位一律當純文字，避免有人輸入「=...」被當成公式執行
var TEXT_COLS = { restaurants: [1, 2], items: [1, 2, 4], votes: [1, 2, 3, 4], members: [1], places: [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 18], notices: [1, 2, 3, 4, 5], accounts: [1, 2, 4, 5] };
var NOTICE_KEEP = 200;
var RATINGS = ["超好吃", "好吃", "普通", "有點雷"];
var LIMIT = { restaurants: 30, items: 500, members: 30, votes: 8000, places: 600, accounts: 50 };
// 詳情頁允許修改的欄位與它在 places 工作表的第幾欄（其他欄位一律拒絕）
// （tags、post1、post2 不在詳情頁的編輯鈕裡，只給搬家程式整批寫入）
var PLACE_FIELDS = { tags: 5, rating: 7, ratingDate: 8, hours: 9, closed: 10, price: 11, address: 12, feature: 13, picks: 14, post1: 15, post2: 16 };
var BAD_NAMES = ["__proto__", "constructor", "prototype"];

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function textFormat_(sh, name) {
  TEXT_COLS[name].forEach(function (c) {
    sh.getRange(1, c, sh.getMaxRows(), 1).setNumberFormat("@");
  });
}

function sh_(name) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(HEADERS[name]);
    sh.setFrozenRows(1);
    textFormat_(sh, name);
    if (name === "restaurants") sh.appendRow([DEFAULT_RID, DEFAULT_RNAME, Date.now()]);
  } else if (sh.getLastColumn() < HEADERS[name].length) {
    // 舊版工作表少了新欄位：補上標題
    sh.getRange(1, 1, 1, HEADERS[name].length).setValues([HEADERS[name]]);
    textFormat_(sh, name);
  }
  return sh;
}

function rows_(name) {
  var sh = sh_(name);
  var n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, HEADERS[name].length).getValues();
}

function effRid_(row) {
  return String(row[3] || "") || DEFAULT_RID;
}

function state_() {
  var restaurants = rows_("restaurants")
    .filter(function (r) { return r[0]; })
    .map(function (r) { return { id: String(r[0]), name: String(r[1]) }; });
  var items = rows_("items")
    .filter(function (r) { return r[0]; })
    .map(function (r) { return { id: String(r[0]), name: String(r[1]), at: Number(r[2]) || 0, rid: effRid_(r) }; });
  var votes = rows_("votes")
    .filter(function (r) { return r[0] && r[1]; })
    .map(function (r) {
      return { itemId: String(r[0]), member: String(r[1]), r: String(r[2] || ""), n: String(r[3] || ""), t: Number(r[4]) || 0 };
    });
  var members = rows_("members").map(function (r) { return String(r[0]); }).filter(Boolean);
  var places = rows_("places")
    .filter(function (r) { return r[0] && r[1]; })
    .map(function (r, i) { var p = placeObj_(r); p.i = i; return p; })
    .sort(function (a, b) { return (b.at - a.at) || (a.i - b.i); })
    .map(function (p) { delete p.i; delete p.at; return p; });
  var notices = rows_("notices")
    .filter(function (r) { return r[0] && r[3]; })
    .map(function (r) { return { at: Number(r[0]) || 0, col: Number(r[1]) === 2 ? 2 : 1, tab: String(r[2]) === "find" ? "find" : "review", msg: String(r[3]), ref: String(r[4] || "") }; })
    .sort(function (a, b) { return b.at - a.at; })
    .slice(0, 60);
  var accounts = {}, prefs = {}, privateMembers = [];
  rows_("accounts").forEach(function (r) {
    var sub = String(r[0] || "").trim(), mem = String(r[1] || "").trim();
    if (!sub || BAD_NAMES.indexOf(sub) >= 0) return;
    var so = String(r[3] || "") === "self" ? "self" : "all";
    var si = String(r[4] || "") === "self" ? "self" : "all";
    prefs[sub] = { shareOut: so, shareIn: si };
    if (mem && BAD_NAMES.indexOf(mem) < 0) {
      accounts[sub] = mem;
      if (so === "self" && privateMembers.indexOf(mem) < 0) privateMembers.push(mem);
    }
  });
  return { restaurants: restaurants, items: items, votes: votes, members: members, places: places, notices: notices, accounts: accounts, prefs: prefs, privateMembers: privateMembers };
}

// 記一則通知（呼叫端要已經拿著鎖）；寫不進去也不要影響原本的操作
function log_(col, tab, msg, ref) {
  try {
    var sh = sh_("notices");
    var row = sh.getLastRow() + 1;
    if (row > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 1);
    sh.getRange(row, 1, 1, 5).setValues([[String(Date.now()), String(col), tab, String(msg).slice(0, 400), String(ref || "").slice(0, 100)]]);
    var extra = sh.getLastRow() - 1 - NOTICE_KEEP;
    if (extra > 0) sh.deleteRows(2, extra); // 最舊的在最上面
  } catch (_) {}
}
function restName_(rid) {
  var rows = rows_("restaurants");
  for (var i = 0; i < rows.length; i++) if (String(rows[i][0]) === rid) return String(rows[i][1]);
  return "餐廳";
}
var PLACE_LABEL = { rating: "Google 星數", hours: "營業時間", closed: "公休日", price: "價位區間", address: "地址", feature: "特色", picks: "推薦餐點", tags: "種類" };

function placeObj_(r) {
  function s(i) { return String(r[i] == null ? "" : r[i]); }
  function list(i) { return s(i) ? s(i).split("、").filter(Boolean) : []; }
  return {
    name: s(1), county: s(2), district: s(3), tags: list(4), map: s(5),
    rating: Number(s(6)) || 0, ratingDate: s(7), hours: s(8), closed: s(9), price: s(10),
    address: s(11), feature: s(12), picks: list(13),
    posts: [s(14), s(15)].filter(function (u) { return /^https:\/\//.test(u); }),
    at: Number(r[16]) || 0,
    addedBy: s(17)
  };
}

function validName_(s, max) {
  s = String(s == null ? "" : s).trim();
  if (!s || s.length > max) return "";
  if (BAD_NAMES.indexOf(s) >= 0) return "";
  return s;
}
function validId_(id) {
  id = String(id || "");
  if (!/^[A-Za-z0-9_-]{1,40}$/.test(id)) throw new Error("代碼不正確");
  return id;
}
function newId_(prefix) {
  return prefix + Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
}

/* ---------- 餐廳 ---------- */
function findRestaurantRow_(id) {
  var rows = rows_("restaurants");
  for (var i = 0; i < rows.length; i++) if (String(rows[i][0]) === id) return i + 2;
  return 0;
}
function findRestaurantIdByName_(name) {
  var key = name.toLowerCase();
  var rows = rows_("restaurants");
  for (var i = 0; i < rows.length; i++) if (String(rows[i][1]).trim().toLowerCase() === key) return String(rows[i][0]);
  return "";
}

function addRestaurant_(id, name) {
  id = validId_(id);
  name = validName_(name, 20);
  if (!name) throw new Error("餐廳名稱不正確");
  if (findRestaurantRow_(id) || findRestaurantIdByName_(name)) return;
  if (rows_("restaurants").length >= LIMIT.restaurants) throw new Error("餐廳數量已達上限");
  sh_("restaurants").appendRow([id, name, Date.now()]);
  log_(1, "review", "新增了一間餐廳「" + name + "」", id);
}

function renameRestaurant_(id, name) {
  id = validId_(id);
  name = validName_(name, 20);
  if (!name) throw new Error("餐廳名稱不正確");
  var row = findRestaurantRow_(id);
  if (!row) throw new Error("找不到這間餐廳");
  var other = findRestaurantIdByName_(name);
  if (other && other !== id) throw new Error("已經有同名的餐廳");
  var old = String(sh_("restaurants").getRange(row, 2).getValue());
  sh_("restaurants").getRange(row, 2).setValue(name);
  if (old !== name) log_(1, "review", "餐廳「" + old + "」改名為「" + name + "」", id);
}

function delRestaurant_(id) {
  id = validId_(id);
  var rrows = rows_("restaurants");
  if (rrows.length <= 1) throw new Error("至少要保留一間餐廳");
  var row = findRestaurantRow_(id);
  if (!row) return;
  var rname = restName_(id);
  var is = sh_("items");
  var irows = rows_("items");
  var gone = {};
  for (var i = irows.length - 1; i >= 0; i--) {
    if (effRid_(irows[i]) === id) {
      gone[String(irows[i][0])] = true;
      is.deleteRow(i + 2);
    }
  }
  var vs = sh_("votes");
  var vrows = rows_("votes");
  for (var j = vrows.length - 1; j >= 0; j--) {
    if (gone[String(vrows[j][0])]) vs.deleteRow(j + 2);
  }
  sh_("restaurants").deleteRow(row);
  log_(2, "review", "刪除了餐廳「" + rname + "」（連同它的品項與評價）", "");
}

/* ---------- 品項與評分 ---------- */
function findItemRow_(id) {
  var rows = rows_("items");
  for (var i = 0; i < rows.length; i++) if (String(rows[i][0]) === id) return i + 2;
  return 0;
}
function findItemIdByName_(name, rid) {
  var key = name.toLowerCase();
  var rows = rows_("items");
  for (var i = 0; i < rows.length; i++) {
    if (effRid_(rows[i]) === rid && String(rows[i][1]).trim().toLowerCase() === key) return String(rows[i][0]);
  }
  return "";
}
function findVoteRow_(itemId, member) {
  var rows = rows_("votes");
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][0]) === itemId && String(rows[i][1]) === member) return i + 2;
  }
  return 0;
}

function ensureMember_(name) {
  var rows = rows_("members");
  for (var i = 0; i < rows.length; i++) if (String(rows[i][0]) === name) return;
  if (rows.length >= LIMIT.members) throw new Error("身分數量已達上限");
  sh_("members").appendRow([name]);
}

function setAccount_(sub, member) {
  sub = String(sub || "").trim();
  if (!/^[A-Za-z0-9._-]{4,64}$/.test(sub) || BAD_NAMES.indexOf(sub) >= 0) throw new Error("帳號識別碼不正確");
  member = member ? validName_(member, 12) : "";
  if (member) ensureMember_(member);
  var sh = sh_("accounts");
  var rows = rows_("accounts");
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][0]) === sub) {
      if (member) {
        var so = String(rows[i][3] || "") === "self" ? "self" : "all";
        var si = String(rows[i][4] || "") === "self" ? "self" : "all";
        sh.getRange(i + 2, 1, 1, 5).setValues([[sub, member, Date.now(), so, si]]);
      } else {
        sh.deleteRow(i + 2);
      }
      return;
    }
  }
  if (!member) return;
  if (rows.length >= LIMIT.accounts) throw new Error("帳號數量已達上限");
  sh.appendRow([sub, member, Date.now(), "all", "all"]);
}

function setSharePrefs_(sub, shareOut, shareIn) {
  sub = String(sub || "").trim();
  if (!/^[A-Za-z0-9._-]{4,64}$/.test(sub) || BAD_NAMES.indexOf(sub) >= 0) throw new Error("帳號識別碼不正確");
  var so = shareOut === "self" ? "self" : "all";
  var si = shareIn === "self" ? "self" : "all";
  var sh = sh_("accounts");
  var rows = rows_("accounts");
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][0]) === sub) {
      sh.getRange(i + 2, 3, 1, 3).setValues([[Date.now(), so, si]]);
      return;
    }
  }
  if (rows.length >= LIMIT.accounts) throw new Error("帳號數量已達上限");
  sh.appendRow([sub, "", Date.now(), so, si]);
}

function addItem_(id, name, rid) {
  id = validId_(id);
  name = validName_(name, 40);
  if (!name) throw new Error("品項名稱不正確");
  rid = rid ? String(rid) : DEFAULT_RID;
  if (!findRestaurantRow_(rid)) throw new Error("找不到這間餐廳");
  if (findItemRow_(id) || findItemIdByName_(name, rid)) return;
  if (rows_("items").length >= LIMIT.items) throw new Error("品項數量已達上限");
  sh_("items").appendRow([id, name, Date.now(), rid]);
  log_(1, "review", "在「" + restName_(rid) + "」新增了品項「" + name + "」", rid);
}

function delItem_(id) {
  id = String(id || "");
  var row = findItemRow_(id);
  if (row) {
    var irow = sh_("items").getRange(row, 1, 1, 4).getValues()[0];
    log_(2, "review", "在「" + restName_(effRid_(irow)) + "」刪除了品項「" + irow[1] + "」", effRid_(irow));
    sh_("items").deleteRow(row);
  }
  var vs = sh_("votes");
  var rows = rows_("votes");
  for (var i = rows.length - 1; i >= 0; i--) {
    if (String(rows[i][0]) === id) vs.deleteRow(i + 2);
  }
}

function setVote_(itemId, member, r, n, t) {
  itemId = String(itemId || "");
  var itemRow = findItemRow_(itemId);
  if (!itemRow) return;
  member = validName_(member, 12);
  if (!member) throw new Error("身分名稱不正確");
  r = RATINGS.indexOf(r) >= 0 ? r : "";
  n = String(n == null ? "" : n).slice(0, 300);
  t = Number(t) || Date.now();
  ensureMember_(member);
  var sh = sh_("votes");
  var row = findVoteRow_(itemId, member);
  var irow = sh_("items").getRange(itemRow, 1, 1, 4).getValues()[0], rid = effRid_(irow);
  var where = "在「" + restName_(rid) + "」的「" + irow[1] + "」";
  var oldR = "", oldN = "";
  if (row) { var ov = sh.getRange(row, 3, 1, 2).getValues()[0]; oldR = String(ov[0] || ""); oldN = String(ov[1] || ""); }
  if (!r && !n) {
    if (row) { sh.deleteRow(row); log_(2, "review", member + " " + where + "移除了評價與備註", rid); }
    return;
  }
  if (r && r !== oldR) log_(1, "review", member + " 已" + where + "留下一則評價：" + r, rid);
  if (n !== oldN) {
    if (n) log_(1, "review", member + " 已" + where + (oldN ? "修改了備註" : "新增了一則備註"), rid);
    else log_(2, "review", member + " 刪除了" + where + "的備註", rid);
  }
  var vals = [itemId, member, r, n, t];
  if (row) {
    sh.getRange(row, 1, 1, 5).setValues([vals]);
  } else {
    if (rows_("votes").length >= LIMIT.votes) throw new Error("評分筆數已達上限");
    sh.appendRow(vals);
  }
}

/* ---------- 找餐廳：詳情頁修改單一欄位（key＝「店名|縣市」，空字串代表清空） ---------- */
function placeValue_(field, value) {
  if (!Object.prototype.hasOwnProperty.call(PLACE_FIELDS, field)) throw new Error("這個欄位不能修改");
  value = String(value == null ? "" : value).trim().slice(0, 500);
  if (field === "rating" && value !== "" && !(Number(value) >= 0 && Number(value) <= 5)) throw new Error("星數要在 0 到 5 之間");
  if (field === "ratingDate" && value !== "" && !/^\d{4}-\d{2}-\d{2}$/.test(value)) throw new Error("日期格式不正確");
  if ((field === "post1" || field === "post2") && value !== "" && !/^https:\/\//.test(value)) throw new Error("貼文網址要以 https 開頭");
  return value;
}

// 一次改很多間店的多個欄位（給搬家程式用）：list 是 [{ key:"店名|縣市", fields:{ 欄位:值 } }]，一次最多 100 間
function setPlaces_(list) {
  if (!Array.isArray(list)) throw new Error("資料格式不正確");
  var rows = rows_("places");
  var at = {};
  rows.forEach(function (r, i) { at[String(r[0])] = i; });
  var changed = false;
  list.slice(0, 100).forEach(function (x) {
    if (!x || typeof x !== "object" || !x.fields || typeof x.fields !== "object") return;
    var i = at[String(x.key)];
    if (i === undefined) return;
    Object.keys(x.fields).forEach(function (f) {
      var v = placeValue_(f, x.fields[f]);
      rows[i][PLACE_FIELDS[f] - 1] = v;
      changed = true;
    });
  });
  if (changed) sh_("places").getRange(2, 1, rows.length, HEADERS.places.length).setValues(rows);
}

// 改店名：店名與代碼（店名|縣市）一起改；新代碼若已被別間店使用就拒絕
function renamePlace_(key, value) {
  var name = validName_(value, 60);
  if (!name) throw new Error("店名不正確");
  var rows = rows_("places"), at = -1;
  rows.forEach(function (r, i) { if (String(r[0]) === key) at = i; });
  if (at < 0) throw new Error("找不到這間店");
  var newKey = name + "|" + String(rows[at][2] || "");
  if (newKey === key) return;
  rows.forEach(function (r, i) { if (i !== at && String(r[0]) === newKey) throw new Error("已經有同名的店了"); });
  var old = String(rows[at][1]);
  sh_("places").getRange(at + 2, 1, 1, 2).setValues([[newKey, name]]);
  log_(1, "find", "店名「" + old + "」改成了「" + name + "」", newKey);
}

function setPlace_(key, field, value) {
  key = String(key == null ? "" : key).trim();
  if (!key || key.length > 80 || key.indexOf("|") < 0) throw new Error("店家代碼不正確");
  field = String(field || "");
  if (field === "name") { renamePlace_(key, value); return; }
  value = placeValue_(field, value);
  var rows = rows_("places");
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][0]) === key) {
      var oldV = String(rows[i][PLACE_FIELDS[field] - 1] || "");
      sh_("places").getRange(i + 2, PLACE_FIELDS[field]).setValue(value);
      var label = PLACE_LABEL[field];
      if (label && oldV !== value) {
        if (value) log_(1, "find", "「" + rows[i][1] + "」" + (oldV ? "更新了" : "新增了") + label, key);
        else log_(2, "find", "「" + rows[i][1] + "」的" + label + "被清空了", key);
      }
      return;
    }
  }
  throw new Error("找不到這間店");
}

// 把 places.json 的店家匯入 places 工作表（已存在的店不會被覆蓋，所以重複匯入也安全；一次最多 60 間）
function importPlaces_(list) {
  if (!Array.isArray(list)) throw new Error("資料格式不正確");
  var sh = sh_("places");
  var have = {};
  var rows = rows_("places");
  rows.forEach(function (r) { have[String(r[0])] = true; });
  function txt(v, max) { return String(v == null ? "" : v).trim().slice(0, max); }
  function joined(a, max) {
    return (Array.isArray(a) ? a : []).map(function (t) { return txt(t, 40).replace(/、/g, "，"); }).filter(Boolean).join("、").slice(0, max);
  }
  var add = [];
  list.slice(0, 60).forEach(function (x) {
    if (!x || typeof x !== "object") return;
    var name = validName_(x.name, 60);
    if (!name) return;
    var county = txt(x.county, 12);
    var key = name + "|" + county;
    if (have[key]) return;
    have[key] = true;
    var rating = Number(x.rating) >= 0 && Number(x.rating) <= 5 ? String(Number(x.rating) || "") : "";
    var date = /^\d{4}-\d{2}-\d{2}$/.test(String(x.ratingDate || "")) ? String(x.ratingDate) : "";
    var posts = (Array.isArray(x.posts) ? x.posts : []).map(function (u) { return txt(u, 300); })
      .filter(function (u) { return /^https:\/\//.test(u); });
    add.push([key, name, county, txt(x.district, 20), joined(x.tags, 200), txt(x.map, 300), rating, date,
      txt(x.hours, 500), txt(x.closed, 500), txt(x.price, 500), txt(x.address, 500), txt(x.feature, 500), joined(x.picks, 500),
      posts[0] || "", posts[1] || "", Number(x.at) || Date.now(), validName_(x.addedBy, 12) || ""]);
  });
  if (!add.length) return;
  if (rows.length + add.length > LIMIT.places) throw new Error("店家數量已達上限");
  var first = sh.getLastRow() + 1, last = first + add.length - 1;
  if (last > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), last - sh.getMaxRows());
  sh.getRange(first, 1, add.length, HEADERS.places.length).setValues(add);
}

// 第一次連線時，把手機裡原本的資料合併上來
// （同名餐廳、同名品項合併；同一人同一品項以較新的為準）
function import_(restaurants, items) {
  function ridByName(rname) {
    rname = validName_(rname, 20);
    if (!rname) return DEFAULT_RID;
    var rid = findRestaurantIdByName_(rname);
    if (!rid) {
      rid = newId_("r");
      addRestaurant_(rid, rname);
    }
    return rid;
  }
  (Array.isArray(restaurants) ? restaurants : []).slice(0, 30).forEach(function (x) {
    ridByName(x && x.name);
  });
  if (!Array.isArray(items)) return;
  items.slice(0, 200).forEach(function (x) {
    var name = validName_(x && x.name, 40);
    if (!name) return;
    var rid = x.restaurant ? ridByName(x.restaurant) : DEFAULT_RID;
    if (!findRestaurantRow_(rid)) return;
    var id = findItemIdByName_(name, rid);
    if (!id) {
      id = newId_("i");
      addItem_(id, name, rid);
    }
    var v = x.votes && typeof x.votes === "object" ? x.votes : {};
    Object.keys(v).slice(0, 30).forEach(function (m) {
      var member = validName_(m, 12);
      var e = v[m];
      if (!member || !e || typeof e !== "object") return;
      var row = findVoteRow_(id, member);
      var old = row ? (Number(sh_("votes").getRange(row, 5).getValue()) || 0) : -1;
      if ((Number(e.t) || 0) > old) setVote_(id, member, e.r, e.n, e.t);
    });
  });
}

/* ---------- 手機分享：把 IG／Threads 貼文網址丟進來，由 Gemini 分析後直接新增一間店 ----------
   需要在 Apps Script「專案設定 → 指令碼屬性」新增 GEMINI_API_KEY（Gemini 金鑰，只存在 Google 後台，不放程式碼）。 */
var SHARE_HOSTS = /^(www\.)?(instagram\.com|threads\.net|threads\.com)$/;
var SHARE_DAILY_MAX = 40;
var GEMINI_MODELS = ["gemini-2.5-flash", "gemini-3.5-flash-lite", "gemini-2.5-flash-lite"];

// 整理成乾淨的貼文網址（拿掉追蹤參數）；不是 IG／Threads 的 https 網址就回傳空字串
function cleanShareUrl_(raw) {
  var s = String(raw == null ? "" : raw).trim();
  var m = s.match(/https:\/\/[^\s]+/);
  if (!m) return "";
  var u = m[0].replace(/[?#].*$/, "");
  var h = u.match(/^https:\/\/([^\/]+)(\/.*)?$/);
  if (!h || !SHARE_HOSTS.test(h[1].toLowerCase())) return "";
  u = "https://" + h[1].toLowerCase() + (h[2] || "/");
  return u.length > 300 ? "" : u;
}

function decodeHtml_(s) {
  return String(s == null ? "" : s)
    .replace(/&quot;/g, '"').replace(/&#39;|&#x27;/g, "'")
    .replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&amp;/g, "&").replace(/&nbsp;/g, " ")
    .replace(/&#x([0-9a-f]+);/gi, function (_, h) { return String.fromCharCode(parseInt(h, 16)); })
    .replace(/&#(\d+);/g, function (_, d) { return String.fromCharCode(Number(d)); });
}

function metaOf_(html, prop) {
  var re1 = new RegExp('<meta[^>]*(?:property|name)=["\']' + prop + '["\'][^>]*content=["\']([^"\']*)["\']', "i");
  var re2 = new RegExp('<meta[^>]*content=["\']([^"\']*)["\'][^>]*(?:property|name)=["\']' + prop + '["\']', "i");
  var m = html.match(re1) || html.match(re2);
  return m ? decodeHtml_(m[1]) : "";
}

var FETCH_LOG_ = [];
var IG_WALL_RE_ = /建立帳號或登入|歡迎回到\s*Instagram|登入以查看|Create an account or log in|Welcome back to Instagram|Log in to Instagram|Sign up for Instagram|^Login/i;

// 從網頁 HTML 的 og 標籤取出貼文標題與說明；是登入牆或內容太少就回傳空字串
function textFromHtml_(html) {
  html = String(html || "");
  var t = metaOf_(html, "og:title"), d = metaOf_(html, "og:description") || metaOf_(html, "description");
  if (/^(instagram|login|登入)/i.test(t.trim()) || /登入\s*[•·・]\s*instagram/i.test(t)) t = "";
  if (IG_WALL_RE_.test(d.trim())) { d = ""; FETCH_LOG_.push("instagram=登入牆"); }
  if (d.trim().length > 15 || (t && (t + d).length > 30)) return ("Title: " + t + "\nDescription: " + d).slice(0, 4000);
  return "";
}

// 從 Instagram /embed/captioned/ 頁面抽出貼文文字
function textFromIgEmbed_(html) {
  html = String(html || "");
  if (!html) return "";
  var caption = "";
  var m = html.match(/<div\b[^>]*class=["'][^"']*\bCaption\b[^"']*["'][^>]*>([\s\S]*?)<\/div>/i);
  if (m) {
    caption = m[1]
      .replace(/<script[\s\S]*?<\/script>/gi, "")
      .replace(/<style[\s\S]*?<\/style>/gi, "")
      .replace(/<br\s*\/?>/gi, "\n")
      .replace(/<\/p>/gi, "\n")
      .replace(/<[^>]+>/g, " ");
    caption = decodeHtml_(caption)
      .replace(/(?:View all \d+ comments|查看全部\s*\d+\s*則留言)[\s\S]*$/i, "")
      .replace(/[ \t]+/g, " ")
      .replace(/\n\s+/g, "\n")
      .trim();
  }
  if (caption.length <= 15) {
    var jm = html.match(/"edge_media_to_caption"\s*:\s*\{\s*"edges"\s*:\s*\[\s*\{\s*"node"\s*:\s*\{\s*"text"\s*:\s*("(?:\\.|[^"\\])*")/) ||
      html.match(/"caption"\s*:\s*("(?:\\.|[^"\\])*")/);
    if (jm) {
      try { caption = String(JSON.parse(jm[1]) || "").trim(); } catch (e) {}
    }
  }
  if (caption.length > 15 && !IG_WALL_RE_.test(caption) && !/登入\s*[•·・]\s*instagram/i.test(caption)) {
    return ("Title: Instagram 貼文\nDescription: " + caption).slice(0, 4000);
  }
  return "";
}

function get_(url, ua) {
  var host = url.replace(/^https:\/\/(www\.)?/, "").split("/")[0];
  var r;
  try {
    r = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true, headers: { "User-Agent": ua, "Accept-Language": "zh-TW,zh;q=0.9,en;q=0.8" } });
  } catch (e) {
    FETCH_LOG_.push(host + "=錯誤：" + String(e && e.message || e).slice(0, 80));
    throw e;
  }
  var code = r.getResponseCode();
  FETCH_LOG_.push(host + "=" + code);
  return code === 200 ? r.getContentText() : "";
}

// 抓貼文文字：先試 Meta 爬蟲（og 標籤），IG 試 /embed/captioned/，Threads 試 oembed，最後用 Jina Reader 備援；都抓不到回傳空字串
function fetchPostText_(url) {
  var crawler = "facebookexternalhit/1.1 (+http://www.facebook.com/externalhit_uatext.php)";
  var browserUa = "Mozilla/5.0 (iPhone; CPU iPhone OS 17_0 like Mac OS X) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/17.0 Mobile/15E148 Safari/604.1";
  var targetUrl = url;
  if (/instagram\.com\/share\//i.test(targetUrl)) {
    try {
      var sr = UrlFetchApp.fetch(targetUrl, { muteHttpExceptions: true, followRedirects: false, headers: { "User-Agent": browserUa } });
      var hdrs = sr.getHeaders();
      var loc = hdrs.Location || hdrs.location || "";
      if (loc && /^https:\/\//.test(loc)) targetUrl = loc.replace(/[?#].*$/, "");
    } catch (e) {}
  }
  try {
    var fromMeta = textFromHtml_(get_(targetUrl, crawler));
    if (fromMeta) return fromMeta;
  } catch (e) {}
  if (/instagram\.com/i.test(targetUrl)) {
    var igm = targetUrl.match(/instagram\.com\/(?:p|reel|reels|tv)\/([A-Za-z0-9_-]+)/i);
    if (igm) {
      try {
        var fromEmbed = textFromIgEmbed_(get_("https://www.instagram.com/p/" + igm[1] + "/embed/captioned/", browserUa));
        if (fromEmbed) return fromEmbed;
      } catch (e) {}
    }
  }
  if (/threads\.(net|com)\//.test(targetUrl)) {
    try {
      var o = JSON.parse(get_("https://www.threads.net/oembed?url=" + encodeURIComponent(targetUrl), crawler) || "{}");
      var ot = "Author: " + (o.author_name || "") + "\nTitle: " + (o.title || "") + "\nHTML: " + (o.html || "");
      if (ot.length > 60) return ot.slice(0, 4000);
    } catch (e) {}
  }
  try {
    var txt = get_("https://r.jina.ai/" + targetUrl, "Mozilla/5.0");
    if (txt.length > 50 && !/Just a moment|Access Denied|AbuseAlleviation|login\s*[•·・]\s*instagram|登入\s*[•·・]\s*instagram|歡迎回到\s*Instagram|Welcome back to Instagram|建立帳號或登入|Create an account or log in/i.test(txt)) return txt.slice(0, 4000);
  } catch (e) {}
  return "";
}

function gemini_(prompt) {
  var key = PropertiesService.getScriptProperties().getProperty("GEMINI_API_KEY");
  if (!key) throw new Error("後端還沒設定 Gemini 金鑰（指令碼屬性 GEMINI_API_KEY）");
  var last = "";
  for (var i = 0; i < GEMINI_MODELS.length; i++) {
    var r = UrlFetchApp.fetch("https://generativelanguage.googleapis.com/v1beta/models/" + GEMINI_MODELS[i] + ":generateContent", {
      method: "post", contentType: "application/json", muteHttpExceptions: true, headers: { "x-goog-api-key": key },
      payload: JSON.stringify({ contents: [{ parts: [{ text: prompt }] }], generationConfig: { responseMimeType: "application/json" } })
    });
    if (r.getResponseCode() === 200) {
      try {
        var data = JSON.parse(JSON.parse(r.getContentText()).candidates[0].content.parts[0].text);
        if (Array.isArray(data)) data = data[0];
        if (data && typeof data === "object") return data;
      } catch (e) {}
    }
    last = GEMINI_MODELS[i] + ": " + r.getResponseCode();
  }
  throw new Error("Gemini 暫時無法使用（" + last + "），請稍後再試");
}

// 讀截圖：把貼文截圖（base64 的 JPEG／PNG）交給 Gemini，原樣抄出畫面上的貼文文字；失敗回傳空字串
function textFromImage_(b64) {
  var key = PropertiesService.getScriptProperties().getProperty("GEMINI_API_KEY");
  if (!key) { FETCH_LOG_.push("截圖：沒設定 Gemini 金鑰"); return ""; }
  b64 = String(b64 || "").replace(/^data:[^,]*,/, "").replace(/\s+/g, "");
  if (b64.length < 1000) { FETCH_LOG_.push("截圖：圖片太小或沒收到"); return ""; }
  if (b64.length > 12000000) { FETCH_LOG_.push("截圖：圖片太大"); return ""; }
  var mime = b64.indexOf("iVBOR") === 0 ? "image/png" : "image/jpeg";
  var prompt = "這是一張 Instagram 或 Threads 貼文的手機截圖。請把畫面上屬於「這篇貼文」的文字原樣抄出來：發文帳號、貼文說明文字（店名、地址、營業時間、推薦餐點、地點標籤、#標籤等）。" +
    "不要翻譯、不要補充、不要猜測；看不清楚的字省略。留言、廣告、其他貼文不要抄。畫面上沒有貼文文字就只回覆「無」。直接輸出文字，不要加說明。";
  for (var i = 0; i < GEMINI_MODELS.length; i++) {
    try {
      var r = UrlFetchApp.fetch("https://generativelanguage.googleapis.com/v1beta/models/" + GEMINI_MODELS[i] + ":generateContent", {
        method: "post", contentType: "application/json", muteHttpExceptions: true, headers: { "x-goog-api-key": key },
        payload: JSON.stringify({ contents: [{ parts: [{ text: prompt }, { inline_data: { mime_type: mime, data: b64 } }] }] })
      });
      if (r.getResponseCode() !== 200) { FETCH_LOG_.push("截圖：" + GEMINI_MODELS[i] + " " + r.getResponseCode()); continue; }
      var parts = JSON.parse(r.getContentText()).candidates[0].content.parts || [];
      var t = parts.map(function (p) { return p.text || ""; }).join("").trim();
      if (t.length > 15 && t !== "無") return ("Title: 貼文截圖\nDescription: " + t).slice(0, 4000);
      FETCH_LOG_.push("截圖：畫面上沒讀到貼文文字");
      return "";
    } catch (e) { FETCH_LOG_.push("截圖：" + String(e && e.message || e).slice(0, 40)); }
  }
  return "";
}

// 帶搜尋工具的 Gemini 呼叫（不能同時要求 JSON 格式，所以從回覆文字裡取出 JSON）。依序試：Google 地圖 → Google 搜尋；失敗回傳 { why }
function geminiGround_(prompt, searchOnly) {
  var key = PropertiesService.getScriptProperties().getProperty("GEMINI_API_KEY");
  if (!key) return { why: "沒設定 Gemini 金鑰" };
  var combos = [
    ["gemini-2.5-flash", { googleMaps: {} }],
    ["gemini-2.5-flash", { google_search: {} }],
    ["gemini-2.5-flash-lite", { google_search: {} }]
  ];
  if (searchOnly) combos = combos.slice(1);
  var why = [];
  for (var i = 0; i < combos.length; i++) {
    try {
      var r = UrlFetchApp.fetch("https://generativelanguage.googleapis.com/v1beta/models/" + combos[i][0] + ":generateContent", {
        method: "post", contentType: "application/json", muteHttpExceptions: true, headers: { "x-goog-api-key": key },
        payload: JSON.stringify({ contents: [{ parts: [{ text: prompt }] }], tools: [combos[i][1]] })
      });
      var code = r.getResponseCode();
      if (code !== 200) { why.push(Object.keys(combos[i][1])[0] + " " + code); continue; }
      var parts = JSON.parse(r.getContentText()).candidates[0].content.parts || [];
      var text = parts.map(function (p) { return p.text || ""; }).join("");
      var m = text.match(/\{[\s\S]*\}/);
      if (!m) { why.push(Object.keys(combos[i][1])[0] + " 沒回 JSON"); continue; }
      var data = JSON.parse(m[0]);
      if (data && typeof data === "object") return { data: data };
    } catch (e) { why.push(String(e && e.message || e).slice(0, 40)); }
  }
  return { why: why.join("、") || "查詢失敗" };
}

// 呼叫 Google Maps Experience Agent Tools（mapstools.googleapis.com/v1:searchText）查詢真實店家資料；沒設定金鑰或失敗回傳 { ok: false, why }
function mapsToolSearch_(query) {
  var key = PropertiesService.getScriptProperties().getProperty("MAPS_API_KEY");
  if (!key) return { ok: false, noKey: true, why: "未設定 MAPS_API_KEY" };
  var url = "https://mapstools.googleapis.com/v1:searchText";
  var flags = [true, false]; // 先試含評論摘要的 Pro 參數；若 Demo Key 或權限回 400/403，改用標準參數再試一次
  var lastCode = 0;
  for (var i = 0; i < flags.length; i++) {
    try {
      var r = UrlFetchApp.fetch(url, {
        method: "post",
        contentType: "application/json",
        muteHttpExceptions: true,
        headers: { "X-Goog-Api-Key": key },
        payload: JSON.stringify({
          textQuery: query,
          languageCode: "zh-TW",
          regionCode: "TW",
          pageSize: 3,
          includeExtendedDetails: flags[i]
        })
      });
      var code = r.getResponseCode();
      lastCode = code;
      if (code === 200) {
        var body = JSON.parse(r.getContentText() || "{}");
        return {
          ok: true,
          summary: String(body.summary || ""),
          places: Array.isArray(body.places) ? body.places : []
        };
      }
      if ((code === 400 || code === 403) && flags[i]) continue;
      return { ok: false, why: "Maps工具 " + code };
    } catch (e) {
      return { ok: false, why: "Maps工具錯誤：" + String(e && e.message || e).slice(0, 40) };
    }
  }
  return { ok: false, why: "Maps工具 " + lastCode };
}

// 透過 Maps Experience Agent Tools 查店家，再由 Gemini 比對是否為同一間店並整理成試算表格式
function lookupViaMapsTool_(name, county, district, addr) {
  var area = [county, district].filter(Boolean).join("");
  var query = [name, addr || area, "地址 營業時間 公休日 Google 評分 星數 每人價位"].filter(Boolean).join(" ");
  var res = mapsToolSearch_(query);
  if (!res.ok) return res;
  if (!res.summary && !res.places.length) return { ok: false, why: "Maps 工具查無資料" };

  var compactPlaces = res.places.slice(0, 3).map(function (p, idx) {
    var links = p && p.googleMapsLinks ? p.googleMapsLinks : {};
    return {
      index: idx,
      id: String(p && p.id || ""),
      place: String(p && p.place || ""),
      placeUri: String(links.placeUri || "")
    };
  });

  var d;
  try {
    d = gemini_(
      "你是餐廳資料核對助手。請根據下面 Google Maps 工具查到的真實資料，確認是否與目標餐廳是「同一間店」，並整理成指定格式。\n" +
      "【目標餐廳】\n店名：" + name + "\n貼文地址：" + (addr || "（貼文沒寫）") + "\n縣市區：" + (area || "（貼文沒寫）") + "\n\n" +
      "【Google Maps 工具摘要】\n" + (res.summary || "（無摘要）") + "\n\n" +
      "【Google Maps 候選地點】\n" + JSON.stringify(compactPlaces) + "\n\n" +
      "規則：\n" +
      "1. 必須確認找到的是同一間店（店名相近且位置／地址／縣市相符），分店不同或縣市不符就填 found: false。\n" +
      "2. 查不到或資料沒寫的欄位一律留空字串（rating 填 0），不要猜測或編造。\n" +
      "3. 請輸出 JSON：\n" +
      '{"found": true 或 false, "placeIndex": 對應候選地點的 index 整數（沒有就 -1）, "rating": Google 星數數字（例 4.3，查不到填 0）, ' +
      '"address": "完整地址（去掉郵遞區號，查不到空字串）", "county": "縣市，例：台南、高雄、台北市、新北市（查不到空字串）", ' +
      '"district": "區，例：中西區（查不到空字串）", ' +
      '"hours": "營業時間，時間用「～」。只有一種營業模式就只寫時間（例：11:30～14:30、17:00～21:00）；不同日子時間不同則每種一行（用 \\n），每行開頭寫週幾（例：週一至週五 11:00～15:00\\n週六至週日 11:00～22:00）；查不到空字串", ' +
      '"closed": "公休日，例：週二；每天營業寫「無公休」；查不到空字串", ' +
      '"price": "每人消費價位區間（例：$200-400），查不到空字串"}'
    );
  } catch (e) {
    return { ok: false, why: "Maps 資料解析失敗" };
  }
  if (!d || d.found !== true) return { ok: false, why: "Maps 工具沒確認到同一間店" };

  var rt = Number(d.rating);
  var rating = rt >= 1 && rt <= 5 ? String(Math.round(rt * 10) / 10) : "";
  var hours = String(d.hours || "").trim().slice(0, 500);
  var closed = String(d.closed || "").trim().slice(0, 500);
  if (!closed && hours && (/每天|每日|週一至週日|週日至週六|全週/.test(hours) || (/平日|週一至週五/.test(hours) && /六日|週六至週日|週末|假日/.test(hours)))) {
    closed = "無公休";
  }

  var mapUrl = "";
  var idx = Number(d.placeIndex);
  if (isFinite(idx) && idx >= 0 && idx < res.places.length) {
    var picked = res.places[idx] || {};
    var uri = picked.googleMapsLinks && picked.googleMapsLinks.placeUri ? String(picked.googleMapsLinks.placeUri) : "";
    if (/^https:\/\//.test(uri)) mapUrl = uri;
    else if (picked.id) mapUrl = "https://www.google.com/maps/place/?q=place_id:" + encodeURIComponent(String(picked.id));
  }

  return {
    ok: true,
    source: "mapstools",
    rating: rating,
    hours: hours,
    closed: closed,
    address: String(d.address || "").trim().slice(0, 500),
    county: normCounty_(d.county),
    district: String(d.district || "").trim().slice(0, 20),
    price: String(d.price || "").trim().slice(0, 40),
    mapUrl: mapUrl
  };
}

// 到 Google 地圖找「這間店本身」（優先使用 Maps Experience Agent Tools，失敗或沒設金鑰時自動退回 Gemini 地圖／搜尋）；不確定是同一間就不採用
function lookupGoogle_(name, county, district, addr) {
  if (!name || (!addr && !county)) return { ok: false, why: "貼文沒有地址或縣市，無法確認是哪一間" };
  var mt = lookupViaMapsTool_(name, county, district, addr);
  if (mt.ok) {
    if (!mt.rating) {
      var rMt = geminiGround_("請用 Google 搜尋找出下面這間餐廳在 Google 地圖上顯示的評分（1～5 的星數）。\n店名：" + name +
        "\n地址：" + (addr || mt.address || "") + "\n縣市區：" + [county || mt.county, district || mt.district].filter(Boolean).join("") +
        "\n必須是這個地址的這間店，分店不同就不要採用；查不到不要猜。只輸出一個 JSON：" + '{"rating": 星數數字（例 4.3，查不到填 0）}', true);
      var nMt = rMt.data ? Number(rMt.data.rating) : 0;
      if (nMt >= 1 && nMt <= 5) mt.rating = String(Math.round(nMt * 10) / 10);
    }
    return mt;
  }

  var res = geminiGround_("請在 Google 地圖上找到下面這間餐廳「店家本身」的頁面（不是只定位地址），讀取它的 Google 星數與營業時間。\n" +
    "店名：" + name + "\n地址：" + (addr || "（貼文沒寫）") + "\n縣市區：" + [county, district].filter(Boolean).join("") + "\n\n" +
    "規則：1. 必須確認找到的是同一間店（店名相近且位置／地址相符），分店不同、地址不符就視為找不到。2. 查不到的欄位一律留空，不要猜。3. 只輸出一個 JSON，不要其他文字：\n" +
    '{"found": true 或 false, "rating": Google 星數數字（例 4.3，查不到就 0）, "address": "Google 上的完整地址（去掉郵遞區號，查不到空字串）", ' +
    '"hours": "營業時間，時間用「～」。只有一種營業模式就只寫時間（例：11:30～14:30、17:00～21:00）；不同日子時間不同則每種一行（用 \\n），每行開頭寫週幾（例：週一至週五 11:00～15:00\\n週六至週日 11:00～22:00）；查不到空字串", ' +
    '"closed": "公休日，例：週二；每天營業寫「無公休」；查不到空字串"}');
  if (!res.data) return { ok: false, why: res.why };
  var d = res.data;
  if (d.found !== true) return { ok: false, why: "Google 地圖上沒確認到同一間店" };
  var rt = Number(d.rating);
  var hours = String(d.hours || "").trim().slice(0, 500), closed = String(d.closed || "").trim().slice(0, 500);
  if (!closed && hours && /每天|每日|週一至週日|週日至週六|全週/.test(hours)) closed = "無公休";
  var rating = rt >= 1 && rt <= 5 ? String(Math.round(rt * 10) / 10) : "";
  // 地圖工具通常不回傳星數：改用 Google 搜尋再查一次（只在店家已確認、星數仍空白時）
  if (!rating) {
    var r2 = geminiGround_("請用 Google 搜尋找出下面這間餐廳在 Google 地圖上顯示的評分（1～5 的星數）。\n店名：" + name +
      "\n地址：" + (addr || d.address || "") + "\n縣市區：" + [county, district].filter(Boolean).join("") +
      "\n必須是這個地址的這間店，分店不同就不要採用；查不到不要猜。只輸出一個 JSON：" + '{"rating": 星數數字（例 4.3，查不到填 0）}', true);
    var n2 = r2.data ? Number(r2.data.rating) : 0;
    if (n2 >= 1 && n2 <= 5) rating = String(Math.round(n2 * 10) / 10);
  }
  return { ok: true, source: "gemini", rating: rating, hours: hours, closed: closed, address: String(d.address || "").trim().slice(0, 500) };
}

// 測試用：在 Apps Script 編輯器選 testLookup 按「執行」，到「執行記錄」看結果（不會寫入試算表）
function testLookup() {
  Logger.log("Maps 金鑰：" + (PropertiesService.getScriptProperties().getProperty("MAPS_API_KEY") ? "已設定" : "沒有設定"));
  var r = lookupGoogle_("鼎泰豐 信義店", "台北", "大安區", "台北市大安區信義路二段194號");
  Logger.log(JSON.stringify(r));
}

/* ---------- 批次檢查與補齊遺漏資料（只補空白欄位，不覆蓋已有資料） ---------- */
var BACKFILL_BATCH_SIZE = 15;

// 檢查單一餐廳列（places 工作表）在 Google 地圖可補齊的欄位中，有哪些目前是空白的
function missingFields_(r) {
  function empty(i) { return String(r[i] == null ? "" : r[i]).trim() === ""; }
  var list = [];
  if (empty(3)) list.push("市區");
  if (empty(6)) list.push("Google 星數");
  if (empty(8)) list.push("營業時間");
  if (empty(9)) list.push("公休日");
  if (empty(10)) list.push("價位區間");
  if (empty(11)) list.push("地址");
  return list;
}

// 只檢查不修改：列出指定縣市目前遺漏的欄位統計與店家清單
function previewMissingByCounties_(counties) {
  var rows = rows_("places");
  var target = {};
  counties.forEach(function (c) { target[normCounty_(c)] = true; });
  var total = 0;
  var counts = { "市區": 0, "Google 星數": 0, "營業時間": 0, "公休日": 0, "價位區間": 0, "地址": 0 };
  var lines = [];
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    var county = normCounty_(r[2]);
    if (!r[0] || !r[1] || !target[county]) continue;
    total++;
    var miss = missingFields_(r);
    if (!miss.length) continue;
    miss.forEach(function (label) { counts[label] = (counts[label] || 0) + 1; });
    lines.push(String(r[1]) + "（" + county + String(r[3] || "") + "）：缺 " + miss.join("、"));
  }
  var summary = "【" + counties.join("、") + " 遺漏檢查報告】共 " + total + " 間，其中 " + lines.length + " 間有遺漏\n" +
    "各欄位缺少數：" + Object.keys(counts).map(function (k) { return k + " " + counts[k]; }).join("｜") +
    (lines.length ? "\n\n" + lines.join("\n") : "\n\n全部欄位都已齊全！");
  Logger.log(summary);
  return summary;
}

// 批次向 Maps Experience Agent Tools 查詢並補齊空白欄位（支援分批接續執行）
function backfillPlaces_(counties, maxPerRun, progressKey) {
  var props = PropertiesService.getScriptProperties();
  if (!props.getProperty("MAPS_API_KEY")) {
    throw new Error("請先在專案設定的「指令碼屬性」新增 MAPS_API_KEY");
  }
  var limit = maxPerRun || BACKFILL_BATCH_SIZE;
  var done = {};
  try { done = JSON.parse(props.getProperty(progressKey) || "{}") || {}; } catch (_) { done = {}; }

  var target = {};
  counties.forEach(function (c) { target[normCounty_(c)] = true; });
  var rows = rows_("places");
  var pending = [];
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    var key = String(r[0] || "");
    var county = normCounty_(r[2]);
    if (!key || !r[1] || !target[county]) continue;
    if (missingFields_(r).length > 0 && !done[key]) pending.push(r);
  }

  if (!pending.length) {
    var msgNone = "【" + counties.join("、") + "】所有有遺漏的餐廳都已檢查過一輪！若要重新檢查，請執行 resetBackfillProgress。";
    Logger.log(msgNone);
    return msgNone;
  }

  var batch = pending.slice(0, limit);
  var day = Utilities.formatDate(new Date(), "Asia/Taipei", "yyyy-MM-dd");
  var updatedCount = 0;
  var logs = [];

  for (var b = 0; b < batch.length; b++) {
    var row = batch[b];
    var rKey = String(row[0]);
    var name = String(row[1]);
    var county = normCounty_(row[2]);
    var district = String(row[3] || "").trim();
    var addr = String(row[11] || "").trim();
    var origMiss = missingFields_(row);

    var g = lookupViaMapsTool_(name, county, district, addr);
    done[rKey] = 1;
    props.setProperty(progressKey, JSON.stringify(done));

    if (!g.ok) {
      logs.push("「" + name + "」查詢失敗：" + (g.why || "未知原因"));
      continue;
    }

    var lock = LockService.getScriptLock();
    var filled = [];
    try {
      lock.waitLock(10000);
      var freshRows = rows_("places");
      var rowIdx = -1;
      for (var k = 0; k < freshRows.length; k++) {
        if (String(freshRows[k][0] || "") === rKey) { rowIdx = k; break; }
      }
      if (rowIdx >= 0) {
        var cur = freshRows[rowIdx].slice();
        function isBlank(idx) { return String(cur[idx] == null ? "" : cur[idx]).trim() === ""; }
        if (isBlank(3) && g.district) { cur[3] = g.district; filled.push("市區"); }
        if (isBlank(5) && g.mapUrl) { cur[5] = g.mapUrl; filled.push("地圖連結"); }
        if (isBlank(6) && g.rating) { cur[6] = g.rating; cur[7] = day; filled.push("Google 星數"); }
        if (isBlank(8) && g.hours) { cur[8] = g.hours; filled.push("營業時間"); }
        if (isBlank(9) && g.closed) { cur[9] = g.closed; filled.push("公休日"); }
        if (isBlank(10) && g.price) { cur[10] = g.price; filled.push("價位區間"); }
        if (isBlank(11) && g.address) { cur[11] = g.address; filled.push("地址"); }
        if (filled.length) {
          sh_("places").getRange(rowIdx + 2, 1, 1, HEADERS.places.length).setValues([cur]);
          updatedCount++;
        }
      }
    } finally {
      try { lock.releaseLock(); } catch (_) {}
    }

    if (filled.length) logs.push("「" + name + "」已補上：" + filled.join("、"));
    else logs.push("「" + name + "」查無可補新資料（原缺：" + origMiss.join("、") + "）");
  }

  var remaining = pending.length - batch.length;
  var summary = "【" + counties.join("、") + " 批次補齊】本批處理 " + batch.length + " 間、成功補齊 " + updatedCount + " 間、尚餘 " + remaining + " 間未檢查" +
    (remaining > 0 ? "（請再按一次「執行」繼續下一批）" : "（已全部檢查完畢！）") +
    "\n\n" + logs.join("\n");
  Logger.log(summary);
  if (updatedCount > 0) {
    logLocked_(1, "find", "批次補齊（" + counties.join("、") + "）：更新了 " + updatedCount + " 間餐廳資料", "");
  }
  return summary;
}

// 1. 先執行這個（不會修改資料）：查看台南、高雄目前有哪些遺漏欄位
function previewMissingTainanKaohsiung() {
  return previewMissingByCounties_(["台南", "高雄"]);
}

// 2. 再執行這個（每次最多處理 15 間，只補空白欄位）：自動補齊台南、高雄遺漏資料
function fillMissingTainanKaohsiung() {
  return backfillPlaces_(["台南", "高雄"], BACKFILL_BATCH_SIZE, "BACKFILL_DONE_TK");
}

// 3. 如需從頭重新檢查台南、高雄，先執行這個重設進度
function resetBackfillProgress() {
  PropertiesService.getScriptProperties().deleteProperty("BACKFILL_DONE_TK");
  Logger.log("已重設批次補齊進度");
  return "已重設批次補齊進度";
}

function logLocked_(col, tab, msg, ref) {
  var lock = LockService.getScriptLock();
  try { lock.waitLock(5000); log_(col, tab, msg, ref); } catch (_) {} finally { try { lock.releaseLock(); } catch (_) {} }
}

function normCounty_(c) {
  c = String(c == null ? "" : c).trim().replace(/臺/g, "台");
  return c.replace(/^(台北|台中|台南|高雄)市$/, "$1").slice(0, 12);
}

/* ---------- 重複餐廳判斷與合併（欄位順序同 HEADERS.places：0 key、1 name、2 county、3 district、4 tags、5 map、6 rating、7 ratingDate、8 hours、9 closed、10 price、11 address、12 feature、13 picks、14 post1、15 post2、16 createdAt） ---------- */
function normAddr_(s) {
  return String(s == null ? "" : s).toLowerCase().replace(/臺/g, "台").replace(/^\s*\d{3,6}/, "").replace(/台灣/g, "").replace(/[^0-9a-z一-鿿]/g, "").replace(/^\d{3,6}/, "");
}
function simName_(s) {
  return String(s).toLowerCase().replace(/[（(][^）)]*[）)]/g, "").replace(/(分店|總店|本店|門市|店)$/, "").replace(/[\s\-_·・.,，、]/g, "");
}
// 地址相同才算確定是同一間（兩邊都要有地址）；一邊地址是另一邊的一部分時，店名也要相似
function samePlace_(a, b) {
  var x = normAddr_(a[11]), y = normAddr_(b[11]);
  if (x.length < 6 || y.length < 6) return false;
  if (x === y) return true;
  var sa = simName_(a[1]), sb = simName_(b[1]);
  var nameLike = sa && sb && (sa === sb || (Math.min(sa.length, sb.length) >= 3 && (sa.indexOf(sb) >= 0 || sb.indexOf(sa) >= 0)));
  return nameLike && Math.min(x.length, y.length) >= 8 && (x.indexOf(y) >= 0 || y.indexOf(x) >= 0);
}
// 把 b 併進 a（a 是原本的那筆）：店名取較詳細的、種類不衝突就都留、空白欄位用 b 補、貼文最多留 2 篇
function mergeRows_(a, b) {
  var m = a.slice(), s = function (v) { return String(v == null ? "" : v).trim(); };
  if (s(b[1]).length > s(a[1]).length) m[1] = s(b[1]);
  m[2] = s(a[2]) || s(b[2]);
  m[3] = s(a[3]) || s(b[3]);
  m[0] = m[1] + "|" + m[2];
  var isC = function (t) { return /^(日|中|韓|泰|義|美|越|法|台)式料理$|^印度料理$/.test(t); };
  var tags = s(a[4]) ? s(a[4]).split("、") : [], added = [];
  s(b[4]).split("、").forEach(function (t) {
    if (!t || tags.indexOf(t) >= 0) return;
    if (isC(t) && tags.some(isC)) return; // 兩邊國別不同時以原本的為準
    if (tags.length >= 6) return;
    tags.push(t); added.push(t);
  });
  m[4] = tags.join("、");
  m[5] = s(a[5]) || s(b[5]);
  if (s(a[6]) === "" && s(b[6]) !== "") { m[6] = b[6]; m[7] = b[7]; }
  [8, 9, 10, 11, 12].forEach(function (i) { if (s(a[i]) === "") m[i] = b[i]; });
  var picks = s(a[13]) ? s(a[13]).split("、") : [];
  s(b[13]).split("、").forEach(function (t) { if (t && picks.indexOf(t) < 0 && picks.length < 8) picks.push(t); });
  m[13] = picks.join("、");
  var posts = [];
  [a[14], a[15], b[14], b[15]].forEach(function (u) { u = s(u); if (u && posts.indexOf(u) < 0) posts.push(u); });
  m[14] = posts[0] || "";
  m[15] = posts[1] || "";
  m[16] = Math.min(Number(a[16]) || Date.now(), Number(b[16]) || Date.now());
  m[17] = s(a[17]) || s(b[17]);
  return { row: m, tagsAdded: added.join("、"), postDropped: posts.length > 2 };
}

// 一次性整理：把試算表裡「地址相同」的重複店合併成一筆。先執行 previewMergeDuplicates 看報告（不會改任何資料），確認後再執行 runMergeDuplicates
function previewMergeDuplicates() { return mergeDuplicates_(false); }
function runMergeDuplicates() { return mergeDuplicates_(true); }
function mergeDuplicates_(apply) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var rows = rows_("places"), gone = {}, report = [];
    for (var i = 0; i < rows.length; i++) {
      if (gone[i]) continue;
      for (var j = i + 1; j < rows.length; j++) {
        if (gone[j] || !samePlace_(rows[i], rows[j])) continue;
        var older = (Number(rows[i][16]) || 0) <= (Number(rows[j][16]) || 0);
        var base = older ? i : j, other = older ? j : i;
        var mg = mergeRows_(rows[base], rows[other]);
        report.push("「" + rows[base][1] + "」＋「" + rows[other][1] + "」→「" + mg.row[1] + "」種類：" + (mg.row[4] || "（空）") + (mg.postDropped ? "（貼文超過 2 篇，多的捨棄）" : ""));
        rows[base] = mg.row; gone[other] = true;
        if (other === i) break;
      }
    }
    var gi = Object.keys(gone).map(Number).sort(function (x, y) { return y - x; });
    if (apply && gi.length) {
      var sh = sh_("places");
      Object.keys(rows).forEach(function (k) { if (!gone[k]) sh.getRange(Number(k) + 2, 1, 1, HEADERS.places.length).setValues([rows[k]]); });
      gi.forEach(function (k) { sh.deleteRow(k + 2); });
      log_(1, "find", "合併了 " + gi.length + " 組重複的店", "");
    }
    var out = (apply ? "已合併 " : "預覽：會合併 ") + gi.length + " 組\n" + report.join("\n");
    Logger.log(out);
    return out;
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

function memberBySub_(sub) {
  sub = String(sub || "").trim();
  if (!sub || !/^[A-Za-z0-9._-]{4,64}$/.test(sub) || BAD_NAMES.indexOf(sub) >= 0) return "";
  var rows = rows_("accounts");
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][0] || "").trim() === sub) return String(rows[i][1] || "").trim();
  }
  return "";
}

// 供未來「找餐廳」新增表單使用：強制要有登入 Google 帳號（sub），並記錄新增者身分
function addPlace_(p, sub) {
  sub = String(sub || "").trim();
  if (!/^[A-Za-z0-9._-]{4,64}$/.test(sub) || BAD_NAMES.indexOf(sub) >= 0) {
    throw new Error("請先登入 Google 帳號才能新增餐廳");
  }
  if (!p || typeof p !== "object") throw new Error("資料格式不正確");
  var adder = memberBySub_(sub) || validName_(p.addedBy, 12);
  if (!adder) throw new Error("請先在設定頁固定留言身分組");
  var name = validName_(p.name, 60);
  if (!name) throw new Error("請填寫店名");
  function txt(v, max) { return String(v == null ? "" : v).trim().slice(0, max); }
  function joined(a, max) {
    return (Array.isArray(a) ? a : []).map(function (t) { return txt(t, 40).replace(/、/g, "，"); }).filter(Boolean).join("、").slice(0, max);
  }
  var county = normCounty_(txt(p.county, 12));
  var district = txt(p.district, 20);
  var key = name + "|" + county;
  var rows = rows_("places");
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][0]) === key) throw new Error("「" + name + "」已經存在");
  }
  if (rows.length >= LIMIT.places) throw new Error("店家數量已達上限");
  var rating = Number(p.rating) >= 0 && Number(p.rating) <= 5 ? String(Number(p.rating) || "") : "";
  var date = /^\d{4}-\d{2}-\d{2}$/.test(String(p.ratingDate || "")) ? String(p.ratingDate) : "";
  var posts = (Array.isArray(p.posts) ? p.posts : []).map(function (u) { return txt(u, 300); })
    .filter(function (u) { return /^https:\/\//.test(u); });
  var sh = sh_("places");
  var row = sh.getLastRow() + 1;
  if (row > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 1);
  sh.getRange(row, 1, 1, HEADERS.places.length).setValues([[
    key, name, county, district, joined(p.tags, 200), txt(p.map, 300), rating, date,
    txt(p.hours, 500), txt(p.closed, 500), txt(p.price, 500), txt(p.address, 500),
    txt(p.feature, 500), joined(p.picks, 500), posts[0] || "", posts[1] || "", Date.now(), adder
  ]]);
  log_(1, "find", "由 " + adder + " 新增了一間「" + name + "」", key);
}

// 一次性補齊：把試算表裡所有既有餐廳的 addedBy（第 18 欄）空白列都先填為「奕銘」。
// 部署新版本後，在 Apps Script 編輯器上方選此函式按「執行」一次即可。
function fillAddedByDefault() {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var sh = sh_("places");
    var rows = rows_("places");
    var filled = 0;
    for (var i = 0; i < rows.length; i++) {
      if (String(rows[i][17] || "").trim() === "") {
        rows[i][17] = "奕銘";
        filled++;
      }
    }
    if (filled > 0) sh.getRange(2, 1, rows.length, HEADERS.places.length).setValues(rows);
    var msg = "已補齊 " + filled + " 間餐廳的新增者為「奕銘」（共 " + rows.length + " 間）";
    Logger.log(msg);
    return msg;
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

// 回傳給「捷徑」顯示的訊息；成功或失敗都用 ok:true 帶 message，真的出錯才丟例外
function share_(rawUrl, pageHtml, imageB64, addedBy, sub) {
  var adder = memberBySub_(sub) || validName_(addedBy, 12) || "奕銘";
  var url = cleanShareUrl_(rawUrl);
  if (!url) throw new Error("這不是 Instagram 或 Threads 的貼文網址");
  var props = PropertiesService.getScriptProperties();
  var day = Utilities.formatDate(new Date(), "Asia/Taipei", "yyyy-MM-dd");
  var cnt = props.getProperty("SHARE_DAY") === day ? Number(props.getProperty("SHARE_COUNT") || 0) : 0;
  if (cnt >= SHARE_DAILY_MAX) throw new Error("今天分享的次數已達上限，明天再試");
  props.setProperties({ SHARE_DAY: day, SHARE_COUNT: String(cnt + 1) });

  var dup = rows_("places").filter(function (r) { return String(r[14]) === url || String(r[15]) === url; })[0];
  if (dup) { logLocked_(2, "find", "這篇貼文已經收錄過了：" + dup[1], dup[0]); return "這篇貼文已經收錄過了：" + dup[1]; }

  FETCH_LOG_ = [];
  var text = "";
  if (typeof pageHtml === "string" && pageHtml.length > 50) { // 手機先抓好的貼文網頁
    text = textFromHtml_(pageHtml.slice(0, 2000000));
    FETCH_LOG_.push("手機傳來" + pageHtml.length + "字" + (text ? "" : "，但讀不到貼文內容：" + pageHtml.replace(/\s+/g, " ").slice(0, 60)));
  } else {
    FETCH_LOG_.push("沒收到手機傳的網頁（" + (pageHtml === undefined ? "沒有 html 欄位" : typeof pageHtml + "，長度" + String(pageHtml == null ? 0 : (pageHtml.length || JSON.stringify(pageHtml).length))) + "）");
  }
  if (!text && imageB64) text = textFromImage_(imageB64);   // 手機傳了截圖：直接看圖，不再去抓網頁
  if (!text && !imageB64) text = fetchPostText_(url);
  if (!text) throw new Error("讀不到這篇貼文的內容（可能是影片、私人帳號或暫時被擋）。診斷：" + (FETCH_LOG_.join("、") || "沒有連線紀錄"));

  var info = gemini_("你是餐廳資訊整理專家。下面是一篇 IG/Threads 貼文內容，請只根據貼文內容整理，貼文沒寫的欄位一律留空字串，不要猜測、不要編造。\n" +
    "【貼文內容】\n" + text + "\n\n請輸出 JSON：\n" +
    '- "isRestaurant": 這篇是否在介紹一間特定的餐廳／店家（true 或 false；介紹多間店或與美食無關就填 false）\n' +
    '- "name": 店名（繁體中文或原文，不含分店字樣以外的多餘文字）\n' +
    '- "county": 縣市，例：台南、高雄、台北市、新北市（貼文沒寫、也無法由地址判斷就空字串）\n' +
    '- "district": 區，例：中西區（沒寫就空字串）\n' +
    '- "address": 貼文明確寫出的完整地址，沒寫就空字串\n' +
    '- "feature": 這間店的特色，1～2 句繁體中文（氣氛、料理風格、賣點），不要放餐點清單\n' +
    '- "picks": 貼文中推薦的餐點名稱陣列（只放餐點名，每個不超過 12 字，最多 8 個）\n' +
    '- "hours": 營業時間，時間用「～」。只有一種營業模式就只寫時間（例：11:30～14:30、17:00～21:00）；平日、假日等不同模式則每種一行（用換行字元），每行開頭寫週幾（例：週一至週五 11:00～15:00、17:00～22:00\\n週六至週日 11:00～22:00）。沒寫就空字串\n' +
    '- "closed": 公休日，例：週二。若營業時間已涵蓋週一到週日每一天（例如平日加六日、或每日營業）就填「無公休」；營業時間和公休日都沒寫才填空字串\n' +
    '- "cuisine": 這間店屬於哪一國料理，只能填「日式料理」「中式料理」「韓式料理」「泰式料理」「義式料理」「印度料理」「美式料理」「越式料理」「法式料理」「台式料理」其中之一；貼文明確提到或能明確判斷才填，無法判斷就空字串\n' +
    '- "foodTypes": 食物類型標籤陣列，最多 3 個、每個不超過 6 字，例：拉麵、燒肉、火鍋、咖喱（一律寫「咖喱」，不寫「咖哩」）、丼飯、牛排、壽喜燒、甜點、早午餐、宵夜、餐酒館。例：日式拉麵店 → cuisine 填「日式料理」、foodTypes 填 ["拉麵"]；印度咖哩店 → cuisine 填「印度料理」、foodTypes 填 ["咖喱"]');
  if (info.isRestaurant === false || !validName_(info.name, 60)) throw new Error("這篇看起來不是介紹單一間餐廳，沒有新增。診斷：" + FETCH_LOG_.join("、") + "｜讀到" + text.length + "字：" + text.replace(/\s+/g, " ").slice(0, 100));

  // 價位另外問一次（只看人均／價位線索，查不到就留空）
  var price = "";
  try {
    var pr = gemini_("下面是一間餐廳的 IG/Threads 貼文內容。請只根據貼文裡明確寫出的價格資訊，估計「每人消費價位區間」。貼文沒有任何價格線索就回傳空字串，不要猜測。\n" +
      "【貼文內容】\n" + text + "\n\n輸出 JSON：{\"price\": \"例：$200-400；沒有線索就空字串\"}");
    price = String(pr.price == null ? "" : pr.price).trim().slice(0, 40);
  } catch (e) {}

  var name = validName_(info.name, 60);
  var cuisine = String(info.cuisine == null ? "" : info.cuisine).trim();
  if (!/^(日|中|韓|泰|義|美|越|法|台)式料理$|^印度料理$/.test(cuisine)) cuisine = "";
  var tagList = (cuisine ? [cuisine] : []);
  (Array.isArray(info.foodTypes) ? info.foodTypes : []).slice(0, 3).forEach(function (t) {
    t = String(t == null ? "" : t).trim().replace(/咖哩/g, "咖喱").replace(/、/g, "，").slice(0, 6);
    if (t && tagList.indexOf(t) < 0) tagList.push(t);
  });
  var county = normCounty_(info.county);
  var district = String(info.district || "").trim().slice(0, 20);
  var key = name + "|" + county;
  var hours = String(info.hours || "").trim().slice(0, 500);
  var closed = String(info.closed || "").trim().slice(0, 500);
  // 營業時間已涵蓋整週（平日＋六日／每天／週一至週日）時，沒寫公休日就視為無公休
  if (!closed && hours && (/每天|每日|週一至週日|週日至週六|全週/.test(hours) || (/平日|週一至週五/.test(hours) && /六日|週六至週日|週末|假日/.test(hours)))) closed = "無公休";
  var picks = (Array.isArray(info.picks) ? info.picks : []).map(function (x) { return String(x).trim().slice(0, 12).replace(/、/g, "，"); }).filter(Boolean).slice(0, 8).join("、");
  var addr = String(info.address || "").trim().slice(0, 500);
  // 到 Google 地圖找這間店本身（優先用 Maps Experience Agent Tools），補齊星數、營業時間、地址與地圖連結
  var rating = "", ratingDate = "", gnote = "", mapUrl = "";
  var g = lookupGoogle_(name, county, district, addr);
  if (g.ok) {
    if (g.rating) { rating = g.rating; ratingDate = day; }
    if (g.hours) hours = g.hours;           // 以 Google 地圖為準
    if (g.closed) closed = g.closed;
    if (!addr && g.address) addr = g.address;
    if (!county && g.county) { county = g.county; key = name + "|" + county; }
    if (!district && g.district) district = g.district;
    if (!price && g.price) price = g.price;
    if (g.mapUrl) mapUrl = g.mapUrl;
    if (!rating) gnote = "地圖上找到店但沒有星數";
  } else gnote = g.why;
  var q = [county, district, name, addr].filter(Boolean).join(" ");
  var map = mapUrl || ("https://www.google.com/maps/search/?api=1&query=" + encodeURIComponent(q));

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var rows = rows_("places");
    var newRow = [key, name, county, district, tagList.join("、"), map, rating, ratingDate,
      hours, closed, price, addr, String(info.feature || "").trim().slice(0, 500), picks, url, "", Date.now(), adder];
    for (var i = 0; i < rows.length; i++) {
      // 同一間店：代碼相同，或地址相同（店名寫法不同也算，例：「Manniu 慢牛 創意牛肉料理」與「慢牛 創意牛肉料理」）→ 合併成一筆
      if (String(rows[i][0]) === key || samePlace_(rows[i], newRow)) {
        var mg = mergeRows_(rows[i], newRow);
        var oldName = String(rows[i][1]);
        if (mg.row[0] !== String(rows[i][0])) { // 店名換成較詳細的版本；若新代碼已被別間店用走就保留舊名
          var taken = rows.some(function (r, k) { return k !== i && String(r[0]) === mg.row[0]; });
          if (taken) { mg.row[0] = rows[i][0]; mg.row[1] = rows[i][1]; }
        }
        sh_("places").getRange(i + 2, 1, 1, HEADERS.places.length).setValues([mg.row]);
        var said = "「" + oldName + "」已經有了，這篇貼文已合併進去" + (mg.row[1] !== oldName ? "（店名改為「" + mg.row[1] + "」）" : "") + (mg.tagsAdded ? "，種類補上：" + mg.tagsAdded : "");
        if (mg.postDropped) said = "「" + oldName + "」已經有了，而且已經有 2 篇貼文連結，這篇貼文沒有新增（其他資料已合併）";
        log_(mg.postDropped ? 2 : 1, "find", said, mg.row[0]);
        return said;
      }
    }
    if (rows.length >= LIMIT.places) throw new Error("店家數量已達上限");
    // 找相似的店（店名去掉分店字樣、括號、空白後相同或互相包含，且縣市相同或其中一邊沒填）
    var simName = function (s) { return String(s).toLowerCase().replace(/[（(][^）)]*[）)]/g, "").replace(/(分店|總店|本店|門市|店)$/, "").replace(/[\s\-_·・.,，、]/g, ""); };
    var mine = simName(name), similar = [];
    rows.forEach(function (r) {
      var o = simName(r[1]);
      if (!o || !mine || (r[2] && county && String(r[2]) !== county)) return;
      if (o === mine || (Math.min(o.length, mine.length) >= 3 && (o.indexOf(mine) >= 0 || mine.indexOf(o) >= 0))) similar.push(String(r[1]) + "（" + [r[2], r[3]].filter(Boolean).join("") + "）");
    });
    var sh = sh_("places");
    var row = sh.getLastRow() + 1;
    if (row > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 1);
    sh.getRange(row, 1, 1, HEADERS.places.length).setValues([[key, name, county, district, tagList.join("、"), map, rating, ratingDate,
      hours, closed, price, addr,
      String(info.feature || "").trim().slice(0, 500), picks, url, "", Date.now(), adder]]);
    log_(1, "find", "新增了一間「" + name + "」（" + ([county, district].filter(Boolean).join("") || "縣市未填") + "　" + (tagList.join("、") || "種類未填") + "）", key);
    var lack = [];
    if (!county) lack.push("縣市");
    if (!district) lack.push("市區");
    if (!cuisine) lack.push("國別（X式料理）");
    if (!rating) lack.push("Google 星數" + (gnote ? "（" + gnote + "）" : ""));
    if (!hours) lack.push("營業時間");
    if (!addr) lack.push("地址");
    if (!price) lack.push("價位區間");
    if (lack.length) log_(2, "find", "「" + name + "」缺少資訊：" + lack.join("、"), key);
    if (similar.length) log_(2, "find", "「" + name + "」可能與資料庫已有的店重複：" + similar.slice(0, 3).join("、"), key);
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
  var where = [county, district].filter(Boolean).join("");
  return "已新增「" + name + "」" + (where ? "（" + where + "）" : "（縣市沒讀到，請到詳情頁確認）") +
    (cuisine ? "，種類：" + tagList.join("、") : "，⚠ 判斷不出是哪一國料理，請之後自己標") +
    (rating ? "。Google 星數 " + rating : "。沒查到 Google 星數" + (gnote ? "（" + gnote + "）" : "") + "，之後再補") + (hours ? "" : "，查不到營業時間") +
    (similar.length ? "\n⚠ 資料庫已有相似的店：" + similar.slice(0, 3).join("、") + "，請確認是否重複" : "");
}

/* ---------- 智慧搜尋：把一句話交給 Gemini，拆成縣市、區、種類、關鍵字（只回傳條件，比對由網頁自己做） ---------- */
var SEARCH_DAILY_MAX = 300;
function search_(q) {
  q = String(q == null ? "" : q).replace(/\s+/g, " ").trim().slice(0, 100);
  if (!q) throw new Error("請輸入要搜尋的內容");
  var props = PropertiesService.getScriptProperties();
  var day = Utilities.formatDate(new Date(), "Asia/Taipei", "yyyy-MM-dd");
  var cnt = props.getProperty("SEARCH_DAY") === day ? Number(props.getProperty("SEARCH_COUNT") || 0) : 0;
  if (cnt >= SEARCH_DAILY_MAX) throw new Error("今天的智慧搜尋次數已達上限");
  props.setProperties({ SEARCH_DAY: day, SEARCH_COUNT: String(cnt + 1) });

  var counties = {}, districts = {}, tags = {};
  rows_("places").forEach(function (r) {
    if (r[2]) counties[r[2]] = 1;
    if (r[3]) districts[r[3]] = 1;
    String(r[4] || "").split("、").forEach(function (t) { if (t) tags[t] = 1; });
  });
  var info = gemini_("你是餐廳資料庫的搜尋助手。使用者用一句話描述想找的餐廳，請拆解成篩選條件。\n" +
    "【使用者輸入】" + q + "\n\n" +
    "【資料庫現有的縣市】" + Object.keys(counties).join("、") + "\n" +
    "【資料庫現有的區】" + Object.keys(districts).join("、") + "\n" +
    "【資料庫現有的種類標籤】" + Object.keys(tags).join("、") + "\n\n" +
    "請輸出 JSON：\n" +
    '- "counties": 使用者提到的縣市陣列，必須用資料庫現有的寫法（例：使用者寫「台南市」「臺南」都要寫成「台南」；「新竹」若資料庫是「新竹市」就寫「新竹市」）。沒提到就空陣列\n' +
    '- "districts": 使用者提到的區陣列，必須用資料庫現有的寫法。沒提到就空陣列\n' +
    '- "types": 使用者想吃的料理或食物類型陣列。盡量對應資料庫現有的種類標籤（例：拉麵、燒肉、火鍋、咖喱；「咖哩」要寫「咖喱」；「日本料理」寫「日式料理」）；資料庫沒有的種類也可以照使用者的意思寫（例：鍋貼）。沒提到就空陣列\n' +
    '- "keywords": 其他特定店名、餐點名稱或特色字詞陣列（不要重複放縣市、區、種類，也不要把營業時間、星數的要求放進來）。沒有就空陣列\n' +
    '- "closeAfter": 使用者要求「營業到比某時間更晚」時填 24 小時制 HH:MM（例：「營業超過 21 點」「開到很晚」→ 21:00；「宵夜、深夜」→ 22:00；「營業到凌晨」→ 24:00）。沒要求就空字串\n' +
    '- "openAt": 使用者要求「某個時間點有在營業」時填 24 小時制 HH:MM（例：「晚上十點還有開」→ 22:00；「早上七點就有開」→ 07:00）。沒要求就空字串\n' +
    '- "openBefore": 使用者要求「很早開門、比某時間更早開始營業」時填 HH:MM（例：「早上八點前就開」→ 08:00；「早餐」→ 10:00）。沒要求就空字串\n' +
    '- "minRating": 使用者要求 Google 星數至少多少時填數字（例：「4.5 星以上」→ 4.5；「高評價」→ 4.3）。沒要求就填 0\n' +
    '- "understood": 一句話繁體中文，白話說明你理解的條件，例：台南、高雄的拉麵。完全看不懂就空字串');
  function hhmm(v) {
    var m = String(v == null ? "" : v).trim().match(/^(\d{1,2}):(\d{2})$/);
    return m && Number(m[1]) <= 24 && Number(m[2]) < 60 ? ("0" + m[1]).slice(-2) + ":" + m[2] : "";
  }
  function list(v) {
    return (Array.isArray(v) ? v : []).map(function (x) { return String(x == null ? "" : x).trim().slice(0, 20); }).filter(Boolean).slice(0, 10);
  }
  return {
    counties: list(info.counties).map(normCounty_), districts: list(info.districts), types: list(info.types).map(function (t) { return t.replace(/咖哩/g, "咖喱"); }),
    keywords: list(info.keywords), closeAfter: hhmm(info.closeAfter), openAt: hhmm(info.openAt), openBefore: hhmm(info.openBefore),
    minRating: Math.max(0, Math.min(5, Number(info.minRating) || 0)), understood: String(info.understood || "").trim().slice(0, 100)
  };
}

// 在 Apps Script 編輯器上方選這個函式按「執行」：第一次會要求授權「連到外部網站」，執行後看「執行記錄」
function testShare() {
  var url = "https://www.instagram.com/p/DAe0f2oS-0K/";
  var t = fetchPostText_(url);
  Logger.log("連線紀錄：" + FETCH_LOG_.join("、"));
  Logger.log("讀到的文字長度：" + t.length + "\n" + t.slice(0, 200));
  Logger.log("Gemini 金鑰：" + (PropertiesService.getScriptProperties().getProperty("GEMINI_API_KEY") ? "已設定" : "沒有設定"));
  Logger.log("Maps 金鑰：" + (PropertiesService.getScriptProperties().getProperty("MAPS_API_KEY") ? "已設定" : "沒有設定"));
}

function handle_(op) {
  switch (op && op.op) {
    case "addRestaurant": addRestaurant_(op.id, op.name); break;
    case "renameRestaurant": renameRestaurant_(op.id, op.name); break;
    case "delRestaurant": delRestaurant_(op.id); break;
    case "addItem": addItem_(op.id, op.name, op.rid); break;
    case "delItem": delItem_(op.id); break;
    case "setVote": setVote_(op.itemId, op.member, op.r, op.n, op.t); break;
    case "import": import_(op.restaurants, op.items); break;
    case "setPlace": setPlace_(op.key, op.field, op.value); break;
    case "importPlaces": importPlaces_(op.places); break;
    case "setPlaces": setPlaces_(op.list); break;
    case "setAccount": setAccount_(op.sub, op.member); break;
    case "setSharePrefs": setSharePrefs_(op.sub, op.shareOut, op.shareIn); break;
    case "addPlace": addPlace_(op.place, op.sub); break;
    default: throw new Error("不支援的操作");
  }
}

function doGet() {
  return json_({ ok: true, state: state_() });
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    var op = JSON.parse(e.postData.contents);
    if (op && op.op === "searchPlaces") { // 智慧搜尋：只讀資料、問 Gemini，不佔鎖
      try {
        return json_({ ok: true, intent: search_(op.q) });
      } catch (err) {
        return json_({ ok: false, error: String(err && err.message || err) });
      }
    }
    if (op && op.op === "shareUrl") { // 抓貼文與問 Gemini 要等一陣子，不佔著鎖；只有寫入試算表時才上鎖
      try {
        return json_({ ok: true, message: share_(op.url, op.html, op.image, op.addedBy, op.sub) });
      } catch (err) { // 失敗也帶 message，捷徑只要取同一個欄位顯示
        var why = String(err && err.message || err);
        logLocked_(2, "find", "手機分享失敗：" + why.split("。診斷")[0].slice(0, 120), "");
        return json_({ ok: false, error: why, message: "沒有新增：" + why });
      }
    }
    lock.waitLock(15000);
    handle_(op);
    return json_({ ok: true, state: state_() });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}
