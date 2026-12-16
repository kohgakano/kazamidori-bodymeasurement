/**
 * 全身測定 LINEボット（Google Apps Script 版）
 * データは、このスクリプトを作成したスプレッドシートに保存されます。
 *  - 「全身測定」シート … 1行=1回の測定（管理側はここをExcel感覚で見る）
 *  - 「状態」シート     … LINEで1項目ずつ入力中の人の進み具合
 *  - 「下書き」シート   … 入力フォームの下書き
 *
 * 画面（入力フォーム・マイページ・管理画面）は GitHub Pages（docs フォルダ）に置き、
 * このスクリプトは、LINEのwebhookと、画面からの呼び出し（JSON API）だけを受け持ちます。
 */
const ITEMS = [
  ["height", "身長", "cm"],
  ["grip_r", "握力：右", "kg"], ["grip_l", "握力：左", "kg"],
  ["pinch_12", "ピンチ圧 1-2", "kg"], ["pinch_13", "ピンチ圧 1-3", "kg"],
  ["pinch_123", "ピンチ圧 1-2-3", "kg"], ["pinch_hasami", "ピンチ圧 挟み", "kg"],
  ["ffd", "FFD", "cm"], ["ktw_r", "KTW：右", "cm"], ["ktw_l", "KTW：左", "cm"],
  ["slr_r", "SLR：右", "°"], ["slr_l", "SLR：左", "°"],
  ["hbd_r", "HBD：右", "cm"], ["hbd_l", "HBD：左", "cm"],
  ["vc", "肺活量", "cc"], ["bobo", "BOBO", "点"],
  ["muscle_r", "筋出力：右もも", "kg"], ["muscle_l", "筋出力：左もも", "kg"],
  ["kaikyaku", "開脚", "cm"], ["migiwari", "右割", "cm"], ["hidariwari", "左割", "cm"],
  ["w", "w", "cm"], ["agura_r", "あぐら：右", "°"], ["agura_l", "あぐら：左", "°"],
  ["tachihaba_both", "立幅：両足", "cm"], ["tachihaba_r", "立幅：右足", "cm"], ["tachihaba_l", "立幅：左足", "cm"],
  ["yubitaka", "指高", "cm"], ["jump", "ジャンプ", "cm"],
  ["joso", "助走", "cm"], ["hannou", "反応力", "点"],
  ["plank", "プランク", "秒"], ["burasagari", "ぶら下がり", "秒"],
];
const N = ITEMS.length;
// InBody（体組成計）の項目。Excelの出力（8〜26列目）と同じ並び
const INB = [
  ["weight", "体重", "kg"], ["tbw", "体水分量(TBW)", "kg"], ["protein", "タンパク質", "kg"], ["minerals", "ミネラル", "kg"],
  ["bfm", "体脂肪量(BFM)", "kg"], ["slm", "軟部除脂肪量(SLM)", "kg"], ["ffm", "除脂肪量(FFM)", "kg"], ["smm", "骨格筋量(SMM)", "kg"],
  ["bmi", "BMI", ""], ["pbf", "体脂肪率(PBF)", "%"],
  ["lbm_ra", "筋肉量：右腕", "kg"], ["lbm_la", "筋肉量：左腕", "kg"], ["lbm_tr", "筋肉量：体幹", "kg"],
  ["lbm_rl", "筋肉量：右脚", "kg"], ["lbm_ll", "筋肉量：左脚", "kg"],
  ["score", "InBodyスコア", "点"], ["bmr", "基礎代謝量(BMR)", "kcal"], ["whr", "ウエストヒップ比(WHR)", ""], ["vfl", "内臓脂肪レベル(VFL)", ""],
];
const INBS = "InBody", INBL = "InBody照合", INBQ = "InBody保留";
const ROS = "名簿", REC = "全身測定", SES = "状態", DRAFT = "下書き", LINK = "本人リンク", INV = "招待コード", REQ = "登録申請", DEL = "削除済み";
const COL0 = 5; // 項目の先頭列（E列）
const AFFILS = ["可児工業野球部"];   // 所属の選択肢（増やすときは、ここに足す。空欄＝所属なし）
const AFF_COL = COL0 + N;           // 所属は、最後の項目の右隣の列

/* ---------- 初期設定（最初に1回だけ実行） ---------- */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  PropertiesService.getScriptProperties().setProperty("SPREADSHEET_ID", ss.getId());
  const first = ss.getSheets()[0];
  if (first && /^(シート1|Sheet1)$/.test(first.getName()) && first.getLastRow() === 0) first.setName(REC);
  sheet_(REC); sheet_(ROS); sheet_(SES); sheet_(DRAFT); sheet_(LINK); sheet_(INV); sheet_(REQ); sheet_(INBS); sheet_(INBL); sheet_(INBQ);
}

// 測定項目を変えたとき（2026年12月の変更）に、すでに溜まっている記録を、新しい項目の並びに直す（Apps Scriptで1回だけ実行）
//  ・あぐら → 消えます（右・左に分けたため、値は引き継げません）／跳躍 → 消えます（項目を削除したため）
//  ・開脚・右割・左割は、単位がmからcmに変わったので、10未満の値（mで入力されたもの）は100倍します
//  ・直す前のシートは、「全身測定_移行前」という名前で残します
function migrateItems() {
  const OLD = ["height", "grip_r", "grip_l", "pinch_12", "pinch_13", "pinch_123", "pinch_hasami", "ffd", "ktw_r", "ktw_l", "slr_r", "slr_l", "hbd_r", "hbd_l",
    "vc", "bobo", "muscle_r", "muscle_l", "kaikyaku", "migiwari", "hidariwari", "w", "agura", "tachihaba_both", "tachihaba_r", "tachihaba_l",
    "chouyaku", "yubitaka", "jump", "joso", "hannou", "plank"];
  const sh = sheet_(REC), last = sh.getLastRow(), oldW = 4 + OLD.length + 1;
  const hdr = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0].map(String);
  if (hdr.some(h => h.indexOf("ぶら下がり") >= 0)) return "すでに新しい項目の並びです。直す必要はありません。";
  if (hdr.length > oldW && hdr[oldW - 1] !== "所属" ) return "シートの列が、想定と違います（" + hdr.length + "列）。中止しました。";
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const rows = last > 1 ? sh.getRange(2, 1, last - 1, oldW).getValues() : [];
    // 直す前のシートを、念のため残す
    const stamp = Utilities.formatDate(new Date(), "Asia/Tokyo", "MMdd_HHmm");
    if (last >= 1) { const bk = ss_().insertSheet("全身測定_移行前_" + stamp); bk.getRange(1, 1, last, oldW).setValues([hdr.concat(new Array(Math.max(0, oldW - hdr.length)).fill(""))].concat(rows)); }
    let dropped = 0, converted = 0;
    const toCm = { kaikyaku: 1, migiwari: 1, hidariwari: 1 };
    const out = rows.map(r => {
      const items = ITEMS.map(i => {
        const k = OLD.indexOf(i[0]); let v = k >= 0 ? r[4 + k] : "";
        if (toCm[i[0]] && typeof v === "number" && v > 0 && v < 10) { v = Math.round(v * 1000) / 10; converted++; }
        return v;
      });
      ["agura", "chouyaku"].forEach(key => { const v = r[4 + OLD.indexOf(key)]; if (v !== "" && v !== undefined) dropped++; });
      return r.slice(0, 4).concat(items, [r[4 + OLD.length] || ""]);
    });
    const needW = 4 + N + 1;
    if (sh.getMaxColumns() < needW) sh.insertColumnsAfter(sh.getMaxColumns(), needW - sh.getMaxColumns());
    if (last > 1) { sh.getRange(2, 1, last - 1, sh.getMaxColumns()).clearContent(); sh.getRange(2, 1, out.length, needW).setValues(out); }
    const heads = ["ID", "測定日時", "被験者", "状態"].concat(ITEMS.map(i => i[1] + (i[2] ? "(" + i[2] + ")" : ""))).concat(["所属"]);
    sh.getRange(1, 1, 1, needW).clearContent();
    sh.getRange(1, 1, 1, needW).setValues([heads]);
    sh.getRange(1, 1, 1, needW).setFontWeight("bold"); sh.getRange(1, 1, 1, needW).setBackground("#F6C90E");
    sh.getRange(1, 1, 1, needW).setHorizontalAlignment("center"); sh.getRange(1, 1, 1, needW).setWrap(true);
    return "記録 " + out.length + "件を、新しい項目の並びに直しました。（開脚・右割・左割のcm換算 " + converted + "件／消えた値（あぐら・跳躍） " + dropped + "件）。直す前のシートは「全身測定_移行前_" + stamp + "」に残してあります。";
  } finally { lock.releaseLock(); }
}

// すでに「見出し行がないまま」記録が溜まってしまったシートを直す（Apps Scriptで1回だけ実行）
function repairHeader() {
  const sh = sheet_(REC);
  if (String(sh.getRange(1, 1).getValue()) === "ID") return "見出し行はあります。直す必要はありません。";
  sh.insertRowBefore(1);
  const heads = ["ID", "測定日時", "被験者", "状態"].concat(ITEMS.map(i => i[1] + (i[2] ? "(" + i[2] + ")" : ""))).concat(["所属"]);
  sh.getRange(1, 1, 1, heads.length).setValues([heads])
    .setFontWeight("bold").setBackground("#F6C90E").setHorizontalAlignment("center").setWrap(true);
  sh.setFrozenRows(1); sh.setFrozenColumns(3);
  return "見出し行を追加しました。";
}

/* ---------- シート ---------- */
function ss_() {
  const id = PropertiesService.getScriptProperties().getProperty("SPREADSHEET_ID");
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
}
function sheet_(name) {
  const ss = ss_();
  let sh = ss.getSheetByName(name);
  // 新しく作ったシートと、最初からあった空のシート（名前だけ変えたもの）には、見出し行を書く
  if (!sh || sh.getLastRow() === 0) {
    if (!sh) sh = ss.insertSheet(name);
    if (name === REC) {
      const heads = ["ID", "測定日時", "被験者", "状態"].concat(ITEMS.map(i => i[1] + (i[2] ? "(" + i[2] + ")" : ""))).concat(["所属"]);
      sh.getRange(1, 1, 1, heads.length).setValues([heads])
        .setFontWeight("bold").setBackground("#F6C90E").setHorizontalAlignment("center").setWrap(true);
      sh.getRange("B:C").setNumberFormat("@");
      sh.setFrozenRows(1); sh.setFrozenColumns(3);
      sh.setColumnWidth(2, 130); sh.setColumnWidth(3, 110);
    } else if (name === INBQ) {
      const heads = ["番号1", "番号2", "氏名", "性別", "年齢", "身長(cm)", "測定日時"].concat(INB.map(i => i[1] + (i[2] ? "(" + i[2] + ")" : "")));
      sh.getRange(1, 1, 1, heads.length).setValues([heads]).setFontWeight("bold").setBackground("#E7EAEC").setHorizontalAlignment("center").setWrap(true);
      sh.getRange("A:C").setNumberFormat("@"); sh.getRange("G:G").setNumberFormat("@"); sh.setFrozenRows(1);
    } else if (name === INBL) {
      sh.getRange(1, 1, 1, 3).setValues([["番号（携帯・カルテ）", "被験者", "記録日時"]]).setFontWeight("bold").setBackground("#F6C90E");
      sh.getRange("A:C").setNumberFormat("@"); sh.setFrozenRows(1);
    } else if (name === INBS) {
      const heads = ["測定日時", "被験者", "ID", "年齢", "性別", "身長(cm)"].concat(INB.map(i => i[1] + (i[2] ? "(" + i[2] + ")" : "")));
      sh.getRange(1, 1, 1, heads.length).setValues([heads]).setFontWeight("bold").setBackground("#F6C90E").setHorizontalAlignment("center").setWrap(true);
      sh.getRange("A:C").setNumberFormat("@"); sh.setFrozenRows(1); sh.setFrozenColumns(2);
    } else if (name === ROS) {
      sh.getRange("A:B").setNumberFormat("@"); sh.getRange("E:E").setNumberFormat("@");   // 電話番号の先頭の0が消えないよう、文字として保存
      sh.getRange(1, 1, 1, 5).setValues([["名前", "所属", "登録日時", "登録元", "電話番号"]]);
      sh.getRange(1, 1, 1, 5).setFontWeight("bold").setBackground("#F6C90E");
      sh.setFrozenRows(1); sh.setColumnWidth(1, 140); sh.setColumnWidth(2, 140);
    } else if (name === SES) {
      sh.getRange(1, 1, 1, 5).setValues([["userId", "stage", "subject", "idx", "rid"]]);
    } else if (name === DRAFT) {
      sh.getRange(1, 1, 1, 4).setValues([["userId", "subject", "data", "updated"]]);
    } else if (name === LINK) {
      sh.getRange("A:D").setNumberFormat("@");
      sh.getRange(1, 1, 1, 4).setValues([["userId", "subject", "linkedAt", "method"]]);
    } else if (name === INV) {
      sh.getRange("A:D").setNumberFormat("@");
      sh.getRange(1, 1, 1, 4).setValues([["code", "subject", "expires", "used"]]);
    } else if (name === REQ) {
      sh.getRange("A:E").setNumberFormat("@");
      sh.getRange(1, 1, 1, 5).setValues([["userId", "displayName", "claimedName", "lastMessage", "at"]]);
    }
  }
  return sh;
}
function now_() { return Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyy-MM-dd HH:mm"); }

/* ---------- 署名つきリンク ---------- */
function props_() { return PropertiesService.getScriptProperties(); }
function sign_(uid) {
  const key = props_().getProperty("LINE_CHANNEL_SECRET") || props_().getProperty("ADMIN_KEY") || "dev";
  const sig = Utilities.computeHmacSha256Signature(uid, key);
  return uid + "." + sig.map(b => ("0" + (b & 0xff).toString(16)).slice(-2)).join("").slice(0, 20);
}
function verify_(t) {
  t = String(t || "");
  if (t.indexOf("idt:") === 0) return verifyIdToken_(t.slice(4)); // LIFF（LINEアプリ内で開いたとき）
  const i = t.lastIndexOf(".");
  const uid = t.slice(0, i);
  if (!uid || sign_(uid) !== t) throw new Error("リンクが無効です。LINEで「フォーム」と送り直してください。");
  return uid;
}
function hex_(bytes) { return bytes.map(b => ("0" + (b & 0xff).toString(16)).slice(-2)).join(""); }
function verifyIdToken_(idt) {
  const cache = CacheService.getScriptCache();
  const ck = "idt_" + hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, idt)).slice(0, 32);
  const hit = cache.get(ck); if (hit) return hit;
  const cid = props_().getProperty("LOGIN_CHANNEL_ID");
  if (!cid) throw new Error("LOGIN_CHANNEL_ID が設定されていません。");
  const r = UrlFetchApp.fetch("https://api.line.me/oauth2/v2.1/verify", {
    method: "post", payload: { id_token: idt, client_id: cid }, muteHttpExceptions: true });
  if (r.getResponseCode() !== 200) throw new Error("LINEの認証に失敗しました。LINEからもう一度開いてください。");
  const sub = JSON.parse(r.getContentText()).sub;
  if (!sub) throw new Error("LINEの認証に失敗しました。LINEからもう一度開いてください。");
  cache.put(ck, sub, 600);
  return sub;
}
function ids_(name) { return (props_().getProperty(name) || "").split(",").map(s => s.trim()).filter(Boolean); }
function isAdmin_(uid) { return ids_("ADMIN_USER_IDS").indexOf(uid) >= 0; }
// ADMIN_USER_IDS / STAFF_USER_IDS が両方未設定の間は、全員をスタッフ扱い（初期設定中）
function isStaff_(uid) {
  const a = ids_("ADMIN_USER_IDS"), s = ids_("STAFF_USER_IDS");
  if (!a.length && !s.length) return true;
  return a.indexOf(uid) >= 0 || s.indexOf(uid) >= 0;
}
function verifyStaff_(t) {
  const uid = verify_(t);
  if (!isStaff_(uid)) throw new Error("スタッフ専用のページです。");
  return uid;
}
// 画面は GitHub Pages に置く（スクリプトプロパティ PAGES_URL に、そのアドレスを登録）
function pagesBase_() {
  const b = (props_().getProperty("PAGES_URL") || "").trim();
  if (!b) {
    const e = new Error("画面のアドレスが未設定です。スクリプトプロパティ PAGES_URL に、GitHub Pagesのアドレスを登録してください。");
    e.userFacing = true; throw e;
  }
  return b.replace(/\/*$/, "/");
}
const PAGE_FILES_ = { form: "form.html", self: "form.html?mode=self", me: "me.html", register: "register.html" };
// USE_LIFF=1 のときはLIFF（LINEアプリ内）のURL、それ以外は署名つきリンク
function pageUrl_(uid, page) {
  const base = pagesBase_(), file = PAGE_FILES_[page], lid = props_().getProperty("LIFF_ID");
  if (props_().getProperty("USE_LIFF") === "1" && lid) return "https://liff.line.me/" + lid + "/" + file;
  return base + file + (file.indexOf("?") >= 0 ? "&" : "?") + "t=" + sign_(uid);
}
function formUrl_(uid) {
  return "入力フォームはこちら（途中の内容は自動で下書き保存されます）\n" + pageUrl_(uid, "form");
}
function myUrl_(uid) { return pageUrl_(uid, "me"); }


/* ---------- リッチメニュー（トーク画面の下のボタン） ---------- */
// 本人・保護者用は、全員に出る標準のメニュー。スタッフ・管理者用は、ADMIN_USER_IDS / STAFF_USER_IDS の人だけに出る。
// 画像は GitHub Pages の docs フォルダ（richmenu-user.png / richmenu-staff.png）から読み込みます。
const RICH_ = {
  user: { name: "zenshin-user", file: "richmenu-user.png", prop: "RICH_USER_ID", texts: ["結果", "入力", "マイページ"],
    open: { "入力": "form.html?mode=self", "マイページ": "me.html" } },
  staff: { name: "zenshin-staff", file: "richmenu-staff.png", prop: "RICH_STAFF_ID", texts: ["フォーム", "名簿", "管理"],
    open: { "フォーム": "form.html" } },
};
function lineApi_(method, url, body) {
  const opt = { method: method, muteHttpExceptions: true, headers: { Authorization: "Bearer " + props_().getProperty("LINE_CHANNEL_ACCESS_TOKEN") } };
  if (body) { opt.contentType = "application/json"; opt.payload = JSON.stringify(body); }
  const r = UrlFetchApp.fetch(url, opt), code = r.getResponseCode(), text = r.getContentText();
  if (code < 200 || code >= 300) throw new Error("LINE API " + code + " " + String(text).slice(0, 160));
  return text ? JSON.parse(text) : {};
}
function createRichMenu_(def) {
  const n = def.texts.length, w = Math.floor(2500 / n), p = props_(), lid = p.getProperty("LIFF_ID");
  const direct = p.getProperty("USE_LIFF") === "1" && lid;   // LIFFが使えるときは、ボタンから画面を直接開く
  const areas = def.texts.map((t, i) => ({
    bounds: { x: i * w, y: 0, width: i === n - 1 ? 2500 - w * i : w, height: 843 },
    action: direct && def.open[t] ? { type: "uri", label: t, uri: "https://liff.line.me/" + lid + "/" + def.open[t] }
                                  : { type: "message", label: t, text: t } }));
  const id = lineApi_("post", "https://api.line.me/v2/bot/richmenu", {
    size: { width: 2500, height: 843 }, selected: true, name: def.name, chatBarText: "メニュー", areas: areas }).richMenuId;
  const img = UrlFetchApp.fetch(pagesBase_() + def.file, { muteHttpExceptions: true });
  if (img.getResponseCode() !== 200) throw new Error("メニューの画像が見つかりません（" + def.file + "）。docs フォルダを、GitHubにアップロードしてください。");
  const up = UrlFetchApp.fetch("https://api-data.line.me/v2/bot/richmenu/" + id + "/content", {
    method: "post", contentType: "image/png", payload: img.getBlob().getBytes(), muteHttpExceptions: true,
    headers: { Authorization: "Bearer " + props_().getProperty("LINE_CHANNEL_ACCESS_TOKEN") } });
  if (up.getResponseCode() !== 200) throw new Error("メニュー画像を登録できませんでした: " + String(up.getContentText()).slice(0, 160));
  return id;
}
// 最初に1回だけ実行（画像を変えたときも、もう一度実行します）
function setupRichMenus() {
  lineApi_("get", "https://api.line.me/v2/bot/richmenu/list").richmenus.forEach(m => {
    if (String(m.name).indexOf("zenshin-") === 0) lineApi_("delete", "https://api.line.me/v2/bot/richmenu/" + m.richMenuId);
  });
  const p = props_(), ids = {};
  Object.keys(RICH_).forEach(k => { ids[k] = createRichMenu_(RICH_[k]); p.setProperty(RICH_[k].prop, ids[k]); });
  lineApi_("post", "https://api.line.me/v2/bot/user/all/richmenu/" + ids.user);   // 全員に、本人・保護者用
  p.deleteProperty("RICH_LINKED");
  return "メニューを作りました。" + applyRichMenus();
}
// スタッフ・管理者の一覧を変えたときに、もう一度実行（外れた人は、本人用に戻ります）
function applyRichMenus() {
  const p = props_(), sid = p.getProperty(RICH_.staff.prop);
  if (!sid) throw new Error("先に setupRichMenus を実行してください。");
  const staff = ids_("ADMIN_USER_IDS").concat(ids_("STAFF_USER_IDS")).filter((x, i, a) => a.indexOf(x) === i);
  const old = (p.getProperty("RICH_LINKED") || "").split(",").filter(Boolean), ok = [], ng = [];
  old.filter(u => staff.indexOf(u) < 0).forEach(u => { try { lineApi_("delete", "https://api.line.me/v2/bot/user/" + u + "/richmenu"); } catch (e) { console.error(e); } });
  staff.forEach(u => { try { lineApi_("post", "https://api.line.me/v2/bot/user/" + u + "/richmenu/" + sid); ok.push(u); } catch (e) { console.error(e); ng.push(u); } });
  p.setProperty("RICH_LINKED", ok.join(","));
  return "スタッフ用メニュー: " + ok.length + "人に設定" + (ng.length ? "（" + ng.length + "人は失敗。公式アカウントを友だち追加しているか確認してください）" : "") + "。";
}
function linkStaffMenu_(uid) {   // 友だち追加の直後に、スタッフならスタッフ用メニューを付ける
  const sid = props_().getProperty(RICH_.staff.prop);
  if (!sid || !isStaff_(uid) || ids_("ADMIN_USER_IDS").concat(ids_("STAFF_USER_IDS")).indexOf(uid) < 0) return;
  try { lineApi_("post", "https://api.line.me/v2/bot/user/" + uid + "/richmenu/" + sid); } catch (e) { console.error(e); }
}

/* ---------- 入口（LINEのwebhook と、画面からのAPI呼び出し） ---------- */
function doGet() { return json_({ ok: true, name: "zenshin-api" }); }
function doPost(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: "不正なリクエストです" }); }
  if (body && body.fn !== undefined) return apiDispatch_(body);   // 画面から（GitHub Pages）
  return webhook_(body);                                          // LINEから
}
// 画面から呼べる関数（ここに無い関数は呼べません）
const API_ = {
  apiDraftGet, apiDraftSave, apiSubmit, apiMy,
  apiSelfDraftGet, apiSelfDraftSave, apiSelfSubmit,
  apiAdminAll, apiAdminIssue, apiAdminLinks, apiAdminUnlink, apiAdminApprove, apiAdminReject,
  apiAdminRecordUpdate, apiAdminRecordDelete, apiAdminRename,
  apiAdminRosterAdd, apiAdminRosterAff, apiAdminRosterRemove, apiAdminRosterPhone,
  apiRegisterGet, apiRegister,
  apiAdminInbodyPreview, apiAdminInbodyImport, apiAdminInbody, apiAdminInbodyLinks, apiAdminInbodyUnlink, apiAdminInbodyMove, apiAdminInbodyDelete, apiAdminInbodyPending, apiAdminInbodyAssign, apiAdminInbodyRematch, apiAdminInbodyDiscard,
};
function apiDispatch_(body) {
  const fn = String(body.fn || ""), f = Object.prototype.hasOwnProperty.call(API_, fn) ? API_[fn] : null;
  if (!f) return json_({ ok: false, error: "不明な操作です" });
  try { return json_({ ok: true, result: f.apply(null, Array.isArray(body.args) ? body.args : []) }); }
  catch (err) { return json_({ ok: false, error: String((err && err.message) || err).replace(/^Error: /, "") }); }
}
function webhook_(body) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const dest = props_().getProperty("LINE_BOT_USER_ID");
    if (!dest) console.log("destination=" + body.destination); // 実行ログで確認し、LINE_BOT_USER_ID に設定すると安全です
    if (dest && body.destination !== dest) return json_({ ok: false });
    (body.events || []).forEach(ev => {
      if (ev.type === "follow" && ev.source && ev.source.userId) linkStaffMenu_(ev.source.userId);
      if (ev.type === "follow" && ev.source && ev.source.userId && !isStaff_(ev.source.userId) && signupOn_() && !linksOf_(ev.source.userId).length) {
        reply_(ev.replyToken, ["友だち追加ありがとうございます。\nはじめに、お名前・所属・電話番号の登録をお願いします。\n" + pageUrl_(ev.source.userId, "register") + "\n（他の人に共有しないでください）"], null);
      }
      if (ev.type === "message" && ev.message.type === "text") {
        let msgs;
        try { msgs = handle_(ev.source.userId, ev.message.text); }
        catch (err) { console.error(err); msgs = [err && err.userFacing ? err.message : "エラーが発生しました。もう一度送ってください。"]; }
        const uid = ev.source.userId;
        let btn = null;   // スタッフは、LINEで1項目ずつ入力している間だけ「スキップ／戻る／確認」。本人・保護者は「結果／入力／マイページ」
        if (!isStaff_(uid)) btn = ["結果", "入力", "マイページ"];
        else { const ss = getSession_(uid); if (ss && ss.stage === "items") btn = ["スキップ", "戻る", "確認", "中止"]; }
        reply_(ev.replyToken, msgs, btn);
      }
    });
  } finally { lock.releaseLock(); }
  return json_({ ok: true });
}
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function reply_(token, msgs, buttons) {
  if (!msgs || !msgs.length) return;
  const messages = msgs.map(m => typeof m === "object"
    ? { type: "flex", altText: m.alt, contents: m.flex }
    : { type: "text", text: String(m).slice(0, 4900) });
  // buttons: 返信の下に出すボタン（なければ出さない）
  if (buttons && buttons.length) messages[messages.length - 1].quickReply = { items: buttons.map(l =>
    ({ type: "action", action: { type: "message", label: l, text: l } })) };
  UrlFetchApp.fetch("https://api.line.me/v2/bot/message/reply", {
    method: "post", contentType: "application/json", muteHttpExceptions: true,
    headers: { Authorization: "Bearer " + props_().getProperty("LINE_CHANNEL_ACCESS_TOKEN") },
    payload: JSON.stringify({ replyToken: token, messages: messages }),
  });
}

/* ---------- 入力フォーム用API ---------- */
function clean_(st) {
  const data = {};
  ITEMS.forEach(i => { const v = st && st.data && st.data[i[0]]; if (typeof v === "number" && isFinite(v)) data[i[0]] = v; });
  const aff = String((st && st.aff) || "");
  return { subject: String((st && st.subject) || "").trim().slice(0, 50), data: data, aff: AFFILS.indexOf(aff) >= 0 ? aff : "" };
}
// 所属は、下書きの data の中に「_aff」として一緒に保存する（下書きシートの列は増やさない）
function draftGet_(key, names) {
  const v = sheet_(DRAFT).getDataRange().getValues(), extra = { names: names, affs: AFFILS, affMap: affMap_(names) };
  for (let i = 1; i < v.length; i++) if (v[i][0] === key) {
    const d = JSON.parse(v[i][2] || "{}"), aff = AFFILS.indexOf(d._aff) >= 0 ? d._aff : ""; delete d._aff;
    return Object.assign({ subject: String(v[i][1]), data: d, aff: aff }, extra);
  }
  return Object.assign({ subject: "", data: {}, aff: "" }, extra);
}
// 名前ごとの、いちばん新しい所属（その人を選んだとき、所属を自動で入れる）
function affMap_(names) {
  const m = {};   // 記録の所属を土台に、名簿にいる人は名簿の所属を優先する
  allRecords_().forEach(r => { if (!names || names.indexOf(r.subject) >= 0) m[r.subject] = r.aff; });
  rosterAll_().forEach(r => { if (!names || names.indexOf(r.name) >= 0) m[r.name] = r.aff; });
  return m;
}
function lastAff_(subject) { return affMap_([subject])[subject] || ""; }
function draftSave_(key, c) {
  const sh = sheet_(DRAFT), lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const v = sh.getDataRange().getValues(), row = [key, c.subject, JSON.stringify(Object.assign({}, c.data, { _aff: c.aff || "" })), now_()];
    for (let i = 1; i < v.length; i++) if (v[i][0] === key) { sh.getRange(i + 1, 1, 1, 4).setValues([row]); return { ok: true }; }
    sh.appendRow(row);
  } finally { lock.releaseLock(); }
  return { ok: true };
}
function draftClear_(key) {   // ロックは呼び出し側でかける
  const sh = sheet_(DRAFT), v = sh.getDataRange().getValues();
  for (let i = v.length - 1; i >= 1; i--) if (v[i][0] === key) sh.deleteRow(i + 1);
}
function apiDraftGet(t) { return draftGet_(verifyStaff_(t), knownSubjects_()); }
function apiDraftSave(t, state) { return draftSave_(verifyStaff_(t), clean_(state)); }
function apiSubmit(t, state) {
  const uid = verifyStaff_(t), c = clean_(state);
  if (!c.subject) throw new Error("被験者名を入力してください");
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    if (!seenSubmit_(state)) {   // 連打や再送で、同じ送信が2回来ても、1件しか保存しない
      addRecord_(c.subject, c.data, Object.keys(c.data).length === N ? "完了" : "一部未入力", c.aff);
      rosterUpsert_(c.subject, c.aff, "スタッフ");
      markSubmit_(state);
      draftClear_(uid);
    }
  } finally { lock.releaseLock(); }
  // まだLINEと紐づいていない被験者には、その場で読み取れる登録用コード（24時間有効）を返す
  // すでに誰かが登録済みでも出す（保護者を追加するため）。linked で画面の文言を変える
  const iv = issueInvite_(c.subject, 24, true);
  return { ok: true, invite: { code: iv.code, expires: iv.expires, url: inviteUrl_(iv.code), linked: subjectLinked_(c.subject) } };
}

/* ---------- 本人入力（登録済みの本人・保護者が、自分の分だけ入力する） ---------- */
function selfUid_(t) {
  const uid = verify_(t);
  if (!linksOf_(uid).length) throw new Error("まだ登録されていません。登録がすむと、測定結果が見られます。");
  return uid;
}
function signupOn_() { return props_().getProperty("SELF_SIGNUP") !== "0"; }
function nameTaken_(name) {
  const n = normLabel_(name);
  return knownSubjects_().concat(sheet_(LINK).getDataRange().getValues().slice(1).map(r => String(r[1])))
    .some(x => normLabel_(x) === n);
}
function selfAccess_(t) {
  const uid = verify_(t), subs = linksOf_(uid);
  if (!subs.length && !signupOn_()) throw new Error("まだ登録されていません。担当者に、登録用のQRコードをもらってください。");
  return { uid: uid, subs: subs };
}
function recentSubject_(subs) {
  const rows = allRecords_();
  for (let i = rows.length - 1; i >= 0; i--) if (subs.indexOf(rows[i].subject) >= 0) return rows[i].subject;
  return subs[0];
}
function apiSelfDraftGet(t) {
  const a = selfAccess_(t), d = draftGet_("self:" + a.uid, a.subs);
  d.signup = signupOn_();
  if (!d.subject && a.subs.length) d.subject = recentSubject_(a.subs);   // 前回入力した人を、最初から選んでおく
  return d;
}
function apiSelfDraftSave(t, state) {
  const a = selfAccess_(t);
  return draftSave_("self:" + a.uid, clean_(state));
}
// 送信ID（画面が作る rid）を、保存できたあと10分覚えておく。同じものが来たら、保存せずに成功を返す。呼ぶ側でロックを取っておく
function ridKey_(state) {
  const rid = String((state && state.rid) || "").replace(/[^A-Za-z0-9]/g, "").slice(0, 40);
  return rid ? "rid_" + rid : "";
}
function seenSubmit_(state) { const k = ridKey_(state); return !!k && !!CacheService.getScriptCache().get(k); }
function markSubmit_(state) { const k = ridKey_(state); if (k) CacheService.getScriptCache().put(k, "1", 600); }
function apiSelfSubmit(t, state) {
  const a = selfAccess_(t), uid = a.uid, c = clean_(state);
  if (!Object.keys(c.data).length) throw new Error("1つ以上の項目を入力してください。");
  const isNew = false;
  if (a.subs.indexOf(c.subject) < 0) throw new Error("この人は、まだ登録されていません。先に「登録」をしてください。");
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    if (seenSubmit_(state)) return { ok: true, invite: null, created: isNew };   // 連打・再送は、1件だけ
    const cache = CacheService.getScriptCache(), ck = "selfsub_" + uid, n = Number(cache.get(ck) || 0);
    if (n >= 10) throw new Error("送信が多すぎます。しばらくしてからもう一度送ってください。");
    cache.put(ck, String(n + 1), 3600);
    rosterUpsert_(c.subject, c.aff, "本人");
    addRecord_(c.subject, c.data, (Object.keys(c.data).length === N ? "完了" : "一部未入力") + "（本人入力）", c.aff);
    markSubmit_(state);
    draftClear_("self:" + uid);
  } finally { lock.releaseLock(); }
  return { ok: true, invite: null, created: isNew };
}

/* ---------- 本人登録（名前・所属・電話番号） ---------- */
// 電話番号: 全角・ハイフン・空白を取り除き、0から始まる10〜11桁にそろえる（+81 は 0 に直す）
function normPhone_(x) {
  let p = String(x || "").normalize("NFKC").replace(/[\s\-‐−ー()（）]/g, "");
  if (/^\+81/.test(p)) p = "0" + p.slice(3);
  return /^0\d{9,10}$/.test(p) ? p : "";
}
// 名簿にだけいて、測定記録もLINEの紐づけもない名前は、本人が登録に使える（管理者が先に入れておいた場合）
function claimable_(name) {
  const n = normLabel_(name), r = rosterAll_().find(x => normLabel_(x.name) === n);
  if (!r) return null;
  if (allRecords_().some(x => normLabel_(x.subject) === n)) return null;
  if (sheet_(LINK).getDataRange().getValues().slice(1).some(l => normLabel_(String(l[1])) === n)) return null;
  return r;
}
function apiRegisterGet(t) {
  const uid = verify_(t), subs = linksOf_(uid);
  return { subjects: subs, affs: AFFILS, signup: signupOn_() };
}
function apiRegister(t, st) {
  const uid = verify_(t);
  if (!signupOn_()) throw new Error("いまは、ご自分での登録を受け付けていません。担当者にお声がけください。");
  st = st || {};
  let name = cleanName_(st.name);
  if (name.length > 30) throw new Error("お名前は30文字までです。");
  const aff = AFFILS.indexOf(st.aff) >= 0 ? st.aff : "", phone = normPhone_(st.phone);
  if (!phone) throw new Error("電話番号を確認してください（例: 090-1234-5678）。");
  if (st.agree !== true) throw new Error("個人情報の取り扱いに同意してください。");
  const cache = CacheService.getScriptCache(), ck = "reg_" + uid, n = Number(cache.get(ck) || 0);
  if (n >= 10) throw new Error("登録が多すぎます。しばらくしてからもう一度お試しください。");
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const subs = linksOf_(uid);
    if (seenSubmit_(st)) return { ok: true, subject: name, count: subs.length };   // 連打・再送は、1回だけ
    if (subs.some(x => normLabel_(x) === normLabel_(name))) throw new Error("この方は、すでに登録されています。");
    if (subs.length >= 10) throw new Error("登録できる人数の上限です。");
    const claim = claimable_(name);
    if (!claim && nameTaken_(name)) throw new Error("この名前はすでに使われています。同じお名前の方がいるときは、担当者にご連絡ください。");
    cache.put(ck, String(n + 1), 3600);
    if (claim) {   // 管理者が先に名簿へ入れておいた人: 名簿の行に、所属と電話番号を書く
      name = claim.name;
      const row = rosterRow_(name), sh = sheet_(ROS);
      sh.getRange(row, 5).setNumberFormat("@"); sh.getRange(row, 5).setValue(phone);
      if (aff) sh.getRange(row, 2).setValue(aff);
    } else rosterAdd_(name, aff, "本人", phone);
    linkUser_(uid, name, "自己登録");
    markSubmit_(st);
    return { ok: true, subject: name, count: linksOf_(uid).length };
  } finally { lock.releaseLock(); }
}

/* ---------- 管理画面 ---------- */
function adminKey_() {
  let k = props_().getProperty("ADMIN_KEY");
  if (!k) { k = Utilities.getUuid().replace(/-/g, ""); props_().setProperty("ADMIN_KEY", k); }
  return k;
}
function sameStr_(a, b) {
  a = String(a); b = String(b);
  if (a.length !== b.length) return false;
  let d = 0; for (let i = 0; i < a.length; i++) d |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return d === 0;
}
function checkAdmin_(key) {
  if (!sameStr_(key || "", adminKey_())) throw new Error("管理画面のキーが正しくありません。LINEで「管理」と送って、リンクを確認してください。");
}
function apiAdminAll(key) {
  checkAdmin_(key);
  return { items: ITEMS, records: allRecords_(), affs: AFFILS, roster: rosterAll_() };
}
function adminLink_(uid) {
  if (isAdmin_(uid))
    return "管理画面はこちら（このリンクは他の人に共有しないでください）\n" + pagesBase_() + "admin.html?key=" + adminKey_();
  return "管理者のみ使えます。\n管理者にするには、スクリプトプロパティ ADMIN_USER_IDS に次のIDを追加してください（複数ならカンマ区切り）:\n" + uid;
}

/* ---------- 記録 ---------- */
function addRecord_(subject, data, status, aff) {
  const rec = sheet_(REC), row = rec.getLastRow() + 1;
  if (String(rec.getRange(1, AFF_COL).getValue()) === "")   // 所属の列ができる前のシートには、見出しを足す
    { const h = rec.getRange(1, AFF_COL); h.setValue("所属"); h.setFontWeight("bold"); h.setBackground("#F6C90E"); h.setHorizontalAlignment("center"); }
  const vals = [row - 1, now_(), subject, status].concat(ITEMS.map(i => data[i[0]] === undefined ? "" : data[i[0]]), [AFFILS.indexOf(aff) >= 0 ? aff : ""]);
  rec.getRange(row, 1, 1, vals.length).setValues([vals]);
  return row;
}
function readData_(row) {
  const v = sheet_(REC).getRange(row, COL0, 1, N).getValues()[0], d = {};
  ITEMS.forEach((it, i) => { if (typeof v[i] === "number") d[it[0]] = v[i]; });
  return d;
}
function allRecords_() {
  return sheet_(REC).getDataRange().getValues().slice(1).filter(r => r[2] !== "").map(r => {
    const d = {};
    ITEMS.forEach((it, i) => { if (typeof r[COL0 - 1 + i] === "number") d[it[0]] = r[COL0 - 1 + i]; });
    const at = r[1] instanceof Date ? Utilities.formatDate(r[1], "Asia/Tokyo", "yyyy-MM-dd HH:mm") : String(r[1]);
    return { id: String(r[0]), at: at, subject: String(r[2]), st: String(r[3]), aff: String(r[COL0 - 1 + N] || ""), data: d };
  });
}
function knownSubjects_() {   // 名簿に登録した人 ＋ 記録のある人
  const s = []; rosterAll_().forEach(r => { if (s.indexOf(r.name) < 0) s.push(r.name); });
  allRecords_().forEach(r => { if (s.indexOf(r.subject) < 0) s.push(r.subject); });
  return s.sort();
}

/* ---------- 名簿（測定の前に、人を登録しておく） ---------- */
function rosterAll_() {
  const sh = sheet_(ROS), last = sh.getLastRow(); if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, 5).getValues().filter(r => String(r[0]) !== "")
    .map(r => ({ name: String(r[0]), aff: String(r[1] || ""), at: String(r[2] || ""), by: String(r[3] || ""), phone: String(r[4] || "") }));   // phone は管理画面にだけ返す
}
// 名簿にまだいなければ追加する（名前は、全角半角・空白の違いを無視して同じ人とみなす）。追加したら true
function rosterAdd_(name, aff, by, phone) {
  name = String(name || "").trim(); if (!name) return false;
  const n = normLabel_(name);
  if (rosterAll_().some(r => normLabel_(r.name) === n)) return false;
  const a = AFFILS.indexOf(aff) >= 0 ? aff : "", sh = sheet_(ROS);
  const row = sh.getLastRow() + 1;
  sh.getRange(row, 5).setNumberFormat("@");
  sh.getRange(row, 1, 1, 5).setValues([[name, a, now_(), by || "", phone || ""]]);
  return true;
}
// 名簿の所属を、最新のものにそろえる（いなければ追加）。スタッフが送信時に所属を変えたとき用
function rosterUpsert_(name, aff, by) {
  if (rosterAdd_(name, aff, by)) return;
  const row = rosterRow_(String(name).trim()), a = AFFILS.indexOf(aff) >= 0 ? aff : "";
  if (row && String(sheet_(ROS).getRange(row, 2).getValue() || "") !== a) sheet_(ROS).getRange(row, 2).setValue(a);
}
function rosterRow_(name) {
  const sh = sheet_(ROS), last = sh.getLastRow(); if (last < 2) return 0;
  const v = sh.getRange(2, 1, last - 1, 1).getValues();
  for (let i = 0; i < v.length; i++) if (String(v[i][0]) === name) return i + 2;
  return 0;
}

/* ---------- セッション（LINEで1項目ずつ入力） ---------- */
function getSession_(uid) {
  const v = sheet_(SES).getDataRange().getValues();
  for (let i = 1; i < v.length; i++) if (v[i][0] === uid)
    return { row: i + 1, stage: v[i][1], subject: String(v[i][2]), idx: Number(v[i][3]), rid: Number(v[i][4]) };
  return null;
}
function saveSession_(uid, s) {
  const sh = sheet_(SES), vals = [[uid, s.stage, s.subject, s.idx, s.rid]];
  if (s.row) sh.getRange(s.row, 1, 1, 5).setValues(vals);
  else { sh.appendRow(vals[0]); s.row = sh.getLastRow(); }
}
function delSession_(s) { if (s.row) sheet_(SES).deleteRow(s.row); }

function prompt_(i) {
  const it = ITEMS[i];
  return "(" + (i + 1) + "/" + N + ") " + it[1] + (it[2] ? "（" + it[2] + "）" : "") + "\n数値を送ってください";
}
function fmt_(v) { return String(+v.toFixed(2)); }
function summary_(subject, data) {
  return "■ " + subject + " さん\n" + ITEMS.map(it =>
    it[1] + ": " + (data[it[0]] === undefined ? "未入力" : fmt_(data[it[0]]) + it[2])).join("\n");
}
function parseNum_(text) {
  // マイナスは、半角・全角のほか、日本語入力で出る「−」「ー」も受け付ける
  const t = String(text).normalize("NFKC").trim().replace(/^[−‐‑–—ー]/, "-").replace(/(kg|cm|cc|ml|m|点|°|度|秒)$/i, "").trim();
  return /^-?\d+(\.\d+)?$/.test(t) ? parseFloat(t) : null;
}

function handle_(uid, text) {
  text = String(text).trim();
  if (text.normalize("NFKC").toLowerCase() === "id") return ["あなたのLINEユーザーID:\n" + uid];
  if (text === "管理" || text === "管理画面") return [adminLink_(uid)];
  if (!isStaff_(uid)) return handleSubject_(uid, text);   // スタッフ以外は、自分の結果だけ
  if (["フォーム", "入力フォーム"].indexOf(text) >= 0) return [formUrl_(uid)];
  const s = getSession_(uid) || { stage: "idle", subject: "", idx: 0, rid: 0 };

  if (["開始", "はじめる", "新規"].indexOf(text) >= 0) {
    s.stage = "name"; s.subject = ""; s.idx = 0; s.rid = 0; saveSession_(uid, s);
    return ["測定を始めます。\n被験者のお名前を送ってください。"];
  }
  if (text === "中断" && (s.stage === "items" || s.stage === "name")) {
    if (s.stage === "items") {
      s.stage = "paused"; saveSession_(uid, s);
      return [s.subject + "さんの入力済み分は保存されています。\n「続き」で再開、「開始」で別の測定を始められます。"];
    }
    delSession_(s); return ["中断しました。"];
  }
  if (text === "中止" && s.stage !== "idle") {   // 入力を取りやめる（途中までの記録も消す）
    if (s.rid && String(sheet_(REC).getRange(s.rid, 4).getValue()) === "入力中") {
      const sh = sheet_(REC); sh.getRange(s.rid, 2, 1, sh.getLastColumn() - 1).clearContent();
    }
    delSession_(s);
    return ["入力を中止しました。途中までの記録は残していません。\n「開始」でやり直せます。"];
  }
  if (text === "続き" && s.stage === "paused") {
    s.stage = "items"; saveSession_(uid, s);
    return [s.subject + "さんの続きです。\n" + prompt_(s.idx)];
  }
  if (s.stage === "idle" || s.stage === "paused") {
    if (isSubjectCmd_(text)) return handleSubject_(uid, text);
    if (text.indexOf("推移") === 0) return cmdTrend_(uid, text.slice(2));
    if (text.indexOf("前回比") === 0) return cmdDiff_(uid, text.slice(3));
    if (text === "名簿" || text === "履歴") { const n = knownSubjects_(); return [n.length ? "登録済み:\n" + n.join("\n") : "まだ記録がありません。"]; }
    return ["「フォーム」: 全項目を一覧で入力するページ\n「開始」: LINEで1項目ずつ入力" + (s.stage === "paused" ? "\n「続き」: 中断した入力を再開" : "") + (s.stage === "paused" ? "\n「中止」: 中断した入力を取りやめ" : "") +
      "\n「推移 名前 項目」: 推移グラフ（例: 推移 山田太郎 握力右）\n「前回比 名前」: 前回との比較\n「名簿」: 登録済みの名前一覧\n「管理」: 管理画面（管理者のみ）\n※名前を省略すると、直近に入力した人になります。"];
  }
  if (s.stage === "name") {
    s.subject = text; s.stage = "items"; s.idx = 0; s.rid = addRecord_(text, {}, "入力中", lastAff_(text)); saveSession_(uid, s);
    return [text + " さんですね。\n「スキップ」「戻る」「確認」「中断」「中止」も使えます。\n（中断＝あとで続きから、中止＝取りやめ）\n\n" + prompt_(0)];
  }
  // 項目入力中
  if (text === "戻る") { s.idx = Math.max(0, s.idx - 1); saveSession_(uid, s); return [prompt_(s.idx)]; }
  if (text === "確認") return [summary_(s.subject, readData_(s.rid))];
  const rec = sheet_(REC);
  if (text === "スキップ") rec.getRange(s.rid, COL0 + s.idx).clearContent();
  else {
    const v = parseNum_(text);
    if (v === null) return ["数値で入力してください（例: 32.5）。\n" + prompt_(s.idx)];
    rec.getRange(s.rid, COL0 + s.idx).setValue(v);
  }
  s.idx++;
  if (s.idx >= N) {
    rec.getRange(s.rid, 4).setValue("完了");
    const d = readData_(s.rid); delSession_(s);
    return ["全項目の入力が完了し、記録しました。お疲れさまでした！\n\n" + summary_(s.subject, d)];
  }
  saveSession_(uid, s);
  return [prompt_(s.idx)];
}

/* ---------- 推移・前回比 ---------- */
function lastSubject_(uid) {
  // 直近に入力された人（シートの最終行の被験者）
  const r = allRecords_(); return r.length ? r[r.length - 1].subject : null;
}
function splitSubject_(args) {
  const known = knownSubjects_();
  if (args.length && known.indexOf(args[0]) >= 0) return [args[0], args.slice(1)];
  return [lastSubject_(), args];
}
function words_(s) { return s.split(/[\s　]+/).filter(Boolean); }
function cmdDiff_(uid, rest) { return diffFor_(splitSubject_(words_(rest))[0]); }
function diffFor_(subj) {
  const rows = subj ? allRecords_().filter(r => r.subject === subj && Object.keys(r.data).length) : [];
  if (rows.length < 2) return ["比較には同じ名前で2回以上の測定が必要です。" + (subj ? "（" + subj + "さん: " + rows.length + "回）" : "")];
  const a = rows[rows.length - 2], b = rows[rows.length - 1];
  const out = ["■ " + subj + " さん 前回比\n" + a.at + " → " + b.at];
  ITEMS.forEach(it => {
    const k = it[0];
    if (a.data[k] !== undefined && b.data[k] !== undefined) {
      const d = b.data[k] - a.data[k];
      out.push(it[1] + ": " + fmt_(a.data[k]) + " → " + fmt_(b.data[k]) + it[2] + " " + (d > 0 ? "▲" : d < 0 ? "▼" : "＝") + fmt_(Math.abs(d)));
    }
  });
  return [out.join("\n")];
}
function normLabel_(t) { return String(t).normalize("NFKC").replace(/[：:\s　]/g, "").toLowerCase(); }
function cmdTrend_(uid, rest) { const sp = splitSubject_(words_(rest)); return trendFor_(sp[0], sp[1], false); }
function trendFor_(subj, q, forSelf) {
  if (!subj) return ["まだ記録がありません。"];
  if (!q.length) return ["項目名も送ってください。\n例: 推移 握力右 / 推移 山田太郎 肺活量"];
  const nq = normLabel_(q.join(""));
  let hits = ITEMS.filter(i => normLabel_(i[1]) === nq);
  if (!hits.length) hits = ITEMS.filter(i => nq && normLabel_(i[1]).indexOf(nq) >= 0);
  if (!hits.length) return ["その項目が見つかりません。項目名の一部で検索できます（例: 握力、SLR、立幅）。"];
  if (hits.length > 1) return ["候補が複数あります。どれですか？\n" + hits.map(h => "・" + h[1]).join("\n")];
  const key = hits[0][0], all = allRecords_();
  const pts = all.filter(r => r.subject === subj && r.data[key] !== undefined).map(r => [r.at.slice(0, 10), r.data[key]]);
  if (!pts.length) return [subj + "さんの「" + hits[0][1] + "」はまだ入力がありません。"];
  // 本人向けには、全体の平均は出さない
  const allv = forSelf ? [] : all.map(r => r.data[key]).filter(v => v !== undefined);
  return [trendFlex_(subj, hits[0], pts, allv)];
}
function trendFlex_(subj, item, pts, allv) {
  const label = item[1], unit = item[2], vals = pts.map(p => p[1]), mx = Math.max.apply(null, vals) || 1;
  const rows = pts.slice(-8).map(p => ({
    type: "box", layout: "horizontal", spacing: "sm", margin: "sm", contents: [
      { type: "text", text: p[0].slice(5), size: "xs", flex: 2, color: "#666666", gravity: "center" },
      { type: "box", layout: "vertical", flex: 5, justifyContent: "center", contents: [
        { type: "box", layout: "vertical", width: Math.max(4, Math.round(Math.abs(p[1]) / Math.abs(mx) * 100)) + "%", height: "10px", backgroundColor: "#F6C90E", contents: [] }] },
      { type: "text", text: fmt_(p[1]), size: "xs", flex: 2, align: "end" }] }));
  const sum = a => a.reduce((x, y) => x + y, 0);
  let info = "平均 " + fmt_(sum(vals) / vals.length) + " ／ 最高 " + fmt_(mx) + " ／ " + vals.length + "回";
  if (vals.length >= 2) { const d = vals[vals.length - 1] - vals[vals.length - 2]; info += "\n前回比 " + (d > 0 ? "▲" : d < 0 ? "▼" : "＝") + fmt_(Math.abs(d)) + unit; }
  if (allv.length >= 2) info += "\n全員平均 " + fmt_(sum(allv) / allv.length) + unit + "（" + allv.length + "件）";
  return { alt: subj + "さんの" + label + "の推移", flex: { type: "bubble", body: { type: "box", layout: "vertical", contents: [
    { type: "text", text: unit ? label + "（" + unit + "）" : label, weight: "bold", size: "lg" },
    { type: "text", text: subj + " さん", size: "xs", color: "#888888" }].concat(rows, [
    { type: "separator", margin: "md" },
    { type: "text", text: info, size: "xs", wrap: true, margin: "md", color: "#444444" }]) } } };
}

/* ---------- 本人用（招待コードで登録 → 自分の結果だけ見られる） ---------- */
function toStr_(v) { return v instanceof Date ? Utilities.formatDate(v, "Asia/Tokyo", "yyyy-MM-dd HH:mm") : String(v); }
function isSubjectCmd_(text) {
  return /^(本人登録|登録)(\s|$)/.test(text) || ["結果", "マイページ", "入力"].indexOf(text) >= 0;
}
// 1つのLINEに、複数の被験者を紐づけられる（保護者が、子ども全員の結果を見られる）
function linksOf_(uid) {
  const v = sheet_(LINK).getDataRange().getValues(), out = [];
  for (let i = 1; i < v.length; i++) if (v[i][0] === uid && out.indexOf(String(v[i][1])) < 0) out.push(String(v[i][1]));
  return out;
}
// 文章の中に出てくる被験者名を探す（名前が長い方を優先）
function pickSubj_(subs, text) {
  const n = normLabel_(text); let best = null;
  subs.forEach(s => { const k = normLabel_(s); if (k && n.indexOf(k) >= 0 && (!best || k.length > normLabel_(best).length)) best = s; });
  return best;
}
function latestValues_(all, key, minN) {
  const m = {};
  all.forEach(r => { if (r.data[key] !== undefined) m[r.subject] = r.data[key]; }); // 後の測定が上書き
  const a = Object.keys(m).map(k => m[k]);
  return a.length >= minN ? a : [];
}
// hours: 有効時間（省略時7日）／ reuse: 同じ被験者の有効なコードがあれば、それを返す
function issueInvite_(subject, hours, reuse) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = sheet_(INV), v = sh.getDataRange().getValues(), live = {}, nowS = now_();
    v.slice(1).forEach(r => { if (!r[3]) live[String(r[0])] = 1; });
    if (reuse) for (let i = v.length - 1; i >= 1; i--)
      if (!v[i][3] && String(v[i][1]) === subject && toStr_(v[i][2]) >= nowS) return { code: String(v[i][0]), expires: toStr_(v[i][2]) };
    let code; do { code = String(100000 + Math.floor(Math.random() * 900000)); } while (live[code]);
    const exp = Utilities.formatDate(new Date(Date.now() + (hours || 168) * 3600000), "Asia/Tokyo", "yyyy-MM-dd HH:mm");
    sh.appendRow([code, subject, exp, ""]);
    return { code: code, expires: exp };
  } finally { lock.releaseLock(); }
}
function subjectLinked_(subject) {
  return sheet_(LINK).getDataRange().getValues().slice(1).some(r => String(r[1]) === subject);
}
// LINEで公式アカウントのトーク画面を開き、「本人登録 コード」を入力済みにするURL（QRコードにする）
function inviteUrl_(code) {
  const id = props_().getProperty("LINE_BOT_BASIC_ID");
  return id ? "https://line.me/R/oaMessage/" + encodeURIComponent(id) + "/?" + encodeURIComponent("本人登録 " + code) : "";
}
function useInvite_(uid, code) {
  const cache = CacheService.getScriptCache(), fk = "fail_" + uid, fails = Number(cache.get(fk) || 0);
  if (fails >= 5) return { err: "試行回数が多すぎます。10分ほど待ってから、もう一度送ってください。" };
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const inv = sheet_(INV), v = inv.getDataRange().getValues(), nowS = now_();
    for (let i = 1; i < v.length; i++) {
      if (String(v[i][0]) === code && !v[i][3] && toStr_(v[i][2]) >= nowS) {
        const subject = String(v[i][1]);
        inv.getRange(i + 1, 4).setValue(nowS);
        linkUser_(uid, subject, "QR・コード");
        return { subject: subject };
      }
    }
    cache.put(fk, String(fails + 1), 600);
    return { err: "コードが正しくないか、期限が切れています。担当者に、新しいコードを発行してもらってください。" };
  } finally { lock.releaseLock(); }
}
// （ロックは呼び出し側でかける）
function linkUser_(uid, subject, how) {
  const nowS = now_(), lk = sheet_(LINK), lv = lk.getDataRange().getValues();
  let done = false;
  for (let j = 1; j < lv.length; j++) if (lv[j][0] === uid && String(lv[j][1]) === subject) { lk.getRange(j + 1, 3).setValue(nowS); done = true; }
  if (!done) lk.appendRow([uid, subject, nowS, how || ""]);
  removeRequest_(uid);
}
function removeRequest_(uid) {
  const sh = sheet_(REQ), v = sh.getDataRange().getValues();
  for (let i = v.length - 1; i >= 1; i--) if (v[i][0] === uid) sh.deleteRow(i + 1);
}
function profileName_(uid) {
  try {
    const r = UrlFetchApp.fetch("https://api.line.me/v2/bot/profile/" + uid, {
      headers: { Authorization: "Bearer " + props_().getProperty("LINE_CHANNEL_ACCESS_TOKEN") }, muteHttpExceptions: true });
    return r.getResponseCode() === 200 ? String(JSON.parse(r.getContentText()).displayName || "") : "";
  } catch (e) { return ""; }
}
function pushText_(uid, text) {
  try {
    UrlFetchApp.fetch("https://api.line.me/v2/bot/message/push", {
      method: "post", contentType: "application/json", muteHttpExceptions: true,
      headers: { Authorization: "Bearer " + props_().getProperty("LINE_CHANNEL_ACCESS_TOKEN") },
      payload: JSON.stringify({ to: uid, messages: [{ type: "text", text: text }] }) });
  } catch (e) { console.error(e); }
}
// 未登録の人が送ってきたら、送信者のLINE IDを申請一覧に残す（名乗った名前があれば一緒に）
function noteRequest_(uid, claimed, msg) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = sheet_(REQ), v = sh.getDataRange().getValues(), clean = x => String(x || "").replace(/[\u0000-\u001f]/g, " ").trim().slice(0, 40);
    for (let i = 1; i < v.length; i++) if (v[i][0] === uid) {
      sh.getRange(i + 1, 1, 1, 5).setValues([[uid, v[i][1] || profileName_(uid), claimed ? clean(claimed) : v[i][2], clean(msg), now_()]]);
      return;
    }
    sh.appendRow([uid, profileName_(uid), clean(claimed), clean(msg), now_()]);
  } finally { lock.releaseLock(); }
}
function resultFor_(subj) {
  const rows = allRecords_().filter(r => r.subject === subj && Object.keys(r.data).length);
  if (!rows.length) return [subj + "さんの測定結果は、まだありません。"];
  const b = rows[rows.length - 1], a = rows.length > 1 ? rows[rows.length - 2] : null;
  const out = ["■ " + subj + " さん 最新の結果\n" + b.at + (a ? "（前回 " + a.at.slice(0, 10) + " との差）" : "")];
  ITEMS.forEach(it => {
    const k = it[0]; if (b.data[k] === undefined) return;
    let d = ""; if (a && a.data[k] !== undefined) { const x = b.data[k] - a.data[k]; d = " " + (x > 0 ? "▲" : x < 0 ? "▼" : "＝") + fmt_(Math.abs(x)); }
    out.push(it[1] + ": " + fmt_(b.data[k]) + it[2] + d);
  });
  return [out.join("\n")];
}
function handleSubject_(uid, text) {
  const t = String(text).normalize("NFKC").trim();
  const m = t.match(/^(本人登録|登録)\s*(.*)$/);
  const subs = linksOf_(uid);
  const list = subs.map(x => "・" + x).join("\n");
  if (m && /^\d{6}$/.test(m[2].trim())) {            // 招待コード（QRを読み取ると、これが送られる）
    const r = useInvite_(uid, m[2].trim());
    if (r.err) return [r.err];
    const now = linksOf_(uid);
    return [r.subject + "さんを登録しました。" + (now.length > 1 ? "\n登録中の方（" + now.length + "人）:\n" + now.map(x => "・" + x).join("\n") : "") +
      "\n「結果」で最新の結果、「マイページ」で一覧と推移が見られます。\nお子さんが他にもいるときは、その分のQRも読み取ってください。"];
  }
  if (m) {                                             // 名前で申請 → スタッフが管理画面で確認
    const name = m[2].trim();
    if (!name) return ["ご自分の登録は、こちらからできます（お名前・所属・電話番号）。\n" + pageUrl_(uid, "register") + "\n（他の人に共有しないでください）"];
    if (subs.indexOf(name) >= 0) return [name + "さんは、登録済みです。"];
    noteRequest_(uid, name, t);
    return ["「" + name.slice(0, 30) + "」さんとして登録を申請しました。\n担当者が確認すると、「結果」や「マイページ」で見られるようになります。"];
  }
  if (!subs.length && ["入力", "新規登録", "自分で入力"].indexOf(t) >= 0 && signupOn_())
    return ["はじめに、お名前・所属・電話番号の登録をお願いします。登録がすむと、測定結果を入力できます。\n" + pageUrl_(uid, "register") + "\n（他の人に共有しないでください）"];
  if (!subs.length) {
    noteRequest_(uid, "", t);
    return ["まだ登録されていません。\n次のどれかの形で送ってください。\n・登録（お名前・所属・電話番号を、ご自分で登録できます）\n・測定のあとに出るQRコードを読み取る\n・本人登録 お名前（担当者が確認して登録します）\n・本人登録 123456（担当者から6桁のコードを受け取っている場合）"];
  }
  const multi = subs.length > 1;
  const askWho = cmd => ["誰の結果ですか？ 名前も一緒に送ってください。\n例: " + cmd + " " + subs[0] + "\n\n登録中:\n" + list];
  let mm;
  if ((mm = t.match(/^(結果|自分|最新)(?:\s|$)(.*)$/))) {
    if (!multi) return resultFor_(subs[0]).concat(["推移グラフや過去の結果は「マイページ」で見られます。"]);
    const who = pickSubj_(subs, mm[2]);
    if (who) return resultFor_(who);
    if (subs.length > 5) return askWho("結果");
    const out = []; subs.forEach(x => resultFor_(x).forEach(y => out.push(y)));
    if (out.length < 5) out.push("「結果 名前」で1人分だけ見られます。推移や過去の結果は「マイページ」で。");
    return out;
  }
  if (t === "入力" || t === "自分で入力") return ["自分の測定結果を入力するページはこちら（他の人に共有しないでください）\n" + pageUrl_(uid, "self") + (multi ? "\n開くと、入力する人を選べます。" : "")];
  if (t === "マイページ" || t === "ページ") return ["マイページはこちら（他の人に共有しないでください）\n" + myUrl_(uid) + (multi ? "\n開くと、上の「見る人」で切り替えられます。" : "")];
  if (t.indexOf("前回比") === 0) {
    if (!multi) return diffFor_(subs[0]);
    const who = pickSubj_(subs, t.slice(3));
    return who ? diffFor_(who) : askWho("前回比");
  }
  if (t.indexOf("推移") === 0) {
    const rest = t.slice(2);
    if (!multi) return trendFor_(subs[0], words_(rest), true);
    const who = pickSubj_(subs, rest);
    if (!who) return askWho("推移");
    const item = normLabel_(rest).replace(normLabel_(who), "");
    return trendFor_(who, item ? [item] : [], true);
  }
  return [multi
    ? "「入力」: 結果を自分で入力\n「結果」: 全員の最新の結果\n「結果 名前」: 1人分の結果\n「マイページ」: 過去の結果と推移\n「前回比 名前」: 前回との差\n「推移 名前 握力右」: 項目ごとの推移"
    : "「入力」: 結果を自分で入力\n「結果」: 最新の結果\n「マイページ」: 過去の結果と推移\n「前回比」: 前回との差\n「推移 握力右」: 項目ごとの推移"];
}
// マイページ用データ（本人の分だけ返す。全体の値は、5人以上いるときの集計のみ）
function apiMy(t, who) {
  const uid = verify_(t), subs = linksOf_(uid);
  if (!subs.length) throw new Error("まだ登録されていません。登録がすむと、測定結果が見られます。");
  const subj = who && subs.indexOf(String(who)) >= 0 ? String(who) : subs[0];
  const all = allRecords_(), mine = all.filter(r => r.subject === subj && Object.keys(r.data).length);
  // 本人・保護者には、他の人の値（みんなの平均など）は一切返さない
  return { subject: subj, subjects: subs, selfUrl: pageUrl_(uid, "self"), items: ITEMS, records: mine.map(r => ({ at: r.at, data: r.data })), inbItems: INB, inbody: (function () { try { return inbodyOf_(subj).map(x => ({ at: x.at, subject: x.subject, age: x.age, sex: x.sex, height: x.height, v: x.v })); } catch (e) { return []; } })() };
}


/** InBody のシート（InBody・InBody保留）を消して、作り直す。取り込みずみのデータは、すべて消える。
 *  InBody 取り込みの作りを変えたあと、1回だけ実行する（「InBody照合」シートの、覚えた番号は残る）。 */
function resetInbody() {
  const ss = SpreadsheetApp.getActive();
  [INBS, INBQ].forEach(n => { const sh = ss.getSheetByName(n); if (sh) ss.deleteSheet(sh); });
  sheet_(INBS); sheet_(INBQ);
  console.log("InBody のシートを作り直しました");
}
/* ---------- InBody（体組成計のExcelを取り込む） ---------- */
function inbNum_(v) {
  if (v === null || v === undefined || v === "") return "";
  const m = String(v).normalize("NFKC").match(/-?\d+(\.\d+)?/);   // 「Level 3」→ 3
  return m ? parseFloat(m[0]) : "";
}
function inbAt_(x) {   // 「2026.12.11 16:43:29」「2026-12-11 16:43」→「2026-12-11 16:43」
  const m = String(x || "").normalize("NFKC").match(/^(\d{4})[.\-\/](\d{1,2})[.\-\/](\d{1,2})(?:\s+(\d{1,2}):(\d{2}))?/);   // 時刻がないときは 00:00
  if (!m) return "";
  const p = n => ("0" + n).slice(-2);
  return m[1] + "-" + p(m[2]) + "-" + p(m[3]) + " " + p(m[4] || 0) + ":" + (m[5] || "00");
}
function inbRows_() {
  const sh = sheet_(INBS), last = sh.getLastRow(); if (last < 1) return [];
  if (String(sh.getRange(1, 3).getValue()) !== "ID") throw new Error("InBodyシートが古い形です。Apps Script で resetInbody を1回実行してください。");
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, 6 + INB.length).getValues().filter(r => String(r[1]) !== "").map(r => {
    const v = {}; INB.forEach((it, i) => { if (r[6 + i] !== "") v[it[0]] = Number(r[6 + i]); });
    return { at: toStr_(r[0]), subject: String(r[1]), id: String(r[2] || ""), age: r[3] === "" ? "" : Number(r[3]), sex: String(r[4] || ""), height: r[5] === "" ? "" : Number(r[5]), v: v };
  });
}
function inbodyOf_(subject) { return inbRows_().filter(r => r.subject === subject).sort((a, b) => a.at < b.at ? -1 : 1); }
function inbClean_(r) {   // 画面から来た1行を、保存できる形に直す
  r = r || {};
  const at = inbAt_(r.at); if (!at) return null;
  const v = {}; INB.forEach(it => { const n = inbNum_(r.v && r.v[it[0]]); if (n !== "" && isFinite(n)) v[it[0]] = n; });
  if (!Object.keys(v).length) return null;
  const age = inbNum_(r.age), height = inbNum_(r.height), sex = /^[MF]$/i.test(String(r.sex || "")) ? String(r.sex).toUpperCase() : "";
  return { at: at, age: age === "" || age < 0 || age > 120 ? "" : age, sex: sex, height: height === "" || height < 50 || height > 250 ? "" : height, v: v };
}
// ファイルの番号（携帯番号・カルテ番号）の比べ方: 全角・空白・ハイフンを無視する
function inbId_(x) {
  const t = String(x == null ? "" : x).normalize("NFKC").replace(/[\s\-‐ー−]/g, "").toLowerCase();
  return /^[\-ー]*$/.test(t) ? "" : t;
}
function inbIds_(r) {   // 1行の「番号」: 携帯番号の欄と電話の欄（カルテ番号がどちらに入っていても拾う）
  const out = []; [r && r.id, r && r.phone, r && r.tel].forEach(x => { const t = inbId_(x); if (t && out.indexOf(t) < 0) out.push(t); });
  return out;
}
// 「この番号は、この人」の記録（カルテ番号を、いちど選べば次から自動で合う）
function inbLinks_() {
  const sh = sheet_(INBL), last = sh.getLastRow(), m = {};
  if (last >= 2) sh.getRange(2, 1, last - 1, 3).getValues().forEach(r => { const k = inbId_(r[0]); if (k && String(r[1])) m[k] = String(r[1]); });
  return m;
}
// 照合に使う材料（名簿・記録ずみの番号・取り込みずみ）をまとめて読む
function inbCtx_() {
  const ros = rosterAll_(), all = inbRows_(), have = {}, last = {}, byPhone = {}, byName = {};
  all.forEach(x => have[normLabel_(x.subject) + "|" + x.at] = 1);
  all.slice().sort((a, b) => a.at < b.at ? -1 : 1).forEach(x => last[x.subject] = x);
  const aff = {};
  ros.forEach(r => { const p = normPhone_(r.phone); if (p) (byPhone[p] = byPhone[p] || []).push(r.name); byName[normLabel_(r.name)] = r.name; aff[r.name] = r.aff || ""; });
  const known = knownSubjects_().concat(ros.map(r => r.name)); known.forEach(n => { if (!byName[normLabel_(n)]) byName[normLabel_(n)] = n; });
  const shared = {}; Object.keys(byPhone).forEach(p => { if (byPhone[p].length > 1) shared[p] = 1; });
  return { aff: aff, links: inbLinks_(), have: have, last: last, byPhone: byPhone, byName: byName, shared: shared, names: [...new Set(known)].sort((a, b) => a.localeCompare(b, "ja")) };
}
// 1行が誰の測定か（記録ずみの番号 → 電話番号 → 名前の順）。決まらなければ subject は空
function inbMatch_(cx, r, c) {
  const ids = inbIds_(r), nm = String(r.name || "").trim();
  let subject = "", how = "", cands = [];
  for (let i = 0; i < ids.length && !subject; i++) if (cx.links[ids[i]] && cx.byName[normLabel_(cx.links[ids[i]])]) { subject = cx.byName[normLabel_(cx.links[ids[i]])]; how = "記録ずみの番号"; }
  for (let i = 0; i < ids.length && !subject; i++) {
    const p = normPhone_(ids[i]), list = p && cx.byPhone[p] ? cx.byPhone[p] : [];
    if (list.length === 1) { subject = list[0]; how = "電話番号"; } else if (list.length > 1) cands = list;
  }
  if (!subject && cands.length) {   // 同じ電話番号の人が複数（兄弟など）: 名前があればそれで決める
    const hit = nm && nm !== "-" ? cands.filter(x => normLabel_(x) === normLabel_(nm)) : [];
    if (hit.length === 1) { subject = hit[0]; how = "電話番号と名前"; }
  }
  if (!subject && nm && nm !== "-" && cx.byName[normLabel_(nm)]) { subject = cx.byName[normLabel_(nm)]; how = "名前"; }
  // ファイルの氏名が、番号の持ち主と違う人のとき（番号の登録まちがいなど）は、自動で決めず、2人の候補から選んでもらう
  let conflict = false;
  const nameHit = nm && nm !== "-" ? cx.byName[normLabel_(nm)] : "";
  if (subject && how !== "名前" && how !== "電話番号と名前" && nameHit && nameHit !== subject) { conflict = true; cands = [subject, nameHit]; subject = ""; how = ""; }
  const hint = n => cx.last[n] ? "前回 " + (cx.last[n].age !== "" ? cx.last[n].age + "歳 " : "") + (cx.last[n].height !== "" ? cx.last[n].height + "cm" : "") : "";
  const prev = n => { const x = cx.last[n]; return x ? { at: x.at.slice(0, 10), weight: x.v.weight === undefined ? "" : x.v.weight, pbf: x.v.pbf === undefined ? "" : x.v.pbf } : null; };
  return {
    aff: subject ? (cx.aff[subject] || "") : "", prev: subject ? prev(subject) : null,
    subject: subject, how: how, cands: cands.map(n => ({ name: n, hint: hint(n), aff: cx.aff[n] || "", prev: prev(n) })), multi: !subject && cands.length > 1 && !conflict,
    // 「次から、この番号はこの人」を勧めるのは、1人だけの番号のとき（兄弟で共有の電話番号は勧めない）
    canLearn: ids.length > 0 && cands.length < 2 && how !== "記録ずみの番号" && !conflict, ids: ids, conflict: conflict,
  };
}
// 取り込む前の確認: 各行が誰の測定か、すでに取り込んである（または保留してある）か
function apiAdminInbodyPreview(key, rows) {
  checkAdmin_(key);
  rows = Array.isArray(rows) ? rows.slice(0, 500) : [];
  const cx = inbCtx_(), pend = {}; pendRows_().forEach(x => pend[x.key] = 1);
  return {
    names: cx.names,
    rows: rows.map(r => {
      const c = inbClean_(r); if (!c) return { ok: false };
      const m = inbMatch_(cx, r, c);
      return Object.assign(m, { ok: true, at: c.at, dup: !!(m.subject && cx.have[normLabel_(m.subject) + "|" + c.at]), pending: !m.subject && !!pend[pendKey_(r, c.at)] });
    }),
  };
}
// 取り込む: 管理者が決めた人（名簿にいる人）へ保存する。同じ人・同じ日時は2回入らない。
//  subject が空で pending が true の行は、「保留」に入れて、あとで人を決める
//  learn が true の行は、その行の番号を「この人の番号」として記録する
function apiAdminInbodyImport(key, items) {
  checkAdmin_(key);
  items = Array.isArray(items) ? items.slice(0, 500) : [];
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const res = { added: 0, dup: 0, bad: 0, learned: 0, pending: 0 }, cx = inbCtx_(), pend = {}; pendRows_().forEach(x => pend[x.key] = 1);
    const toInb = [], toPend = [], learn = {};
    items.forEach(it => {
      const c = inbClean_(it && it.row); if (!c) { res.bad++; return; }
      const subj = cx.byName[normLabel_(it.subject)];
      if (!it.subject && it.pending) {
        const k = pendKey_(it.row, c.at);
        if (pend[k]) { res.dup++; return; }
        pend[k] = 1; res.pending++; toPend.push(pendLine_(it.row, c)); return;
      }
      if (!subj) { res.bad++; return; }
      if (it.learn) inbIds_(it.row).forEach(id => { learn[id] = subj; });
      const k = normLabel_(subj) + "|" + c.at;
      if (cx.have[k]) { res.dup++; return; }
      cx.have[k] = 1; res.added++; toInb.push(inbLine_(subj, c, inbIds_(it.row)[0]));
    });
    inbAppend_(sheet_(INBS), toInb); inbAppend_(sheet_(INBQ), toPend);
    res.learned = inbLearn_(learn);
    return res;
  } finally { lock.releaseLock(); }
}
function inbLine_(subj, c, id) { return [c.at, subj, id && !normPhone_(id) ? id : "", c.age, c.sex, c.height].concat(INB.map(i => c.v[i[0]] === undefined ? "" : c.v[i[0]])); }
function pendLine_(r, c) { const ids = inbIds_(r); return [ids[0] || "", ids[1] || "", String(r.name || "").trim(), c.sex, c.age, c.height, c.at].concat(INB.map(i => c.v[i[0]] === undefined ? "" : c.v[i[0]])); }
function pendKey_(r, at) { return inbIds_(r).join(",") + "|" + normLabel_(String(r.name || "")) + "|" + at; }
function inbAppend_(sh, lines) {
  if (!lines.length) return;
  const r0 = sh.getLastRow() + 1; sh.getRange(r0, 1, lines.length, 2).setNumberFormat("@"); sh.getRange(r0, 1, lines.length, lines[0].length).setValues(lines);
}
function inbLearn_(learn) {   // 兄弟で共有の電話番号は覚えない
  const cx = inbCtx_(), ids = Object.keys(learn).filter(id => !(normPhone_(id) && cx.shared[normPhone_(id)]));
  if (!ids.length) return 0;
  const ls = sheet_(INBL), lastR = ls.getLastRow(), exist = {}, now = now_();
  if (lastR >= 2) ls.getRange(2, 1, lastR - 1, 1).getValues().forEach((r, i) => exist[inbId_(r[0])] = i + 2);
  ids.forEach(id => {
    if (exist[id]) ls.getRange(exist[id], 2, 1, 2).setValues([[learn[id], now]]);
    else { const r0 = ls.getLastRow() + 1; ls.getRange(r0, 1, 1, 1).setNumberFormat("@"); ls.getRange(r0, 1, 1, 3).setValues([[id, learn[id], now]]); }
  });
  return ids.length;
}
// ---- 保留（まだ誰の測定か決まっていないデータ） ----
function pendRows_() {
  const sh = sheet_(INBQ), last = sh.getLastRow(); if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, 7 + INB.length).getValues().map((r, i) => {
    if (String(r[6]) === "") return null;
    const v = {}; INB.forEach((it, j) => { if (r[7 + j] !== "") v[it[0]] = Number(r[7 + j]); });
    const row = { phone: String(r[0]), tel: String(r[1]), name: String(r[2]) };
    const at = toStr_(r[6]);
    return { key: pendKey_(row, at), row: i + 2, phone: row.phone, tel: row.tel, name: row.name, sex: String(r[3] || ""), age: r[4] === "" ? "" : Number(r[4]), height: r[5] === "" ? "" : Number(r[5]), at: at, v: v };
  }).filter(Boolean);
}
// 保留の一覧（候補つき）
function apiAdminInbodyPending(key) {
  checkAdmin_(key);
  const cx = inbCtx_();
  return {
    names: cx.names, items: INB,
    rows: pendRows_().map(x => {
      const m = inbMatch_(cx, x, x), out = { key: x.key, at: x.at, name: x.name, sex: x.sex, age: x.age, height: x.height, phone: x.phone, tel: x.tel, v: x.v };
      return Object.assign(out, { subject: m.subject, how: m.how, cands: m.cands, multi: m.multi, canLearn: m.canLearn, aff: m.aff, prev: m.prev, conflict: m.conflict });
    }),
  };
}
function pendDelete_(keys) {   // 指定の保留を消す（下の行から消して、行番号がずれないようにする）
  const set = {}; keys.forEach(k => set[k] = 1);
  pendRows_().filter(x => set[x.key]).sort((a, b) => b.row - a.row).forEach(x => sheet_(INBQ).deleteRow(x.row));
}
// 保留から、人を決めて取り込む。items: [{key, subject, learn}]（subject が空なら、そのまま保留）
function apiAdminInbodyAssign(key, items) {
  checkAdmin_(key);
  items = Array.isArray(items) ? items.slice(0, 500) : [];
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const res = { added: 0, dup: 0, bad: 0, learned: 0 }, cx = inbCtx_(), byKey = {}, done = [], toInb = [], learn = {};
    pendRows_().forEach(x => byKey[x.key] = x);
    items.forEach(it => {
      const x = byKey[it && it.key], subj = cx.byName[normLabel_(it && it.subject)];
      if (!x || !subj) { res.bad++; return; }
      const c = inbClean_({ at: x.at, age: x.age, sex: x.sex, height: x.height, v: x.v }); if (!c) { res.bad++; return; }
      if (it.learn) inbIds_(x).forEach(id => { learn[id] = subj; });
      done.push(x.key);
      const k = normLabel_(subj) + "|" + c.at;
      if (cx.have[k]) { res.dup++; return; }
      cx.have[k] = 1; res.added++; toInb.push(inbLine_(subj, c, inbIds_(x)[0]));
    });
    inbAppend_(sheet_(INBS), toInb); pendDelete_(done);
    res.learned = inbLearn_(learn);
    return res;
  } finally { lock.releaseLock(); }
}
// 保留を、名簿・覚えた番号でもういちど照合して、決まったものを自動で取り込む
function apiAdminInbodyRematch(key) {
  checkAdmin_(key);
  const cx = inbCtx_(), items = [];
  pendRows_().forEach(x => { const m = inbMatch_(cx, x, x); if (m.subject) items.push({ key: x.key, subject: m.subject }); });
  const r = items.length ? apiAdminInbodyAssign(key, items) : { added: 0, dup: 0, bad: 0, learned: 0 };
  return { matched: items.length, added: r.added, dup: r.dup };
}
function apiAdminInbodyDiscard(key, keys) {
  checkAdmin_(key);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try { pendDelete_(Array.isArray(keys) ? keys : []); } finally { lock.releaseLock(); }
  return true;
}
// 記録ずみの「番号→人」の一覧と、記録を消す
function apiAdminInbodyLinks(key) {
  checkAdmin_(key);
  const sh = sheet_(INBL), last = sh.getLastRow();
  return last < 2 ? [] : sh.getRange(2, 1, last - 1, 3).getValues().filter(r => String(r[0]) !== "").map(r => ({ id: String(r[0]), subject: String(r[1]), at: toStr_(r[2]) }));
}
function apiAdminInbodyUnlink(key, id) {
  checkAdmin_(key);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = sheet_(INBL), last = sh.getLastRow(), k = inbId_(id);
    for (let r = last; r >= 2; r--) if (inbId_(sh.getRange(r, 1).getValue()) === k) sh.deleteRow(r);
  } finally { lock.releaseLock(); }
  return true;
}
// 取り込みずみの1件を、別の人に付け替える／削除する（人違いで入れたとき）
function inbFindRow_(sh, subject, at) {
  const last = sh.getLastRow(); if (last < 2) return 0;
  const vals = sh.getRange(2, 1, last - 1, 2).getValues();
  for (let i = 0; i < vals.length; i++) if (toStr_(vals[i][0]) === at && normLabel_(String(vals[i][1])) === normLabel_(subject)) return i + 2;
  return 0;
}
function apiAdminInbodyMove(key, subject, at, newSubject) {
  checkAdmin_(key);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const cx = inbCtx_(), to = cx.byName[normLabel_(newSubject)];
    if (!to) throw new Error("その名前の人が、名簿にいません");
    const sh = sheet_(INBS), r = inbFindRow_(sh, subject, at);
    if (!r) throw new Error("その測定データが見つかりません（すでに変更されたかもしれません）");
    if (normLabel_(to) === normLabel_(subject)) return true;
    if (cx.have[normLabel_(to) + "|" + at]) throw new Error(to + " さんには、同じ日時のデータがすでにあります");
    sh.getRange(r, 2).setNumberFormat("@").setValue(to);
  } finally { lock.releaseLock(); }
  return true;
}
function apiAdminInbodyDelete(key, subject, at) {
  checkAdmin_(key);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = sheet_(INBS), r = inbFindRow_(sh, subject, at);
    if (!r) throw new Error("その測定データが見つかりません（すでに変更されたかもしれません）");
    sh.deleteRow(r);
  } finally { lock.releaseLock(); }
  return true;
}
function apiAdminInbody(key) {
  checkAdmin_(key);
  return { items: INB, rows: inbRows_() };
}

/* ---------- 管理画面: 記録の修正・削除・名前の変更 ---------- */
function recRow_(id) {
  const v = sheet_(REC).getRange(1, 1, Math.max(1, sheet_(REC).getLastRow()), 3).getValues();
  for (let i = 1; i < v.length; i++) if (String(v[i][0]) === String(id) && v[i][2] !== "") return i + 1;   // 削除済みの行は対象外
  throw new Error("この記録が見つかりません。画面を読み込み直してください。");
}
function cleanName_(x) {
  const n = String(x || "").trim();
  if (!n || n.length > 50 || /[\u0000-\u001f<>&"]/.test(n)) throw new Error("お名前を入力してください（50文字まで）。");
  return n;
}
function apiAdminRecordUpdate(key, id, patch) {
  checkAdmin_(key);
  const subject = cleanName_(patch && patch.subject), at = String((patch && patch.at) || "");
  if (!/^\d{4}-\d{2}-\d{2} \d{2}:\d{2}$/.test(at)) throw new Error("測定日時は「2026-12-07 14:30」の形で入力してください。");
  const c = clean_({ subject: subject, data: (patch && patch.data) || {} }), cnt = Object.keys(c.data).length;
  if (!cnt) throw new Error("1つ以上の項目が必要です。記録をなくすときは「削除」を使ってください。");
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = sheet_(REC), row = recRow_(id), orig = String(sh.getRange(row, 4).getValue());
    const suf = [orig.indexOf("本人入力") >= 0 ? "本人入力" : "", "修正済み"].filter(Boolean).join("・");
    const vals = [at, subject, (cnt === N ? "完了" : "一部未入力") + "（" + suf + "）"].concat(ITEMS.map(i => c.data[i[0]] === undefined ? "" : c.data[i[0]]));
    sh.getRange(row, 2, 1, vals.length).setValues([vals]);
    const aff = String((patch && patch.aff) || "");
    sh.getRange(row, AFF_COL).setValue(AFFILS.indexOf(aff) >= 0 ? aff : "");
  } finally { lock.releaseLock(); }
  return { ok: true };
}
// 削除した記録は「削除済み」シートに残す（元に戻したいときは、そこから行を戻せます）
function apiAdminRecordDelete(key, id) {
  checkAdmin_(key);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = sheet_(REC), row = recRow_(id), width = sh.getLastColumn();
    const orig = sh.getRange(row, 1, 1, width).getValues()[0];
    const ss = ss_(); let dl = ss.getSheetByName(DEL);
    if (!dl) { dl = ss.insertSheet(DEL); dl.getRange(1, 1).setValue("削除日時（以降は、削除した行の中身）"); dl.getRange("C:D").setNumberFormat("@"); }
    dl.appendRow([now_()].concat(orig));
    sh.getRange(row, 2, 1, width - 1).clearContent();
  } finally { lock.releaseLock(); }
  return { ok: true };
}
// 名前を変更（merge=true なら、すでにある名前に統合する）
function apiAdminRename(key, from, to, merge) {
  checkAdmin_(key);
  from = String(from || ""); to = cleanName_(to);
  if (!from) throw new Error("変更する人を選んでください。");
  if (to === from) throw new Error("名前が変わっていません。");
  if (normLabel_(to) !== normLabel_(from) && nameTaken_(to) && !merge) throw new Error("EXISTS");
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  let n = 0;
  try {
    const swap = (sh, col) => {
      const last = sh.getLastRow(); if (last < 2) return;
      const rg = sh.getRange(2, col, last - 1, 1), v = rg.getValues();
      v.forEach(r => { if (String(r[0]) === from) { r[0] = to; n++; } });
      rg.setValues(v);
    };
    swap(sheet_(REC), 3); swap(sheet_(LINK), 2); swap(sheet_(INV), 2); swap(sheet_(ROS), 1); rosterDedupe_();
  } finally { lock.releaseLock(); }
  return { ok: true, n: n };
}

// 名前の統合などで、名簿に同じ人が2行できたら、あとの行を消す
function rosterDedupe_() {
  const sh = sheet_(ROS), last = sh.getLastRow(); if (last < 3) return;
  const v = sh.getRange(2, 1, last - 1, 1).getValues(), seen = {}, del = [];
  v.forEach((r, i) => { const k = normLabel_(String(r[0])); if (seen[k]) del.push(i + 2); else seen[k] = 1; });
  del.reverse().forEach(row => sh.deleteRow(row));
}

/* ---------- 管理画面: 名簿 ---------- */
// 名前を1行に1人ずつ、まとめて登録する（Excelの列を貼り付けてもよい）
function apiAdminRosterAdd(key, text, aff) {
  checkAdmin_(key);
  const lines = String(text || "").split(/\r?\n/).map(x => x.trim()).filter(Boolean);
  if (!lines.length) throw new Error("名前を入力してください。");
  if (lines.length > 200) throw new Error("一度に登録できるのは200人までです。");
  const added = [], skipped = [], bad = [];
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    lines.forEach(x => {
      let nm; try { nm = cleanName_(x); } catch (e) { bad.push(x); return; }
      if (nm.length > 30) { bad.push(x); return; }
      if (rosterAdd_(nm, aff, "管理者")) added.push(nm); else skipped.push(nm);
    });
  } finally { lock.releaseLock(); }
  return { ok: true, added: added, skipped: skipped, bad: bad };
}
function apiAdminRosterAff(key, name, aff) {
  checkAdmin_(key);
  name = String(name || ""); const a = AFFILS.indexOf(aff) >= 0 ? aff : "";
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    let row = rosterRow_(name);
    if (!row) { rosterAdd_(name, a, "管理者"); row = rosterRow_(name); }   // 記録だけある人も、名簿に入れる
    if (row) sheet_(ROS).getRange(row, 2).setValue(a);
  } finally { lock.releaseLock(); }
  return { ok: true };
}
function apiAdminRosterPhone(key, name, phone) {
  checkAdmin_(key);
  name = String(name || ""); const raw = String(phone || "").trim(), p = raw === "" ? "" : normPhone_(raw);
  if (raw !== "" && !p) throw new Error("電話番号を確認してください（例: 090-1234-5678）。");
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    let row = rosterRow_(name);
    if (!row) { rosterAdd_(name, "", "管理者"); row = rosterRow_(name); }
    if (row) { const c = sheet_(ROS).getRange(row, 5); c.setNumberFormat("@"); c.setValue(p); }
  } finally { lock.releaseLock(); }
  return { ok: true };
}
// 名簿から消す（記録のある人は消せない。記録の削除は「記録の修正」で）
function apiAdminRosterRemove(key, name) {
  checkAdmin_(key);
  name = String(name || "");
  if (allRecords_().some(r => r.subject === name && Object.keys(r.data).length)) throw new Error("測定記録のある人は、名簿から消せません。");
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try { const row = rosterRow_(name); if (row) sheet_(ROS).deleteRow(row); } finally { lock.releaseLock(); }
  return { ok: true };
}

/* ---------- 管理画面: 本人リンク ---------- */
function apiAdminIssue(key, subject) {
  checkAdmin_(key);
  subject = String(subject || "").trim();
  if (!subject) throw new Error("被験者を選んでください");
  return issueInvite_(subject);
}
function apiAdminLinks(key) {
  checkAdmin_(key);
  const nowS = now_();
  const links = sheet_(LINK).getDataRange().getValues().slice(1).filter(r => r[0]).map(r => ({
    uid: String(r[0]), mask: String(r[0]).slice(0, 5) + "…" + String(r[0]).slice(-4), subject: String(r[1]), at: toStr_(r[2]), how: String(r[3] || "") }));
  const invites = sheet_(INV).getDataRange().getValues().slice(1).filter(r => r[0] && !r[3] && toStr_(r[2]) >= nowS).map(r => ({
    code: String(r[0]), subject: String(r[1]), expires: toStr_(r[2]) }));
  const requests = sheet_(REQ).getDataRange().getValues().slice(1).filter(r => r[0]).map(r => ({
    uid: String(r[0]), mask: String(r[0]).slice(0, 5) + "…" + String(r[0]).slice(-4), name: String(r[1]), claimed: String(r[2]), msg: String(r[3]), at: toStr_(r[4]) }));
  return { links: links, invites: invites, requests: requests };
}
function apiAdminApprove(key, uid, subject) {
  checkAdmin_(key);
  subject = String(subject || "").trim();
  if (!uid || !subject) throw new Error("被験者を選んでください");
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try { linkUser_(uid, subject, "承認"); } finally { lock.releaseLock(); }
  pushText_(uid, subject + "さんとして登録しました。\n「結果」で最新の結果、「マイページ」で一覧と推移が見られます。");
  return { ok: true };
}
function apiAdminReject(key, uid) {
  checkAdmin_(key);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try { removeRequest_(uid); } finally { lock.releaseLock(); }
  return { ok: true };
}
function apiAdminUnlink(key, uid, subject) {
  checkAdmin_(key);
  subject = String(subject || "");
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = sheet_(LINK), v = sh.getDataRange().getValues();
    for (let i = v.length - 1; i >= 1; i--) if (v[i][0] === uid && (!subject || String(v[i][1]) === subject)) sh.deleteRow(i + 1);
  } finally { lock.releaseLock(); }
  return { ok: true };
}
