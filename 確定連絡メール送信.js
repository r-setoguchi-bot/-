// ===== 年末年始の回収日程の「確定のお知らせ」メール =====
// 運用のスプレッドシートの「確定日程（お客様連絡用）」タブの値をもとに、お客様に、確定した回収日を、表で知らせる。
// （12/30〜1/3 は店舗別シートに連動。12/28・12/29・1/4 は対象の店舗だけ、今年のフォーム回答の値を入れてある）
// 送信元は、案内メールと同じ（Microsoft Graph、MS_MAIL_SENDER）。HTML（表）とテキストの両方を作り、HTML で送る。
// 宛先は「リスト」のメールアドレス（案内メールを送ったアドレス）。同じアドレスのお客様は、1通にまとめる。
//
// 使い方:
//   1. listConfirmMailTargets を実行 → 「確定連絡 対象一覧」シートに、宛先ごとの内容と「要確認」を書き出す（お客様には送らない）
//      ・「要確認」が空の行は、「送信」列に ○ が入る。要確認の行は、確認して、送ってよければ ○ を手で入れる
//      ・シートの値を直したあとは、もう一度実行すれば作り直せる（送信済みの宛先は、送信記録で二重送信を防ぐ）
//   2. sendTestConfirmMails を実行 → 先頭の数件分を、INVITE_TEST_TO のアドレスだけに送る（文面と表を確認する）
//   3. スクリプトプロパティ CONFIRM_MAIL_MODE に on を入れて、startConfirmMails を実行（時間切れで残ったら、もう一度実行）
//      「送信」列が ○ の行だけ送る。1通ごとに「確定連絡 送信記録」シートに記録して、同じ宛先には二重に送らない
//   4. 送り終わったら、CONFIRM_MAIL_MODE を削除する

const CONF_OPS_SPREADSHEET_ID = "1Vmk9QL4rHjSWZZr4I-mXX0vGPdfbDf2kMLOQmCvo3kU";      // 運用のスプレッドシート（店舗別・手入力データ）
const CONF_VENDOR_SPREADSHEET_ID = "1u0pI_y7vJmWJEh0EWXRkdh76CRpKUaVfkWo7u1uuo6c";   // 【業者連絡用】（送付先一覧）
const CONF_STORE_SHEET_NAME = "店舗別(顧客からの回答入力)";
const CONF_HAND_SHEET_NAME = "手入力データ";
const CONF_SCHEDULE_SHEET_NAME = "確定日程（お客様連絡用）";   // メールの回収日は、このタブの値を使う
const CONF_VENDOR_LIST_SHEET_NAME = "送付先一覧";
const CONF_ADDRESS_CHANGE_SHEET_NAME = "最終送付先アドレス変更店舗";   // A列 店舗名、C列 変更後の送信先アドレス（運用のスプレッドシート）
const CONF_TARGET_SHEET_NAME = "確定連絡 対象一覧";
const CONF_LOG_SHEET_NAME = "確定連絡 送信記録";
const CONF_MODE_PROPERTY = "CONFIRM_MAIL_MODE";
const CONF_TIME_LIMIT_MS = 4.5 * 60 * 1000;
const CONF_TEST_COUNT = 3;
// この業者の店舗を含む宛先は、いったん送らない（要確認に「保留」と出る）
const CONF_HOLD_VENDORS = [];   // 野口興業の保留は 12/17 に解除
// 個別に連絡するお客様（契約者名の一部。要確認に「個別対応」と出る）
const CONF_INDIVIDUAL_CUSTOMERS = ["鶏ヤロー", "ＤｉｎｅＶｉｔａ", "ダイニングイノベーション"];
// 送らない店舗（郵送のお客様など。対象一覧にも出さない）
const CONF_SKIP_STORES = ["元祖豚丼屋ＴＯＮＴＯＮ 足立店", "そば うどん大谷"];
// 店舗ごとの送信先アドレスの指定（リストで名前が合わない店舗など）。「最終送付先アドレス変更店舗」タブの次に優先
const CONF_EMAIL_OVERRIDES = {
  "ＤＡＭＤＥＥ ＴＯＫＹＯ ＨＡＩＲ ＬＯＵＮＧＥ 船橋店": "damdeebackoffice@gmail.com",   // 他のDAMDEEの店舗と同じ宛先
  "楊國福 高円寺店": "yangguofu0775@gmail.com",   // kintone のアドレス
  "ディーツフードプランニング株式会社": "soumu@deats.co.jp"   // リストは「メール不通」。店舗別・kintone のアドレス
};
// イーブライトの 12/28・12/29 の料金
const CONF_EBRIGHT_EXTRA_FEE = "3,000円";

const CONF_SUBJECT = "【株式会社クリメン】年末年始（12/30〜1/3）特別回収の日程確定のお知らせ";
const CONF_PERIOD_TEXT = "2026年12月30日(水)から2027年1月3日(日)";

// 店舗別シートの列（0始まり）
const CONF_S = { no: 7, name: 8, company: 9, vendor: 12, note: 26, d1230: 29, d1231: 30, d0102: 32, d0103: 33, d0104: 34, mailOrPost: 43, pref: 45, bldg: 46, email: 47 };
// 手入力データの列（0始まり）
const CONF_H = { no: 7, name: 8, receivedAt: 15, method: 16, receiver: 17, note: 26 };
// 「確定日程（お客様連絡用）」タブの列（0始まり）。店舗は 契約番号＋店名 で店舗別シートと突き合わせる
const CONF_T = { no: 0, name: 1, vendor: 3, diff: 13 };
const CONF_T_DAYS = [
  { col: 4, key: 1228, label: "12月28日(月)", short: "12/28" },
  { col: 5, key: 1229, label: "12月29日(火)", short: "12/29" },
  { col: 6, key: 1230, label: "12月30日(水)", short: "12/30" },
  { col: 7, key: 1231, label: "12月31日(木)", short: "12/31" },
  { col: 8, key: 1301, label: "1月1日(金)", short: "1/1" },
  { col: 9, key: 1302, label: "1月2日(土)", short: "1/2" },
  { col: 10, key: 1303, label: "1月3日(日)", short: "1/3" },
  { col: 11, key: 1304, label: "1月4日(月)", short: "1/4" }
];
// 回答集計の列（0始まり）
const CONF_A = { name: 0, d1230: 3, d1231: 4, d0102: 6, d0103: 7, d1229: 20, d0104: 21 };

const CONF_LOG_HEADER = ["宛先", "契約者", "対象店舗", "結果", "日時"];
const CONF_TARGET_HEADER = ["宛先", "契約者", "店舗数", "特別回収ありの店舗数", "店舗", "業者と依頼書の状況", "要確認", "送信", "内容（JSON・編集しない）"];

// kintone の契約管理から、店舗名 → 送信先アドレスと店舗の住所（契約住所）。kintoneリスト作成.js の関数を使う
function confKintoneEmails_() {
  const config = klistGetKintoneConfig();
  const codes = klistResolveFieldCodes(config);
  const byName = {};
  klistFetchRecords(config, codes).forEach(rec => {
    const name = confNorm_(klistValue(rec, codes.storeName));
    if (!name) return;
    const picked = klistPickEmail(codes.emails.map(e => ({ label: e.label, raw: klistValue(rec, e.code) })));
    const address = klistBuildAddress(rec);   // 契約の住所（店舗の住所）。送付先別の住所は使わない
    if (!picked.email && !address) return;
    const active = klistValue(rec, codes.contractType) === KLIST_TARGET_CONTRACT_TYPE;
    if (!byName[name] || (active && !byName[name].active)) byName[name] = { email: picked.email || "", address: address, active: active };
  });
  return byName;
}

function confNorm_(text) { return String(text || "").normalize("NFKC").replace(/\s/g, ""); }
function confVendorKey_(text) { return confNorm_(text).replace(/株式会社|有限会社|合同会社|【追加[^】]*】/g, ""); }

// 店舗1件の回収日（日付順）。「確定日程（お客様連絡用）」タブの1行から作る。
// ○ と × の日だけメールに出す（ー はその店舗に関係ない日なので出さない。未回答は要確認）。fee は ○ の日の料金
function confStoreDays_(tabRow) {
  const v = String(tabRow[CONF_T.vendor] || "");
  const name = tabRow[CONF_T.name];
  const baseFee = FORM_VENDOR_FEES[v] || FORM_DEFAULT_FEE;
  const flags = [];
  const days = [];
  CONF_T_DAYS.forEach(d => {
    const cell = String(tabRow[d.col] || "").trim();
    if (cell === "ー" || cell === "") return;
    if (cell !== "○" && cell !== "×") { flags.push(`${d.short}が${cell}（${name}）`); return; }
    let fee = baseFee;
    if (d.key === 1229 && v.indexOf("光栄和") !== -1) fee = (EXTRA_DATE_VENDOR_FEES["12月29日(火)"] || {})["光栄和"] || baseFee;
    if ((d.key === 1228 || d.key === 1229) && v.indexOf("イーブライト") !== -1) {
      fee = CONF_EBRIGHT_EXTRA_FEE;
    }
    days.push({ key: d.key, label: d.label, cell: cell, fee: fee });
  });
  if (tabRow[CONF_T.diff]) flags.push(`業者への依頼と違う：${tabRow[CONF_T.diff]}（${name}）`);
  return { days: days, flags: flags };
}

// 1. 対象を作って、「確定連絡 対象一覧」に書き出す
function listConfirmMailTargets() {
  const ss = invGetSpreadsheet();
  const ops = SpreadsheetApp.openById(CONF_OPS_SPREADSHEET_ID);
  const stores = ops.getSheetByName(CONF_STORE_SHEET_NAME).getDataRange().getDisplayValues();
  const scheduleSheet = ops.getSheetByName(CONF_SCHEDULE_SHEET_NAME);
  if (!scheduleSheet) throw new Error(`「${CONF_SCHEDULE_SHEET_NAME}」タブが見つかりません。`);
  const schedule = scheduleSheet.getDataRange().getDisplayValues();
  const scheduleByKey = {};   // 契約番号＋店名 → タブの行（店舗別シートに行が足されても、ずれないように）
  schedule.slice(2).forEach(r => { if (r[CONF_T.name]) scheduleByKey[r[CONF_T.no] + confNorm_(r[CONF_T.name])] = r; });
  const list = ss.getSheetByName(INV_LIST_SHEET_NAME).getDataRange().getDisplayValues();
  const changeSheet = ops.getSheetByName(CONF_ADDRESS_CHANGE_SHEET_NAME);
  const changed = {};   // 店舗名 → 変更後のアドレス（表の最初の空行まで）
  if (changeSheet) {
    const rowsC = changeSheet.getDataRange().getDisplayValues();
    for (let i = 1; i < rowsC.length && rowsC[i][0]; i++) if (/@/.test(rowsC[i][2])) changed[confNorm_(rowsC[i][0])] = String(rowsC[i][2]).trim();
  }
  const vendorList = SpreadsheetApp.openById(CONF_VENDOR_SPREADSHEET_ID).getSheetByName(CONF_VENDOR_LIST_SHEET_NAME).getDataRange().getDisplayValues();

  // 業者ごとの、依頼書の送信状況（【追加分】は、別に持つ）
  const vendorStatus = {}, addStatus = {};
  vendorList.slice(1).forEach(r => {
    if (!r[1]) return;
    const target = /^【追加/.test(String(r[1])) ? addStatus : vendorStatus;
    target[confVendorKey_(r[1])] = r[4] === "送信済" ? "送付済" : "未送付";
  });
  const listByName = {};
  list.slice(1).forEach(r => { if (r[0]) (listByName[confNorm_(r[0])] = listByName[confNorm_(r[0])] || []).push(r); });
  const individual = CONF_INDIVIDUAL_CUSTOMERS.map(confNorm_);
  const skip = CONF_SKIP_STORES.map(confNorm_);
  const overrides = {};
  Object.keys(CONF_EMAIL_OVERRIDES).forEach(k => { overrides[confNorm_(k)] = CONF_EMAIL_OVERRIDES[k]; });
  const clean = v => /^#N\/A$|^#REF!$/.test(String(v).trim()) ? "" : String(v || "").trim();
  // 契約番号のある店舗の名前（12月新規の行と同じ店舗が、契約番号つきでもう1行ある場合は、新規の行を使わない）
  const numberedNames = {};
  stores.slice(2).forEach(s => { if (s[CONF_S.no] && s[CONF_S.no] !== "新規") numberedNames[confNorm_(s[CONF_S.name])] = true; });
  // 契約者ごとのアドレス（12月新規でアドレスが取れないとき、同じ契約者のアドレスが1つだけなら使う）
  // 案内メールを送ったリストのアドレスを優先し、リストにないときだけ店舗別シートのアドレスを見る
  const listEmailsByCustomer = {}, storeEmailsByCustomer = {};
  const addCustomerEmail = (map, c, e) => { c = confNorm_(c); e = clean(e); if (!c || !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(e) || /dummy@/.test(e)) return; (map[c] = map[c] || {})[e.toLowerCase()] = e; };
  list.slice(1).forEach(r => addCustomerEmail(listEmailsByCustomer, r[16], r[1]));
  stores.slice(2).forEach(s => { if (s[CONF_S.mailOrPost] === "メール") addCustomerEmail(storeEmailsByCustomer, s[CONF_S.company], s[CONF_S.email]); });

  let kintoneEmails = null;   // 必要になったときだけ取る
  const kintoneEmail = name => {
    if (kintoneEmails === null) {
      try { kintoneEmails = confKintoneEmails_(); }
      catch (e) { console.warn(`kintone からアドレスを取れませんでした（シートのアドレスだけで進めます）: ${e}`); kintoneEmails = {}; }
    }
    const hit = kintoneEmails[confNorm_(name)];
    return hit ? hit.email : "";
  };
  const kintoneAddress = name => {   // 店舗の住所（kintone の契約住所）
    kintoneEmail(name);
    const hit = kintoneEmails[confNorm_(name)];
    return hit ? hit.address : "";
  };

  const groups = {}, order = [];
  stores.slice(2).forEach((s, idx) => {
    if (!s[CONF_S.no] || !s[CONF_S.name]) return;
    if (s[CONF_S.no] === "新規" && numberedNames[confNorm_(s[CONF_S.name])]) return;
    if (skip.indexOf(confNorm_(s[CONF_S.name])) !== -1) return;
    const tabRow = scheduleByKey[s[CONF_S.no] + confNorm_(s[CONF_S.name])];
    if (!tabRow) throw new Error(`「${CONF_SCHEDULE_SHEET_NAME}」に、店舗別シート${idx + 3}行目の店舗（${s[CONF_S.no]} ${s[CONF_S.name]}）がありません。店舗別シートに足した行と同じ位置に、タブにも行を足して、上の行の式をコピーしてください。`);
    const name = s[CONF_S.name], vendor = s[CONF_S.vendor];
    const hits = listByName[confNorm_(name)] || [];
    const sameVendor = hits.filter(r => confVendorKey_(r[2]) === confVendorKey_(vendor));
    const listRow = (sameVendor.length ? sameVendor : hits).length === 1 ? (sameVendor.length ? sameVendor : hits)[0] : null;
    const flags = [];

    let email = listRow ? String(listRow[1] || "").trim() : "";
    if (email && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) {   // 「メール不通」などの書き込み
      flags.push(`リストの宛先欄が「${email}」（${name}）`);
      email = "";
    }
    if (!email && !flags.length && s[CONF_S.mailOrPost] === "メール") email = clean(s[CONF_S.email]);
    const customer = (listRow && listRow[16]) || s[CONF_S.company] || "";
    if (!email && !flags.length && s[CONF_S.no] === "新規") email = kintoneEmail(name);   // 契約管理に登録済みなら、そのアドレス
    if (!email && s[CONF_S.no] === "新規") {
      const c = confNorm_(customer);
      let found = Object.values(listEmailsByCustomer[c] || {});
      if (!found.length) found = Object.values(storeEmailsByCustomer[c] || {});
      if (found.length === 1) email = found[0];
      else if (found.length > 1) flags.push(`12月新規で、同じ契約者のアドレスが複数（${found.join("、")}）`);
    }
    if (overrides[confNorm_(name)]) {
      email = overrides[confNorm_(name)];
      for (let i = flags.length - 1; i >= 0; i--) if (/^リストの宛先欄が/.test(flags[i])) flags.splice(i, 1);
    }
    if (changed[confNorm_(name)]) email = changed[confNorm_(name)];   // 送付先アドレスの変更が最優先
    // 店舗の住所：リストのR列（店舗の住所）→ kintone の契約住所。店舗別シートの住所は請求書の送付先なので使わない
    const address = (listRow && listRow[17]) || kintoneAddress(name) || "";

    const built = confStoreDays_(tabRow);
    built.flags.forEach(f => flags.push(f));

    // 依頼書の状況（12月新規の店舗は【追加分】を見る）
    const vk = confVendorKey_(vendor);
    let status = vendorStatus[vk] || "依頼書なし";
    if (s[CONF_S.no] === "新規" && addStatus[vk]) status = addStatus[vk];
    // 依頼書の状況は「業者と依頼書の状況」列に出すだけ（要確認にはしない。依頼は担当者が別途確認済み）

    // 締切後に手入力した値が優先なので、フォームの回答との違いは見ない

    const key = email ? email.toLowerCase() : `（宛先なし）${s[CONF_S.no]}${name}`;
    if (!groups[key]) { groups[key] = { email: email, customer: customer, stores: [], flags: [], vendors: {} }; order.push(key); }
    const g = groups[key];
    g.stores.push({ name: name, address: address, days: built.days });
    flags.forEach(f => g.flags.push(f));
    g.vendors[`${vendor}:${status}`] = true;
    if (!email) g.flags.push("メールアドレスなし");
    if (individual.some(c => confNorm_(customer).indexOf(c) !== -1)) g.flags.push("個別対応のお客様");
    if (CONF_HOLD_VENDORS.some(h => vendor.indexOf(h) !== -1)) g.flags.push(`保留（${vendor}のお客様）`);
  });

  const rows = order.map(key => {
    const g = groups[key];
    const flags = g.flags.filter((f, i) => g.flags.indexOf(f) === i);
    const special = g.stores.filter(st => st.days.some(d => d.cell === "○")).length;
    const payload = JSON.stringify({ customer: g.customer, stores: g.stores });
    return [g.email, g.customer, g.stores.length, special, g.stores.map(st => st.name).join("\n"), Object.keys(g.vendors).join("\n"), flags.join("\n"), flags.length ? "" : "○", payload];
  });
  rows.sort((a, b) => (a[6] === "") - (b[6] === "") || String(a[1]).localeCompare(String(b[1]), "ja"));

  let out = ss.getSheetByName(CONF_TARGET_SHEET_NAME);
  if (!out) out = ss.insertSheet(CONF_TARGET_SHEET_NAME);
  out.clear();
  out.getRange(1, 1, 1, CONF_TARGET_HEADER.length).setValues([CONF_TARGET_HEADER]);
  if (rows.length) out.getRange(2, 1, rows.length, CONF_TARGET_HEADER.length).setValues(rows);
  const flagged = rows.filter(r => r[6]).length;
  console.log(`確定連絡の対象: ${rows.length} 通（店舗 ${rows.reduce((n, r) => n + r[2], 0)} 件）。要確認 ${flagged} 通、すぐ送れる ${rows.length - flagged} 通。「${CONF_TARGET_SHEET_NAME}」シートに書き出しました（お客様には送っていません）。`);
}

function confTargets_() {
  const sheet = invGetSpreadsheet().getSheetByName(CONF_TARGET_SHEET_NAME);
  if (!sheet || sheet.getLastRow() < 2) throw new Error(`先に listConfirmMailTargets を実行して、「${CONF_TARGET_SHEET_NAME}」を作ってください。`);
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, CONF_TARGET_HEADER.length).getDisplayValues()
    .map(r => ({ email: String(r[0] || "").trim(), customer: r[1], storeNames: String(r[4]).split("\n"), send: r[7] === "○", data: JSON.parse(r[8]) }));
}

// 宛先1件分の、件名・テキスト・HTML を作る
function confBuildMail_(target) {
  const esc = text => String(text).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  const feeText = days => {
    const fees = [];
    days.filter(d => d.cell === "○").forEach(d => {
      let f = fees.filter(x => x.fee === d.fee)[0];
      if (!f) { f = { fee: d.fee, labels: [] }; fees.push(f); }
      f.labels.push(d.label);
    });
    if (fees.length === 0) return "特別回収はございません";
    if (fees.length === 1) return `特別回収料金：${fees[0].fee}／1日`;
    return "特別回収料金：" + fees.map(f => `${f.labels.join("・")} ${f.fee}`).join("、") + "（1日あたり）";
  };
  const customer = target.data.customer;
  const stores = target.data.stores;
  const notice = "【ご注意】回収は、各回収日の当日の早朝から午前中に伺います。";

  const lines = ["ご担当者 様", "", "平素より大変お世話になっております。株式会社クリメンです。",
    "年末年始の特別回収につきまして、回収日程が下記のとおり確定しましたので、お知らせいたします。", ""];
  if (customer) lines.push(`■ご契約者：${customer}`);
  lines.push(`■特別回収期間：${CONF_PERIOD_TEXT}`, "■回収対象：可燃ごみのみ", "", "【店舗ごとの確定した回収日】", "○＝回収に伺います ／ ×＝回収はありません", "", notice);
  stores.forEach(st => {
    lines.push("", `▼${st.name}`);
    if (st.address) lines.push(`  ご住所：${st.address}`);
    st.days.forEach(d => lines.push(`  ${d.label}　${d.cell}`));
    lines.push(`  ${feeText(st.days)}`);
  });
  lines.push("", "※上記の「○」の日以外は、年末年始期間中の回収はございません。年明けは、通常の回収曜日から再開いたします。",
    "※収集業者の都合などにより、回収日や料金を変更せざるを得ない場合は、改めてご連絡いたします。", "",
    "本年も大変お世話になりました。来年もどうぞよろしくお願いいたします。", "", INV_SENDER_NAME);

  const cs = "border:1px solid #999;padding:6px 14px;text-align:center;";
  const h = ['<div style="font-family:sans-serif;font-size:14px;line-height:1.7;color:#222;">', "<p>ご担当者 様</p>",
    "<p>平素より大変お世話になっております。株式会社クリメンです。<br>年末年始の特別回収につきまして、回収日程が下記のとおり確定しましたので、お知らせいたします。</p>",
    `<p>${customer ? `■ご契約者：${esc(customer)}<br>` : ""}■特別回収期間：${esc(CONF_PERIOD_TEXT)}<br>■回収対象：可燃ごみのみ</p>`,
    "<p><b>【店舗ごとの確定した回収日】</b><br>○＝回収に伺います　／　×＝回収はありません</p>",
    '<p style="margin:8px 0 12px;padding:10px 14px;border:2px solid #c62828;background:#fdecea;color:#c62828;font-size:16px;font-weight:bold;">【ご注意】回収は、各回収日の当日の<u>早朝から午前中</u>に伺います。</p>'];
  stores.forEach(st => {
    h.push(`<p style="margin:16px 0 4px;"><b>▼${esc(st.name)}</b>${st.address ? `<br><span style="font-size:13px;">ご住所：${esc(st.address)}</span>` : ""}</p>`);
    h.push('<table style="border-collapse:collapse;">');
    h.push("<tr>" + st.days.map(d => `<th style="${cs}background:#eee;">${esc(d.label)}</th>`).join("") + "</tr>");
    h.push("<tr>" + st.days.map(d => `<td style="${cs}${d.cell === "○" ? "font-size:18px;font-weight:bold;color:#1a7f37;" : "font-size:18px;color:#666;"}">${d.cell}</td>`).join("") + "</tr>");
    h.push("</table>");
    h.push(`<p style="margin:4px 0 0;font-size:13px;">${esc(feeText(st.days))}</p>`);
  });
  h.push('<p style="margin-top:20px;">※上記の「○」の日以外は、年末年始期間中の回収はございません。年明けは、通常の回収曜日から再開いたします。<br>※収集業者の都合などにより、回収日や料金を変更せざるを得ない場合は、改めてご連絡いたします。</p>');
  h.push(`<p>本年も大変お世話になりました。来年もどうぞよろしくお願いいたします。</p><p>${esc(INV_SENDER_NAME)}</p></div>`);
  return { subject: CONF_SUBJECT, body: lines.join("\n"), htmlBody: h.join("") };
}

// 2. テスト送信：特別回収ありの宛先を数件と、なしの宛先を1件、INVITE_TEST_TO だけに送る（お客様には送らない。記録にも残さない）
function sendTestConfirmMails() {
  const testTo = String(PropertiesService.getScriptProperties().getProperty(INV_TEST_TO_PROPERTY) || "").trim();
  if (!testTo) throw new Error(`スクリプトプロパティ ${INV_TEST_TO_PROPERTY} にテスト用のメールアドレスを設定してください。`);
  const targets = confTargets_().filter(t => t.email);
  const withSpecial = targets.filter(t => t.data.stores.some(st => st.days.some(d => d.cell === "○")));
  const multi = withSpecial.filter(t => t.data.stores.length > 1).slice(0, 1);
  const picks = multi.concat(withSpecial.filter(t => multi.indexOf(t) === -1).slice(0, CONF_TEST_COUNT - 1 - multi.length))
    .concat(targets.filter(t => !t.data.stores.some(st => st.days.some(d => d.cell === "○"))).slice(0, 1));
  picks.forEach(t => {
    const m = confBuildMail_(t);
    respGraphSend_({ to: testTo, subject: "【テスト】" + m.subject,
      body: `（テスト送信です。本来の宛先: ${t.email}）\n\n` + m.body,
      htmlBody: `<p style="color:#888;">（テスト送信です。本来の宛先: ${t.email}）</p>` + m.htmlBody });
    Utilities.sleep(INV_GRAPH_INTERVAL_MS);
  });
  console.log(`テストメールを ${testTo} に ${picks.length} 通送りました（本来の宛先: ${picks.map(t => t.email).join("、")}）。`);
}

// 3. 本番の送信（「送信」列が ○ の宛先だけ）
function startConfirmMails() {
  const props = PropertiesService.getScriptProperties();
  if (String(props.getProperty(CONF_MODE_PROPERTY) || "").trim().toLowerCase() !== "on") {
    console.log(`スクリプトプロパティ ${CONF_MODE_PROPERTY} が on ではないため、送信しません。`);
    return;
  }
  const lock = LockService.getUserLock();
  if (!lock.tryLock(10 * 1000)) { console.log("別の処理が動いているためスキップしました。少し待って、もう一度実行してください。"); return; }
  const startTime = Date.now();
  let sentCount = 0, failedCount = 0, remaining = 0;
  try {
    const ss = invGetSpreadsheet();
    let logSheet = ss.getSheetByName(CONF_LOG_SHEET_NAME);
    if (!logSheet) { logSheet = ss.insertSheet(CONF_LOG_SHEET_NAME); logSheet.appendRow(CONF_LOG_HEADER); }
    const logged = new Set();
    if (logSheet.getLastRow() > 1) logSheet.getRange(2, 1, logSheet.getLastRow() - 1, 4).getDisplayValues()
      .forEach(r => { if (r[3] === INV_RESULT_SENT) logged.add(r[0].toLowerCase()); });
    const targets = confTargets_().filter(t => t.send && t.email && !logged.has(t.email.toLowerCase()));
    for (let n = 0; n < targets.length; n++) {
      if (Date.now() - startTime > CONF_TIME_LIMIT_MS) { remaining = targets.length - n; break; }
      const t = targets[n];
      let result = INV_RESULT_SENT;
      if (!/^[^@\s,]+@[^@\s,]+\.[^@\s,]+$/.test(t.email)) {
        console.error(`宛先が正しくありません: ${t.email}`);
        result = INV_RESULT_FAILED;
      } else {
        try {
          const m = confBuildMail_(t);
          respGraphSend_({ to: t.email, subject: m.subject, body: m.body, htmlBody: m.htmlBody });
        } catch (e) {
          console.error(`メールを送れませんでした: ${t.email} / ${e}`);
          result = INV_RESULT_FAILED;
        }
      }
      logSheet.appendRow([t.email, t.customer, t.storeNames.join("・"), result, invFormatNow(), JSON.stringify(t.data)]);
      SpreadsheetApp.flush();
      if (result === INV_RESULT_SENT) { sentCount++; Utilities.sleep(INV_GRAPH_INTERVAL_MS); } else { failedCount++; }
    }
    console.log(`今回 ${sentCount} 通送信（失敗 ${failedCount} 件）。` + (remaining > 0 ? `残り ${remaining} 件は、もう一度 startConfirmMails を実行してください。` : "「送信」が ○ の宛先は、すべて完了しました。") + `記録は「${CONF_LOG_SHEET_NAME}」シートにあります。`);
  } finally {
    try { lock.releaseLock(); } catch (e) { /* 影響なし */ }
  }
}

// ===== 住所の訂正（12/16 送信分） =====
// 一部の店舗で、店舗の住所ではなく、請求書の送付先の住所をメールに載せてしまったため、訂正する。
//   1. fixConfirmAddresses を実行
//      ・「確定連絡 対象一覧」の各店舗の住所を、kintone の契約住所（店舗の住所）と比べる
//      ・違っていた店舗を「確定連絡 住所チェック」シートに書き出す（送信済の宛先かどうかも出す）
//      ・「確定連絡 対象一覧」の住所を正しい住所に直す（直す前のシートは「確定連絡 対象一覧（訂正前）」に残す）
//        → まだ送っていない宛先は、このあと startConfirmMails を実行すれば、正しい住所で送られる
//   2. sendTestAddressCorrection を実行 → 訂正メールの先頭1通分を INVITE_TEST_TO だけに送る
//   3. CONFIRM_MAIL_MODE が on のときに sendAddressCorrectionMails を実行
//      → 「住所チェック」で「違う」かつ送信済の宛先にだけ、【訂正】メールを送る（「確定連絡 訂正送信記録」で二重送信を防ぐ）
const CONF_ADDR_CHECK_SHEET_NAME = "確定連絡 住所チェック";
const CONF_ADDR_BACKUP_SHEET_NAME = "確定連絡 対象一覧（訂正前）";
const CONF_FIX_LOG_SHEET_NAME = "確定連絡 訂正送信記録";
const CONF_ADDR_CHECK_HEADER = ["判定", "送信済", "宛先", "契約者", "店舗", "メールに載せた住所", "正しい住所（kintone 契約住所）", "訂正メール"];

function confAddrKey_(text) {
  return String(text || "").normalize("NFKC").replace(/〒?\d{3}-?\d{4}/g, "").replace(/[\s　]/g, "").replace(/[ー−‐―]/g, "-");
}

function fixConfirmAddresses() {
  const ss = invGetSpreadsheet();
  const target = ss.getSheetByName(CONF_TARGET_SHEET_NAME);
  if (!target || target.getLastRow() < 2) throw new Error(`「${CONF_TARGET_SHEET_NAME}」がありません。`);
  if (!ss.getSheetByName(CONF_ADDR_BACKUP_SHEET_NAME)) target.copyTo(ss).setName(CONF_ADDR_BACKUP_SHEET_NAME);   // 1回目だけ、直す前を残す

  const kintone = confKintoneEmails_();
  const list = ss.getSheetByName(INV_LIST_SHEET_NAME).getDataRange().getDisplayValues();
  const listAddr = {};
  list.slice(1).forEach(r => { if (r[0] && r[17]) listAddr[confNorm_(r[0])] = String(r[17]).trim(); });
  const sent = new Set();
  const logSheet = ss.getSheetByName(CONF_LOG_SHEET_NAME);
  if (logSheet && logSheet.getLastRow() > 1) logSheet.getRange(2, 1, logSheet.getLastRow() - 1, 4).getDisplayValues()
    .forEach(r => { if (r[3] === INV_RESULT_SENT) sent.add(r[0].toLowerCase()); });

  const range = target.getRange(2, 1, target.getLastRow() - 1, CONF_TARGET_HEADER.length);
  const rows = range.getDisplayValues();
  const check = [];
  let changedRows = 0, unknown = 0;
  rows.forEach(r => {
    const email = String(r[0] || "").trim();
    const data = JSON.parse(r[8]);
    let changed = false;
    data.stores.forEach(st => {
      const k = kintone[confNorm_(st.name)];
      const right = (k && k.address) || listAddr[confNorm_(st.name)] || "";
      const isSent = email && sent.has(email.toLowerCase()) ? "○" : "";
      if (!right) { unknown++; check.push(["kintoneになし", isSent, email, data.customer, st.name, st.address || "", "", ""]); return; }
      if (confAddrKey_(st.address) === confAddrKey_(right)) return;
      check.push([st.address ? "違う" : "住所なし→追加", isSent, email, data.customer, st.name, st.address || "", right, ""]);
      st.address = right;
      changed = true;
    });
    if (changed) { r[8] = JSON.stringify(data); changedRows++; }
  });
  range.setValues(rows);

  let out = ss.getSheetByName(CONF_ADDR_CHECK_SHEET_NAME);
  if (!out) out = ss.insertSheet(CONF_ADDR_CHECK_SHEET_NAME);
  out.clear();
  out.getRange(1, 1, 1, CONF_ADDR_CHECK_HEADER.length).setValues([CONF_ADDR_CHECK_HEADER]);
  check.sort((a, b) => (b[0] === "違う") - (a[0] === "違う") || (b[1] === "○") - (a[1] === "○") || String(a[3]).localeCompare(String(b[3]), "ja"));
  if (check.length) out.getRange(2, 1, check.length, CONF_ADDR_CHECK_HEADER.length).setValues(check);
  const wrongSent = check.filter(c => c[0] === "違う" && c[1] === "○");
  console.log(`住所が違っていた店舗：${check.filter(c => c[0] === "違う").length} 件（うち送信済 ${wrongSent.length} 件、宛先 ${new Set(wrongSent.map(c => c[2])).size} 通）。` +
    `住所なし→追加：${check.filter(c => c[0] === "住所なし→追加").length} 件。kintoneになし：${unknown} 件。` +
    `「${CONF_TARGET_SHEET_NAME}」の ${changedRows} 行の住所を直しました。詳細は「${CONF_ADDR_CHECK_SHEET_NAME}」シート。`);
}

// 訂正メールの対象（「違う」かつ送信済の宛先）。中身は、住所を直したあとの「確定連絡 対象一覧」から作る
function confFixTargets_() {
  const ss = invGetSpreadsheet();
  const check = ss.getSheetByName(CONF_ADDR_CHECK_SHEET_NAME);
  if (!check || check.getLastRow() < 2) throw new Error(`先に fixConfirmAddresses を実行してください。`);
  const emails = new Set();
  check.getRange(2, 1, check.getLastRow() - 1, CONF_ADDR_CHECK_HEADER.length).getDisplayValues()
    .forEach(r => { if (r[0] === "違う" && r[1] === "○" && r[2]) emails.add(r[2].toLowerCase()); });
  return confTargets_().filter(t => t.email && emails.has(t.email.toLowerCase()));
}

function confBuildFixMail_(t) {
  const m = confBuildMail_(t);
  const note = "先日お送りした「年末年始（12/30〜1/3）特別回収の日程確定のお知らせ」におきまして、店舗のご住所に誤りがございました。" +
    "大変申し訳ございません。正しいご住所にて、改めてお送りいたします。回収日と料金に変更はございません。";
  return {
    subject: "【訂正】" + m.subject,
    body: note + "\n\n" + m.body,
    htmlBody: `<p style="font-family:sans-serif;font-size:14px;line-height:1.7;color:#c62828;font-weight:bold;">${note}</p>` + m.htmlBody
  };
}

function sendTestAddressCorrection() {
  const testTo = String(PropertiesService.getScriptProperties().getProperty(INV_TEST_TO_PROPERTY) || "").trim();
  if (!testTo) throw new Error(`スクリプトプロパティ ${INV_TEST_TO_PROPERTY} にテスト用のメールアドレスを設定してください。`);
  const t = confFixTargets_()[0];
  if (!t) { console.log("訂正メールの対象はありません。"); return; }
  const m = confBuildFixMail_(t);
  respGraphSend_({ to: testTo, subject: "【テスト】" + m.subject, body: `（テスト送信です。本来の宛先: ${t.email}）\n\n` + m.body,
    htmlBody: `<p style="color:#888;">（テスト送信です。本来の宛先: ${t.email}）</p>` + m.htmlBody });
  console.log(`訂正メールのテストを ${testTo} に送りました（本来の宛先: ${t.email}）。訂正メールの対象は全部で ${confFixTargets_().length} 通です。`);
}

function sendAddressCorrectionMails() {
  const props = PropertiesService.getScriptProperties();
  if (String(props.getProperty(CONF_MODE_PROPERTY) || "").trim().toLowerCase() !== "on") {
    console.log(`スクリプトプロパティ ${CONF_MODE_PROPERTY} が on ではないため、送信しません。`);
    return;
  }
  const lock = LockService.getUserLock();
  if (!lock.tryLock(10 * 1000)) { console.log("別の処理が動いているためスキップしました。少し待って、もう一度実行してください。"); return; }
  const startTime = Date.now();
  let sentCount = 0, failedCount = 0, remaining = 0;
  try {
    const ss = invGetSpreadsheet();
    let logSheet = ss.getSheetByName(CONF_FIX_LOG_SHEET_NAME);
    if (!logSheet) { logSheet = ss.insertSheet(CONF_FIX_LOG_SHEET_NAME); logSheet.appendRow(CONF_LOG_HEADER); }
    const logged = new Set();
    if (logSheet.getLastRow() > 1) logSheet.getRange(2, 1, logSheet.getLastRow() - 1, 4).getDisplayValues()
      .forEach(r => { if (r[3] === INV_RESULT_SENT) logged.add(r[0].toLowerCase()); });
    const targets = confFixTargets_().filter(t => !logged.has(t.email.toLowerCase()));
    for (let n = 0; n < targets.length; n++) {
      if (Date.now() - startTime > CONF_TIME_LIMIT_MS) { remaining = targets.length - n; break; }
      const t = targets[n];
      let result = INV_RESULT_SENT;
      try {
        const m = confBuildFixMail_(t);
        respGraphSend_({ to: t.email, subject: m.subject, body: m.body, htmlBody: m.htmlBody });
      } catch (e) {
        console.error(`メールを送れませんでした: ${t.email} / ${e}`);
        result = INV_RESULT_FAILED;
      }
      logSheet.appendRow([t.email, t.customer, t.storeNames.join("・"), result, invFormatNow()]);
      SpreadsheetApp.flush();
      if (result === INV_RESULT_SENT) { sentCount++; Utilities.sleep(INV_GRAPH_INTERVAL_MS); } else { failedCount++; }
    }
    console.log(`訂正メール：今回 ${sentCount} 通送信（失敗 ${failedCount} 件）。` + (remaining > 0 ? `残り ${remaining} 件は、もう一度 sendAddressCorrectionMails を実行してください。` : "すべて完了しました。") + `記録は「${CONF_FIX_LOG_SHEET_NAME}」シートにあります。`);
  } finally {
    try { lock.releaseLock(); } catch (e) { /* 影響なし */ }
  }
}

// ============================================================
// 個別対応のお客様：契約者ごとに全店舗を1通にまとめて、指定の宛先（To / CC）に送る
//   1. previewGroupMails       … 本文をログに出すだけ（送らない）
//   2. sendTestGroupMails      … INVITE_TEST_TO だけに送る
//   3. sendGroupMails          … CONFIRM_MAIL_MODE が on のときだけ本番送信（送信済の契約者は送らない）
// ============================================================
const CONF_GROUP_LOG_SHEET_NAME = "確定連絡 個別対応送信記録";
// label：記録用の名前（送信済の判定にも使う）
// fromEmails：対象一覧のこの宛先の行だけ使う（省略すると、その契約者の全行）
// addStores：ほかの行から追加で入れる店舗名　／　rename：メールに載せる店舗名の置き換え
const CONF_GROUP_MAILS = [
  { label: "鶏ヤロー", customer: "株式会社鶏ヤロー",
    to: ["toriyaro.nonaka@gmail.com", "shintarou.1021.ren@gmail.com"], cc: [] },
  { label: "ダイニングイノベーション 羊はち", customer: "株式会社ダイニングイノベーション",
    fromEmails: ["y-higashihara@dining-innovation.com"], addStores: ["ＹＯＨＡＣＨＩ"],
    rename: { "ＹＯＨＡＣＨＩ": "ジンギスカン羊はち 三軒茶屋店" },
    to: ["a-hiruma@dining-innovation.com"], cc: ["y-higashihara@dining-innovation.com"] },
  { label: "ダイニングイノベーション てっちゃん・こてつ", customer: "株式会社ダイニングイノベーション",
    fromEmails: ["mori@dining-innovation.com"], to: ["mori@dining-innovation.com"], cc: [] },
  { label: "ダイニングイノベーション ナッチャン", customer: "株式会社ダイニングイノベーション",
    fromEmails: ["s-matsunuma@dining-innovation.com"], to: ["s-matsunuma@dining-innovation.com"], cc: [] },
  { label: "DineVita", customer: "ＤｉｎｅＶｉｔａ Ｇｒｏｕｐ株式会社",
    to: ["sasagawa@dinevita.com"], cc: [] }
];

// 個別対応送信記録で「送信済」になっている label
function confGroupDone_() {
  const done = new Set();
  const sh = invGetSpreadsheet().getSheetByName(CONF_GROUP_LOG_SHEET_NAME);
  if (sh && sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 4).getDisplayValues()
    .forEach(r => { if (r[3] === INV_RESULT_SENT) done.add(r[1]); });
  return done;
}

function confGroupTargets_() {
  const norm = s => String(s || "").normalize("NFKC").replace(/\s+/g, "");
  const all = confTargets_();
  return CONF_GROUP_MAILS.map(g => {
    const mine = all.filter(t => norm(t.data.customer || t.customer) === norm(g.customer));
    const from = g.fromEmails ? mine.filter(t => g.fromEmails.some(e => e.toLowerCase() === t.email.toLowerCase())) : mine;
    const stores = [];
    const add = st => { if (!stores.some(x => x.name === st.name)) stores.push(st); };
    if (g.addStores) mine.forEach(t => t.data.stores.forEach(st => { if (g.addStores.some(n => norm(n) === norm(st.name))) add(st); }));
    from.forEach(t => t.data.stores.forEach(add));
    const renamed = stores.map(st => {
      const key = Object.keys(g.rename || {}).filter(k => norm(k) === norm(st.name))[0];
      return key ? Object.assign({}, st, { name: g.rename[key] }) : st;
    });
    if (renamed.length === 0) throw new Error(`店舗が見つかりません：${g.label}`);
    return { group: g, data: { customer: g.customer, stores: renamed }, storeNames: renamed.map(st => st.name) };
  });
}

function confGraphSendMulti_(to, cc, subject, htmlBody) {
  const rcpt = list => list.map(a => ({ emailAddress: { address: a } }));
  const message = { subject: subject, body: { contentType: "HTML", content: htmlBody }, toRecipients: rcpt(to) };
  if (cc && cc.length) message.ccRecipients = rcpt(cc);
  const url = `https://graph.microsoft.com/v1.0/users/${encodeURIComponent(respGraphSetting_("MS_MAIL_SENDER"))}/sendMail`;
  let lastText = "";
  for (let attempt = 0; attempt < 4; attempt++) {
    const response = UrlFetchApp.fetch(url, {
      method: "post", contentType: "application/json",
      headers: { Authorization: "Bearer " + respGraphToken_() },
      payload: JSON.stringify({ message: message, saveToSentItems: true }), muteHttpExceptions: true
    });
    const code = response.getResponseCode();
    if (code === 202) return;
    lastText = `HTTP ${code}: ${response.getContentText().slice(0, 300)}`;
    if (code === 401) CacheService.getScriptCache().remove(RESP_GRAPH_TOKEN_CACHE_KEY);
    else if (code === 429 || code === 503 || code === 504) Utilities.sleep(30 * 1000);
    else break;
  }
  throw new Error(lastText);
}

function previewGroupMails() {
  const done = confGroupDone_();
  confGroupTargets_().filter(t => !done.has(t.group.label)).forEach(t => {
    const m = confBuildMail_(t);
    console.log(`===== ${t.group.label} / To: ${t.group.to.join(", ")}${t.group.cc.length ? " / CC: " + t.group.cc.join(", ") : ""}（${t.storeNames.length}店舗）\n件名：${m.subject}\n\n${m.body}`);
  });
}

function sendTestGroupMails() {
  const testTo = String(PropertiesService.getScriptProperties().getProperty(INV_TEST_TO_PROPERTY) || "").trim();
  if (!testTo) throw new Error(`スクリプトプロパティ ${INV_TEST_TO_PROPERTY} にテスト用のメールアドレスを設定してください。`);
  const done = confGroupDone_();
  confGroupTargets_().filter(t => !done.has(t.group.label)).forEach(t => {
    const m = confBuildMail_(t);
    const note = `（テスト送信です。本来の宛先 To: ${t.group.to.join(", ")}${t.group.cc.length ? " / CC: " + t.group.cc.join(", ") : ""}）`;
    confGraphSendMulti_([testTo], [], "【テスト】" + m.subject, `<p style="color:#888;">${note}</p>` + m.htmlBody);
    console.log(`テストを ${testTo} に送りました：${t.group.label}（${t.storeNames.length}店舗）${note}`);
    Utilities.sleep(INV_GRAPH_INTERVAL_MS);
  });
}

function sendGroupMails() {
  const props = PropertiesService.getScriptProperties();
  if (String(props.getProperty(CONF_MODE_PROPERTY) || "").trim().toLowerCase() !== "on") {
    console.log(`スクリプトプロパティ ${CONF_MODE_PROPERTY} が on ではないため、送信しません。`);
    return;
  }
  const lock = LockService.getUserLock();
  if (!lock.tryLock(10 * 1000)) { console.log("別の処理が動いているためスキップしました。"); return; }
  try {
    const ss = invGetSpreadsheet();
    let logSheet = ss.getSheetByName(CONF_GROUP_LOG_SHEET_NAME);
    if (!logSheet) { logSheet = ss.insertSheet(CONF_GROUP_LOG_SHEET_NAME); logSheet.appendRow(CONF_LOG_HEADER); }
    const done = new Set();
    if (logSheet.getLastRow() > 1) logSheet.getRange(2, 1, logSheet.getLastRow() - 1, 4).getDisplayValues()
      .forEach(r => { if (r[3] === INV_RESULT_SENT) done.add(r[1]); });
    confGroupTargets_().forEach(t => {
      if (done.has(t.group.label)) { console.log(`送信済のためスキップ：${t.group.label}`); return; }
      let result = INV_RESULT_SENT;
      try {
        const m = confBuildMail_(t);
        confGraphSendMulti_(t.group.to, t.group.cc, m.subject, m.htmlBody);
      } catch (e) {
        console.error(`送れませんでした：${t.group.label} / ${e}`);
        result = INV_RESULT_FAILED;
      }
      const addr = t.group.to.join(", ") + (t.group.cc.length ? "（CC: " + t.group.cc.join(", ") + "）" : "");
      logSheet.appendRow([addr, t.group.label, t.storeNames.join("・"), result, invFormatNow(), JSON.stringify(t.data)]);
      SpreadsheetApp.flush();
      console.log(`${result}：${t.group.label}（${t.storeNames.length}店舗）→ ${addr}`);
      Utilities.sleep(INV_GRAPH_INTERVAL_MS);
    });
  } finally {
    try { lock.releaseLock(); } catch (e) { /* 影響なし */ }
  }
}

// ============================================================
// 送った内容の控え・未送信の確認
//   saveSentSnapshot   … いまの「確定連絡 対象一覧」を「確定連絡 対象一覧（12/16送信時）」に複製する（1回だけ。あれば何もしない）
//   listUnsentTargets  … 「送信」が ○ で、まだ送信記録にない宛先をログに出す（送らない）
// ============================================================
const CONF_SNAPSHOT_SHEET_NAME = "確定連絡 対象一覧（12/16送信時）";

function saveSentSnapshot() {
  const ss = invGetSpreadsheet();
  if (ss.getSheetByName(CONF_SNAPSHOT_SHEET_NAME)) { console.log(`「${CONF_SNAPSHOT_SHEET_NAME}」はすでにあるので、何もしません。`); return; }
  const src = ss.getSheetByName(CONF_TARGET_SHEET_NAME);
  if (!src) throw new Error(`「${CONF_TARGET_SHEET_NAME}」がありません。`);
  src.copyTo(ss).setName(CONF_SNAPSHOT_SHEET_NAME);
  console.log(`「${CONF_SNAPSHOT_SHEET_NAME}」を作りました（${src.getLastRow() - 1} 行）。`);
}

function listUnsentTargets() {
  const logSheet = invGetSpreadsheet().getSheetByName(CONF_LOG_SHEET_NAME);
  const logged = new Set();
  if (logSheet && logSheet.getLastRow() > 1) logSheet.getRange(2, 1, logSheet.getLastRow() - 1, 4).getDisplayValues()
    .forEach(r => { if (r[3] === INV_RESULT_SENT) logged.add(r[0].toLowerCase()); });
  const all = confTargets_();
  const unsent = all.filter(t => t.send && t.email && !logged.has(t.email.toLowerCase()));
  unsent.forEach(t => console.log(`未送信：${t.email} / ${t.customer} / ${t.storeNames.length}店舗`));
  console.log(`「送信」が ○ で未送信の宛先：${unsent.length} 通`);
  const pending = all.filter(t => !t.send);
  console.log(`「送信」が ○ でない行：${pending.length} 行`);
}
