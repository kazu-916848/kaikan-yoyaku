/**
 * 桜台自治会 自治会館 予約システム 第7版（文字の大きさ切替・読み込みの高速化・備考欄）
 * ------------------------------------------------------------
 * Googleスプレッドシートに紐づけて使う Google Apps Script です。
 * 予約は「利用日＋開始時刻〜終了時刻」（1時間単位）で受け付けます。
 *
 * 【スクリプト プロパティ】（Apps Script の「プロジェクトの設定」→「スクリプト プロパティ」）
 *   LINE_CHANNEL_ID      : LINEミニアプリの内部チャネルのチャネルID
 *                          （開発用・審査用・本番用で違う場合はカンマ区切りで複数指定）
 *   LINE_MESSAGING_TOKEN : 自治会公式LINE（Messaging API チャネル）の
 *                          チャネルアクセストークン（長期）
 *
 * 【予約の状態】
 *   仮予約 → 担当者が予定表を確認して「確定」または「お断り」
 *   予約者本人はLINEから、担当者は担当者メニューかシートのメニューから「キャンセル」できます。
 *
 * 【担当者】
 *   「設定」シートの「担当者の合言葉」を予約画面で入力すると、担当者として登録されます。
 *   登録された人は「担当者」シートに載ります。外すときは「有効」を FALSE にします。
 */

const TZ = 'Asia/Tokyo';
const SHEET_RES = '予約';
const SHEET_CONF = '設定';
const SHEET_STAFF = '担当者';
const SHEET_PRINT = '予定表';
const PDF_FOLDER = '自治会館予定表';

// 「予約」シートの列（0始まり）
const COL = {
  ID: 0, CREATED: 1, DATE: 2, START: 3, END: 4, NAME: 5, PURPOSE: 6, PEOPLE: 7,
  PHONE: 8, ROUTE: 9, STATUS: 10, USER: 11, MEMO: 12, UPDATED: 13, NOTE: 14,
};
const RES_HEADERS = [
  '予約ID', '受付日時', '利用日', '開始', '終了', '氏名・団体名', '用途', '人数',
  '電話番号', '受付経路', '状態', 'LINEユーザーID', '担当メモ', '処理日時', '備考',
];
// 「担当者」シートの列
const STAFF_HEADERS = ['登録日時', '氏名', 'LINEユーザーID', '有効'];

const STATUS = { TEMP: '仮予約', OK: '確定', NG: 'お断り', CANCEL: 'キャンセル' };
const ACTIVE = [STATUS.TEMP, STATUS.OK]; // 時間をふさぐ状態
const ROUTES = ['LINE', '紙', '電話', '休館'];

// 1回の処理の中で、同じシートを何度も読まないための入れ物（処理ごとに空に戻る）
let MEMO_ = {};

/* ============================================================
 * 初期設定（最初に1回。設定やシートが足りないときは何度実行しても安全）
 * ============================================================ */
function setup() {
  const ss = SpreadsheetApp.getActive();
  ss.setSpreadsheetTimeZone(TZ);

  // --- 設定シート（足りない項目だけ追加する） ---
  const conf = ss.getSheetByName(SHEET_CONF) || ss.insertSheet(SHEET_CONF);
  if (conf.getLastRow() === 0) {
    conf.getRange(1, 1, 1, 3).setValues([['項目', '値', '説明']])
      .setFontWeight('bold').setBackground('#cfe2f3');
    conf.setFrozenRows(1);
  }
  const defaults = [
    ['開館時刻', 6, '予約できる最初の時刻（時）'],
    ['閉館時刻', 22, '予約できる最後の時刻（時）。この時刻までに終了'],
    ['1回の最長利用時間', 8, '1件の予約で使える最大の時間数'],
    ['予約受付日数', 60, '今日から何日先まで予約できるか'],
    ['当日予約', '不可', '「可」または「不可」'],
    ['1人あたりの予約上限', 3, 'LINE予約で同時に持てる件数（仮予約＋確定）'],
    ['問い合わせ先', '桜台自治会 総務部 000-0000-0000', 'LINEのお知らせと予約画面に表示'],
    ['担当者の合言葉', makeCode_(), '予約画面で入力すると担当者になれる。担当者以外には教えない'],
    ['予約ページURL', '', '本番用のLIFF URL（https://miniapp.line.me/…）。予定表にQRコードとして印刷される'],
    ['予定表に備考を載せる', '載せる', '「載せる」または「載せない」。印刷用の予定表の備考欄に、予約の備考を載せるか'],
  ];
  const have = {};
  conf.getDataRange().getValues().forEach(function (r) { have[String(r[0]).trim()] = true; });
  defaults.forEach(function (d) { if (!have[d[0]]) conf.appendRow(d); });
  conf.getRange('B:B').setHorizontalAlignment('left');
  conf.autoResizeColumns(1, 3);
  MEMO_.conf = null;
  const c = getSettings_();

  // --- 担当者シート ---
  const staff = ss.getSheetByName(SHEET_STAFF) || ss.insertSheet(SHEET_STAFF);
  if (staff.getLastRow() === 0) {
    staff.getRange(1, 1, 1, STAFF_HEADERS.length).setValues([STAFF_HEADERS])
      .setFontWeight('bold').setBackground('#fce5cd');
    staff.setFrozenRows(1);
    staff.getRange('C:C').setNumberFormat('@');
    staff.getRange('A:A').setNumberFormat('yyyy/mm/dd hh:mm');
  }

  // --- 予約シート ---
  const sh = ss.getSheetByName(SHEET_RES) || ss.insertSheet(SHEET_RES, 0);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, RES_HEADERS.length)
      .setValues([RES_HEADERS]).setFontWeight('bold').setBackground('#d9ead3');
    sh.setFrozenRows(1);
  }
  ensureResHeader_(sh);
  const n = sh.getMaxRows() - 1;
  // 文字列として扱う列（電話番号の先頭0や日付・時刻の自動変換を防ぐ）
  [COL.ID, COL.DATE, COL.START, COL.END, COL.PHONE, COL.USER].forEach(function (col) {
    sh.getRange(2, col + 1, n, 1).setNumberFormat('@');
  });
  [COL.CREATED, COL.UPDATED].forEach(function (col) {
    sh.getRange(2, col + 1, n, 1).setNumberFormat('yyyy/mm/dd hh:mm');
  });
  // 入力規則（プルダウン）
  const starts = [];
  const ends = [];
  for (let h = c.open; h < c.close; h++) { starts.push(hourStr_(h)); ends.push(hourStr_(h + 1)); }
  sh.getRange(2, COL.START + 1, n, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(starts, true).build());
  sh.getRange(2, COL.END + 1, n, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(ends, true).build());
  sh.getRange(2, COL.STATUS + 1, n, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(Object.values(STATUS), true).build());
  sh.getRange(2, COL.ROUTE + 1, n, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(ROUTES, true).build());

  SpreadsheetApp.getUi().alert('初期設定が終わりました。\n' +
    '・「設定」シートの内容を自治会のルールに合わせて直してください。\n' +
    '・担当者の合言葉は「' + c.adminCode + '」です（設定シートで変更できます）。');
}

/** 合言葉の初期値（紛らわしい文字を除いた英数字8桁） */
function makeCode_() {
  const chars = 'abcdefghjkmnpqrstuvwxyz23456789';
  let s = '';
  for (let i = 0; i < 8; i++) s += chars.charAt(Math.floor(Math.random() * chars.length));
  return s;
}

/* ============================================================
 * スプレッドシートのメニュー（担当者用）
 * ============================================================ */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('予約管理')
    .addItem('選択行を「確定」にして通知', 'menuConfirm')
    .addItem('選択行を「お断り」にして通知', 'menuReject')
    .addItem('選択行を「キャンセル」にして通知', 'menuCancel')
    .addSeparator()
    .addItem('紙・電話の予約に番号をつけて重複チェック', 'menuAssignIds')
    .addSeparator()
    .addItem('印刷用の予定表を作る', 'menuMakeSchedule')
    .addSeparator()
    .addItem('初期設定', 'setup')
    .addToUi();
}

function menuConfirm() { changeSelected_(STATUS.OK); }
function menuReject() { changeSelected_(STATUS.NG); }
function menuCancel() { changeSelected_(STATUS.CANCEL); }

/** 選択した行の状態を変えて、LINE予約ならお知らせを送る */
function changeSelected_(newStatus) {
  const ui = SpreadsheetApp.getUi();
  const sh = SpreadsheetApp.getActiveSheet();
  if (sh.getName() !== SHEET_RES) {
    ui.alert('「予約」シートで対象の行を選んでから実行してください。');
    return;
  }
  const range = sh.getActiveRange();
  const top = range.getRow();
  const bottom = top + range.getNumRows() - 1;

  let reason = '';
  if (newStatus === STATUS.NG) {
    const r = ui.prompt('お断りの理由（LINEで予約者に送られます。空欄でも可）', ui.ButtonSet.OK_CANCEL);
    if (r.getSelectedButton() !== ui.Button.OK) return;
    reason = r.getResponseText().trim();
  }

  const conf = getSettings_();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  const done = [];
  const skipped = [];
  try {
    const all = readReservations_(conf, true);
    for (let row = Math.max(top, 2); row <= bottom; row++) {
      const r = all.find(function (x) { return x.row === row; });
      if (!r || !r.id) { skipped.push(row + '行目：予約IDがありません'); continue; }
      const result = applyStatus_(r, newStatus, all, conf, reason);
      if (result.error) skipped.push(row + '行目：' + result.error);
      else done.push(row + '行目' + result.note);
    }
  } finally {
    lock.releaseLock();
  }
  ui.alert('「' + newStatus + '」にした行：' + done.length + '件\n' + done.join('\n') +
    (skipped.length ? '\n\n処理しなかった行：\n' + skipped.join('\n') : ''));
}

/**
 * 予約1件の状態を変える（シートのメニューと担当者メニューで共通）
 * 戻り値：{ error: 理由 } または { note: 通知結果 }
 */
function applyStatus_(r, newStatus, all, conf, reason) {
  if (r.status === newStatus) return { error: 'すでに「' + newStatus + '」です' };
  if (newStatus === STATUS.OK) {
    if (r.status !== STATUS.TEMP) return { error: '仮予約ではありません' };
    const clash = all.find(function (x) {
      return x.row !== r.row && x.status === STATUS.OK && overlap_(x, r);
    });
    if (clash) return { error: '確定済みの予約（' + range_(clash) + ' ' + who_(clash) + '）と時間が重なっています' };
  }
  if (newStatus === STATUS.NG && r.status !== STATUS.TEMP) return { error: '仮予約ではありません' };
  if (newStatus === STATUS.CANCEL && ACTIVE.indexOf(r.status) < 0) return { error: 'すでに取り消されています' };

  setStatus_(r.row, newStatus);
  r.status = newStatus;
  let note = '';
  if (r.route === 'LINE' && r.user) {
    note = push_(r.user, message_(newStatus, r, conf, reason)) ? '（LINE通知済み）' : '（LINE通知失敗）';
  }
  return { note: note };
}

/** 担当者が手入力した紙・電話の予約に番号をつけ、時間の重なりを調べる */
function menuAssignIds() {
  const ui = SpreadsheetApp.getUi();
  const sh = sheet_(SHEET_RES);
  const conf = getSettings_();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  let count = 0;
  let all;
  try {
    all = readReservations_(conf, true);
    const used = usedIds_(all);
    all.forEach(function (r) {
      if (r.id) return;
      const id = newId_(used);
      used[id] = true;
      sh.getRange(r.row, COL.ID + 1).setValue("'" + id);
      if (!sh.getRange(r.row, COL.CREATED + 1).getValue()) sh.getRange(r.row, COL.CREATED + 1).setValue(new Date());
      if (!r.route) { sh.getRange(r.row, COL.ROUTE + 1).setValue('紙'); r.route = '紙'; }
      if (!r.status) { sh.getRange(r.row, COL.STATUS + 1).setValue(STATUS.OK); r.status = STATUS.OK; }
      r.id = id;
      count++;
    });
  } finally {
    lock.releaseLock();
  }

  // 有効な予約どうしで時間が重なっているものを探す
  const active = all.filter(function (r) { return ACTIVE.indexOf(r.status) >= 0; });
  const dups = [];
  for (let i = 0; i < active.length; i++) {
    for (let j = i + 1; j < active.length; j++) {
      if (overlap_(active[i], active[j])) {
        dups.push(active[i].date + '：' + active[i].row + '行目（' + range_(active[i]) + '）と' +
          active[j].row + '行目（' + range_(active[j]) + '）');
      }
    }
  }
  const bad = sh.getLastRow() >= 2 ? countUnreadable_(sh, all) : 0;

  ui.alert('番号をつけた予約：' + count + '件\n\n' +
    (dups.length ? '⚠ 時間が重なっている予約があります。\n' + dups.join('\n') : '重なっている予約はありません。') +
    (bad ? '\n\n⚠ 利用日・開始・終了が読み取れない行が ' + bad + ' 行あります。入力を確認してください。' : ''));
}

/** 何か入力されているのに、日付や時刻が読み取れない行の数 */
function countUnreadable_(sh, all) {
  const ok = {};
  all.forEach(function (r) { ok[r.row] = true; });
  const values = sh.getRange(2, 1, sh.getLastRow() - 1, RES_HEADERS.length).getValues();
  let bad = 0;
  values.forEach(function (v, i) {
    const filled = v.some(function (x) { return String(x).trim() !== ''; });
    if (filled && !ok[i + 2]) bad++;
  });
  return bad;
}

/* ============================================================
 * 予約画面（LIFF）からの受付
 * ============================================================ */

/** 空き状況の取得（ログイン不要。名前などの個人情報は返さない） */
function doGet(e) {
  try {
    const p = (e && e.parameter) || {};
    if (p.action === 'availability') {
      return json_(availability_(p.from, Number(p.days) || 14));
    }
    return json_({ ok: false, error: '不明な操作です' });
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  }
}

/** 予約・自分の予約・取り消し・担当者の操作（すべてLINEログイン必須） */
function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    const userId = verifyIdToken_(body.idToken);
    let result;
    switch (body.action) {
      // 画面を開いたとき：空き状況・自分の予約・担当者情報を1回でまとめて返す
      case 'init': return json_(state_(userId, body));
      // 会員
      case 'reserve': result = reserve_(userId, body); break;
      case 'mine': return json_(mine_(userId));
      case 'cancel': result = cancel_(userId, body.id); break;
      case 'modify': result = modify_(userId, body); break;
      // 担当者
      case 'whoami': return json_(whoami_(userId));
      case 'staffRegister': result = staffRegister_(userId, body); break;
      case 'staffList': requireStaff_(userId); return json_(staffList_());
      case 'staffSetStatus': result = staffSetStatus_(requireStaff_(userId), body); break;
      case 'staffAdd': result = staffAdd_(requireStaff_(userId), body); break;
      case 'staffEdit': result = staffEdit_(requireStaff_(userId), body); break;
      case 'staffSchedule': requireStaff_(userId); return json_(staffSchedule_(body));
      default: return json_({ ok: false, error: '不明な操作です' });
    }
    // 予約や取り消しのあとは、最新の画面の内容も一緒に返す（画面側で読み直さなくてよい）
    result.state = state_(userId, body);
    return json_(result);
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  }
}

/** 画面に必要な内容をまとめて返す（空き状況・自分の予約・担当者かどうか・担当者用一覧） */
function state_(userId, b) {
  const staff = findStaff_(userId);
  return {
    ok: true,
    avail: availability_(b.from, Number(b.days) || 14),
    mine: mine_(userId).list,
    staff: { isStaff: !!staff, name: staff ? staff.name : '' },
    staffList: staff ? staffList_() : null,
  };
}

/**
 * 日ごとに、開館〜閉館の1時間ずつの状態を返す
 *   free：空き / temp：仮予約あり / booked：予約済み / closed：休館 / out：受付期間外・過ぎた時間
 */
function availability_(from, days) {
  const conf = getSettings_();
  const today = today_();
  const nowHour = Number(Utilities.formatDate(new Date(), TZ, 'H'));
  const firstDay = conf.sameDay ? today : addDays_(today, 1);
  const lastDay = addDays_(today, conf.days);
  let start = toDateStr_(from) || today;
  if (start < today) start = today;
  days = Math.min(Math.max(days, 1), 31);

  const rank = { temp: 1, booked: 2, closed: 3 };
  const busy = {}; // 日付 → 時間ごとの状態の配列
  readReservations_(conf).forEach(function (r) {
    if (ACTIVE.indexOf(r.status) < 0) return;
    const st = r.route === '休館' ? 'closed' : (r.status === STATUS.OK ? 'booked' : 'temp');
    const arr = busy[r.date] = busy[r.date] || [];
    for (let h = Math.max(r.start, conf.open); h < Math.min(r.end, conf.close); h++) {
      const i = h - conf.open;
      if (!arr[i] || rank[st] > rank[arr[i]]) arr[i] = st;
    }
  });

  const list = [];
  for (let d = 0; d < days; d++) {
    const date = addDays_(start, d);
    const arr = busy[date] || [];
    const hours = [];
    for (let h = conf.open; h < conf.close; h++) {
      let st = arr[h - conf.open] || 'free';
      if (st === 'free' && (date < firstDay || date > lastDay || (date === today && h <= nowHour))) st = 'out';
      hours.push(st);
    }
    list.push({ date: date, hours: hours });
  }
  return {
    ok: true, open: conf.open, close: conf.close, maxHours: conf.maxHours,
    days: list, today: today, firstDay: firstDay, lastDay: lastDay, contact: conf.contact,
  };
}

/** 画面から届いた予約の内容をそろえる（新しい予約と変更で共通） */
function readInput_(b) {
  return {
    date: toDateStr_(b.date),
    start: Number(b.start),
    end: Number(b.end),
    name: clean_(b.name, 50),
    purpose: clean_(b.purpose, 100),
    phone: cleanPhone_(b.phone),
    people: Number(b.people),
    note: clean_(b.note, 200),
  };
}

/** 予約を受け付けられる日時か確かめる（新しい予約と、変更で日時を変えたとき） */
function checkWhen_(o, conf) {
  if (!o.date) throw new Error('日付が正しくありません');
  checkHours_(o.start, o.end, conf);
  if (o.end - o.start > conf.maxHours) throw new Error('1回の利用は' + conf.maxHours + '時間までです');
  const today = today_();
  const firstDay = conf.sameDay ? today : addDays_(today, 1);
  if (o.date < firstDay || o.date > addDays_(today, conf.days)) throw new Error('その日は予約を受け付けていません');
  if (o.date === today && o.start <= Number(Utilities.formatDate(new Date(), TZ, 'H'))) {
    throw new Error('すでに始まっている時間は予約できません');
  }
}

/** 氏名・用途・人数・電話番号が入っているか確かめる */
function checkDetails_(o) {
  if (!o.name || !o.purpose || !o.phone) throw new Error('氏名・用途・電話番号を入力してください');
  if (!(o.people >= 1 && o.people <= 300)) throw new Error('人数を正しく入力してください');
}

function reserve_(userId, b) {
  const conf = getSettings_();
  const o = readInput_(b);
  checkWhen_(o, conf);
  checkDetails_(o);
  const date = o.date, start = o.start, end = o.end, name = o.name, purpose = o.purpose;
  const phone = o.phone, people = o.people, note = o.note;
  const today = today_();

  const req = { date: date, start: start, end: end };
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  let id;
  try {
    // ロックをかけた状態で、もう一度空きを確認する（二重予約の防止）
    const all = readReservations_(conf, true);
    const clash = all.find(function (r) { return ACTIVE.indexOf(r.status) >= 0 && overlap_(r, req); });
    if (clash) throw new Error('申し訳ありません。' + range_(clash) + 'にすでに予約が入っています');
    const mineCount = all.filter(function (r) {
      return r.user === userId && r.date >= today && ACTIVE.indexOf(r.status) >= 0;
    }).length;
    if (mineCount >= conf.limit) throw new Error('予約は1人' + conf.limit + '件までです');

    id = newId_(usedIds_(all));
    appendReservation_({
      id: id, date: date, start: start, end: end, name: name, purpose: purpose,
      people: people, phone: phone, route: 'LINE', status: STATUS.TEMP, user: userId, memo: '', note: note,
    });
  } finally {
    lock.releaseLock();
  }

  const r = { id: id, date: date, start: start, end: end, name: name, purpose: purpose, people: people, phone: phone, note: note };
  sendAll_([
    pushReq_(userId, message_(STATUS.TEMP, r, conf, '')),
    staffReq_('【担当者向け】新しい仮予約があります\n' +
      fmtJp_(date) + ' ' + range_(r) + '\n' + purpose + '（' + name + '・' + people + '人）\n' +
      '電話：' + phone + (note ? '\n備考：' + note : '') +
      '\n\n予定表を確認し、予約画面の「担当者メニュー」から確定してください。'),
  ]);
  return { ok: true, id: id };
}

function mine_(userId) {
  const today = today_();
  const list = readReservations_(getSettings_())
    .filter(function (r) { return r.user === userId && r.date >= today && ACTIVE.indexOf(r.status) >= 0; })
    .sort(byDateTime_)
    .map(function (r) {
      return {
        id: r.id, date: r.date, start: hourStr_(r.start), end: hourStr_(r.end), purpose: r.purpose, status: r.status,
        // 「変更」の画面に今の内容を出すため（本人の予約だけなので、電話番号を返してよい）
        startH: r.start, endH: r.end, name: r.name, people: r.people, phone: r.phone, note: r.note,
      };
    });
  return { ok: true, list: list };
}

function cancel_(userId, id) {
  const conf = getSettings_();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  let r;
  try {
    r = readReservations_(conf, true).find(function (x) { return x.id === String(id) && x.user === userId; });
    if (!r) throw new Error('予約が見つかりません');
    if (ACTIVE.indexOf(r.status) < 0) throw new Error('この予約はすでに取り消されています');
    if (r.date < today_()) throw new Error('過去の予約は取り消せません');
    r.prevStatus = r.status;
    setStatus_(r.row, STATUS.CANCEL);
  } finally {
    lock.releaseLock();
  }
  sendAll_([
    pushReq_(userId, message_(STATUS.CANCEL, r, conf, '')),
    staffReq_('【担当者向け】予約が取り消されました\n' +
      fmtJp_(r.date) + ' ' + range_(r) + '\n' + who_(r) + '\n' +
      (r.prevStatus === STATUS.OK ? '\n確定済みの予約でした。予定表から消してください。' : '')),
  ]);
  return { ok: true };
}

/**
 * 自分の予約を変更する
 *   - 日時を変えたとき：確定済みでも「仮予約」に戻し、担当者がもう一度確認する
 *   - 氏名・用途・人数・電話番号・備考だけを変えたとき：状態はそのまま
 * 予約番号は変わらない。担当メモに変更の記録を残す。
 */
function modify_(userId, b) {
  const conf = getSettings_();
  const o = readInput_(b);
  checkDetails_(o);
  const today = today_();
  const nowHour = Number(Utilities.formatDate(new Date(), TZ, 'H'));

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  let r, old, timeChanged, changed, newStatus;
  try {
    const all = readReservations_(conf, true);
    r = all.find(function (x) { return x.id === String(b.id) && x.user === userId; });
    if (!r) throw new Error('予約が見つかりません');
    if (ACTIVE.indexOf(r.status) < 0) throw new Error('取り消された予約は変更できません');
    if (r.date < today || (r.date === today && r.start <= nowHour)) throw new Error('すでに始まった予約は変更できません');

    timeChanged = o.date !== r.date || o.start !== r.start || o.end !== r.end;
    if (timeChanged) {
      checkWhen_(o, conf);
      const clash = all.find(function (x) {
        return x.row !== r.row && ACTIVE.indexOf(x.status) >= 0 && overlap_(x, o);
      });
      if (clash) throw new Error('申し訳ありません。' + range_(clash) + 'にすでに予約が入っています');
    }

    // 変わった項目（担当者へのお知らせ用）
    changed = [];
    if (timeChanged) changed.push('日時');
    if (o.name !== r.name) changed.push('氏名・団体名');
    if (o.purpose !== r.purpose) changed.push('用途');
    if (String(o.people) !== String(r.people)) changed.push('人数');
    if (o.phone !== r.phone) changed.push('電話番号');
    if (o.note !== r.note) changed.push('備考');
    if (!changed.length) throw new Error('変更された内容がありません');

    old = { date: r.date, start: r.start, end: r.end, status: r.status };
    newStatus = timeChanged ? STATUS.TEMP : r.status;

    const t = function (v) { return v === '' || v == null ? '' : "'" + v; };
    const sh = sheet_(SHEET_RES);
    ensureResHeader_(sh);
    // 利用日〜人数（C〜H列）は並んでいるので、まとめて書く
    sh.getRange(r.row, COL.DATE + 1, 1, 6).setValues([[
      t(o.date), t(hourStr_(o.start)), t(hourStr_(o.end)), t(o.name), t(o.purpose), o.people,
    ]]);
    sh.getRange(r.row, COL.PHONE + 1).setValue(t(o.phone));
    sh.getRange(r.row, COL.NOTE + 1).setValue(t(o.note));
    sh.getRange(r.row, COL.STATUS + 1).setValue(newStatus);
    sh.getRange(r.row, COL.UPDATED + 1).setValue(new Date());
    appendMemo_(r.row, timeChanged
      ? '本人が変更（前：' + old.date + ' ' + range_(old) + '）'
      : '本人が変更（' + changed.join('・') + '）');
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }

  const nr = {
    id: r.id, date: o.date, start: o.start, end: o.end, name: o.name, purpose: o.purpose,
    people: o.people, phone: o.phone, note: o.note,
  };
  const oldWhen = fmtJp_(old.date) + ' ' + range_(old);
  const tail = conf.contact ? '\n\nお問い合わせ：' + conf.contact : '';
  const userText = '【自治会館】予約を変更しました\n予約番号：' + nr.id +
    '\n利用日：' + fmtJp_(nr.date) + '\n時間：' + range_(nr) + '（' + (nr.end - nr.start) + '時間）' +
    '\n用途：' + nr.purpose + (nr.note ? '\n備考：' + nr.note : '') +
    (timeChanged
      ? '\n（変更前：' + oldWhen + '）\n\n日時が変わったため、仮予約に戻りました。担当者が確認のうえ、確定のお知らせをお送りします。'
      : '') + tail;
  let staffText = '【担当者向け】予約が変更されました（' + changed.join('・') + '）\n' +
    fmtJp_(nr.date) + ' ' + range_(nr) + '\n' + nr.purpose + '（' + nr.name + '・' + nr.people + '人）\n' +
    '電話：' + nr.phone + (nr.note ? '\n備考：' + nr.note : '');
  if (timeChanged) {
    staffText += '\n変更前：' + oldWhen + '\n\n' + (old.status === STATUS.OK
      ? '確定済みの予約でした。予定表の変更前の時間を消し、担当者メニューで改めて確定してください。'
      : '予定表を確認し、担当者メニューから確定してください。');
  } else if (old.status === STATUS.OK) {
    staffText += '\n\n確定済みのままです。必要なら予定表の記載を直してください。';
  }
  sendAll_([pushReq_(userId, userText), staffReq_(staffText)]);
  return { ok: true, id: nr.id, status: newStatus, timeChanged: timeChanged };
}

/* ============================================================
 * 担当者
 * ============================================================ */

function whoami_(userId) {
  const s = findStaff_(userId);
  return { ok: true, isStaff: !!s, name: s ? s.name : '' };
}

/** 合言葉で担当者として登録する（間違いは1時間に5回まで） */
function staffRegister_(userId, b) {
  const cache = CacheService.getScriptCache();
  const key = 'reg_' + userId;
  const fails = Number(cache.get(key) || 0);
  if (fails >= 5) throw new Error('合言葉の入力に続けて失敗したため、1時間ほど待ってからやり直してください');

  const conf = getSettings_();
  const name = clean_(b.name, 30);
  if (!name) throw new Error('氏名を入力してください');
  if (!conf.adminCode || String(b.code || '').trim() !== conf.adminCode) {
    cache.put(key, String(fails + 1), 3600);
    throw new Error('合言葉が違います');
  }
  cache.remove(key);

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = sheet_(SHEET_STAFF);
    const s = findStaff_(userId, true);
    if (s) {
      sh.getRange(s.row, 2).setValue("'" + name);
      sh.getRange(s.row, 4).setValue(true);
    } else {
      sh.getRange(sh.getLastRow() + 1, 1, 1, 4).setValues([[new Date(), "'" + name, "'" + userId, true]]);
    }
  } finally {
    lock.releaseLock();
  }
  MEMO_.staff = null;
  return { ok: true, isStaff: true, name: name };
}

/** 担当者でなければエラーにする。担当者なら担当者情報を返す */
function requireStaff_(userId) {
  const s = findStaff_(userId);
  if (!s) throw new Error('担当者として登録されていません');
  return s;
}

/** 担当者を探す（includeInactive が true なら無効の人も含める） */
/** 担当者シートの中身（1回の処理で1度だけ読む） */
function staffRows_() {
  if (MEMO_.staff) return MEMO_.staff;
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET_STAFF);
  MEMO_.staff = (!sh || sh.getLastRow() < 2) ? [] : sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues();
  return MEMO_.staff;
}

function findStaff_(userId, includeInactive) {
  const rows = staffRows_();
  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][2]).trim() === userId) {
      const active = rows[i][3] === true || String(rows[i][3]).toUpperCase() === 'TRUE';
      if (!active && !includeInactive) return null;
      return { row: i + 2, name: String(rows[i][1]).trim(), user: userId, active: active };
    }
  }
  return null;
}

function staffIds_() {
  return staffRows_()
    .filter(function (r) { return r[3] === true || String(r[3]).toUpperCase() === 'TRUE'; })
    .map(function (r) { return String(r[2]).trim(); })
    .filter(String);
}

/** 担当者メニュー用：今日以降の仮予約と確定済み予約（個人情報を含む） */
function staffList_() {
  const conf = getSettings_();
  const today = today_();
  const items = readReservations_(conf)
    .filter(function (r) { return r.date >= today && ACTIVE.indexOf(r.status) >= 0; })
    .sort(byDateTime_)
    .map(function (r) {
      return {
        id: r.id, date: r.date, start: r.start, end: r.end, name: r.name, purpose: r.purpose,
        people: r.people, phone: r.phone, route: r.route, status: r.status, memo: r.memo, note: r.note,
        created: r.created ? Utilities.formatDate(r.created, TZ, 'M/d HH:mm') : '',
      };
    });
  return {
    ok: true, open: conf.open, close: conf.close,
    pending: items.filter(function (r) { return r.status === STATUS.TEMP; }),
    upcoming: items.filter(function (r) { return r.status === STATUS.OK; }),
  };
}

/** 担当者メニューから確定・お断り・キャンセル */
function staffSetStatus_(staff, b) {
  const status = String(b.status);
  if ([STATUS.OK, STATUS.NG, STATUS.CANCEL].indexOf(status) < 0) throw new Error('操作が正しくありません');
  const conf = getSettings_();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  let r;
  let result;
  try {
    const all = readReservations_(conf, true);
    r = all.find(function (x) { return x.id === String(b.id); });
    if (!r) throw new Error('予約が見つかりません');
    result = applyStatus_(r, status, all, conf, clean_(b.reason, 100));
    if (result.error) throw new Error(result.error);
    appendMemo_(r.row, status + '（' + staff.name + '）');
  } finally {
    lock.releaseLock();
  }
  return { ok: true, note: result.note };
}

/** 担当者メニューから紙・電話の予約や休館を登録する（状態は「確定」） */
function staffAdd_(staff, b) {
  const conf = getSettings_();
  const route = String(b.route);
  if (['紙', '電話', '休館'].indexOf(route) < 0) throw new Error('受付経路が正しくありません');
  const date = toDateStr_(b.date);
  if (!date) throw new Error('日付が正しくありません');
  if (date < today_()) throw new Error('過去の日付は登録できません');
  const start = Number(b.start);
  const end = Number(b.end);
  checkHours_(start, end, conf);

  const isClosed = route === '休館';
  const name = isClosed ? (clean_(b.name, 50) || '休館') : clean_(b.name, 50);
  const purpose = clean_(b.purpose, 100);
  const people = b.people === '' || b.people == null ? '' : Number(b.people);
  const phone = cleanPhone_(b.phone);
  if (!name) throw new Error('氏名・団体名を入力してください');
  if (people !== '' && !(people >= 1 && people <= 300)) throw new Error('人数を正しく入力してください');

  const req = { date: date, start: start, end: end };
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  let id;
  try {
    const all = readReservations_(conf, true);
    const clash = all.filter(function (r) { return ACTIVE.indexOf(r.status) >= 0 && overlap_(r, req); });
    if (clash.length) {
      throw new Error('次の予約と時間が重なっています。先にそちらを処理してください。\n' +
        clash.map(function (r) { return range_(r) + ' ' + who_(r) + '［' + r.status + '］'; }).join('\n'));
    }
    id = newId_(usedIds_(all));
    appendReservation_({
      id: id, date: date, start: start, end: end, name: name, purpose: purpose,
      people: people, phone: phone, route: route, status: STATUS.OK, user: '', note: clean_(b.note, 200),
      memo: '担当者登録（' + staff.name + '）' + (b.memo ? ' ' + clean_(b.memo, 100) : ''),
    });
  } finally {
    lock.releaseLock();
  }
  return { ok: true, id: id };
}

/**
 * 担当者メニューから予約の内容を修正する（LINE・紙・電話・休館のどれでも）
 *   - 状態（仮予約・確定）と受付経路は変えない
 *   - 決まりは「登録」と同じ（過去の日付は不可、開館〜閉館の間、重なる予約は不可）
 *   - LINE予約で、予約者に関わる内容が変わったときは、予約者にお知らせを送る
 *   - 担当メモに「修正（担当者名）」の記録を残す
 */
function staffEdit_(staff, b) {
  const conf = getSettings_();
  const date = toDateStr_(b.date);
  if (!date) throw new Error('日付が正しくありません');
  if (date < today_()) throw new Error('過去の日付にはできません');
  const start = Number(b.start);
  const end = Number(b.end);
  checkHours_(start, end, conf);
  const people = b.people === '' || b.people == null ? '' : Number(b.people);
  if (people !== '' && !(people >= 1 && people <= 300)) throw new Error('人数を正しく入力してください');

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  let r, old, timeChanged, changed, o;
  try {
    const all = readReservations_(conf, true);
    r = all.find(function (x) { return x.id === String(b.id); });
    if (!r) throw new Error('予約が見つかりません');
    if (ACTIVE.indexOf(r.status) < 0) throw new Error('取り消された予約は修正できません');
    if (r.date < today_()) throw new Error('過去の予約は修正できません');

    const isClosed = r.route === '休館';
    o = {
      date: date, start: start, end: end,
      name: isClosed ? (clean_(b.name, 50) || '休館') : clean_(b.name, 50),
      purpose: clean_(b.purpose, 100), people: people, phone: cleanPhone_(b.phone),
      note: clean_(b.note, 200), memo: clean_(b.memo, 500),
    };
    if (!o.name) throw new Error('氏名・団体名を入力してください');
    if (r.route === 'LINE' && (!o.purpose || o.people === '' || !o.phone)) {
      throw new Error('LINEの予約は、用途・人数・電話番号を空にできません');
    }

    timeChanged = date !== r.date || start !== r.start || end !== r.end;
    if (timeChanged) {
      const clash = all.filter(function (x) {
        return x.row !== r.row && ACTIVE.indexOf(x.status) >= 0 && overlap_(x, o);
      });
      if (clash.length) {
        throw new Error('次の予約と時間が重なっています。先にそちらを処理してください。\n' +
          clash.map(function (x) { return range_(x) + ' ' + who_(x) + '［' + x.status + '］'; }).join('\n'));
      }
    }

    // 変わった項目（予約者に関わるもの。担当者メモは含めない）
    changed = [];
    if (timeChanged) changed.push('日時');
    if (o.name !== r.name) changed.push('氏名・団体名');
    if (o.purpose !== r.purpose) changed.push('用途');
    if (String(o.people) !== String(r.people)) changed.push('人数');
    if (o.phone !== r.phone) changed.push('電話番号');
    if (o.note !== r.note) changed.push('備考');
    const memoChanged = o.memo !== r.memo;
    if (!changed.length && !memoChanged) throw new Error('変更された内容がありません');

    old = { date: r.date, start: r.start, end: r.end };
    const t = function (v) { return v === '' || v == null ? '' : "'" + v; };
    const sh = sheet_(SHEET_RES);
    ensureResHeader_(sh);
    // 利用日〜人数（C〜H列）は並んでいるので、まとめて書く
    sh.getRange(r.row, COL.DATE + 1, 1, 6).setValues([[
      t(date), t(hourStr_(start)), t(hourStr_(end)), t(o.name), t(o.purpose), o.people,
    ]]);
    sh.getRange(r.row, COL.PHONE + 1).setValue(t(o.phone));
    sh.getRange(r.row, COL.NOTE + 1).setValue(t(o.note));
    sh.getRange(r.row, COL.MEMO + 1).setValue(t(o.memo));
    sh.getRange(r.row, COL.UPDATED + 1).setValue(new Date());
    appendMemo_(r.row, '修正（' + staff.name + '）' +
      (timeChanged ? '前：' + old.date + ' ' + range_(old) : (changed.length ? changed.join('・') : '担当メモ')));
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }

  let note = '';
  if (r.route === 'LINE' && r.user && changed.length) {
    const nr = { id: r.id, date: o.date, start: o.start, end: o.end };
    const tail = conf.contact ? '\n\nお問い合わせ：' + conf.contact : '';
    const text = '【自治会館】担当者が予約の内容を変更しました（' + changed.join('・') + '）\n予約番号：' + r.id +
      '\n利用日：' + fmtJp_(nr.date) + '\n時間：' + range_(nr) + '（' + (nr.end - nr.start) + '時間）' +
      '\n用途：' + o.purpose + '（' + o.name + '・' + o.people + '人）' + (o.note ? '\n備考：' + o.note : '') +
      (timeChanged ? '\n（変更前：' + fmtJp_(old.date) + ' ' + range_(old) + '）' : '') +
      '\n状態：' + r.status + tail;
    note = push_(r.user, text) ? '（予約者にLINE通知済み）' : '（予約者へのLINE通知に失敗）';
  }
  return { ok: true, id: r.id, note: note };
}

/* ============================================================
 * 印刷用の予定表（前半1〜15日・後半16日〜月末の2ページ、A4横）
 * ============================================================ */

/** シートのメニューから：月を聞いて予定表シートを作り、必要ならPDFも保存する */
function menuMakeSchedule() {
  const ui = SpreadsheetApp.getUi();
  const def = Utilities.formatDate(new Date(), TZ, 'yyyy/MM');
  const r = ui.prompt('予定表を作る月を入力してください（例 ' + def + '）\n空欄なら今月です。', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  try {
    const ym = parseYm_(r.getResponseText().trim() || def);
    const sheets = buildSchedule_(ym.y, ym.m);
    SpreadsheetApp.getActive().setActiveSheet(sheets[0]);
    const yes = ui.alert(ym.y + '年' + ym.m + '月 の予定表を「' + sheets[0].getName() + '」「' + sheets[1].getName() +
      '」シートに作りました。\nPDF（2ページ）も作ってGoogleドライブに保存しますか？', ui.ButtonSet.YES_NO);
    if (yes === ui.Button.YES) {
      const f = savePdf_(sheets, ym.y, ym.m);
      ui.alert('PDFを保存しました。\n' + f.name + '\n' + f.url);
    }
  } catch (err) {
    ui.alert('予定表を作れませんでした：' + (err.message || err));
  }
}

/** 担当者メニューから：PDFを作ってリンクを返す */
function staffSchedule_(b) {
  const ym = parseYm_(b.ym);
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sheets = buildSchedule_(ym.y, ym.m);
    const f = savePdf_(sheets, ym.y, ym.m);
    return { ok: true, url: f.url, name: f.name };
  } finally {
    lock.releaseLock();
  }
}

/** 前半・後半の2枚の予定表シートを作り直す */
function buildSchedule_(y, m) {
  const conf = getSettings_();
  const ss = SpreadsheetApp.getActive();
  const old = ss.getSheetByName(SHEET_PRINT); // 第4版の1枚形式のシートが残っていれば消す
  if (old) ss.deleteSheet(old);

  const ym = y + '-' + ('0' + m).slice(-2);
  const last = new Date(Date.UTC(y, m, 0)).getUTCDate();
  const hol = holidays_(y, m);
  const list = readReservations_(conf)
    .filter(function (r) { return r.date.indexOf(ym + '-') === 0 && ACTIVE.indexOf(r.status) >= 0; })
    .sort(byDateTime_);
  const made = new Date();
  return [
    buildHalf_(SHEET_PRINT + '（前半）', y, m, 1, 15, '前半', conf, hol, list, made),
    buildHalf_(SHEET_PRINT + '（後半）', y, m, 16, last, '後半', conf, hol, list, made),
  ];
}

/**
 * 予定表1ページ分のシートを作る
 *   行：日付（fromDay〜toDay）、列：開館〜閉館の1時間ずつ
 *   予約が入っている時間はセルを結合して名前を表示（電話番号は載せない）
 */
function buildHalf_(name, y, m, fromDay, toDay, halfLabel, conf, hol, list, made) {
  const ss = SpreadsheetApp.getActive();
  const old = ss.getSheetByName(name);
  if (old) ss.deleteSheet(old);
  const sh = ss.insertSheet(name);
  sh.setHiddenGridlines(true);

  const H = conf.close - conf.open;   // 時間の列の数
  const C0 = 3;                       // 最初の時間の列（A:日 B:曜 の次）
  const memoCol = C0 + H;             // 備考の列（いちばん右）
  const lastCol = memoCol;
  const HEAD = 3;                     // 見出しの行
  const n = toDay - fromDay + 1;      // 日数
  const ym = y + '-' + ('0' + m).slice(-2);
  if (sh.getMaxColumns() < lastCol) sh.insertColumnsAfter(sh.getMaxColumns(), lastCol - sh.getMaxColumns());

  // 列の幅・行の高さ（手書きしやすいように大きめ）
  sh.setColumnWidth(1, 34);
  sh.setColumnWidth(2, 28);
  sh.setColumnWidths(C0, H, 50);
  sh.setColumnWidth(memoCol, 190);

  // タイトルと説明
  sh.getRange(1, 1, 1, lastCol - 1).merge()
    .setValue('桜台自治会館 利用予定表　' + y + '年' + m + '月　' + halfLabel + '（' + fromDay + '日〜' + toDay + '日）')
    .setFontSize(16).setFontWeight('bold').setVerticalAlignment('middle');
  sh.setRowHeight(1, 60);
  if (conf.pageUrl) putQr_(sh.getRange(1, lastCol), conf.pageUrl);
  sh.getRange(2, 1, 1, lastCol).merge()
    .setValue(Utilities.formatDate(made, TZ, 'yyyy/M/d H:mm') + ' 時点　　' +
      '緑：確定　黄：仮予約（担当者確認中）　灰：休館' +
      (conf.pageUrl ? '　　予約はLINE（右上のQRコード）または担当者へ' : '　　予約はLINEまたは担当者へ'))
    .setFontSize(10).setFontColor('#555555');
  sh.setRowHeight(2, 22);

  // 見出しと日付の行
  const W = '日月火水木金土';
  const rows = [];
  const head = ['日', '曜'];
  for (let h = conf.open; h < conf.close; h++) head.push(h + '時');
  head.push('備考');
  rows.push(head);
  const info = [];
  for (let d = fromDay; d <= toDay; d++) {
    const date = ym + '-' + ('0' + d).slice(-2);
    const w = new Date(Date.UTC(y, m - 1, d)).getUTCDay();
    const row = new Array(lastCol).fill('');
    row[0] = d;
    row[1] = W.charAt(w);
    row[lastCol - 1] = hol[date] || '';
    rows.push(row);
    info.push({ w: w, hol: !!hol[date] });
  }
  sh.getRange(HEAD, 1, rows.length, lastCol).setValues(rows)
    .setFontSize(10).setHorizontalAlignment('center').setVerticalAlignment('middle')
    .setBorder(true, true, true, true, true, true, '#777777', SpreadsheetApp.BorderStyle.SOLID);
  sh.getRange(HEAD, 1, 1, lastCol).setBackground('#e8e8e8').setFontWeight('bold');
  sh.getRange(HEAD + 1, 1, n, 2).setFontSize(13).setFontWeight('bold');
  sh.getRange(HEAD + 1, memoCol, n, 1).setHorizontalAlignment('left').setFontSize(9)
    .setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
  sh.setRowHeight(HEAD, 24);
  sh.setRowHeights(HEAD + 1, n, 36);
  info.forEach(function (x, i) {
    const color = (x.w === 0 || x.hol) ? '#fde4e4' : (x.w === 6 ? '#e3edfb' : null);
    if (color) sh.getRange(HEAD + 1 + i, 1, 1, 2).setBackground(color);
  });

  // 予約を書き込む
  const taken = {};
  const extra = {};
  list.forEach(function (r) {
    const d = Number(r.date.slice(8));
    if (d < fromDay || d > toDay) return;
    const s = Math.max(r.start, conf.open);
    const e = Math.min(r.end, conf.close);
    if (s >= e) return;
    const closed = r.route === '休館';
    let text = closed ? '休館' : (r.status === STATUS.TEMP ? '(仮)' : '') + who_(r);
    if (closed && r.purpose) text += '：' + r.purpose;

    const t = taken[d] = taken[d] || {};
    let clash = false;
    for (let h = s; h < e; h++) if (t[h]) clash = true;
    if (clash) { // 時間が重なる予約は備考欄に書く（通常は起きない）
      (extra[d] = extra[d] || []).push('重複 ' + range_(r) + ' ' + text);
      return;
    }
    for (let h = s; h < e; h++) t[h] = true;
    // 予約の備考は、その日の備考欄に「開始時刻 備考」で書く（長いものは30文字で切る）
    if (conf.printNote && r.note) {
      const note = r.note.length > 30 ? r.note.slice(0, 30) + '…' : r.note;
      (extra[d] = extra[d] || []).push(s + '時〜 ' + note);
    }

    const cell = sh.getRange(HEAD + 1 + (d - fromDay), C0 + (s - conf.open), 1, e - s);
    if (e - s > 1) cell.merge();
    cell.setValue("'" + text)
      .setFontSize(10)
      .setBackground(closed ? '#cccccc' : (r.status === STATUS.OK ? '#c8ecd4' : '#fde7b0'))
      .setWrapStrategy(e - s > 1 ? SpreadsheetApp.WrapStrategy.CLIP : SpreadsheetApp.WrapStrategy.WRAP)
      .setHorizontalAlignment(e - s > 1 ? 'left' : 'center');
  });
  Object.keys(extra).forEach(function (d) {
    const c = sh.getRange(HEAD + 1 + (Number(d) - fromDay), memoCol);
    c.setValue("'" + [String(c.getValue())].concat(extra[d]).filter(String).join(' / '));
  });

  // 表の下に問い合わせ先（設定シートの「問い合わせ先」）
  if (conf.contact) {
    const foot = HEAD + n + 1;
    sh.setRowHeight(foot, 30);
    sh.getRange(foot, 1, 1, lastCol).merge()
      .setValue("'お問い合わせ：" + conf.contact)
      .setFontSize(12).setFontWeight('bold').setHorizontalAlignment('right').setVerticalAlignment('middle');
  }

  SpreadsheetApp.flush();
  return sh;
}

/**
 * 予約ページのQRコードを、画像そのものとしてセルに埋め込む
 * （IMAGE関数だと表示のたびに外部から読み込むため、PDFにしたときに #REF! になることがある）
 */
function putQr_(cell, url) {
  const cache = CacheService.getScriptCache();
  const key = 'qr_' + Utilities.base64EncodeWebSafe(url).slice(0, 200);
  let b64 = cache.get(key);
  try {
    if (!b64) {
      const res = UrlFetchApp.fetch('https://api.qrserver.com/v1/create-qr-code/?size=200x200&margin=4&data=' +
        encodeURIComponent(url), { muteHttpExceptions: true });
      if (res.getResponseCode() !== 200) throw new Error('QRコードを取得できません（' + res.getResponseCode() + '）');
      b64 = Utilities.base64Encode(res.getBlob().getBytes());
      cache.put(key, b64, 21600); // 6時間
    }
    const image = SpreadsheetApp.newCellImage()
      .setSourceUrl('data:image/png;base64,' + b64)
      .setAltTextTitle('予約ページのQRコード')
      .build();
    cell.setValue(image).setHorizontalAlignment('right').setVerticalAlignment('middle');
  } catch (err) {
    console.warn('QRコードを入れられませんでした', err);
    cell.setValue('予約はLINEから').setFontSize(9).setHorizontalAlignment('right');
  }
}

/**
 * 予定表シート（前半・後半）を、1シート1ページのPDF（A4横・2ページ）にして
 * Googleドライブの「自治会館予定表」フォルダに保存する。
 * 2枚だけを入れた一時的なスプレッドシートを作ってPDFにし、終わったら削除する。
 */
function savePdf_(sheets, y, m) {
  const tmp = SpreadsheetApp.create('予定表PDF作成用（自動で削除されます）');
  let blob;
  try {
    const first = tmp.getSheets()[0];
    sheets.forEach(function (sh) {
      const c = sh.copyTo(tmp);
      c.setName(sh.getName());
      c.setHiddenGridlines(true);
    });
    tmp.deleteSheet(first);
    SpreadsheetApp.flush();

    const params = [
      'format=pdf', 'size=A4', 'portrait=false', 'scale=4', 'gridlines=false',
      'sheetnames=false', 'printtitle=false', 'pagenum=UNDEFINED', 'fzr=false',
      'top_margin=0.4', 'bottom_margin=0.4', 'left_margin=0.4', 'right_margin=0.4',
      'horizontal_alignment=CENTER', 'vertical_alignment=TOP',
    ];
    const res = UrlFetchApp.fetch('https://docs.google.com/spreadsheets/d/' + tmp.getId() + '/export?' + params.join('&'), {
      headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
      muteHttpExceptions: true,
    });
    if (res.getResponseCode() !== 200) throw new Error('PDFの作成に失敗しました（コード ' + res.getResponseCode() + '）');
    blob = res.getBlob();
  } finally {
    DriveApp.getFileById(tmp.getId()).setTrashed(true);
  }

  const name = '自治会館予定表_' + y + '-' + ('0' + m).slice(-2) + '.pdf';
  const folders = DriveApp.getFoldersByName(PDF_FOLDER);
  const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(PDF_FOLDER);
  const olds = folder.getFilesByName(name);
  while (olds.hasNext()) olds.next().setTrashed(true); // 同じ月の古いPDFはゴミ箱へ
  const file = folder.createFile(blob.setName(name));
  try {
    // スマホで開けるように「リンクを知っている人は閲覧可」にする
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (err) {
    console.warn('共有設定を変更できませんでした', err);
  }
  return { url: file.getUrl(), name: name };
}

/** その月の日本の祝日 { 'yyyy-MM-dd': '祝日名' } */
function holidays_(y, m) {
  const all = holidaysOfYear_(y);
  const prefix = y + '-' + ('0' + m).slice(-2) + '-';
  const set = {};
  Object.keys(all).forEach(function (k) { if (k.indexOf(prefix) === 0) set[k] = all[k]; });
  return set;
}

/**
 * 1年分の日本の祝日を計算する（2020年以降の祝日法に対応）
 *   春分・秋分の日は計算式による（2099年まで有効）。
 *   振替休日（祝日が日曜なら、次の祝日でない日）と、国民の休日（祝日にはさまれた平日）も含む。
 *   ※法改正や特例で祝日が変わったときは、ここを直してください。
 */
function holidaysOfYear_(y) {
  const pad = function (n) { return ('0' + n).slice(-2); };
  const key = function (mo, d) { return y + '-' + pad(mo) + '-' + pad(d); };
  const dow = function (mo, d) { return new Date(Date.UTC(y, mo - 1, d)).getUTCDay(); };
  // その月の第n月曜日の日付
  const nthMonday = function (mo, n) { return 1 + ((1 - dow(mo, 1) + 7) % 7) + (n - 1) * 7; };
  const base = y - 1980;
  const shunbun = Math.floor(20.8431 + 0.242194 * base - Math.floor(base / 4));
  const shubun = Math.floor(23.2488 + 0.242194 * base - Math.floor(base / 4));

  const h = {};
  [
    [1, 1, '元日'], [1, nthMonday(1, 2), '成人の日'], [2, 11, '建国記念の日'], [2, 23, '天皇誕生日'],
    [3, shunbun, '春分の日'], [4, 29, '昭和の日'], [5, 3, '憲法記念日'], [5, 4, 'みどりの日'],
    [5, 5, 'こどもの日'], [7, nthMonday(7, 3), '海の日'], [8, 11, '山の日'], [9, nthMonday(9, 3), '敬老の日'],
    [9, shubun, '秋分の日'], [10, nthMonday(10, 2), 'スポーツの日'], [11, 3, '文化の日'], [11, 23, '勤労感謝の日'],
  ].forEach(function (x) { h[key(x[0], x[1])] = x[2]; });

  // 1年分の日付を順に並べる
  const days = [];
  for (let t = Date.UTC(y, 0, 1); t < Date.UTC(y + 1, 0, 1); t += 86400000) {
    const d = new Date(t);
    days.push({ k: key(d.getUTCMonth() + 1, d.getUTCDate()), w: d.getUTCDay() });
  }
  // 国民の休日：前日と翌日が祝日で、日曜でない平日
  for (let i = 1; i < days.length - 1; i++) {
    if (!h[days[i].k] && days[i].w !== 0 && h[days[i - 1].k] && h[days[i + 1].k]) h[days[i].k] = '国民の休日';
  }
  // 振替休日：日曜の祝日の後で、最初の祝日でない日
  for (let i = 0; i < days.length; i++) {
    if (days[i].w === 0 && h[days[i].k] && h[days[i].k] !== '振替休日') {
      let j = i + 1;
      while (j < days.length && h[days[j].k]) j++;
      if (j < days.length) h[days[j].k] = '振替休日';
    }
  }
  return h;
}

/** 「2026/12」「2026-12」「2026年12月」「12」などを年と月にする */
function parseYm_(text) {
  const t = String(text || '').trim()
    .replace(/[０-９]/g, function (c) { return String.fromCharCode(c.charCodeAt(0) - 0xFEE0); });
  let y;
  let mo;
  let mt = t.match(/^(\d{4})\D+(\d{1,2})/);
  if (mt) {
    y = Number(mt[1]);
    mo = Number(mt[2]);
  } else if ((mt = t.match(/^(\d{1,2})\s*月?$/))) {
    const now = today_();
    y = Number(now.slice(0, 4));
    mo = Number(mt[1]);
    if (mo < Number(now.slice(5, 7))) y++; // 今月より前の月は来年とみなす
  }
  if (!y || !(mo >= 1 && mo <= 12)) throw new Error('月の指定が正しくありません（例 2026/12）');
  return { y: y, m: mo };
}

/* ============================================================
 * LINE 連携
 * ============================================================ */

/** LIFFのIDトークンをLINEのサーバーで検証し、ユーザーIDを返す（なりすまし防止） */
function verifyIdToken_(idToken) {
  if (!idToken) throw new Error('LINEでログインしてから操作してください');
  // 同じトークンは、有効期限まで確認結果を使い回す（LINEへの問い合わせを省いて速くする）
  const cache = CacheService.getScriptCache();
  const key = 'idt_' + Utilities.base64EncodeWebSafe(
    Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(idToken)));
  const cached = cache.get(key);
  if (cached) return cached;
  const ids = String(PropertiesService.getScriptProperties().getProperty('LINE_CHANNEL_ID') || '')
    .split(',').map(function (s) { return s.trim(); }).filter(String);
  if (!ids.length) throw new Error('サーバーの設定エラー：LINE_CHANNEL_ID が未設定です');
  for (let i = 0; i < ids.length; i++) {
    const res = UrlFetchApp.fetch('https://api.line.me/oauth2/v2.1/verify', {
      method: 'post',
      payload: { id_token: idToken, client_id: ids[i] },
      muteHttpExceptions: true,
    });
    if (res.getResponseCode() === 200) {
      const j = JSON.parse(res.getContentText());
      if (j.sub) {
        const ttl = Math.min(3600, Math.floor(Number(j.exp || 0) - Date.now() / 1000) - 60);
        if (ttl > 60) cache.put(key, j.sub, ttl);
        return j.sub;
      }
    }
  }
  throw new Error('ログインの有効期限が切れました。画面を閉じて開き直してください');
}

/** 公式LINEから個別にメッセージを送る */
function push_(userId, text) {
  if (!userId) return false;
  return callMessaging_('push', { to: userId, messages: [{ type: 'text', text: text }] });
}

/** 有効な担当者全員に送る */
function notifyStaff_(text) {
  const ids = staffIds_();
  if (!ids.length) return false;
  return callMessaging_('multicast', { to: ids.slice(0, 500), messages: [{ type: 'text', text: text }] });
}

/** 個別送信の依頼を作る（sendAll_ でまとめて送る） */
function pushReq_(userId, text) {
  return userId ? { kind: 'push', payload: { to: userId, messages: [{ type: 'text', text: text }] } } : null;
}

/** 担当者全員への送信の依頼を作る */
function staffReq_(text) {
  const ids = staffIds_();
  return ids.length ? { kind: 'multicast', payload: { to: ids.slice(0, 500), messages: [{ type: 'text', text: text }] } } : null;
}

/** 複数の送信を同時に行う（1件ずつ送るより速い） */
function sendAll_(reqs) {
  const token = PropertiesService.getScriptProperties().getProperty('LINE_MESSAGING_TOKEN');
  reqs = reqs.filter(Boolean);
  if (!token || !reqs.length) return;
  const res = UrlFetchApp.fetchAll(reqs.map(function (q) {
    return {
      url: 'https://api.line.me/v2/bot/message/' + q.kind,
      method: 'post',
      contentType: 'application/json',
      headers: { Authorization: 'Bearer ' + token },
      payload: JSON.stringify(q.payload),
      muteHttpExceptions: true,
    };
  }));
  res.forEach(function (r, i) {
    if (r.getResponseCode() !== 200) console.warn('LINE送信に失敗', reqs[i].kind, r.getResponseCode(), r.getContentText());
  });
}

function callMessaging_(kind, payload) {
  const token = PropertiesService.getScriptProperties().getProperty('LINE_MESSAGING_TOKEN');
  if (!token) return false;
  const res = UrlFetchApp.fetch('https://api.line.me/v2/bot/message/' + kind, {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + token },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true,
  });
  if (res.getResponseCode() !== 200) {
    console.warn('LINE送信に失敗', kind, res.getResponseCode(), res.getContentText());
    return false;
  }
  return true;
}

function message_(status, r, conf, reason) {
  const when = '利用日：' + fmtJp_(r.date) + '\n時間：' + range_(r) + '（' + (r.end - r.start) + '時間）';
  const tail = conf.contact ? '\n\nお問い合わせ：' + conf.contact : '';
  switch (status) {
    case STATUS.TEMP:
      return '【自治会館】仮予約を受け付けました\n予約番号：' + r.id + '\n' + when + '\n用途：' + r.purpose +
        (r.note ? '\n備考：' + r.note : '') +
        '\n\n担当者が確認のうえ、確定のお知らせをお送りします。' + tail;
    case STATUS.OK:
      return '【自治会館】予約が確定しました\n予約番号：' + r.id + '\n' + when + '\n用途：' + r.purpose +
        (r.note ? '\n備考：' + r.note : '') + tail;
    case STATUS.NG:
      return '【自治会館】ご予約をお受けできませんでした\n予約番号：' + r.id + '\n' + when +
        (reason ? '\n理由：' + reason : '') + tail;
    default:
      return '【自治会館】予約を取り消しました\n予約番号：' + r.id + '\n' + when + tail;
  }
}

/* ============================================================
 * 共通の部品
 * ============================================================ */
function sheet_(name) {
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh) throw new Error('「' + name + '」シートがありません。初期設定を実行してください');
  return sh;
}

function getSettings_() {
  if (MEMO_.conf) return MEMO_.conf;
  const s = {};
  sheet_(SHEET_CONF).getDataRange().getValues().slice(1).forEach(function (r) {
    if (r[0] !== '') s[String(r[0]).trim()] = r[1];
  });
  const open = toHour_(s['開館時刻'], false);
  const close = toHour_(s['閉館時刻'], true);
  MEMO_.conf = {
    open: isNaN(open) ? 6 : open,
    close: isNaN(close) ? 22 : close,
    maxHours: Number(s['1回の最長利用時間']) || 8,
    days: Number(s['予約受付日数']) || 60,
    sameDay: String(s['当日予約']).trim() === '可',
    limit: Number(s['1人あたりの予約上限']) || 3,
    contact: String(s['問い合わせ先'] || '').trim(),
    adminCode: String(s['担当者の合言葉'] == null ? '' : s['担当者の合言葉']).trim(),
    pageUrl: String(s['予約ページURL'] || '').trim(),
    printNote: String(s['予定表に備考を載せる'] == null ? '載せる' : s['予定表に備考を載せる']).trim() !== '載せない',
  };
  return MEMO_.conf;
}

/**
 * 予約シートを読み込む。開始・終了は「時」の整数（13:00 → 13）。
 * 休館の行で開始・終了が空欄なら、終日休館として扱う。
 */
function readReservations_(conf, fresh) {
  if (MEMO_.res && !fresh) return MEMO_.res;
  const sh = sheet_(SHEET_RES);
  const last = sh.getLastRow();
  if (last < 2) return (MEMO_.res = []);
  MEMO_.res = sh.getRange(2, 1, last - 1, RES_HEADERS.length).getValues()
    .map(function (r, i) {
      const route = String(r[COL.ROUTE]).trim();
      let start = toHour_(r[COL.START], false);
      let end = toHour_(r[COL.END], true);
      if (route === '休館' && isNaN(start) && isNaN(end)) { start = conf.open; end = conf.close; }
      return {
        row: i + 2,
        id: String(r[COL.ID]).trim(),
        created: r[COL.CREATED] instanceof Date ? r[COL.CREATED] : null,
        date: toDateStr_(r[COL.DATE]),
        start: start,
        end: end,
        name: String(r[COL.NAME]).trim(),
        purpose: String(r[COL.PURPOSE]).trim(),
        people: r[COL.PEOPLE] === '' ? '' : String(r[COL.PEOPLE]),
        phone: String(r[COL.PHONE]).trim(),
        route: route,
        status: String(r[COL.STATUS]).trim(),
        user: String(r[COL.USER]).trim(),
        memo: String(r[COL.MEMO]).trim(),
        note: String(r[COL.NOTE] == null ? '' : r[COL.NOTE]).trim(),
      };
    })
    .filter(function (r) { return r.date && !isNaN(r.start) && !isNaN(r.end) && r.start < r.end; });
  return MEMO_.res;
}

/** 予約を1行追加する（文字列の先頭に ' をつけて、数式や数値への自動変換を防ぐ） */
function appendReservation_(o) {
  const t = function (v) { return v === '' || v == null ? '' : "'" + v; };
  const row = new Array(RES_HEADERS.length).fill('');
  row[COL.ID] = t(o.id);
  row[COL.CREATED] = new Date();
  row[COL.DATE] = t(o.date);
  row[COL.START] = t(hourStr_(o.start));
  row[COL.END] = t(hourStr_(o.end));
  row[COL.NAME] = t(o.name);
  row[COL.PURPOSE] = t(o.purpose);
  row[COL.PEOPLE] = o.people;
  row[COL.PHONE] = t(o.phone);
  row[COL.ROUTE] = o.route;
  row[COL.STATUS] = o.status;
  row[COL.USER] = t(o.user);
  row[COL.MEMO] = t(o.memo);
  row[COL.NOTE] = t(o.note);
  const sh = sheet_(SHEET_RES);
  ensureResHeader_(sh);
  sh.getRange(sh.getLastRow() + 1, 1, 1, row.length).setValues([row]);
  SpreadsheetApp.flush();
  MEMO_.res = null;
}

/** 予約シートの見出しが足りなければ足す（第6版までのシートには「備考」列がない） */
function ensureResHeader_(sh) {
  if (MEMO_.headerOk) return;
  const cell = sh.getRange(1, RES_HEADERS.length);
  if (String(cell.getValue()).trim() !== RES_HEADERS[RES_HEADERS.length - 1]) {
    sh.getRange(1, 1, 1, RES_HEADERS.length).setValues([RES_HEADERS]).setFontWeight('bold').setBackground('#d9ead3');
  }
  MEMO_.headerOk = true;
}

function appendMemo_(row, text) {
  const cell = sheet_(SHEET_RES).getRange(row, COL.MEMO + 1);
  const old = String(cell.getValue()).trim();
  cell.setValue("'" + (old ? old + ' / ' : '') + text);
  MEMO_.res = null;
}

function checkHours_(start, end, conf) {
  if (!Number.isInteger(start) || !Number.isInteger(end) ||
      start < conf.open || end > conf.close || start >= end) {
    throw new Error('時間が正しくありません（' + hourStr_(conf.open) + '〜' + hourStr_(conf.close) + 'の間で選んでください）');
  }
}

/** 同じ日で時間が重なっているか（13〜16 と 16〜18 は重ならない） */
function overlap_(a, b) {
  return a.date === b.date && a.start < b.end && b.start < a.end;
}

function byDateTime_(a, b) {
  return a.date === b.date ? a.start - b.start : (a.date < b.date ? -1 : 1);
}

function setStatus_(row, status) {
  const sh = sheet_(SHEET_RES);
  sh.getRange(row, COL.STATUS + 1).setValue(status);
  sh.getRange(row, COL.UPDATED + 1).setValue(new Date());
  MEMO_.res = null;
}

function usedIds_(all) {
  const used = {};
  all.forEach(function (r) { if (r.id) used[r.id] = true; });
  return used;
}

/** 予約番号：R + 年月日 + 英数字4桁（例 R261205-K3P9） */
function newId_(used) {
  const chars = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
  let id;
  do {
    let rand = '';
    for (let i = 0; i < 4; i++) rand += chars.charAt(Math.floor(Math.random() * chars.length));
    id = 'R' + Utilities.formatDate(new Date(), TZ, 'yyMMdd') + '-' + rand;
  } while (used && used[id]);
  return id;
}

function today_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }

function addDays_(dateStr, n) {
  const d = new Date(dateStr + 'T00:00:00+09:00');
  d.setTime(d.getTime() + n * 86400000);
  return Utilities.formatDate(d, TZ, 'yyyy-MM-dd');
}

/** いろいろな書き方の日付を yyyy-MM-dd にそろえる（2026/12/5 なども可） */
function toDateStr_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  const m = String(v || '').trim().match(/^(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})$/);
  return m ? m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2) : '';
}

/**
 * 時刻を「時」の整数にする。「13:00」「13時」「13」などに対応。
 * 紙・電話の予約で 13:30 のような半端な時刻があれば、
 * 開始は切り捨て（13）、終了は切り上げ（14）にして、その時間帯をふさぐ。
 */
function toHour_(v, isEnd) {
  let h;
  let m = 0;
  if (v instanceof Date) {
    h = Number(Utilities.formatDate(v, TZ, 'H'));
    m = Number(Utilities.formatDate(v, TZ, 'm'));
  } else if (typeof v === 'number') {
    if (v > 0 && v < 1) { const min = Math.round(v * 1440); h = Math.floor(min / 60); m = min % 60; } // 時刻の数値
    else h = v;
  } else {
    const s = String(v || '').trim().replace(/[０-９]/g, function (c) { return String.fromCharCode(c.charCodeAt(0) - 0xFEE0); });
    const mt = s.match(/^(\d{1,2})(?:\s*[:：時]\s*(\d{1,2})?)?/);
    if (!mt) return NaN;
    h = Number(mt[1]);
    m = Number(mt[2] || 0);
  }
  if (!(h >= 0 && h <= 24)) return NaN;
  return (isEnd && m > 0) ? h + 1 : h;
}

function hourStr_(h) { return ('0' + h).slice(-2) + ':00'; }

/** 表示用の「用途（氏名・団体名）」。用途がなければ氏名・団体名だけ */
function who_(r) {
  return r.purpose ? r.purpose + '（' + (r.name || '') + '）' : (r.name || '');
}

function range_(r) { return hourStr_(r.start) + '〜' + hourStr_(r.end); }

/** 2026-12-05 → 2026年12月5日（土） */
function fmtJp_(d) {
  const dt = new Date(d + 'T00:00:00+09:00');
  const w = '日月火水木金土'.charAt(Number(Utilities.formatDate(dt, TZ, 'u')) % 7);
  return Utilities.formatDate(dt, TZ, 'yyyy年M月d日') + '（' + w + '）';
}

function clean_(v, max) {
  return String(v == null ? '' : v).replace(/[\r\n\t]/g, ' ').trim().slice(0, max);
}

function cleanPhone_(v) {
  return clean_(v, 20)
    .replace(/[０-９－]/g, function (c) { return c === '－' ? '-' : String.fromCharCode(c.charCodeAt(0) - 0xFEE0); })
    .replace(/[^\d-]/g, '');
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
