/**
 * 社内投票ポータル（Googleスプレッドシート＋Apps Script）
 *
 * ・メニュー「社内投票」→「フォームを登録」でURLを貼ると、管理シートに1行追加されます
 * ・くり返しは「1回のみ」「毎月」「常時受付」の3種類
 * ・編集用URLがあれば、締切の翌朝に受付を自動で止めます（毎月の投票は開始日に自動で再開）
 *
 * 使い方は「設定手順書.md」を見てください。
 */

// ===== ここだけ必要に応じて変更 =====
const CONFIG = {
  SHEET_NAME: '投票一覧',          // 管理シートのタブ名
  PORTAL_TITLE: '社内投票ポータル', // 一覧ページの見出し
  PORTAL_NOTE: '毎月の社員投票・社内アンケートはこのページから回答できます。ブックマークしておいてください。',
  ENDED_DAYS: 90,                  // 終了した投票を何日前の分まで表示するか
  CLOSED_MESSAGE: 'この投票は締め切りました。社内投票ポータルで次回の受付日をご確認ください。',
  // 常時受付のうち、この種類だけは「いつでも受付」欄に分けて表示（それ以外は「受付中の投票」欄に入る）
  BOX_TYPES: ['依頼・提案'],
};

// 種類ごとの色（ここにない種類は自動で色が付きます）
const TYPE_COLORS = {
  '表彰': '#2563eb',
  '感謝': '#db2777',
  'アンケート': '#ea580c',
  'イベント': '#16a34a',
  '依頼・提案': '#0891b2',
  'その他': '#64748b',
};
const EXTRA_COLORS = ['#9333ea', '#ca8a04', '#4f46e5', '#059669', '#be123c'];
// =====================================

const REPEAT = { ONCE: '1回のみ', MONTHLY: '毎月', ALWAYS: '常時受付' };
const HEADERS = ['投票名', '種類', '説明', 'くり返し', '開始日', '締切日', '回答用URL', '編集用URL（自動締切用・任意）', '結果URL', '状態（自動）'];
const HEADER_NOTES = [
  '社員に見える名前。例：テーマ表彰、2026年 冬の社内アンケート',
  '一覧で色分けされます。候補以外も入力できます',
  '任意。一覧に表示される補足\n毎月の投票は「26.12 健康的で明るく元気な人」のような行を月ごとに並べておくと、その月のテーマだけ自動で表示します（セル内の改行は Alt+Enter）',
  '1回のみ：締切日で終了（空欄も同じ）\n毎月：開始日と締切日の「日にち」で毎月くり返す（例：1日〜20日）\n常時受付：締切なし（勉強会の依頼など）',
  '任意。1回のみ／常時受付：この日から表示。毎月：この日から始まり、毎月この「日にち」に受付開始（空欄なら毎月1日）',
  '1回のみ：必須。この日の終わりまで受付\n毎月：必須。毎月この「日にち」まで受付\n常時受付：空欄でOK',
  '必須。フォームの「送信」→リンクで出るURL（forms.gle/… でも可）。編集画面のURLを入れても自動で回答用に直します',
  '任意。フォーム編集画面のURL（…/edit）。書くと締切の翌朝に受付を自動で止めます（毎月の投票は開始日に自動で再開）',
  '任意。結果を載せたスライドやシートのURL。「結果を見る」が出ます',
  '自動で入ります。手で書かなくてOK',
];
const COL = { NAME: 0, TYPE: 1, DESC: 2, REPEAT: 3, START: 4, END: 5, URL: 6, EDIT_URL: 7, RESULT_URL: 8, STATUS: 9 };

// ---------- メニュー ----------
function onOpen() {
  SpreadsheetApp.getUi().createMenu('社内投票')
    .addItem('フォームを登録（URLを貼るだけ）', 'registerForm')
    .addSeparator()
    .addItem('① 初期設定（最初に1回）', 'setup')
    .addItem('② 毎朝の自動締切をオンにする', 'installDailyTrigger')
    .addItem('今すぐ締切チェックを実行', 'dailyCheck')
    .addSeparator()
    .addItem('提出状況を更新（提出者・未提出者）', 'updateSubmissionSheets')
    .addToUi();
}

// ---------- 初期設定 ----------
function setup() {
  assertAdmin_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  PropertiesService.getScriptProperties().setProperty('SHEET_ID', ss.getId());

  let sh = ss.getSheetByName(CONFIG.SHEET_NAME);
  if (!sh) {
    const first = ss.getSheets()[0];
    // 新しいブックの空の「シート1」はそのまま名前を変えて使う
    if (ss.getSheets().length === 1 && first.getLastRow() === 0) {
      sh = first.setName(CONFIG.SHEET_NAME);
    } else {
      sh = ss.insertSheet(CONFIG.SHEET_NAME, 0);
    }
  }

  sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS])
    .setFontWeight('bold').setBackground('#1e293b').setFontColor('#ffffff').setWrap(true);
  HEADER_NOTES.forEach((n, i) => sh.getRange(1, i + 1).setNote(n));
  sh.setFrozenRows(1);
  [200, 90, 260, 90, 90, 90, 260, 260, 220, 220].forEach((w, i) => sh.setColumnWidth(i + 1, w));

  const rows = sh.getMaxRows() - 1;
  sh.getRange(2, COL.TYPE + 1, rows, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(Object.keys(TYPE_COLORS), true).setAllowInvalid(true).build());
  sh.getRange(2, COL.REPEAT + 1, rows, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList([REPEAT.ONCE, REPEAT.MONTHLY, REPEAT.ALWAYS], true).setAllowInvalid(false).build());
  const dateRule = SpreadsheetApp.newDataValidation().requireDate().setAllowInvalid(false)
    .setHelpText('日付を入力してください（例：2026/12/10）').build();
  sh.getRange(2, COL.START + 1, rows, 2).setDataValidation(dateRule).setNumberFormat('yyyy/mm/dd');
  sh.getRange(2, COL.STATUS + 1, rows, 1).setFontColor('#64748b');

  // 管理者が複数いても壊れにくいよう、見出しと状態列は編集時に警告を出す（スクリプトからの書き込みは止めない）
  sh.getProtections(SpreadsheetApp.ProtectionType.RANGE)
    .filter(p => String(p.getDescription()).indexOf('社内投票') === 0)
    .forEach(p => p.remove());
  sh.getRange(1, 1, 1, HEADERS.length).protect().setDescription('社内投票：見出し（変更しないでください）').setWarningOnly(true);
  sh.getRange(2, COL.STATUS + 1, rows, 1).protect().setDescription('社内投票：状態（自動で入ります）').setWarningOnly(true);

  ss.toast('初期設定が終わりました。次は「デプロイ」で一覧ページを公開してください。', '社内投票', 8);
}

// ---------- フォームを登録 ----------
function registerForm() {
  assertAdmin_();
  const ui = SpreadsheetApp.getUi();
  const res = ui.prompt('フォームを登録',
    'GoogleフォームのURLを貼り付けてください。\n（編集画面のURL・回答用URL・forms.gle のどれでもOK）', ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;

  const info = inspectForm_(res.getResponseText().trim());
  if (!info) { ui.alert('GoogleフォームのURLではないようです。https:// から始まるURLを貼ってください。'); return; }

  const { sheet } = getSheet_();
  const row = HEADERS.map(() => '');
  row[COL.NAME] = info.title || '（投票名を入れてください）';
  row[COL.REPEAT] = REPEAT.ONCE;
  row[COL.URL] = info.answerUrl;
  row[COL.EDIT_URL] = info.editUrl;
  sheet.appendRow(row);
  const r = sheet.getLastRow();
  sheet.getParent().setActiveSheet(sheet);
  sheet.setActiveRange(sheet.getRange(r, COL.TYPE + 1));

  // 自動締切は「自動チェックをオンにした人」の権限で動くので、その人がフォームを編集できるようにする
  let shareNote = '';
  const owner = PropertiesService.getScriptProperties().getProperty('TRIGGER_OWNER');
  const me = Session.getEffectiveUser().getEmail();
  if (info.canEdit && owner && me && owner.toLowerCase() !== me.toLowerCase()) {
    const ans = ui.alert('自動締切の設定',
      '自動締切は ' + owner + ' さんの権限で動きます。\nこのフォームの編集者に ' + owner + ' さんを追加しますか？',
      ui.ButtonSet.YES_NO);
    if (ans === ui.Button.YES) {
      try {
        FormApp.openById(info.id).addEditor(owner);
        shareNote = owner + ' さんをフォームの編集者に追加しました。自動締切が使えます。';
      } catch (e) {
        shareNote = owner + ' さんを編集者に追加できませんでした。フォームの［⋮］→［共同編集者を追加］から追加してください。';
      }
    } else {
      shareNote = '自動締切を使う場合は、フォームの編集者に ' + owner + ' さんを追加してください。';
    }
  }

  ui.alert('登録しました（' + r + '行目）',
    '「' + row[COL.NAME] + '」を追加しました。\n種類・くり返し・締切日を入れると、一覧ページに表示されます。'
    + (info.note ? '\n\n※' + info.note : '')
    + (shareNote ? '\n\n※' + shareNote : ''), ui.ButtonSet.OK);
}

/** URLからフォームの名前・回答用URL・編集用URLを調べる */
function inspectForm_(url) {
  if (!/^https:\/\/(docs\.google\.com\/forms\/|forms\.gle\/)/i.test(url)) return null;
  const id = editId_(url);
  let title = '', answerUrl = answerUrl_(url), editUrl = '', note = '', canEdit = false;
  if (id) {
    editUrl = 'https://docs.google.com/forms/d/' + id + '/edit';
    try {
      const f = FormApp.openById(id);
      title = f.getTitle();
      answerUrl = f.getPublishedUrl();
      canEdit = true;
    } catch (e) {
      note = 'このフォームの編集権限がないため、自動締切は動きません。使う場合は、フォームの持ち主に「自動チェックをオンにした管理者」を編集者に追加してもらってください。';
    }
  } else {
    note = '回答用URLなので、自動締切は使えません。自動で締め切りたい場合は、編集用URL（…/edit）も入れてください。';
  }
  if (!title) {
    try {
      const html = UrlFetchApp.fetch(answerUrl, { followRedirects: true, muteHttpExceptions: true }).getContentText();
      const t = html.match(/<title>([^<]*)<\/title>/i);
      if (t) title = t[1].replace(/&amp;/g, '&').replace(/&quot;/g, '"').replace(/&#39;/g, "'").replace(/&lt;/g, '<').replace(/&gt;/g, '>').trim();
    } catch (e) {}
  }
  return { id: id, title: title, answerUrl: answerUrl, editUrl: editUrl, note: note, canEdit: canEdit };
}

// ---------- 毎朝の自動締切 ----------
function installDailyTrigger() {
  assertAdmin_();
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'dailyCheck')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('dailyCheck').timeBased().everyDays(1).atHour(0).inTimezone('Asia/Tokyo').create();
  // 自動締切はこの人の権限で動く（ほかの管理者がフォームを登録するときに、この人を編集者に追加するか聞く）
  PropertiesService.getScriptProperties().setProperty('TRIGGER_OWNER', Session.getEffectiveUser().getEmail());
  SpreadsheetApp.getActiveSpreadsheet().toast('毎朝0時台に、フォームの受付を自動で止めたり再開したりします。', '社内投票', 8);
}

/** 状態列を更新し、編集用URLがあるフォームの受付をON/OFFする */
function dailyCheck() {
  const { sheet, tz } = getSheet_();
  const today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const last = sheet.getLastRow();
  if (last < 2) return;

  const values = sheet.getRange(2, 1, last - 1, HEADERS.length).getValues();
  const statuses = values.map(r => {
    const it = rowToItem_(r, tz);
    if (!it.name) return [''];
    if (!safeUrl_(it.url)) return ['回答用URLが未入力か、https:// で始まっていません'];
    const p = periodOf_(it, today);
    if (p.state === 'invalid') return [p.reason];

    const editUrl = String(r[COL.EDIT_URL]).trim();
    const old = String(r[COL.STATUS]);
    let label = statusLabel_(p, it);
    let want = null; // true=受付する / false=止める / null=さわらない
    if (p.state === 'open' || p.state === 'always') want = it.repeat === REPEAT.MONTHLY ? true : null;
    if (p.state === 'next') want = false;
    if (p.state === 'ended') {
      if (old.indexOf('自動で締切済み') === 0) return [old];
      want = false;
    }
    if (want === null) return [label];
    if (!editUrl) return [label + (want ? '' : '（フォームの受付は手動で止めてください）')];

    try {
      const form = FormApp.openByUrl(editUrl);
      if (form.isAcceptingResponses() !== want) {
        form.setAcceptingResponses(want);
        if (!want) form.setCustomClosedFormMessage(CONFIG.CLOSED_MESSAGE);
      }
      if (p.state === 'ended') return ['自動で締切済み（' + slash_(today) + '）'];
      return [label + (want ? '・フォーム受付中' : '・フォーム停止中')];
    } catch (err) {
      return [label + '／自動で切り替えできませんでした：編集用URLと、フォームの編集権限を確認してください'];
    }
  });
  sheet.getRange(2, COL.STATUS + 1, statuses.length, 1).setValues(statuses);
  try { SpreadsheetApp.getActiveSpreadsheet().toast('締切チェックが終わりました。', '社内投票', 5); } catch (e) {}
  // 毎朝ついでに提出状況タブも更新する
  try { updateSubmissionSheets_(); } catch (e) {}
}

// ---------- 提出状況（氏名が載るので管理シートだけに出す。ポータルには出さない） ----------
const SUBMIT_SHEET_PREFIX = '提出状況_';

/**
 * 編集用URLがある投票について、フォームの回答を読み、
 * 「提出状況_投票名」タブに提出者・未提出者を書き出す。
 * 名簿は、フォームの「氏名」の質問（プルダウン等）の選択肢をそのまま使う。
 */
function updateSubmissionSheets() {
  assertAdmin_();
  updateSubmissionSheets_();
}

function updateSubmissionSheets_() {
  const { sheet, tz } = getSheet_();
  const ss = sheet.getParent();
  const now = new Date();
  const today = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  const last = sheet.getLastRow();
  if (last < 2) return;
  const results = [];
  sheet.getRange(2, 1, last - 1, HEADERS.length).getValues().forEach(r => {
    const it = rowToItem_(r, tz);
    const editUrl = String(r[COL.EDIT_URL]).trim();
    if (!it.name || !editUrl) return;
    let form;
    try { form = FormApp.openByUrl(editUrl); } catch (e) { results.push(it.name + '：フォームを開けません（編集権限を確認）'); return; }
    const nameItem = findNameItem_(form);
    if (!nameItem) { results.push(it.name + '：氏名の質問がないため対象外'); return; }

    const win = submitWindow_(it, today);
    const subs = collectSubs_(form, nameItem, win, tz);
    const sum = writeSubmissionSheet_(ss, it, win, nameItem.choices, subs, now, tz);
    results.push(it.name + '：提出 ' + sum.submitted + '人／未提出 ' + sum.notYet + '人');
  });
  try { ss.toast(results.join('\n') || '対象の投票がありません', '提出状況を更新しました', 10); } catch (e) {}
}

/** 期間内の回答を氏名ごとに数える → { 氏名: { count, last(Date) } } */
function collectSubs_(form, nameItem, win, tz) {
  const subs = {};
  form.getResponses().forEach(res => {
    const ts = res.getTimestamp();
    const key = toKey_(ts, tz);
    if ((win.start && key < win.start) || (win.end && key > win.end)) return;
    const ir = res.getResponseForItem(nameItem.item);
    const name = ir ? String(ir.getResponse()).trim() : '';
    if (!name || isHeadingChoice_(name)) return;
    const s = subs[name] || (subs[name] = { count: 0, last: null });
    s.count++;
    if (!s.last || ts > s.last) s.last = ts;
  });
  return subs;
}

// ---------- ポータルの「提出したか確かめる」から呼ぶ（誰でも呼べる） ----------
// 返すのは「名簿（フォームの選択肢と同じもの）」「その人が出したか」「人数」だけ。未提出者の一覧は返さない。

function getRoster(voteName) {
  const v = findVote_(voteName);
  if (!v.ok) return v;
  return { ok: true, names: v.nameItem.choices };
}

function getSubmitStatus(voteName, person) {
  const v = findVote_(voteName);
  if (!v.ok) return v;
  person = String(person || '').trim();
  if (v.nameItem.choices.indexOf(person) < 0) return { ok: false, message: '名簿にない名前です。' };

  // 同じ投票への問い合わせが続いても速いように、集計結果を1分だけ覚えておく
  const cache = CacheService.getScriptCache();
  const ckey = 'subs|' + v.it.name + '|' + v.win.start + '|' + v.win.end;
  let data = null;
  try { data = JSON.parse(cache.get(ckey) || 'null'); } catch (e) {}
  if (!data) {
    const subs = collectSubs_(v.form, v.nameItem, v.win, v.tz);
    data = {};
    Object.keys(subs).forEach(n => {
      data[n] = { count: subs[n].count, last: Utilities.formatDate(subs[n].last, v.tz, 'M/d H:mm') };
    });
    try { cache.put(ckey, JSON.stringify(data), 60); } catch (e) {}
  }
  const s = data[person];
  const done = v.nameItem.choices.filter(n => data[n]).length;
  const period = (v.win.start ? slash_(v.win.start) : '') + '〜' + (v.win.end ? slash_(v.win.end) : '');
  return {
    ok: true,
    submitted: !!s,
    count: s ? s.count : 0,
    last: s ? s.last : '',
    period: period,
    done: done,
    total: v.nameItem.choices.length,
  };
}

/** 投票名から、フォーム・氏名の質問・数える期間を探す */
function findVote_(voteName) {
  const { sheet, tz } = getSheet_();
  const last = sheet.getLastRow();
  const rows = last < 2 ? [] : sheet.getRange(2, 1, last - 1, HEADERS.length).getValues();
  const r = rows.find(row => String(row[COL.NAME]).trim() === String(voteName || '').trim());
  if (!r) return { ok: false, message: 'この投票は見つかりませんでした。' };
  const editUrl = String(r[COL.EDIT_URL]).trim();
  if (!editUrl) return { ok: false, message: 'この投票は提出状況を確認できません。' };
  let form;
  try { form = FormApp.openByUrl(editUrl); } catch (e) { return { ok: false, message: '今は確認できません。' }; }
  const nameItem = findNameItem_(form);
  if (!nameItem) return { ok: false, message: 'この投票は氏名を集めていないため確認できません。' };
  const it = rowToItem_(r, tz);
  const today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  return { ok: true, it: it, form: form, nameItem: nameItem, win: submitWindow_(it, today), tz: tz };
}

/**
 * 管理用の操作は、会社のアカウントでログインして管理シートから実行したときだけ動かす。
 * （公開ページからは、どの関数でも呼べてしまうため。ログインしていない人はメールアドレスが空になる）
 */
function assertAdmin_() {
  let email = '';
  try { email = Session.getActiveUser().getEmail(); } catch (e) {}
  if (!email) throw new Error('この操作は、管理シートのメニューから実行してください。');
}

/** 「氏名」「名前」を含むプルダウン／ラジオボタンの質問を探す（最初の1つ） */
function findNameItem_(form) {
  const T = FormApp.ItemType;
  const items = form.getItems();
  for (let i = 0; i < items.length; i++) {
    const item = items[i], type = item.getType();
    if (type !== T.LIST && type !== T.MULTIPLE_CHOICE) continue;
    if (!/氏名|名前/.test(item.getTitle())) continue;
    const typed = type === T.LIST ? item.asListItem() : item.asMultipleChoiceItem();
    const choices = typed.getChoices().map(c => String(c.getValue()).trim()).filter(v => v && !isHeadingChoice_(v));
    return { item: item, choices: choices };
  }
  return null;
}

/** 「あ行」「か行」のような見出し用の選択肢 */
function isHeadingChoice_(v) {
  return /^[ぁ-んァ-ヶ]行$/.test(v) || v === '選択';
}

/**
 * 提出を数える期間
 * 毎月：受付中ならその期間、受付時間外なら直前の期間（初回前は初回の期間）
 * 常時受付：今月の1日〜月末
 * 1回のみ：開始日〜締切日
 */
function submitWindow_(it, today) {
  if (it.repeat === REPEAT.ALWAYS) {
    const ym = today.slice(0, 7);
    return { start: ym + '-01', end: dayIn_(ym, 31), note: '今月分' };
  }
  if (it.repeat === REPEAT.MONTHLY) {
    const p = periodOf_(it, today);
    if (p.state === 'open') return { start: p.start, end: p.end, note: '受付中' };
    if (p.state === 'next') {
      const sd = it.start ? Number(it.start.slice(8)) : 1;
      const ed = Number(it.end.slice(8));
      const span = sd > ed ? 1 : 0;
      const first = it.start || it.end.slice(0, 8) + '01';
      const pym = addMonth_(p.start.slice(0, 7), -1);
      const s = dayIn_(pym, sd), e = dayIn_(addMonth_(pym, span), ed);
      if (s >= first) return { start: s, end: e, note: '前回の受付期間（次回 ' + slash_(p.start) + '〜）' };
      return { start: p.start, end: p.end, note: '受付前（初回の期間）' };
    }
  }
  return { start: it.start || '', end: it.end || '', note: '' };
}

/** 1つの投票の提出状況タブを書き直す */
function writeSubmissionSheet_(ss, it, win, roster, subs, now, tz) {
  const title = (SUBMIT_SHEET_PREFIX + it.name).replace(/[\[\]*?\/\\:]/g, '').slice(0, 90);
  const sh = ss.getSheetByName(title) || ss.insertSheet(title);
  sh.clear();

  const order = n => { const i = roster.indexOf(n); return i < 0 ? 1e9 : i; };
  const submitted = Object.keys(subs).sort((a, b) => order(a) - order(b) || (a < b ? -1 : 1));
  const notYet = roster.filter(n => !subs[n]);
  const split = n => { const m = n.match(/^(.*?)\s*[（(](.*)[）)]\s*$/); return m ? [m[1], m[2]] : [n, '']; };
  const period = (win.start ? slash4_(win.start) : '（最初から）') + ' 〜 ' + (win.end ? slash4_(win.end) : '');

  sh.getRange(1, 1, 3, 1).setValues([
    [it.name + '　提出状況'],
    ['対象期間：' + period + (win.note ? '（' + win.note + '）' : '') + '　／　更新：' + Utilities.formatDate(now, tz, 'yyyy/MM/dd HH:mm')],
    ['提出 ' + submitted.length + '人　／　未提出 ' + notYet.length + '人　（名簿 ' + roster.length + '人）'],
  ]);
  sh.getRange(1, 1).setFontSize(14).setFontWeight('bold');
  sh.getRange(3, 1).setFontWeight('bold');

  const head = [['未提出者', '部署', '', '提出者', '部署', '回数', '最後に提出した日時']];
  sh.getRange(5, 1, 1, 7).setValues(head).setFontWeight('bold').setBackground('#1e293b').setFontColor('#ffffff');
  sh.getRange(5, 3).setBackground(null);
  const n = Math.max(notYet.length, submitted.length);
  if (n > 0) {
    const body = [];
    for (let i = 0; i < n; i++) {
      const a = notYet[i] ? split(notYet[i]) : ['', ''];
      let d = ['', '', '', ''];
      if (submitted[i]) {
        const s = subs[submitted[i]], nm = split(submitted[i]);
        d = [nm[0], roster.indexOf(submitted[i]) < 0 ? (nm[1] || '') + '（名簿にない名前）' : nm[1], s.count, s.last];
      }
      body.push([a[0], a[1], ''].concat(d));
    }
    sh.getRange(6, 1, n, 7).setValues(body);
    sh.getRange(6, 7, n, 1).setNumberFormat('yyyy/mm/dd hh:mm');
    sh.getRange(6, 1, n, 2).setBackground('#fef2f2');
    sh.getRange(6, 4, n, 4).setBackground('#f0fdf4');
  }
  sh.setFrozenRows(5);
  [140, 70, 24, 140, 70, 50, 150].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  return { submitted: submitted.length, notYet: notYet.length };
}

function slash4_(key) { return key.replace(/-/g, '/'); }

function statusLabel_(p, it) {
  switch (p.state) {
    case 'before': return '公開前';
    case 'open': return it.repeat === REPEAT.MONTHLY ? '受付中（' + p.month + '月分・' + slash_(p.end) + 'まで）' : '受付中';
    case 'always': return '常時受付中';
    case 'next': return '受付時間外（次回 ' + slash_(p.start) + '〜）';
    case 'ended': return '終了';
  }
  return '';
}

// ---------- 一覧ページ（ウェブアプリ） ----------
function doGet() {
  const { sheet, tz } = getSheet_();
  const today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const last = sheet.getLastRow();
  const values = last < 2 ? [] : sheet.getRange(2, 1, last - 1, HEADERS.length).getValues();
  const items = values.map(r => rowToItem_(r, tz));

  // 「提出状況_投票名」タブがある投票（＝氏名を集めている投票）だけ、確認欄を出す
  const ss = sheet.getParent();
  const checkable = items.filter(it => it.name && ss.getSheetByName((SUBMIT_SHEET_PREFIX + it.name).replace(/[\[\]*?\/\\:]/g, '').slice(0, 90))).map(it => it.name);
  return HtmlService.createHtmlOutput(buildPage_(items, today, checkable))
    .setTitle(CONFIG.PORTAL_TITLE)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function rowToItem_(r, tz) {
  return {
    name: String(r[COL.NAME]).trim(),
    type: String(r[COL.TYPE]).trim(),
    desc: String(r[COL.DESC]).trim(),
    repeat: normRepeat_(r[COL.REPEAT]),
    start: toKey_(r[COL.START], tz),
    end: toKey_(r[COL.END], tz),
    url: String(r[COL.URL]).trim(),
    resultUrl: String(r[COL.RESULT_URL]).trim(),
  };
}

/**
 * 今日時点の受付状態を返す
 * state: open（受付中） / always（常時受付） / next（毎月の次回待ち） / ended（終了） / before（公開前） / invalid（入力不足）
 */
function periodOf_(it, today) {
  if (it.repeat === REPEAT.ALWAYS) {
    if (it.start && today < it.start) return { state: 'before' };
    if (it.end && today > it.end) return { state: 'ended', end: it.end };
    return { state: 'always', end: it.end };
  }
  if (!it.end) return { state: 'invalid', reason: '締切日が未入力です' };

  if (it.repeat === REPEAT.MONTHLY) {
    const sd = it.start ? Number(it.start.slice(8)) : 1;
    const ed = Number(it.end.slice(8));
    const span = sd > ed ? 1 : 0; // 例：25日〜翌月10日
    const first = it.start || it.end.slice(0, 8) + '01';
    if (today < first) {
      // 初回の受付前も「次回の受付」に出しておく
      const fe = dayIn_(addMonth_(first.slice(0, 7), span), ed);
      return { state: 'next', start: first, end: fe, month: Number(first.slice(5, 7)) };
    }
    const ym = today.slice(0, 7);
    for (let k = -1; k <= 0; k++) {
      const s = dayIn_(addMonth_(ym, k), sd), e = dayIn_(addMonth_(ym, k + span), ed);
      if (s <= today && today <= e && first <= s) return { state: 'open', start: s, end: e, month: Number(s.slice(5, 7)) };
    }
    for (let k = 0; k <= 1; k++) {
      const s = dayIn_(addMonth_(ym, k), sd), e = dayIn_(addMonth_(ym, k + span), ed);
      if (s > today) return { state: 'next', start: s, end: e, month: Number(s.slice(5, 7)) };
    }
    return { state: 'invalid', reason: '日付を確認してください' };
  }

  if (it.start && today < it.start) return { state: 'before' };
  if (today <= it.end) return { state: 'open', end: it.end };
  return { state: 'ended', end: it.end };
}

/** 一覧ページのHTMLを作る（シートに依存しない部分） */
function buildPage_(items, today, checkable) {
  checkable = checkable || [];
  const list = items
    .filter(it => it.name && safeUrl_(it.url))
    .map(it => ({ it: it, p: periodOf_(it, today) }));
  const byEnd = (a, b) => a.p.end < b.p.end ? -1 : a.p.end > b.p.end ? 1 : 0;

  const isBox = x => CONFIG.BOX_TYPES.indexOf(x.it.type) >= 0;
  const alwaysAll = list.filter(x => x.p.state === 'always');
  // 受付中：締切のあるもの（締切の近い順）→ 締切のない常時受付の投票
  const open = list.filter(x => x.p.state === 'open').sort(byEnd).concat(alwaysAll.filter(x => !isBox(x)));
  const always = alwaysAll.filter(isBox);
  const next = list.filter(x => x.p.state === 'next').sort((a, b) => a.p.start < b.p.start ? -1 : 1);
  const ended = list
    .filter(x => x.p.state === 'ended' && daysBetween_(x.p.end, today) <= CONFIG.ENDED_DAYS)
    .sort((a, b) => -byEnd(a, b));

  const card = x => {
    const it = x.it, p = x.p;
    const isAlways = p.state === 'always';
    let due = '';
    if (isAlways) {
      due = '<span class="badge calm">いつでも</span>' + (p.end ? formatDate_(p.end) + 'まで' : '締切なし');
    } else {
      const left = daysBetween_(today, p.end);
      due = '<span class="badge' + (left <= 2 ? ' urgent' : '') + '">' + (left === 0 ? '今日まで' : 'あと' + left + '日') + '</span>'
        + formatDate_(p.end) + 'まで';
    }
    const result = safeUrl_(it.resultUrl);
    const d = descFor_(it, p);
    // ブラウザに「開いた日」を記録するためのキー（毎月の投票は月ごとに別のキー＝月が変わるとリセット）
    const key = it.repeat === REPEAT.MONTHLY ? it.name + '|' + p.start : (isAlways ? it.name : it.name + '|' + p.end);
    return '<article class="card" style="--c:' + typeColor_(it.type) + '" data-key="' + esc_(key) + '" data-always="' + (isAlways ? '1' : '0') + '">'
      + '<div class="card-main"><div class="chips">'
      + (it.type ? '<span class="chip">' + esc_(it.type) + '</span>' : '')
      + (it.repeat === REPEAT.MONTHLY ? '<span class="chip sub">' + p.month + '月分</span>' : '')
      + '</div>'
      + '<h3>' + esc_(it.name) + '</h3>'
      + (d.theme ? '<p class="theme"><span>' + p.month + '月のテーマ</span>' + esc_(d.theme) + '</p>' : '')
      + (d.rest ? '<p class="desc">' + esc_(d.rest) + '</p>' : '')
      + '<p class="due">' + due
      + (result && it.repeat === REPEAT.MONTHLY ? '<a class="link small" href="' + esc_(result) + '" target="_blank" rel="noopener">これまでの結果</a>' : '')
      + '</p><p class="seen" hidden></p>'
      + (checkable.indexOf(it.name) >= 0 && !isBox(x)
        ? '<details class="check" data-vote="' + esc_(it.name) + '"><summary>提出したか確かめる</summary><div class="check-body"></div></details>'
        : '')
      + '</div>'
      + '<a class="btn js-open" href="' + esc_(answerUrl_(it.url)) + '" target="_blank" rel="noopener">' + (isBox(x) ? '送る' : '回答する') + '</a>'
      + '</article>';
  };

  const row = (x, sub, right) => '<li style="--c:' + typeColor_(x.it.type) + '">'
    + '<span class="dot"></span>'
    + '<span class="ended-name">' + esc_(x.it.name) + '<small>' + sub + '</small></span>'
    + right + '</li>';
  const resultLink = x => safeUrl_(x.it.resultUrl)
    ? '<a class="link" href="' + esc_(safeUrl_(x.it.resultUrl)) + '" target="_blank" rel="noopener">結果を見る</a>'
    : '';

  const sections = [];
  sections.push('<section><h2>受付中の投票<span class="count">' + open.length + '件</span></h2>'
    + (open.length ? open.map(card).join('') : '<p class="empty">いま受付中の投票はありません。</p>')
    + '</section>');
  if (always.length) {
    sections.push('<section><h2>いつでも受付<span class="count">' + always.length + '件</span></h2>'
      + always.map(card).join('') + '</section>');
  }
  if (next.length) {
    sections.push('<section><h2>次回の受付（毎月の投票）</h2><ul class="ended">'
      + next.map(x => {
        const t = descFor_(x.it, x.p).theme;
        return row(x, '次回 ' + formatDate_(x.p.start) + '〜' + formatDate_(x.p.end)
          + (t ? '　' + x.p.month + '月のテーマ「' + esc_(t) + '」' : ''), resultLink(x));
      }).join('')
      + '</ul></section>');
  }
  sections.push('<section><h2>終了した投票</h2>'
    + (ended.length
      ? '<ul class="ended">' + ended.map(x => row(x, formatDate_(x.p.end) + ' 締切',
        resultLink(x) || '<span class="pending">結果は準備中</span>')).join('') + '</ul>'
      : '<p class="empty">直近' + CONFIG.ENDED_DAYS + '日に終了した投票はありません。</p>')
    + '</section>');

  return '<!DOCTYPE html><html lang="ja"><head><meta charset="utf-8"><base target="_blank">'
    + '<style>' + PAGE_CSS + '</style></head><body><main>'
    + '<header><h1>' + esc_(CONFIG.PORTAL_TITLE) + '</h1>'
    + '<p class="note">' + esc_(CONFIG.PORTAL_NOTE) + '</p>'
    + '<p class="today">' + formatDate_(today, true) + ' 時点</p></header>'
    + sections.join('')
    + '<p class="foot">「開きました」の記録と、「提出したか確かめる」で最後に選んだ氏名は、このブラウザの中だけに保存されます。</p>'
    + '</main><script>' + PAGE_JS + '\n' + CHECK_JS + '</script></body></html>';
}

/**
 * 「回答する」を押した日を、そのブラウザの localStorage にだけ記録して表示する
 * （フォームを実際に送信したかどうかはポータルからは分からないので「開きました」と表示）
 */
const PAGE_JS = [
  '(function(){',
  'var KEY="votePortal.v1",store={};',
  'try{store=JSON.parse(localStorage.getItem(KEY)||"{}")||{};}catch(e){return;}',
  'function save(){try{localStorage.setItem(KEY,JSON.stringify(store));}catch(e){}}',
  'function md(v){var p=v.split("-");return Number(p[1])+"/"+Number(p[2]);}',
  'function today(){var d=new Date();return d.getFullYear()+"-"+("0"+(d.getMonth()+1)).slice(-2)+"-"+("0"+d.getDate()).slice(-2);}',
  'var cut=Date.now()-400*864e5;Object.keys(store).forEach(function(k){if(!(new Date(store[k]).getTime()>=cut))delete store[k];});',
  'function render(c){var el=c.querySelector(".seen");if(!el)return;var v=store[c.getAttribute("data-key")];',
  'if(!v){el.hidden=true;el.innerHTML="";c.classList.remove("opened");return;}',
  'var always=c.getAttribute("data-always")==="1";el.hidden=false;c.classList.add("opened");',
  'el.innerHTML=(always?"前回 "+md(v)+" に回答ページを開きました":"✓ "+md(v)+" に回答ページを開きました")',
  '+" <button type=\\"button\\" class=\\"seen-x\\" title=\\"記録を消す\\" aria-label=\\"記録を消す\\">×</button>";}',
  'Array.prototype.forEach.call(document.querySelectorAll(".card[data-key]"),function(c){render(c);',
  'c.addEventListener("click",function(ev){var t=ev.target;',
  'if(t.closest&&t.closest(".js-open")){store[c.getAttribute("data-key")]=today();save();render(c);}',
  'else if(t.classList&&t.classList.contains("seen-x")){ev.preventDefault();delete store[c.getAttribute("data-key")];save();render(c);}',
  '});});save();',
  '})();',
].join('\n');

/**
 * 「提出したか確かめる」：開いたときに名簿を読み込み、氏名を選ぶとサーバーに問い合わせる。
 * 最後に選んだ氏名はこのブラウザに覚えておき、次から自動で確認する。
 */
const CHECK_JS = `
(function(){
  var ME_KEY = "votePortal.me";
  function getMe(){ try { return localStorage.getItem(ME_KEY) || ""; } catch (e) { return ""; } }
  function setMe(n){ try { if (n) { localStorage.setItem(ME_KEY, n); } else { localStorage.removeItem(ME_KEY); } } catch (e) {} }
  var hasRun = !!(window.google && google.script && google.script.run);
  Array.prototype.forEach.call(document.querySelectorAll("details.check"), function(d){
    var vote = d.getAttribute("data-vote"), body = d.querySelector(".check-body"), loaded = false;
    d.addEventListener("toggle", function(){
      if (!d.open || loaded) return;
      loaded = true;
      if (!hasRun) { body.textContent = "この画面では確認できません。"; return; }
      body.textContent = "名簿を読み込んでいます…";
      google.script.run.withSuccessHandler(function(r){
        if (!r || !r.ok) { body.textContent = (r && r.message) || "確認できませんでした。"; return; }
        var sel = document.createElement("select");
        var first = document.createElement("option");
        first.value = ""; first.textContent = "ご自身の氏名を選んでください";
        sel.appendChild(first);
        r.names.forEach(function(n){
          var o = document.createElement("option"); o.value = n; o.textContent = n; sel.appendChild(o);
        });
        var out = document.createElement("p"); out.className = "check-out";
        body.innerHTML = ""; body.appendChild(sel); body.appendChild(out);
        function check(){
          var n = sel.value;
          setMe(n);
          if (!n) { out.className = "check-out"; out.textContent = ""; return; }
          out.className = "check-out"; out.textContent = "確認しています…";
          google.script.run.withSuccessHandler(function(s){
            // 矢印キーで選び直したときなど、古い問い合わせの答えは表示しない
            if (sel.value !== n) return;
            if (!s || !s.ok) { out.className = "check-out"; out.textContent = (s && s.message) || "確認できませんでした。"; return; }
            var main = document.createElement("span");
            if (s.submitted) {
              out.className = "check-out done";
              main.textContent = "✓ 提出済みです（" + s.last + (s.count > 1 ? "、" + s.count + "回" : "") + "）";
            } else {
              out.className = "check-out yet";
              main.textContent = "まだ提出していません。";
            }
            var sub = document.createElement("small");
            sub.textContent = "対象期間 " + s.period + "／全体の提出 " + s.done + "人・" + s.total + "人中";
            out.innerHTML = ""; out.appendChild(main); out.appendChild(sub);
          }).withFailureHandler(function(){
            if (sel.value !== n) return;
            out.className = "check-out"; out.textContent = "確認できませんでした。少し時間をおいてもう一度お試しください。";
          }).getSubmitStatus(vote, n);
        }
        sel.addEventListener("change", check);
        var me = getMe();
        if (me && r.names.indexOf(me) >= 0) { sel.value = me; check(); }
      }).withFailureHandler(function(){
        body.textContent = "名簿を読み込めませんでした。少し時間をおいてもう一度お試しください。";
      }).getRoster(vote);
    });
  });
})();
`;

const PAGE_CSS = [
  '*{box-sizing:border-box}',
  'body{margin:0;background:#f8fafc;color:#0f172a;font-family:"Hiragino Sans","Yu Gothic UI","Meiryo",system-ui,sans-serif;line-height:1.6}',
  'main{max-width:760px;margin:0 auto;padding:24px 16px 40px}',
  'header{margin-bottom:24px}',
  'h1{font-size:24px;margin:0 0 4px}',
  '.note{margin:0;color:#475569;font-size:14px}',
  '.today{margin:4px 0 0;color:#94a3b8;font-size:12px}',
  'h2{font-size:16px;margin:28px 0 12px;display:flex;align-items:center;gap:8px}',
  '.count{font-size:12px;font-weight:normal;background:#e2e8f0;color:#334155;border-radius:999px;padding:1px 10px}',
  '.card{display:flex;align-items:center;gap:16px;background:#fff;border:1px solid #e2e8f0;border-left:6px solid var(--c);border-radius:10px;padding:16px;margin-bottom:12px}',
  '.card-main{flex:1;min-width:0}',
  '.chips{display:flex;gap:6px;margin-bottom:6px}',
  '.chip{display:inline-block;font-size:12px;font-weight:bold;color:var(--c);border:1px solid var(--c);border-radius:999px;padding:0 10px}',
  '.chip.sub{color:#334155;border-color:#cbd5e1;background:#f1f5f9}',
  'h3{font-size:17px;margin:0 0 4px;word-break:break-word}',
  '.desc{margin:0 0 6px;color:#475569;font-size:14px}',
  '.theme{margin:2px 0 8px;font-size:16px;font-weight:bold;color:#0f172a}',
  '.theme span{display:inline-block;font-size:12px;color:#fff;background:var(--c);border-radius:4px;padding:1px 8px;margin-right:8px;vertical-align:2px}',
  '.due{margin:0;font-size:14px;color:#334155;display:flex;align-items:center;flex-wrap:wrap;gap:8px}',
  '.badge{font-size:12px;font-weight:bold;background:#e2e8f0;color:#334155;border-radius:4px;padding:1px 8px}',
  '.badge.urgent{background:#fee2e2;color:#b91c1c}',
  '.badge.calm{background:#e0f2fe;color:#0369a1}',
  '.btn{flex:none;background:var(--c);color:#fff;text-decoration:none;font-weight:bold;font-size:15px;border-radius:8px;padding:10px 18px}',
  '.btn:hover{filter:brightness(1.1)}',
  '.ended{list-style:none;margin:0;padding:0;background:#fff;border:1px solid #e2e8f0;border-radius:10px}',
  '.ended li{display:flex;align-items:center;gap:10px;padding:12px 16px;border-top:1px solid #f1f5f9}',
  '.ended li:first-child{border-top:none}',
  '.dot{flex:none;width:10px;height:10px;border-radius:50%;background:var(--c)}',
  '.ended-name{flex:1;min-width:0;font-size:14px;word-break:break-word}',
  '.ended-name small{display:block;color:#94a3b8;font-size:12px}',
  '.link{flex:none;font-size:14px;color:#2563eb;font-weight:bold}',
  '.link.small{font-size:13px;font-weight:normal}',
  '.pending{flex:none;font-size:13px;color:#94a3b8}',
  '.seen{margin:6px 0 0;font-size:13px;font-weight:bold;color:#15803d}',
  '.check{margin-top:8px;font-size:13px}',
  '.check summary{cursor:pointer;color:#2563eb;width:fit-content}',
  '.check-body{margin-top:8px}',
  '.check-body select{font:inherit;font-size:14px;padding:6px 8px;border:1px solid #cbd5e1;border-radius:6px;max-width:100%}',
  '.check-out{margin:8px 0 0;color:#334155}',
  '.check-out.done{color:#15803d;font-weight:bold}',
  '.check-out.yet{color:#b45309;font-weight:bold}',
  '.check-out small{display:block;font-weight:normal;color:#64748b;margin-top:2px}',
  '.seen-x{border:none;background:none;color:#94a3b8;cursor:pointer;font-size:15px;line-height:1;padding:0 4px}',
  '.seen-x:hover{color:#475569}',
  '.foot{margin:28px 0 0;color:#94a3b8;font-size:12px}',
  '.empty{color:#64748b;font-size:14px;background:#fff;border:1px dashed #cbd5e1;border-radius:10px;padding:16px;margin:0}',
  '@media (max-width:520px){.card{flex-direction:column;align-items:stretch}.btn{text-align:center}}',
].join('');

// ---------- 小さな道具 ----------
function getSheet_() {
  let ss = null;
  try { ss = SpreadsheetApp.getActiveSpreadsheet(); } catch (e) {}
  if (!ss) {
    const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
    if (!id) throw new Error('先にメニュー「社内投票」→「① 初期設定」を実行してください。');
    ss = SpreadsheetApp.openById(id);
  }
  const sheet = ss.getSheetByName(CONFIG.SHEET_NAME);
  if (!sheet) throw new Error('シート「' + CONFIG.SHEET_NAME + '」がありません。初期設定を実行してください。');
  return { sheet: sheet, tz: ss.getSpreadsheetTimeZone() };
}

/**
 * 説明欄を「その月のテーマ」と「それ以外の文」に分ける（毎月の投票だけ）
 * 説明欄に「26.12 健康的で明るく元気な人」のような行が並んでいれば、受付月の行をテーマとして使う
 * 書き方の例：26.12 ○○ ／ 2026.12 ○○ ／ 2026/12 ○○ ／ 26年12月 ○○ ／ 2026-12：○○
 */
function descFor_(it, p) {
  const lines = String(it.desc || '').split(/\r?\n/).map(s => s.trim()).filter(Boolean);
  if (it.repeat !== REPEAT.MONTHLY || !p.start) return { theme: '', rest: lines.join(' ') };
  const ym = p.start.slice(0, 7);
  let theme = '';
  const rest = [];
  lines.forEach(l => {
    const m = l.match(/^(\d{4}|\d{2})\s*[.\/年-]\s*(\d{1,2})\s*月?[\s:：　]+(.+)$/);
    if (!m) { rest.push(l); return; }
    const y = m[1].length === 2 ? 2000 + Number(m[1]) : Number(m[1]);
    if (y + '-' + pad_(m[2]) === ym) theme = m[3].trim();
  });
  return { theme: theme, rest: rest.join(' ') };
}

function normRepeat_(v) {
  const s = String(v || '').trim();
  if (s === REPEAT.MONTHLY) return REPEAT.MONTHLY;
  if (s === REPEAT.ALWAYS) return REPEAT.ALWAYS;
  return REPEAT.ONCE;
}

/** フォーム編集用のID（/forms/d/【ID】/…）。回答用URL（/forms/d/e/…）や forms.gle なら空 */
function editId_(url) {
  const m = String(url).match(/^https:\/\/docs\.google\.com\/forms\/(?:u\/\d+\/)?d\/(?!e\/)([\w-]{20,})/i);
  return m ? m[1] : '';
}

/** 編集画面のURLが入っていても、社員が開ける回答用URLに直す */
function answerUrl_(url) {
  const s = safeUrl_(url);
  const id = editId_(s);
  return id ? 'https://docs.google.com/forms/d/' + id + '/viewform' : s;
}

/** セルの日付を 'yyyy-MM-dd' にそろえる */
function toKey_(v, tz) {
  if (Object.prototype.toString.call(v) === '[object Date]' && !isNaN(v)) {
    return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
  }
  const m = String(v).trim().match(/^(\d{4})[\/\-.](\d{1,2})[\/\-.](\d{1,2})/);
  return m ? m[1] + '-' + pad_(m[2]) + '-' + pad_(m[3]) : '';
}

function pad_(n) { return ('0' + n).slice(-2); }
function slash_(key) { return key.slice(5).replace('-', '/').replace(/^0/, '').replace('/0', '/'); }

/** 'yyyy-MM' に k か月足す */
function addMonth_(ym, k) {
  const y = Number(ym.slice(0, 4)), m = Number(ym.slice(5, 7)) - 1 + k;
  const d = new Date(Date.UTC(y, m, 1));
  return d.getUTCFullYear() + '-' + pad_(d.getUTCMonth() + 1);
}

/** その月の d 日（月末を超える日は月末にする） */
function dayIn_(ym, d) {
  const y = Number(ym.slice(0, 4)), m = Number(ym.slice(5, 7));
  const lastDay = new Date(Date.UTC(y, m, 0)).getUTCDate();
  return ym + '-' + pad_(Math.min(d, lastDay));
}

function daysBetween_(fromKey, toKey) {
  const f = fromKey.split('-').map(Number), t = toKey.split('-').map(Number);
  return Math.round((Date.UTC(t[0], t[1] - 1, t[2]) - Date.UTC(f[0], f[1] - 1, f[2])) / 86400000);
}

function formatDate_(key, withYear) {
  const p = key.split('-').map(Number);
  const w = '日月火水木金土'.charAt(new Date(Date.UTC(p[0], p[1] - 1, p[2])).getUTCDay());
  return (withYear ? p[0] + '年' : '') + p[1] + '月' + p[2] + '日（' + w + '）';
}

function typeColor_(type) {
  if (TYPE_COLORS[type]) return TYPE_COLORS[type];
  if (!type) return TYPE_COLORS['その他'];
  let h = 0;
  for (let i = 0; i < type.length; i++) h = (h * 31 + type.charCodeAt(i)) >>> 0;
  return EXTRA_COLORS[h % EXTRA_COLORS.length];
}

function safeUrl_(u) {
  const s = String(u || '').trim();
  return /^https:\/\/[^\s"'<>]+$/i.test(s) ? s : '';
}

function esc_(s) {
  return String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}
