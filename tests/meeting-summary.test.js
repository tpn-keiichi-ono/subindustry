'use strict';

const {test, assert} = require('./lib/harness');
const {createGas: createMockGas, plain} = require('./lib/gas-mock');
const {withRunDialog} = require('./lib/meeting-run');
/** 資料を作る関数は画面（MeetingRunDialog）を開くだけなので、画面の操作を gas.promptAnswers でまねる（tests/lib/meeting-run.js） */
const createGas = options => withRunDialog(createMockGas(options));

/*
 * 会議サマリ（MeetingSummary.gs）
 * 追跡シート（2行目が見出し。追跡範囲は D3:AF）：
 *   D 得意先 / E 案件名 / F 案件ステータス / G 想定売上規模（百万） / H 期待値調整済（改行）想定売上規模（百万） / I 受注月 /
 *   J 活動状況 / K 活動における課題 / L アカウント責任者 / M 売上開始月 / N デリバリー担当 /
 *   AG 最終更新日時 / AH クレデンシャル（改行）オファリング登録 / AI 変更履歴
 */
const WIDTH = 35;
const COL = {customer: 4, project: 5, status: 6, amount: 7, weighted: 8, orderMonth: 9, activity: 10, issue: 11, owner: 12,
  startMonth: 13, delivery: 14, nextAction: 15, stamp: 33, credButton: 34, changeButton: 35};
const HEADERS = {customer: '得意先', project: '案件名', status: '案件ステータス', amount: '想定売上規模（百万）',
  weighted: '期待値調整済\n想定売上規模（百万）', orderMonth: '受注月', activity: '活動状況', issue: '活動における課題',
  owner: 'アカウント責任者', startMonth: '売上開始月', delivery: 'デリバリー担当', nextAction: '次回アクション', stamp: '最終更新日時',
  credButton: 'クレデンシャル\nオファリング登録', changeButton: '変更履歴'};
const STATUSES = ['初回訪問', '提案中', '受注見込み', '受注', '失注', '保留'];

/** 今日（日本時間）から days 日ずらした日 'yyyy/MM/dd' */
function day(days) {
  const d = new Date(Date.now() + 9 * 3600000 + days * 86400000);
  return d.getUTCFullYear() + '/' + String(d.getUTCMonth() + 1).padStart(2, '0') + '/' + String(d.getUTCDate()).padStart(2, '0');
}

/** 今月（日本時間）から offset か月ずらした受注月 {y, m, text: '2026/09'} */
function month(offset) {
  const now = new Date(Date.now() + 9 * 3600000);
  const d = new Date(Date.UTC(now.getUTCFullYear(), now.getUTCMonth() + offset, 1));
  return {y: d.getUTCFullYear(), m: d.getUTCMonth() + 1, text: d.getUTCFullYear() + '/' + String(d.getUTCMonth() + 1).padStart(2, '0')};
}

/** 得意先・案件名・ステータス・想定・期待値・受注月・活動状況・課題・責任者 */
const DEALS = [
  ['A社', 'アプリ刷新', '初回訪問', '30', '10', month(-1).text, '初回訪問', '', '佐藤'],     // 3行目：ステータスが動く（受注月は先月）
  ['B社', 'EC立ち上げ', '受注', '50', '50', month(-2).text, '契約済み', '', '鈴木'],         // 4行目：受注（終わった案件）
  ['C社', '店舗什器', '提案中', '20', '5', month(2).text, '見積提出', '', '田中'],           // 5行目：失注になる
  ['D社', '物流改善', '', '', '', '', '', '', ''],                                         // 6行目：必須項目が空
  ['E社', '販促DX', '提案中', '80', '40', month(1).text, '提案書を送付', '決裁者に会えていない', '伊藤'],   // 7行目：停滞
  ['F社', 'ブランド刷新', '提案中', '10', '3', month(2).text, '', '', '高橋']               // 8行目：削除する
];

function row(values) {
  const line = new Array(WIDTH).fill('');
  Object.keys(values).forEach(key => { line[COL[key] - 1] = values[key]; });
  return line;
}

function setup(options) {
  const o = options || {};
  const gas = createGas(o.gas);
  const g = gas.global;
  // インデックスのシートが無いときに作る形：このファイルのテストは前の形（行＝会議日）で確かめる（列＝会議日の形は「インデックス（列＝会議日の形）」のテスト）
  gas.get('MTG_OPTIONS').index.newLayout = 'rows';
  ['新FMT', '新FMT2'].forEach(name => {
    const deals = name === '新FMT' ? DEALS : DEALS.slice(0, 2);
    const lines = [row({customer: name}), row(HEADERS)].concat(deals.map(d => row({
      customer: d[0], project: d[1], status: d[2], amount: d[3], weighted: d[4], orderMonth: d[5], activity: d[6], issue: d[7], owner: d[8]
    })));
    const sheet = gas.addSheet(name, lines, {rows: 20, columns: WIDTH});
    sheet.getRange('F3:F20').setDataValidation(g.SpreadsheetApp.newDataValidation().requireValueInList(STATUSES, true).build());
  });
  g.setupDiffTracking();
  const sheet = gas.ss.getSheetByName('新FMT');
  if (o.edits !== false) {
    g.recordDiffEdit(gas.edit(sheet, 'F3', '提案中'));                 // A社：初回訪問 → 提案中（前進）
    g.recordDiffEdit(gas.edit(sheet, 'J3', '10/10 提案書を提出'));       // A社：活動状況
    g.recordDiffEdit(gas.edit(sheet, 'F5', '失注'));                   // C社：提案中 → 失注
    g.recordDiffEdit(gas.edit(sheet, 'J6', '10/12 打ち合わせ'));         // D社：活動状況（活動の更新）
    gas.asUser(() => sheet.deleteRow(8));                             // F社の行を削除
    g.pauseDiffOnStructureChange(gas.change('REMOVE_ROW'));
  }
  // E社は40日前から更新なし（最終更新日時を手で古くする。追跡範囲の外の列）
  gas.asUser(() => sheet.getRange(7, COL.stamp).setValue(new gas.Date(Date.now() - 40 * 86400000)));
  gas.writes.length = 0;
  gas.toasts.length = 0;
  return {gas, g, sheet};
}

/** fn の中で足された変更の記録（変更履歴_差分・変更時点スナップショット）の日時を days 日前にする */
function aged(gas, days, fn) {
  const sheets = ['変更履歴_差分', '変更時点スナップショット'].map(name => gas.ss.getSheetByName(name));
  const before = sheets.map(s => (s ? s.getLastRow() : 1));
  fn();
  sheets.forEach((s, i) => {
    const sheet = s || gas.ss.getSheetByName(['変更履歴_差分', '変更時点スナップショット'][i]);
    if (!sheet) return;
    for (let r = Math.max(before[i], 1) + 1; r <= sheet.getLastRow(); r++) {
      gas.asUser(() => sheet.getRange(r, 1).setValue(new gas.Date(Date.now() - days * 86400000)));
    }
  });
}

/**
 * 1つのシートの中身（スライドにする前の形）を作る（直近14日の変化。初回と同じ）。
 * options.trackedSince：変更の記録を始めた時刻（既定は変更履歴_差分 の最初の行）。options.draft：試作の入力内容のチェックの結果。
 * options.baseline：基準を記録した時刻
 */
function summarize(g, name, options) {
  const o = options || {};
  const ss = g.SpreadsheetApp.getActiveSpreadsheet();
  const now = new Date();
  const since = new Date(Date.now() - 14 * 86400000);
  const windowStart = new Date(Date.now() - 180 * 86400000);
  return g.mtgSummarize_(ss, name, {
    since, previous: null, legacy: null, baseline: o.baseline || null, draft: o.draft || null, final: true, now, meeting: '2026/10/23', windowStart,
    copy: o.copy || null, copyError: '',
    trackedSince: 'trackedSince' in o ? o.trackedSince : g.mtgLogStart_(ss),
    log: g.mtgReadLog_(ss, windowStart),
    snapshots: g.mtgReadSnapshots_(ss, windowStart),
    credentials: g.hsCredentialIndex_(ss)
  });
}

const label = item => [item.customer, item.project].filter(Boolean).join('／');

/* ---------------- 読み方 ---------------- */

test('ステータスの分類（進行中・受注・失注・保留。statusKinds で個別に）・受注月・金額・会議日の読み方', () => {
  const {gas, g} = setup({edits: false});
  // 失注は「失注」を含むものだけ（2026/11/05 から。見送り・辞退などは失注にしない：資料の数字をシートで「失注を除いて」数えたのと同じにする）
  assert.deepStrictEqual(['受注', '受注済み', '受注見込み', '受注前', '失注', 'D-失注', '見送り', '辞退', '保留', 'ペンディング中', '提案中', ''].map(g.mtgStatusKind_),
    ['won', 'won', 'active', 'active', 'lost', 'lost', 'active', 'active', 'hold', 'hold', 'active', 'active']);
  gas.get('MTG_OPTIONS').statusKinds = {'検討中（休止）': 'hold', '提案中': 'lost'};
  assert.deepStrictEqual(['検討中（休止）', '提案中'].map(g.mtgStatusKind_), ['hold', 'lost'], 'statusKinds が先');
  gas.get('MTG_OPTIONS').statusKinds = {};

  assert.deepStrictEqual(plain(['2026/9', '2026年10月', '２０２６－１１', '10月', ''].map(g.mtgMonth_)),
    [{y: 2026, m: 9}, {y: 2026, m: 10}, {y: 2026, m: 11}, null, null]);
  assert.deepStrictEqual(plain(g.mtgMonth_(new Date(Date.UTC(2026, 8, 30, 20)))), {y: 2026, m: 10}, '日付の値は日本時間の月');
  // 文字で入れた「26/05」（受注月(yy/mm)の書き方。2026/12/21）も読む。全角・月の後ろの空白も。前後に文字があるもの・月が13以上は読まない
  assert.deepStrictEqual(['26/05', '26/5', '２６／０５', ' 26/05 ', '26年5月'].map(v => plain(g.mtgMonth_(v))), Array(5).fill({y: 2026, m: 5}));
  assert.deepStrictEqual(['26/13', '2026後半期', '受注 26/05 予定', '5/12/3'].map(v => g.mtgMonth_(v)), [null, null, null, null]);
  assert.deepStrictEqual(['2026年11月', '2026/11/01', '未定', ''].map(g.mtgMonthLabel_), ['2026/11', '2026/11', '未定', '未入力'], '空は「未入力」');
  assert.deepStrictEqual(['1,234.5', '12百万', '', 'TBD', 7].map(g.mtgNumber_), [1234.5, 12, null, null, 7]);
  assert.strictEqual(g.mtgAmount_(1234.56), '1,234.6');
  assert.deepStrictEqual([12.34, -3, 0, 0.04].map(g.mtgSigned_), ['+12.3', '▲3', '±0', '±0']);

  const today = new Date(Date.UTC(2026, 9, 14, 3));   // 日本時間 2026/10/14 12:00
  assert.deepStrictEqual(['10/23', '10月23日', '2026/9/30', '２０２６年１０月２３日', '1/15', '4/20', '2/30', '13/1', 'abc', '']
    .map(t => g.mtgParseDate_(t, today)),
  ['2026/10/23', '2026/10/23', '2026/09/30', '2026/10/23', '2027/01/15', '2026/04/20', '', '', '', ''],
  '年が無ければ今年（半年より前になるなら来年）');
  assert.strictEqual(g.mtgShortDate_('2026/10/09'), '10/9');
});

test('記録は下から読み、読む期間より前の記録に届いたら止める（サンプルの過去の記録は飛ばす）', () => {
  const gas = createGas();
  const g = gas.global;
  const log = gas.addSheet('変更履歴_差分', [['記録日時', 'イベントID', 'シート']], {rows: 20, columns: 3});
  const day = n => new gas.Date(Date.now() - n * 86400000);
  const rows = [[day(30), 'EVT-1', 'x'], [day(20), 'EVT-2', 'x'], [day(10), 'EVT-3', 'x'], [day(2), 'EVT-4', 'x'],
    [day(1), 'EVT-5', 'x'], [day(40), 'SMP-1', 'x'], [day(40), 'SMP-2', 'x']];
  gas.asUser(() => log.getRange(2, 1, rows.length, 3).setValues(rows));
  gas.get('MTG_OPTIONS').logChunkRows = 2;
  gas.reads.length = 0;
  const read = g.mtgReadRecent_(log, day(14));
  assert.deepStrictEqual(plain(read.rows.map(r => r[1])), ['EVT-3', 'EVT-4', 'EVT-5'], '14日以内の記録を古い順に');
  assert.deepStrictEqual(gas.reads.filter(r => r.kind === 'getValues').map(r => r.a1), ['A7:C8', 'A5:C6', 'A3:C4'],
    '20日前の記録（3行目）に届いたところで止める（2行目は読まない）');
});

test('削除した行の「見出し: 値」は、シートの見出しで区切って読む（見出し・値に改行があっても）', () => {
  const {g} = setup({edits: false});
  const headers = Object.values(HEADERS);
  const text = '得意先: F社\n案件名: ブランド刷新\n期待値調整済\n想定売上規模（百万）: 3\n想定売上規模（百万）: 10\n活動状況: 1行目\n2行目\nアカウント責任者: 高橋';
  assert.deepStrictEqual(plain(g.mtgParseRemoved_(text, headers)), {customer: 'F社', project: 'ブランド刷新', status: '', amount: 10,
    weighted: 3, orderMonth: null, orderMonthText: '', owner: '高橋', clientDept: '', clientTitle: '', scenarios: [], salesHalves: null});
  // 年度別の売上の列（統合版（報告用）の売上の前回比。削除した案件の前回の値）：「26前」→ 値。空は入れない
  const sales = plain(g.mtgParseRemoved_('得意先: F社\nFY26前半期売上（百万）: 12\nFY26後半期売上（百万）: \nFY27前半期売上（百万）: 5',
    headers.concat(['FY26前半期売上（百万）', 'FY26後半期売上（百万）', 'FY27前半期売上（百万）'])));
  assert.deepStrictEqual(sales.salesHalves, {'26前': 12, '27前': 5});
  // 先方部門・役職・RXシナリオ構成も読む（前回から変化のある案件の列。削除した行にも出す）
  const more = headers.concat(['先方部門', '先方担当役職', 'RXシナリオ構成']);
  const removed = plain(g.mtgParseRemoved_('得意先: F社\n先方部門: 営業本部\n先方担当役職: 部長\nRXシナリオ構成: 01-04.顧客情報活用パッケージ, 01-05.バックオフィス業務PF', more));
  assert.deepStrictEqual([removed.clientDept, removed.clientTitle, removed.scenarios], ['営業本部', '部長', ['01-04.顧客情報活用パッケージ', '01-05.バックオフィス業務PF']]);
});

/* ---------------- 中身 ---------------- */

test('前回からの変化：案件ごとに1つの区分（失注・延期・前進・新規・削除・活動の更新・更新のみ。数える用で、資料にラベルは出さない）。並びは今のステータスのまとまり → 想定売上の大きい順（その他更新は後ろ）', () => {
  const {gas, g, sheet} = setup();
  g.recordDiffEdit(gas.edit(sheet, 'I7', month(3).text));                          // E社：受注月を延ばす
  g.recordDiffEdit(gas.edit(sheet, 'D8:F8', [['G社', 'POS連携', '初回訪問']]));      // G社：空の行に新しい案件
  g.recordDiffEdit(gas.edit(sheet, 'K4', '請求の時期を確認中'));                    // B社：活動における課題だけ（更新のみ）
  const s = plain(summarize(g, '新FMT'));
  // テストのシートのステータス（初回訪問・提案中…）には確度（A-…）が無いので、どれも最後のまとまり（失注・保留・削除・その他）。その中は想定売上の大きい順
  assert.deepStrictEqual(s.changes.map(c => [label(c), c.category]), [
    ['E社／販促DX', 'slipped'],
    ['A社／アプリ刷新', 'forward'],
    ['C社／店舗什器', 'lost'],
    ['F社／ブランド刷新', 'removed'],
    ['G社／POS連携', 'new'],
    ['D社／物流改善', 'activity'],
    ['B社／EC立ち上げ', 'updated']
  ]);
  const byName = name => s.changes.find(c => c.customer === name);
  const a = byName('A社');
  assert.ok(a.flags.indexOf('activity') >= 0, 'A社は活動状況も変わったが、区分は前進（上の区分が先）');
  assert.deepStrictEqual([a.statusFrom, a.statusTo, a.activity, a.columns.join('・')], ['初回訪問', '提案中', '10/10 提案書を提出', '案件ステータス・活動状況']);
  const e = byName('E社');
  assert.deepStrictEqual([e.monthFrom, e.monthTo, e.weightedFrom, e.weightedTo], [month(1).text, month(3).text, 40, 40]);
  const f = byName('F社');
  assert.deepStrictEqual([f.removed, f.statusFrom, f.weightedFrom], [true, '提案中', 3], '削除した行は失注に数えない');
  const k = s.kpi;
  assert.deepStrictEqual([k.changed, k.activity, k.updated, k.lost, k.forward, k.new, k.removed, k.slips, k.slipped], [6, 1, 1, 1, 1, 1, 1, 1, 1]);

  // 活動状況を書いて元に戻した案件は、活動の更新に数えない（前回の値と今の値で比べる）
  g.recordDiffEdit(gas.edit(sheet, 'J7', '仮の書き込み'));
  g.recordDiffEdit(gas.edit(sheet, 'J7', '提案書を送付'));
  assert.strictEqual(plain(summarize(g, '新FMT')).changes.find(c => c.customer === 'E社').flags.indexOf('activity'), -1);
});

test('変化のある案件は区分ではなく今のステータスでまとめる：確度 A → 創注 → 失注・保留・削除の順（その中は想定売上の大きい順）。サマリーの動きの表も同じ行', () => {
  const {g} = setup({edits: false});
  const order = ['A-受注済み(100%)', 'B-クロージング中(70%)', 'C-提案中(50%)', 'C-稟議対応中(50%)', 'D-ヒアリング中(20%)', '創注-仮検討(10%)', '失注', '保留'];
  const groups = plain(g.mtgStatusGroups_(order));
  assert.deepStrictEqual(groups.map(gr => gr.label), ['A 受注済み', 'B クロージング中', 'C 提案中・稟議対応中', 'D ヒアリング中', '創注 仮検討', '失注・保留・削除']);
  assert.deepStrictEqual(plain(g.mtgStatusGroups_([])).map(gr => gr.label), ['A', 'B', 'C', 'D', '創注', '失注・保留・削除'], 'プルダウンが無ければ確度だけ');
  const ch = (customer, category, statusFrom, statusTo, amount, extra) => Object.assign({customer, project: '案件', category, statusFrom, statusTo, amount,
    flags: [], columns: [], at: 0}, extra || {});
  const changes = [
    ch('甲社', 'forward', 'C-提案中(50%)', 'B-クロージング中(70%)', 30),
    ch('乙社', 'new', '', 'D-ヒアリング中(20%)', 10),
    ch('丙社', 'lost', 'C-提案中(50%)', '失注', 50),
    ch('丁社', 'removed', 'C-稟議対応中(50%)', '', 20, {removed: true}),
    ch('戊社', 'slipped', 'C-提案中(50%)', 'C-提案中(50%)', 40, {monthFrom: '2026/11', monthTo: '2026/12'}),
    ch('己社', 'won', 'B-クロージング中(70%)', 'A-受注済み(100%)', 60),
    ch('庚社', 'activity', 'D-ヒアリング中(20%)', 'D-ヒアリング中(20%)', 5),
    ch('辛社', 'updated', 'C-提案中(50%)', 'C-提案中(50%)', 100)
  ];
  assert.deepStrictEqual(changes.map(c => g.mtgStatusGroupOf_(c)), ['B', 'D', 'closed', 'closed', 'C', 'A', 'D', 'C']);
  const s = {changes, statusGroups: groups, stalled: [], overdue: [], alerts: [], gaps: {}, first: true};
  const moves = g.mtgBreakdown_(s).moves;
  const names = line => g.mtgNames_(line.items, line.note);
  assert.deepStrictEqual(plain(moves.map(line => [line.label, line.items.length, names(line)])), [
    ['A 受注済み', 1, '己社／案件（前回 B-クロージング中）'],
    ['B クロージング中', 1, '甲社／案件（前回 C-提案中）'],
    ['C 提案中・稟議対応中', 1, '戊社／案件（受注月 2026/11 ▶ 2026/12）'],
    ['D ヒアリング中', 2, '乙社／案件（新規）、庚社／案件（活動更新）'],
    ['創注 仮検討', 0, '該当なし'],
    ['失注・保留・削除', 2, '丙社／案件（失注・前回 C-提案中）、丁社／案件（削除・前回 C-稟議対応中）']
  ], 'その他更新（辛社）は数えない。失注・保留・削除の行は今のステータス（削除）も書く');
});

test('前回からの変化：得意先・案件名を書き換えた案件・あとから案件名を入れた案件は、前の名前の記録をつなげる', () => {
  const {gas, g, sheet} = setup({edits: false});
  g.recordDiffEdit(gas.edit(sheet, 'F3', '提案中'));                 // A社：前進
  g.recordDiffEdit(gas.edit(sheet, 'E3', 'アプリ刷新（第2期）'));     // 案件名を書き換える
  g.recordDiffEdit(gas.edit(sheet, 'D9', 'H社'));                    // 得意先だけ先に入れて
  g.recordDiffEdit(gas.edit(sheet, 'E9', '店舗分析'));               // あとから案件名
  const s = plain(summarize(g, '新FMT'));
  assert.deepStrictEqual(s.changes.map(c => [label(c), c.category, c.columns.join('・')]), [
    ['A社／アプリ刷新（第2期）', 'forward', '案件ステータス・案件名'],
    ['H社／店舗分析', 'new', '得意先・案件名']
  ]);
  assert.strictEqual(s.unmatched, 0);
});

test('期待値の増減：前回の時点で失注でなかった期待値 + 内訳（新規・増額・復帰・減額・失注・削除）= 今の期待値（失注除く。受注・保留になっても外れない）', () => {
  const {gas, g, sheet} = setup({edits: false});
  [['F3', '提案中'], ['H3', '15'],          // A社：前進。期待値 10 → 15（増額）
    ['F5', '初回訪問'], ['H5', '2'],         // C社：後退。期待値 5 → 2（減額）
    ['F7', '受注'],                         // E社：受注（失注ではないので外れない。期待値 40 のまま）
    ['F4', '提案中'],                       // B社：受注 → 提案中（どちらも対象。期待値 50 のまま）
    ['F8', '保留']                          // F社：保留（外れない。期待値 3 のまま）
  ].forEach(([a1, value]) => g.recordDiffEdit(gas.edit(sheet, a1, value)));
  const s = plain(summarize(g, '新FMT'));
  assert.deepStrictEqual(s.changes.map(c => [label(c), c.category]), [
    ['E社／販促DX', 'won'], ['B社／EC立ち上げ', 'revived'], ['A社／アプリ刷新', 'forward'], ['C社／店舗什器', 'backward'], ['F社／ブランド刷新', 'hold']
  ], '想定売上の大きい順（テストのシートのステータスには確度が無いので、どれも同じまとまり）');
  const b = s.bridge;
  assert.deepStrictEqual([b.start, b.end, b.startCount, b.endCount], [108, 110, 6, 6], '前回：A10・B50・C5・D空・E40・F3／今：A15・B50・C2・D空・E40・F3（失注が無いので全行）');
  assert.deepStrictEqual(b.steps.filter(st => st.count).map(st => [st.label, st.value, st.count]), [['期待値増', 5, 1], ['期待値減', -3, 1]]);
  assert.strictEqual(b.start + b.steps.reduce((sum, st) => sum + st.value, 0), b.end);
  assert.deepStrictEqual([s.kpi.won, s.kpi.wonAmount, s.kpi.backward, s.kpi.hold, s.kpi.revived, s.kpi.active, s.kpi.weighted], [1, 80, 1, 1, 1, 4, 67]);
  assert.deepStrictEqual([s.kpi.counted, s.kpi.countedWeighted, s.kpi.countedAmount], [6, 110, 30 + 50 + 20 + 80 + 10], '失注を除く件数・期待値・想定売上（シートの合計と同じ）');
  // 失注にすると外れる（前回の期待値の分だけ減る）
  g.recordDiffEdit(gas.edit(sheet, 'F5', '失注'));
  const lost = plain(summarize(g, '新FMT')).bridge;
  assert.deepStrictEqual([lost.end, lost.endCount], [108, 5]);
  assert.deepStrictEqual(lost.steps.filter(st => st.count).map(st => [st.label, st.value, st.count]), [['期待値増', 5, 1], ['失注', -5, 1]]);
});

test('停滞：ステータスが最後に変わってからの日数（変わった記録が無ければ「N日以上」）。期待値の大きい案件と、当てはまる状況（停滞・受注月超過・延期）', () => {
  const {gas, g, sheet} = setup({edits: false});
  aged(gas, 50, () => g.recordDiffEdit(gas.edit(sheet, 'F5', '受注見込み')));   // C社：50日前にステータスが変わった
  g.recordDiffEdit(gas.edit(sheet, 'F8', '受注見込み'));                       // F社：今日変わった
  const started = new Date(Date.now() - 100 * 86400000).getTime();
  const s = plain(summarize(g, '新FMT', {trackedSince: started}));
  assert.deepStrictEqual(s.stalled.map(d => [label(d), d.days, d.atLeast]), [
    ['E社／販促DX', 100, true],
    ['A社／アプリ刷新', 100, true],
    ['C社／店舗什器', 50, false],
    ['D社／物流改善', 100, true]
  ], '想定売上の大きい順（D社は想定売上が空）');

  // 期待値の大きい進行中の案件（5件まで）。判断（決めること・支援の要否など）は持たず、当てはまる状況だけ
  // 当てはまる状況は、判定の中身ごと文で（単語のラベルだけにしない）
  const stall = d => 'ステータスが ' + d.days + '日' + (d.atLeast ? '以上' : '') + ' 変わっていない（45日以上で停滞）';
  assert.deepStrictEqual(plain(s.focus.map(d => [label(d), d.weighted, g.mtgFlagTexts_(d)])), [
    ['E社／販促DX', 40, [stall(s.focus[0])]],
    ['A社／アプリ刷新', 10, [stall(s.focus[1]), '受注月 ' + month(-1).y + '/' + month(-1).m + ' を過ぎても受注になっていない']],
    ['C社／店舗什器', 5, [stall(s.focus[2])]],
    ['F社／ブランド刷新', 3, []],
    ['D社／物流改善', null, [stall(s.focus[4])]]
  ]);
  assert.match(plain(g.mtgFlagTexts_(Object.assign({}, s.focus[3], {slips: 2})))[0], /^受注月を後ろにずらした記録 2回（過去180日）$/);
  assert.deepStrictEqual([s.focus[3].days, s.focus[3].atLeast], [0, false], '今日ステータスが変わった');
  assert.ok(s.focus.every(d => !('decide' in d) && !('star' in d) && !('support' in d)));
  assert.deepStrictEqual(s.overdue.map(label), ['A社／アプリ刷新']);
  assert.strictEqual(s.kpi.overdue, 1);
  gas.get('MTG_OPTIONS').mainRows.focus = 2;
  assert.deepStrictEqual(plain(summarize(g, '新FMT', {trackedSince: started})).focus.map(label), ['E社／販促DX', 'A社／アプリ刷新']);
  gas.get('MTG_OPTIONS').mainRows.focus = 5;

  // 記録を始めて10日：最終更新日時が40日前の E社 も、45日に届かない
  assert.deepStrictEqual(plain(summarize(g, '新FMT', {trackedSince: Date.now() - 10 * 86400000})).stalled.map(label), ['C社／店舗什器']);
  assert.deepStrictEqual(plain(summarize(g, '新FMT', {trackedSince: null})).stalled.map(label), ['C社／店舗什器'], '記録が無ければ最終更新日時だけで見る');
});

test('前回の時点の値：前回より前の変更の記録があれば、そのスナップショット（数式の期待値も、その時点の計算した値）から取る', () => {
  const {gas, g, sheet} = setup({edits: false});
  aged(gas, 20, () => g.recordDiffEdit(gas.edit(sheet, 'K3', '常務に説明済み')));   // A社：20日前の変更（スナップショット：初回訪問・期待値 10）
  sheet.cell(3, COL.weighted, true).v = 15;                                      // 期待値が数式で変わった（変更の記録には残らない）
  g.recordDiffEdit(gas.edit(sheet, 'F3', '提案中'));                              // 今日：ステータスを変えた
  const s = plain(summarize(g, '新FMT'));
  const a = s.changes.find(c => c.customer === 'A社');
  assert.deepStrictEqual([a.category, a.base.source, a.statusFrom, a.weightedFrom, a.weightedTo], ['forward', 'snapshot', '初回訪問', 10, 15],
    '前回（14日前）の値は、その前でいちばん新しいスナップショット（20日前）から');
  assert.deepStrictEqual(s.bridge.steps.filter(st => st.count).map(st => [st.key, st.value]), [['up', 5]], '期待値の増減に、数式で変わった分も入る');
});

test('期待値の列が数式で、前回より前のスナップショットが無いとき：ステータス・想定売上が変わった案件は、定義の率で前回の期待値を計算する', () => {
  const {gas, g, sheet} = setup({edits: false});
  gas.addSheet('定義_ステータス', [['確度', 'ステータス', '期待値'], ['A', '受注', 1], ['B', '受注見込み', 0.7], ['C', '提案中', 0.5], ['D', '初回訪問', 0.2]],
    {rows: 10, columns: 3});
  sheet.cell(3, COL.weighted, true).f = '=IF(F3:F="", , G3:G * XLOOKUP(F3:F, 定義_ステータス!B2:B, 定義_ステータス!C2:C))';
  g.recordDiffEdit(gas.edit(sheet, 'F3', '提案中'));     // A社：初回訪問 → 提案中（想定 30）
  g.recordDiffEdit(gas.edit(sheet, 'J7', '提案書を再送'));   // E社：活動状況だけ
  const s = plain(summarize(g, '新FMT'));
  const a = s.changes.find(c => c.customer === 'A社');
  assert.deepStrictEqual([a.base.source, a.weightedFrom], ['log', 6], '前回の期待値 = 前回の想定売上 30 × 初回訪問の率 0.2（シートの数式と同じ）');
  const e = s.changes.find(c => c.customer === 'E社');
  assert.strictEqual(e.weightedFrom, e.weightedTo, 'ステータス・想定売上が変わっていなければ、期待値は今の値のまま');
  assert.strictEqual(e.category, 'activity');
});

test('ステータスの進み具合：定義のシートの率の大きい順、率が同じなら定義の下の行ほど進んでいる（本物の定義_ステータス）。無ければプルダウンの順', () => {
  const {g} = setup({edits: false});
  const statuses = ['A-受注済み(100%)', 'B-クロージング中(70%)', 'C-提案中(50%)', 'C-選定対応中(50%)', 'C-稟議対応中(50%)', 'D-ヒアリング中(20%)',
    'D-課題整理中(20%)', '創注-仮検討(10%)'];
  const ratios = [1, 0.7, 0.5, 0.5, 0.5, 0.2, 0.2, 0.1];
  const rank = g.mtgStatusRank_(statuses, statuses.map((status, i) => ({status, ratio: ratios[i]})));
  const ascending = ['創注-仮検討(10%)', 'D-ヒアリング中(20%)', 'D-課題整理中(20%)', 'C-提案中(50%)', 'C-選定対応中(50%)', 'C-稟議対応中(50%)',
    'B-クロージング中(70%)', 'A-受注済み(100%)'];
  ascending.slice(1).forEach((status, i) => assert.ok(rank(status) > rank(ascending[i]), status + ' は ' + ascending[i] + ' より進んでいる'));
  assert.strictEqual(rank('検討中'), -1);
  assert.deepStrictEqual(statuses.map(g.mtgStatusKind_), ['won', 'active', 'active', 'active', 'active', 'active', 'active', 'active']);
  const byOrder = g.mtgStatusRank_(['初回訪問', '提案中', '受注'], null);
  assert.ok(byOrder('提案中') > byOrder('初回訪問'), '定義のシートが無ければプルダウンの順');
  assert.strictEqual(g.mtgStatusRatio_(statuses.map((status, i) => ({status, ratio: ratios[i]})), 'C-提案中(50%)'), 0.5);
  assert.strictEqual(g.mtgStatusLines_('B-クロージング中(70%)', 90, 9), 'B-クロージング中\n(70%)', '1行に入らなければ率の前で改行（言葉の途中で切らない）');
  assert.strictEqual(g.mtgStatusLines_('C-提案中(50%)', 120, 9), 'C-提案中(50%)', '入れば1行');
});

test('入力内容のチェック：予定日超過・受注月超過（延期の回数）・未入力・更新なし・金額の不整合・月の不整合・選択肢外のステータス・デリバリー担当なし', () => {
  const {gas, g, sheet} = setup({edits: false});
  [['I3', month(-2).text], ['I3', month(-1).text],   // A社：受注月を前倒し → 延期（1回）。先月のまま進行中
    ['H3', '40'],                                     // A社：期待値 40 > 想定 30
    ['M3', month(-3).text],                           // A社：売上開始月が受注月より前
    ['F6', '検討中'],                                  // D社：プルダウンにないステータス
    ['F7', '受注']                                     // E社：受注したがデリバリー担当が空
  ].forEach(([a1, value]) => g.recordDiffEdit(gas.edit(sheet, a1, value)));
  gas.asUser(() => sheet.getRange(5, COL.stamp).setValue(new gas.Date(Date.now() - 35 * 86400000)));   // C社：35日前から更新なし
  gas.select(sheet, 'D3');
  g.addSampleHistory();   // A社に、3日前が予定日で未実施のオファリングなどを足す（サンプル。予定日超過にも変化にも数えない）
  // 当社の担当者が登録した、3日前が予定日で未実施のオファリング
  const cred = gas.get('CRED_OPTIONS');
  const {log, cols} = g.credLogSheet_(gas.ss, false);
  const fields = {kind: cred.linking.childKind, name: '販促DXの試験導入のご提案', person: '佐藤 花子', title: '販促企画部 課長', owner: '鈴木'};
  fields[cred.schedule.planKey] = day(-3);
  fields[cred.schedule.doneKey] = '';
  g.credAppendLog_(log, cols, [{id: 'cred-real-0001', at: new gas.Date(), customer: 'A社', fields: g.credValidate_(fields, null), link: '',
    editor: 'suzuki@example.com', source: 'テスト'}]);
  const s = plain(summarize(g, '新FMT'));
  assert.deepStrictEqual(s.alerts.map(a => [a.type, label(a)]), [
    ['予定日超過', 'A社'],
    ['受注月超過', 'A社／アプリ刷新'],
    ['未入力', 'F社／ブランド刷新'],
    ['未入力', 'D社／物流改善'],
    ['更新なし', 'C社／店舗什器'],
    ['金額の不整合', 'A社／アプリ刷新'],
    ['月の不整合', 'A社／アプリ刷新'],
    ['選択肢外のステータス', 'D社／物流改善'],
    ['デリバリー担当なし', 'E社／販促DX']
  ]);
  const text = (type, customer) => s.alerts.find(a => a.type === type && (!customer || a.customer === customer)).text;
  assert.match(text('予定日超過'), /^オファリング「販促DXの試験導入のご提案」：予定日（\d{1,2}\/\d{1,2}）から 3日経過、実施日未入力$/);
  assert.strictEqual(s.alerts.filter(a => a.type === '予定日超過').length, 1, 'サンプル（【サンプル】）の予定は数えない');
  assert.strictEqual(s.alerts[0].owner, '鈴木', '責任者の列には当社の担当者');
  assert.strictEqual(text('受注月超過'), '受注月（' + month(-1).y + '/' + month(-1).m + '）経過、ステータス「初回訪問」（延期 1回）');
  assert.strictEqual(text('未入力', 'D社'), '未入力：想定売上規模（百万）・期待値調整済想定売上規模（百万）・受注月・活動状況・アカウント責任者');
  assert.strictEqual(text('未入力', 'F社'), '未入力：活動状況', '想定の大きい順');
  assert.strictEqual(text('更新なし'), '最終更新から 35日経過');
  assert.strictEqual(text('金額の不整合'), '期待値（40）が想定売上（30）を上回る');
  assert.strictEqual(text('月の不整合'), '売上開始月（' + month(-3).y + '/' + month(-3).m + '）が受注月（' + month(-1).y + '/' + month(-1).m + '）より前');
  assert.strictEqual(text('選択肢外のステータス'), '「検討中」は選択肢外の値（進行中として集計）');
  assert.strictEqual(text('デリバリー担当なし'), '受注済み、「デリバリー担当」未入力');
  assert.ok(s.changes.every(c => !/^【サンプル】/.test(c.project)), 'サンプルの記録は変化に入れない');
  assert.strictEqual(s.kpi.owners, 6, '鈴木・佐藤・高橋・空・田中・伊藤');
});

test('入力内容のチェック「資料なし」：商談記録（ＵＲＬ）の見出しがあるシートだけ、進行中の案件で空のもの（見出しの全角・半角は問わない）', () => {
  const {gas, g, sheet} = setup({edits: false});
  gas.asUser(() => sheet.getRange(2, 15).setValue('商談記録（URL）'));                                // O列。設定は全角の「ＵＲＬ」
  gas.asUser(() => sheet.getRange(3, 15).setValue('https://drive.google.com/drive/folders/abc'));   // A社だけ格納先がある
  const s = plain(summarize(g, '新FMT'));
  const empty = '「商談記録（ＵＲＬ）」未入力';
  assert.deepStrictEqual(s.alerts.filter(a => a.type === '資料なし').map(a => [label(a), a.text, a.owner]), [
    ['E社／販促DX', empty, '伊藤'],
    ['C社／店舗什器', empty, '田中'],
    ['F社／ブランド刷新', empty, '高橋'],
    ['D社／物流改善', empty, '']
  ], '進行中だけ（受注の B社は見ない）。想定売上の大きい順');
  const types = s.alerts.map(a => a.type);
  assert.ok(types.lastIndexOf('未入力') < types.indexOf('資料なし') && types.lastIndexOf('資料なし') < types.indexOf('更新なし'), '未入力の次');

  const slides = plain(g.mtgSlides_(summarize(g, '新FMT')));
  const states = slides[1].elements.filter(el => el.type === 'table')[1];
  assert.deepStrictEqual(states.rows[2].cells.slice(0, 3).map(cell => cell.text), ['商談記録未登録', '4件', '110'],
    '商談記録の見出しがあるシートでは、サマリーの現在の状態に商談記録未登録の行を出す');
  const owners = slides.find(sl => sl.title === 'Appendix ③　入力内容の確認事項（責任者別）');
  assert.ok(owners.elements.find(el => el.type === 'table').rows[0].cells.some(cell => cell.text === '商談記録\n未登録'));
  const list = slides.find(sl => sl.title === 'Appendix ③　入力内容の確認事項（一覧）').elements.find(el => el.type === 'table');
  assert.deepStrictEqual(list.rows[0].cells.map(cell => cell.text), ['責任者', '得意先／案件名', '項目', '内容', '想定\n売上']);
  const all = gas.get('MTG_ALERT_TYPES').map((type, i) => ({type, key: type + '|' + i, dealKey: 'k' + i, customer: 'X社', project: '案件' + i, text: '内容', amount: 1, owner: '担当'}));
  const wide = plain(g.mtgSlides_(Object.assign({}, summarize(g, '新FMT'), {alerts: all})))
    .filter(sl => /入力内容の確認事項（一覧）/.test(sl.title)).map(sl => sl.elements.find(el => el.type === 'table'));
  const labels = wide.map(t => t.rows.slice(1).map(r => r.cells[2].text).join('\n')).join('\n');
  assert.ok(/(^|\n)(デリバリー担当未設定|デリバリー\n担当未設定)(\n|$)/.test(labels) && labels.indexOf('未設\n定') < 0,
    '長い種類の名前は1行に入れ、入らなければ言葉の切れ目で2行に：' + labels);
  assert.ok(list.rows.some(r => r.cells[0].text === '伊藤' && r.cells[2].text.split('\n').indexOf('商談記録未登録') >= 0 &&
    r.cells[3].text.split('\n')[r.cells[2].text.split('\n').indexOf('商談記録未登録')] === empty), '内容は案件ごとの一覧に書く（項目は資料に出す名前。項目と内容の行をそろえる）');
});

test('受注月（四半期）別の期待値（失注除く。受注月超過・前年度以前 → 今年度の1Q〜4Q → 来期以降 → 未入力。合わせると期待値合計）・ステータス別（プルダウンの順。進行中 → 保留 → 受注 → 失注）', () => {
  const {g} = setup();
  const s = plain(summarize(g, '新FMT'));
  assert.deepStrictEqual(s.stages.map(p => [p.status, p.kind, p.count, p.amount, p.weighted]), [
    ['提案中', 'active', 2, 110, 50],
    ['未入力', 'active', 1, 0, 0],
    ['受注', 'won', 1, 50, 50],
    ['失注', 'lost', 1, 20, 5]
  ]);
  const inYear = m => {
    const now = month(0);
    const start = (now.m >= 4 ? now.y : now.y - 1) * 12 + 4;
    return m.y * 12 + m.m >= start && m.y * 12 + m.m < start + 12;
  };
  // 失注を除く4件：A社（進行中・先月・10）は受注月超過。B社（受注・2か月前・50）は受注月の四半期（今年度より前なら前年度以前）。
  // E社（進行中・来月・40）は今年度か来期以降。D社（受注月が空）は未入力
  const planned = (inYear(month(-2)) ? 50 : 0) + (inYear(month(1)) ? 40 : 0);
  const lead = leadOf(plain(g.mtgSlides_(summarize(g, '新FMT')))[3]);
  assert.ok(lead.indexOf('受注月が今年度の期待値は ' + planned + '百万円') >= 0, '受注月別のグラフ（1Q〜4Q）の合計：' + lead);
  assert.ok(lead.indexOf('受注月超過は 10百万円') >= 0, '受注月を過ぎた（受注していない）案件の期待値は四半期に入れない');
  assert.strictEqual(s.fiscal, undefined, '今期の受注・着地見込み（サマリーの帯）は作らない');
  assert.strictEqual(s.quarters.reduce((sum, q) => sum + q.count, 0), 4, '失注を除く4件をどこかに入れる');
  assert.strictEqual(s.quarters.reduce((sum, q) => sum + q.value, 0), s.bridge.end, '合わせると期待値合計（失注除く）');
  assert.deepStrictEqual(s.quarters.find(q => q.label === '受注月超過'), {label: '受注月超過', value: 10, count: 1});
  assert.deepStrictEqual(s.quarters[s.quarters.length - 1], {label: '受注月未入力', value: 0, count: 1}, '受注月未入力は最後');
  assert.deepStrictEqual(s.quarters.filter(q => /Q/.test(q.label)).map(q => q.label), ['1Q（4〜6月）', '2Q（7〜9月）', '3Q（10〜12月）', '4Q（1〜3月）'],
    '今年度の四半期はいつも4つ（受注した案件は過ぎた四半期にも入る）');
  assert.strictEqual(s.quarters.some(q => q.label === '来期以降'), !inYear(month(1)), '来期以降は当てはまる案件があるときだけ');
});

/* ---------------- スライド ---------------- */

/** 部品の文字（表はセルをつないだもの） */
const textOf = slide => slide.elements.map(el => (el.type === 'table'
  ? el.rows.map(r => r.cells.map(c => c.text).join(' | ')).join('\n') : String(el.text || ''))).join('\n');
/** 役割（role）の部品 */
const roleOf = (slide, role) => slide.elements.filter(el => el.role === role);
/** リード文（1つ目の文と補足をつなげ、改行を除く） */
const leadOf = slide => roleOf(slide, 'lead').map(el => el.text).join('').replace(/\n/g, '');

test('スライド：表紙、本編5枚（サマリー → 計画に対する積み上げ → パイプラインの変化 → 前回から変化のある案件 → 期待値上位案件の状況・課題）、扉、Appendix ①〜③。見出しはどのシートでも同じ、状態はリード文に書く', () => {
  const {gas, g} = setup();
  const S = gas.get('MTG_SLIDE');
  const T = gas.get('MTG_TITLES');
  const c = gas.get('MTG_OPTIONS').colors;
  const s = summarize(g, '新FMT', {trackedSince: Date.now() - 100 * 86400000});
  const slides = plain(g.mtgSlides_(s));
  const titles = slides.map(sl => sl.title);
  assert.deepStrictEqual(titles, [T.cover, T.summary, T.plan, T.pipeline, T.progress, T.focus, T.focus + '（直近2か月の動き）', T.appendix, T.changes, T.stalled,
    T.owners, T.alerts]);
  assert.deepStrictEqual(titles, ['表紙', 'サマリー', '計画に対する積み上げ', 'パイプラインの変化', '前回から変化のある案件', '期待値上位案件の状況・課題',
    '期待値上位案件の状況・課題（直近2か月の動き）', 'Appendix',
    'Appendix ①　前回から変化のある案件（一覧）', 'Appendix ②　停滞案件（一覧）', 'Appendix ③　入力内容の確認事項（責任者別）',
    'Appendix ③　入力内容の確認事項（一覧）'], 'ステータスの分類・用語の定義の Appendix は作らない');
  assert.ok(!('status' in T) && !('glossary' in T));

  // 表紙（ひな形の1枚目）：決まった文字を、サブインダストリー・会議の名前と事前資料・会議日・（名前の欄は空）に置き換え、
  // その下にデータの時点・期間を白い字で足す。出典の行・ページ番号は置かない
  assert.deepStrictEqual(slides[0].template, {title: '新FMT', subtitle: 'RX Business Meeting　事前資料',
    date: slides[0].template.date, name: ''});
  assert.ok(slides[0].cover && !slides[0].divider);
  assert.match(slides[0].template.date, /^\d{4}年10月23日（[日月火水木金土]）$/);
  assert.deepStrictEqual(slides[0].elements.map(el => el.text.replace(/\d{4}\/\d{1,2}\/\d{1,2} \d{2}:\d{2}|\d{1,2}\/\d{1,2}/g, '#')), [
    '出典：「新FMT」シートおよび変更履歴（# 時点）', '対象期間：直近14日間（#〜。初回のため）']);
  assert.ok(slides[0].elements.every(el => el.color === c.white && el.align === 'CENTER'));
  assert.ok(!['title', 'footer', 'page', 'lead'].some(role => roleOf(slides[0], role).length), '表紙には見出し・出典の行・ページ番号を置かない');
  assert.strictEqual(plain(g.mtgSlides_(Object.assign({}, s, {final: false})))[0].template.subtitle, 'RX Business Meeting　事前資料【試作】');
  assert.strictEqual(plain(g.mtgSlides_(Object.assign({}, s, {meeting: '2026/11/06'})))[0].template.date, '2026年11月6日（金）');

  // 扉（ひな形の1枚目を複製）：見出しを「Appendix」に（ほかの決まった文字は空）、その下に Appendix の見出し・始まりのページ（「（続き）」のページは出さない）
  const divider = slides[7];
  assert.ok(divider.divider && !divider.cover);
  assert.ok(!['title', 'footer', 'page'].some(role => roleOf(divider, role).length), '扉には見出し・出典の行・ページ番号を置かない');
  assert.deepStrictEqual(divider.template, {title: 'Appendix', subtitle: '', date: '', name: ''});
  const toc = roleOf(divider, 'toc').map(el => el.text);
  const contents = toc.filter((_, i) => i % 3 === 0).map((label, i) => [label, toc[i * 3 + 1], toc[i * 3 + 2]]);
  assert.deepStrictEqual(contents, [['Appendix ①', '前回から変化のある案件', '9'], ['Appendix ②', '停滞案件', '10'], ['Appendix ③', '入力内容の確認事項', '11']],
    'Appendix ごとに1行（③の責任者別・一覧も1行。見出しの（一覧）などは付けない）');

  // 左上のラベルは置かない。どのサブインダストリー・会議日の資料かは、表紙といちばん下の出典の行（区切り線の下）に書く
  slides.forEach((slide, i) => {
    assert.ok(!slide.elements.some(el => el.type === 'box' && el.x === 0 && el.y === 0 && el.text), (i + 1) + '枚目：左上のラベル');
    if (i === 0 || i === 7) return;
    assert.deepStrictEqual(roleOf(slide, 'footer').map(el => [el.text, el.y, el.color]), [['新FMT（10/23 会議資料）　金額の単位：百万円' +
      (i === 1 ? '　※ 件数・金額はステータス「失注」の行を除くシートの合計' : ''), S.footY, c.faint]],
      (i + 1) + '枚目の出典の行（金額の単位も）');
    assert.ok(slide.elements.some(el => el.type === 'box' && el.y === S.ruleY && el.h < 1 && el.fill === c.rule), (i + 1) + '枚目の区切り線');
    assert.deepStrictEqual(roleOf(slide, 'title').map(el => [el.y, el.bold, el.color]), [[S.titleY, true, c.ink]], (i + 1) + '枚目の見出し（黒の太字）');
  });
  assert.strictEqual(roleOf(plain(g.mtgSlides_(Object.assign({}, s, {final: false})))[2], 'footer')[0].text, '【試作】新FMT（10/23 会議資料）　金額の単位：百万円');
  const other = plain(g.mtgSlides_(summarize(g, '新FMT2', {trackedSince: Date.now() - 100 * 86400000}))).map(sl => sl.title);
  assert.deepStrictEqual(other.slice(0, 6), titles.slice(0, 6), '本編の見出しは、中身が違うシートでも同じ');

  // 事前資料には事実だけを書く（論点・決めてほしいこと・支援の要否などの判断は、会議でリーダーが話す）
  const all = slides.map(textOf).join('\n');
  ['決めて', '論点', '★', '支援', '候補', '確認したい', '要対応', '悪い', '打開', '重点', '付録'].forEach(word => assert.ok(all.indexOf(word) < 0, '使わない言葉：' + word));
  slides.forEach(slide => slide.elements.filter(el => el.type === 'table').forEach(t => assert.ok(!(t.borders || []).length, '赤枠で強調しない')));

  // リード文（タイトルの下）に状態を書く。1つ目の文と補足（改行のあと）は行を分ける。大きさ・色はどのページも同じ
  const lead = leadOf;
  // 案件数・期待値合計は失注を除く（A社・B社（受注）・D社・E社。C社（失注）は除く。前回は C社・F社（削除）も含めて6件）
  assert.strictEqual(lead(slides[1]), '案件 4件（失注除く）（直近14日間で ▲2件）、期待値合計 100百万円（直近14日間で ▲8）。' +
    'ステータス未入力 1件は進行中に含め、想定売上が空・数値でない 1件・期待値が空・数値でない 1件は金額の合計に含めていない。');
  assert.deepStrictEqual(roleOf(slides[1], 'lead').map(el => el.text.split('\n').length), [2],
    '空欄の扱い（D社：ステータス・想定売上・期待値が空）は補足の行に書く（推定で補わない）。1つのテキストボックスに2行');
  assert.deepStrictEqual(roleOf(slides[3], 'lead').map(el => [el.color, el.size]), [[c.ink, S.leadSize]]);
  slides.forEach((slide, i) => roleOf(slide, 'lead').forEach(el => assert.deepStrictEqual([el.size, el.color], [S.leadSize, c.ink], (i + 1) + '枚目：リード文の大きさ・色')));
  assert.match(lead(slides[3]), /^期待値（失注除く）は 108 → 100百万円（▲8）。増加 ±0・減少 ▲8、内訳の最大は失注（1件・▲5）。受注月が今年度の期待値は /);
  assert.strictEqual(lead(slides[4]), '直近14日間に変化のある案件は 4件。', '区分ごとの件数（サマリーにある）・0件のものは書かない');
  assert.strictEqual(lead(slides[5]), '進行中案件のうち期待値上位 3件（進行中案件の期待値合計の 100%）。', '該当事項の数は書かない（表のラベルで分かる）');
  slides.forEach((slide, i) => roleOf(slide, 'lead').forEach(el => {
    assert.ok(!/…$/.test(el.text), (i + 1) + '枚目：リード文が切れている ' + el.text);
    assert.ok(el.y + el.h <= S.top + 0.01, (i + 1) + '枚目：リード文が中身にかかる');
  }));

  slides.forEach((slide, i) => {
    const page = roleOf(slide, 'page')[0];
    assert.ok(i === 0 || i === 7 ? !page : page && page.text === String(i + 1) && page.x > 600 && page.y > 370, (i + 1) + '枚目のページ番号（表紙・扉には出さない）');
    slide.elements.forEach(el => {
      const w = el.type === 'table' ? el.columns.reduce((a, b) => a + b, 0) : el.w;
      const h = el.type === 'table' ? el.rows.reduce((a, r) => a + r.h, 0) : el.h;
      assert.ok(el.x >= 0 && el.y >= 0 && el.x + w <= S.width + 0.01 && el.y + h <= S.height, (i + 1) + '枚目：はみ出す部品 ' + JSON.stringify(el).slice(0, 80));
      if (el.type === 'table') {
        assert.ok(el.y + h <= S.bottom, (i + 1) + '枚目：表が出典・ページ番号にかかる');
        assert.ok(el.columns.every(cw => cw >= 32), (i + 1) + '枚目：Slides API は 32pt より狭い列をエラーにする ' + el.columns.join(','));
        el.rows.forEach(r => r.cells.forEach((cell, col) => {
          const lines = String(cell.text).split('\n');
          assert.strictEqual(g.mtgWrap_(cell.text, g.mtgCellWidth_(el.columns[col]), cell.size, 99).length, lines.length, '折り返し済み：' + cell.text);
          assert.ok(g.mtgTextHeight_(lines, cell.size, cell.spans) <= r.h + 0.01, '行の高さ：' + cell.text);
        }));
      }
    });
  });

  // 見出しとリード文の間はあける。表はどれも中身の幅いっぱい（列の幅を中身の幅に合わせる）
  slides.forEach((slide, i) => {
    const t = roleOf(slide, 'title')[0];
    const l = roleOf(slide, 'lead')[0];
    if (t && l) assert.ok(l.y - (t.y + 30) >= 5, (i + 1) + '枚目：見出しとリード文の間');
    slide.elements.filter(el => el.type === 'table' && el.columns.length > 4 && !/責任者別/.test(slide.title))
      .forEach(el => assert.ok(Math.abs(el.x + el.columns.reduce((a, b) => a + b, 0) - (S.x + S.w)) < 0.01, (i + 1) + '枚目：表が中身の幅いっぱい'));
  });
  // 1枚目：「動き」と「現在の状態」の2つの表（どのシートでも同じ区分。該当が無ければ0件）。数字の箱・今期の帯は置かない
  const first = textOf(slides[1]);
  assert.ok(!/今期|着地/.test(first), 'サマリーに今期の受注・着地見込みは置かない');
  // 上の数字は失注を除くシートの合計・件数（2026/11/05 から。下の表の区分とは重ならない）。前回比つき
  assert.deepStrictEqual(roleOf(slides[1], 'tile').map(el => el.text), ['案件数（失注除く）', '想定売上合計（失注除く・百万円）', '期待値合計（失注除く・百万円）', '入力内容の確認事項']);
  const sum = plain(summarize(g, '新FMT'));
  // 想定売上：シートの列の合計（180）から失注の行（C社 20）だけを除く ＝ 160。期待値：列の合計（105）から失注の行（C社 5）を除く ＝ 100
  // 前回比（時点コピーが無いとき）：変更の記録から出した前回の値。前回は C社（提案中）・F社（削除した行）も含めて 190・108 → 今 160・100
  assert.deepStrictEqual([sum.bridge.amountStart, sum.bridge.amountEnd, sum.bridge.start, sum.bridge.end, sum.kpi.missingAmount], [190, 160, 108, 100, 1]);
  assert.deepStrictEqual([sum.kpi.counted, sum.kpi.countedAmount, sum.kpi.countedWeighted], [4, 160, 100], 'シートで失注を除いて数えた・足したのと同じ');
  assert.match(textOf(slides[1]), /※ 件数・金額はステータス「失注」の行を除くシートの合計/, '出典の行の後ろに注記');
  assert.deepStrictEqual(roleOf(slides[1], 'tile-value').map(el => el.text), [
    '4件　直近14日間で ▲2件',
    '160　直近14日間で ▲30',
    '100　直近14日間で ▲8',
    '3項目　3案件・責任者 3名'
  ], '確認事項は項目の数（1案件に複数あれば別に数える）と、案件・責任者の数');
  assert.ok(roleOf(slides[1], 'tile-value').every(el => el.spans[0].size === 15 && el.spans[0].color === c.greenDark), '数字は大きく、前回比は小さく');
  assert.deepStrictEqual(roleOf(slides[1], 'heading').map(el => el.text), ['直近14日間の動き（変化のある案件 4件）', '現在の状態（進行中案件）']);
  const [movesTable, statesTable] = slides[1].elements.filter(el => el.type === 'table');
  const textsOf = t => t.rows.map(r => r.cells.map(cell => cell.text.replace(/\n/g, '')));
  // 動きの行は今回のステータスのまとまり（確度 A → 創注・失注・保留・削除）。テストのシートのステータスには確度が無いので、どれも最後の行（「・その他」を足す）
  assert.deepStrictEqual(textsOf(movesTable), [
    ['今回のステータス', '件数', '想定売上', '主な案件（想定売上順。（）は変わったこと）'],
    ['A', '0件', '—', '該当なし'],
    ['B', '0件', '—', '該当なし'],
    ['C', '0件', '—', '該当なし'],
    ['D', '0件', '—', '該当なし'],
    ['創注', '0件', '—', '該当なし'],
    ['失注・保留・削除・その他', '4件', '60', 'A社／アプリ刷新（提案中・前回 初回訪問）、C社／店舗什器（失注・前回 提案中）　他 2件']
  ], '区分は使わない。行は資料の型として、案件が無くても出す');
  assert.strictEqual(movesTable.rows.slice(1).reduce((sum, r) => sum + Number(r.cells[1].text.replace('件', '')), 0), 4,
    '動きの行の件数を合わせると、見出しの「変化のある案件」の件数になる（案件ごとに1回だけ数える）');
  assert.deepStrictEqual(textsOf(statesTable), [
    ['受注月超過', '1件', '30', 'A社／アプリ刷新（受注月 ' + month(-1).y + '/' + month(-1).m + '）'],
    ['停滞（同一ステータス45日以上）', '2件', '80', 'うち直近14日間の更新なし 1件：E社／販促DX（100日以上）'],
    ['商談記録未登録', '—', '—', 'データなし：シートに「商談記録（ＵＲＬ）」の列が無い']
  ], '停滞は定義を添え、名前は対象期間に更新の無い案件だけ（D社は活動を更新した）。商談記録の見出しが無いシートでも行は出し（型を変えない）、' +
    '数えられない理由を灰色のセルに書く');
  assert.deepStrictEqual([statesTable.rows[2].cells[3].fill, statesTable.rows[2].cells[3].color], [c.gap, c.muted], 'データなしは灰色のセル');
  const stall = statesTable.rows[1].cells[0];
  assert.deepStrictEqual(JSON.parse(JSON.stringify([stall.text, stall.size, stall.color, stall.spans])),
    ['停滞（同一ステータス45日以上）', 7.5, c.muted, [{start: 0, end: 2, size: movesTable.rows[1].cells[0].size, bold: true, color: c.ink}]],
    '定義は名前のあとに小さな字で（同じ行に入るので、行を高くしない。名前は表の文字の大きさ）');
  assert.ok(movesTable.rows[1].cells[0].size >= 7.5, 'リード文が2行でも、表の文字は 7.5pt 以上');
  assert.strictEqual(statesTable.rows[1].h, statesTable.rows[0].h, '停滞の行も、ほかの行と同じ高さ');
  const counts = movesTable.rows.slice(1).concat(statesTable.rows).map(r => r.cells[1]).filter(cell => cell.text !== '—');   // —：数えられない行
  assert.ok(counts.every(cell => cell.size >= movesTable.rows[1].cells[0].size && cell.size === counts[0].size && cell.bold && cell.color === c.greenDark),
    '件数は緑の太字（どの行も同じ大きさ。表の文字より小さくしない）');
  assert.deepStrictEqual(statesTable.columns, movesTable.columns, '2つの表の列はそろえる');
  // 表は緑の見出し・1列目は薄い緑（得意先は太字）・ほかは白
  const moves = slides[4].elements.find(el => el.type === 'table');
  assert.ok(moves.rows[0].cells.every(cell => cell.fill === c.green && cell.color === c.white && cell.bold));
  assert.deepStrictEqual([moves.rows[1].cells[0].fill, moves.rows[1].cells[0].spans, moves.rows[1].cells[2].fill],
    [c.greenSoft, [{start: 0, end: 2, bold: true}], c.white]);
  // 3枚目：区分の列・ラベルは無い。今のステータスのまとまりの順、その中は想定売上の大きい順（テストのシートのステータスには確度が無いので、想定売上の順）
  // 列：得意先／案件名・シナリオ（テストのシートには列が無いのでデータなし）・ステータス・期待値・受注月・活動状況・先方部門・先方役職（責任者の列は無い）
  assert.deepStrictEqual(moves.rows[0].cells.map(cell => cell.text.split('\n')[0]), ['得意先／案件名', 'シナリオ', 'ステータス', '期待値', '受注月', '活動状況（最新）',
    '先方部門', '先方役職']);
  assert.match(moves.rows[1].cells.map(cell => cell.text).join(' | '), /^A社\nアプリ刷新 \| データ\nなし \| 初回訪問 ▶ 提案中 \| 10 \|/);
  assert.deepStrictEqual(moves.rows.slice(1).map(r => r.cells[0].text.split('\n')[0]), ['A社', 'C社', 'F社', 'D社'], 'サマリーの動きの表と同じ順');
  assert.strictEqual(roleOf(slides[4], 'pill').length, 0);
  assert.ok(!moves.rows[0].cells.some(cell => cell.text === '区分'));
  assert.deepStrictEqual([moves.rows[4].cells[0].text.split('\n')[0], moves.rows[4].cells[5].text], ['D社', '10/12 打ち合わせ'], '活動状況だけ変わった案件も、活動状況と一緒に出す');
  // 4枚目：期待値の大きい順。当てはまる状況は事実だけ
  const focus = slides[5].elements.find(el => el.type === 'table');
  assert.deepStrictEqual(focus.rows[0].cells.map(cell => cell.text.replace(/\n/g, '')),
    ['得意先／案件名', '期待値／想定売上', 'ステータス（滞留日数）', '受注月', '活動状況', '活動における課題', '該当事項']);
  assert.strictEqual(roleOf(slides[5], 'pill').length, 0, '当てはまる状況はラベルではなく文');
  assert.match(focus.rows[2].cells[6].text.replace(/\n/g, ''), /^受注月 \d{4}\/\d+ を過ぎても受注になっていない$/,
    'A社（今日ステータスが変わったので停滞ではない）：受注月超過を、判定の中身ごと');
  assert.match(focus.rows[1].cells[6].text.replace(/\n/g, ''), /^ステータスが \d+日以上 変わっていない（45日以上で停滞）$/, 'E社：停滞');
  assert.match(focus.rows[2].cells.map(cell => cell.text).join(' | '), /^A社\nアプリ刷新 \| 10\n30 \| 提案中\n0日 \| \d{4}\/\d+ \|/);
  assert.deepStrictEqual([focus.rows[2].cells[1].spans, focus.rows[2].cells[2].spans],
    [[{start: 0, end: 2, bold: true, color: c.greenDark, size: 11}], [{start: 4, end: 6, color: c.muted}]], '期待値は大きく緑、日数はグレー');
  // Appendix：件数だけ（区分の決め方・並びの説明は書かない）
  assert.strictEqual(lead(slides[8]), '直近14日間に変化のある案件は 4件。');
  const appendixRows = slides[8].elements.find(el => el.type === 'table').rows.slice(1);
  assert.strictEqual(appendixRows.length, 4, 'Appendix ① の行の数は、サマリー・P4 の「変化のある案件」の件数と同じ（その他の項目のみの更新は入れない）');
  assert.deepStrictEqual(appendixRows.map(r => r.cells[0].text.split('\n')[0]), ['A社', 'C社', 'F社', 'D社'], 'P4 と同じ順');
  assert.strictEqual(lead(slides[9]), '進行中案件のうち、同一ステータスに 45日以上滞留している案件は 2件（想定売上合計 80百万円。想定売上未入力の 1件を除く）。' +
    'うち直近14日間の更新なし 1件。', '合計に含めていない空欄の件数を書く');
  assert.strictEqual(roleOf(slides[9], 'lead').length, 1, 'リード文は1つのテキストボックス');
  assert.strictEqual(roleOf(slides[9], 'lead')[0].text.split('\n').pop(), 'うち直近14日間の更新なし 1件。', '1つ目の文と、更新なしの件数は行を分ける');
  assert.ok(roleOf(slides[9], 'lead')[0].text.split('\n')[1].indexOf('うち直近14日間の更新なし') === 0);
  assert.strictEqual(lead(slides[11]), '入力内容の確認事項は 3項目（3案件）。');
  assert.ok(all.indexOf('Appendix ④') < 0 && all.indexOf('Appendix ⑤') < 0, '無い Appendix を案内しない');
  // Appendix ③：責任者別は表だけ（種類の説明は置かない。内容は一覧に書く）。見出しの無いシートでは資料なしを見ない
  assert.strictEqual(lead(slides[10]), '入力内容の確認事項は 3項目（3案件・責任者 3名）。チェックできなかった項目は 2種類（灰色の列）。',
    'クレデンシャルの記録のシートと商談記録の列が無いので、予定日超過・商談記録未登録はチェックできない');
  assert.deepStrictEqual(slides[10].elements.filter(el => !el.role && el.type === 'table').length, 1);
  assert.ok(all.indexOf('チェックの種類') < 0 && all.indexOf('資料なし') < 0);
});

test('空欄は推定で補わず「未入力」と書く（「—」や 0 にしない）。該当する案件が無いときは「該当なし」', () => {
  const {gas, g} = setup();   // D社：ステータス・想定売上・期待値・受注月・責任者・活動における課題が空（活動状況は書いた）
  const s = summarize(g, '新FMT', {trackedSince: Date.now() - 100 * 86400000});
  const slides = plain(g.mtgSlides_(s));
  const rowOf = (slide, customer) => slide.elements.filter(el => el.type === 'table').map(t => t.rows.find(r => r.cells[0].text.split('\n')[0] === customer))
    .find(Boolean).cells.map(cell => cell.text);
  assert.deepStrictEqual(rowOf(slides[4], 'D社'), ['D社\n物流改善', 'データ\nなし', '未入力', '未入力', '未入力', '10/12 打ち合わせ', 'データなし', 'データなし'],
    'P3：ステータス・期待値・受注月（シナリオ・先方部門・役職はテストのシートに列が無いので「データなし」）');
  assert.deepStrictEqual(rowOf(slides[5], 'D社').slice(1, 6), ['未入力\n未入力', '未入力\n100日以上', '未入力', '10/12 打ち合わせ', '未入力'],
    '期待値上位：期待値・想定売上・ステータス・受注月・課題');
  const focusCell = slides[5].elements.find(el => el.type === 'table').rows.find(r => /^D社/.test(r.cells[0].text)).cells[1];
  assert.ok(!focusCell.spans.some(sp => sp.size === 11 && sp.start === 0), '空の期待値は、数のような大きな緑の字にしない');
  assert.deepStrictEqual(rowOf(slides[9], 'D社').slice(1, 4).concat(rowOf(slides[9], 'D社').slice(7)).map(t => t.replace(/\n/g, ' ')),
    ['未入力', '未入力', '未入力', '未入力', '未入力', '10/12 打ち合わせ'], 'Appendix ②：想定売上・期待値・ステータス・責任者・課題');

  slides.forEach((slide, i) => slide.elements.filter(el => el.type === 'table').forEach(t => t.rows.forEach(r => r.cells.forEach(cell =>
    assert.ok(!/未…|未入\n力|未\n入力/.test(cell.text), (i + 1) + '枚目：「未入力」が切れる・折り返す ' + cell.text)))));

  // 金額の動き：空と 0 は別の値（空 → 10 は「未入力 ▶ 10」、空のままなら「未入力」）
  const ch = {base: true};
  assert.deepStrictEqual([g.mtgValueMove_(null, 10, ch), g.mtgValueMove_(null, null, ch), g.mtgValueMove_(0, null, ch), g.mtgValueMove_(3, 3, {removed: true})],
    ['未入力 ▶ 10', '未入力', '0 ▶ 未入力', '3 ▶ （削除）']);
  assert.strictEqual(g.mtgStatusMove_({statusTo: '', base: false}), '（新規） ▶ 未入力', '前回に無かった案件は「（新規）」から');
  assert.deepStrictEqual([g.mtgMonthMove_({base: true, monthFrom: '2026/09/01', monthTo: '2026年9月'}),
    g.mtgMonthMove_({base: true, monthFrom: '2026/09/01', monthTo: '2026年10月'})], ['2026/9', '2026/9 ▶ 2026/10'],
    '受注月は月で比べる（スナップショットとシートで書き方が違っても、同じ月なら動きにしない）');
  assert.deepStrictEqual(plain(g.mtgDealLabel_({customer: 'H社', project: ''})), 'H社／（案件名未入力）');
  assert.match(g.mtgDealCell_({customer: 'A社', project: '', dealKey: ''}, 200).text, /\n（得意先の予定）$/, '案件に結び付かない得意先の予定');
  assert.match(g.mtgDealCell_({customer: '', project: ''}, 200).text, /^（得意先未入力）\n（案件名未入力）$/);

  // ステータスが空なら、入力内容の確認事項（必須項目未入力）にも出す
  assert.strictEqual(plain(s.alerts).find(a => a.type === '未入力' && a.customer === 'D社').text,
    '未入力：案件ステータス・想定売上規模（百万）・期待値調整済想定売上規模（百万）・受注月・アカウント責任者');

  // 空欄が多くリード文の補足が長くても、サマリーの表はページに入る（数字の箱・余白を詰める）
  const crowded = plain(g.mtgSlides_(Object.assign({}, s, {kpi: Object.assign({}, s.kpi, {missingStatus: 12, missingAmount: 15, missingWeighted: 18})})))[1];
  assert.match(leadOf(crowded), /ステータス未入力 12件は進行中に含め、想定売上が空・数値でない 15件・期待値が空・数値でない 18件は金額の合計に含めていない。$/);
  crowded.elements.filter(el => el.type === 'table').forEach(t =>
    assert.ok(t.y + t.rows.reduce((a, r) => a + r.h, 0) <= gas.get('MTG_SLIDE').bottom + 0.01, 'サマリーの表がページの下にはみ出す'));
  assert.ok(crowded.elements.filter(el => el.role === 'tile-value').every(el => el.h >= 32 - 14), '数字の箱は下限より小さくしない');

  // 停滞の数を数えられないときは書く。期待値上位の該当事項が無ければ「該当なし」
  const fresh = plain(g.mtgSlides_(summarize(g, '新FMT', {trackedSince: Date.now() - 3 * 86400000})));
  const states = fresh[1].elements.filter(el => el.type === 'table')[1];
  assert.match(states.rows[1].cells[3].text, /^データなし：記録の開始（\d{1,2}\/\d{1,2}）から 45日未満のため、まだ数えられない（\d{1,2}\/\d{1,2} から数える）$/);
  assert.deepStrictEqual(states.rows[1].cells.slice(1, 3).map(cell => cell.text), ['—', '—'], '数えられないので 0件と書かない');
  assert.ok(fresh[5].elements.find(el => el.type === 'table').rows.slice(1).some(r => r.cells[6].text === '該当なし'), '該当事項が無い案件');
});

test('長い文（活動状況・課題）：入らなければ文字を小さくし（7pt まで）、それでも入らなければ grow のセルは行を伸ばして全文（「…」で切らない）', () => {
  const gas = createGas();
  const g = gas.global;
  const S = plain(gas.get('MTG_SLIDE'));
  const mid = '【提案進行中】★\n・9/3に電通からSEJ岡崎役員へ提案完了。次回は10月中旬に再提案の予定';
  const fit = plain(g.mtgFitLines_({text: mid, lines: 3, fit: true}, 160));
  assert.ok(fit.size < S.bodySize && fit.size >= S.minFitSize, '小さくして入れる（' + fit.size + 'pt）');
  assert.ok(fit.lines.length <= 3 && fit.lines.join('').indexOf('…') < 0, '全文');
  const short = plain(g.mtgFitLines_({text: '見積提出', lines: 3, fit: true}, 160));
  assert.deepStrictEqual([short.size, short.lines], [S.bodySize, ['見積提出']], '入る文はそのまま');
  const long = '・' + 'あいうえおかきくけこ'.repeat(30);
  const grown = plain(g.mtgFitLines_({text: long, lines: 3, fit: true, grow: true}, 160));
  assert.strictEqual(grown.size, S.minFitSize);
  assert.ok(grown.lines.length > 3 && grown.lines.join('').indexOf('…') < 0, '行を伸ばして全文（' + grown.lines.length + '行）');
  assert.strictEqual(grown.lines.join('').replace(/\s/g, ''), long, '文を落とさない');
  // grow を付けなくても、全文を出す（2026/11/05 から。「…」で切るのは clip のセルだけ）
  const plainCell = plain(g.mtgFitLines_({text: long, lines: 3, fit: true}, 160));
  assert.ok(plainCell.lines.length > 3 && plainCell.lines.join('').indexOf('…') < 0, 'grow でなくても全文');
  assert.ok(plain(g.mtgFitLines_({text: long, lines: 2}, 160)).lines.join('').indexOf('…') < 0, 'fit でなくても全文');
  const clipped = plain(g.mtgFitLines_({text: long, lines: 3, fit: true, clip: true}, 160));
  assert.ok(clipped.lines.length === 3 && /…$/.test(clipped.lines[2]), 'clip なら最後を「…」');
  const row = plain(g.mtgRow_([160], [{text: long, lines: 3, fit: true, grow: true}]));
  assert.strictEqual(row.cells[0].size, S.minFitSize, '表のセルの文字の大きさも小さくする');
  assert.ok(row.h > g.mtgTextHeight_(3, S.bodySize), '行が伸びる');
});

test('期待値上位案件：活動状況が長くて行が伸び、ページに入らなければ「（続き）」のページに続ける（全文・全件を出す）。Appendix の始まりのページもずれる', () => {
  const {gas, g} = setup();
  const s = summarize(g, '新FMT');
  const long = '【提案進行中】★\n' + Array.from({length: 6}, (_, i) => '・' + (i + 1) + '回目の打ち合わせで要件を確認し、見積と体制案を提示。先方の稟議の進み具合を確認する').join('\n');
  const focus = Array.from({length: 5}, (_, i) => Object.assign({}, s.focus[0], {customer: '得意先' + i, activity: long}));
  const slides = plain(g.mtgSlides_(Object.assign({}, s, {focus})));
  const pages = slides.filter(sl => /^期待値上位案件の状況・課題(（続き）)?$/.test(sl.title));
  assert.ok(pages.length >= 2, pages.length + 'ページ');
  assert.strictEqual(pages[1].title, '期待値上位案件の状況・課題（続き）');
  const tables = pages.map(p => p.elements.find(el => el.type === 'table'));
  tables.forEach(t => assert.strictEqual(t.rows[0].cells[0].text, '得意先／案件名', '見出しの行を繰り返す'));
  const rows = [].concat.apply([], tables.map(t => t.rows.slice(1)));
  assert.deepStrictEqual(rows.map(r => r.cells[0].text.split('\n')[0]), ['得意先0', '得意先1', '得意先2', '得意先3', '得意先4'], '全件・順のまま');
  rows.forEach(r => assert.strictEqual(r.cells[4].text.replace(/\s/g, ''), long.replace(/\s/g, ''), '活動状況は全文'));
  const S = gas.get('MTG_SLIDE');
  tables.forEach(t => assert.ok(S.top + t.rows.reduce((sum, r) => sum + r.h, 0) <= S.bottom + 0.1, 'ページに入る'));
  // 扉の目次の Appendix ① のページ番号も、ページが増えた分だけずれる
  const divider = slides.find(sl => sl.divider);
  const first = slides.findIndex(sl => /^Appendix ①/.test(sl.title)) + 1;
  const toc = divider.elements.filter(el => el.role === 'toc' && /^\d+$/.test(el.text)).map(el => Number(el.text));
  assert.strictEqual(toc[0], first, '目次の Appendix ① のページ番号（' + first + '）');
});

test('スライド：Appendix は入りきらなければ続きのページに分け、見出しの行を繰り返す（全件を出す）。中身が無くても ①〜③ を出し、表の見出しの行の下に理由を書く', () => {
  const {gas, g} = setup();
  const s = summarize(g, '新FMT');
  const many = Object.assign({}, s, {changes: Array.from({length: 40}, (_, i) => Object.assign({}, s.changes[1], {project: '案件' + i}))});
  const pages = plain(g.mtgSlides_(many)).filter(sl => /^Appendix ①/.test(sl.title));
  assert.ok(pages.length >= 3, pages.length + 'ページ');
  assert.strictEqual(pages[1].title, 'Appendix ①　前回から変化のある案件（一覧）（続き）');
  const tables = pages.map(p => p.elements.find(el => el.type === 'table'));
  tables.forEach(t => assert.strictEqual(t.rows[0].cells[0].text, '得意先／案件名', '見出しの行を繰り返す'));
  assert.strictEqual(tables.reduce((sum, t) => sum + t.rows.length - 1, 0), 40, '全件を出す（省かない）');

  const empty = Object.assign({}, s, {changes: [], stalled: [], overdue: [], alerts: []});
  const slides = plain(g.mtgSlides_(empty));
  assert.deepStrictEqual(slides.map(sl => sl.title), ['表紙', 'サマリー', '計画に対する積み上げ', 'パイプラインの変化', '前回から変化のある案件', '期待値上位案件の状況・課題',
    '期待値上位案件の状況・課題（直近2か月の動き）', 'Appendix', 'Appendix ①　前回から変化のある案件（一覧）', 'Appendix ②　停滞案件（一覧）', 'Appendix ③　入力内容の確認事項（責任者別）',
    'Appendix ③　入力内容の確認事項（一覧）'], '中身が無くても資料の型（Appendix ①〜③）は同じ');
  // 中身の無い Appendix：表の見出しの行を置き、その下に「該当なし」、作れないときは「データなし」と理由（記録の開始から45日たっていないので、停滞はまだ数えられない）
  const bodyOf = slide => [slide.elements.filter(el => el.type === 'table').map(t => t.rows.length), roleOf(slide, 'empty').concat(roleOf(slide, 'gap'))
    .map(el => [el.role, el.text.split('\n')[0]])];
  assert.deepStrictEqual(bodyOf(slides[8]), [[1], [['empty', '該当なし']]]);
  assert.deepStrictEqual(bodyOf(slides[9]), [[1], [['gap', 'データなし']]]);
  assert.match(roleOf(slides[9], 'gap')[0].text, /\n記録の開始（\d{1,2}\/\d{1,2}）から 45日未満のため、まだ数えられない（\d{1,2}\/\d{1,2} から数える）$/);
  assert.match(leadOf(slides[9]), /^停滞案件は、記録の開始（\d{1,2}\/\d{1,2}）から 45日未満のため、まだ数えられない（\d{1,2}\/\d{1,2} から数える）。$/);
  assert.deepStrictEqual(bodyOf(slides[11]), [[1], [['empty', '該当なし']]]);
  const gapBox = roleOf(slides[9], 'gap')[0];
  assert.deepStrictEqual([gapBox.fill, gapBox.line, gapBox.dash], [gas.get('MTG_OPTIONS').colors.gap, gas.get('MTG_OPTIONS').colors.gapLine, true], 'データなしは灰色の地に点線の枠');
  assert.deepStrictEqual(slides[10].elements.find(el => el.type === 'table').rows.map(r => r.cells[0].text), ['責任者', '合計'], '確認事項が無ければ合計の行だけ');
  assert.strictEqual(leadOf(slides[10]).indexOf('入力内容の確認事項は 0項目。'), 0);
  // 扉の一覧：中身の無い Appendix には「（該当なし）」、作れないものには「（データなし）」
  const toc = roleOf(slides[7], 'toc').map(el => el.text);
  assert.deepStrictEqual(toc.filter((_, i) => i % 3 === 1), ['前回から変化のある案件（該当なし）', '停滞案件（データなし）', '入力内容の確認事項（該当なし）']);
  const onlyAlerts = plain(g.mtgSlides_(Object.assign({}, empty, {alerts: s.alerts})));
  assert.deepStrictEqual(roleOf(onlyAlerts[7], 'toc').filter((_, i) => i % 3 === 1).map(el => el.text),
    ['前回から変化のある案件（該当なし）', '停滞案件（データなし）', '入力内容の確認事項'], '中身のある Appendix には付けない');
  const breakdown = slides[1].elements.find(el => el.type === 'table').rows.slice(1).map(r => r.cells.map(cell => cell.text));
  assert.ok(breakdown.every(r => r[1] === '0件' && r[3] === '該当なし'), '区分は同じまま、0件・該当なしで出す');
});

test('作れないところ（列・記録が無い）は、資料の型を変えずに、その場所に灰色の「データなし」と理由を書く。作り終えた画面にも一覧を出す', () => {
  const gas = createGas();
  const g = gas.global;
  // 得意先・案件名・案件ステータスだけのシート。差分追跡を設定していない（変更の記録が無い）・クレデンシャルの記録も無い
  gas.addSheet('新FMT', [['新FMT', '', ''], ['得意先', '案件名', '案件ステータス'], ['A社', 'アプリ刷新', '提案中'], ['B社', '店舗什器', '初回訪問']],
    {rows: 10, columns: 3});
  const S = gas.get('MTG_SLIDE');
  const c = gas.get('MTG_OPTIONS').colors;
  const s = summarize(g, '新FMT');
  assert.deepStrictEqual(Object.keys(plain(s.gaps)), ['changes', 'amount', 'weighted', 'orderMonth', 'activity', 'issue', 'owner', 'nextAction', 'record',
    'clientDept', 'clientTitle', 'stalled']);
  assert.strictEqual(s.gaps.changes, '「変更履歴_差分」シートに変更の記録が無い');
  assert.strictEqual(s.gaps.amount, 'シートに「想定売上規模（百万）」の列が無い');
  assert.strictEqual(s.gaps.stalled, '変更の記録も「最終更新日時」の列も無く、ステータスが同じ日数が分からない');
  assert.strictEqual(s.kpi.missingAmount, 0, '列が無いのは空欄（未入力）ではない');
  assert.deepStrictEqual(Object.keys(plain(s.alertGaps)), plain(gas.get('MTG_ALERT_TYPES').filter(t => t !== '未入力')), '必須項目未入力のほかは、どれもチェックできない');
  const slides = plain(g.mtgSlides_(s));
  assert.strictEqual(slides.length, 12, '資料の型（表紙・本編6枚・扉・Appendix ①〜③）は同じ');

  // サマリー：前回比は「データなし」（±0 と書かない）、金額の箱は灰色、動きの行はどれも「データなし」（理由は見出し）、状態の行は理由つき
  const summary = slides[1];
  assert.match(leadOf(summary), /^案件 2件（失注除く）、期待値合計はデータなし（シートに「期待値調整済想定売上規模（百万）」の列が無い）。直近14日間の増減はデータなし（「変更履歴_差分」シートに変更の記録が無い）。$/);
  assert.ok(!/±0/.test(textOf(summary)), '分からない増減を ±0 と書かない');
  assert.deepStrictEqual(roleOf(summary, 'tile-value').map(el => el.text), ['2件　直近14日間で データなし', 'データなし', 'データなし', '0項目']);
  assert.strictEqual(roleOf(summary, 'gap').length, 2, '想定売上・期待値の箱は灰色の点線');
  assert.deepStrictEqual(roleOf(summary, 'heading').map(el => el.text),
    ['直近14日間の動き（データなし：「変更履歴_差分」シートに変更の記録が無い）', '現在の状態（進行中案件）']);
  const [moves, states] = summary.elements.filter(el => el.type === 'table');
  assert.ok(moves.rows.slice(1).every(r => r.cells[1].text === '—' && r.cells[3].text === 'データなし' && r.cells[3].fill === c.gap));
  assert.deepStrictEqual(states.rows.map(r => r.cells[3].text), ['データなし：シートに「受注月」の列が無い',
    'データなし：変更の記録も「最終更新日時」の列も無く、ステータスが同じ日数が分からない', 'データなし：シートに「商談記録（ＵＲＬ）」の列が無い']);

  // 計画に対する積み上げ：見出しは残し、その下に「データなし」と理由（期待値の列が無い）
  assert.deepStrictEqual(roleOf(slides[2], 'gap').map(el => el.text.split('\n')),
    [['データなし', 'シートに「期待値調整済想定売上規模（百万）」・「売上開始月」の列が無い']]);
  assert.strictEqual(leadOf(slides[2]), '計画に対する積み上げはデータなし（シートに「期待値調整済想定売上規模（百万）」・「売上開始月」の列が無い）。');

  // パイプラインの変化：図・グラフの見出しは残し、その下に「データなし」と理由
  const pipeline = slides[3];
  assert.deepStrictEqual(roleOf(pipeline, 'gap').map(el => el.text.split('\n')), [
    ['データなし', 'シートに「期待値調整済想定売上規模（百万）」の列が無い'],
    ['データなし', 'シートに「期待値調整済想定売上規模（百万）」の列が無い'],
    ['データなし', 'シートに「期待値調整済想定売上規模（百万）」の列が無い']]);
  assert.ok(!pipeline.elements.some(el => /^bar/.test(el.role || '')), '棒は描かない');
  assert.strictEqual(leadOf(pipeline), '期待値（失注除く）はデータなし（シートに「期待値調整済想定売上規模（百万）」の列が無い）。');

  // 前回から変化のある案件：表の見出しの行と「データなし」と理由
  assert.deepStrictEqual(slides[4].elements.filter(el => el.type === 'table').map(t => t.rows.length), [1]);
  assert.deepStrictEqual(roleOf(slides[4], 'gap').map(el => el.text), ['データなし\n「変更履歴_差分」シートに変更の記録が無い']);
  assert.strictEqual(leadOf(slides[4]), '直近14日間に変化のある案件はデータなし（「変更履歴_差分」シートに変更の記録が無い）。');

  // 期待値上位：列の無い項目のセルは灰色の「データなし」（未入力と書かない）。並びは想定売上も無いので、シートの順
  const focus = slides[5].elements.find(el => el.type === 'table');
  assert.deepStrictEqual(focus.rows[1].cells.map(cell => [cell.text, cell.fill === c.gap]), [
    ['A社\nアプリ刷新', false], ['データなし', true], ['提案中\n記録なし', false], ['データなし', true], ['データなし', true], ['データなし', true], ['該当なし', false]]);
  assert.match(leadOf(slides[5]), /^期待値はデータなし（シートに「期待値調整済想定売上規模（百万）」の列が無い）のため、進行中案件のうち想定売上上位 2件。$/);

  // 扉・Appendix：①・②は「データなし」、③は該当なし（チェックできなかった種類は灰色の列と理由）
  assert.deepStrictEqual(roleOf(slides[7], 'toc').filter((_, i) => i % 3 === 1).map(el => el.text),
    ['前回から変化のある案件（データなし）', '停滞案件（データなし）', '入力内容の確認事項（該当なし）']);
  assert.ok(roleOf(slides[10], 'gap')[0].text.indexOf('灰色の列は、チェックできなかった項目\n予定日超過：「クレデンシャル履歴_記録」シートが無い') > 0);

  // どの部品もページに入る
  slides.forEach((slide, i) => slide.elements.forEach(el => {
    const h = el.type === 'table' ? el.rows.reduce((a, r) => a + r.h, 0) : el.h;
    if (!slide.cover && !slide.divider && ['footer', 'page'].indexOf(el.role) < 0 && h > 1) assert.ok(el.y + h <= S.bottom + 0.01, (i + 1) + '枚目：' + (el.role || el.type));
  }));

  // 作れなかったところの一覧（同じ理由はまとめる）。作り終えた画面にも出す
  const list = plain(g.mtgGapList_(s));
  assert.ok(list.indexOf('前回からの変化：「変更履歴_差分」シートに変更の記録が無い') >= 0);
  assert.ok(list.indexOf('受注月・受注月超過・チェック「受注月超過」・チェック「売上開始月不整合」：シートに「受注月」の列が無い') >= 0);
  gas.promptAnswers = ['1', '10/23'];
  g.previewBusinessMtgSummaries();
  const done = gas.alerts[gas.alerts.length - 1].message;
  assert.match(done, /\n　データなし：前回からの変化：「変更履歴_差分」シートに変更の記録が無い\n　　想定売上・チェック「金額不整合」：/);
});

test('スライド：入力内容のチェック（責任者別）は責任者 × 種類の件数の表だけ（種類の説明は置かない）。種類が多くてもページの幅に入る', () => {
  const {gas, g} = setup();
  const S = gas.get('MTG_SLIDE');
  const s = summarize(g, '新FMT');
  const ownersOf = summary => plain(g.mtgSlides_(summary)).find(sl => sl.title === 'Appendix ③　入力内容の確認事項（責任者別）');
  const lead = leadOf;

  const few = ownersOf(s);
  assert.ok(!few.elements.some(el => el.text === 'チェックの種類'));
  assert.strictEqual(lead(few), '入力内容の確認事項は 3項目（3案件・責任者 3名）。チェックできなかった項目は 2種類（灰色の列）。');
  assert.deepStrictEqual(few.elements.find(el => el.type === 'table').rows.map(r => r.cells[0].text), ['責任者', '伊藤', '佐藤', '未入力', '合計'],
    '責任者は名前の順（日本語の順。件数の順ではない。責任者が空（未入力）は最後）');
  // 種類はいつもすべてを列に出す（資料の型を変えない）。チェックできなかった種類は灰色の列で、表の下に理由
  const c = gas.get('MTG_OPTIONS').colors;
  const types = gas.get('MTG_ALERT_TYPES');
  const fixed = few.elements.find(el => el.type === 'table');
  assert.strictEqual(fixed.columns.length, types.length + 2);
  assert.ok(Math.abs(fixed.columns.reduce((a, b) => a + b, 0) - S.w) < 0.01, '表は中身の幅いっぱい');
  const grayed = fixed.rows[0].cells.map((cell, i) => (cell.fill === c.gapLine ? cell.text.replace(/\n/g, '') : null)).filter(Boolean);
  assert.deepStrictEqual(grayed, ['予定日超過', '商談記録未登録']);
  assert.ok(fixed.rows.slice(1).every(r => r.cells[1].text === '—' && r.cells[1].fill === c.gap), 'チェックできなかった列は「—」');
  assert.deepStrictEqual(fixed.rows[fixed.rows.length - 1].cells.map(cell => cell.text),
    ['合計', '—', '1', '1', '—', '1', '0', '0', '0', '0', '3'], '合計の行は、チェックした種類の 0 も書く');
  const note = roleOf(few, 'gap')[0];
  assert.strictEqual(note.text, 'データなし\n灰色の列は、チェックできなかった項目\n予定日超過：「クレデンシャル履歴_記録」シートが無い\n' +
    '商談記録未登録：シートに「商談記録（ＵＲＬ）」の列が無い');
  assert.ok(note.y + note.h <= S.bottom, '理由の枠もページに入る');

  const alerts = types.map((type, i) => ({type, key: type + '|' + i, customer: 'X社', project: '案件' + i, text: '内容', amount: 1, owner: '担当' + (i % 3)}));
  const many = ownersOf(Object.assign({}, s, {alerts}));
  assert.ok(!many.elements.some(el => el.text === 'チェックの種類'));
  const table = many.elements.find(el => el.type === 'table');
  assert.strictEqual(table.columns.length, types.length + 2, '責任者・種類ごと・計');
  assert.ok(S.x + table.columns.reduce((a, b) => a + b, 0) <= S.x + S.w, '表がスライドの幅に入る');
  assert.ok(table.columns.every(w => w >= 32));
  table.rows[0].cells.forEach(cell => assert.ok(!/…/.test(cell.text), '見出しが切れない：' + cell.text));
});

test('パイプラインの変化：ステータス別・受注月別の期待値は横棒のグラフ（同じ目盛り。値は棒の先、件数は名前の右）', () => {
  const {gas, g} = setup();
  const S = gas.get('MTG_SLIDE');
  const c = gas.get('MTG_OPTIONS').colors;
  const s = summarize(g, '新FMT');
  const slide = plain(g.mtgSlides_(s))[3];
  assert.ok(!slide.elements.some(el => el.type === 'table'), '表ではなくグラフ');
  const titles = slide.elements.filter(el => el.size === 10.5 && el.bold).map(el => el.text);
  assert.deepStrictEqual(titles, ['期待値の増減（失注除く・百万円）', 'ステータス別期待値（失注除く・百万円）', '受注月別期待値（失注除く・百万円）'], '見出しは滝の図と同じ形');
  // 滝の図：期待値（前回・今）・増加・減少の色の凡例（2026/11/05 から受注は対象から外れないので、受注の凡例・棒は無い）
  assert.deepStrictEqual(roleOf(slide, 'legend').filter(el => el.text).map(el => el.text), ['期待値', '増加', '減少']);
  assert.deepStrictEqual(roleOf(slide, 'bar-total').map(el => el.fill), [c.greenDark, c.greenDark], '前回・今の期待値の棒');
  assert.deepStrictEqual(roleOf(slide, 'bar-lost').map(el => el.fill), [c.down], '減少（失注）の棒');
  roleOf(slide, 'legend').forEach(el => assert.ok(el.x + el.w <= S.x + S.w + 0.01, '凡例が右にはみ出さない：' + (el.text || '')));
  const wonSetup = setup({edits: false});
  wonSetup.g.recordDiffEdit(wonSetup.gas.edit(wonSetup.sheet, 'F7', '受注'));   // E社：受注（失注ではないので外れない。期待値 40 のまま）
  const wonSlide = plain(wonSetup.g.mtgSlides_(summarize(wonSetup.g, '新FMT')))[3];
  assert.deepStrictEqual(roleOf(wonSlide, 'bar-won'), [], '受注の棒は無い');
  assert.match(leadOf(wonSlide), /^期待値（失注除く）は 108 → 108百万円（±0）。増加 ±0・減少 ±0。/, '受注になっても期待値合計は変わらない');
  const labels = roleOf(slide, 'bar-label').map(el => el.text);
  const values = roleOf(slide, 'bar-value');
  const bars = roleOf(slide, 'bar');
  const stages = plain(s.stages).filter(st => st.kind !== 'lost');
  assert.deepStrictEqual(labels, stages.map(st => st.status).concat(plain(s.quarters).map(q => q.label)), 'ステータスはプルダウンの順、受注月は時間の順');
  assert.deepStrictEqual(values.map(el => el.text), stages.map(st => g.mtgAmount_(st.weighted)).concat(plain(s.quarters).map(q => g.mtgAmount_(q.value))));
  assert.ok(bars.every(el => el.fill === c.greenDark), '棒は期待値の色（滝の図と同じ）');
  assert.strictEqual(new Set(bars.map(el => el.x)).size, 1, '棒は同じ線から');
  const unit = bars.map(el => el.w / Number(values.find(v => Math.abs(v.y + v.h / 2 - (el.y + el.h / 2)) < 0.01).text));
  assert.ok(unit.every(u => Math.abs(u - unit[0]) < 0.01), '2つのグラフは同じ目盛り');
  bars.forEach(el => {
    const value = values.find(v => Math.abs(v.y + v.h / 2 - (el.y + el.h / 2)) < 0.01);
    assert.ok(Math.abs(value.x + 3 - (el.x + el.w)) < 0.01, '値は棒の先');
  });
  slide.elements.filter(el => el.x >= S.x + 370 && el.y >= S.top - 2 && el.y < S.ruleY)
    .forEach(el => assert.ok(el.y + el.h <= S.bottom + 0.01 && el.x + el.w <= S.x + S.w + 0.01, 'はみ出さない：' + (el.text || el.role)));
});

test('サマリーの内訳：案件の名前は入る件数まで並べ、残りは「他 N件」（「…」で切らない）', () => {
  const {g} = setup({edits: false});
  const items = Array.from({length: 12}, (_, i) => ({customer: '得意先' + i, project: 'ネットスーパーの立ち上げ支援' + i, amount: 1}));
  const note = () => '100日以上';
  assert.strictEqual(g.mtgNames_(items, note).split('、').length, 4, '幅を渡さなければ mainRows.deals 件');
  const fit = g.mtgNames_(items, note, 300, 2);
  const lines = g.mtgWrap_(fit, 300, 9, 99);
  assert.ok(lines.length <= 2 && !/…$/.test(lines[lines.length - 1]), fit);
  const shown = fit.split('　他 ')[0].split('、').length;
  assert.ok(shown < 4 && new RegExp('　他 ' + (12 - shown) + '件$').test(fit), fit);
  assert.strictEqual(g.mtgNames_(items.slice(0, 1), note, 300, 2), '得意先0／ネットスーパーの立ち上げ支援0（100日以上）');
  assert.strictEqual(g.mtgNames_([], note, 300, 2), '該当なし');
});

test('該当事項：当てはまる状況が3つでも、判定の中身の文を全文入れる（行を伸ばす。入らなければ続きのページ）', () => {
  const {gas, g} = setup();
  const S = gas.get('MTG_SLIDE');
  const s = summarize(g, '新FMT');
  const focus = s.focus.map((d, i) => (i === 0 ? Object.assign({}, d, {stalled: true, days: 60, atLeast: true, overdue: true, slips: 2}) : d));
  const slide = plain(g.mtgSlides_(Object.assign({}, s, {focus})))[5];
  const table = slide.elements.find(el => el.type === 'table');
  const cell = table.rows[1].cells[6];
  assert.deepStrictEqual(cell.text.replace(/\s/g, ''), plain(g.mtgFlagTexts_(focus[0])).join('').replace(/\s/g, ''), '「…」で切らない');
  assert.ok(/^ステータスが 60日以上 変わっていない/.test(cell.text.replace(/\n/g, '')));
  assert.ok(table.rows[1].h >= g.mtgTextHeight_(cell.text.split('\n'), cell.size), '行は中身の高さ');
  assert.ok(table.y + table.rows.reduce((sum, r) => sum + r.h, 0) <= S.bottom, '表が下にはみ出さない');
});

test('文字の折り返し：「前 ▶ 今」は矢印のあとで、開きかっこは行の終わりに残さない。表のセルは行の長さをそろえる', () => {
  const {g} = setup({edits: false});
  assert.deepStrictEqual(plain(g.mtgWrap_('提案中 ▶ 課題ヒアリング', 118, 9, 2)), ['提案中 ▶', '課題ヒアリング']);
  g.mtgWrap_('青葉マート／需要予測による発注最適化（95日）、若葉フーズ／ネットスーパーの立ち上げ支援（52日）', 200, 9, 9)
    .forEach(line => assert.ok(!/^\d*日/.test(line) && !/（\d*$/.test(line), '数字の並びの途中・かっこの直後で切らない：' + line));
  for (let w = 120; w <= 300; w += 4) {
    g.mtgWrap_('港町GMS／PB商品のパッケージ刷新（100日以上）、さくらスーパー／店舗DXの全体構想（75日）', w, 9, 9)
      .forEach(line => assert.ok(!/[（「]$/.test(line), w + 'pt：' + line));
  }
  assert.deepStrictEqual(plain(g.mtgWrap_('決裁者（社長）に会えていない', 134, 9, 3)).map(t => t.length), [13, 1]);
  assert.deepStrictEqual(plain(g.mtgBalance_('決裁者（社長）に会えていない', 134, 9, 3)), ['決裁者（社長）', 'に会えていない'],
    '最後の行に1文字だけ残さない（区切りは言葉の切れ目に）');
  assert.deepStrictEqual(plain(g.mtgBalance_('期待値・受注月', 70, 8.5, 2)), ['期待値・', '受注月']);
  assert.deepStrictEqual(plain(g.mtgBalance_('5/29離反シナリオ紹介。', 114, 9, 3)), ['5/29離反', 'シナリオ紹介。'], 'カタカナの語の途中で切らない');
  assert.deepStrictEqual(plain(g.mtgBalance_('ユニーの販促全体サポート提案中', 114, 9, 3)), ['ユニーの販促全体', 'サポート提案中']);
  assert.deepStrictEqual(plain(g.mtgBalance_('9/1初回訪問。9/15課題ヒアリング。9/29提案書の方向性確認', 114, 9, 3)),
    ['9/1初回訪問。9/15', '課題ヒアリング。9/29', '提案書の方向性確認'], '3行でも、それぞれの区切りを言葉の切れ目に');
  assert.deepStrictEqual(plain(g.mtgBalance_('短い', 142, 9, 3)), ['短い'], '1行に入るものはそのまま');
  const dated = '10/13 価格の再提示';
  assert.strictEqual(g.mtgWrap_(dated, 98, 8.5, 2).length, 2);
  assert.deepStrictEqual(plain(g.mtgBalance_(dated, 98, 8.5, 2)), ['10/13', '価格の再提示'], '空白で分ければ1行ずつに入るなら、言葉の途中で切らずに空白で分ける');
  const para = '東西マート／物流センターの改善（失注）、富士ストア／店舗アプリ改修（提案中→課題ヒアリング）、海風マート／来店分析（削除）';
  assert.deepStrictEqual(plain(g.mtgBalance_(para, 360, 9, 3)), plain(g.mtgWrap_(para, 360, 9, 3)), '最後の行が十分に長く、区切りが言葉の切れ目なら、そのまま（行をいっぱいに使う）');
  assert.deepStrictEqual(plain(g.mtgBalance_(para, 400, 9, 3)).map(line => line.slice(-4)), ['中→課題', '（削除）'], '「ヒアリ／ング」ではなく「課題／ヒアリング」');
  const long = 'あいうえおかきくけこさしすせそたちつてとなにぬねのはひふへほまみむめも';
  assert.deepStrictEqual(plain(g.mtgBalance_(long, 100, 9, 2)), plain(g.mtgWrap_(long, 100, 9, 2)), '「…」で切れるものはそのまま');
});

test('文字の折り返し：見積もりの幅で分け、最後の行は「…」。行の頭に来ない文字はぶら下げ、半角の語は途中で切らない', () => {
  const {g} = setup({edits: false});
  assert.deepStrictEqual(plain(g.mtgWrap_('あいうえおかきくけこ', 92, 9, 3)), ['あいうえおかきく', 'けこ']);
  assert.deepStrictEqual(plain(g.mtgWrap_('あいうえおかきくけこさしすせそたちつてと', 92, 9, 2)), ['あいうえおかきく', 'けこさしすせそ…'],
    '最後の行は「…」の分をあけて切る');
  assert.deepStrictEqual(plain(g.mtgWrap_('あいうえおかきく。', 92, 9, 3)), ['あいうえおかきく。'], '本当の幅に収まる「。」はぶら下げる');
  assert.deepStrictEqual(plain(g.mtgWrap_('期待値（前▶今）', 66, 7.5, 3)), ['期待値（前▶', '今）'], '収まらなければ前の文字と一緒に送る');
  assert.deepStrictEqual(plain(g.mtgWrap_('2026/11 ▶ 2026/12', 80, 7.5, 2)), ['2026/11 ▶', '2026/12']);
  assert.deepStrictEqual(plain(g.mtgWrap_('一行目\n二行目', 300, 9, 2)), ['一行目', '二行目']);
  assert.strictEqual(g.mtgWrap_('ABCDEFGHIJKLMNOPQRSTUVWXYZ', 150, 8, 3).length, 2, '英大文字は幅を広めに見積もる（BIZ UDPゴシックでは 0.44〜1）');
  // Google スライドで書き出した PDF で測った幅（9pt）：「2026/9」38.7pt・「B-クロージング中」70.6pt・「シナリオ提案」50.3pt。見積もりはそれ以上
  [['2026/9', 38.7], ['B-クロージング中', 70.6], ['シナリオ提案', 50.3]].forEach(([text, real]) => {
    const est = g.mtgTextWidth_(text, 9);
    assert.ok(est >= real - 0.1 && est <= real * 1.06, text + '：' + est);
  });
  assert.strictEqual(g.mtgWrap_('2026/12', 62, 9, 2).length, 1, '受注月の列（62pt）に「2026/12」が1行で入る');
  assert.strictEqual(g.mtgWrap_('2026/12', 56, 9, 2).length, 2, '56pt では入らない（Google スライドでも「2026/1」「2」に折り返された）');
});

test('mtgSlideRequests_：スライド・箱・表を Slides API のリクエストにする（空のセルにも空白を入れる・赤枠）', () => {
  const {g} = setup({edits: false});
  const slide = {elements: [
    {type: 'box', x: 0, y: 0, w: 100, h: 22, text: 'タグ', size: 10, bold: true, color: '#FFFFFF', fill: '#7030A0', shape: 'RECTANGLE'},
    {type: 'table', x: 24, y: 98, columns: [100, 50], rows: [{h: 18, cells: [{text: '見出し'}, {text: ''}]}, {h: 20, cells: [{text: 'A'}, {text: 'B', fill: '#F2F2F2'}]}],
      borders: [{row: 1, col: 0, rows: 1, cols: 2, color: '#E60012'}]}
  ]};
  const requests = plain(g.mtgSlideRequests_(slide, 'mtg_p1', 0));
  assert.deepStrictEqual(requests[0], {createSlide: {objectId: 'mtg_p1', insertionIndex: 0, slideLayoutReference: {predefinedLayout: 'BLANK'}}});
  const shape = requests.find(r => r.createShape).createShape;
  assert.deepStrictEqual([shape.objectId, shape.shapeType, shape.elementProperties.size.width.magnitude], ['mtg_p1_0', 'RECTANGLE', 100]);
  const table = requests.find(r => r.createTable).createTable;
  assert.deepStrictEqual([table.objectId, table.rows, table.columns, table.elementProperties.size.height.magnitude], ['mtg_p1_1', 2, 2, 38]);
  const texts = requests.filter(r => r.insertText).map(r => r.insertText.text);
  assert.deepStrictEqual(texts, ['タグ', '見出し', ' ', 'A', 'B'], '空のセルには空白（既定の大きな文字で行が伸びないように）');
  const style = requests.find(r => r.updateTextStyle && r.updateTextStyle.objectId === 'mtg_p1_0').updateTextStyle.style;
  assert.deepStrictEqual([style.fontFamily, style.fontSize.magnitude, style.bold], ['BIZ UDPGothic', 10, true], 'BIZ UDPゴシック');
  const borders = requests.filter(r => r.updateTableBorderProperties).map(r => r.updateTableBorderProperties);
  assert.deepStrictEqual(borders.map(b => [b.borderPosition, b.tableRange.location.rowIndex, b.tableBorderProperties.weight.magnitude]),
    [['ALL', 0, 0.75], ['OUTER', 1, 2.25]], '区切り線は薄いグレー（0.75pt）');
});

test('mtgSlideRequests_：一部の文字の書式（spans）・塗りの濃さ（alpha）・倍率（scale）・ひな形のページ（existing）とひな形が無いときの表紙', () => {
  const {g} = setup({edits: false});
  const slide = {elements: [
    {type: 'box', x: 10, y: 10, w: 200, h: 20, text: '今期（2026/4〜）　受注', size: 9, spans: [{start: 0, end: 10, bold: true}, {start: 12, end: 40, color: '#595959', size: 8}]},
    {type: 'box', x: 300, y: 300, w: 360, h: 0.75, fill: '#FFFFFF', alpha: 0.5, shape: 'RECTANGLE'}
  ]};
  const requests = plain(g.mtgSlideRequests_(slide, 'mtg_p1', 0));
  const spans = requests.filter(r => r.updateTextStyle && r.updateTextStyle.textRange.type === 'FIXED_RANGE').map(r => r.updateTextStyle);
  assert.deepStrictEqual(spans.map(r => [r.textRange.startIndex, r.textRange.endIndex, r.fields]), [[0, 10, 'bold'], [12, 14, 'foregroundColor,fontSize']],
    '文字数を超える範囲は、文字の終わりまで');
  const alpha = requests.filter(r => r.updateShapeProperties).pop().updateShapeProperties.shapeProperties.shapeBackgroundFill.solidFill;
  assert.strictEqual(alpha.alpha, 0.5);

  // 改行で分けた部分の書式は、折り返したあとの位置になる
  const row = plain(g.mtgRow_([60], [{text: 'とても長い得意先の名前\n案件', parts: [{bold: true}, {color: '#595959'}], lines: 4, size: 9}]));
  const text = row.cells[0].text;
  assert.ok(text.split('\n').length >= 3, text);
  assert.deepStrictEqual(row.cells[0].spans.map(sp => text.slice(sp.start, sp.end).replace(/\n/g, '')), ['とても長い得意先の名前', '案件']);

  // 倍率：位置・大きさ・文字・線の太さを掛ける（ひな形のページ 960 × 540pt なら 4/3）
  const big = plain(g.mtgSlideRequests_(slide, 'mtg_p1', 0, {scale: 4 / 3}));
  const shape = big.find(r => r.createShape).createShape.elementProperties;
  assert.deepStrictEqual([shape.size.width.magnitude, shape.size.height.magnitude, shape.transform.translateX, shape.transform.translateY],
    [266.67, 26.67, 13.33, 13.33]);
  const fonts = big.filter(r => r.updateTextStyle).map(r => r.updateTextStyle.style.fontSize && r.updateTextStyle.style.fontSize.magnitude);
  assert.deepStrictEqual(fonts, [12, undefined, 10.67]);

  // ひな形のページ：スライドは作らず、足す部品だけ（決まった文字の書き換えは mtgTemplateTextRequests_）。部品の ID は idPrefix から
  const cover = {template: {title: 'スーパー・GMS', subtitle: 'RX Business Meeting　事前資料', date: '2026年11月6日（金）', name: ''}, elements: [slide.elements[0]]};
  const onTemplate = plain(g.mtgSlideRequests_(cover, 'g1a2b3', 0, {scale: 4 / 3, existing: true, idPrefix: 'mtg_p1'}));
  assert.ok(!onTemplate.some(r => r.createSlide || r.replaceAllText || r.updatePageProperties));
  const added = onTemplate.find(r => r.createShape).createShape;
  assert.deepStrictEqual([added.objectId, added.elementProperties.pageObjectId], ['mtg_p1_0', 'g1a2b3']);
  // ひな形が無いとき：ページの背景を緑一色にし（あとで画像にする）、ひな形と同じ位置で白い字（名前の欄は空なので描かない）
  const plainCover = plain(g.mtgSlideRequests_(cover, 'mtg_p1', 0));
  assert.ok(plainCover[0].createSlide);
  assert.deepStrictEqual(plainCover[1], {updatePageProperties: {objectId: 'mtg_p1', pageProperties: {pageBackgroundFill: {solidFill: {color: {rgbColor:
    plain(g.mtgRgb_('#3A7D22'))}}}}, fields: 'pageBackgroundFill.solidFill.color'}});
  assert.ok(!plainCover.some(r => r.createShape && r.createShape.elementProperties.size.width.magnitude >= 720), 'ページ全体を覆う四角は置かない（背景の画像が隠れる）');
  assert.deepStrictEqual(plainCover.filter(r => r.insertText).map(r => r.insertText.text),
    ['スーパー・GMS', 'RX Business Meeting　事前資料', '2026年11月6日（金）', '今期（2026/4〜）　受注']);
});

test('表紙・扉の背景の画像：1280 × 720 の PNG（表紙は緑のグラデーションに濃い緑の RX、扉はグレー）。正しく展開でき、小さい', () => {
  const zlib = require('zlib');
  const {g} = setup({edits: false});
  const png = Buffer.from(g.mtgCoverPng_());
  assert.ok(png.length < 120000, '大きさ：' + png.length);
  assert.deepStrictEqual(Array.from(png.slice(0, 8)), [137, 80, 78, 71, 13, 10, 26, 10]);
  // チャンクの CRC を確かめながら読む
  const crc = buf => {
    let c = 0xFFFFFFFF;
    for (const b of buf) {
      c ^= b;
      for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1;
    }
    return (c ^ 0xFFFFFFFF) >>> 0;
  };
  const chunks = {};
  for (let at = 8; at < png.length;) {
    const length = png.readUInt32BE(at);
    const type = png.slice(at + 4, at + 8).toString('latin1');
    const data = png.slice(at + 8, at + 8 + length);
    assert.strictEqual(png.readUInt32BE(at + 8 + length), crc(png.slice(at + 4, at + 8 + length)), type + ' の CRC');
    chunks[type] = data;
    at += 12 + length;
  }
  assert.deepStrictEqual(Object.keys(chunks), ['IHDR', 'IDAT', 'IEND']);
  assert.deepStrictEqual([chunks.IHDR.readUInt32BE(0), chunks.IHDR.readUInt32BE(4), chunks.IHDR[8], chunks.IHDR[9]], [1280, 720, 8, 2]);
  const raw = zlib.inflateSync(chunks.IDAT);   // zlib の形式（Adler-32 も確かめる）
  const stride = 1280 * 3 + 1;
  assert.strictEqual(raw.length, stride * 720);
  const pixel = (x, y) => '#' + Array.from(raw.slice(y * stride + 1 + x * 3, y * stride + 4 + x * 3)).map(v => v.toString(16).padStart(2, '0')).join('').toUpperCase();
  assert.strictEqual(pixel(60, 400), '#275316', 'R の縦棒は濃い緑');
  assert.strictEqual(pixel(300, 200), '#3A7D22', 'R の穴は左上の緑（グラデーションの始まり）');
  assert.strictEqual(pixel(1279, 719), '#275316', '右下の角は X の脚');
  assert.ok(/^#[0-9A-F]{6}$/.test(pixel(1000, 400)) && pixel(1000, 400) !== '#3A7D22', '右のほうは明るくなる');
  for (let y = 0; y < 720; y++) assert.strictEqual(raw[y * stride], 0, '行の頭はフィルタなし');
  // 扉：同じ絵柄のグレー
  const gray = zlib.inflateSync(Buffer.from(g.mtgCoverPng_('divider')).slice(41, -12));
  const grayPixel = (x, y) => '#' + Array.from(gray.slice(y * stride + 1 + x * 3, y * stride + 4 + x * 3)).map(v => v.toString(16).padStart(2, '0')).join('').toUpperCase();
  assert.deepStrictEqual([grayPixel(60, 400), grayPixel(300, 200), grayPixel(1279, 719)], ['#A6A6A6', '#7F7F7F', '#A6A6A6'],
    'いただいたひな形の2枚目と同じ色（RX は背景より明るいグレー）');
  let colored = 0;
  let light = 0;
  for (let y = 0; y < 720; y++) {
    for (let x = 0; x < 1280; x++) {
      const at = y * stride + 1 + x * 3;
      if (gray[at] !== gray[at + 1] || gray[at + 1] !== gray[at + 2]) colored++;
      light = Math.max(light, gray[at]);
    }
  }
  assert.deepStrictEqual([colored, light >= 0xC0], [0, true], 'どの画素もグレーで、右下へ明るくなる（いちばん明るい ' + light.toString(16) + '）');
  // 統合版の表紙：紫（ひな形の3枚目）。RX は 33pt 左（R の縦棒が左に寄る）
  const purple = zlib.inflateSync(Buffer.from(g.mtgCoverPng_('combined')).slice(41, -12));
  const purplePixel = (x, y) => '#' + Array.from(purple.slice(y * stride + 1 + x * 3, y * stride + 4 + x * 3)).map(v => v.toString(16).padStart(2, '0')).join('').toUpperCase();
  assert.deepStrictEqual([purplePixel(20, 400), purplePixel(300, 200)], ['#421C5E', '#7030A0']);
  const stemEnd = at => { let x = 0; while (at(x, 400) === at(0, 400)) x++; return x; };   // R の縦棒の右端（y = 400）
  const shift = stemEnd(pixel) - stemEnd(purplePixel);
  assert.ok(shift >= 43 && shift <= 46, 'RX は 33pt（1280px の画像で 44px）左：' + shift);
});

test('表紙・扉の背景の画像を付けられなくても、資料は作る（一色の背景のまま。ログに残す）', () => {
  const {gas, g} = setup();
  gas.slidesAppError = 'SlidesApp が使えません';
  gas.promptAnswers = ['1', '10/23'];
  g.previewBusinessMtgSummaries();
  assert.strictEqual(gas.slideBackgrounds.length, 0);
  assert.strictEqual(gas.driveFiles.filter(f => /\.pdf$/.test(f.name)).length, 1, 'PDF は作る');
  assert.ok(gas.logs.some(l => l.level === 'warn' && /表紙・扉の背景の画像を付けられませんでした/.test(l.line)));
  assert.ok(gas.decks[0].requests.some(r => r.updatePageProperties), '背景は緑一色');
});

test('期待値上位案件の直近2か月の動き：変更の記録から、ステータス・受注月・期待値・活動状況・次回アクションの変更を日ごとにまとめて新しい順に出す', () => {
  const {gas, g, sheet} = setup();
  // 文の変更は、書き足した・書き換えた部分だけ（同じ頭・おしりを、文の切れ目で除く。語の途中では切らない）。改行は「／」
  assert.deepStrictEqual(['10/1 訪問。', '', 'abc', 'abcd', '提案中', '9/1 訪問。\n9/8 提案。\n次回は未定', '（ダミー）初回訪問'].map((before, i) =>
    g.mtgAddedText_(before, ['10/1 訪問。10/8 提案。', '要件確認\n見積提出', '', 'abd', '提案書を提出', '9/1 訪問。\n9/8 提案。\n9/20 見積提出。\n次回は未定',
      '（ダミー）前回までの活動状況'][i])),
  ['10/8 提案。', '要件確認／見積提出', '（削除）', '（一部を削除）', '提案書を提出', '9/20 見積提出。', '（ダミー）前回までの活動状況']);
  // 2か月前の同じ日の 0時（無ければ月末）
  const jst = t => new Date(t + 9 * 3600000).toISOString().slice(0, 16);
  assert.deepStrictEqual([new Date('2026-10-19T12:00:00+09:00'), new Date('2026-12-31T09:00:00+09:00'), new Date('2026-04-30T09:00:00+09:00')]
    .map(d => jst(g.mtgMonthsAgo_(d, 2))), ['2026-08-19T00:00', '2026-10-31T00:00', '2026-02-28T00:00']);
  // 同じ日の同じ項目はまとめ（最初の前 → 最後の後）、元に戻ったものは出さない。from より前・ほかの項目（課題）は出さない。受注月のシリアル値は日付に
  const day = (d, h) => new Date('2026-10-' + d + 'T' + String(h).padStart(2, '0') + ':00:00+09:00').getTime();
  const labels = g.mtgLabels_();
  const ev = (at, key, before, after, born) => ({at, label: labels[key], before, after, born: !!born});
  const moves = plain(g.mtgRecentMoves_([
    ev(day('01', 9), 'customer', '', 'A社', true),
    ev(day('01', 9), 'status', '', '提案中'),
    ev(day('05', 9), 'weighted', '10', '20'),
    ev(day('05', 10), 'weighted', '20', '30'),
    ev(day('06', 9), 'status', '提案中', '受注見込み'),
    ev(day('06', 10), 'status', '受注見込み', '提案中'),
    ev(day('07', 9), 'orderMonth', '', '46357'),
    ev(day('08', 9), 'issue', '', '決裁者が不明'),
    ev(day('09', 9), 'nextAction', '', '10/20 再提案'),
    ev(day('09', 10), 'activity', '10/1 訪問。', '10/1 訪問。10/9 提案。')
  ], day('01', 0)));
  assert.deepStrictEqual(moves.map(m => m.text), ['10/9　活動状況：10/9 提案。', '10/9　次回アクション：10/20 再提案', '10/7　受注月：未入力 ▶ 2026/12',
    '10/5　期待値：10 ▶ 30', '10/1　案件を登録', '10/1　ステータス：未入力 ▶ 提案中']);
  assert.strictEqual(g.mtgRecentMoves_([ev(day('01', 9), 'status', '', '提案中')], day('02', 0)).length, 0, 'from より前は出さない');

  // 資料：期待値上位（E社・A社・D社）の順に、記録された動き（直近2か月）と次のアクション（次回アクション・受注月）
  g.recordDiffEdit(gas.edit(sheet, 'O7', '10/25 決裁者と面談'));                 // E社：次回アクション
  aged(gas, 70, () => g.recordDiffEdit(gas.edit(sheet, 'K7', '予算が未確定')));   // 2か月より前（出さない）
  const s = summarize(g, '新FMT', {trackedSince: Date.now() - 100 * 86400000});
  assert.deepStrictEqual(plain(s.focus.map(d => d.customer)), ['E社', 'A社', 'D社']);
  assert.deepStrictEqual(plain(s.recent.moves).map(list => list.map(m => m.text.replace(/^\d+\/\d+　/, '')).sort()), [
    ['次回アクション：10/25 決裁者と面談'],
    ['ステータス：初回訪問 ▶ 提案中', '活動状況：10/10 提案書を提出'],
    ['活動状況：10/12 打ち合わせ']
  ]);
  const T = gas.get('MTG_TITLES');
  const c = gas.get('MTG_OPTIONS').colors;
  const slides = plain(g.mtgSlides_(s));
  const page = slides.find(sl => sl.title === T.focus + '（直近2か月の動き）');
  assert.ok(page && slides.indexOf(page) === slides.findIndex(sl => sl.title === T.focus) + 1, '状況・課題のすぐあと（同じセクション）');
  const table = page.elements.find(el => el.type === 'table');
  assert.deepStrictEqual(table.rows[0].cells.map(cell => cell.text.replace(/\n/g, '').replace(/\d+\/\d+〜/, 'M/d〜')),
    ['得意先／案件名', '直近2か月の動き（M/d〜。新しい順）', '次回アクション／受注月']);
  const cells = table.rows.slice(1).map(r => r.cells.map(cell => cell.text.replace(/\n/g, ' ')));
  assert.deepStrictEqual(cells.map(r => r[0]), ['E社 販促DX', 'A社 アプリ刷新', 'D社 物流改善']);
  assert.deepStrictEqual(cells.map(r => r[2]), ['10/25 決裁者と面談 受注月：' + month(1).y + '/' + month(1).m + '（来月受注予定）',
    '未入力 受注月：' + month(-1).y + '/' + month(-1).m + '（受注月超過）', '未入力 受注月：未入力']);
  assert.ok(table.rows[1].cells[2].spans.some(sp => sp.bold && sp.color === c.greenDark), '受注予定は緑の太字');
  assert.ok(table.rows[2].cells[2].spans.some(sp => sp.bold && sp.color === c.dark), '受注月超過は濃いグレーの太字');
  assert.ok(table.rows.slice(1).every(r => r.cells[1].size === 8), '動きは同じ大きさの字');
  assert.match(leadOf(page), /^期待値上位 3件の、直近2か月（\d+\/\d+〜）に記録された動き/);
  assert.ok(leadOf(page).indexOf('それより前の動きは出ない') < 0, '記録が2か月より前からあれば、書かない');
  // 記録の始まりが2か月より後なら、リード文に書く。記録が無ければ「データなし」
  const late = summarize(g, '新FMT', {trackedSince: Date.now() - 5 * 86400000});
  assert.match(g.mtgRecentSlide_(late)[0].lead, /\n変更の記録は \d+\/\d+ からのため、それより前の動きは出ない。$/);
  const none = plain(g.mtgRecentSlide_(Object.assign({}, s, {recent: Object.assign({}, s.recent, {logFrom: null})})));
  assert.ok(none[0].elements[0].rows.slice(1).every(r => r.cells[1].text === 'データなし（変更の記録が無い）' && r.cells[1].fill === c.gap));
  assert.match(none[0].lead, /^直近2か月の動きはデータなし（「変更履歴_差分」シートに変更の記録が無い）。/);
  // 多ければ新しいほうから recentMax 件と「ほか N件」
  const many = Array.from({length: 11}, (_, i) => ({at: Date.now() - i * 3600000, key: 'activity', text: '10/' + (19 - i) + '　活動状況：' + i}));
  const capped = plain(g.mtgRecentSlide_(Object.assign({}, s, {recent: Object.assign({}, s.recent, {moves: [many, [], []]})})));
  const lines = capped[0].elements[0].rows[1].cells[1].text.split('\n');
  assert.strictEqual(lines.length, 9);
  assert.match(lines[8], /^ほか 3件（\d+\/\d+〜）$/);
  // 進行中の案件が無ければ、このページは出さない
  assert.deepStrictEqual(plain(g.mtgRecentSlide_(Object.assign({}, s, {focus: []}))), []);
});

test('デリバリー担当の列を使わない設定（MTG_OPTIONS.columns.delivery が空。本物の新FMT）なら、チェック「デリバリー担当なし」を出さず、「データなし」にもしない', () => {
  const {gas, g} = setup();
  gas.get('MTG_OPTIONS').columns.delivery = '';
  const s = summarize(g, '新FMT');
  assert.ok(!s.alerts.some(a => a.type === 'デリバリー担当なし'), '受注してデリバリー担当が空の E社も出さない');
  assert.ok(!('デリバリー担当なし' in s.alertGaps));
  assert.ok(!g.mtgGapList_(s).some(line => /デリバリー/.test(line)), '作り終えた画面の「データなし」にも出さない');
  assert.deepStrictEqual(plain(g.mtgAlertTypes_()), plain(gas.get('MTG_ALERT_TYPES').filter(t => t !== 'デリバリー担当なし')));
  const table = g.mtgAppendixOwners_(s)[0].elements.find(el => el.type === 'table');
  assert.ok(!table.rows[0].cells.some(cell => /デリバリー/.test(cell.text)), '責任者別の表にも列を作らない');
  // 空の見出しを、シートの空の見出しのセルと取り違えない
  assert.strictEqual(g.mtgReadDeals_(gas.ss.getSheetByName('新FMT'), {headerRow: 2}).has.delivery, false);
});

test('クレデンシャル・オファリング履歴を使っていない間（CRED_OPTIONS.enabled: false）は、入力内容のチェックに「予定日超過」を出さない（列も作らない）', () => {
  const {gas, g} = setup({edits: false});
  const cred = gas.get('CRED_OPTIONS');
  const {log, cols} = g.credLogSheet_(gas.ss, false);
  const fields = {kind: cred.linking.childKind, name: '販促DXの試験導入のご提案', person: '佐藤 花子', title: '販促企画部 課長', owner: '鈴木'};
  fields[cred.schedule.planKey] = day(-3);
  fields[cred.schedule.doneKey] = '';
  g.credAppendLog_(log, cols, [{id: 'cred-real-0001', at: new gas.Date(), customer: 'A社', fields: g.credValidate_(fields, null), link: '',
    editor: 'suzuki@example.com', source: 'テスト'}]);
  assert.ok(summarize(g, '新FMT').alerts.some(a => a.type === '予定日超過'), '使っているときは出る');
  cred.enabled = false;
  gas.ss.deleteSheet(gas.ss.getSheetByName(cred.logSheet));
  const s = summarize(g, '新FMT');
  assert.ok(!s.alerts.some(a => a.type === '予定日超過'));
  assert.ok(!('予定日超過' in s.alertGaps), 'クレデンシャルのシートが無くても「データなし」にしない');
  assert.deepStrictEqual(plain(g.mtgAlertTypes_()), plain(gas.get('MTG_ALERT_TYPES').filter(t => t !== '予定日超過')));
  const owners = g.mtgAppendixOwners_(s)[0];
  const table = owners.elements.find(el => el.type === 'table');
  assert.strictEqual(table.columns.length, gas.get('MTG_ALERT_TYPES').length - 1 + 2);
  assert.ok(!table.rows[0].cells.some(cell => /予定日/.test(cell.text)));
});

/* ---------------- 会議のフォルダへの格納 ---------------- */

/** 事前資料の格納先のフォルダ（全サブインダストリー共通。会議のフォルダ folders を中に置く）を用意し、MTG_OPTIONS.meetingFolder に設定する */
function meetingFolders(gas, folders) {
  const parent = 'SubIndustryFolder0001';
  gas.driveFolders.push({id: parent, name: 'スーパー・GMS', parent: 'root'});
  folders.forEach((name, i) => gas.driveFolders.push({id: 'meeting-folder-' + i, name, parent}));
  gas.get('MTG_OPTIONS').meetingFolder = 'https://drive.google.com/drive/folders/' + parent + '?usp=sharing';
  return parent;
}

/** 会議日 'yyyy/MM/dd' の yyMMdd */
const yymmdd = date => date.slice(2, 4) + date.slice(5, 7) + date.slice(8, 10);

test('本番：会議日のフォルダ（yyMMdd_第N回会議）に事前資料の PDF を移して格納する（保存先と二重にしない）。作り直したら古い版はゴミ箱へ。試作は格納しない', () => {
  const {gas, g} = setup();
  const meeting = g.mtgParseDate_('10/23', new Date());
  const name = meeting.replace(/\//g, '') + '_新FMT_RX Business Meeting用資料.pdf';
  meetingFolders(gas, [yymmdd(meeting) + '_第5回会議', '260819_第4回会議', yymmdd(meeting) + '0_別の会議']);

  gas.promptAnswers = ['1', '10/23'];
  g.previewBusinessMtgSummaries();
  assert.ok(!gas.driveFiles.some(f => f.folder === 'meeting-folder-0'), '試作は格納しない');

  gas.promptAnswers = ['1', '10/23'];
  g.createBusinessMtgSummaries();
  const stored = gas.driveFiles.filter(f => f.folder === 'meeting-folder-0');
  assert.deepStrictEqual(stored.map(f => f.name), [name]);
  assert.ok(!gas.driveFiles.some(f => f.folder === 'meeting-folder-1' || f.folder === 'meeting-folder-2'), 'ほかの会議のフォルダには置かない');
  assert.match(gas.alerts[gas.alerts.length - 1].message, new RegExp('会議のフォルダ「' + yymmdd(meeting) + '_第5回会議」に格納しました：https://drive.google.com/drive/folders/meeting-folder-0'));
  assert.strictEqual(gas.driveFiles.filter(f => f.name === name && gas.trashed.indexOf(f.id) < 0).length, 1, 'PDF は会議のフォルダの1つだけ（保存先には残さない）');

  gas.promptAnswers = ['1', '10/23'];
  g.createBusinessMtgSummaries();
  const again = gas.driveFiles.filter(f => f.folder === 'meeting-folder-0');
  assert.strictEqual(again.length, 2);
  assert.ok(gas.trashed.indexOf(stored[0].id) >= 0, '会議のフォルダの古い版はゴミ箱へ');
  assert.ok(gas.trashed.indexOf(again[1].id) < 0);
});

test('会議のフォルダを作らない設定（createMeetingFolder: false）で無いときは、保存先にだけ残して知らせ、フォルダを用意してから storeBusinessMtgSummaries() で格納する', () => {
  const {gas, g} = setup();
  gas.get('MTG_OPTIONS').createMeetingFolder = false;
  const meeting = g.mtgParseDate_('10/23', new Date());
  meetingFolders(gas, ['260819_第4回会議']);
  gas.promptAnswers = ['1', '10/23'];
  g.createBusinessMtgSummaries();
  const done = gas.alerts[gas.alerts.length - 1].message;
  assert.match(done, new RegExp('※ 会議のフォルダに格納できませんでした（「スーパー・GMS」の中に「' + yymmdd(meeting) +
    '_」で始まる RX Business Meeting のフォルダが無い）。資料は保存先にあります。フォルダを用意してから、エディタで storeBusinessMtgSummaries\\(\\) を実行して格納してください。'));
  assert.ok(JSON.parse(g.PropertiesService.getDocumentProperties().getProperty('MTG_MEETINGS_新FMT')).some(m => m.date === meeting), '会議日は記録する');

  gas.driveFolders.push({id: 'meeting-folder-new', name: yymmdd(meeting) + '_第5回会議', parent: 'SubIndustryFolder0001'});
  gas.promptAnswers = ['1', '10/23'];
  g.storeBusinessMtgSummaries();
  assert.deepStrictEqual(gas.driveFiles.filter(f => f.folder === 'meeting-folder-new').map(f => f.name), [meeting.replace(/\//g, '') + '_新FMT_RX Business Meeting用資料.pdf']);
  assert.match(gas.alerts[gas.alerts.length - 1].message, /「新FMT」：会議のフォルダ「\d{6}_第5回会議」に格納しました/);

  gas.promptAnswers = ['1', '10/30'];
  g.storeBusinessMtgSummaries();
  assert.match(gas.alerts[gas.alerts.length - 1].message, /「新FMT」：本番の資料（\d{4}1030_新FMT_RX Business Meeting用資料\.pdf・\d{4}1030_新FMT_RX Business Meeting用資料_報告案件版\.pdf）が保存先・会議のフォルダにありません。createBusinessMtgSummaries\(\) か createBusinessMtgReportSummaries\(\) で作ってください。/);
});

test('会議のフォルダが無ければ「yyMMdd_RX Business Meeting_第N回」を作って格納する（N は前の同じ会議のフォルダの回数＋1。後の会議・ほかの会議のフォルダは数えない）', () => {
  const {gas, g} = setup();
  const meeting = g.mtgParseDate_('10/23', new Date());
  const later = String(Number(meeting.slice(2, 4)) + 1) + '0101_第9回会議';   // 来年の会議（数えない）
  // 前の版の名前（会議の名前なし）は RX Business Meeting のフォルダ。RX Service Meeting のフォルダ（同じ日付でも）は数えない・使わない
  meetingFolders(gas, ['260420_第1回会議', '260819_第４回会議', later, '資料置き場', '260911_RX Service Meeting_第7回', yymmdd(meeting) + '_RX Service Meeting_第8回']);
  gas.promptAnswers = ['1', '10/23'];
  g.createBusinessMtgSummaries();
  const created = gas.driveFolders.filter(f => f.parent === 'SubIndustryFolder0001' && f.name.indexOf(yymmdd(meeting)) === 0);
  assert.deepStrictEqual(created.filter(f => !/Service/.test(f.name)).map(f => f.name), [yymmdd(meeting) + '_RX Business Meeting_第5回'], '全角の数字も読む');
  const business = created.find(f => !/Service/.test(f.name));
  assert.ok(gas.driveFiles.some(f => f.folder === business.id && /_新FMT_RX Business Meeting用資料\.pdf$/.test(f.name)));
  assert.match(gas.alerts[gas.alerts.length - 1].message, new RegExp('会議のフォルダ「' + yymmdd(meeting) + '_RX Business Meeting_第5回」を作って格納しました'));
  // 作り直しても、同じフォルダを使う（もう1つ作らない）
  gas.promptAnswers = ['1', '10/23'];
  g.createBusinessMtgSummaries();
  assert.strictEqual(gas.driveFolders.filter(f => f.name.indexOf(yymmdd(meeting)) === 0).length, 2, 'RX Business Meeting のフォルダは1つ（もう1つは RX Service Meeting）');
  assert.match(gas.alerts[gas.alerts.length - 1].message, /会議のフォルダ「\d{6}_RX Business Meeting_第5回」に格納しました/);
  const parent = g.DriveApp.getFolderById('SubIndustryFolder0001');
  assert.strictEqual(g.mtgNextMeetingNumber_(parent, '260101'), 1, '前の会議が無ければ第1回');
  assert.strictEqual(g.mtgNextMeetingNumber_(parent, yymmdd(meeting), 'RX Service Meeting'), 8, 'RX Service Meeting の回数は RX Service Meeting のフォルダだけで数える');
});

test('mtgMeetingFolder_：設定が無い・開けない・2つある・コピーできないときは理由を返す（止めない）。URL・ID のどちらでも設定できる', () => {
  const {gas, g} = setup({edits: false});
  assert.match(g.mtgMeetingFolder_('新FMT', '2026/10/23').error, /事前資料の格納先が設定されていない（MeetingSummary\.gs の MTG_OPTIONS\.meetingFolder）/);
  meetingFolders(gas, ['261023_第5回会議', '261023_第5回会議（予備）']);
  assert.match(g.mtgMeetingFolder_('新FMT', '2026/10/23').error, /「261023_」で始まる RX Business Meeting のフォルダが 2個ある（「261023_第5回会議」「261023_第5回会議（予備）」。1つにしてください）/);
  gas.driveFolders.pop();
  assert.strictEqual(g.mtgMeetingFolder_('新FMT', '2026/10/23').folder.getId(), 'meeting-folder-0');
  gas.get('MTG_OPTIONS').meetingFolder = 'SubIndustryFolder0001';
  assert.strictEqual(g.mtgMeetingFolder_('新FMT', '2026/10/23').folder.getId(), 'meeting-folder-0', 'ID だけでもよい');
  gas.missingFolders = ['SubIndustryFolder0001'];
  assert.match(g.mtgMeetingFolder_('新FMT', '2026/10/23').error, /事前資料の格納先のフォルダ（ID：SubIndustryFolder0001）を開けない/);
  gas.missingFolders = [];
  gas.copyErrors = ['meeting-folder-0'];
  const pdf = g.DriveApp.getFolderById('x').createFile({getName: () => '20261023_新FMT_RX Business Meeting用資料.pdf'});
  assert.match(g.mtgStoreToMeetingFolder_('新FMT', '2026/10/23', pdf).error, /「261023_第5回会議」に移せない：Access denied/);
  assert.deepStrictEqual(['https://drive.google.com/drive/folders/AbCdEf123456?usp=drive_link', 'https://drive.google.com/open?id=AbCdEf123456',
    'AbCdEf123456', ''].map(g.mtgFolderIdOf_), ['AbCdEf123456', 'AbCdEf123456', 'AbCdEf123456', '']);
});

test('インデックス：会議のフォルダに格納したら、「INDEX_会議資料」シートの行＝会議日・列＝サブインダストリーのセルに PDF のファイルを書く（Sheets API が無ければファイル名のリンク）', () => {
  const {gas, g, sheet: source} = setup();
  gas.select(source, 'D3');
  const meeting = g.mtgParseDate_('10/23', new Date());
  meetingFolders(gas, [yymmdd(meeting) + '_第5回会議']);
  gas.promptAnswers = ['1', '10/23'];
  g.createBusinessMtgSummaries();

  const sheet = gas.ss.getSheetByName('INDEX_会議資料');
  assert.ok(sheet, 'シートが無ければ作る');
  assert.strictEqual(gas.ss.getActiveSheet().getName(), '新FMT', '開いていたシートに戻す');
  const pdf = gas.driveFiles.find(f => f.folder === 'meeting-folder-0');
  const day = d => d.replace(/\/0?/g, '/');   // 2026/10/09 → 2026/10/9（表示形式 yyyy/m/d）
  assert.deepStrictEqual(plain(sheet.getRange(1, 1, 2, 5).getDisplayValues()), [
    ['日付', '会議名', '全サブインダストリー', '新FMT', '新FMT2'],
    [day(meeting), 'RX Business Meeting', '', meeting.replace(/\//g, '') + '_新FMT_RX Business Meeting用資料.pdf', '']
  ]);
  assert.deepStrictEqual([sheet.getMaxRows(), sheet.getMaxColumns()], [2, 5], '使わない行・列は持たない');
  assert.strictEqual(sheet.getRange(2, 4).getRichTextValues()[0][0].getLinkUrl(), 'https://drive.google.com/file/d/' + pdf.id + '/view', 'ファイルへの直リンク');
  assert.strictEqual(Object.prototype.toString.call(sheet.getRange(2, 1).getValue()), '[object Date]', '会議日は日付の値');
  assert.deepStrictEqual([sheet.getFrozenRows(), sheet.tabColor, sheet.widths[1], sheet.widths[3], sheet.widths[4], sheet.heights[2]], [1, '#000000', 83, 158, 138, 38]);
  assert.deepStrictEqual(plain(sheet.cell(2, 4).fmt), {fw: 'bold', fs: 9, fc: '#000000', va: 'middle'}, '太字・9pt・黒・上下中央');
  assert.ok(gas.writes.filter(w => w.sheet === 'INDEX_会議資料').every(w => w.locked), '書き込みはロックの中');
  assert.match(gas.alerts[gas.alerts.length - 1].message, /「INDEX_会議資料」シートに、資料のファイルを書きました：https:\/\/docs\.google\.com\/spreadsheets\/d\/spreadsheet-id\/edit#gid=\d+\n（スマートチップにできなかったので、ファイル名のリンクで書きました。チップにするには、エディタの「サービス」に Google Sheets API を追加してください）/);

  // 会議日は新しい順（上が新しい。前の会議日はその下に差し込む）。同じセルは上書き。ほかのサブインダストリーは右に足す。日付の値で入力した会議日も読む
  const at = url => ({folder: {getUrl: () => 'folder', getName: () => 'folder'}, file: {getUrl: () => url, getName: () => url}});
  const year = meeting.slice(0, 4);
  assert.ok(g.mtgWriteIndex_('新FMT', year + '/10/30', at('u-1030')).url);
  assert.ok(g.mtgWriteIndex_('新FMT2', year + '/10/16', at('u-1016')).url);
  assert.ok(g.mtgWriteIndex_('新FMT', meeting, at('u-1023b')).url);
  assert.ok(g.mtgWriteIndex_('専門店', year + '/10/30', at('u-x')).url);
  assert.deepStrictEqual(plain(sheet.getRange(1, 1, 4, 6).getDisplayValues()), [
    ['日付', '会議名', '全サブインダストリー', '新FMT', '新FMT2', '専門店'],
    [year + '/10/30', 'RX Business Meeting', '', 'u-1030', '', 'u-x'],
    [day(meeting), 'RX Business Meeting', '', 'u-1023b', '', ''],
    [year + '/10/16', 'RX Business Meeting', '', '', 'u-1016', '']
  ]);
  assert.deepStrictEqual(plain(sheet.cell(4, 1).fmt), {fw: 'bold', fs: 9, fc: '#000000', va: 'middle'}, '差し込んだ行も同じ書式');
  // 手で入れた行：日付の値・種別が空なら同じ行に書く。種別が違う行には書かない（新しい行にする）
  gas.asUser(() => sheet.getRange(2, 1, 1, 3).setValues([[new gas.Date(Number(year), 9, 30), '', '全体の資料']]));
  g.mtgWriteIndex_('新FMT2', year + '/10/30', at('u-1030b'));
  assert.deepStrictEqual(plain(sheet.getRange(2, 3, 1, 3).getDisplayValues()[0]), ['全体の資料', 'u-1030', 'u-1030b'], '手で入れた値は残す');
  gas.asUser(() => sheet.getRange(2, 2).setValue('別の会議'));
  g.mtgWriteIndex_('新FMT2', year + '/10/30', at('u-1030c'));
  assert.deepStrictEqual(plain(sheet.getRange(2, 1, 2, 5).getDisplayValues()), [
    [year + '/10/30', '別の会議', '全体の資料', 'u-1030', 'u-1030b'],
    [year + '/10/30', 'RX Business Meeting', '', '', 'u-1030c']
  ]);
  // 前の版（古い会議日が上）で作ったシートは、次に書くときに新しい順に並べ直す（行ごと動かすので、手で入れた値もそのまま）
  const rows = () => plain(sheet.getRange(2, 1, sheet.getLastRow() - 1, 4).getDisplayValues()).map(r => [r[0], r[3]]);
  gas.asUser(() => sheet.getRange(2, 1, sheet.getLastRow() - 1, 6).sort({column: 1, ascending: true}));
  assert.deepStrictEqual(rows().map(r => r[0]), [year + '/10/16', day(meeting), year + '/10/30', year + '/10/30']);
  g.mtgWriteIndex_('新FMT', year + '/11/06', at('u-1106'));
  assert.deepStrictEqual(rows(), [[year + '/11/6', 'u-1106'], [year + '/10/30', 'u-1030'], [year + '/10/30', ''], [day(meeting), 'u-1023b'], [year + '/10/16', '']]);
  // order を 'asc' にすれば古い順（上が古い）
  gas.get('MTG_OPTIONS').index.order = 'asc';
  g.mtgWriteIndex_('新FMT', year + '/10/09', at('u-1009'));
  assert.deepStrictEqual(rows().map(r => r[0]), [year + '/10/9', year + '/10/16', day(meeting), year + '/10/30', year + '/10/30', year + '/11/6']);
  gas.get('MTG_OPTIONS').index.order = 'desc';
  assert.strictEqual(sheet.getLastColumn(), 6, '列は増やさない');
});

test('インデックス（列＝会議日の形。2026/11/19 から）：サブインダストリーの行 × 会議日の「会議資料」の列に書く。会議日の列が無ければ「会議資料」「宿題」の2列を日付の順の位置に足し、行が無ければ下に足す', () => {
  const {gas, g} = setup();
  const year = g.mtgParseDate_('1/1', new Date()).slice(0, 4);
  // 画像の形：1行目 日付（2列を結合）・2行目 会議名・3行目 見出し、4行目から A列にサブインダストリー
  const sheet = gas.addSheet('INDEX_会議資料', [
    ['日付', year + '/10/23', '', year + '/10/30', '', year + '/11/06', ''],
    ['会議名', 'RX Business Meeting', '', 'RX Service Meeting', '', 'RX Business Meeting', ''],
    ['サブインダストリー', '会議資料', '宿題', '会議資料', '宿題', '会議資料', '宿題'],
    ['全サブインダストリー', '20261023_全サブインダストリー.pdf', '', '', '', '', ''],
    ['新FMT', '20261023_新FMT.pdf', '①宿題A', '', '', '', '①宿題B'],
    ['新FMT2', '', '', '', '', '', '']
  ], {rows: 6, columns: 7});
  sheet.getRange('B1:C1').merge();
  sheet.getRange('F1:G1').merge();
  const before = plain(sheet.getRange(1, 1, 6, 7).getDisplayValues());
  const at = url => ({folder: {getUrl: () => 'folder', getName: () => 'folder'}, file: {getUrl: () => url, getName: () => url}});
  // 会議日の列があれば、その「会議資料」の列に書く（宿題・ほかのセルはそのまま）
  assert.ok(g.mtgWriteIndex_('新FMT', year + '/11/06', at('u-1106')).url);
  assert.ok(g.mtgWriteIndex_('全サブインダストリー', year + '/11/06', at('u-all')).url);
  const now = plain(sheet.getRange(1, 1, 6, 7).getDisplayValues());
  assert.strictEqual(now[4][5], 'u-1106');
  assert.strictEqual(now[3][5], 'u-all', '統合版は「全サブインダストリー」の行');
  assert.strictEqual(sheet.getRange(5, 6).getRichTextValues()[0][0].getLinkUrl(), 'u-1106');
  now[4][5] = before[4][5];
  now[3][5] = before[3][5];
  assert.deepStrictEqual(now, before, 'ほかのセルは変えない（列・行も足さない）');
  assert.strictEqual(sheet.getLastColumn(), 7);
  // RX Service Meeting の資料は、その会議日の列（同じ日付でも会議名の違う列には書かない）
  assert.ok(g.mtgWriteIndex_('全サブインダストリー', year + '/10/30', at('u-svc'), 'RX Service Meeting').url);
  assert.strictEqual(sheet.getRange(4, 4).getDisplayValue(), 'u-svc');
  // 会議日の列が無ければ、日付の順の位置（10/30 と 11/06 の間）に2列を足す。日付・会議名は2列を結合、見出しは会議資料・宿題
  assert.ok(g.mtgWriteIndex_('新FMT2', year + '/11/03', at('u-1103')).url);
  assert.deepStrictEqual(plain(sheet.getRange(1, 6, 3, 2).getDisplayValues()), [
    [year + '/11/03', ''], ['RX Business Meeting', ''], ['会議資料', '宿題']]);
  assert.ok(sheet.merges.indexOf('F1:G1') >= 0 && sheet.merges.indexOf('F2:G2') >= 0, '日付・会議名のセルを結合');
  assert.strictEqual(sheet.getRange(6, 6).getDisplayValue(), 'u-1103');
  assert.deepStrictEqual(plain(sheet.getRange(1, 8, 1, 1).getDisplayValues())[0][0], year + '/11/06', 'あとの会議日の列は右へずれる');
  assert.strictEqual(sheet.getRange(5, 9).getDisplayValue(), '①宿題B', '宿題もそのまま');
  // いちばん新しい会議日なら右端に足す
  g.mtgWriteIndex_('新FMT', year + '/11/20', at('u-1120'));
  assert.deepStrictEqual(plain(sheet.getRange(1, 10, 3, 2).getDisplayValues()), [[year + '/11/20', ''], ['RX Business Meeting', ''], ['会議資料', '宿題']]);
  assert.strictEqual(sheet.getRange(5, 10).getDisplayValue(), 'u-1120');
  // サブインダストリーの行が無ければ下に足す
  g.mtgWriteIndex_('専門店', year + '/11/20', at('u-x'));
  assert.deepStrictEqual(plain(sheet.getRange(7, 1, 1, 1).getDisplayValues())[0][0], '専門店');
  assert.strictEqual(sheet.getRange(7, 10).getDisplayValue(), 'u-x');
  g.mtgWriteIndex_('専門店', year + '/11/03', at('u-y'));
  assert.deepStrictEqual([sheet.getLastRow(), sheet.getRange(7, 6).getDisplayValue()], [7, 'u-y'], '足した行は次から同じ行に書く（行を増やさない）');
  assert.ok(gas.writes.filter(w => w.sheet === 'INDEX_会議資料').every(w => w.locked), '書き込みはロックの中');
  // 資料を作る画面の会議日（控えをシートから作り直す）：会議日の列ごと、「会議資料」に何かあれば資料あり
  g.refreshMeetingIndexCache();
  assert.deepStrictEqual(plain(g.mtgIndexMeetings_('RX Business Meeting')), [
    {date: year + '/10/23', filled: true}, {date: year + '/11/03', filled: true}, {date: year + '/11/06', filled: true}, {date: year + '/11/20', filled: true}]);
  assert.deepStrictEqual(plain(g.mtgIndexMeetings_('RX Service Meeting')), [{date: year + '/10/30', filled: true}]);
  // 前回の宿題事項（報告案件版）は、同じシートの「宿題」の列から読む
  assert.strictEqual(g.mtgHomeworkOf_(gas.ss, '新FMT', year + '/11/10').date, year + '/11/06');
});

test('インデックス（列＝会議日の形）：シートが無ければ列＝会議日の形で作り（A列に見出しとサブインダストリー）、資料を書くときに会議日の2列を足す', () => {
  const {gas, g} = setup();
  gas.get('MTG_OPTIONS').index.newLayout = 'matrix';
  const year = g.mtgParseDate_('1/1', new Date()).slice(0, 4);
  const at = url => ({folder: {getUrl: () => 'folder', getName: () => 'folder'}, file: {getUrl: () => url, getName: () => url}});
  assert.ok(g.mtgWriteIndex_('新FMT', year + '/11/20', at('u-1120')).url);
  const sheet = gas.ss.getSheetByName('INDEX_会議資料');
  assert.deepStrictEqual(plain(sheet.getRange(1, 1, 6, 3).getDisplayValues()), [
    ['日付', year + '/11/20', ''], ['会議名', 'RX Business Meeting', ''], ['サブインダストリー', '会議資料', '宿題'],
    ['全サブインダストリー', '', ''], ['新FMT', 'u-1120', ''], ['新FMT2', '', '']]);
  assert.deepStrictEqual([sheet.getFrozenRows(), sheet.getFrozenColumns()], [3, 1]);
  assert.ok(sheet.merges.indexOf('B1:C1') >= 0 && sheet.merges.indexOf('B2:C2') >= 0);
  assert.deepStrictEqual([sheet.widths[2], sheet.widths[3]], [138, 300], '会議資料・宿題の列の幅');
  // 次の会議日は、前の会議日の列の書式・幅に合わせて右に足す
  g.mtgWriteIndex_('新FMT2', year + '/11/27', at('u-1127'));
  assert.deepStrictEqual(plain(sheet.getRange(1, 4, 3, 2).getDisplayValues()), [[year + '/11/27', ''], ['RX Business Meeting', ''], ['会議資料', '宿題']]);
  assert.strictEqual(sheet.getRange(6, 4).getDisplayValue(), 'u-1127');
  // 会議日の控えを読み直したときの知らせは、会議日の数
  g.refreshMeetingIndexCache();
  assert.match(gas.toasts ? gas.toasts[gas.toasts.length - 1].message || '' : '会議日（2件）', /会議日（2件）/);
});

test('インデックス（列＝会議日の形）：チャットの通知（事前資料のご案内など）の会議日は、空欄なら列＝会議日の形のシートの次の RX Business Meeting', () => {
  const {gas, g} = setup();
  const now = new Date();
  const ymd = days => g.Utilities.formatDate(new Date(now.getTime() + days * 86400000), 'Asia/Tokyo', 'yyyy/MM/dd');
  gas.addSheet('INDEX_会議資料', [
    ['日付', ymd(-7), '', ymd(3), '', ymd(10), ''],
    ['会議名', 'RX Business Meeting', '', 'RX Service Meeting', '', 'RX Business Meeting', ''],
    ['サブインダストリー', '会議資料', '宿題', '会議資料', '宿題', '会議資料', '宿題'],
    ['新FMT', '', '', '', '', '', '']
  ], {rows: 4, columns: 7});
  g.refreshMeetingIndexCache();
  gas.promptAnswers = [''];
  const meeting = plain(g.mtgSubChatMeeting_(g.SpreadsheetApp.getUi(), '事前資料のご案内'));
  assert.strictEqual(meeting.date, ymd(10), 'RX Service Meeting の列・過去の列は選ばない');
});

test('インデックス（列＝会議日の形）：カレンダーから読んだ会議日は、会議日の2列（会議資料・宿題）を足す（ある列はそのまま）', () => {
  const {gas, g} = setup();
  const year = g.mtgParseDate_('1/1', new Date()).slice(0, 4);
  const sheet = gas.addSheet('INDEX_会議資料', [
    ['日付', year + '/10/23', ''],
    ['会議名', 'RX Business Meeting', ''],
    ['サブインダストリー', '会議資料', '宿題'],
    ['全サブインダストリー', '', ''],
    ['新FMT', '', '']
  ], {rows: 5, columns: 3});
  const result = g.mtgIndexEnsureRows_([{date: year + '/10/23', kind: 'RX Business Meeting'}, {date: year + '/10/30', kind: 'RX Service Meeting'},
    {date: year + '/11/06', kind: 'RX Business Meeting'}]);
  assert.deepStrictEqual([result.added, result.existing], [2, 1]);
  assert.deepStrictEqual(plain(sheet.getRange(1, 1, 3, 7).getDisplayValues()), [
    ['日付', year + '/10/23', '', year + '/10/30', '', year + '/11/06', ''],
    ['会議名', 'RX Business Meeting', '', 'RX Service Meeting', '', 'RX Business Meeting', ''],
    ['サブインダストリー', '会議資料', '宿題', '会議資料', '宿題', '会議資料', '宿題']]);
  assert.strictEqual(sheet.getLastRow(), 5, '行は足さない');
  // カレンダーから読み込むときの知らせ：会議日の列（会議資料・宿題）を足した数
  const now = new Date();
  gas.calendarEvents = [{title: 'RX Business Meeting', start: new Date(now.getTime() + 7 * 86400000), end: new Date(now.getTime() + 7 * 86400000)}];
  g.importMeetingSchedules();
  assert.match(gas.alerts[gas.alerts.length - 1].message, /「INDEX_会議資料」に、会議日の列（会議資料・宿題）を 1日分足しました（すでにある 0日分はそのまま）：/);
});

test('インデックス：前の形式（行＝サブインダストリー）のシートには書かずに知らせ、rebuildBusinessMtgIndex() で会議のフォルダの資料から今の形式に作り直す', () => {
  const {gas, g} = setup({edits: false});
  const year = g.mtgParseDate_('10/23', new Date()).slice(0, 4);
  const old = gas.addSheet('INDEX_会議資料', [['サブインダストリー', year + '/10/23'], ['新FMT', '前のチップ']], {rows: 2, columns: 2});
  const at = {folder: {getUrl: () => 'f', getName: () => 'f'}, file: {getUrl: () => 'u', getName: () => 'u'}};
  const r = g.mtgWriteIndex_('新FMT', year + '/10/23', at);
  assert.match(r.error, /「INDEX_会議資料」シートに書き込めませんでした（A列に「日付」「会議名」「サブインダストリー」の見出し（列＝会議日の形）も、1行目に「日付」の見出し（行＝会議日の形）もありません）。見出しを直すか、エディタで rebuildBusinessMtgIndex\(\) を実行すると、シートを作り直します（中身を消します）。/);
  assert.strictEqual(old.getRange(2, 2).getValue(), '前のチップ', '前の形式のシートは書き換えない');

  // 会議のフォルダ（全サブインダストリー共通の格納先の中）：新FMT は 10/16・10/23（10/30 は資料なし）、新FMT2 は資料なし
  gas.get('MTG_OPTIONS').meetingFolder = 'https://drive.google.com/drive/folders/SubIndustryFolder0001';
  gas.driveFolders.push({id: 'm1023', name: year.slice(2) + '1023_第2回会議', parent: 'SubIndustryFolder0001'},
    {id: 'm1016', name: year.slice(2) + '1016_第1回会議', parent: 'SubIndustryFolder0001'},
    {id: 'm1030', name: year.slice(2) + '1030_第3回会議', parent: 'SubIndustryFolder0001'},
    {id: 'other', name: '資料置き場', parent: 'SubIndustryFolder0001'});
  const pdf = (folder, date) => gas.driveFiles.push({id: 'pdf-' + folder, folder, name: date + '_新FMT_RX Business Meeting用資料.pdf', blob: {}});
  pdf('m1023', year + '1023');
  pdf('m1016', year + '1016');
  gas.driveFiles.push({id: 'draft', folder: 'm1030', name: year + '1030_新FMT_RX Business Meeting用資料_試作.pdf', blob: {}});

  gas.confirmAnswer = 'NO';
  g.rebuildBusinessMtgIndex();
  assert.match(gas.alerts[0].message, /今のシートは見出しが読めない（前の形式など）ので、中身を消して、行＝会議日・列＝サブインダストリーの形式で作り直します。/);
  assert.strictEqual(old.getRange(2, 2).getValue(), '前のチップ', '「いいえ」なら何もしない');

  gas.confirmAnswer = 'YES';
  g.rebuildBusinessMtgIndex();
  const sheet = gas.ss.getSheetByName('INDEX_会議資料');
  assert.deepStrictEqual(plain(sheet.getRange(1, 1, 3, 5).getDisplayValues()), [
    ['日付', '会議名', '全サブインダストリー', '新FMT', '新FMT2'],
    [year + '/10/23', 'RX Business Meeting', '', year + '1023_新FMT_RX Business Meeting用資料.pdf', ''],
    [year + '/10/16', 'RX Business Meeting', '', year + '1016_新FMT_RX Business Meeting用資料.pdf', '']
  ]);
  assert.strictEqual(sheet.getLastRow(), 3, '試作の資料・会議日でないフォルダは書かない');
  assert.ok(gas.writes.filter(w => w.sheet === 'INDEX_会議資料').every(w => w.locked), '書き込みはロックの中');
  const done = gas.alerts[gas.alerts.length - 1].message;
  assert.match(done, /「INDEX_会議資料」シートに、資料のファイルを 2件書きました。/);
  assert.match(done, new RegExp('・新FMT：2件（' + year + '/10/16・' + year + '/10/23）\n・新FMT2：資料なし'));

  // 今の形式なら消さずに書き直す（何度実行してもよい）
  gas.asUser(() => sheet.getRange(2, 3).setValue('全体の資料'));
  g.rebuildBusinessMtgIndex();
  assert.strictEqual(gas.alerts[gas.alerts.length - 2].message.indexOf('前の形式'), -1);
  assert.deepStrictEqual([sheet.getLastRow(), sheet.getRange(2, 3).getValue()], [3, '全体の資料']);
  assert.deepStrictEqual(['2026/10/23', '20261023', '261023_第5回会議', '261023第5回', '261332_第5回'].map(g.mtgMeetingOfFolder_), ['', '', '2026/10/23', '', '']);
});

test('インデックス：Sheets API（拡張サービス）があれば、PDF をスマートチップ（リッチリンク）で書く。書けなければリンクにする', () => {
  const {gas, g} = setup();
  const calls = [];
  g.Sheets = {Spreadsheets: {batchUpdate: (resource, id) => { calls.push({resource, id}); return {}; }}};
  const meeting = g.mtgParseDate_('10/23', new Date());
  meetingFolders(gas, [yymmdd(meeting) + '_第5回会議']);
  gas.promptAnswers = ['1', '10/23'];
  g.createBusinessMtgSummaries();
  const sheet = gas.ss.getSheetByName('INDEX_会議資料');
  const pdf = gas.driveFiles.find(f => f.folder === 'meeting-folder-0');
  assert.strictEqual(calls.length, 1);
  assert.strictEqual(calls[0].id, gas.ss.getId());
  assert.deepStrictEqual(plain(calls[0].resource), {requests: [{updateCells: {
    start: {sheetId: sheet.getSheetId(), rowIndex: 1, columnIndex: 3},
    rows: [{values: [{userEnteredValue: {stringValue: '@'}, chipRuns: [{startIndex: 0, chip: {richLinkProperties: {uri: 'https://drive.google.com/file/d/' + pdf.id + '/view'}}}],
      userEnteredFormat: {textFormat: {underline: false, foregroundColorStyle: {rgbColor: {red: 0, green: 0, blue: 0}}}}}]}],
    fields: 'userEnteredValue,chipRuns,textFormatRuns,userEnteredFormat.textFormat.underline,userEnteredFormat.textFormat.foregroundColorStyle'
  }}]});
  assert.doesNotMatch(gas.alerts[gas.alerts.length - 1].message, /スマートチップにできなかった/);

  g.Sheets = {Spreadsheets: {batchUpdate: () => { throw new Error('Invalid requests[0].updateCells'); }}};
  const r = g.mtgWriteIndex_('新FMT2', meeting, {folder: {getUrl: () => 'f', getName: () => 'f'}, file: {getUrl: () => 'https://drive.google.com/file/d/X/view', getName: () => 'X.pdf'}});
  assert.strictEqual(r.chip, false);
  assert.strictEqual(sheet.getRange(2, 5).getRichTextValues()[0][0].getLinkUrl(), 'https://drive.google.com/file/d/X/view', '書けなければファイル名のリンク');
  assert.deepStrictEqual(plain(sheet.getRange(2, 5).getRichTextValues()[0][0].styleAt(0)), {color: '#000000', underline: false}, '黒・下線なし');
  assert.ok(gas.logs.some(l => l.level === 'warn' && /チップを書けなかった/.test(l.line)));
});

test('インデックス：書けないとき（ほかの処理が実行中など）は格納は済ませて知らせ、storeBusinessMtgSummaries() で書き直す', () => {
  const {gas, g} = setup();
  const meeting = g.mtgParseDate_('10/23', new Date());
  meetingFolders(gas, [yymmdd(meeting) + '_第5回会議']);
  gas.lockBusy = 'document';   // 差分追跡などがドキュメントロックを持っている
  gas.promptAnswers = ['1', '10/23'];
  g.createBusinessMtgSummaries();
  gas.lockBusy = false;
  const done = gas.alerts[gas.alerts.length - 1].message;
  assert.match(done, /会議のフォルダ「\d{6}_第5回会議」に格納しました/);
  assert.match(done, /※ 「INDEX_会議資料」シートに書き込めませんでした（ほかの処理が実行中）。storeBusinessMtgSummaries\(\) を実行すると書き直します。/);
  assert.strictEqual(gas.ss.getSheetByName('INDEX_会議資料'), null);

  gas.promptAnswers = ['1', '10/23'];
  g.storeBusinessMtgSummaries();
  assert.match(gas.alerts[gas.alerts.length - 1].message, /「INDEX_会議資料」シートに書きました：https:\/\/docs\.google\.com\/spreadsheets\//);
  assert.match(gas.ss.getSheetByName('INDEX_会議資料').getRange(2, 4).getDisplayValue(), /_新FMT_RX Business Meeting用資料\.pdf$/);
});

test('時点コピー：copyFolderId を設定すれば、そのフォルダに保存する（開けなければ止める）', () => {
  const {gas, g} = setup({edits: false});
  gas.get('MTG_OPTIONS').copyFolderId = 'https://drive.google.com/drive/folders/CopyFolder000001';
  g.mtgSaveCopy_(gas.ss, new Date(), '');
  assert.deepStrictEqual(plain(gas.driveCopies.map(c => c.folder)), ['CopyFolder000001']);
  assert.strictEqual(gas.driveFolders.length, 0, 'フォルダは作らない');
  gas.missingFolders = ['CopyFolder000001'];
  assert.throws(() => g.mtgSaveCopy_(gas.ss, new Date(), ''), /時点コピーの保存先のフォルダ（ID：CopyFolder000001）を開けません/);
});

/* ---------------- 時点コピー ---------------- */

test('mtgSaveCopy_：スプレッドシート全体（すべてのシート・数式・書式）を、実行日時のタイトルの別のスプレッドシートにコピーする（保存先は会議サマリのフォルダの中のフォルダ）', () => {
  const {gas, g, sheet} = setup({edits: false});
  sheet.getRange(7, COL.stamp).setNumberFormat('yyyy/MM/dd HH:mm');
  const now = new Date(Date.UTC(2026, 9, 16, 9, 30));   // 日本時間 2026/10/16 18:30
  const copy = g.mtgSaveCopy_(gas.ss, now, g.mtgCopyNote_('meeting', '2026/10/23'));
  assert.strictEqual(copy.title, '時点コピー_2026-10-16 18:30（資料作成時・会議日 2026-10-23）');
  const book = gas.created.find(b => b.getId() === copy.id);
  assert.deepStrictEqual([book.getName(), copy.url], [copy.title, 'https://docs.google.com/spreadsheets/d/' + copy.id + '/edit']);
  assert.deepStrictEqual(plain(book.getSheets().map(t => t.getName())), plain(gas.ss.getSheets().map(t => t.getName())), 'すべてのシート（変更の記録なども）');
  const target = book.getSheetByName('新FMT');
  const rows = sheet.getLastRow();
  const cols = sheet.getLastColumn();
  assert.deepStrictEqual(plain(target.getRange(1, 1, rows, cols).getDisplayValues()), plain(sheet.getRange(1, 1, rows, cols).getDisplayValues()),
    '同じ位置に、同じ表示の値');
  assert.ok(target.getRange(7, COL.stamp).getValue() instanceof gas.Date, '日付は日付のまま');
  assert.deepStrictEqual(plain(gas.driveFolders), [{id: 'folder-1', name: '時点コピー', parent: gas.get('MTG_OPTIONS').folderId}], '会議サマリのフォルダの中のフォルダ');
  assert.deepStrictEqual(plain(gas.driveCopies.map(c => [c.from, c.name, c.folder])), [[gas.ss.getId(), copy.title, 'folder-1']], 'Drive のファイルのコピー');
  // コピーのあとで元のシートを変えても、コピーは変わらない
  gas.asUser(() => sheet.getRange(3, COL.status).setValue('受注'));
  assert.notStrictEqual(target.getRange(3, COL.status).getValue(), '受注');
  g.mtgSaveCopy_(gas.ss, now, '');
  assert.strictEqual(gas.driveFolders.length, 1, '2回目からは同じフォルダ');
  assert.deepStrictEqual(gas.writes.filter(w => w.ss === gas.ss.getId() && w.sheet !== '新FMT'), [], '元のスプレッドシートには書き込まない');
});

test('前回からの変化を時点コピーと比べる：差分追跡を通らなかった変更（止まっていた間など）も出し、記録の無い変更として数える', () => {
  const {gas, g, sheet} = setup({edits: false});
  const copy = g.mtgSaveCopy_(gas.ss, new Date(), '');
  g.recordDiffEdit(gas.edit(sheet, 'J3', '10/10 提案書を提出'));   // A社：活動状況（記録あり）
  // ここからは差分追跡を通らない変更（止まっていた間の変更の代わり）
  gas.asUser(() => {
    sheet.getRange(7, COL.status).setValue('受注見込み');        // E社：提案中 → 受注見込み（前進）
    sheet.getRange(5, COL.status).setValue('失注');              // C社：失注
    sheet.getRange(4, COL.issue).setValue('請求の確認');          // B社：ほかの項目だけ
    sheet.deleteRow(8);                                        // F社：削除
    sheet.getRange(8, COL.customer, 1, 3).setValues([['G社', '新規案件', '初回訪問']]);   // G社：新規
  });
  const opened = g.mtgOpenCopy_({id: copy.id, sheet: '新FMT'}, '新FMT');
  assert.strictEqual(opened.title, copy.title);
  const s = summarize(g, '新FMT', {copy: opened});
  const byLabel = {};
  s.changes.forEach(c => { byLabel[label(c)] = c; });
  assert.deepStrictEqual(Object.keys(byLabel).sort().map(k => [k, byLabel[k].category]), [
    ['A社／アプリ刷新', 'activity'], ['B社／EC立ち上げ', 'updated'], ['C社／店舗什器', 'lost'], ['E社／販促DX', 'forward'],
    ['F社／ブランド刷新', 'removed'], ['G社／新規案件', 'new']]);
  assert.deepStrictEqual(plain(byLabel['B社／EC立ち上げ'].columns), ['活動における課題'], '更新項目はコピーと違う列');
  assert.deepStrictEqual([byLabel['F社／ブランド刷新'].statusFrom, byLabel['F社／ブランド刷新'].amount], ['提案中', 10], '削除した案件はコピーの値');
  assert.strictEqual(s.unlogged, 5, 'A社のほかは変更の記録が無い');
  assert.ok(byLabel['A社／アプリ刷新'].logged);
  assert.strictEqual(s.gaps.changes, undefined);
  assert.deepStrictEqual(plain(s.copy), {title: copy.title, url: opened.url});
  assert.match(g.mtgAppendixChanges_(s)[0].lead, /うち 5件は変更の記録が無い（前回の時点コピーとの比較で検出）。/);
  assert.match(JSON.stringify(g.mtgCoverSlide_(s).elements), /出典：「新FMT」シート・前回の時点コピーおよび変更履歴/);
  // 期待値の増減もコピーの値から：C社（5）が失注、F社（3）が削除、G社は期待値なし。B社（受注 50）は前回も今も含む（失注だけを除く）
  assert.strictEqual(s.bridge.start, 10 + 50 + 5 + 40 + 3);
  assert.strictEqual(s.bridge.end, 10 + 50 + 40);
});

test('時点コピーと比べるとき：得意先・案件名を書き換えた案件は、変更の記録で前の名前とつなげる（新規・削除にしない）。値が戻っていれば変化なし', () => {
  const {gas, g, sheet} = setup({edits: false});
  const copy = g.mtgSaveCopy_(gas.ss, new Date(), '');
  g.recordDiffEdit(gas.edit(sheet, 'E3', 'アプリ刷新（第2期）'));
  g.recordDiffEdit(gas.edit(sheet, 'J5', '一時的な変更'));
  g.recordDiffEdit(gas.edit(sheet, 'J5', '見積提出'));   // 元に戻した
  const s = summarize(g, '新FMT', {copy: g.mtgOpenCopy_({id: copy.id, sheet: '新FMT'}, '新FMT')});
  assert.deepStrictEqual(plain(s.changes.map(c => [label(c), c.category, c.columns.join('・')])),
    [['A社／アプリ刷新（第2期）', 'updated', '案件名']]);
});

test('前回の時点コピーを開けないときは、変更の記録から出して知らせる。試作はコピーを保存せず、基準は保存する', () => {
  const {gas, g, sheet} = setup();
  gas.promptAnswers = ['1', '10/23'];
  g.previewBusinessMtgSummaries();
  assert.strictEqual(gas.created.length, 0, '試作はコピーを保存しない');
  gas.promptAnswers = ['1', '10/23'];
  g.createBusinessMtgSummaries();
  assert.strictEqual(gas.created.length, 1);
  const props = g.PropertiesService.getDocumentProperties();
  assert.deepStrictEqual(plain(JSON.parse(props.getProperty('MTG_MEETINGS_新FMT'))[0].copy), {id: gas.created[0].getId(), sheet: '新FMT'});
  assert.match(gas.alerts[gas.alerts.length - 1].message, /スプレッドシート全体を「時点コピー_.*（資料作成時・会議日 \d{4}-10-23）」にコピーしました（次の会議の資料はこれと比べます）：https:\/\/docs\.google\.com\/spreadsheets\/d\/copy-\d+\/edit/);

  g.recordDiffEdit(gas.edit(sheet, 'F7', '受注見込み'));
  gas.unopenable = [gas.created[0].getId()];
  gas.promptAnswers = ['1', '10/30'];
  g.previewBusinessMtgSummaries();
  const done = gas.alerts[gas.alerts.length - 1].message;
  assert.match(done, /前回の「時点コピー」を開けないため、前回からの変化は変更の記録から出しました/);
  assert.match(done, /（変化のある案件 1・/, '変更の記録から出す');

  gas.promptAnswers = ['1'];
  g.setBusinessMtgBaseline();
  assert.match(gas.created[gas.created.length - 1].getName(), /^時点コピー_\d{4}-\d{2}-\d{2} \d{2}:\d{2}（基準）$/);
  const base = JSON.parse(props.getProperty('MTG_MEETINGS_新FMT')).find(m => m.baseline);
  assert.deepStrictEqual(plain(base.copy), {id: gas.created[gas.created.length - 1].getId(), sheet: '新FMT'});
});

/* ---------------- 作る・保存する ---------------- */

test('createBusinessMtgSummaries：シートと会議日を聞き、シートごとに Google スライド（16:9）と PDF を保存する。会議日を記録し、次の会議は今以降の変化を出す', () => {
  const {gas, g, sheet} = setup();
  gas.get('MTG_OPTIONS').keepSlides = true;   // Google スライドも残す設定で確かめる
  gas.get('MTG_OPTIONS').folderId = '';   // 保存先を決めていないとき：スプレッドシートと同じフォルダの中に作る
  const meeting = g.mtgParseDate_('10/23', new Date());
  const file = meeting.replace(/\//g, '');   // ファイル名の会議日（yyyyMMdd）
  gas.get('MTG_OPTIONS').batchRequests = 500;   // まとめて送る数を小さくして、分けて送るところも確かめる
  // 画面の作るシートの候補（初めはすべて選ぶ）と、前回の資料
  assert.deepStrictEqual(plain(g.getMeetingRunData('business', true).sheets),
    [{name: '新FMT', checked: true, note: '前回の資料なし'}, {name: '新FMT2', checked: true, note: '前回の資料なし'}]);
  gas.promptAnswers = ['', '10/23'];   // 空欄 → すべてのシート
  g.createBusinessMtgSummaries();
  assert.match(gas.alerts[gas.alerts.length - 2].message, /対象期間\n・新FMT：直近14日間（前回の会議が無い）\n・新FMT2：直近14日間（前回の会議が無い）/);
  assert.deepStrictEqual(gas.decks.map(d => [d.title, d.pageSize.width.magnitude, d.pageSize.height.magnitude]),
    [[file + '_新FMT_RX Business Meeting用資料', 720, 405], [file + '_新FMT2_RX Business Meeting用資料', 720, 405]], 'サブインダストリー（シート）ごとに1つ（統合版を使わない設定のとき）');
  const requests = gas.decks[0].requests;
  assert.strictEqual(requests.filter(r => r.createSlide).length, 12, '表紙・本編6枚・扉・Appendix ①・②・③（責任者別・一覧）（停滞が無くても ② を出す）');
  const inserted = deck => deck.requests.filter(r => r.insertText).map(r => r.insertText.text).join('\n');
  assert.match(inserted(gas.decks[1]), /^新FMT2\nRX Business Meeting　事前資料\n/);
  assert.match(inserted(gas.decks[1]), /\nサマリー\n/);
  assert.match(inserted(gas.decks[1]), /\n新FMT2（10\/23 会議資料）　金額の単位：百万円\n/);
  assert.deepStrictEqual(requests.filter(r => r.deleteObject).map(r => r.deleteObject.objectId), ['p'], '作ったときの白紙のスライドを消す');
  const batches = gas.decks[0].batches;
  assert.ok(batches.length >= 2 && batches.length < 8, '何枚かずつまとめて送る（' + batches.length + '回）');
  assert.ok(requests.findIndex(r => r.deleteObject) < batches[0], '白紙のスライドは1回目で消す');
  assert.deepStrictEqual(plain(gas.driveFolders), [{id: 'folder-1', name: '会議サマリ', parent: 'parent-of-spreadsheet-id'},
    {id: 'folder-2', name: '時点コピー', parent: 'folder-1'}], 'スプレッドシートと同じフォルダの中に作る（時点コピーはその中のフォルダ）');
  assert.deepStrictEqual(gas.driveFiles.filter(f => f.blob.getContentType() !== 'application/vnd.google-apps.spreadsheet').map(f => [f.name, f.folder, f.blob.from, f.blob.getContentType()]), [
    [file + '_新FMT_RX Business Meeting用資料.pdf', 'folder-1', 'deck-1', 'application/pdf'],
    [file + '_新FMT2_RX Business Meeting用資料.pdf', 'folder-1', 'deck-2', 'application/pdf']
  ]);
  assert.deepStrictEqual(plain(gas.moved), [{id: 'deck-1', folder: 'folder-1'}, {id: 'deck-2', folder: 'folder-1'}], 'スライドも同じフォルダに残す');
  assert.deepStrictEqual(plain(gas.driveCopies.filter(c => c.from === gas.ss.getId()).map(c => c.folder)), ['folder-2'], '時点コピーは、その中のフォルダ');
  // ひな形が無いので、表紙（1枚目）と扉（8枚目）の背景を、緑のグラデーションと RX の画像にする（PDF にする前に保存する）
  assert.deepStrictEqual(gas.slideBackgrounds.map(b => [b.deck, b.page, b.blob.getContentType(), b.blob.getName()]), [
    ['deck-1', 'mtg_p1', 'image/png', 'meeting-cover.png'], ['deck-1', 'mtg_p8', 'image/png', 'meeting-divider.png'],
    ['deck-2', 'mtg_p1', 'image/png', 'meeting-cover.png'], ['deck-2', 'mtg_p8', 'image/png', 'meeting-divider.png']], '表紙は緑、扉はグレーの絵柄');
  assert.deepStrictEqual(gas.slideBackgrounds[0].blob.getBytes().slice(0, 4), [-119, 80, 78, 71], 'PNG（バイトは -128〜127 で渡す）');
  assert.deepStrictEqual(gas.decks.map(d => d.savedAndClosed), [1, 1]);
  assert.deepStrictEqual(gas.trashed, []);
  assert.deepStrictEqual(gas.writes.filter(w => w.ss === gas.ss.getId()), [], 'スプレッドシートには書き込まない');
  // 本番は、作る前に会議日（曜日）・シートごとの対象期間を出して確かめる（配布したあとは作り直さない）
  const confirm = gas.alerts.find(a => /本番の資料を作り、会議日を記録します。/.test(a.message)).message;
  assert.match(confirm, /会議日：\d{4}年10月23日（[日月火水木金土]）/);
  assert.match(confirm, /・新FMT：直近14日間（前回の会議が無い）\n・新FMT2：直近14日間（前回の会議が無い）/);
  assert.match(confirm, /配布したあとは作り直さないでください。/);
  assert.doesNotMatch(confirm, /作成済み/);
  const done = gas.alerts[gas.alerts.length - 1].message;
  assert.match(done, /「新FMT」：\d{4}1023_新FMT_RX Business Meeting用資料\.pdf（変化のある案件 4・停滞 0・確認事項 3）\n　https:\/\/drive\.google\.com\/file\/d\/file-1\/view/,
    '配る PDF の URL を出す');
  assert.doesNotMatch(done, /「全サブインダストリー」：/, '統合版は作らない');
  assert.match(done, /保存先：https:\/\/drive\.google\.com\/drive\/folders\/folder-1/);
  assert.match(done, /会議日（\d{4}\/10\/23）を記録しました。/);
  const props = g.PropertiesService.getDocumentProperties();
  const saved = JSON.parse(props.getProperty('MTG_MEETINGS_新FMT'));
  assert.deepStrictEqual(saved.map(m => m.date), [meeting]);
  assert.ok(Math.abs(saved[0].cutoff - Date.now()) < 60000);

  // 次の会議：前回（10/23 の資料を作った時）以降の変化だけ。フォルダは同じものを使う
  g.recordDiffEdit(gas.edit(sheet, 'F7', '受注見込み'));   // E社：前進
  const next = g.mtgParseDate_('10/30', new Date());
  assert.strictEqual(g.getMeetingRunData('business', true).sheets[0].note, '前回の資料 ' + g.mtgShortDate_(meeting));
  gas.promptAnswers = ['1', '10/30'];
  g.createBusinessMtgSummaries();
  assert.match(gas.alerts[gas.alerts.length - 2].message, /・新FMT：前回会議（10\/23）の資料作成時（\d{1,2}\/\d{1,2} \d{2}:\d{2}）以降/);
  assert.strictEqual(gas.driveFolders.length, 2);
  assert.match(gas.alerts[gas.alerts.length - 1].message, /前回からの変化は「時点コピー_\d{4}-\d{2}-\d{2} \d{2}:\d{2}（資料作成時・会議日 \d{4}-10-23）」と比べました。/);
  assert.match(gas.alerts[gas.alerts.length - 1].message, /「新FMT」：.*（変化のある案件 1・停滞 0・確認事項 2）/);
  assert.deepStrictEqual(gas.driveFiles.slice(2).filter(f => /\.pdf$/.test(f.name)).map(f => f.name.replace(/^\d{8}_/, '')), ['新FMT_RX Business Meeting用資料.pdf'], '選んだシートだけ作る');
  // 同じ会議日で作り直しても、前回（10/23）からの変化（作った日時だけ上書き）。作り直す前に、作成済みであることを知らせる
  const before = {deck: gas.decks[gas.decks.length - 1].id, pdf: gas.driveFiles.filter(f => /\.pdf$/.test(f.name)).pop().id};
  gas.promptAnswers = ['1', '10/30'];
  g.createBusinessMtgSummaries();
  assert.match(gas.alerts.filter(a => /本番の資料を作り/.test(a.message)).pop().message,
    /・新FMT：前回会議（10\/23）の資料作成時（\d{1,2}\/\d{1,2} \d{2}:\d{2}）以降（その時点のコピーと比べる）\n　※ この会議日の資料は \d{1,2}\/\d{1,2} \d{2}:\d{2} に作成済み。作り直すと、次の会議の起点が今になります。/);
  assert.match(gas.alerts[gas.alerts.length - 1].message, /（変化のある案件 1・/);
  assert.deepStrictEqual(gas.trashed.slice().sort(), [before.deck, before.pdf].sort(), '同じ名前の古い版（スライド・PDF）はゴミ箱に移す（古い版を配らないように）');
  assert.ok(gas.trashed.indexOf(gas.decks[gas.decks.length - 1].id) < 0 && gas.trashed.indexOf(gas.driveFiles[gas.driveFiles.length - 1].id) < 0, '新しい版は残す');
  assert.deepStrictEqual(JSON.parse(props.getProperty('MTG_MEETINGS_新FMT')).map(m => m.date), [meeting, next]);
  assert.deepStrictEqual(JSON.parse(props.getProperty('MTG_MEETINGS_新FMT2')).map(m => m.date), [meeting], '選ばなかったシートの会議日は記録しない');
});

test('Google スライドを残さない（keepSlides: false。今の設定）：PDF だけをフォルダに置き、スライドはフォルダに動かさずにゴミ箱へ', () => {
  const {gas, g} = setup();
  assert.strictEqual(gas.get('MTG_OPTIONS').keepSlides, false);
  gas.promptAnswers = ['1', '10/23'];
  g.createBusinessMtgSummaries();
  assert.deepStrictEqual(gas.decks.map(d => gas.trashed.indexOf(d.id) >= 0), [true], 'スライドはゴミ箱へ');
  assert.ok(!gas.moved.some(m => m.id === gas.decks[0].id), 'スライドはフォルダに動かさない');
  assert.strictEqual(gas.driveFiles.filter(f => /\.pdf$/.test(f.name) && gas.trashed.indexOf(f.id) < 0).length, 1, 'PDF は残す');
  assert.doesNotMatch(gas.alerts[gas.alerts.length - 1].message, /Google スライド（同じ名前）も保存しました/);
});

test('setMeetingTemplate・ひな形：登録した Google スライドをコピーして資料を作る（表紙は決まった文字の置き換え、扉はグレーの絵柄の背景に描く、ほかはページの大きさに合わせて拡大）', () => {
  const {gas, g} = setup();
  gas.get('MTG_OPTIONS').folderId = '';   // 保存先を決めていないとき：スプレッドシートと同じフォルダの中に作る
  const props = g.PropertiesService.getScriptProperties();
  const id = '1AbCdEfGhIjKlMnOpQrStUvWxYz0123456789';   // .pptx を変換した Google スライド
  gas.slideTemplates[id] = pptxTemplate();
  const pptx = '1xnBht3M2bJRMtD3ptzYp1glYyhfXnxJN';
  gas.files[pptx] = {mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation', name: '表紙.pptx', updated: 1000};
  gas.promptAnswers = ['ひな形'];
  assert.throws(() => g.setMeetingTemplate(), /「ひな形」から、ひな形のファイルの ID を読めません/);
  gas.files['1SheetFileIdAbCdEfGhIjKlMnOpQrStUv'] = {mimeType: 'application/vnd.google-apps.spreadsheet', name: '表'};
  gas.promptAnswers = ['https://docs.google.com/spreadsheets/d/1SheetFileIdAbCdEfGhIjKlMnOpQrStUv/edit'];
  assert.throws(() => g.setMeetingTemplate(), /ひな形（表）が Google スライドでも \.pptx でもありません/);
  // .pptx の変換に失敗したら、Google スライドとして保存する手順を案内する
  gas.fetchStatuses = [403];
  gas.fetchText = '{"error": "insufficient permissions"}';
  gas.promptAnswers = ['https://docs.google.com/presentation/d/' + pptx + '/edit?rtpof=true'];
  assert.throws(() => g.setMeetingTemplate(), /ひな形（表紙\.pptx）を Google スライドに変換できませんでした（403：.*）。ドライブで開いて「ファイル」→「Google スライドとして保存」/);
  assert.strictEqual(props.getProperty('MTG_TEMPLATE_URL'), null);

  // .pptx の URL（Google スライドで開いたときの ?rtpof=true つき）を、スクリプトのプロパティに入れる。Google スライドに変換して使う
  gas.fetchText = JSON.stringify({id});
  gas.promptAnswers = ['https://docs.google.com/presentation/d/' + pptx + '/edit?rtpof=true'];
  g.setMeetingTemplate();
  assert.strictEqual(props.getProperty('MTG_TEMPLATE_URL'), 'https://docs.google.com/presentation/d/' + pptx + '/edit?rtpof=true');
  const convert = gas.fetches[gas.fetches.length - 1];
  assert.strictEqual(convert.url, 'https://www.googleapis.com/drive/v3/files/' + pptx + '/copy?supportsAllDrives=true&fields=id');
  assert.deepStrictEqual([convert.params.method, convert.params.headers.Authorization, JSON.parse(convert.params.payload)],
    ['post', 'Bearer oauth-token', {name: '会議サマリのひな形（表紙.pptx から変換）', mimeType: 'application/vnd.google-apps.presentation', parents: ['folder-1']}]);
  assert.deepStrictEqual(JSON.parse(props.getProperty('MTG_TEMPLATE_CONVERTED')), {source: pptx, updated: 1000, id});
  assert.match(gas.alerts[gas.alerts.length - 1].message,
    /ひな形を登録しました（3枚。1枚目を表紙、2枚目を扉（Appendix）、3枚目をRX Service Meeting の表紙に使います。統合版の表紙も1枚目を使います）。[\s\S]*\.pptx を Google スライドに変換して使います/);
  const fetched = gas.fetches.length;

  gas.layoutPlaceholders = ['SLIDE_NUMBER', 'FOOTER'];   // ひな形の白紙のレイアウトにはページ番号・フッターの枠がある
  gas.promptAnswers = ['1', '10/23'];
  g.createBusinessMtgSummaries();
  assert.deepStrictEqual(gas.driveCopies.filter(cp => cp.from !== gas.ss.getId()).map(cp => [cp.from, cp.folder]), [[id, 'folder-1']], '変換したひな形を保存先のフォルダにコピーする');
  assert.strictEqual(gas.fetches.length, fetched, '.pptx を更新していなければ、変換し直さない');
  const deck = gas.decks.find(d => d.template === id);
  const r = plain(deck.requests);
  // 足したスライドのレイアウトの枠：スライド番号の枠（自動の番号。ページを足す・消すと振り直す）は残し、資料が描く文字のページ番号のほうを消す
  // （ページ番号が2つ出ないように。2026/11/25 から。前は枠を消していた）。フッターなどの枠は消す
  const added = ['mtg_p2', 'mtg_p3', 'mtg_p4', 'mtg_p5', 'mtg_p6', 'mtg_p7', 'mtg_p9', 'mtg_p10', 'mtg_p11', 'mtg_p12'];
  assert.deepStrictEqual(r.filter(q => q.deleteObject && /_ph\d$/.test(q.deleteObject.objectId)).map(q => q.deleteObject.objectId), added.map(p => p + '_ph1'));
  const pageTexts = r.filter(q => q.insertText && /^mtg_p\d+_\d+$/.test(q.insertText.objectId) && /^\d+$/.test(q.insertText.text));
  const removed = r.filter(q => q.deleteObject && /^mtg_p\d+_\d+$/.test(q.deleteObject.objectId)).map(q => q.deleteObject.objectId);
  assert.deepStrictEqual(removed, added.map(p => pageTexts.find(q => q.insertText.objectId.indexOf(p + '_') === 0).insertText.objectId), '文字のページ番号を消す');
  assert.ok(deck.slides.filter(sl => added.indexOf(sl.objectId) >= 0).every(sl => sl.pageElements.filter(el => el.shape && el.shape.placeholder)
    .map(el => el.shape.placeholder.type).join() === 'SLIDE_NUMBER'), 'スライド番号の枠だけ残る');
  // 残した枠は右下の角（中身の右端・出典の行の高さ）に動かす
  const moved = plain(g.mtgPlaceholderRequests_({slides: [{objectId: 'a', pageElements: [{objectId: 'a_ph0', size: {width: {magnitude: 2743200, unit: 'EMU'},
    height: {magnitude: 365125, unit: 'EMU'}}, shape: {placeholder: {type: 'SLIDE_NUMBER'}}}]}]}, ['a'], {a: 'a_9'}, 960 / 720));
  const S = gas.get('MTG_SLIDE');
  const t = moved.find(q => q.updatePageElementTransform).updatePageElementTransform;
  assert.strictEqual(t.objectId, 'a_ph0');
  assert.strictEqual(t.transform.translateX + 2743200, Math.round((S.x + S.w) * 960 / 720 * 12700), '右端は中身の右端');
  assert.ok(t.transform.translateY >= S.ruleY * 960 / 720 * 12700, '区切り線より下（中身に重ならない）');
  // 設定（layoutSlideNumber: false）で前のまま（枠を消して文字のページ番号）
  assert.strictEqual(plain(g.mtgPlaceholderRequests_({slides: [{objectId: 'a', pageElements: [{objectId: 'a_ph0', shape: {placeholder: {type: 'SLIDE_NUMBER'}}}]}]},
    ['a'], {a: 'a_9'})).filter(q => q.deleteObject).map(q => q.deleteObject.objectId).join(), 'a_9');
  gas.get('MTG_OPTIONS').layoutSlideNumber = false;
  assert.strictEqual(plain(g.mtgPlaceholderRequests_({slides: [{objectId: 'a', pageElements: [{objectId: 'a_ph0', shape: {placeholder: {type: 'SLIDE_NUMBER'}}}]}]},
    ['a'], {a: 'a_9'})).filter(q => q.deleteObject).map(q => q.deleteObject.objectId).join(), 'a_ph0');
  gas.get('MTG_OPTIONS').layoutSlideNumber = true;
  // スライド番号の枠が無いレイアウトなら、文字のページ番号のまま
  assert.strictEqual(plain(g.mtgPlaceholderRequests_({slides: [{objectId: 'a', pageElements: [{objectId: 'a_ph0', shape: {placeholder: {type: 'FOOTER'}}}]}]},
    ['a'], {a: 'a_9'})).filter(q => q.deleteObject).map(q => q.deleteObject.objectId).join(), 'a_ph0');
  assert.deepStrictEqual(r[0], {deleteObject: {objectId: 'g_combined'}}, '使わないページ（統合版の表紙）は消す');
  assert.deepStrictEqual(deck.batches[0], 1, '先に消して（複製して）から、ひな形のページを読み直す');
  assert.ok(!r.some(q => q.duplicateObject || q.replaceAllText), '1回ずつなので複製しない。同じ文字の枠が2つあるので replaceAllText は使わない');
  // 決まった文字は枠ごとに書き換える：見出し（40pt）→ サブインダストリー、その下（20pt）→ 会議の名前、日付、名前の欄は空
  const texts = page => r.filter(q => (q.insertText || q.deleteText) && (q.insertText || q.deleteText).objectId.indexOf(page + '_') === 0)
    .map(q => (q.insertText ? ['入れる', q.insertText.objectId.slice(page.length + 1), q.insertText.insertionIndex, q.insertText.text]
      : ['消す', q.deleteText.objectId.slice(page.length + 1), q.deleteText.textRange.type, q.deleteText.textRange.startIndex, q.deleteText.textRange.endIndex]));
  const date = r.find(q => q.insertText && q.insertText.objectId === 'g_cover_date').insertText.text;
  assert.match(date, /^\d{4}年10月23日（[日月火水木金土]）$/);
  assert.deepStrictEqual(texts('g_cover').filter(t => t[1] !== 'extra'), [
    ['入れる', 'title', 0, '新FMT'], ['消す', 'title', 'FIXED_RANGE', 4, 9],
    ['入れる', 'subtitle', 0, 'RX Business Meeting　事前資料'], ['消す', 'subtitle', 'FIXED_RANGE', 24, 29],
    ['入れる', 'date', 0, date], ['消す', 'date', 'FIXED_RANGE', date.length, date.length + '2026年 4月 17日'.length],
    ['消す', 'name', 'ALL', undefined, undefined]
  ], '新しい文字を先頭に入れてから元の文字を消す（元の書式を引き継ぐ）');
  // 扉：ひな形の2枚目（グレー）。見出しは「Appendix」、ほかの文字は消す。一覧はその上に描く
  assert.deepStrictEqual(texts('g_divider'), [['入れる', 'title', 0, 'Appendix'], ['消す', 'title', 'FIXED_RANGE', 8, 13],
    ['消す', 'subtitle', 'ALL', undefined, undefined], ['消す', 'date', 'ALL', undefined, undefined], ['消す', 'name', 'ALL', undefined, undefined]]);
  assert.ok(r.some(q => q.createShape && q.createShape.elementProperties.pageObjectId === 'g_divider'), '扉に一覧を足す');
  assert.ok(!r.some(q => q.createSlide && q.createSlide.objectId === 'mtg_p8'), '扉はひな形のページ（作らない）');
  assert.ok(!r.some(q => q.deleteObject && /^g_(cover|divider)$/.test(q.deleteObject.objectId)), '表紙・扉（ひな形の1・2枚目）は消さない');
  assert.deepStrictEqual(r.filter(q => q.createSlide).map(q => q.createSlide.insertionIndex), [1, 2, 3, 4, 5, 6, 8, 9, 10, 11]);
  // 最後に、1枚目から順に決まった位置に動かす（ひな形の扉のページは表紙の次にあるため）
  const moves = r.filter(q => q.updateSlidesPosition).map(q => [q.updateSlidesPosition.slideObjectIds[0], q.updateSlidesPosition.insertionIndex]);
  assert.deepStrictEqual(moves, ['g_cover', 'mtg_p2', 'mtg_p3', 'mtg_p4', 'mtg_p5', 'mtg_p6', 'mtg_p7', 'g_divider', 'mtg_p9', 'mtg_p10', 'mtg_p11', 'mtg_p12']
    .map((id, i) => [id, i]));
  // 本編はページの大きさ（960 × 540pt）に合わせて 4/3 倍
  const title = r.find(q => q.createShape && q.createShape.elementProperties.pageObjectId === 'mtg_p2').createShape;
  assert.deepStrictEqual([title.elementProperties.size.width.magnitude, title.elementProperties.transform.translateX], [901.33, 29.33]);
  const titleStyle = r.find(q => q.updateTextStyle && q.updateTextStyle.objectId === title.objectId).updateTextStyle.style;
  assert.strictEqual(titleStyle.fontSize.magnitude, 28);
  assert.ok(r.some(q => q.createShape && q.createShape.elementProperties.pageObjectId === 'g_cover'), '表紙にデータの時点・期間を足す');
  assert.ok(!gas.moved.some(m => m.id === deck.id), 'コピーは保存先のフォルダにできるので動かさない');
  assert.strictEqual(gas.driveFiles[0].blob.from, deck.id, 'ひな形のコピーを PDF にする');
  assert.deepStrictEqual(gas.slideBackgrounds, [], 'ひな形があれば、表紙・扉はひな形のまま（背景の画像は付けない）');

  // .pptx を更新したら変換し直す（前に変換したものはゴミ箱へ）。1枚だけのひな形なら、扉はグレーの絵柄で描く
  const id2 = '1ConvertedAgainAbCdEfGhIjKlMnOpQrStUv';
  gas.slideTemplates[id2] = pptxTemplate(1);
  gas.files[pptx].updated = 2000;
  gas.fetchText = JSON.stringify({id: id2});
  gas.promptAnswers = ['1', '10/23'];
  g.createBusinessMtgSummaries();
  assert.strictEqual(gas.fetches.length, fetched + 1);
  assert.deepStrictEqual(JSON.parse(props.getProperty('MTG_TEMPLATE_CONVERTED')), {source: pptx, updated: 2000, id: id2});
  assert.ok(gas.trashed.indexOf(id) >= 0, '前に変換したものはゴミ箱へ');
  const one = gas.decks[gas.decks.length - 1];
  assert.ok(one.requests.some(q => q.createSlide && q.createSlide.objectId === 'mtg_p8'));
  assert.deepStrictEqual(plain(gas.slideBackgrounds.map(b => [b.deck, b.page, b.blob.getName()])), [[one.id, 'mtg_p8', 'meeting-divider.png']]);

  // 空欄で登録を外すと、ひな形なしで作る
  gas.promptAnswers = [''];
  g.setMeetingTemplate();
  assert.strictEqual(props.getProperty('MTG_TEMPLATE_URL'), null);
  gas.promptAnswers = ['1', '10/23'];
  g.createBusinessMtgSummaries();
  assert.strictEqual(gas.driveCopies.filter(cp => cp.from !== gas.ss.getId()).length, 2);

  // スクリプトのプロパティに Google スライドの URL を直接入れてもよい（変換しない）。前の版の登録（ドキュメントのプロパティ）は、空のときだけ読む
  props.setProperty('MTG_TEMPLATE_URL', 'https://docs.google.com/presentation/d/' + id + '/edit');
  g.PropertiesService.getDocumentProperties().setProperty('MTG_TEMPLATE_ID', id2);
  assert.strictEqual(g.mtgTemplateId_(), id);
  props.deleteProperty('MTG_TEMPLATE_URL');
  assert.strictEqual(g.mtgTemplateId_(), id2);
  assert.strictEqual(gas.fetches.length, fetched + 1);
});

/**
 * いただいたひな形（2026/10/17。3枚：緑の表紙・グレーの扉・紫の統合版の表紙）を Google スライドにしたものと同じ形（文字の枠は見出し 40pt・その下 20pt が
 * どちらも「XXXXX」、日付・名前 16pt）。count 枚まで
 */
function pptxTemplate(count) {
  const box = (page, key, text, size, y) => ({objectId: page + '_' + key, transform: {translateY: y * 12700, unit: 'EMU'},
    shape: {shapeType: 'TEXT_BOX', text: {textElements: [{paragraphMarker: {}}, {textRun: {content: text + '\n', style: {fontSize: {magnitude: size, unit: 'PT'}}}}]}}});
  const page = id => ({objectId: id, pageElements: [{objectId: id + '_bg', shape: {shapeType: 'RECTANGLE'}},
    box(id, 'rx', 'RX', 857, -252.9), box(id, 'subtitle', 'XXXXX', 20, 305.6), box(id, 'title', 'XXXXX', 40, 231.8),
    box(id, 'name', 'XXXX', 16, 463.2), box(id, 'date', '2026年 4月 17日', 16, 443.8)]});
  return {pageSize: {width: {magnitude: 12192000, unit: 'EMU'}, height: {magnitude: 6858000, unit: 'EMU'}},
    slides: ['g_cover', 'g_divider', 'g_combined'].slice(0, count || 3).map(page)};
}

test('previewBusinessMtgSummaries：試作は会議日を記録しない（ファイル名に「試作」）。最初の試作の入力内容のチェックの結果を覚え、同じ会議日の資料で解消した件数を出す', () => {
  const {gas, g, sheet} = setup();
  gas.promptAnswers = ['1', '10/23'];
  g.previewBusinessMtgSummaries();
  gas.promptAnswers = ['1', '10/23'];
  g.previewBusinessMtgSummaries();
  assert.ok(gas.driveFiles.every(f => /_試作\.pdf$/.test(f.name)));
  assert.match(gas.alerts[gas.alerts.length - 1].message, /（変化のある案件 4・停滞 0・確認事項 3）[\s\S]*試作のため、会議日は記録していません。/, '2回目も同じ変化を出す');
  const props = g.PropertiesService.getDocumentProperties();
  assert.strictEqual(props.getProperty('MTG_MEETINGS_新FMT'), null);
  const draft = JSON.parse(props.getProperty('MTG_DRAFT_新FMT'));
  assert.deepStrictEqual([draft.meeting, draft.keys.length], [g.mtgParseDate_('10/23', new Date()), 3]);
  assert.deepStrictEqual(gas.decks.map(d => d.title.replace(/^\d{8}_/, '')), ['新FMT_RX Business Meeting用資料_試作', '新FMT_RX Business Meeting用資料_試作']);
  const inserted = deck => deck.requests.filter(r => r.insertText).map(r => r.insertText.text).join('\n');
  assert.match(inserted(gas.decks[1]), /入力内容の確認事項は 3項目（3案件・責任者 3名）。\n?試作時（\d{1,2}\/\d{1,2}）から 0項目解消、\n?0項目追加。/,
    '2回目の試作：まだ解消していない');

  // E社の活動状況を書いて「更新なし」を解消してから、本番を作る
  g.recordDiffEdit(gas.edit(sheet, 'J7', '10/20 決裁者と面談を設定'));
  gas.promptAnswers = ['1', '10/23'];
  g.createBusinessMtgSummaries();
  assert.match(inserted(gas.decks[2]), /入力内容の確認事項は 2項目（2案件・責任者 2名）。\n?試作時（\d{1,2}\/\d{1,2}）から 1項目解消、\n?0項目追加。/);
});

test('スプレッドシートの画面に出せないとき（エディタをスプレッドシートから開いていない）：基準はすべての追跡シートに記録してログに書く。ほかは、どうすればよいかを書いて止める', () => {
  const {gas, g} = setup({edits: false});
  gas.noUi = true;
  g.setBusinessMtgBaseline();
  const props = g.PropertiesService.getDocumentProperties();
  assert.deepStrictEqual(['新FMT', '新FMT2'].map(name => JSON.parse(props.getProperty('MTG_MEETINGS_' + name)).map(m => !!m.baseline)), [[true], [true]]);
  assert.ok(gas.logs.some(l => /「新FMT」「新FMT2」に、基準（.*）を記録しました。[\s\S]*確かめずにすべての追跡シートに記録しました/.test(l.line)), '実行ログに書く');
  assert.deepStrictEqual([gas.prompts.length, gas.alerts.length], [0, 0]);
  ['createBusinessMtgSummaries', 'previewBusinessMtgSummaries', 'removeBusinessMtgRecord', 'setMeetingTemplate',
    'setBusinessMtgSubChats', 'remindBusinessMtgUpdate', 'notifySubBusinessMtgSummaries', 'createBusinessMtgScenarioSummary'].forEach(fn => {
    assert.throws(() => g[fn](), /スプレッドシートの画面に、入力・確かめの画面を出せません。スプレッドシートを開いたまま、そのスプレッドシートの「拡張機能」→「Apps Script」から開いたエディタで実行してください/, fn);
  });
});

test('removeBusinessMtgRecord：会議日の記録を取り消す（はいのときだけ）。基準の記録・資料のファイルは残す', () => {
  const {gas, g} = setup();
  gas.get('MTG_OPTIONS').keepSlides = true;   // Google スライドも残す設定で確かめる
  const props = g.PropertiesService.getDocumentProperties();
  const lastAlert = () => gas.alerts[gas.alerts.length - 1];
  // 会議日は今日より後にする（過ぎた日付だと、資料を作る画面で選べないため。テストを実行する日に左右されないように）
  const md = days => { const d = new Date(Date.now() + 9 * 3600000 + days * 86400000); return (d.getUTCMonth() + 1) + '/' + d.getUTCDate(); };
  const DAY = md(7);
  const OTHER = md(14);
  gas.promptAnswers = ['1'];
  g.setBusinessMtgBaseline();
  gas.promptAnswers = ['1', DAY];
  g.createBusinessMtgSummaries();
  const meeting = g.mtgParseDate_(DAY, new Date());
  const files = gas.driveFiles.length;

  gas.promptAnswers = ['1', OTHER];
  g.removeBusinessMtgRecord();
  const ask = gas.prompts[gas.prompts.length - 1].message;
  assert.ok(ask.startsWith('取り消す会議日を入力してください（例：') && ask.endsWith('記録してある会議日\n・新FMT：' + DAY), ask);
  assert.ok(lastAlert().message.includes('会議日 ' + g.mtgParseDate_(OTHER, new Date()) + ' の記録はありません。'), lastAlert().message);

  gas.confirmAnswer = 'NO';
  gas.promptAnswers = ['1', DAY];
  g.removeBusinessMtgRecord();
  assert.ok(lastAlert().message.includes('「新FMT」の会議日（' + meeting + '）の記録を取り消します。'), lastAlert().message);
  assert.deepStrictEqual(JSON.parse(props.getProperty('MTG_MEETINGS_新FMT')).map(m => m.date).slice(-1), [meeting], '「いいえ」なら消さない');

  gas.confirmAnswer = 'YES';
  gas.promptAnswers = ['1', DAY];
  g.removeBusinessMtgRecord();
  assert.ok(lastAlert().message.includes('「新FMT」の会議日（' + meeting + '）の記録を取り消しました。'), lastAlert().message);
  const list = JSON.parse(props.getProperty('MTG_MEETINGS_新FMT'));
  assert.deepStrictEqual(list.map(m => !!m.baseline), [true], '基準の記録は残す');
  assert.strictEqual(gas.driveFiles.length, files);
  assert.deepStrictEqual(gas.trashed, [], '資料のファイルは消さない');
  gas.promptAnswers = ['1', DAY];
  g.createBusinessMtgSummaries();
  assert.match(gas.alerts.filter(a => /本番の資料を作り/.test(a.message)).pop().message, /・新FMT：基準（/, '取り消したあとは、基準からの変化に戻る');
  assert.throws(() => { gas.promptAnswers = ['1', 'あした']; g.removeBusinessMtgRecord(); }, /「あした」を会議日として読めません。/);
});

test('本番の確認で「いいえ」なら作らない（会議日も記録しない）', () => {
  const {gas, g} = setup();
  gas.confirmAnswer = 'NO';
  gas.promptAnswers = ['1', '10/23'];
  g.createBusinessMtgSummaries();
  assert.deepStrictEqual([gas.decks.length, gas.driveFiles.length], [0, 0]);
  assert.strictEqual(g.PropertiesService.getDocumentProperties().getProperty('MTG_MEETINGS_新FMT'), null);
  gas.promptAnswers = ['1', '10/23'];
  g.previewBusinessMtgSummaries();
  assert.strictEqual(gas.decks.length, 1, '試作は確かめずに作る（会議日を記録しないため）');

  // 前の版の記録（MTG_LAST_）しか無いシートは、その時からの変化（資料と同じ起点を出す）
  g.PropertiesService.getDocumentProperties().setProperty('MTG_LAST_新FMT', String(Date.now() - 3 * 86400000));
  gas.promptAnswers = ['1', '10/23'];
  g.createBusinessMtgSummaries();
  assert.match(gas.alerts.filter(a => /本番の資料を作り/.test(a.message)).pop().message, /・新FMT：前回の資料作成時（\d{1,2}\/\d{1,2} \d{2}:\d{2}）以降\n/);
});

test('mtgTrashOld_：同じ名前の古い版をゴミ箱に移す（新しい版は残す）。移せないファイルがあっても止めない', () => {
  const {g} = setup({edits: false});
  const trashed = [];
  const file = (id, locked) => ({getId: () => id, setTrashed() { if (locked) throw new Error('権限がありません'); trashed.push(id); }});
  const files = {'資料': [file('old-1'), file('new-1'), file('other', true)], '資料.pdf': [file('old-2'), file('new-2')]};
  const folder = {getFilesByName: name => { const list = (files[name] || []).slice(); return {hasNext: () => list.length > 0, next: () => list.shift()}; }};
  assert.strictEqual(g.mtgTrashOld_(folder, ['資料', '資料.pdf'], ['new-1', 'new-2']), 2);
  assert.deepStrictEqual(trashed, ['old-1', 'old-2']);
});

/* ---------------- Google チャットへの通知 ---------------- */

const WEBHOOK = 'https://chat.googleapis.com/v1/spaces/AAAAtest123/messages?key=KEY123&token=TOKEN456';
const DEMO_URL = 'https://drive.google.com/drive/folders/demo-folder-0001';
/** 送った文（webhook に送った JSON の text） */
const sentText = fetch => JSON.parse(fetch.params.payload).text;
/** 送ったカード（cardsV2 の1枚目） */
const sentCard = fetch => JSON.parse(fetch.params.payload).cardsV2[0].card;
/** カードの部品（見出しつきの区切りごと）：[[見出し, 文・ラベル：値・［ボタン］ URL]] */
const cardLines = card => card.sections.map(sec => [sec.header || ''].concat(sec.widgets.map(w => w.textParagraph ? w.textParagraph.text
  : w.decoratedText ? w.decoratedText.topLabel + '：' + w.decoratedText.text
    : w.buttonList.buttons.map(b => '［' + b.text + '］ ' + b.onClick.openLink.url + (b.color ? '（色つき）' : '')).join(' '))));

test('サブインダストリーごとのチャット：setBusinessMtgSubChats でシートごとに webhook を登録し（スクリプトのプロパティ。空欄は今のまま・「削除」で外す）、確かめのメッセージを送れる', () => {
  const {gas, g} = setup({edits: false});
  const props = g.PropertiesService.getScriptProperties();
  const hook = id => 'https://chat.googleapis.com/v1/spaces/' + id + '/messages?key=KEY' + id + '&token=TOKEN' + id;
  props.setProperty('MTG_CHAT_WEBHOOK', hook('OLD'));   // 前の版の全体のスペースへの通知の設定
  props.setProperty('MTG_CHAT_URL', 'https://drive.google.com/drive/folders/old');
  g.ScriptApp.newTrigger('mtgNotifyScheduled').timeBased().everyDays(1).create();   // 前の版の自動通知のトリガー
  gas.promptAnswers = ['', hook('SPACE1'), hook('SPACE2')];   // シート：すべて → 新FMT・新FMT2 の webhook
  g.setBusinessMtgSubChats();
  assert.deepStrictEqual([props.getProperty('MTG_CHAT_WEBHOOK'), props.getProperty('MTG_CHAT_URL')], [null, null], '全体のスペースへの通知の設定は消す（使わない）');
  assert.strictEqual(gas.triggers.filter(t => t.getHandlerFunction() === 'mtgNotifyScheduled').length, 0, '前の版の自動通知のトリガーは外す');
  assert.strictEqual(typeof g.notifyBusinessMtgSummaries, 'undefined', '全体のスペースへの通知の関数は無い');
  assert.match(gas.prompts[0].message, /今の設定：\n・新FMT：未登録\n・新FMT2：未登録/);
  assert.deepStrictEqual([props.getProperty('MTG_SUBCHAT_新FMT'), props.getProperty('MTG_SUBCHAT_新FMT2')], [hook('SPACE1'), hook('SPACE2')]);
  assert.deepStrictEqual(gas.fetches.map(f => f.url), [hook('SPACE1'), hook('SPACE2')], '確かめのメッセージ（「はい」のとき）');
  assert.match(sentText(gas.fetches[0]), /^【テスト送信】新FMT の RX Business Meeting/);
  assert.match(gas.alerts[gas.alerts.length - 1].message, /・新FMT：スペース SPACE1 に送ります\n・新FMT2：スペース SPACE2 に送ります[\s\S]*確かめのメッセージ：\n・新FMT：送りました\n・新FMT2：送りました/);
  // 空欄は今のまま、「削除」で外す。webhook でない URL は止める
  gas.promptAnswers = ['', '', '削除'];
  g.setBusinessMtgSubChats();
  assert.deepStrictEqual([props.getProperty('MTG_SUBCHAT_新FMT'), props.getProperty('MTG_SUBCHAT_新FMT2')], [hook('SPACE1'), null]);
  gas.promptAnswers = ['1', 'https://example.com/hook'];
  assert.throws(() => g.setBusinessMtgSubChats(), /「新FMT」：Google チャットの webhook の URL ではありません。/);
  assert.ok(gas.alerts.concat(gas.prompts).every(a => !/KEY|TOKEN/.test(a.message)) && gas.logs.every(l => !/KEY|TOKEN/.test(l.line)), '鍵・トークンは画面・ログに出さない');
});

test('remindBusinessMtgUpdate：管理フォーマットの更新のお願いを、サブインダストリーごとのスペースに送る（会議日・締め切り・今の入力状況・シートのリンク）。未登録のシートには送らない', () => {
  const {gas, g} = setup({edits: false});
  const props = g.PropertiesService.getScriptProperties();
  assert.throws(() => g.remindBusinessMtgUpdate(), /先に setBusinessMtgSubChats\(\) で webhook の URL を登録してください。/);
  const hook = 'https://chat.googleapis.com/v1/spaces/SPACE1/messages?key=K&token=T';
  props.setProperty('MTG_SUBCHAT_新FMT', hook);
  gas.promptAnswers = [''];   // 会議日を入れずに、会議日程の一覧にも無ければ止める
  assert.throws(() => g.remindBusinessMtgUpdate(), /会議日を入力してください（会議日程の一覧に、今日以降の会議がありません）。/);
  gas.confirmAnswer = 'NO';
  gas.promptAnswers = ['2026/10/23', ''];
  g.remindBusinessMtgUpdate();
  assert.strictEqual(gas.fetches.length, 0, '「いいえ」なら送らない');
  const confirm = gas.alerts[gas.alerts.length - 1].message;
  assert.match(confirm, /・新FMT：スペース SPACE1\n\n送らないシート：\n・新FMT2：webhook が未登録/);
  gas.confirmAnswer = 'YES';
  gas.promptAnswers = ['2026/10/23', ''];
  g.remindBusinessMtgUpdate();
  assert.deepStrictEqual(gas.fetches.map(f => f.url), [hook]);
  // カード（cardsV2）：見出し（題・サブインダストリーと会議日程）、文、更新期限（赤の太字）、更新していただきたい項目、今の入力状況、ボタン（管理フォーマット・過去の事前資料）
  const card = sentCard(gas.fetches[0]);
  // 題：最初のまとまりに太字の題と灰色のサブインダストリー・会議日程（カードの見出し欄は太字にできないので使わない）
  assert.strictEqual(card.header, undefined);
  assert.strictEqual(card.sections[0].widgets[0].textParagraph.text,
    '<b>【RX Business Meeting】管理フォーマットの更新のお願い</b><br><font color="#5F6368">新FMT　2026年10月23日（金）9:00〜10:30</font>');
  // 区切りの線は題と本文の間だけ。本文の部品はすべて1つのまとまりに（見出しは太字の文）
  assert.strictEqual(card.sections.length, 2);
  const parts = plain(cardLines(card))[1].slice(1);
  assert.deepStrictEqual(parts.slice(0, 3), [
    '2026年10月23日（金）9:00〜10:30 の「RX Business Meeting」に向けて、事前資料（新FMT）を作成します。<br>お手数ですが、更新期限までに、管理フォーマットの案件の情報を最新にしてください。',
    '更新期限：<font color="#D93025"><b>10月21日（水） 17:00</b></font>',
    '<b>更新していただきたい項目</b><br>・案件ステータス・想定売上・期待値・受注月<br>・活動状況・活動における課題・次回アクション']);
  // 今の入力状況：進行中は A社・C社・D社・E社・F社。必須項目が空は D社・F社（活動状況）、受注月を過ぎているのは A社、最終更新から30日以上は E社
  assert.match(parts[3], /^<b>今の入力状況（\d{1,2}\/\d{1,2} \d{2}:\d{2} 時点）<\/b><br>/);
  const stats = parts[3].split('<br>').slice(1);
  assert.ok(stats.indexOf('・進行中の案件 5件') >= 0 && stats.some(l => /^・必須項目（案件ステータス・.*・活動状況・アカウント責任者）が未入力の案件 2件$/.test(l)) &&
    stats.indexOf('・受注月を過ぎている案件 1件') >= 0 && stats.indexOf('・最終更新から 30日以上たっている案件 1件') >= 0, parts[3]);
  // 0件のものは書かない（新FMT2 は A社・B社だけ：必須項目の未入力・最終更新から30日以上は0件）
  assert.deepStrictEqual(plain(g.mtgUpdateStats_(gas.ss, '新FMT2', new Date())), ['・進行中の案件 1件', '・受注月を過ぎている案件 1件']);
  // ボタンのすぐ上に開くものの名前、ボタン：管理フォーマットのシート（色つき）。過去の事前資料は、格納先もインデックスのシートも無いので出さない
  assert.strictEqual(parts[4], '管理フォーマット：「新FMT」シート');
  assert.match(parts[5], /^［管理フォーマットを開く］ https:\/\/docs\.google\.com\/spreadsheets\/d\/spreadsheet-id\/edit#gid=\d+（色つき）$/, 'シートを開くボタン');
  assert.match(confirm, /【RX Business Meeting】管理フォーマットの更新のお願い】\n新FMT　/, '確かめの画面にはカードの中身を文で出す');
  assert.match(gas.alerts[gas.alerts.length - 1].message, /^管理フォーマットの更新のお願いを送りました（1\/1スペース）。\n・新FMT：送りました/);
  // 送れなかったスペースがあっても、ほかは送る（理由を出す）
  props.setProperty('MTG_SUBCHAT_新FMT2', hook.replace('SPACE1', 'SPACE2'));
  gas.fetchStatuses = [403];
  gas.promptAnswers = ['10/23', ''];
  g.remindBusinessMtgUpdate();
  assert.match(gas.alerts[gas.alerts.length - 1].message, /（1\/2スペース）。\n・新FMT：送れませんでした（Google チャットに送れませんでした（HTTP 403）[\s\S]*・新FMT2：送りました/);
});

test('notifySubBusinessMtgSummaries：その会議日の本番の事前資料（PDF）のリンクを、サブインダストリーごとのスペースに送る。PDF が無いシートには送らない', () => {
  const {gas, g} = setup({edits: false});
  const props = g.PropertiesService.getScriptProperties();
  props.setProperty('MTG_SUBCHAT_新FMT', 'https://chat.googleapis.com/v1/spaces/SPACE1/messages?key=K&token=T');
  props.setProperty('MTG_SUBCHAT_新FMT2', 'https://chat.googleapis.com/v1/spaces/SPACE2/messages?key=K&token=T');
  gas.promptAnswers = ['1', '10/23'];
  g.createBusinessMtgSummaries();   // 新FMT だけ本番の資料を作る
  const fetched = gas.fetches.length;
  gas.promptAnswers = ['10/23', ''];
  g.notifySubBusinessMtgSummaries();
  const sent = gas.fetches.slice(fetched);
  assert.deepStrictEqual(sent.map(f => f.url.replace(/\?.*/, '')), ['https://chat.googleapis.com/v1/spaces/SPACE1/messages']);
  const meeting = g.mtgParseDate_('10/23', new Date());
  const pdf = meeting.replace(/\//g, '') + '_新FMT_RX Business Meeting用資料.pdf';
  const card = sentCard(sent[0]);
  assert.strictEqual(card.sections[0].widgets[0].textParagraph.text,
    '<b>【RX Business Meeting】事前資料のご案内</b><br><font color="#5F6368">新FMT　' + g.mtgDateLabel_(meeting) + '9:00〜10:30</font>');
  assert.strictEqual(card.sections.length, 2, '区切りの線は題と本文の間だけ');
  const parts = plain(cardLines(card))[1].slice(1);
  assert.deepStrictEqual(parts.slice(0, 4), [
    g.mtgDateLabel_(meeting) + '9:00〜10:30 の「RX Business Meeting」の事前資料（新FMT）が作成されました。',
    '<b>レビュアーの方々</b><br>お手数ですが、会議の前にご一読いただきレビュー観点を整理ください。',
    '<b>発表者の方々</b><br>資料内容をご確認の上、発表内容のご準備をお願いいたします。',
    '事前資料：' + pdf], 'ファイル名はボタンのすぐ上');
  // ボタン：事前資料の PDF（色つき）。過去の事前資料は、格納先もインデックスのシートも無いので出さない
  assert.match(parts[4], /^［事前資料を開く］ https:\/\/drive\.google\.com\/file\/d\/[^ ]+（色つき）$/, parts[4]);
  // 過去の事前資料：格納先が無ければ会議資料のインデックスのシート、格納先があればそのフォルダ
  gas.addSheet('INDEX_会議資料', [['日付', '会議名']]);
  assert.match(g.mtgSubChatPastLink_(gas.ss).url, /^https:\/\/docs\.google\.com\/spreadsheets\/d\/spreadsheet-id\/edit#gid=\d+$/);
  // 事前資料の格納先があれば、過去の事前資料はそのフォルダ
  g.PropertiesService.getScriptProperties().setProperty('MTG_MEETING_FOLDER', 'https://drive.google.com/drive/folders/MeetingRoot00001');
  assert.deepStrictEqual(plain(g.mtgSubChatPastLink_(gas.ss)), {name: '事前資料の格納先', url: 'https://drive.google.com/drive/folders/MeetingRoot00001'});
  assert.match(gas.alerts[gas.alerts.length - 1].message, /送らなかったシート：\n・新FMT2：会議日 \d{4}\/10\/23 の本番の事前資料（PDF）が無い/);
  // タイトルを変えて送る（再送）：「【再送】」とだけ入れたら、設定のタイトルの頭に付ける。全文を入れたらそのタイトル。空欄なら設定のタイトル
  const before = gas.fetches.length;
  gas.promptAnswers = ['10/23', '1', '【再送】'];
  g.notifySubBusinessMtgSummaries();
  const resent = sentCard(gas.fetches[before]);
  assert.strictEqual(resent.sections[0].widgets[0].textParagraph.text,
    '<b>【再送】【RX Business Meeting】事前資料のご案内</b><br><font color="#5F6368">新FMT　' + g.mtgDateLabel_(meeting) + '9:00〜10:30</font>');
  assert.match(gas.alerts[gas.alerts.length - 2].message, /【【再送】【RX Business Meeting】事前資料のご案内】/, '確かめの画面にも');
  gas.promptAnswers = ['10/23', '1', '【訂正】事前資料（差し替え）のご案内'];
  g.notifySubBusinessMtgSummaries();
  assert.match(sentCard(gas.fetches[gas.fetches.length - 1]).sections[0].widgets[0].textParagraph.text, /^<b>【訂正】事前資料（差し替え）のご案内<\/b>/);
});

test('notifySubBusinessMtgSummaries：報告案件版（createBusinessMtgReportSummaries()。ファイル名の後ろに「_報告案件版」）で作った本番の資料も、事前資料として案内する', () => {
  const {gas, g} = setup({edits: false});
  const props = g.PropertiesService.getScriptProperties();
  props.setProperty('MTG_SUBCHAT_新FMT', 'https://chat.googleapis.com/v1/spaces/SPACE1/messages?key=K&token=T');
  gas.confirmAnswer = 'YES';
  gas.promptAnswers = ['1', '10/23'];
  g.createBusinessMtgReportSummaries();   // 新FMT を報告案件版で本番
  const meeting = g.mtgParseDate_('10/23', new Date());
  const name = meeting.replace(/\//g, '') + '_新FMT_RX Business Meeting用資料_報告案件版.pdf';
  assert.ok(gas.driveFiles.some(f => f.name === name), '報告案件版の PDF がある');
  assert.strictEqual(g.mtgStoredPdf_(gas.ss, '新FMT', meeting).getName(), name);
  const fetched = gas.fetches.length;
  gas.promptAnswers = ['10/23', '1', ''];
  g.notifySubBusinessMtgSummaries();
  const sent = gas.fetches.slice(fetched);
  assert.strictEqual(sent.length, 1, '送れる（「送れるシートがありません」にならない）');
  assert.ok(plain(cardLines(sentCard(sent[0])))[1].indexOf('事前資料：' + name) >= 0, 'ファイル名は報告案件版');
  // 統合版を作れるかの確かめでも、報告案件版の資料を本番の資料として数える
  assert.ok(g.mtgMeetingPending_(gas.ss, meeting).indexOf('新FMT') < 0);
  // 試作（ファイル名に「_試作」）は本番の資料として数えない
  assert.strictEqual(g.mtgStoredPdfNames_('新FMT', meeting).some(n => /試作/.test(n)), false);
});

test('mtgNotifyScheduled（前の版の自動通知）：トリガーが残っていても何も送らず、そのトリガーを外す', () => {
  const {gas, g} = setup({edits: false});
  const props = g.PropertiesService.getScriptProperties();
  props.setProperty('MTG_CHAT_WEBHOOK', WEBHOOK);
  props.setProperty('MTG_CHAT_URL', DEMO_URL);
  g.ScriptApp.newTrigger('mtgNotifyScheduled').timeBased().everyDays(1).create();
  g.mtgNotifyScheduled();
  assert.deepStrictEqual([gas.fetches.length, gas.triggers.filter(t => t.getHandlerFunction() === 'mtgNotifyScheduled').length], [0, 0]);
});

test('保存先のフォルダ（MTG_OPTIONS.folderId）：決めてあればそのフォルダに保存する（フォルダは作らない）。開けなければ止める', () => {
  const {gas, g} = setup();
  gas.get('MTG_OPTIONS').keepSlides = true;   // Google スライドも残す設定で確かめる
  const id = gas.get('MTG_OPTIONS').folderId;
  assert.strictEqual(id, '1A0rkoFLICOK4KV25dUTeRdgoOaM0vJEK', '本物の保存先');
  gas.promptAnswers = ['1', '10/23'];
  g.previewBusinessMtgSummaries();
  assert.deepStrictEqual([gas.driveFolders.length, gas.driveFiles.map(f => f.folder), plain(gas.moved).map(m => m.folder)], [0, [id], [id]]);
  assert.match(gas.alerts[gas.alerts.length - 1].message, new RegExp('保存先：https://drive\\.google\\.com/drive/folders/' + id));
  gas.missingFolders = [id];
  gas.promptAnswers = ['1', '10/23'];
  assert.throws(() => g.previewBusinessMtgSummaries(), /保存先のフォルダ（ID：1A0rkoFLICOK4KV25dUTeRdgoOaM0vJEK）を開けません。/);
});

test('画面で選んだ会議日・シートの間違い、やめたとき（確かめで「作成する」を押さない）は作らない', () => {
  const {gas, g} = setup();
  assert.throws(() => g.checkMeetingRun('business', false, '10/23', ['新FMT3']), /「新FMT3」は選べません。/);
  assert.throws(() => g.checkMeetingRun('business', false, '10/23', []), /作るシート（サブインダストリー）を1つ以上選んでください。/);
  assert.throws(() => g.checkMeetingRun('business', false, '来週', ['新FMT']), /会議日を選んでください。/);
  assert.throws(() => g.runMeetingMaterials('business', false, '', ['新FMT']), /会議日を選んでください。/);
  assert.throws(() => g.getMeetingRunData('other', false), /資料の種類「other」が分かりません。/);
  gas.confirmAnswer = 'NO';
  gas.promptAnswers = ['1', '10/23'];
  g.createBusinessMtgSummaries();
  assert.deepStrictEqual([gas.decks.length, gas.driveFiles.length], [0, 0]);
});

test('Slides API が無い・失敗したときは止め、作りかけのスライドはゴミ箱に移す（会議日も記録しない）', () => {
  const off = setup({gas: {noSlides: true}});
  off.gas.promptAnswers = ['1', '10/23'];
  assert.throws(() => off.g.createBusinessMtgSummaries(), /Google Slides API（拡張サービス）が有効になっていません。エディタの左の「サービス」の＋から「Google Slides API」を追加/);

  const {gas, g} = setup();
  gas.slidesError = 'Invalid requests[3]';
  gas.promptAnswers = ['1', '10/23'];
  assert.throws(() => g.createBusinessMtgSummaries(), /Invalid requests\[3\]/);
  assert.deepStrictEqual(gas.trashed, ['deck-1']);
  assert.strictEqual(gas.driveFiles.length, 0);
  assert.strictEqual(g.PropertiesService.getDocumentProperties().getProperty('MTG_MEETINGS_新FMT'), null);
});

test('addBusinessMtgDummyHistory：シートの値は変えずに、ダミーの変更の記録（DMY-）を足す。資料の変化・停滞に出て【ダミーデータを含む】と出る。入れ直せて、removeBusinessMtgDummyHistory で消せる', () => {
  const {gas, g, sheet} = setup({edits: false});
  const values = JSON.stringify(sheet.getDataRange().getValues());
  gas.promptAnswers = ['1'];
  g.addBusinessMtgDummyHistory();
  assert.strictEqual(JSON.stringify(sheet.getDataRange().getValues()), values, 'シートのセルの値は変えない');
  assert.match(gas.alerts[0].message, /・新FMT（直近14日間の始まり \d{1,2}\/\d{1,2} \d{2}:\d{2} 以降の変化として）\n　E社：前進、A社：停滞、C社：延期、F社：新規、D社：停滞＋活動更新、削除（架空の案件「ダミー商事」）/);
  assert.match(gas.alerts[0].message, /\n　期待値上位の E社・A社・C社・D社 に、直近2か月の動き（前回より前の活動状況・次回アクション・ステータス・受注月の変更）\n/,
    '新規の案件（F社）には付けない');
  assert.match(gas.alerts[1].message, /・新FMT：変更の記録 25件・スナップショット 22件/);

  const dummyRows = name => gas.ss.getSheetByName(name).getDataRange().getDisplayValues().slice(1).filter(r => /^DMY-/.test(r[1]));
  assert.ok(dummyRows('変更履歴_差分').every(r => r[2] === 'ダミーデータ' && r[3] === '新FMT'), '編集者は「ダミーデータ」');
  assert.strictEqual(dummyRows('変更時点スナップショット').length, 22);

  // 会議サマリはダミーを数える（サンプル SMP- は数えない）：前回より後の変化・停滞
  const s = plain(summarize(g, '新FMT'));
  assert.deepStrictEqual(s.changes.map(c => [label(c), c.category]), [['E社／販促DX', 'forward'], ['ダミー商事／（ダミー）削除した案件', 'removed'],
    ['C社／店舗什器', 'slipped'], ['F社／ブランド刷新', 'new'], ['D社／物流改善', 'activity']], '想定売上の大きい順（テストのシートのステータスには確度が無い）');
  assert.deepStrictEqual(s.changes.filter(c => c.category === 'slipped').map(c => [c.monthFrom, c.monthTo]), [[month(1).text, month(2).text]]);
  assert.deepStrictEqual(s.stalled.map(d => [label(d), d.days, d.touched]), [['A社／アプリ刷新', 100, false], ['D社／物流改善', 70, true]],
    'ステータスを最後に変えた日を 100日・70日前に（D社は前回以降に活動を更新した）');
  assert.strictEqual(s.unmatched, 0, 'どの記録にもスナップショットがある（案件と照合できる）');
  assert.strictEqual(s.dummy, 25);
  // 期待値上位案件の直近2か月の動き：前回より前の活動状況の書き足し・ステータスの前進・受注月の前倒しが出る（前回からの変化・停滞は上のまま）
  const moves = s.recent.moves.map(list => list.map(m => m.text.replace(/^\d+\/\d+　/, '')));
  assert.deepStrictEqual(plain(s.focus.map(d => d.customer)), ['E社', 'A社', 'C社', 'F社', 'D社']);
  assert.deepStrictEqual(moves[1], ['活動状況：初回訪問', '受注月：' + month(0).y + '/' + month(0).m + ' ▶ ' + month(-1).y + '/' + month(-1).m,
    '活動状況：（ダミー）提案書を提出', '活動状況：（ダミー）初回訪問。課題をヒアリング'], 'A社（停滞）：最後は今の活動状況。ステータスは変えない');
  assert.ok(moves[2].indexOf('ステータス：初回訪問 ▶ 提案中') >= 0 && moves[2].indexOf('活動状況：（ダミー）前回までの活動状況') >= 0, 'C社：前進・前回の時点の活動状況');
  assert.ok(moves[0].some(m => /^ステータス：初回訪問 ▶ 提案中$/.test(m)), 'E社：前回より後の前進');
  assert.deepStrictEqual(moves[3], ['案件を登録'], 'F社（新規）には前回より前の動きを付けない');
  const slides = plain(g.mtgSlides_(summarize(g, '新FMT')));
  assert.strictEqual(roleOf(slides[2], 'footer')[0].text, '【ダミーデータを含む】新FMT（10/23 会議資料）　金額の単位：百万円');
  assert.match(slides[0].elements[0].text, /^出典：「新FMT」シートおよび変更履歴（ダミーデータを含む。/);

  // 入れ直し：前に足した分を消してから足す（増えない）
  gas.promptAnswers = ['1'];
  g.addBusinessMtgDummyHistory();
  assert.match(gas.alerts[2].message, /前に足したダミーの記録 25件は消して入れ直します/);
  assert.strictEqual(dummyRows('変更履歴_差分').length, 25);

  // 本番の確かめの画面で知らせる（配る資料に入れないように）
  gas.confirmAnswer = 'NO';
  gas.promptAnswers = ['1', '10/23'];
  g.createBusinessMtgSummaries();
  assert.match(gas.alerts[gas.alerts.length - 1].message, /※ ダミーの変更の記録（25件）があります。資料に【ダミーデータを含む】と出ます。配る資料なら、先に removeBusinessMtgDummyHistory\(\) で消してください。/);

  // 消す：ダミーの行だけ（ほかの記録は残す）
  gas.confirmAnswer = 'YES';
  g.recordDiffEdit(gas.edit(sheet, 'J5', '10/14 見積を再提出'));   // 本物の変更
  g.removeBusinessMtgDummyHistory();
  assert.match(gas.alerts[gas.alerts.length - 1].message, /^ダミーの変更の記録を削除しました：変更の記録 25件・スナップショット 22件。$/);
  assert.deepStrictEqual([dummyRows('変更履歴_差分').length, dummyRows('変更時点スナップショット').length], [0, 0]);
  const after = plain(summarize(g, '新FMT'));
  assert.deepStrictEqual([after.dummy, after.changes.map(c => [label(c), c.category])], [0, [['C社／店舗什器', 'activity']]]);
  g.removeBusinessMtgDummyHistory();
  assert.match(gas.alerts[gas.alerts.length - 1].message, /ダミーの変更の記録（イベントIDが「DMY-」で始まるもの）はありません/);
});

test('サンプル（addSampleHistory()）だけを入れて試作したときは、会議サマリには出ないことと addBusinessMtgDummyHistory() を案内する（基準を変えても出ない）', () => {
  const {gas, g, sheet} = setup({edits: false});
  gas.select(sheet, 'D3');
  g.addSampleHistory();
  gas.promptAnswers = ['1', '10/23'];
  g.previewBusinessMtgSummaries();
  const done = gas.alerts[gas.alerts.length - 1].message;
  assert.match(done, /（変化のある案件 0・/);
  assert.match(done, /※ サンプル（addSampleHistory\(\)）の変更の記録 5件は、会議サマリには出ません（基準を変えても出ません）。資料の形を確かめるときは、addBusinessMtgDummyHistory\(\) でダミーの変更の記録を足してください。/);
  // ダミーを足せば、変化が出る（案内は出ない）
  gas.promptAnswers = ['1'];
  g.addBusinessMtgDummyHistory();
  gas.promptAnswers = ['1', '10/23'];
  g.previewBusinessMtgSummaries();
  const again = gas.alerts[gas.alerts.length - 1].message;
  assert.doesNotMatch(again, /サンプル（addSampleHistory\(\)）の変更の記録/);
  assert.match(again, /※ ダミーの変更の記録（\d+件）を含みます/);
});

test('addBusinessMtgDummyHistory：記録は差分追跡と同じ形（受注月が日付なら「日時」で dateFormat の文字、想定売上は「数値」、空欄は（空欄）。行の追加・削除は「見出し: 値」）', () => {
  const {gas, g, sheet} = setup({edits: false});
  // 受注月を日付（表示は 2026/9 の形）にする（本物のスーパー・GMS と同じ）
  for (let r = 3; r <= 8; r++) {
    const text = sheet.getRange(r, COL.orderMonth).getDisplayValue();
    if (!text) continue;
    const [y, m] = text.split('/').map(Number);
    sheet.getRange(r, COL.orderMonth).setValue(new gas.Date(Date.UTC(y, m - 1, 1) - 9 * 3600000)).setNumberFormat('yyyy/M');
  }
  gas.promptAnswers = ['1'];
  g.addBusinessMtgDummyHistory();
  const log = gas.ss.getSheetByName('変更履歴_差分').getDataRange().getDisplayValues().slice(1).filter(r => /^DMY-/.test(r[1]));
  // 延期の記録（C社の5行目。その前に、直近2か月の動きの受注月の前倒しの記録がある）
  const slip = log.filter(r => r[5] === '受注月' && r[4] === 'I5').pop();
  const c = month(2);
  const p = month(1);
  assert.deepStrictEqual(slip.slice(3, 9), ['新FMT', 'I5', '受注月', '日時 -> 日時 / ダミー',
    p.y + '/' + String(p.m).padStart(2, '0') + '/01 00:00', c.y + '/' + String(c.m).padStart(2, '0') + '/01 00:00'], '差分追跡と同じ dateFormat の文字');
  assert.ok(log.some(r => r[5] === '活動状況' && r[6] === '空欄 -> 文字列 / ダミー' && r[7] === '（空欄）'), '空欄は（空欄）');
  const born = log.find(r => r[6] === '行追加');
  assert.deepStrictEqual([born[4], born[5], born[7]], ['8行', '（行全体）', '（空欄）']);
  assert.match(born[8], /^得意先: F社\n案件名: ブランド刷新\n案件ステータス: 提案中\n想定売上規模（百万）: 10\n/, '追跡範囲の列だけを「見出し: 値」で');
  assert.ok(!/最終更新日時/.test(born[8]), '最終更新日時の列は書かない');
  const removed = log.find(r => r[6] === '行削除');
  assert.match(removed[7], /^得意先: ダミー商事\n案件名: （ダミー）削除した案件\n案件ステータス: 初回訪問\n想定売上規模（百万）: 20\n受注月: \d{4}\/\d{2}\/01 00:00\nアカウント責任者: ダミー 担当$/);
  // スナップショットの受注月は、シートの表示の形（2026/9 → 前回は 2026/8。0 を付けない）
  const snaps = gas.ss.getSheetByName('変更時点スナップショット').getDataRange().getDisplayValues().slice(1)
    .filter(r => /^DMY-/.test(r[1]) && r[4] === '5');
  const months = snaps.map(r => JSON.parse(r[7]).find(([k]) => k === '受注月')[1]);
  assert.deepStrictEqual(months.slice(-2), [p.y + '/' + p.m, c.y + '/' + c.m], '前回の時点（1か月前）→ 今');
  assert.ok(months.slice(0, -2).every(m => m === p.y + '/' + p.m), '前回より前の動き（直近2か月）のスナップショットは、前回の時点の値');
  const s = plain(summarize(g, '新FMT'));
  assert.deepStrictEqual(s.changes.filter(ch => label(ch) === 'C社／店舗什器').map(ch => [ch.category, ch.monthFrom, ch.monthTo]),
    [['slipped', p.y + '/' + p.m, c.y + '/' + c.m]]);
});

test('addBusinessMtgDummyHistory：前回より後の本物の変化は隠さない（ダミーの前回の時点の値は、本物の変更前の値）。日付の古いダミーの行があっても、本物の記録を読む', () => {
  const {gas, g} = setup();   // A社 前進・C社 失注・D社 活動の更新・F社 削除（本物の記録）
  gas.promptAnswers = ['1'];
  g.addBusinessMtgDummyHistory();
  const s = plain(summarize(g, '新FMT'));
  const of = name => s.changes.filter(c => label(c) === name).map(c => c.category);
  assert.deepStrictEqual([of('A社／アプリ刷新'), of('C社／店舗什器'), of('D社／物流改善'), of('F社／ブランド刷新')], [['forward'], ['lost'], ['activity'], ['removed']]);
  assert.deepStrictEqual(s.stalled.map(d => [label(d), d.days, d.touched]), [['D社／物流改善', 100, true]],
    '本物の記録でステータスを変えた案件（A社）は停滞にしない（それより前の日付にしても停滞にならない）。D社は前回以降に活動を更新した');
});

test('setBusinessMtgBaseline：今を基準として記録し（はいのときだけ）、次の資料は基準より後の変化だけを出す。基準より前の記録の停滞は「N日以上」', () => {
  const {gas, g, sheet} = setup();   // A社 前進・C社 失注・D社 活動の更新・F社 削除（どれも基準より前）
  g.recordDiffEdit(gas.edit(sheet, 'D8:I8', [['G社', 'POS連携', '提案中', '20', '6', month(2).text]]));   // 移行で貼り付けた案件
  const props = g.PropertiesService.getDocumentProperties();
  const lastPrompt = () => gas.prompts[gas.prompts.length - 1].message;
  const lastAlert = () => gas.alerts[gas.alerts.length - 1];

  gas.confirmAnswer = 'NO';
  gas.promptAnswers = ['1'];
  g.setBusinessMtgBaseline();
  assert.match(lastPrompt(), /^会議サマリの基準を記録します（会議日は記録しません）。\nシートの番号を入力してください/);
  assert.match(lastAlert().message, /^「新FMT」に、今（\d{2}\/\d{2} \d{2}:\d{2}）を基準として記録します。/);
  assert.strictEqual(lastAlert().buttons, 'YES_NO');
  assert.strictEqual(props.getProperty('MTG_MEETINGS_新FMT'), null, '「いいえ」なら記録しない');

  gas.confirmAnswer = 'YES';
  gas.promptAnswers = ['1'];
  g.setBusinessMtgBaseline();
  assert.match(lastAlert().message, /「新FMT」に、基準（\d{2}\/\d{2} \d{2}:\d{2}）を記録しました。/);
  const saved = JSON.parse(props.getProperty('MTG_MEETINGS_新FMT'));
  assert.deepStrictEqual(saved.map(m => [m.date, m.baseline]), [[day(0), true]]);
  assert.strictEqual(props.getProperty('MTG_MEETINGS_新FMT2'), null, '選んだシートだけ');
  const cutoff = saved[0].cutoff;

  // 停滞の日数：基準より前に変わったステータス（貼り付けた行も）は「N日以上」
  const focus = options => plain(summarize(g, '新FMT', options)).focus.find(d => d.customer === 'A社');
  assert.deepStrictEqual([focus({}).days, focus({}).atLeast], [0, false]);
  assert.deepStrictEqual([focus({baseline: cutoff}).days, focus({baseline: cutoff}).atLeast], [0, true]);

  while (Date.now() <= cutoff) { /* 基準と同じ時刻の記録にしない */ }
  g.recordDiffEdit(gas.edit(sheet, 'F7', '受注見込み'));   // E社：基準のあとに前進
  const meeting = day(7);
  gas.promptAnswers = ['1', meeting];
  g.createBusinessMtgSummaries();
  assert.match(lastAlert().message, /「新FMT」：.*（変化のある案件 1・/, '基準より前の変化（貼り付けた G社 など）は数えない');
  const inserted = gas.decks[0].requests.filter(r => r.insertText).map(r => r.insertText.text).join('\n');
  assert.match(inserted, /\n対象期間：基準時点（\d{1,2}\/\d{1,2} \d{2}:\d{2}）以降\n/, '表紙の期間（月日は M/d。1桁の日もある）');
  assert.match(gas.alerts.filter(a => /本番の資料を作り/.test(a.message)).pop().message, /・新FMT：基準（\d{1,2}\/\d{1,2} \d{2}:\d{2}）以降/,
    '本番の確認：基準からの変化を出すこと');
  assert.match(inserted, /期待値合計 \d+百万円（\d{1,2}\/\d{1,2}比 /, '前回比ではなく、基準を記録した月日との比（10/17比）');
  assert.doesNotMatch(inserted, /前回比|前回以降/, '前回の会議の記録が無いので「前回」とは書かない');
  assert.match(inserted, /\n停滞（同一ステータス45日以上）\n—\n—\nデータなし：基準（\d{1,2}\/\d{1,2}）から 45日未満のため、まだ数えられない（\d{1,2}\/\d{1,2} から数える）\n/,
    '基準から45日たつまでは、停滞を数えられないことを書く（0件を「停滞なし」と読ませない）');
  assert.deepStrictEqual(JSON.parse(props.getProperty('MTG_MEETINGS_新FMT')).map(m => [m.date, !!m.baseline]), [[day(0), true], [meeting, false]],
    '会議を記録しても基準は残す');

  // 次の会議は、前回の会議の資料のほうが基準より新しいので、前回の会議から
  const made = JSON.parse(props.getProperty('MTG_MEETINGS_新FMT'))[1].cutoff;
  while (Date.now() <= made) { /* 同じ時刻の記録にしない */ }
  g.recordDiffEdit(gas.edit(sheet, 'F3', '受注見込み'));   // A社：前進
  gas.promptAnswers = ['1', day(14)];
  g.createBusinessMtgSummaries();
  assert.match(gas.alerts.filter(a => /本番の資料を作り/.test(a.message)).pop().message, /・新FMT：前回会議（\d{1,2}\/\d{1,2}）の資料作成時/,
    '前回の会議より前の基準は出さない');
  assert.match(lastAlert().message, /（変化のある案件 1・/);
  const second = gas.decks[1].requests.filter(r => r.insertText).map(r => r.insertText.text).join('\n');
  assert.match(second, /対象期間：前回会議（\d+\/\d+）の資料作成時（/);

  // もう一度記録すると、基準を今に置き換える（基準は1つ）
  gas.promptAnswers = ['1'];
  g.setBusinessMtgBaseline();
  const list = JSON.parse(props.getProperty('MTG_MEETINGS_新FMT'));
  assert.strictEqual(list.filter(m => m.baseline).length, 1);
  assert.ok(list.find(m => m.baseline).cutoff > cutoff);
});

/* ---------------- 統合版（全サブインダストリー） ---------------- */

test('統合版のスライド：表紙・目次・全サブインダストリーの状況のあとに、各サブインダストリーの資料をそのまま続ける（ページ番号・扉の目次は通し）', () => {
  const {gas, g} = setup();
  const S = gas.get('MTG_SLIDE');
  const T = gas.get('MTG_TITLES');
  const summaries = [summarize(g, '新FMT'), summarize(g, '新FMT2')];
  const one = plain(g.mtgSlides_(summaries[0], 0, {appendix: false}));
  const slides = plain(g.mtgCombinedSlides_(summaries, '2026/10/23', true));
  assert.strictEqual(slides.length, 5 + one.length + plain(g.mtgSlides_(summaries[1], 0, {appendix: false})).length);
  // 統合版は Appendix（扉と ①〜③）を入れない（全件の一覧は各サブインダストリーの資料にある）
  assert.ok(!slides.some(sl => sl.divider || /^Appendix/.test(sl.title)), 'Appendix は入れない');
  assert.strictEqual(one.length, plain(g.mtgSlides_(summaries[0])).length - 1 - plain(g.mtgSlides_(summaries[0])).filter(sl => /^Appendix /.test(sl.title)).length,
    '各資料から扉と Appendix ①〜③ を除いたもの');
  assert.match(g.mtgMovesSlide_(Object.assign({}, summaries[0], {kpi: Object.assign({}, summaries[0].kpi, {updated: 1})}), false)[0].lead,
    /全件は各サブインダストリーの資料の Appendix ① を参照。$/, '本編の「全件は Appendix ①」は、各サブインダストリーの資料のものと書く');
  assert.deepStrictEqual(slides.slice(3, 5).map(sl => sl.title), ['計画に対する積み上げ（全サブインダストリー）', '計画に対する積み上げ（サブインダストリー別）'],
    '計画に対する積み上げのセクションの2ページ目がサブインダストリー別');
  assert.deepStrictEqual(slides[0].template, {title: '全サブインダストリー', subtitle: 'RX Business Meeting　事前資料', date: '2026年10月23日（金）', name: ''});
  assert.match(slides[0].elements[0].text, /^収録：新FMT・新FMT2（2サブインダストリー）$/);
  assert.deepStrictEqual([slides[0].combined, slides[0].cover], [true, true]);
  assert.deepStrictEqual(slides.slice(5, 5 + one.length).map(sl => sl.title), one.map(sl => sl.title), '各サブインダストリーの資料はそのまま');
  const start2 = 6 + one.length;
  assert.deepStrictEqual([slides[5].template.title, slides[start2 - 1].template.title], ['新FMT', '新FMT2'], '各資料の表紙が区切り');
  // 目次：全サブインダストリーの状況（3ページ）・計画に対する積み上げ（4ページ。サブインダストリー別の5ページは同じセクションなので出さない）と各資料の表紙のページ。名前とページ番号は、そのスライドへのリンク（スライドの番号は 0 から）
  const contents = slides[1];
  assert.deepStrictEqual([contents.title, leadOf(contents)], ['目次', '名前かページ番号を押すと、そのページに移ります。' +
    '※ ブラウザの Google ドライブのプレビュー画面ではリンクは動きません（ダウンロードして Acrobat などで開いてください）。']);
  assert.ok(roleOf(contents, 'lead').length === 1 && roleOf(contents, 'lead')[0].text.split('\n').length === 2,
    'リード文は1つのテキストボックスに2行（補足は1行に入る）');
  assert.deepStrictEqual(roleOf(contents, 'toc').map(el => [el.text, el.link]), [
    ['全サブインダストリーの状況', 2], ['3', 2], ['計画に対する積み上げ', 3], ['4', 3], ['1.　新FMT', 5], ['6', 5], ['2.　新FMT2', start2 - 1],
    [String(start2), start2 - 1]]);
  const eleven = Array.from({length: 11}, (_, i) => ({summary: Object.assign({}, summaries[0], {name: 'サブインダストリー' + (i + 1)}), start: 4 + i * 10}));
  const twelve = plain(g.mtgContentsSlide_(eleven)).elements;
  assert.strictEqual(new Set(twelve.map(el => el.x)).size, 4, '9件以上なら2列（名前とページ番号で4つの位置）');
  assert.ok(twelve.every(el => el.y >= S.top && el.y + el.h <= S.bottom), '12件がページに入る');
  // ページ番号は通し（表紙・扉には付けない）
  slides.forEach((sl, i) => {
    const page = roleOf(sl, 'page');
    if (sl.cover || sl.divider) assert.strictEqual(page.length, 0);
    else assert.strictEqual(page[0].text, String(i + 1), (i + 1) + '枚目');
  });
  const fyNote = 'FY' + g.mtgFiscalYearKey_(new Date()) + '粗利＝売上×粗利率（粗利入力済み案件の想定粗利÷想定売上）';
  assert.strictEqual(roleOf(slides[2], 'footer')[0].text, '全サブインダストリー（10/23 会議資料）　金額の単位：百万円　' + fyNote, '今年度の粗利の出し方を出典の行に');
  assert.strictEqual(roleOf(slides[2], 'footer')[0].size, 7, '出典の行は小さくして下に寄せる（列が多いので表を下まで使う）');
  assert.strictEqual(roleOf(slides[start2], 'footer')[0].text, '新FMT2（10/23 会議資料）　金額の単位：百万円' + '　※ 件数・金額はステータス「失注」の行を除くシートの合計', 'サマリーには想定売上合計の注記');

  // 全サブインダストリーの状況：サブインダストリーごとの数（金額は切り上げた整数）と、値の右の（）に前回比、その資料の表紙のページ。合計
  const overview = slides[2];
  assert.strictEqual(overview.title, T.overview);
  const table = overview.elements.find(el => el.type === 'table');
  const text = table.rows.map(r => r.cells.map(cell => cell.text.replace(/\n/g, ' ')));
  const fy = 'FY' + g.mtgFiscalYearKey_(new Date());
  assert.deepStrictEqual(table.rows[0].cells.map(cell => cell.text.replace(/\n/g, '')), ['サブインダストリー', '案件数（増減）', '想定売上合計（増減）', '想定粗利合計（増減）', '期待値合計（増減）',
    fy + '売上（増減）', fy + '粗利（増減）', '変化のある案件', 'ページ'],
    '前回比は値の右の（）（2026/12/17）。見出しの（）は、いちばん多い比べ方（どれも初回なので直近14日間 → 増減）。想定粗利合計は想定売上合計の右、今年度の売上・粗利は期待値合計の右');
  const k = summaries.map(s => plain(s.kpi));
  const b = summaries.map(s => plain(s.bridge));
  const signed = v => g.mtgSigned_(v);
  const up = v => Math.ceil(v - 1e-9);
  const amt = v => g.mtgAmount_(up(v));
  const pair = (now, start) => amt(now) + '（' + signed(up(now) - up(start)) + '）';
  assert.ok(b.every(x => x.amountEnd > 0), '想定売上合計がある');
  const G = 'データなし';
  assert.deepStrictEqual(text.slice(1), [
    ['新FMT', b[0].endCount + '件（' + signed(b[0].endCount - b[0].startCount) + '）', pair(b[0].amountEnd, b[0].amountStart), G, pair(b[0].end, b[0].start), G, G, k[0].changed + '件', '6'],
    ['新FMT2', b[1].endCount + '件（' + signed(b[1].endCount - b[1].startCount) + '）', pair(b[1].amountEnd, b[1].amountStart), G, pair(b[1].end, b[1].start), G, G, k[1].changed + '件', String(start2)],
    ['合計', (b[0].endCount + b[1].endCount) + '件（' + signed(b[0].endCount - b[0].startCount + b[1].endCount - b[1].startCount) + '）',
      pair(b[0].amountEnd + b[1].amountEnd, b[0].amountStart + b[1].amountStart), G, pair(b[0].end + b[1].end, b[0].start + b[1].start), G, G, (k[0].changed + k[1].changed) + '件', '']
  ], 'テストのシートには粗利・今年度の売上の列が無いので「データなし」');
  assert.match(leadOf(overview), /^2サブインダストリーの案件 \d+件、想定売上 [\d,]+・期待値 [\d,]+（百万円。いずれも失注除く）。$/);
  // 比べ方が違うシートは、（）の中に何との比か
  const held = Object.assign({}, summaries[1], {first: false, previous: {date: '2026/10/09', cutoff: 1}});
  const mixed = plain(g.mtgOverviewSlide_([{summary: summaries[0], start: 3}, {summary: held, start: 13}, {summary: summaries[0], start: 23}]));
  assert.strictEqual(mixed.elements[0].rows[2].cells[4].text, amt(b[1].end) + '（前回比 ' + signed(up(b[1].end) - up(b[1].start)) + '）', '比べ方が違うシートは（）の中に何との比か');
  assert.ok(table.y + table.rows.reduce((h, r) => h + r.h, 0) <= S.compactBottom, 'ページに入る');
  assert.ok(table.rows.slice(1).every(r => r.cells.slice(1, 7).every(cell => !/\n/.test(cell.text))), '値と前回比は1行');

  // 作れない値（列・記録が無い）は灰色の「データなし」、合計は作れたシートの分だけ（※）
  const lacking = Object.assign({}, summaries[1], {gaps: Object.assign({}, summaries[1].gaps, {weighted: '列が無い', changes: '記録が無い'})});
  const t2 = plain(g.mtgCombinedSlides_([summaries[0], lacking], '2026/10/23', false))[2];
  const rows2 = t2.elements.find(el => el.type === 'table').rows;
  assert.deepStrictEqual([rows2[2].cells[4], rows2[2].cells[7]].map(cell => [cell.text, cell.fill]), [[G, '#F2F2F2'], [G, '#F2F2F2']]);
  assert.strictEqual(rows2[2].cells[1].text, b[1].endCount + '件', '変更の記録が無いシートは前回比を付けない');
  // 合計：期待値は作れたシートの分だけ（※）、前回比も作れたシートの分。想定売上の前回比は、出せないシートがあるので付けない
  assert.deepStrictEqual([rows2[3].cells[2], rows2[3].cells[4], rows2[3].cells[7]].map(cell => cell.text),
    [amt(b[0].amountEnd + b[1].amountEnd), amt(b[0].end) + '※（' + signed(up(b[0].end) - up(b[0].start)) + '）', k[0].changed + '件※']);
  assert.match(leadOf(t2), /・期待値 [\d,]+※（百万円。いずれも失注除く）。$/);
  assert.strictEqual(roleOf(t2, 'footer')[0].text, '【試作】全サブインダストリー（10/23 会議資料）　金額の単位：百万円　' + fyNote + '　※ は「データなし」を除いた合計', '出典の行は1行に入る（…で切らない）');
  assert.strictEqual(plain(g.mtgCombinedSlides_(summaries, '2026/10/23', false))[0].template.subtitle, 'RX Business Meeting　事前資料【試作】');

  // 11のサブインダストリーでも1ページに入る（文字を小さくする）
  const many = Array.from({length: 11}, (_, i) => Object.assign({}, summaries[0], {name: 'サブインダストリー' + (i + 1)}));
  many[0] = Object.assign({}, many[0], {gaps: {weighted: '列が無い'}});   // リード文が長く、合計に ※ があっても
  const big = plain(g.mtgOverviewSlide_(many.map((s, i) => ({summary: s, start: 3 + i * 10}))));
  const bigTable = big.elements.find(el => el.type === 'table');
  assert.strictEqual(bigTable.rows.length, 13);
  assert.ok(bigTable.y + bigTable.rows.reduce((h, r) => h + r.h, 0) <= S.compactBottom, '11行と合計がページに入る（出典の行を小さくした分まで）');

  // 想定粗利合計（2026/12/17）：粗利の列のあるシートの合計。列の無いシートは「データなし」で、合計に ※
  const withGross = (s, total) => Object.assign({}, s, {composition: Object.assign({}, s.composition, {hasGross: true, grossTotal: total})});
  const gt = plain(g.mtgOverviewSlide_([{summary: withGross(summaries[0], 30), start: 3}, {summary: withGross(summaries[1], 12.5), start: 13}]));
  const gRows = gt.elements.find(el => el.type === 'table').rows;
  assert.deepStrictEqual(gRows.slice(1).map(r => r.cells[3].text), ['30', '13', '43'], '金額は切り上げた整数（12.5 → 13）');
  assert.match(gt.lead, /、想定売上 [\d,]+・想定粗利 43・期待値 /);
  const partial = plain(g.mtgOverviewSlide_([{summary: withGross(summaries[0], 30), start: 3}, {summary: summaries[1], start: 13}]));
  assert.deepStrictEqual(partial.elements.find(el => el.type === 'table').rows.slice(1).map(r => r.cells[3].text), ['30', 'データなし', '30※']);
  // 区切って作るときの一部（mtgCombinedLite_）にも想定粗利を持たせる
  const lite = plain(g.mtgCombinedLite_(withGross(summaries[0], 30))).gross;
  assert.deepStrictEqual([lite.hasGross, lite.total, lite.start, lite.known], [true, 30, null, false]);
  assert.ok('base' in lite && 'baseStart' in lite && 'salesYear' in lite, '今年度の粗利（売上×粗利率）の元も持たせる');
  // 今年度の売上・粗利（2026/12/17）：粗利 = 今年度の売上 × 粗利率（粗利の入った案件の想定粗利 ÷ 想定売上）。前回は前回の売上 × 前回の粗利率
  const fyOf = (s0, sales, start) => Object.assign({}, s0, {composition: Object.assign({}, s0.composition, {hasGross: true, grossTotal: 50, salesYear: g.mtgFiscalYearKey_(new Date()),
    grossBase: {amount: 200, gross: 50}}), salesBridge: {end: sales, start}, grossBridge: {start: 40, end: 50, known: true, baseStart: {amount: 200, gross: 40}}});
  const fyRows = plain(g.mtgOverviewSlide_([{summary: fyOf(summaries[0], 100.4, 80), start: 3}])).elements.find(el => el.type === 'table').rows;
  // 売上 101（+21）、粗利 100.4 × 25% = 25.1 → 26、前回 80 × 20% = 16 → +10
  assert.deepStrictEqual([fyRows[1].cells[5].text, fyRows[1].cells[6].text], ['101（+21）', '26（+10）']);
  // 想定粗利の前回比（前回の時点に粗利の列があったシートだけ）。合計の前回比は、どのシートも出せたときだけ
  const known = (s, total, start) => Object.assign(withGross(s, total), {grossBridge: {start, end: total, known: true}});
  const gd = plain(g.mtgOverviewSlide_([{summary: known(summaries[0], 30, 20), start: 3}, {summary: known(summaries[1], 12.5, 15), start: 13}]));
  const gdRows = gd.elements.find(el => el.type === 'table').rows;
  assert.deepStrictEqual(gdRows.slice(1).map(r => r.cells[3].text), ['30（+10）', '13（▲2）', '43（+8）'], '前回比は切り上げた今と前回の差');
  const C = gas.get('MTG_OPTIONS').colors;
  assert.deepStrictEqual(gdRows.slice(1, 3).map(r => r.cells[3].spans[0].color), [C.plus, C.minus], '増えたら青・減ったら赤');
  assert.deepStrictEqual(plain(g.mtgOverviewSlide_([{summary: known(summaries[0], 30, 20), start: 3}, {summary: withGross(summaries[1], 12.5), start: 13}]))
    .elements.find(el => el.type === 'table').rows.slice(1).map(r => r.cells[3].text), ['30（+10）', '13', '43'], '前回比を出せないシートがあれば、合計の前回比は付けない');
});

test('統合版：createBusinessMtgSummaries() では作らず、すべてのシートを作ったら createBusinessMtgCombinedSummary() を案内する。統合版は会議のフォルダに格納してインデックスの「全サブインダストリー」の列に書く', () => {
  const {gas, g} = setup();
  const o = gas.get('MTG_OPTIONS');
  const meeting = g.mtgParseDate_('10/23', new Date());
  const parent = meetingFolders(gas, [yymmdd(meeting) + '_第5回会議']);
  o.combined.enabled = true;   // 統合版も、各サブインダストリーと同じ格納先（meetingFolders で設定）
  gas.promptAnswers = ['1', '10/23'];
  g.previewBusinessMtgSummaries();
  assert.doesNotMatch(gas.alerts[gas.alerts.length - 1].message, /統合版/, '試作では案内しない');
  gas.promptAnswers = ['', '10/23'];
  g.createBusinessMtgSummaries();
  const file = meeting.replace(/\//g, '');
  assert.deepStrictEqual(gas.decks.slice(1).map(d => d.title), [file + '_新FMT_RX Business Meeting用資料', file + '_新FMT2_RX Business Meeting用資料'],
    '統合版は作らない（関数を分ける）');
  const run = gas.alerts[gas.alerts.length - 1].message;
  assert.match(run, /この会議日の本番の資料が、すべてのサブインダストリーでそろいました。統合版（全サブインダストリー）は、エディタで createBusinessMtgCombinedSummary\(\) を実行して作ってください（会議日を入力します）。/);
  assert.ok(run.indexOf('統合版') < run.indexOf('保存先：'));

  gas.promptAnswers = ['10/23'];
  g.createBusinessMtgCombinedSummary();
  const combined = gas.decks[gas.decks.length - 1];
  assert.strictEqual(combined.title, file + '_全サブインダストリー_RX Business Meeting用資料');
  assert.strictEqual(combined.requests.filter(r => r.createSlide).length, 5 + 7 + 7, '表紙・目次・状況・計画に対する積み上げ（全体・サブインダストリー別）と、2つの資料（表紙と本編の7枚ずつ。Appendix は入れない）');
  // 目次のリンク：すべてのスライドを作ったあとに、リンク先のスライドの ID で付ける
  // 目次のリンク：名前もページ番号も、この資料のそのページ
  const links = combined.requests.filter(r => r.updateTextStyle && r.updateTextStyle.fields === 'link,underline,foregroundColor')
    .map(r => [r.updateTextStyle.objectId, r.updateTextStyle.style.link.pageObjectId]);
  assert.deepStrictEqual(plain(links).map(l => l[1]), ['mtg_p3', 'mtg_p3', 'mtg_p4', 'mtg_p4', 'mtg_p6', 'mtg_p6', 'mtg_p13', 'mtg_p13']);
  assert.ok(plain(links).every(l => /^mtg_p2_\d+$/.test(l[0])), '目次（2枚目）の部品');
  const linkStyle = combined.requests.find(r => r.updateTextStyle && r.updateTextStyle.style.link).updateTextStyle.style;
  assert.deepStrictEqual(plain([linkStyle.underline, linkStyle.foregroundColor]), [false, {opaqueColor: {rgbColor: plain(g.mtgRgb_('#1A1A1A'))}}],
    'リンクにしても、字の色はそのまま・下線なし');
  const lastCreate = combined.requests.map(r => !!r.createSlide).lastIndexOf(true);
  assert.ok(combined.requests.findIndex(r => r.updateTextStyle && r.updateTextStyle.fields === 'link,underline,foregroundColor') > lastCreate, 'リンク先ができてから');
  assert.ok(combined.batches.length >= 2, '何枚かずつまとめて送る');
  assert.strictEqual(gas.slideBackgrounds.filter(b => b.deck === combined.id).length, 3, '表紙と、各資料の表紙（ひな形なし。扉は入れない）');
  const pdf = gas.driveFiles.find(f => f.name === file + '_全サブインダストリー_RX Business Meeting用資料.pdf');
  assert.strictEqual(pdf.folder, 'meeting-folder-0', '会議のフォルダに格納');
  const index = gas.ss.getSheetByName('INDEX_会議資料');
  assert.deepStrictEqual(plain(index.getRange(1, 3, 2, 2).getDisplayValues()), [['全サブインダストリー', '新FMT'],
    [file + '_全サブインダストリー_RX Business Meeting用資料.pdf', file + '_新FMT_RX Business Meeting用資料.pdf']]);
  const done = gas.alerts[gas.alerts.length - 1].message;
  assert.match(done, new RegExp('「全サブインダストリー」（統合版）：' + file + '_全サブインダストリー_RX Business Meeting用資料\\.pdf（19ページ）\\n　https://drive\\.google\\.com/file/d/' +
    pdf.id + '/view\\n　会議のフォルダ「\\d{6}_第5回会議」に格納しました'));

  // rebuildBusinessMtgIndex は統合版も書き直す
  index.clear();
  g.rebuildBusinessMtgIndex();
  assert.strictEqual(index.getRange(2, 3).getDisplayValue(), file + '_全サブインダストリー_RX Business Meeting用資料.pdf');
  assert.match(gas.alerts[gas.alerts.length - 1].message, /・全サブインダストリー：1件/);
});

/**
 * pdf-lib の代わり（テスト用）：PDF のバイト列の1バイト目をページの数とみなす。つなげた PDF は、ページの数を1バイトにして保存する
 * （目次のページのリンクは pages[i].annots に入る）
 */
function fakePdfLib() {
  const doc = n => ({
    pages: Array.from({length: n}, (_, i) => ({i})),
    getPageCount() { return this.pages.length; },
    getPageIndices() { return this.pages.map((_, i) => i); },
    async copyPages(src, idx) { return idx.map(i => ({from: src, i})); },
    addPage(p) { this.pages.push(Object.assign({}, p)); },
    getPage(i) {
      const p = this.pages[i];
      return Object.assign(p, {getWidth: () => 720, getHeight: () => 405, ref: 'ref' + i, node: {set: (key, value) => { p.annots = value; }}});
    },
    context: {register: x => x, obj: x => x},
    async save() { return new Uint8Array([this.pages.length]); }
  });
  const lib = {PDFName: {of: name => name}, docs: [], PDFDocument: {
    async load(bytes) { const d = doc(bytes[0] || 0); lib.docs.push(d); return d; },
    async create() { const d = doc(0); lib.merged = d; return d; }
  }};
  return lib;
}

test('統合版（2026/12/17）：INDEX_会議資料 の会議資料のセルのリンク先の PDF（手で差し替えた資料も）をそのままつなげる。前のページはシートの値で作り、目次のページ番号はつなげた資料のページの数で決める', async () => {
  const {gas, g} = setup();
  const o = gas.get('MTG_OPTIONS');
  const meeting = g.mtgParseDate_('10/23', new Date());
  meetingFolders(gas, [yymmdd(meeting) + '_第5回会議']);
  o.combined.enabled = true;
  gas.confirmAnswer = 'YES';
  gas.promptAnswers = ['1,2', '10/23'];
  g.createBusinessMtgSummaries();   // 両シートとも本番（INDEX_会議資料 に資料のリンクを書く）
  o.combined.source = 'links';
  const ss = g.SpreadsheetApp.getActiveSpreadsheet();
  const a = plain(g.mtgIndexDocFile_(ss, '新FMT', meeting));
  const b = plain(g.mtgIndexDocFile_(ss, '新FMT2', meeting));
  assert.ok(a.fileId && b.fileId && !a.error && !b.error, 'リンク先の PDF を読む：' + JSON.stringify([a, b]));
  // 手で直した資料に差し替えた（リンク先を別の PDF に）
  gas.files['edited-pdf-0000000000001'] = {mimeType: 'application/pdf', name: '直した資料.pdf', bytes: [4]};
  gas.files[a.fileId] = {mimeType: 'application/pdf', name: 'a.pdf', bytes: [7]};
  const index = ss.getSheetByName('INDEX_会議資料');
  const found = index.getDataRange().getRichTextValues();
  let at = null;
  found.forEach((line, r) => line.forEach((v, c) => { if (v && v.getLinkUrl() && v.getLinkUrl().indexOf(b.fileId) >= 0) at = [r + 1, c + 1]; }));
  assert.ok(at, '新FMT2 の会議資料のセル');
  index.getRange(at[0], at[1]).setRichTextValues([[g.SpreadsheetApp.newRichTextValue().setText('直した資料').setLinkUrl('https://drive.google.com/file/d/edited-pdf-0000000000001/view').build()]]);
  assert.strictEqual(plain(g.mtgIndexDocFile_(ss, '新FMT2', meeting)).fileId, 'edited-pdf-0000000000001');
  // リンクが無い・PDF でないと作らない
  assert.match(plain(g.mtgIndexDocFile_(ss, '新FMT', '2001/01/01')).error, /会議資料のセルが無い/);
  gas.files['sheet-0000000000000000001'] = {mimeType: 'application/vnd.google-apps.spreadsheet', name: '表'};
  assert.strictEqual(g.mtgDriveFileId_('https://docs.google.com/spreadsheets/d/sheet-0000000000000000001/edit'), 'sheet-0000000000000000001');

  // 作る：最初の実行は、各サブインダストリーの中身（前のページ用）とリンク先を覚えて区切り、続き（async）でつなげる
  const lib = fakePdfLib();
  gas.global.PDFLib = lib;
  gas.pdfBytes = [g.mtgCombinedFrontCount_()];   // 前のページ（Google スライドから書き出した PDF）のページの数
  const message = g.mtgCombinedStart_(meeting, null, false, false, '');
  assert.match(message, /区切|続き/, '最初の実行は区切る：' + message);
  await g.continueBusinessMtgSummaries();
  // 前のページ（表紙・目次・状況・計画）5枚 + 新FMT 7枚 + 新FMT2（直した資料）4枚
  const front = g.mtgCombinedFrontCount_();
  assert.strictEqual(lib.merged.getPageCount(), front + 7 + 4);
  const out = gas.driveFiles.filter(f => /_全サブインダストリー_RX Business Meeting用資料\.pdf$/.test(f.name));
  assert.ok(out.length && out[out.length - 1].blob.getBytes()[0] === front + 11, 'つなげた PDF を保存する');
  assert.ok(gas.driveFiles.filter(f => /_前のページ\.pdf$/.test(f.name)).every(f => gas.trashed.indexOf(f.id) >= 0), '前のページの一時のファイルは消す');
  // 目次のリンク：新FMT は前のページの次（6ページ目）、新FMT2 はその7ページあと
  const links = (lib.merged.pages[1].annots || []).map(x => x.Dest[0]);
  assert.ok(links.indexOf('ref' + front) >= 0 && links.indexOf('ref' + (front + 7)) >= 0, '目次から各資料の表紙へ：' + links.join(','));
  assert.match(gas.get('MTG_OPTIONS').combined.pdfLibUrl, /^https:\/\/cdn\.jsdelivr\.net\/npm\/pdf-lib@1\.17\.1\//, 'pdf-lib は版を固定して読む');
});

test('createBusinessMtgReportCombinedSummary（統合版の報告案件版）：前のページは統合版と同じで、各サブインダストリーは報告案件版のページ（宿題・報告案件・変化のある案件）。ファイル名に「_報告案件版」、会議のフォルダに格納', () => {
  const {gas, g} = setup();
  const o = gas.get('MTG_OPTIONS');
  const meeting = g.mtgParseDate_('10/23', new Date());
  meetingFolders(gas, [yymmdd(meeting) + '_第5回会議']);
  o.combined.enabled = true;
  // 前回の宿題事項：INDEX_会議資料（列＝会議日の形）の「宿題」の列
  const year = meeting.slice(0, 4);
  gas.addSheet('INDEX_会議資料', [
    ['日付', year + '/10/09', ''],
    ['会議名', 'RX Business Meeting', ''],
    ['サブインダストリー', '会議資料', '宿題'],
    ['全サブインダストリー', '', ''],
    ['新FMT', '', '①新FMTの宿題その1\n②新FMTの宿題その2'],
    ['新FMT2', '', '①新FMT2の宿題']
  ], {rows: 6, columns: 3});
  gas.confirmAnswer = 'YES';
  gas.promptAnswers = ['1,2', '10/23'];
  g.createBusinessMtgReportSummaries();   // 両シートとも報告案件版で本番
  const data = g.getMeetingRunData('combined', 'report');
  assert.strictEqual(data.title, '統合版・報告案件版（全サブインダストリー）を作る');
  gas.promptAnswers = ['10/23'];
  g.createBusinessMtgReportCombinedSummary();
  assert.match(gas.alerts[gas.alerts.length - 2].message, /1つにまとめた統合版・報告案件版）を、今のシートの値で作ります。\n\n各サブインダストリーのページは報告案件版/);
  const deck = gas.decks[gas.decks.length - 1];
  assert.match(deck.title, /\d{8}_全サブインダストリー_RX Business Meeting用資料_報告案件版$/);
  assert.ok(gas.driveFiles.some(f => /_全サブインダストリー_RX Business Meeting用資料_報告案件版\.pdf$/.test(f.name) && f.folder === 'meeting-folder-0'),
    '会議のフォルダに格納');
  assert.match(gas.alerts[gas.alerts.length - 1].message, /「全サブインダストリー」（統合版・報告案件版）：\d{8}_全サブインダストリー_RX Business Meeting用資料_報告案件版\.pdf/);
  // 中身：前のページ（表紙・目次・状況・計画）のあとに、各サブインダストリーの報告案件版（表紙・前回の宿題事項・…・前回から変化のある案件）
  const texts = deck.requests.filter(r => r.insertText).map(r => r.insertText.text).join('\n');
  assert.ok(texts.indexOf('目次') >= 0 && texts.indexOf('全サブインダストリーの状況') >= 0);
  assert.ok(texts.indexOf('前回の宿題事項') >= 0, '報告案件版のページ');
  // 各サブインダストリーの宿題を読んで載せる（統合版でも、個別の報告案件版と同じ）
  ['新FMTの宿題その1', '新FMTの宿題その2', '新FMT2の宿題'].forEach(t => assert.ok(texts.indexOf(t) >= 0, t + ' が載る'));
  assert.ok(texts.indexOf('宿題の列が無い') < 0, '「宿題の列が無い」にならない');
  assert.ok(texts.indexOf('期待値上位案件の状況・課題') < 0, '会議サマリのページ（期待値上位案件）は入れない');
  // 一度に作ったときと同じ並び（mtgCombinedSlides_ の variant 'report'）
  const one = plain(g.mtgCombinedSlides_([summarize(g, '新FMT'), summarize(g, '新FMT2')], meeting, true, 'report'));
  assert.strictEqual(deck.slides.length, one.length);
  assert.deepStrictEqual(one.slice(5, 7).map(sl => sl.title), [gas.get('MTG_TITLES').cover, '前回の宿題事項'], '各サブインダストリーは表紙・前回の宿題事項から');
  one.forEach((sl, i) => {
    const page = sl.elements.find(e => e.role === 'page');
    if (page) assert.strictEqual(page.text, String(i + 1), 'ページ番号は通し（表紙には出さない）');
  });
  assert.ok(one.filter(sl => sl.elements.some(e => e.role === 'page')).length >= one.length - 3);
});

test('createBusinessMtgCombinedSummary：すべてのシートに会議日の本番の資料（記録と PDF）があるときだけ作る（無ければ何も作らずに終える）。会議日・コピーは記録しない', () => {
  const {gas, g} = setup();
  const o = gas.get('MTG_OPTIONS');
  const meeting = g.mtgParseDate_('10/23', new Date());
  const parent = meetingFolders(gas, [yymmdd(meeting) + '_第5回会議']);
  o.combined.enabled = true;   // 統合版も、各サブインダストリーと同じ格納先（meetingFolders で設定）
  const props = g.PropertiesService.getDocumentProperties();

  gas.promptAnswers = ['1', '10/23'];
  g.createBusinessMtgSummaries();   // 新FMT だけ本番
  const decks0 = gas.decks.length;
  const alerts0 = gas.alerts.length;
  gas.promptAnswers = ['10/23'];
  g.createBusinessMtgCombinedSummary();
  assert.strictEqual(gas.alerts.length, alerts0 + 1, '確かめの画面も出さずに終える');
  assert.match(gas.alerts[gas.alerts.length - 1].message, /^統合版を作れません。会議日 \d{4}\/10\/23 の本番の資料が、まだできていないサブインダストリーがあります（1件）：\n・新FMT2\n\ncreateBusinessMtgSummaries\(\)（報告案件版は createBusinessMtgReportSummaries\(\)）で、すべてのサブインダストリーの本番の資料を作ってから（「INDEX_会議資料」のその会議日の資料がそろってから）、もう一度実行してください。$/);
  assert.strictEqual(gas.decks.length, decks0, '試作も作らない');
  // 本番の記録があっても、PDF が無ければ作らない（消した・名前を変えたなど）
  gas.promptAnswers = ['2', '10/23'];
  g.createBusinessMtgSummaries();   // 新FMT2 も本番
  const pdf = gas.driveFiles.find(f => /_新FMT2_RX Business Meeting用資料\.pdf$/.test(f.name));
  gas.trashed.push(pdf.id);
  gas.promptAnswers = ['10/23'];
  g.createBusinessMtgCombinedSummary();
  assert.match(gas.alerts[gas.alerts.length - 1].message, /^統合版を作れません。[\s\S]*（1件）：\n・新FMT2\n/);
  gas.trashed.pop();

  const before = [props.getProperty('MTG_MEETINGS_新FMT'), props.getProperty('MTG_MEETINGS_新FMT2')];
  const copies = gas.created.length;
  gas.promptAnswers = ['10/23'];
  g.createBusinessMtgCombinedSummary();
  assert.match(gas.alerts[gas.alerts.length - 2].message, /会議日 \d{4}年10月23日（.） の本番の資料として作り、会議のフォルダに格納します/);
  assert.match(gas.decks[gas.decks.length - 1].title, /\d{8}_全サブインダストリー_RX Business Meeting用資料$/);
  assert.ok(gas.driveFiles.some(f => /_全サブインダストリー_RX Business Meeting用資料\.pdf$/.test(f.name) && f.folder === 'meeting-folder-0'));
  assert.deepStrictEqual([props.getProperty('MTG_MEETINGS_新FMT'), props.getProperty('MTG_MEETINGS_新FMT2')], before, '会議日の記録は変えない');
  assert.strictEqual(gas.created.length, copies, '時点コピーは作らない');
  assert.match(gas.alerts[gas.alerts.length - 1].message, /「全サブインダストリー」（統合版）：.*（19ページ）/);

  // 「いいえ」なら作らない。使わない設定なら止める
  const decks = gas.decks.length;
  gas.promptAnswers = ['10/23'];
  gas.confirmAnswer = 'NO';
  g.createBusinessMtgCombinedSummary();
  assert.strictEqual(gas.decks.length, decks);
  o.combined.enabled = false;
  gas.promptAnswers = ['10/23'];
  g.createBusinessMtgCombinedSummary();
  assert.match(gas.alerts[gas.alerts.length - 1].message, /統合版を使わない設定です/);
  assert.strictEqual(gas.decks.length, decks);
});

test('統合版・ひな形：統合版の表紙も各資料の表紙もひな形の1枚目（緑）を使い、2回目からは複製して、最後に決まった順に並べ直す（扉の2枚目・紫の3枚目は使わない。統合版に Appendix は入れない）', () => {
  const {gas, g} = setup();
  const id = '1AbCdEfGhIjKlMnOpQrStUvWxYz0123456789';
  gas.slideTemplates[id] = pptxTemplate();
  g.PropertiesService.getScriptProperties().setProperty('MTG_TEMPLATE_URL', 'https://docs.google.com/presentation/d/' + id + '/edit');
  const summaries = [summarize(g, '新FMT'), summarize(g, '新FMT2')];
  const slides = g.mtgCombinedSlides_(summaries, '2026/10/23', true);
  g.mtgExportDeck_('統合', slides, g.DriveApp.getFolderById('folder-x'));
  const deck = gas.decks[gas.decks.length - 1];
  const r = plain(deck.requests);
  const kinds = slides.map(sl => (sl.cover ? 'cover' : sl.divider ? 'divider' : ''));
  const covers = kinds.map((k, i) => (k === 'cover' ? i : -1)).filter(i => i >= 0);
  assert.deepStrictEqual(kinds.filter(k => k === 'divider').length, 0, '統合版には扉（Appendix）を入れない');
  assert.deepStrictEqual(covers.length, 3, '統合版・新FMT・新FMT2 の表紙');
  assert.deepStrictEqual(r.filter(q => q.duplicateObject).map(q => [q.duplicateObject.objectId, q.duplicateObject.objectIds[q.duplicateObject.objectId]]),
    [['g_cover', 'mtg_t' + (covers[1] + 1)], ['g_cover', 'mtg_t' + (covers[2] + 1)]],
    '統合版の表紙が1枚目そのもの。各資料の表紙は複製');
  assert.deepStrictEqual(r.filter(q => q.deleteObject && /^g_/.test(q.deleteObject.objectId)).map(q => q.deleteObject.objectId).sort(), ['g_combined', 'g_divider'],
    '扉の2枚目・紫の3枚目は使わない');
  const expected = slides.map((sl, i) => (i === 0 ? 'g_cover' : covers.indexOf(i) > 0 ? 'mtg_t' + (i + 1) : 'mtg_p' + (i + 1)));
  const moves = r.filter(q => q.updateSlidesPosition).map(q => [q.updateSlidesPosition.slideObjectIds[0], q.updateSlidesPosition.insertionIndex]);
  assert.deepStrictEqual(moves, plain(expected).map((page, i) => [page, i]));
  // 複製したページも、枠ごとに書き換える（複製の部品の ID はページの ID から）
  const title = page => r.filter(q => q.insertText && /_e\d+$|_title$/.test(q.insertText.objectId) && q.insertText.objectId.indexOf(page + '_') === 0)
    .map(q => q.insertText.text)[0];
  assert.deepStrictEqual(['g_cover', 'mtg_t' + (covers[1] + 1), 'mtg_t' + (covers[2] + 1)].map(title), ['全サブインダストリー', '新FMT', '新FMT2']);
  assert.deepStrictEqual(gas.slideBackgrounds, [], '表紙はどれもひな形のページ');
  // 目次のリンクは、ひな形のページ（複製）の ID に
  const links = r.filter(q => q.updateTextStyle && q.updateTextStyle.fields === 'link,underline,foregroundColor').map(q => q.updateTextStyle.style.link.pageObjectId);
  assert.deepStrictEqual(links, ['mtg_p3', 'mtg_p3', 'mtg_p4', 'mtg_p4', 'mtg_t' + (covers[1] + 1), 'mtg_t' + (covers[1] + 1), 'mtg_t' + (covers[2] + 1), 'mtg_t' + (covers[2] + 1)]);
  // 統合版は 130ページほどになるので、資料を丸ごと読まない（応答が大きすぎて 413 で失敗した）。どの読み方も項目を絞る
  assert.ok(gas.slidesGets.length >= 3 && gas.slidesGets.every(r => r.fields && /^(presentationId,pageSize,slides\/objectId|slides[(\/])/.test(r.fields)),
    JSON.stringify(gas.slidesGets.map(r => r.fields)));
});

/* ---------------- 6分の上限：区切って続ける ---------------- */

/** 資料1つに 100秒かかる時計（mtgNow_ を差し替える） */
function slowClock(g) {
  const clock = {t: 0};
  g.mtgNow_ = () => clock.t;
  const exportDeck = g.mtgExportDeck_;
  g.mtgExportDeck_ = (...args) => { clock.t += 100000; return exportDeck(...args); };
  return clock;
}

test('6分の上限：次の仕事が上限を越えそうなら区切り、続きを1回きりのトリガーで自動で続ける（continueBusinessMtgSummaries）。結果は showBusinessMtgSummariesResult() で出す', () => {
  const {gas, g} = setup();
  const o = gas.get('MTG_OPTIONS');
  const meeting = g.mtgParseDate_('10/23', new Date());
  meetingFolders(gas, [yymmdd(meeting) + '_第5回会議']);
  o.run.limitMs = 205000;   // 資料2つ（200秒）まで。時点コピー（見積もり 60秒）からは次へ
  slowClock(g);
  const handlers = () => gas.triggers.filter(t => t.getHandlerFunction() === 'continueBusinessMtgSummaries');
  gas.promptAnswers = ['', '10/23'];
  g.createBusinessMtgSummaries();

  const first = gas.alerts[gas.alerts.length - 1].message;
  assert.match(first, /^時間がかかるため、ここで区切りました（Apps Script の1回の実行は6分まで）。残りは約1分後に自動で続けます：時点コピーと会議日の記録・会議のフォルダへの格納とインデックス。/);
  assert.match(first, /「新FMT」：\d{8}_新FMT_RX Business Meeting用資料\.pdf/);
  assert.deepStrictEqual(handlers().map(t => t.options.after), [60000], '続きのトリガーは1つ（1回きり）');
  const sprops = g.PropertiesService.getScriptProperties();
  assert.ok(sprops.getProperty('MTG_JOB'));
  assert.strictEqual(g.PropertiesService.getDocumentProperties().getProperty('MTG_MEETINGS_新FMT'), null, '会議日はまだ記録しない（資料を全部作れてから）');
  assert.ok(!gas.driveFiles.some(f => f.folder === 'meeting-folder-0'), 'まだ格納していない');

  // 途中で新しく作ろうとしたら聞く（いいえなら何もしない）。統合版も、終わるまで作らない
  gas.confirmAnswer = 'NO';
  g.createBusinessMtgSummaries();
  assert.match(gas.alerts[gas.alerts.length - 1].message, /自動で続けている途中です。やめて新しく作るときは「やめて新しく作る」にチェックを入れてください/);
  assert.strictEqual(gas.decks.length, 2);
  o.combined.enabled = true;
  gas.promptAnswers = ['10/23'];
  g.createBusinessMtgCombinedSummary();   // 画面に作っている途中の知らせ（「やめて新しく作る」を選ばなければ作らない）
  assert.match(gas.alerts[gas.alerts.length - 1].message, /^前に始めた会議サマリ（会議日 \d{4}\/10\/23・本番。資料 2\/2件。.*「やめて新しく作る」にチェックを入れてください/);
  assert.strictEqual(gas.decks.length, 2);
  g.showBusinessMtgSummariesResult();
  assert.match(gas.alerts[gas.alerts.length - 1].message, /作っている途中です（会議日 \d{4}\/10\/23。資料 2\/2件・格納 0\/2件）。自動で続けています。/);
  gas.confirmAnswer = 'YES';

  // 続き（トリガーから）：時点コピー・会議日の記録（作り始めた時刻で）・格納・インデックス。知らせを保存して、仕事とトリガーを消す
  g.continueBusinessMtgSummaries();
  assert.ok(gas.driveFiles.some(f => f.folder === 'meeting-folder-0'), '格納した');
  const saved = JSON.parse(g.PropertiesService.getDocumentProperties().getProperty('MTG_MEETINGS_新FMT'));
  assert.deepStrictEqual(saved.map(m => m.date), [meeting]);
  assert.ok(saved[0].copy && saved[0].copy.id);
  assert.deepStrictEqual([sprops.getProperty('MTG_JOB'), handlers().length], [null, 0]);
  g.showBusinessMtgSummariesResult();
  const done = gas.alerts[gas.alerts.length - 1].message;
  assert.match(done, /^\d{4}\/\d{2}\/\d{2} \d{2}:\d{2} に終わりました。\n\n「新FMT」：/);
  assert.match(done, /会議のフォルダ「\d{6}_第5回会議」に格納しました/);
  assert.match(done, /「INDEX_会議資料」シートに、資料のファイルを書きました/);
  assert.match(done, /会議日（\d{4}\/10\/23）を記録しました。/);
  assert.ok(gas.logs.some(l => /に終わりました/.test(l.line)), '実行ログにも出す');
});

test('6分の上限：資料の途中でも区切る（作った資料は作り直さない）。続きで止まったら、知らせを残して仕事を消す', () => {
  const {gas, g} = setup();
  const o = gas.get('MTG_OPTIONS');
  o.run.limitMs = 130000;   // 資料1つ（100秒）＋次の資料の見積もり（35秒）は入らない
  slowClock(g);
  gas.promptAnswers = ['', '10/23'];
  g.previewBusinessMtgSummaries();
  assert.match(gas.alerts[gas.alerts.length - 1].message, /残りは約1分後に自動で続けます：資料 1件（新FMT2）。/);
  assert.strictEqual(gas.decks.length, 1);
  g.continueBusinessMtgSummaries();
  assert.deepStrictEqual(gas.decks.map(d => d.title.replace(/^\d{8}_/, '')), ['新FMT_RX Business Meeting用資料_試作', '新FMT2_RX Business Meeting用資料_試作']);
  g.showBusinessMtgSummariesResult();
  assert.match(gas.alerts[gas.alerts.length - 1].message, /「新FMT」：[\s\S]*「新FMT2」：[\s\S]*試作のため、会議日は記録していません。/);

  // 続きで止まった：知らせを残して仕事を消す（作り直しを案内する）
  gas.promptAnswers = ['', '10/23'];
  g.previewBusinessMtgSummaries();
  g.mtgExportDeck_ = () => { throw new Error('Slides API の失敗'); };
  g.continueBusinessMtgSummaries();
  assert.strictEqual(g.PropertiesService.getScriptProperties().getProperty('MTG_JOB'), null);
  g.showBusinessMtgSummariesResult();
  assert.match(gas.alerts[gas.alerts.length - 1].message, /途中で止まりました：Slides API の失敗\ncreateBusinessMtgSummaries\(\)（試作なら previewBusinessMtgSummaries\(\)）で、作り直してください。/);
});

test('mtgPdfFitLinks_：PDF のページへのリンクの飛び先「/XYZ null null 0」を、同じ長さの「/Fit」に置き換える（ほかの位置は変えない）。無ければそのまま', () => {
  const {gas, g} = setup({edits: false});
  const pdf = '%PDF-1.4\n23\n0\nobj\n[\n<<\n/Type\n/Annot\n/Subtype\n/Link\n/Dest\n[\n25\n0\nR\n/XYZ\nnull\nnull\n0\n]\n>>\n]\nendobj\nxref\n0000000009 00000 n \n\xe3\x81\x82%%EOF';
  const bytes = Array.from(Buffer.from(pdf, 'latin1'), b => (b > 127 ? b - 256 : b));
  const blob = {getBytes: () => bytes.slice(), getName: () => '統合.pdf'};
  const out = g.mtgPdfFitLinks_(blob);
  const text = Buffer.from(out.getBytes().map(b => b & 255)).toString('latin1');
  assert.strictEqual(text.length, pdf.length, '長さは同じ');
  assert.ok(text.indexOf('/Dest\n[\n25\n0\nR\n/Fit            \n]') > 0, JSON.stringify(text));
  assert.strictEqual(text.replace('/Fit            ', '/XYZ\nnull\nnull\n0'), pdf, 'ほかは変えない（日本語のバイトも）');
  assert.deepStrictEqual([out.getName(), out.getContentType()], ['統合.pdf', 'application/pdf']);
  const plainPdf = {getBytes: () => Array.from(Buffer.from('%PDF-1.4\n%%EOF', 'latin1')), getName: () => 'x.pdf'};
  assert.strictEqual(g.mtgPdfFitLinks_(plainPdf), plainPdf);
  // 統合版を作るとき（リンクのある資料）だけ置き換える
  gas.get('MTG_OPTIONS').combined.enabled = true;
  gas.pdfBytes = bytes;
  const slides = g.mtgCombinedSlides_([summarize(g, '新FMT'), summarize(g, '新FMT2')], '2026/10/23', true);
  const file = g.mtgExportDeck_('統合', slides, g.DriveApp.getFolderById('folder-x')).pdf;
  const saved = gas.driveFiles.find(f => f.id === file.getId()).blob;
  assert.ok(Buffer.from(saved.getBytes().map(b => b & 255)).toString('latin1').indexOf('/Fit') > 0);
});

test('Appendix のページはグレー（扉に合わせる）：表の見出し・1列目・大きな数字をグレーに。区分のラベルは置かない。本編は緑', () => {
  const {gas, g} = setup();
  const T = gas.get('MTG_TITLES');
  const c = gas.get('MTG_OPTIONS').colors;
  const slides = plain(g.mtgSlides_(summarize(g, '新FMT')));
  const fills = slide => [].concat(...slide.elements.filter(el => el.type === 'table').map(t => [].concat(...t.rows.map(r => r.cells.map(cell => cell.fill)))));
  const appendix = slides.filter(sl => /^Appendix /.test(sl.title));
  assert.ok(appendix.length >= 3);
  appendix.forEach(sl => {
    const f = fills(sl);
    assert.ok(f.indexOf('#7F7F7F') >= 0 && f.indexOf(c.green) < 0 && f.indexOf(c.greenSoft) < 0, sl.title + '：' + JSON.stringify(Array.from(new Set(f))));
  });
  const changes = appendix.find(sl => sl.title === T.changes);
  assert.strictEqual(changes.elements.filter(el => el.role === 'pill').length, 0, '区分のラベルは置かない（今のステータスの順に並べる）');
  assert.ok(!changes.elements.find(el => el.type === 'table').rows[0].cells.some(cell => cell.text === '区分'));
  // 本編は緑のまま（色を戻している）
  const moves = slides.find(sl => sl.title === T.progress);
  assert.ok(fills(moves).indexOf(c.green) >= 0 && fills(moves).indexOf('#7F7F7F') < 0);
  assert.strictEqual(gas.get('MTG_OPTIONS').colors.green, '#70AD47');
  assert.strictEqual(gas.get('MTG_OPTIONS').baseColors, undefined);
  // appendixColors を null にすると、本編と同じ緑
  gas.get('MTG_OPTIONS').appendixColors = null;
  const green = plain(g.mtgSlides_(summarize(g, '新FMT'))).find(sl => sl.title === T.changes);
  assert.ok(fills(green).indexOf(c.green) >= 0);
});

test('サブインダストリーごとに作る：本番を1つずつ作ると、終わりの画面に、この会議日の本番の資料がまだできていないサブインダストリーを出し、そろったら統合版を案内する', () => {
  const {gas, g} = setup();
  const o = gas.get('MTG_OPTIONS');
  const meeting = g.mtgParseDate_('10/23', new Date());
  const parent = meetingFolders(gas, [yymmdd(meeting) + '_第5回会議']);
  o.combined.enabled = true;   // 統合版も、各サブインダストリーと同じ格納先（meetingFolders で設定）
  gas.promptAnswers = ['2', '10/23'];
  g.createBusinessMtgSummaries();
  const first = gas.alerts[gas.alerts.length - 1].message;
  assert.match(first, /^「新FMT2」：/);
  assert.doesNotMatch(first, /「新FMT」：/, '選んだシートだけ作る');
  assert.match(first, /この会議日の本番の資料が、まだできていないサブインダストリー（1件）：新FMT。すべてできたら、createBusinessMtgSummaries\(\) の終わりにこの画面で知らせます/);
  assert.deepStrictEqual(JSON.parse(g.PropertiesService.getDocumentProperties().getProperty('MTG_MEETINGS_新FMT2')).map(m => m.date), [meeting]);
  assert.strictEqual(g.PropertiesService.getDocumentProperties().getProperty('MTG_MEETINGS_新FMT'), null, '選ばなかったシートは記録しない');
  gas.promptAnswers = ['1', '10/23'];
  g.createBusinessMtgSummaries();
  assert.match(gas.alerts[gas.alerts.length - 1].message, /この会議日の本番の資料が、すべてのサブインダストリーでそろいました。統合版（全サブインダストリー）は、エディタで createBusinessMtgCombinedSummary\(\) を実行して作ってください/);
  gas.promptAnswers = ['10/23'];
  g.createBusinessMtgCombinedSummary();
  assert.match(gas.alerts[gas.alerts.length - 1].message, /「全サブインダストリー」（統合版）：/);
});

test('比べる時点を選ぶ：時点コピー（前々回の会議など）・会議日・日時のどれかと比べる（全シート共通）。前回と同じなら前回のまま。コピーに無いシートは変更の記録から', () => {
  const {gas, g, sheet} = setup();
  const [d9, d23, d30] = ['10/9', '10/23', '10/30'].map(text => g.mtgParseDate_(text, new Date()));
  gas.confirmAnswer = 'YES';
  gas.promptAnswers = ['1', '10/9'];
  g.createBusinessMtgSummaries();
  g.recordDiffEdit(gas.edit(sheet, 'F7', '受注見込み'));     // E社：前進（10/9 と 10/23 の間）
  gas.promptAnswers = ['1', '10/23'];
  g.createBusinessMtgSummaries();
  g.recordDiffEdit(gas.edit(sheet, 'J4', '10/24 定例'));      // B社：活動の更新（10/23 のあと）

  // 画面の候補：時点コピー（会議日ごと。シートの数も）
  const points = plain(g.getMeetingRunData('business', false).points);
  const copyOf = date => points.find(p => p.key.indexOf('copy:') === 0 && p.day === date);
  assert.match(copyOf(d9).label, /^\d{4}\/\d+\/\d+ \d{2}:\d{2}（資料作成時・会議日 10\/9）$/);
  assert.strictEqual(copyOf(d9).group, '時点コピー（その時点のシートの値と比べる）');
  assert.ok(copyOf(d23));

  // 前回（10/23 のコピー）と比べる：B社だけ
  const changed = point => g.mtgSummaries_(gas.ss, ['新FMT'], new Date(), false, d30, g.mtgResolvePoint_(point)).summaries[0];
  const auto = changed('');
  assert.deepStrictEqual(plain(auto.changes.map(label)), ['B社／EC立ち上げ']);
  assert.ok(!auto.previous.chosen);
  // 前回と同じコピーを選んだときは、比べるもの（コピー）は前回のままで、書き方は選んだ時点（「10/23比」。ほかのシートとそろえる。2026/12/17。前は「前回比」）
  const same = changed(copyOf(d23).key);
  assert.ok(same.previous.chosen && same.copy, '選んだ時点として書く');
  assert.deepStrictEqual(plain(same.changes.map(label)), ['B社／EC立ち上げ'], '比べるものは前回と同じ');
  assert.strictEqual(g.mtgVersus_(same).trim(), g.mtgShortDate_(same.previous.date) + '比');
  // 10/9 のコピーと比べる：E社の前進も出る。見出し・期間は「10/9」
  const s = changed(copyOf(d9).key);
  assert.deepStrictEqual(plain(s.changes.map(label).sort()), ['B社／EC立ち上げ', 'E社／販促DX']);
  assert.ok(s.previous.chosen && s.copy);
  assert.match(g.mtgPeriodText_(s), /^\d+\/\d+ \d{2}:\d{2} の時点コピー（資料作成時・会議日 10\/9）以降（選んだ時点）$/);
  assert.deepStrictEqual(plain([g.mtgVersus_(s), g.mtgPeriodShort_(s), g.mtgChangedLabel_(s), g.mtgCopyWord_(s)]),
    ['10/9比 ', '10/9以降', '10/9以降に変化のある案件', g.Utilities.formatDate(new Date(s.previous.cutoff), 'Asia/Tokyo', 'M/d HH:mm') + ' の時点コピー']);
  assert.match(JSON.stringify(g.mtgCoverSlide_(s).elements), /出典：「新FMT」シート・\d+\/\d+ \d{2}:\d{2} の時点コピーおよび変更履歴/);

  // 確かめの文：全シート共通。コピーに無いシート（新FMT2）は、その時刻から変更の記録で
  const check = g.checkMeetingRun('business', true, d30, ['新FMT', '新FMT2'], copyOf(d9).key).text;
  assert.match(check, /比べる時点：選んだ時点（全シート共通）/);
  assert.match(check, /・新FMT：選んだ時点：\d+\/\d+ \d{2}:\d{2} の時点コピー（資料作成時・会議日 10\/9）以降（その時点のコピーと比べる）/);
  assert.match(check, /・新FMT2：選んだ時点：.* の時点コピー（資料作成時・会議日 10\/9）以降（その時点のコピーと比べる）/, 'スプレッドシート全体のコピーなので、作らなかったシートもある');
  assert.match(g.checkMeetingRun('business', true, d30, ['新FMT'], '').text, /比べる時点：前回の会議（シートごと）\n対象期間\n・新FMT：前回会議（10\/23）の資料作成時/);

  // 日時を指定：その時刻から変更の記録で（コピーは使わない）
  const at = g.Utilities.formatDate(new Date(Date.now() - 3600000), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm');
  const timed = changed('at:' + at);
  assert.deepStrictEqual(plain([timed.previous.at, !!timed.copy, timed.since.getTime()]),
    [true, false, g.Utilities.parseDate(at, 'Asia/Tokyo', 'yyyy/MM/dd HH:mm').getTime()]);
  assert.match(g.checkMeetingRun('business', false, d30, ['新FMT'], 'at:' + at).text, /選んだ時点：\d+\/\d+ \d{2}:\d{2} 以降（変更の記録から）/);
  // 会議日：その日の 0時から
  assert.deepStrictEqual(plain([changed('date:' + d9).previous.scheduled, changed('date:' + d9).previous.cutoff]),
    [true, g.Utilities.parseDate(d9, 'Asia/Tokyo', 'yyyy/MM/dd').getTime()]);
  // 今より後・分からない時点・記録の無いコピーは止める
  assert.throws(() => g.checkMeetingRun('business', false, d30, ['新FMT'], 'at:2999/01/01 00:00'), /比べる時点は、今より前を選んでください。/);
  assert.throws(() => g.checkMeetingRun('business', false, d30, ['新FMT'], 'at:2026/10/01'), /比べる時点「at:2026\/10\/01」が分かりません。/);
  assert.throws(() => g.checkMeetingRun('business', false, d30, ['新FMT'], 'copy:nothing'), /比べる時点（時点コピー）が見つかりません/);

  // 画面から作る：選んだ時点は区切って続けても使う（仕事に残す）。終わりの知らせには、比べたコピー
  gas.runPoint = data => data.points.find(p => p.key.indexOf('copy:') === 0 && p.day === d9).key;
  gas.promptAnswers = ['1', '10/30'];
  g.previewBusinessMtgSummaries();
  const done = gas.alerts[gas.alerts.length - 1].message;
  assert.match(done, /変化は「時点コピー_.*（資料作成時・会議日 \d{4}-10-09）」と比べました。/);
  assert.match(done, /（変化のある案件 2・/);
});

test('時点コピーの保存先のフォルダから選ぶ：記録に無いコピー（日次・前の名前）も候補に出し、選ぶと開いてシートを確かめる。開けなければ止める', () => {
  const {gas, g, sheet} = setup();
  const now = Date.now();
  // 日次のコピー（2日前）と、前の名前（会議時点のコピー）のコピー
  const daily = g.mtgSaveCopy_(gas.ss, new Date(now - 2 * 86400000), g.mtgCopyNote_('daily'));
  assert.match(daily.title, /^時点コピー_\d{4}-\d{2}-\d{2} \d{2}:\d{2}（日次）$/);
  const old = g.mtgSaveCopy_(gas.ss, new Date(now - 5 * 86400000), '');
  const oldTitle = old.title.replace('時点コピー_', '会議時点のコピー_') + '（会議日 2026-10-09）';   // 前の版のタイトル
  gas.created.find(book => book.getId() === old.id).name = oldTitle;
  gas.driveFiles.find(f => f.id === old.id).name = oldTitle;
  const parsed = plain(g.mtgListCopies_().map(c => [c.id, c.kind, c.meeting]));
  assert.deepStrictEqual(parsed, [[daily.id, 'daily', ''], [old.id, 'meeting', '2026/10/09']]);
  const points = plain(g.getMeetingRunData('business', false).points);
  const dailyPoint = points.find(p => p.key === 'copy:' + daily.id);
  assert.match(dailyPoint.label, /^\d{4}\/\d+\/\d+ \d{2}:\d{2}（日次）$/, '記録に無いコピーはシートの数を出さない');
  assert.match(points.find(p => p.key === 'copy:' + old.id).label, /（資料作成時・会議日 10\/9）$/, '前の名前のコピーも出す');

  // 日次のコピーと比べる：そのあとの変更が出る。シートはコピーを開いて確かめる
  g.recordDiffEdit(gas.edit(sheet, 'F7', '受注見込み'));
  const point = g.mtgResolvePoint_('copy:' + daily.id);
  assert.deepStrictEqual(plain([point.copyKind, point.sheets.filter(n => /^新FMT/.test(n))]), ['daily', ['新FMT', '新FMT2']]);
  const meeting = g.mtgParseDate_('10/30', new Date());
  const s = g.mtgSummaries_(gas.ss, ['新FMT'], new Date(), false, meeting, point).summaries[0];
  assert.ok(s.copy && s.previous.copyKind === 'daily');
  assert.match(g.mtgPeriodText_(s), /^\d+\/\d+ \d{2}:\d{2} の時点コピー（日次）以降（選んだ時点）$/);
  assert.ok(s.changes.some(c => label(c) === 'E社／販促DX'));
  assert.match(g.checkMeetingRun('business', false, meeting, ['新FMT2'], 'copy:' + daily.id).text, /・新FMT2：選んだ時点：.*（日次）以降（その時点のコピーと比べる）/);
  // 前の版の値だけのコピー（そのとき選んだシートだけ）：コピーに無いシートは、その時刻から変更の記録で比べる
  const oldBook = gas.created.find(book => book.getId() === old.id);
  oldBook.deleteSheet(oldBook.getSheetByName('新FMT2'));
  assert.match(g.checkMeetingRun('business', false, meeting, ['新FMT2'], 'copy:' + old.id).text,
    /・新FMT2：選んだ時点：.*（資料作成時・会議日 10\/9）以降（その時点のコピーにこのシートが無いため、変更の記録から）/);
  // 開けないコピーは止める
  gas.unopenable = [daily.id];
  assert.throws(() => g.mtgResolvePoint_('copy:' + daily.id), /選んだ時点コピー（.*（日次））を開けません/);
});

test('日次の時点コピー：installDailySheetCopy() でトリガーを1つだけ作り（毎日 5時台）、saveDailySheetCopy() で追跡シートを保存して古い日次のコピーをゴミ箱に移す（資料作成時・基準は残す）', () => {
  const {gas, g} = setup();
  g.installDailySheetCopy();
  g.installDailySheetCopy();
  const triggers = gas.triggers.filter(t => t.getHandlerFunction() === 'saveDailySheetCopy');
  assert.strictEqual(triggers.length, 1);
  assert.deepStrictEqual(plain(triggers[0].options), {everyDays: 1, atHour: 5, inTimezone: 'Asia/Tokyo'});
  assert.match(gas.alerts[gas.alerts.length - 1].message, /すでに始めています/);
  // 古い日次（100日前）・古い資料作成時のコピーと、新しい日次
  const now = Date.now();
  const oldDaily = g.mtgSaveCopy_(gas.ss, new Date(now - 100 * 86400000), g.mtgCopyNote_('daily'));
  const oldMeeting = g.mtgSaveCopy_(gas.ss, new Date(now - 100 * 86400000), g.mtgCopyNote_('meeting', '2026/07/10'));
  const copy = g.saveDailySheetCopy();
  assert.match(copy.title, /（日次）$/);
  assert.deepStrictEqual(plain(gas.created.find(b => b.getId() === copy.id).getSheets().map(sh => sh.getName())), plain(gas.ss.getSheets().map(sh => sh.getName())),
    'スプレッドシート全体');
  assert.ok(gas.trashed.indexOf(oldDaily.id) >= 0, '古い日次はゴミ箱へ');
  assert.ok(gas.trashed.indexOf(oldMeeting.id) < 0, '資料作成時のコピーは残す');
  assert.deepStrictEqual(plain(g.mtgListCopies_().map(c => c.id)), [copy.id, oldMeeting.id]);
  // reinstallDiffTriggers() でも日次のトリガーは残る。やめるとトリガーを外す（コピーは残す）
  g.reinstallDiffTriggers();
  assert.strictEqual(gas.triggers.filter(t => t.getHandlerFunction() === 'saveDailySheetCopy').length, 1);
  g.uninstallDailySheetCopy();
  assert.strictEqual(gas.triggers.filter(t => t.getHandlerFunction() === 'saveDailySheetCopy').length, 0);
  assert.match(gas.alerts[gas.alerts.length - 1].message, /日次の時点コピーをやめました（保存したコピーは残しています）。/);
});

test('計画に対する積み上げ：今年度の売上開始月ごとの期待値を、確度（ステータスの「-」の前）で塗り分けて積み上げ、計画（400）と比べる。時期未定・今年度より前・来年度以降・失注は除いて右に参考の棒（保留も積み上げる）', () => {
  const {gas, g} = setup();
  const c = gas.get('MTG_OPTIONS').colors;
  const o = gas.get('MTG_OPTIONS').plan;
  const now = new Date(Date.UTC(2026, 9, 19, 3));   // 2026/10/19（今年度は 2026/4〜2027/3）
  const date = (y, m) => new gas.Date(Date.UTC(y, m - 1, 1, -9 + 12));
  // 売上開始月：月の分かる書き方を読む（シートで FY26 の売上を集計している式と同じ。2026/11/24 から）
  const months = {
    '2026/12': {y: 2026, m: 12}, '2026/9': {y: 2026, m: 9}, '2026/09': {y: 2026, m: 9}, '26/09': {y: 2026, m: 9}, '27/1': {y: 2027, m: 1},
    '2026年9月': {y: 2026, m: 9}, '2026年10月頃': {y: 2026, m: 10}, '2026年10頃': null, '2026-10': {y: 2026, m: 10}, '2026.10': {y: 2026, m: 10}, '2026/10/15': {y: 2026, m: 10},
    ' 2026/11 ': {y: 2026, m: 11}, '2026/13': null, '2026/10以降': null, '2026/10（未定）': null, '未定': null, '不明': null, 'FY26後半期': null,
    '2026年度': null, '26下期': null, '10/15': null, '': null
  };
  Object.keys(months).forEach(text => assert.deepStrictEqual(plain(g.mtgPlanMonth_(text)), months[text], '「' + text + '」'));
  assert.deepStrictEqual(plain(g.mtgPlanMonth_(date(2026, 9))), {y: 2026, m: 9}, '日付');
  assert.deepStrictEqual(plain(g.mtgPlanMonth_(46296)), {y: 2026, m: 10}, '日付のシリアル値（2026/10/01）');
  assert.strictEqual(g.mtgPlanMonth_(12), null, '2000〜2099年の範囲でない数値は日付とみなさない');
  assert.deepStrictEqual(['A-受注済み(100%)', 'C-提案中(50%)', '創注-仮検討(10%)', 'Ｂ－クロージング中(70%)', '受注', ''].map(g.mtgPlanRank_),
    ['A', 'C', '創注', 'B', '未設定', '未設定']);
  const deal = (status, kind, weighted, month) => ({status, kind, weighted, planMonth: month ? g.mtgPlanMonth_(month) : null});
  const deals = [
    deal('B-クロージング中(70%)', 'active', 35, '2026/10'),
    deal('C-提案中(50%)', 'active', 15, '2026/10'),
    deal('A-受注済み(100%)', 'won', 20, '2027/03'),
    deal('創注-仮検討(10%)', 'active', 1, '2027/03'),
    deal('提案中', 'active', 4, '2026/06'),          // 確度の分からないステータスは「未設定」
    deal('D-ヒアリング中(20%)', 'active', null, '2026/12'),   // 期待値が空は 0
    deal('C-提案中(50%)', 'active', 6, 'FY26後半期'),  // 月の無い書き方（時期未定）
    deal('D-ヒアリング中(20%)', 'active', 8, '2026/03'),   // 今年度より前
    deal('C-提案中(50%)', 'active', 9, '2027/05'),     // 来年度以降
    deal('失注', 'lost', 0, '2026/10'),
    deal('保留', 'hold', 3, '2026/11')                // 保留も積み上げる（2026/11/05 から。除くのは失注だけ）
  ];
  const p = plain(g.mtgPlanOf_(deals, '新FMT', now, {weighted: true, startMonth: true}));
  assert.deepStrictEqual([p.plan, p.total, p.missing], [400, 78, 1]);
  assert.deepStrictEqual([p.undated, p.before, p.after, p.excluded], [{count: 1, value: 6, values: {C: 6}, counts: {C: 1}},
    {count: 1, value: 8, values: {D: 8}, counts: {D: 1}}, {count: 1, value: 9, values: {C: 9}, counts: {C: 1}},
    {count: 1, value: 0, values: {'未設定': 0}, counts: {'未設定': 1}}]);
  assert.deepStrictEqual(p.months.map(m => [m.y + '/' + m.m, m.total]).filter(m => m[1]), [['2026/6', 4], ['2026/10', 50], ['2026/11', 3], ['2027/3', 21]]);
  assert.deepStrictEqual(p.months[6].values, {B: 35, C: 15});
  assert.deepStrictEqual(p.byRank, {A: 20, B: 35, C: 15, D: 0, '創注': 1, '未設定': 7});

  const slide = plain(g.mtgPlanSlide_(p, now));
  assert.strictEqual(slide.title, '計画に対する積み上げ');
  assert.strictEqual(slide.lead, '今年度（26/4〜27/3）の期待値の積み上げは 78百万円。計画 400百万円に対して ▲322（達成率 20%）。\n' +
    '最大は10月の 50（積み上げの 64%）、確度A・B は 55（71%）。積み上げに含まない 4件（23）は右に表示。' +
    '期待値が空・数値でない 1件は 0 として数えた。');
  const roles = role => roleOf(slide, role);
  // 月の段は前の月までの積み上げから浮かせ、確度の順（A が下）に塗り分ける。合計は確度別。計画は白地に枠、不足は灰色の点線
  const oct = roles('plan-month').filter(el => el.fill === o.ranks[1].color || el.fill === o.ranks[2].color);
  assert.strictEqual(oct.length, 2);
  assert.ok(oct[0].y > oct[1].y && oct[0].fill === o.ranks[1].color, 'B（確度が高い）が下、C が上');
  const jun = roles('plan-month').find(el => el.fill === o.otherColor);
  assert.ok(Math.abs(oct[0].y + oct[0].h - jun.y) < 0.01, '10月は6月までの積み上げ（4）の高さから');
  assert.deepStrictEqual(roles('plan-total').map(el => el.fill), [o.ranks[0].color, o.ranks[1].color, o.ranks[2].color, o.ranks[4].color, o.otherColor]);
  assert.deepStrictEqual(roles('plan-plan').map(el => [el.fill, el.line]), [[c.white, c.dark]]);
  assert.deepStrictEqual(roles('plan-gap').map(el => [el.fill, el.dash]), [[c.graySoft, true]]);
  assert.deepStrictEqual(roles('plan-value').map(el => el.text), ['+4', '+50', '+3', '+21', '78', '400', '▲322', '6', '8', '9', '0']);
  assert.deepStrictEqual(roles('plan-label').map(el => el.text), ['26/4月', '5月', '6月', '7月', '8月', '9月', '10月', '11月', '12月', '27/1月', '2月', '3月',
    '合計', '計画', '不足', '時期未定\n1件', '〜26/3\n1件', '27/4〜\n1件', '失注\n1件']);
  // 積み上げに含まない案件：区切りの線の右に、0 から確度別の棒（3月と合計の数は、横に重なるときは合計を1行上げる）
  const divider = roles('plan-divider')[0];
  assert.ok(divider && roles('plan-aside').every(el => el.x > divider.x) && roles('plan-label').slice(0, 15).every(el => el.x < divider.x));
  assert.deepStrictEqual(roles('plan-aside').map(el => el.fill), [o.ranks[2].color, o.ranks[3].color, o.ranks[2].color], '失注（期待値 0）の棒は無い');
  const axis = roles('plan-aside').map(el => el.y + el.h);
  assert.ok(axis.every(v => Math.abs(v - axis[0]) < 0.01), '参考の棒は 0 から');
  assert.strictEqual(roles('plan-aside-title')[0].text, '積み上げに含まない（参考）');
  assert.deepStrictEqual(roles('legend').filter(el => el.text).map(el => el.text), ['A', 'B', 'C', 'D', '創注', '未設定', '計画']);
  assert.deepStrictEqual(roles('plan-line').map(el => [el.type, el.dash, el.h]), [['line', true, 0]], '計画の高さの横線（点線）');
  // 直線は Slides の createLine と点線（DASH）の線の書式で作る
  const lineRequests = plain(g.mtgSlideRequests_({title: 'x', elements: roles('plan-line')}, 'page_plan', 0));
  const created = lineRequests.find(r => r.createLine).createLine;
  assert.deepStrictEqual([created.lineCategory, created.elementProperties.size.height.magnitude > 0], ['STRAIGHT', true]);
  const lineProps = lineRequests.find(r => r.updateLineProperties).updateLineProperties;
  assert.deepStrictEqual([lineProps.objectId, lineProps.lineProperties.dashStyle, lineProps.fields], [created.objectId, 'DASH', 'lineFill,weight,dashStyle']);
  const S = gas.get('MTG_SLIDE');
  slide.elements.forEach(el => assert.ok(el.x >= 0 && el.x + el.w <= S.width + 0.01 && el.y + el.h <= S.bottom + 0.01, 'ページに入る：' + (el.text || el.role)));
  // 計画を超えたら「超過」
  const over = plain(g.mtgPlanSlide_(Object.assign({}, p, {plan: 50}), now));
  assert.deepStrictEqual([roleOf(over, 'plan-label')[14].text, roleOf(over, 'plan-gap')[0].fill], ['超過', c.up]);
  // 列が無ければ「データなし」と理由
  const lacking = plain(g.mtgPlanSlide_(g.mtgPlanOf_(deals, '新FMT', now, {weighted: true, startMonth: false}), now));
  assert.deepStrictEqual(roleOf(lacking, 'gap').map(el => el.text), ['データなし\nシートに「売上開始月」の列が無い']);

  // シートごとの計画（plans）と、統合版（計画は合計。月・確度ごとに足す）
  o.plans = {'新FMT2': 500};
  const p2 = plain(g.mtgPlanOf_(deals.slice(0, 2), '新FMT2', now, {weighted: true, startMonth: true}));
  assert.strictEqual(p2.plan, 500);
  const merged = plain(g.mtgMergePlans_([p, p2]));
  assert.deepStrictEqual([merged.plan, merged.total, merged.months[6].values, merged.byRank.B, merged.excluded.count], [900, 128, {B: 70, C: 30}, 70, 1]);
  assert.deepStrictEqual([merged.undated, merged.after.values], [{count: 1, value: 6, values: {C: 6}, counts: {C: 1}}, {C: 9}]);
  assert.strictEqual(plain(g.mtgPlanSlide_(merged, now, '全サブインダストリー')).title, '計画に対する積み上げ（全サブインダストリー）');

  // 統合版の2ページ目：サブインダストリー別（シートの順。棒は確度別、計画は点線。右に積み上げ・達成率・計画との差・達成率（A＋B）・計画との差（A＋B）・確度A・B・時期未定。いちばん下に合計）
  const subs = [
    {name: '低い', plan: plain(g.mtgPlanOf_(deals, '低い', now, {weighted: true, startMonth: true}))},
    {name: '高い', plan: plain(g.mtgPlanOf_([deal('A-受注済み(100%)', 'won', 300, '2026/12'), deal('B-クロージング中(70%)', 'active', 140, '2027/01')],
      '高い', now, {weighted: true, startMonth: true}))},
    {name: '列なし', plan: plain(g.mtgPlanOf_(deals, '列なし', now, {weighted: true, startMonth: false}))}
  ];
  const bySub = plain(g.mtgPlanBySubSlide_(subs, now));
  assert.strictEqual(bySub.title, '計画に対する積み上げ（サブインダストリー別）');
  assert.strictEqual(bySub.lead, 'シートの順。計画に届いているのは 2のうち 1（A＋Bでは 1）。最も低いのは 低い（20%）。\n' +
    '時期未定：売上開始月が空・読めない案件の期待値（積み上げに含まない）。');
  assert.deepStrictEqual(roleOf(bySub, 'plan-sub-name').map(el => el.text), ['低い', '高い', '合計'], 'シートの順（達成率の順に並べ替えない）');
  const values = roleOf(bySub, 'plan-sub-value').map(el => el.text);
  assert.deepStrictEqual(values, ['78', '20%', '▲322', '14%', '▲345', '71%', '6（1件）', '440', '110%', '+40', '110%', '+40', '100%', '—', '518', '65%', '▲282', '62%', '▲305', '96%', '6（1件）']);
  assert.strictEqual(roleOf(bySub, 'plan-sub-plan').length, 2, '計画の点線は合計の行には引かない');
  assert.ok(roleOf(bySub, 'plan-sub-plan').every(el => el.type === 'line' && el.dash));
  const bars = roleOf(bySub, 'plan-sub-bar');
  assert.deepStrictEqual(bars.slice(0, 2).map(el => el.fill), [o.ranks[0].color, o.ranks[1].color], '確度の高い順に左から');
  assert.strictEqual(roleOf(bySub, 'plan-sub-gap')[0].text, 'データなし：列なし（シートに「売上開始月」の列が無い）');
  bySub.elements.forEach(el => assert.ok(el.x >= 0 && el.x + el.w <= S.width + 0.01 && el.y + el.h <= S.bottom + 0.01, 'ページに入る：' + (el.text || el.role)));

  // 資料：サマリーの次のページ。使わない設定なら出さない
  const s = summarize(g, '新FMT');
  assert.strictEqual(plain(g.mtgSlides_(s))[2].title, '計画に対する積み上げ');
  o.enabled = false;
  assert.ok(!plain(g.mtgSlides_(s)).some(sl => sl.title === '計画に対する積み上げ'));
  assert.ok(!plain(g.mtgCombinedSlides_([s], '2026/10/23', true)).some(sl => /^計画に対する積み上げ/.test(sl.title)));
});

/* ---------------- RXシナリオ構成（J列。複数選択） ---------------- */

/** 2つのシートに「RXシナリオ構成」「RXシナリオ構成（サービス）」の列（P列。プルダウンの選択肢 X・Y・W）を足し、案件に選ぶ */
function withScenario(gas, g) {
  ['新FMT', '新FMT2'].forEach(name => {
    const sheet = gas.ss.getSheetByName(name);
    // 本物は、シートによって見出しが「RXシナリオ構成」か「RXシナリオ構成（サービス）」（columnAliases）。どちらでも読む
    gas.asUser(() => sheet.getRange(2, 16).setValue(name === '新FMT' ? 'RXシナリオ構成' : 'RXシナリオ構成（サービス）'));
    sheet.getRange('P3:P20').setDataValidation(g.SpreadsheetApp.newDataValidation().requireValueInList(['X', 'Y', 'W'], true).build());
  });
  const a = gas.ss.getSheetByName('新FMT');
  gas.asUser(() => {
    a.getRange('P3').setValue('X, Y');          // A社（10）：2つ
    a.getRange('P5').setValue('X');             // C社（5）：単独
    a.getRange('P7').setValue('Y, Z\nY');       // E社（40）：選択肢に無い Z も。同じものは1つ
    gas.ss.getSheetByName('新FMT2').getRange('P3').setValue('X');   // A社（10）：単独
  });
}

test('mtgScenarioList_：プルダウンの複数選択（「A, B」）・改行で区切り、同じものは1つ。読点は選択肢の名前の一部として切らない', () => {
  const {g} = setup({edits: false});
  assert.deepStrictEqual(plain(g.mtgScenarioList_('ID-POS分析, アプリ・CRM')), ['ID-POS分析', 'アプリ・CRM']);
  assert.deepStrictEqual(plain(g.mtgScenarioList_(' A ,B\nA，C ')), ['A', 'B', 'C']);
  assert.deepStrictEqual(plain(g.mtgScenarioList_('店頭、販促')), ['店頭、販促']);
  assert.deepStrictEqual(plain(g.mtgScenarioList_('')), []);
  assert.deepStrictEqual(plain(g.mtgScenarioList_(null)), []);
});

test('RXシナリオ構成の集計：按分（複数選んだ案件は等分。合計は期待値合計と一致）・関与（重複あり）・件数・単独・未設定・組み合わせ。進行中の案件だけ', () => {
  const {gas, g} = setup({edits: false});
  withScenario(gas, g);
  const data = g.mtgScenarioData_(gas.ss, ['新FMT', '新FMT2']);
  assert.deepStrictEqual(plain(data.withColumn), ['新FMT', '新FMT2']);
  assert.deepStrictEqual(plain(data.options), ['X', 'Y', 'W', 'Z'], 'プルダウンの順。選択肢に無い値はあとに足す');
  assert.ok(!data.deals.some(d => d.customer === 'B社'), '受注（終わった案件）は除く');
  const t = plain(g.mtgScenarioTotals_(data));
  assert.deepStrictEqual([t.total, t.count, t.blank], [68, 6, 1], '期待値が空の D社は 0 として数える');
  const pick = item => [item.key, item.share, item.full, item.count, item.solo];
  assert.deepStrictEqual(t.items.map(pick), [
    ['Y', 25, 50, 2, 0],       // A社 10/2 + E社 40/2
    ['X', 20, 25, 3, 2],       // A社 10/2 + C社 5 + 新FMT2 A社 10
    ['Z', 20, 40, 1, 0],
    ['W', 0, 0, 0, 0],         // 選ばれていない選択肢も 0 で出す
    ['未設定', 3, 3, 2, 2]      // D社（0）・F社（3）。いちばん下
  ]);
  assert.strictEqual(t.items.reduce((sum, item) => sum + item.share, 0), t.total, '按分の合計は期待値合計と一致');
  assert.ok(t.items.reduce((sum, item) => sum + item.full, 0) > t.total, '関与は重複して数える');
  assert.deepStrictEqual(t.items[1].bySheet, {新FMT: 10, 新FMT2: 10});
  assert.deepStrictEqual(t.combos.map(cb => [cb.key, cb.size, cb.count, cb.value]), [['Y＋Z', 2, 1, 40], ['X', 1, 2, 15], ['X＋Y', 2, 1, 10]],
    '組み合わせの名前はプルダウンの順でつなぐ。期待値の大きい順');

  // 列が無いシートは除く
  const sheet = gas.ss.getSheetByName('新FMT2');
  gas.asUser(() => sheet.getRange(2, 16).setValue(''));
  const one = g.mtgScenarioData_(gas.ss, ['新FMT', '新FMT2']);
  assert.deepStrictEqual(plain([one.withColumn, one.withoutColumn]), [['新FMT'], ['新FMT2']]);
});

test('RXシナリオ構成別の期待値の資料：表紙・全体（横棒・按分・関与・件数・単独）・サブインダストリー別（行の合計は期待値合計）・組み合わせ。ページに入る', () => {
  const {gas, g} = setup({edits: false});
  withScenario(gas, g);
  const data = g.mtgScenarioData_(gas.ss, ['新FMT', '新FMT2']);
  const t = g.mtgScenarioTotals_(data);
  const slides = plain(g.mtgScenarioSlides_(data, t, new Date()));
  assert.deepStrictEqual(slides.map(sl => sl.title), ['表紙', 'RXシナリオ構成別の期待値（全サブインダストリー）',
    'RXシナリオ構成別の期待値（サブインダストリー別）', 'RXシナリオ構成別の期待値（組み合わせ）']);
  assert.match(slides[0].template.subtitle, /参考資料【試作】$/);
  const bars = slides[1];
  assert.match(leadOf(bars), /^進行中案件 6件・期待値 68百万円を、RXシナリオ構成ごとに集計（按分の大きい順）。按分：複数選んだ案件（2件）は選んだ数で等分（合計＝期待値）。関与：/);
  assert.deepStrictEqual(roleOf(bars, 'scenario-name').map(el => el.text), ['Y', 'X', 'Z', 'W', '未設定']);
  assert.deepStrictEqual(roleOf(bars, 'scenario-value').slice(0, 4).map(el => el.text), ['25', '50', '2件', '0件']);
  assert.deepStrictEqual(roleOf(bars, 'scenario-value').slice(-4).map(el => el.text), ['3', '3', '2件', '—'], '未設定に単独は無い');
  const table = slides[2].elements.find(el => el.type === 'table');
  assert.deepStrictEqual(table.rows[0].cells.map(cell => cell.text.replace(/\n/g, '')), ['サブインダストリー', 'Y', 'X', 'Z', 'W', '未設定', '合計']);
  assert.deepStrictEqual(table.rows.slice(1).map(r => r.cells.map(cell => cell.text)), [
    ['新FMT', '25', '10', '20', '—', '3', '58'],
    ['新FMT2', '—', '10', '—', '—', '—', '10'],
    ['合計', '25', '20', '20', '—', '3', '68']
  ]);
  const combos = slides[3].elements.find(el => el.type === 'table');
  assert.deepStrictEqual(combos.rows.slice(1).map(r => r.cells.slice(0, 3).map(cell => cell.text)), [['Y＋Z', '1件', '40'], ['X', '2件', '15'], ['X＋Y', '1件', '10']]);
  assert.match(combos.rows[2].cells[3].text, /^新FMT2／A社／アプリ刷新|A社／アプリ刷新（新FMT2）/, '主な案件は期待値の大きい順・シート名つき');
  const S = gas.get('MTG_SLIDE');
  slides.slice(1).forEach(sl => {
    // ページの下の区切り線・出典・ページ番号（共通の枠）は除く
    sl.elements.filter(el => el.type !== 'table' && el.y < S.bottom).forEach(el => assert.ok(el.x >= 0 && el.x + el.w <= S.width + 0.01 && el.y + el.h <= S.bottom + 0.01,
      sl.title + '：' + (el.text || el.role)));
    sl.elements.filter(el => el.type === 'table').forEach(tb => assert.ok(S.top + tb.rows.reduce((sum, r) => sum + r.h, 0) <= S.bottom + 0.1, sl.title));
  });

  // 組み合わせが多ければ上位 scenario.combos 件まで・続きのページ。選んだ案件が無ければ空の表に理由
  const many = Object.assign({}, plain(t), {combos: Array.from({length: 20}, (_, i) => ({key: 'C' + i, size: 1, count: 1, value: 20 - i,
    deals: [{sheet: '新FMT', customer: '得意先' + i, project: '案件', weighted: 20 - i}]}))});
  const pages = plain(g.mtgScenarioCombosSlides_(many));
  assert.strictEqual(pages.reduce((sum, p) => sum + p.elements[0].rows.length - 1, 0), 15);
  assert.match(pages[0].lead, /期待値の大きい順に 15件（全 20通り）。$/);
  const none = plain(g.mtgScenarioCombosSlides_(Object.assign({}, many, {combos: []})));
  assert.strictEqual(none[0].lead, 'RXシナリオ構成を選んだ進行中の案件なし。');
});

test('createBusinessMtgScenarioSummary：シートを選び、確かめてから、保存先のフォルダに試作の PDF を作る（会議日の記録は変えない）。列が無ければ止める', () => {
  const {gas, g} = setup({edits: false});
  const props = g.PropertiesService.getDocumentProperties();
  // 列が無ければ止める（何も作らない）
  gas.promptAnswers = [''];
  assert.throws(() => g.createBusinessMtgScenarioSummary(), /選んだシートに「RXシナリオ構成」か「RXシナリオ構成（サービス）」の列がありません/);
  assert.strictEqual(gas.decks.length, 0);

  withScenario(gas, g);
  const before = props.getProperty('MTG_MEETINGS_新FMT');
  // 「いいえ」なら作らない
  gas.promptAnswers = [''];
  gas.confirmAnswer = 'NO';
  g.createBusinessMtgScenarioSummary();
  assert.strictEqual(gas.decks.length, 0);
  gas.confirmAnswer = 'YES';
  gas.promptAnswers = ['1'];
  g.createBusinessMtgScenarioSummary();
  const confirm = gas.alerts[gas.alerts.length - 2].message;
  assert.match(confirm, /^RXシナリオ構成別の期待値の資料（試作）を作ります。\n\n・対象：新FMT（進行中の案件 5件・期待値 58百万円）\n・シナリオ：Y・Z・X・W\n・未設定：2件\n/);
  assert.match(gas.decks[gas.decks.length - 1].title, /^\d{8}_RXシナリオ構成別の期待値_試作$/);
  assert.ok(gas.driveFiles.some(f => /^\d{8}_RXシナリオ構成別の期待値_試作\.pdf$/.test(f.name)), 'PDF を作る');
  assert.match(gas.alerts[gas.alerts.length - 1].message, /^RXシナリオ構成別の期待値の資料（試作）を作りました：\d{8}_RXシナリオ構成別の期待値_試作\.pdf（4ページ）/);
  assert.strictEqual(props.getProperty('MTG_MEETINGS_新FMT'), before, '会議日の記録は変えない');
});

test('期待値上位案件・Appendix（停滞案件・入力内容のチェック）：RXシナリオ構成の列があれば、案件名の下に小さくシナリオの番号（空なら「未入力」）と、見出しに「／シナリオNo」。列が無ければ今のまま', () => {
  const {gas, g} = setup({edits: false});
  const page = s => plain(g.mtgSlides_(s)).find(sl => sl.title === '期待値上位案件の状況・課題').elements.find(el => el.type === 'table');
  const before = page(summarize(g, '新FMT'));
  assert.ok(before.rows.slice(1).every(r => r.cells[0].text.split('\n').length === 2), '列が無ければ2行のまま');
  withScenario(gas, g);
  const s = summarize(g, '新FMT');
  assert.strictEqual(s.scenarioColumn, true);
  const cells = page(s).rows.slice(1).map(r => r.cells[0]);
  const line = customer => cells.find(cell => cell.text.startsWith(customer)).text.split('\n')[2];
  assert.deepStrictEqual([line('E社'), line('A社'), line('C社')], ['Y・Z', 'X・Y', 'X']);
  assert.strictEqual(line('F社'), '未入力');
  assert.strictEqual(page(s).rows[0].cells[0].text, '得意先／案件名／\nシナリオNo', '見出しにも「／シナリオNo」');
  assert.strictEqual(before.rows[0].cells[0].text, '得意先／案件名', '列が無ければ見出しも今のまま');
  // 番号だけ（「01-05.バックオフィス業務PF」→「01-05」）
  assert.deepStrictEqual(['01-05.バックオフィス業務PF', '01-04.顧客情報活用パッケージ'].map(g.mtgScenarioNumber_), ['01-05', '01-04']);
  const cell = g.mtgDealScenarioCell_(s, {customer: 'ユニクロ', project: 'チラシ制作事務局', scenarios: ['01-05.バックオフィス業務PF', '01-09.顧客分析パッケージ']}, 120);
  assert.strictEqual(cell.text, 'ユニクロ\nチラシ制作事務局\n01-05・01-09');
  // Appendix：停滞案件・入力内容のチェックの表も同じ
  const slides = plain(g.mtgSlides_(s));
  const T = gas.get('MTG_TITLES');
  let checked = 0;
  [T.stalled, T.alerts].forEach(title => {
    const table = slides.filter(sl => String(sl.title).indexOf(title) === 0).map(sl => sl.elements.find(el => el.type === 'table')).filter(t => t && t.rows.length > 1)[0];
    if (!table) return;
    checked++;
    const k = table.rows[0].cells.findIndex(x => /^得意先／案件名/.test(x.text));
    assert.strictEqual(table.rows[0].cells[k].text, '得意先／案件名／\nシナリオNo', title + 'の見出し');
    table.rows.slice(1).forEach(r => assert.strictEqual(r.cells[k].text.split('\n').length, 3, title + 'の行：' + r.cells[k].text));
  });
  assert.ok(checked >= 1, 'Appendix の表を確かめた');
});

/* ---------------- 出力先（スクリプトのプロパティ） ---------------- */

test('出力先はスクリプトのプロパティで指定できる：保存先 MTG_SAVE_FOLDER・時点コピー MTG_COPY_FOLDER（あればコードの設定より優先。URL か ID。読めない値は止める）', () => {
  const {gas, g} = setup({edits: false});
  const props = g.PropertiesService.getScriptProperties();
  props.setProperty('MTG_SAVE_FOLDER', 'https://drive.google.com/drive/folders/SaveFolder00001?usp=sharing');
  assert.strictEqual(g.mtgFolder_(gas.ss).getId(), 'SaveFolder00001');
  props.setProperty('MTG_COPY_FOLDER', 'CopyFolder00001');
  g.mtgSaveCopy_(gas.ss, new Date(), '');
  assert.deepStrictEqual(plain(gas.driveCopies.map(c => c.folder)), ['CopyFolder00001']);
  assert.strictEqual(gas.driveFolders.length, 0, 'フォルダは作らない');
  gas.missingFolders = ['SaveFolder00001'];
  assert.throws(() => g.mtgFolder_(gas.ss), /保存先のフォルダ（ID：SaveFolder00001）を開けません。.*（スクリプトのプロパティ「MTG_SAVE_FOLDER」）/);
  props.setProperty('MTG_SAVE_FOLDER', '会議のフォルダ');
  assert.throws(() => g.mtgFolder_(gas.ss), /保存先の設定（スクリプトのプロパティ「MTG_SAVE_FOLDER」）の値「会議のフォルダ」を、フォルダの URL か ID として読めません/);
  // 空にすればコードの設定に戻る
  props.deleteProperty('MTG_SAVE_FOLDER');
  gas.missingFolders = [];
  assert.strictEqual(g.mtgFolder_(gas.ss).getId(), gas.get('MTG_OPTIONS').folderId);
});

test('事前資料の格納先は全サブインダストリー共通の1つ（スクリプトのプロパティ MTG_MEETING_FOLDER → MTG_OPTIONS.meetingFolder）。その中の会議日のフォルダに、全サブインダストリーの資料を格納する', () => {
  const {gas, g} = setup({edits: false});
  const props = g.PropertiesService.getScriptProperties();
  const meeting = g.mtgParseDate_('10/23', new Date());
  meetingFolders(gas, []);
  assert.strictEqual(g.mtgMeetingFolderSetting_().where, 'MeetingSummary.gs の MTG_OPTIONS.meetingFolder');
  // 2つのシートの本番の資料：同じ会議日のフォルダ（1つだけ作る）に入る
  gas.promptAnswers = ['', '10/23'];
  g.createBusinessMtgSummaries();
  const folders = gas.driveFolders.filter(f => f.parent === 'SubIndustryFolder0001');
  assert.deepStrictEqual(folders.map(f => f.name), [yymmdd(meeting) + '_RX Business Meeting_第1回'], '会議日のフォルダは1つ（サブインダストリーごとのフォルダは作らない）');
  assert.deepStrictEqual(gas.driveFiles.filter(f => f.folder === folders[0].id).map(f => f.name.replace(/^\d+_/, '')).sort(),
    ['新FMT2_RX Business Meeting用資料.pdf', '新FMT_RX Business Meeting用資料.pdf']);
  // 前の版のシートごとのプロパティ・DIFF_RULES の meetingFolder は使わない
  props.setProperty('MTG_MEETING_FOLDER_新FMT', 'OldSubFolder0001');
  gas.get('DIFF_RULES')['新FMT'].meetingFolder = 'OldSubFolder0002';
  assert.strictEqual(g.mtgMeetingFolder_('新FMT', meeting).folder.getId(), folders[0].id);
  // スクリプトのプロパティがあればそちら
  gas.driveFolders.push({id: 'RootFolder000001', name: 'RX Business Meeting', parent: 'root'});
  props.setProperty('MTG_MEETING_FOLDER', 'https://drive.google.com/drive/folders/RootFolder000001');
  assert.strictEqual(g.mtgMeetingFolderSetting_().prop, 'MTG_MEETING_FOLDER');
  const found = g.mtgMeetingFolder_('新FMT2', meeting);
  assert.strictEqual(gas.driveFolders.find(f => f.id === found.folder.getId()).parent, 'RootFolder000001');
  props.setProperty('MTG_MEETING_FOLDER', 'ちがう');
  assert.match(g.mtgMeetingFolder_('新FMT', meeting).error, /事前資料の格納先の設定（スクリプトのプロパティ「MTG_MEETING_FOLDER」）をフォルダの URL か ID として読めない/);
});

test('showOutputFolders：項目ごとに、使っているフォルダ・ファイル（○ 開ける・✗ 開けない）と、スクリプトのプロパティが設定ありか未設定（コードの設定を使用）かを分けて出す', () => {
  const {gas, g} = setup({edits: false});
  const props = g.PropertiesService.getScriptProperties();
  props.setProperty('MTG_MEETING_FOLDER', 'MissingFolder001');
  props.setProperty('MTG_MEETING_FOLDER_新FMT2', 'OldSubFolder0001');   // 前の版のプロパティ
  gas.missingFolders = ['MissingFolder001'];
  gas.driveFolders.push({id: gas.get('MTG_OPTIONS').folderId, name: '会議サマリ（テスト）', parent: 'root'});
  g.showOutputFolders();
  const text = gas.alerts[gas.alerts.length - 1].message;
  assert.match(text, /^出力先・素材の一覧（○＝開ける　✗＝開けない。スクリプトのプロパティが未設定なら、コードの設定を使います）/);
  // プロパティを入れていない：○ はフォルダを開けるという意味。プロパティは「未設定 → コードの設定を使用」と書く
  assert.match(text, /・事前資料などの保存先（作る場所・試作）\n　使っているもの：○ 会議サマリ（テスト）（ID：1A0rkoFLICOK4KV25dUTeRdgoOaM0vJEK）\n　スクリプトのプロパティ「MTG_SAVE_FOLDER」：未設定 → コードの設定（MeetingSummary\.gs の MTG_OPTIONS\.folderId）を使用/);
  assert.match(text, /・時点コピーの保存先\n　使っているもの：（無し。保存先の中の「時点コピー」）\n　スクリプトのプロパティ「MTG_COPY_FOLDER」：未設定/);
  // プロパティを入れた：設定あり（これを使用）
  assert.match(text, /・事前資料の格納先（この中に会議日のフォルダ「yyMMdd_RX Business Meeting_第N回」を作り、全サブインダストリーと統合版の資料を入れる）\n　使っているもの：✗ 開けません（ID：MissingFolder001。[^\n]*\n　スクリプトのプロパティ「MTG_MEETING_FOLDER」：設定あり（これを使用）/);
  assert.ok(!/・新FMT2\n/.test(text), 'サブインダストリーごとの格納先は出さない');
  assert.match(text, /■ 使わなくなったスクリプトのプロパティ（1件。消してかまいません。removeFormerMeetingFolderProps\(\) でまとめて消せます）\n・MTG_MEETING_FOLDER_新FMT2$/);
  assert.match(text, /・アカウントプランシートの保存先\n[^\n]*\n　スクリプトのプロパティ「AP_DEST_FOLDER」：未設定 → コードの設定（コード\.gs の AP_OPTIONS\.destFolderId）を使用/);
  assert.match(text, /■ 素材（ひな形）\n・事前資料の表紙・扉のひな形\n　使っているもの：（無し。表紙・扉はコードで描くので、素材が無くても作れる）\n　スクリプトのプロパティ「MTG_TEMPLATE_URL」：未設定/);
  assert.match(text, /・アカウントプランシートのひな形\n　使っているもの：[^\n]*\n　スクリプトのプロパティ「AP_TEMPLATE_FILE」：未設定 → コードの設定（コード\.gs の AP_OPTIONS\.templateFileId）を使用\n/);
  props.setProperty('MTG_TEMPLATE_URL', 'https://docs.google.com/presentation/d/TemplateDeck0000000000001/edit');
  g.showOutputFolders();
  assert.match(gas.alerts[gas.alerts.length - 1].message, /・事前資料の表紙・扉のひな形\n　使っているもの：○ [^\n]*（ID：TemplateDeck0000000000001）\n　スクリプトのプロパティ「MTG_TEMPLATE_URL」：設定あり（これを使用）/);
  assert.strictEqual(gas.driveFolders.length, 1, 'フォルダは作らない');
  gas.noUi = true;
  gas.logs.length = 0;
  assert.doesNotThrow(() => g.showOutputFolders());
  assert.ok(gas.logs.some(l => /事前資料の格納先/.test(l.line)));
});

test('removeFormerMeetingFolderProps：前の版のサブインダストリーごとの格納先のプロパティ（MTG_MEETING_FOLDER_<シート名>）を、確かめてから消す（ほかのプロパティは消さない）', () => {
  const {gas, g} = setup({edits: false});
  const props = g.PropertiesService.getScriptProperties();
  ['MTG_MEETING_FOLDER_新FMT', 'MTG_MEETING_FOLDER_全サブインダストリー', 'MTG_MEETING_FOLDER', 'MTG_SAVE_FOLDER'].forEach(k => props.setProperty(k, 'Folder' + k.length + '000000'));
  gas.confirmAnswer = 'NO';
  g.removeFormerMeetingFolderProps();
  assert.match(gas.alerts[gas.alerts.length - 1].message, /次のスクリプトのプロパティを消します[\s\S]*・MTG_MEETING_FOLDER_全サブインダストリー\n・MTG_MEETING_FOLDER_新FMT$/);
  assert.ok(props.getProperty('MTG_MEETING_FOLDER_新FMT'), '「いいえ」なら消さない');
  gas.confirmAnswer = 'YES';
  g.removeFormerMeetingFolderProps();
  assert.deepStrictEqual(['MTG_MEETING_FOLDER_新FMT', 'MTG_MEETING_FOLDER_全サブインダストリー', 'MTG_MEETING_FOLDER', 'MTG_SAVE_FOLDER'].map(k => !!props.getProperty(k)),
    [false, false, true, true]);
  g.removeFormerMeetingFolderProps();
  assert.match(gas.alerts[gas.alerts.length - 1].message, /使わなくなったプロパティ（MTG_MEETING_FOLDER_<シート名>）はありません/);
});

test('列の見出しの変化（2026/10/29）：受注月は「受注月(yy/mm)」でも読み、変更の記録も受注月として延期に数える。FY別の売上（P〜U列）の変更は資料に出さない', () => {
  const {gas, g, sheet} = setup({edits: false});
  gas.asUser(() => {
    sheet.getRange(2, COL.orderMonth).setValue('受注月\n(yy/mm)');
    sheet.getRange(2, 16).setValue('FY26前半期売上（百万）');
  });
  g.setupDiffTracking();
  g.recordDiffEdit(gas.edit(sheet, 'P3', '5'));                         // A社：FY別の売上だけ
  g.recordDiffEdit(gas.edit(sheet, 'I7', month(4).text));                // E社：受注月を後ろへ（延期）
  g.recordDiffEdit(gas.edit(sheet, 'P7', '8'));                         // E社：FY別の売上も
  const s = summarize(g, '新FMT');
  const table = g.mtgReadDeals_(sheet, gas.get('DIFF_RULES')['新FMT']);
  assert.strictEqual(table.has.orderMonth, true, '受注月(yy/mm) を受注月として読む');
  assert.ok(!s.changes.some(c => c.customer === 'A社'), 'FY別の売上だけの変更は「前回から変化のある案件」に出さない');
  const e = s.changes.find(c => c.customer === 'E社');
  assert.ok(e.flags.indexOf('slipped') >= 0, '受注月(yy/mm) の変更は延期');
  assert.ok(!e.columns.some(col => /FY26/.test(col)), '更新項目にも FY別の売上を出さない');
  assert.ok(!plain(g.mtgTrackedLabels_(sheet, gas.get('DIFF_RULES')['新FMT'], table.headers)).some(x => /FY26/.test(x.header)), '時点コピーとの比較にも使わない');
  assert.strictEqual(g.mtgShortHeader_('受注月\n(yy/mm)'), '受注月');
});

test('PowerPoint も作る（exportPptx）：PDF と同じ名前の .pptx を Drive API の書き出しで作り、本番は PDF と一緒に会議のフォルダに移す。書き出せなくても PDF は作って知らせない（止めない）', () => {
  const {gas, g} = setup();
  gas.get('MTG_OPTIONS').exportPptx = true;
  const meeting = g.mtgParseDate_('10/23', new Date());
  meetingFolders(gas, []);
  gas.promptAnswers = ['1', '10/23'];
  g.createBusinessMtgSummaries();
  const exports = gas.fetches.filter(f => /\/drive\/v3\/files\/[^/]+\/export\?mimeType=application%2Fvnd\.openxmlformats-officedocument\.presentationml\.presentation$/.test(f.url));
  assert.strictEqual(exports.length, 1, 'Drive API の書き出し');
  assert.match(exports[0].params.headers.Authorization, /^Bearer /);
  const folder = gas.driveFolders.find(f => f.parent === 'SubIndustryFolder0001');
  const names = gas.driveFiles.filter(f => f.folder === folder.id && gas.trashed.indexOf(f.id) < 0).map(f => f.name).sort();
  const base = meeting.replace(/\//g, '') + '_新FMT_RX Business Meeting用資料';
  assert.deepStrictEqual(names, [base + '.pdf', base + '.pptx'], 'PDF と PowerPoint を同じ会議のフォルダに');
  // 書き出せないとき：PDF は作る
  gas.fetchStatuses = [500];
  gas.promptAnswers = ['1', '10/23'];
  g.previewBusinessMtgSummaries();
  assert.ok(gas.driveFiles.some(f => f.name === base + '_試作.pdf'), 'PDF は作る');
  assert.ok(!gas.driveFiles.some(f => f.name === base + '_試作.pptx'));
});

test('PowerPoint のページ番号は、PowerPoint のスライド番号（<a:fld type="slidenum">）にする：右下の数字だけの箱の文字だけを置き換え、ほかの箱・表紙は変えない', () => {
  const {gas, g} = setup({edits: false});
  const S = gas.get('MTG_SLIDE');
  const emu = pt => Math.round(pt * 12700);
  const shape = (x, y, body) => '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Google Shape;55;p2"/></p:nvSpPr><p:spPr><a:xfrm><a:off x="' + emu(x) + '" y="' + emu(y) +
    '"/><a:ext cx="762000" cy="228600"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:pPr algn="r"/>' + body + '</a:p></p:txBody></p:sp>';
  const run = text => '<a:r><a:rPr lang="ja" sz="1050"><a:solidFill><a:srgbClr val="1A1A1A"/></a:solidFill></a:rPr><a:t>' + text + '</a:t></a:r>';
  const pageBox = n => shape(S.x + S.w - 60, S.footY - 1, run(n));
  const slide = (n, extra) => '<?xml version="1.0"?><p:sld><p:cSld><p:spTree>' + shape(S.x, S.top, run('12')) + extra + pageBox(n) + '</p:spTree></p:cSld></p:sld>';
  const files = [
    {name: '[Content_Types].xml', text: '<Types/>'},
    {name: 'ppt/slides/slide1.xml', text: '<?xml version="1.0"?><p:sld><p:cSld><p:spTree>' + shape(S.x, S.top, run('表紙')) + '</p:spTree></p:cSld></p:sld>'},
    {name: 'ppt/slides/slide2.xml', text: slide(2, shape(S.x + S.w - 200, S.footY, run('商談記録：格納先リンク')))},
    {name: 'ppt/slides/slide3.xml', text: slide(3, '')}
  ];
  // 書き出した PowerPoint は種類が pptx（zip に付け替えてから開く。付け替えないと Utilities.unzip が止まる）
  let blobType = 'application/vnd.openxmlformats-officedocument.presentationml.presentation';
  const blob = {_files: files, getName: () => 'x.pptx', getContentType: () => blobType, setContentType(t) { blobType = t; return this; }};
  const out = g.mtgPptxSlideNumbers_(blob);
  assert.strictEqual(out.count, 2, '表紙（ページ番号なし）は変えない');
  const text = name => out.blob._files.find(f => f.name === name).text;
  assert.strictEqual(text('ppt/slides/slide1.xml'), files[1].text);
  const s2 = text('ppt/slides/slide2.xml');
  assert.ok(s2.indexOf('<a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="slidenum"><a:rPr lang="ja" sz="1050"><a:solidFill><a:srgbClr val="1A1A1A"/></a:solidFill></a:rPr><a:t>2</a:t></a:fld>') >= 0,
    'ページ番号はスライド番号のフィールド（字の大きさ・色はそのまま）');
  assert.strictEqual((s2.match(/type="slidenum"/g) || []).length, 1);
  assert.ok(s2.indexOf(run('12')) >= 0, '本文の数字（右下でない）は変えない');
  assert.ok(s2.indexOf(run('商談記録：格納先リンク')) >= 0, '右下でも数字でない箱は変えない');
  assert.strictEqual(text('[Content_Types].xml'), '<Types/>', 'ほかのファイルはそのまま');
  assert.strictEqual(out.blob.getContentType(), 'application/vnd.openxmlformats-officedocument.presentationml.presentation');
  // 直すところが無ければ元のまま（zip を作り直さない）
  let noneType = 'application/vnd.openxmlformats-officedocument.presentationml.presentation';
  const none = g.mtgPptxSlideNumbers_({_files: files.slice(0, 2), getName: () => 'y.pptx', getContentType: () => noneType, setContentType(t) { noneType = t; return this; }});
  assert.strictEqual(none.count, 0);
  assert.strictEqual(none.blob.getContentType(), 'application/vnd.openxmlformats-officedocument.presentationml.presentation', '直さないときも種類は pptx に戻す');
  // 書き出しから：会議のフォルダの .pptx は直したもの
  gas.get('MTG_OPTIONS').exportPptx = true;
  gas.fetchFiles = files;
  meetingFolders(gas, []);
  gas.promptAnswers = ['1', '10/23'];
  g.createBusinessMtgSummaries();
  const pptx = gas.driveFiles.find(f => /\.pptx$/.test(f.name));
  assert.ok(pptx && pptx.blob._files.find(f => f.name === 'ppt/slides/slide3.xml').text.indexOf('type="slidenum"') >= 0);
  // zip として読めないとき（中身が違う）も、書き出したファイルはそのまま作る
  gas.fetchFiles = null;
  gas.promptAnswers = ['1', '10/23'];
  g.previewBusinessMtgSummaries();
  assert.ok(gas.driveFiles.some(f => /_試作\.pptx$/.test(f.name)), 'ページ番号を直せなくても PowerPoint は作る');
});

test('PowerPoint を作るかは、スクリプトのプロパティ MTG_EXPORT_PPTX が優先（true/false など）。無い・読めない値ならコードの exportPptx。showOutputFolders に今の設定を出す', () => {
  const {gas, g} = setup({edits: false});
  const o = gas.get('MTG_OPTIONS');
  const props = g.PropertiesService.getScriptProperties();
  const exportsOf = () => gas.fetches.filter(f => /\/export\?mimeType=application%2Fvnd\.openxmlformats/.test(f.url)).length;
  o.exportPptx = false;
  assert.deepStrictEqual(plain(g.mtgExportPptxEnabled_()), {on: false, where: 'MeetingSummary.gs の MTG_OPTIONS.exportPptx'});
  ['true', 'TRUE', ' 1 ', 'はい', 'する', 'ｔｒｕｅ'].forEach(v => {
    props.setProperty('MTG_EXPORT_PPTX', v);
    assert.strictEqual(g.mtgExportPptxEnabled_().on, true, v);
  });
  o.exportPptx = true;
  ['false', 'No', '0', 'しない'].forEach(v => {
    props.setProperty('MTG_EXPORT_PPTX', v);
    assert.strictEqual(g.mtgExportPptxEnabled_().on, false, v);
  });
  props.setProperty('MTG_EXPORT_PPTX', 'たぶん');
  assert.strictEqual(g.mtgExportPptxEnabled_().on, true, '読めない値はコードの設定');
  assert.match(g.mtgExportPptxEnabled_().where, /値「たぶん」は読めないので使わない/);
  // 資料を作るとき：プロパティが true なら、コードが false でも作る。false なら作らない
  o.exportPptx = false;
  props.setProperty('MTG_EXPORT_PPTX', 'true');
  meetingFolders(gas, []);
  gas.promptAnswers = ['1', '10/23'];
  g.previewBusinessMtgSummaries();
  assert.strictEqual(exportsOf(), 1, 'プロパティが true なら作る');
  props.setProperty('MTG_EXPORT_PPTX', 'false');
  gas.promptAnswers = ['1', '10/23'];
  g.previewBusinessMtgSummaries();
  assert.strictEqual(exportsOf(), 1, 'プロパティが false なら作らない');
  props.deleteProperty('MTG_EXPORT_PPTX');
  gas.promptAnswers = ['1', '10/23'];
  g.previewBusinessMtgSummaries();
  assert.strictEqual(exportsOf(), 1, 'プロパティが無ければコードの設定（false）');
  g.showOutputFolders();
  assert.match(gas.alerts[gas.alerts.length - 1].message, /■ PowerPoint（\.pptx）\n作らない（MeetingSummary\.gs の MTG_OPTIONS\.exportPptx。スクリプトのプロパティ「MTG_EXPORT_PPTX」に true \/ false を入れると切り替わる）\n/);
  props.setProperty('MTG_EXPORT_PPTX', 'true');
  g.showOutputFolders();
  assert.match(gas.alerts[gas.alerts.length - 1].message, /■ PowerPoint（\.pptx）\n作る（スクリプトのプロパティ「MTG_EXPORT_PPTX」。/);
});

test('本物の設定（2026/10/29 から）：計画に対する積み上げは受注月ごと（plan.monthColumn: orderMonth）。売上開始月の列は使わず、確認事項「売上開始月不整合」は出さない（「データなし」にもしない）', () => {
  const {gas, g} = setup({edits: false});
  const o = gas.get('MTG_OPTIONS');
  Object.assign(o.plan, {monthColumn: 'orderMonth'});
  o.columns.startMonth = '';
  const s = plain(summarize(g, '新FMT'));
  assert.strictEqual(s.plan.gap, '', '受注月の列があれば積み上げを作る');
  // 受注月が今年度の案件（A社：先月・C社/E社/F社：来月〜再来月）の期待値が、その受注月に積み上がる
  const byMonth = {};
  s.plan.months.forEach(m => { if (m.total) byMonth[m.y + '/' + m.m] = m.total; });
  const at = mo => byMonth[month(mo).y + '/' + month(mo).m] || 0;
  assert.ok(at(1) >= 40, '来月受注の E社（40）が来月に');
  const slide = plain(g.mtgPlanSlide_(s.plan, new Date()));
  assert.match(roleOf(slide, 'plan-heading').concat(slide.elements.filter(el => /別 期待値の積み上げ/.test(el.text || ''))).map(el => el.text).join(''), /受注月別 期待値の積み上げ/);
  // 売上開始月不整合は種類ごと出さない
  assert.ok(g.mtgAlertTypes_().indexOf('月の不整合') < 0);
  assert.ok(!s.alerts.some(a => a.type === '月の不整合'));
  assert.ok(!Object.keys(s.alertGaps || {}).some(k => k === '月の不整合'));
  // 前の版の設定（売上開始月の列）に戻すこともできる
  assert.strictEqual(gas.get('MTG_OPTIONS').columns.orderMonth, '受注月');
  assert.deepStrictEqual(plain(gas.get('MTG_OPTIONS').columnAliases.orderMonth), ['受注月(yy/mm)', '受注予定月', '受注予定月(yy/mm)'], '「受注予定月」に変えても読む');
});

/* ---------------- RXシナリオのポートフォリオ（パイプラインの変化の次の3枚） ---------------- */

/**
 * ポートフォリオのテスト用のシート（本物と同じ見出し：RXシナリオ構成・サービスパッケージ合算・想定売上・期待値・FY26/FY27 の前半期・後半期の売上）。
 * deals = [[得意先, シナリオ, ステータス, 想定売上, 期待値, シナリオ金額, FY26前半, FY26後半, FY27前半]]
 */
function portfolioSheet(gas, deals, headers) {
  const head = headers || ['得意先', '案件名', 'RXシナリオ構成', 'サービスパッケージ合算（百万円）', '案件ステータス', '想定売上規模（百万）',
    '期待値調整済\n想定売上規模（百万）', 'FY26前半期売上（百万）', 'FY26後半期売上（百万）', 'FY27前半期売上（百万）'];
  const lines = [['新FMT'].concat(head.slice(1).map(() => '')), head].concat(deals.map((d, i) =>
    [d[0], '案件' + (i + 1), d[1], d[5], d[2], d[3], d[4], d[6], d[7], d[8]].slice(0, head.length)));
  return gas.addSheet('新FMT', lines, {rows: lines.length + 2, columns: head.length});
}

/** スライド（ページ番号などを付ける前）のリード文（改行を除く） */
const pLead = slide => String(slide.lead || '').replace(/\n/g, '');

const PORTFOLIO_DEALS = [
  ['A社', 'ID-POS分析', 'A-クロージング(90%)', '100', '90', '40', '30', '20', '5'],
  ['A社', 'ID-POS分析, サイネージ', 'C-提案中(50%)', '60', '30', '20', '10', '10', ''],   // 2つのシナリオ：等分
  ['B社', 'サイネージ', 'D-初期提案(20%)', '40', '8', '10', '', '', ''],                    // 今年度の売上が空
  ['C社', '', 'B-選定中(70%)', '30', '21', '', '5', '', ''],                                 // シナリオ未設定
  ['D社', 'アプリ・CRM', '失注', '80', '0', '30', '40', '', '']                               // 進行中でない（数えない）
];

test('RXシナリオのポートフォリオ：シナリオ金額（サービスパッケージ合算）と今年度の売上（FY○○前半期・後半期の合計）を読み、進行中の案件をシナリオごとに按分して集計する', () => {
  const gas = createGas();
  const g = gas.global;
  const sheet = portfolioSheet(gas, PORTFOLIO_DEALS);
  const rule = gas.get('DIFF_RULES')['新FMT'];
  const table = g.mtgReadDeals_(sheet, rule);
  assert.deepStrictEqual(plain(table.salesYears), ['26', '27']);
  assert.deepStrictEqual(plain(table.deals.map(d => [d.scenarioAmount, d.sales])), [
    [40, {26: 50, 27: 5}], [20, {26: 20}], [10, {}], [null, {26: 5}], [30, {26: 40}]]);
  // 今年度（4月始まり）から3年度分（salesYears）の列を読む（シートにある年度だけ。テストのシートは FY26・FY27）。2027/4 からは FY27 から（年度が変われば次の年度の列）
  const now = new Date('2026-11-04T12:00:00+09:00');
  const p = plain(g.mtgPortfolioOf_(table.deals, now, table));
  assert.deepStrictEqual([p.fy, p.year, p.years, p.gaps, p.has], ['FY26〜27', '26', ['26', '27'], {}, {weighted: true, scenarioAmount: true}]);
  assert.deepStrictEqual(p.deals.map(d => [d.customer, d.rank, d.salesByYear, d.sales]), [['A社', 'A', {26: 50, 27: 5}, 55], ['A社', 'C', {26: 20, 27: null}, 20],
    ['B社', 'D', {26: null, 27: null}, null], ['C社', 'B', {26: 5, 27: null}, 5]], '進行中だけ。売上は年度ごとと、その合計');
  assert.strictEqual(g.mtgFiscalYearKey_(new Date('2027-03-31T12:00:00+09:00')), '26');
  const next = plain(g.mtgPortfolioOf_(table.deals, new Date('2027-04-01T12:00:00+09:00'), table));
  assert.deepStrictEqual([next.fy, next.years, next.deals[0].sales, next.deals[1].sales], ['FY27', ['27'], 5, null]);
  assert.deepStrictEqual(plain(g.mtgPortfolioOf_(table.deals, new Date('2028-04-01T12:00:00+09:00'), table).gaps),
    {sales: 'シートに「FY28前半期売上」「FY28後半期売上」の列が無い'}, '今年度の列が無ければ「データなし」');

  // 集計：2つのシナリオの案件は等分（合計は全体と一致）。未設定は別に
  const t = plain(g.mtgPortfolioTotals_(p));
  assert.deepStrictEqual(t.items.map(i => [i.key, i.count, i.customers, i.amount, i.weighted, i.scenarioAmount, i.sales, i.salesByYear]), [
    ['ID-POS分析', 2, 1, 130, 105, 50, 65, {26: 60, 27: 5}],
    ['サイネージ', 2, 2, 70, 23, 20, 10, {26: 10, 27: 0}]], '期待値の大きい順');
  assert.deepStrictEqual([t.unset.key, t.unset.count, t.unset.amount, t.unset.sales], ['未設定', 1, 30, 5]);
  assert.deepStrictEqual(t.total, {count: 4, amount: 230, weighted: 149, scenarioAmount: 70, sales: 80, salesByYear: {26: 75, 27: 5}});
  const sum = key => t.items.reduce((a, i) => a + i[key], 0) + t.unset[key];
  ['amount', 'weighted', 'scenarioAmount', 'sales'].forEach(key => assert.strictEqual(sum(key), t.total[key], key + ' の按分の合計は全体と一致'));
  assert.strictEqual(t.multi, 1);
  // 確度A・B の割合（期待値のうち A・B）と、確度（売上（年度の合計）で重み付け。A=100・C=50）
  const idpos = t.items[0];
  assert.deepStrictEqual([idpos.byRank, idpos.byRankWeighted], [{A: 100, C: 30}, {A: 90, C: 15}]);
  assert.strictEqual(Math.round(idpos.sure * 1000) / 1000, Math.round(90 / 105 * 1000) / 1000);
  assert.deepStrictEqual([Math.round(idpos.progress * 10) / 10, idpos.basis], [Math.round((55 * 100 + 10 * 50) / 65 * 10) / 10, 'sales']);
  // 得意先ごと：売上の大きい順、セルはシナリオごとの按分（年度ごとと合計）
  assert.deepStrictEqual(t.customers.map(cu => [cu.name, cu.sales, cu.scenarioAmount, cu.cells]), [
    ['A社', 75, 60, {'ID-POS分析': {sales: 65, byYear: {26: 60, 27: 5}}, 'サイネージ': {sales: 10, byYear: {26: 10, 27: 0}}}],
    ['C社', 5, 0, {'未設定': {sales: 5, byYear: {26: 5, 27: 0}}}],
    ['B社', 0, 10, {'サイネージ': {sales: 0, byYear: {26: 0, 27: 0}}}]]);
  // 今年度の売上が無いシナリオの進み具合は、想定売上で重み付け（それも無ければ件数）
  const noSales = plain(g.mtgPortfolioTotals_(Object.assign({}, p, {deals: [{customer: 'X社', scenarios: ['店頭販促DX'], rank: 'B', amount: 10, sales: null},
    {customer: 'Y社', scenarios: ['店頭販促DX'], rank: 'D', amount: 30, sales: null}]})));
  assert.deepStrictEqual([noSales.items[0].progress, noSales.items[0].basis], [(10 * 70 + 30 * 20) / 40, 'amount']);
});

test('RXシナリオのポートフォリオは、サマリーと同じく失注を除く全件（進行中・受注・保留）を数える。portfolio.dealScope を active にすると進行中だけ（前の版）', () => {
  const {gas, g} = setup({edits: false});
  const table = {has: {scenario: true, amount: true, weighted: true}, salesYears: []};
  const deal = (status, kind) => ({customer: 'X', status, kind, scenarios: ['01-01'], amount: 10, weighted: 10, sales: {}});
  const deals = [deal('C-提案中(50%)', 'active'), deal('A-受注済み(100%)', 'won'), deal('保留', 'hold'), deal('失注', 'lost')];
  const p = plain(g.mtgPortfolioOf_(deals, new Date(), table, null));
  assert.deepStrictEqual(p.deals.map(d => d.rank), ['C', 'A', '未設定'], '受注（A）・保留も入れる。失注は入れない');
  // 前回（時点コピーの案件）も同じ数え方（受注も入れる）。受注のままの案件は前回比 ±0
  const withPrev = plain(g.mtgPortfolioWithPrevious_(g.mtgPortfolioOf_(deals, new Date(), table, null), {table: Object.assign({deals}, table)},
    {previous: {date: '2026/11/13'}, now: new Date()}, null));
  assert.deepStrictEqual(withPrev.previous.deals.map(d => d.rank), ['C', 'A', '未設定'], '前回も受注（A）・保留を入れる');
  gas.get('MTG_OPTIONS').portfolio.dealScope = 'active';
  assert.strictEqual(plain(g.mtgPortfolioOf_(deals, new Date(), table, null)).deals.length, 1);
});

test('RXシナリオのポートフォリオのスライド：パイプラインの変化の次に ① 進捗 ② 売上ヒートマップ ③ ポートフォリオ図。按分の注記・その他の行は色なし・象限の色・円の凡例', () => {
  const gas = createGas();
  const g = gas.global;
  const S = gas.get('MTG_SLIDE');
  const T = gas.get('MTG_TITLES');
  const o = gas.get('MTG_OPTIONS');
  // 得意先が heatRows より多いとき、その他にまとめる（テストでは2社）
  o.portfolio.heatRows = 2;
  const sheet = portfolioSheet(gas, PORTFOLIO_DEALS.concat([['E社', '物流・SCM', 'B-選定中(70%)', '20', '14', '5', '3', '', '']]));
  const table = g.mtgReadDeals_(sheet, gas.get('DIFF_RULES')['新FMT']);
  const p = g.mtgPortfolioOf_(table.deals, new Date('2026-11-04T12:00:00+09:00'), table);
  const [progress, heat, map] = plain(g.mtgPortfolioSlides_(p));
  assert.deepStrictEqual([progress.title, heat.title, map.title], [T.scenarioProgress, T.scenarioHeatmap, T.scenarioMap]);
  assert.deepStrictEqual([T.scenarioProgress, T.scenarioHeatmap, T.scenarioMap], ['RXシナリオ別の進捗', '得意先 × RXシナリオ 売上ヒートマップ', 'RXシナリオのポートフォリオ図']);
  const inside = slide => slide.elements.every(el => el.x >= 0 && el.x + (el.w || 0) <= S.width + 0.01 && el.y >= S.top - 30 &&
    el.y + (el.h || 0) <= S.bottom + 0.01);
  [progress, heat, map].forEach(slide => assert.ok(inside(slide), slide.title + '：中身は見出しの下から出典の線の上まで'));

  // ① 期待値の横棒（確度別）。期待値の大きい順（未設定は最後）・列は 想定売上・期待値・シナリオ金額・件数・得意先・確度A・B（期待値のうち A・B）
  assert.deepStrictEqual(roleOf(progress, 'portfolio-head').map(el => el.text), ['想定売上', '期待値', '前回比', 'シナリオによる見込金額', '件数', '得意先', '確度A・B']);
  const amountHead = roleOf(progress, 'portfolio-head')[3];
  assert.ok(g.mtgWrap_(amountHead.text, amountHead.w, amountHead.size, 9).length === 1, '「シナリオによる見込金額」の見出しは1行に入る');
  assert.deepStrictEqual(roleOf(progress, 'portfolio-name').map(el => el.text), ['ID-POS分析', 'サイネージ', '物流・SCM', '未設定']);
  assert.deepStrictEqual(roleOf(progress, 'portfolio-value').slice(0, 6).map(el => el.text), ['130', '105', '50', '2件', '1社', '86%']);
  assert.ok(roleOf(progress, 'portfolio-delta').every(el => el.text === 'データなし'), '比べる時点コピーが無ければ前回比は「データなし」');
  assert.strictEqual(roleOf(progress, 'portfolio-value')[5].color, o.colors.greenText, '確度A・B が 50% 以上は緑の字');
  assert.ok(roleOf(progress, 'portfolio-value')[1].bold, '期待値の列は太字（横棒と同じ値）');
  // 値のプロット：棒の右に期待値の合計、棒の中に確度ごとの期待値（入る幅のときだけ。A・B の上は白の字）
  assert.deepStrictEqual(roleOf(progress, 'portfolio-bar-total').map(el => el.text), ['105', '23', '14', '21']);
  const segs = roleOf(progress, 'portfolio-bar-value');
  assert.deepStrictEqual(segs.slice(0, 2).map(el => [el.text, el.color]), [['90', o.colors.white], ['15', o.colors.ink]]);
  const bars = roleOf(progress, 'portfolio-bar');
  assert.ok(Math.abs(bars[0].w / bars[1].w - 90 / 15) < 0.01, '棒の長さは期待値');
  assert.match(pLead(progress), /^期待値（失注除く）163百万円・案件 5件を、RXシナリオ構成ごとに確度別に表示（期待値の大きい順）。最大は ID-POS分析（105）/);
  assert.match(pLead(progress), /複数のシナリオを選んだ 1件は選んだ数で等分。未設定は 1件。前回比はデータなし（比べる時点コピーが無い）。$/);
  assert.strictEqual(progress.note, '※ 按分のため、シナリオの値を足しても合計と合わないことがあります');
  // 列の見出しの下に値の出どころ（想定売上は手動入力、期待値・シナリオ金額は自動算出）を小さく
  assert.deepStrictEqual(roleOf(progress, 'portfolio-head-note').map(el => [el.text, el.size]), [['（手動入力）', 6], ['（自動算出）', 6], ['（自動算出）', 6]]);
  // いちばん下に合計の行（件数・得意先は重ならずに数える。シナリオの行の合計と同じ。横棒は書かない）
  const totals = plain(g.mtgPortfolioTotals_(p));
  assert.deepStrictEqual(roleOf(progress, 'portfolio-total-name').map(el => el.text), ['合計']);
  assert.deepStrictEqual(roleOf(progress, 'portfolio-total').map(el => el.text),
    [g.mtgShare_(totals.total.amount), '163', 'データなし', g.mtgShare_(totals.total.scenarioAmount), '5件', totals.customers.length + '社',
      Math.round(totals.items.concat([totals.unset]).reduce((sum, item) => sum + (item.byRankWeighted.A || 0) + (item.byRankWeighted.B || 0), 0) / 163 * 100) + '%']);
  const rowsSum = key => totals.items.concat([totals.unset]).reduce((sum, item) => sum + item[key], 0);
  assert.ok(Math.abs(rowsSum('weighted') - totals.total.weighted) < 0.01 && Math.abs(rowsSum('scenarioAmount') - totals.total.scenarioAmount) < 0.01,
    'シナリオ金額・期待値は、シナリオの行（按分）を足すと合計になる');
  const lastRow = Math.max.apply(null, roleOf(progress, 'portfolio-name').map(el => el.y));
  assert.ok(roleOf(progress, 'portfolio-total-name')[0].y > lastRow, '合計の行はいちばん下');
  // 出すページは portfolio.pages（本物は ① だけ。② ③ の作る処理は残す）
  o.portfolio.pages = ['progress'];
  assert.deepStrictEqual(plain(g.mtgPortfolioSlides_(p)).map(slide => slide.title), [T.scenarioProgress]);
  o.portfolio.pages = ['progress', 'heatmap', 'map'];

  // ② 行：売上の大きい順に2社と「その他 N社」（色を付けない）。列：シナリオ（売上の大きい順）と未設定、その下に年度（FY26・FY27）。セルの確度は書かない
  assert.deepStrictEqual(roleOf(heat, 'heat-head').map(el => el.text.replace(/\n/g, '')), ['得意先', 'ID-POS分析', 'サイネージ', '物流・SCM', '未設定',
    '合計FY26〜27／シナリオによる見込金額', '前回比']);
  // 列の見出しの文字の大きさはそろえる（② は見出し・年度がすべて同じ大きさ。①・③ も portfolio.headSize）
  const headSizes = roleOf(heat, 'heat-head').concat(roleOf(heat, 'heat-year')).map(el => el.size);
  assert.ok(headSizes.every(v => v === headSizes[0]) && !roleOf(heat, 'heat-head').some(el => el.spans), '② の見出しは同じ大きさ：' + headSizes.join(','));
  assert.ok(roleOf(progress, 'portfolio-head').concat(roleOf(map, 'map-table-head')).every(el => el.size === o.portfolio.headSize), '①・③ の見出しも同じ大きさ');
  assert.strictEqual(headSizes[0], o.portfolio.headSize, '入るときは①・③ と同じ大きさ');
  assert.deepStrictEqual(roleOf(heat, 'heat-year').map(el => el.text), ['FY26', 'FY27', 'FY26', 'FY27', 'FY26', 'FY27', 'FY26', 'FY27']);
  assert.deepStrictEqual(roleOf(heat, 'heat-name').map(el => el.text), ['A社', 'C社', 'その他 2社']);
  // A社：ID-POS分析 FY26 60・FY27 5、サイネージ FY26 10（FY27 は 0 なので数は書かず色だけ）。C社：未設定 FY26 5
  assert.deepStrictEqual(roleOf(heat, 'heat-value').map(el => el.text), ['60', '5', '10', '5'], '上位の得意先のセルだけ色と数');
  assert.strictEqual(roleOf(heat, 'heat-cell').length, 6, '案件のある組み合わせは、売上が 0 の年度も薄い色');
  assert.deepStrictEqual(roleOf(heat, 'heat-other').map(el => el.text), ['3'], 'その他の行の数');
  assert.ok(roleOf(heat, 'heat-other-cell').every(el => el.fill === o.colors.white), 'その他は白（ヒートマップの対象外）');
  assert.strictEqual(roleOf(heat, 'heat-blank').length, 3 * 4 * 2 - 6 - 4, '案件の無い組み合わせは空白');
  const values = roleOf(heat, 'heat-value');
  const cellsOf = roleOf(heat, 'heat-cell');
  assert.ok(cellsOf[0].fill !== cellsOf[1].fill && values[0].color === o.colors.white, '大きいほど濃い（濃いセルは白の字）');
  assert.ok(!values.some(el => /[A-D]|創注/.test(el.text)), '確度は書かない');
  assert.ok(values.every(el => el.w > S.padX + gas.global.mtgTextWidth_(el.text, el.size)), '細い列でも数は1行に入る（文字の箱は余白の分だけ広い）');
  assert.deepStrictEqual(roleOf(heat, 'heat-total').map(el => el.text), ['75／60', '5／0', '3／15']);
  // 合計の行：上に年度ごとの売上、下にシナリオ金額（行の名前の2行目に「シナリオ金額」）
  assert.deepStrictEqual(roleOf(heat, 'heat-foot-value').map(el => el.text), ['60', '5', '10', '0', '3', '0', '5', '0']);
  assert.deepStrictEqual(roleOf(heat, 'heat-foot-amount').map(el => el.text), ['50', '20', '5', '0']);
  assert.strictEqual(roleOf(heat, 'heat-foot-name')[0].text, '合計（按分）\nシナリオによる見込金額');
  assert.strictEqual(roleOf(heat, 'heat-foot-total')[0].text, '83／75');
  assert.match(pLead(heat), /^得意先 × RXシナリオ構成の年度別売上（FY26〜27。失注除く・按分）。上位 2社と、その他 2社。空白のセルは、.*合計の右はシナリオによる見込金額（サービスパッケージ合算）。前回比はデータなし（比べる時点コピーが無い）。$/);
  // 凡例：色の濃さ（少ない → 多い（いちばん大きい値））と、セルの値の意味（シナリオごとの売上）
  assert.deepStrictEqual(roleOf(heat, 'heat-legend').map(el => el.text), ['少ない', '多い（60）']);
  assert.strictEqual(roleOf(heat, 'heat-legend-swatch').length, 5);
  assert.match(roleOf(heat, 'heat-note')[0].text, /^セルの値＝その得意先・シナリオの売上（各年度の前半期＋後半期。按分。百万円）。空白は案件の無い組み合わせ。「その他」は色なし。$/);

  // ③ 象限の背景（4色）・名前・点線・円（件数）・右の表（見出しと象限の帯）・円の大きさの凡例。未設定は図に含めない
  const Q = gas.get('MTG_QUADRANTS');
  assert.deepStrictEqual(roleOf(map, 'map-quadrant').map(el => el.fill).sort(), plain(Q.map(q => q.bg)).sort(), '象限ごとに薄い色');
  assert.deepStrictEqual(roleOf(map, 'map-quadrant-name').map(el => el.text), ['てこ入れ（大きいが進んでいない）', '伸ばす（大きく・進んでいる）',
    '見直し（小さく・進んでいない）', '刈り取り（小さいが進んでいる）']);
  assert.strictEqual(roleOf(map, 'map-line').filter(el => el.dash).length, 2);
  assert.deepStrictEqual(roleOf(map, 'map-bubble').map(el => el.shape), ['ELLIPSE', 'ELLIPSE', 'ELLIPSE']);
  // 円には番号（今年度の売上の大きい順）だけを書き、名前は右の表に全文（名前どうしが図の中で重ならないように）
  assert.deepStrictEqual(roleOf(map, 'map-number').map(el => el.text), ['1', '2', '3']);
  assert.deepStrictEqual(roleOf(map, 'map-table-head').map(el => el.text), ['No.', 'シナリオ', 'FY26〜27', '前回比', '確度', '件数']);
  assert.ok(roleOf(map, 'map-table-delta').every(el => el.text === 'データなし'));
  assert.match(map.note, /※ 前回比はデータなし（比べる時点コピーが無い）/);
  assert.ok(roleOf(map, 'map-table-head').every(el => !el.fill), '見出しは塗らない（上下の罫線）');
  assert.deepStrictEqual(roleOf(map, 'map-table-quadrant').map(el => el.text), ['伸ばす', 'てこ入れ', '刈り取り', '見直し']);
  assert.deepStrictEqual(roleOf(map, 'map-table-band').map(el => el.fill), plain(Q.map(q => q.bg)), '帯は図の背景と同じ色');
  // 売上は年度の合計（FY26〜27）。ID-POS分析（65・確度 92.3%）は平均（(65+10+3)/3＝26）より大きく進んでいる → 伸ばす。サイネージ（10・50%）は 50% 以上で平均未満 → 刈り取り
  const cellsText = roleOf(map, 'map-table-cell').map(el => el.text);
  assert.deepStrictEqual(cellsText.slice(0, 5), ['1', 'ID-POS分析', '65', '92%', '2件']);
  assert.ok(cellsText.indexOf('なし') >= 0, '該当の無い象限は「なし」');
  const legend = roleOf(map, 'map-legend');
  assert.deepStrictEqual(roleOf(map, 'map-legend-label').map(el => el.text), ['1件', '2件']);
  assert.strictEqual(legend[legend.length - 1].w, Math.max.apply(null, roleOf(map, 'map-bubble').map(el => el.w)), '凡例のいちばん大きい円は図のいちばん大きい円と同じ');
  // 4象限の線と根拠：縦は確度 50%（C の期待値率）、横は均等ライン（今年度の売上の合計 ÷ シナリオの数）。図の上・線の右端に何の線かを書く
  assert.match(pLead(map), /縦の点線は確度 50%（C の期待値率。右は提案以降まで進み、左は D・創注が中心）、横の点線は FY26〜27売上を各シナリオに均等に分けた額（78÷3＝26）。未設定（1件）は図に含めない。$/);
  assert.deepStrictEqual(roleOf(map, 'map-line-name').map(el => el.text), ['確度 50%（C＝提案以降）', '均等 26（78÷3）']);
  assert.match(roleOf(map, 'map-axis').map(el => el.text).join('／'), /^FY26〜27売上（按分・百万円）$|確度（ステータスの期待値率を FY26〜27売上で重み付けした平均。B 70%・C 50%・D 20%・創注 10%）/);
  // 目標が決まったら（salesLine）、横の点線は目標の値
  o.portfolio.salesLine = 40;
  const target = plain(g.mtgPortfolioMapSlide_(p, g.mtgPortfolioTotals_(p)));
  assert.match(pLead(target), /横の点線は目標の FY26〜27売上（40）。/);
  assert.strictEqual(roleOf(target, 'map-line-name')[1].text, '目標 40');
  assert.deepStrictEqual(roleOf(target, 'map-table-quadrant').map(el => el.text), ['伸ばす', 'てこ入れ', '刈り取り', '見直し']);
  o.portfolio.salesLine = null;
  // 確度は「定義_ステータス」の期待値率を使う（定義に無いステータスは portfolio.scores）
  const rated = plain(g.mtgPortfolioOf_(table.deals, new Date('2026-11-04T12:00:00+09:00'), table,
    [{status: 'A-クロージング(90%)', ratio: 0.9}, {status: 'C-提案中(50%)', ratio: 0.5}]));
  assert.deepStrictEqual(rated.deals.map(d => d.ratio), [90, 50, null, null, null]);
  assert.strictEqual(Math.round(plain(g.mtgPortfolioTotals_(rated)).items[0].progress * 10) / 10, Math.round((55 * 90 + 10 * 50) / 65 * 10) / 10);

  // 資料の並び：パイプラインの変化の次に3枚（portfolio.enabled。本物は true）
  const {gas: gas2, g: g2} = setup({edits: false});
  const s = summarize(g2, '新FMT');
  const titles = () => plain(g2.mtgSlides_(s)).map(sl => sl.title);
  const before = titles();
  gas2.get('MTG_OPTIONS').portfolio.enabled = true;
  const after = titles();
  const at = after.indexOf(T.pipeline);
  assert.deepStrictEqual(after.slice(at, at + 5), [T.pipeline, T.scenarioProgress, T.scenarioHeatmap, T.scenarioMap, T.progress]);
  assert.strictEqual(after.length, before.length + 3);
});

test('RXシナリオのポートフォリオ：列が無い・進行中の案件が無いときは、ページの型を変えずに「データなし」と理由・「該当なし」', () => {
  const {gas, g} = setup({edits: false});
  const s = plain(summarize(g, '新FMT'));
  // 新FMT（テスト）には RXシナリオ構成・年度別の売上の列が無い
  assert.deepStrictEqual(Object.keys(s.portfolio.gaps).sort(), ['sales', 'scenario']);
  const slides = plain(g.mtgPortfolioSlides_(s.portfolio));
  assert.deepStrictEqual(slides.map(sl => roleOf(sl, 'gap').length), [1, 1, 1]);
  assert.match(pLead(slides[0]), /^RXシナリオ別の進捗はデータなし（シートに「RXシナリオ構成」の列が無い）。$/);
  // シナリオの列はあるが今年度の売上の列が無い：① は作り、②③ は「データなし」
  const gas2 = createGas();
  const sheet = portfolioSheet(gas2, PORTFOLIO_DEALS, ['得意先', '案件名', 'RXシナリオ構成', 'サービスパッケージ合算（百万円）', '案件ステータス',
    '想定売上規模（百万）', '期待値調整済\n想定売上規模（百万）']);
  const table = gas2.global.mtgReadDeals_(sheet, gas2.get('DIFF_RULES')['新FMT']);
  const p = gas2.global.mtgPortfolioOf_(table.deals, new Date('2026-11-04T12:00:00+09:00'), table);
  const out = plain(gas2.global.mtgPortfolioSlides_(p));
  assert.deepStrictEqual(out.map(sl => roleOf(sl, 'gap').length), [0, 1, 1]);
  assert.match(pLead(out[1]), /（シートに「FY26前半期売上」「FY26後半期売上」の列が無い）。$/);
  // 進行中の案件が無い（列はそろっている）
  const gas3 = createGas();
  const sheet3 = portfolioSheet(gas3, PORTFOLIO_DEALS.filter(d => d[2] === '失注'));
  const table3 = gas3.global.mtgReadDeals_(sheet3, gas3.get('DIFF_RULES')['新FMT']);
  const none = plain(gas3.global.mtgPortfolioSlides_(gas3.global.mtgPortfolioOf_(table3.deals, new Date('2026-11-04T12:00:00+09:00'), table3)));
  assert.deepStrictEqual(none.map(sl => [roleOf(sl, 'empty').length, roleOf(sl, 'gap').length, pLead(sl)]), [[1, 0, '案件なし（失注除く）。'],
    [1, 0, '案件なし（失注除く）。'], [1, 0, '案件なし（失注除く）。']]);
  // 今年度の売上がまだ入っていない（列はあるが空）：② はセルを 0 で出し（案件のある組み合わせは分かる）、③ は図を描かずに「該当なし」
  const gas4 = createGas();
  const sheet4 = portfolioSheet(gas4, PORTFOLIO_DEALS.map(d => d.slice(0, 6).concat(['', '', ''])));
  const table4 = gas4.global.mtgReadDeals_(sheet4, gas4.get('DIFF_RULES')['新FMT']);
  const blank = plain(gas4.global.mtgPortfolioSlides_(gas4.global.mtgPortfolioOf_(table4.deals, new Date('2026-11-04T12:00:00+09:00'), table4)));
  assert.deepStrictEqual([roleOf(blank[1], 'heat-cell').length, roleOf(blank[1], 'heat-value').length], [8, 0], 'セルは色だけ（案件のある組み合わせ）');
  assert.match(pLead(blank[1]), /FY26〜27売上がまだ入っていないため、セルは色だけ（得意先は想定売上の大きい順）。/);
  assert.deepStrictEqual(roleOf(blank[1], 'heat-name').map(el => el.text), ['A社', 'B社', 'C社'], '想定売上の大きい順');
  assert.deepStrictEqual([roleOf(blank[2], 'empty').length, roleOf(blank[2], 'map-bubble').length], [1, 0]);
  assert.match(pLead(blank[2]), /^FY26〜27売上が入っていないため、ポートフォリオ図は描けない/);
  // 長いシナリオの名前（本物の「01-04.顧客情報活用パッケージ」など）は、表・① の名前・② の見出しで切らずに全文（小さくする → 区切りで2行）
  const long = ['01-01.製品・サービス開発支援', '01-03.次世代RX店舗', '01-04.顧客情報活用パッケージ', '01-05.バックオフィス業務PF', '01-08.メーカー商談変革支援',
    '01-09.顧客分析パッケージ'];
  const gas5 = createGas();
  const sheet5 = portfolioSheet(gas5, long.map((name, i) => ['得意先' + i, name, 'C-提案中(50%)', String(10 + i), '5', '3', String(i + 1), '1', '']));
  const table5 = gas5.global.mtgReadDeals_(sheet5, gas5.get('DIFF_RULES')['新FMT']);
  const full = plain(gas5.global.mtgPortfolioSlides_(gas5.global.mtgPortfolioOf_(table5.deals, new Date('2026-11-04T12:00:00+09:00'), table5)));
  const joined = el => el.text.replace(/\n/g, '');
  assert.deepStrictEqual(roleOf(full[0], 'portfolio-name').map(joined).sort(), long.slice().sort(), '① の名前');
  assert.deepStrictEqual(roleOf(full[1], 'heat-head').slice(1, -2).map(joined).sort(), long.slice().sort(), '② の見出し');
  assert.deepStrictEqual(roleOf(full[2], 'map-table-cell').filter((el, i, list) => long.indexOf(joined(el)) >= 0).map(joined).sort(), long.slice().sort(), '③ の表');
  assert.ok(!full.some(sl => sl.elements.some(el => /…/.test(el.text || ''))), 'どこも「…」で切らない');
  // 2行にするときは、区切り（「.」・中黒）の後ろで分けて両方が1行に入るなら、そこで分ける
  assert.strictEqual(gas5.global.mtgFitText_('01-03.次世代RX店舗', 64, [8, 7.5, 7, 6.5], 3).lines.join('\n'), '01-03.\n次世代RX店舗', '狭い幅では「.」の後ろで2行');
  const S5 = gas5.get('MTG_SLIDE');
  roleOf(full[2], 'map-table-head').forEach(el => assert.ok(gas5.global.mtgWrap_(el.text, el.w, el.size, 9).length === 1 && el.text.indexOf('\n') < 0 &&
    gas5.global.mtgTextWidth_(el.text, el.size) <= el.w - S5.padX, '表の見出しは1行に入る：' + el.text));
  // 端の円（確度 100%・売上 0）も図の中に収める
  const edge = plain(gas4.global.mtgPortfolioMapSlide_({fy: 'FY26', gaps: {}, has: {weighted: true, scenarioAmount: true}, deals: []},
    {items: [{key: 'X', count: 3, sales: 0, progress: 100}, {key: 'Y', count: 1, sales: 50, progress: 0}], unset: null, total: {count: 4}, multi: 0, customers: []}));
  const S4 = gas4.get('MTG_SLIDE');
  const plot = {x0: S4.x + 40, x1: S4.x + S4.w - 236 - 36, y0: S4.top + 10, y1: S4.top + 10 + 240};
  roleOf(edge, 'map-bubble').forEach(b => assert.ok(b.x >= plot.x0 - 0.01 && b.x + b.w <= plot.x1 + 0.01 && b.y >= plot.y0 - 0.01 && b.y + b.h <= plot.y1 + 0.01, '図の中'));
});

test('前回から変化のある案件：責任者の列の代わりに先方部門・先方役職（名前は出さない）。得意先／案件名の次にシナリオの番号だけを並べる', () => {
  const {gas, g} = setup();
  const s = plain(summarize(g, '新FMT', {trackedSince: Date.now() - 100 * 86400000}));
  assert.deepStrictEqual(['01-04.顧客情報活用パッケージ', '01-05.バックオフィス業務PF', '１２－３．全角', 'ID-POS分析', ''].map(g.mtgScenarioNumber_),
    ['01-04', '01-05', '12-3', 'ID-POS分析', ''], '番号が無い名前はそのまま');
  // シートに列がある（シナリオ・先方部門・役職）サブインダストリーの形にする
  const changes = s.changes.map((ch, i) => Object.assign({}, ch, {clientDept: i === 0 ? 'デジタル推進本部 マーケティング部' : '',
    clientTitle: i === 0 ? '部長' : '', scenarios: i === 0 ? ['01-04.顧客情報活用パッケージ', '01-05.バックオフィス業務PF'] : []}));
  const gaps = Object.assign({}, s.gaps);
  delete gaps.clientDept;
  delete gaps.clientTitle;
  const slide = plain(g.mtgMovesSlide_(Object.assign({}, s, {changes, gaps, scenarioColumn: true})))[0];
  const table = slide.elements.find(el => el.type === 'table');
  const first = table.rows[1].cells.map(cell => cell.text);
  assert.strictEqual(first[1], '01-04\n01-05', 'シナリオは番号だけを縦に並べる');
  assert.strictEqual(first[6].replace(/\n/g, ''), 'デジタル推進本部 マーケティング部', '先方部門（入らなければ小さく・3行まで）');
  assert.strictEqual(first[7], '部長');
  assert.ok(!table.rows[0].cells.some(cell => /責任者|氏名/.test(cell.text)), '責任者・担当の名前の列は無い');
  assert.deepStrictEqual(table.rows[2].cells.map(cell => cell.text).filter((_, i) => i === 1 || i === 6 || i === 7), ['未入力', '未入力', '未入力'], '空は「未入力」');
  assert.strictEqual(table.columns.reduce((a, b) => a + b, 0), gas.get('MTG_SLIDE').w);
  // 長い部門名・役職も全文（小さくし、それでも入らなければ行を伸ばす）。シナリオは選んだものをすべて
  const long = changes.map((ch, i) => (i ? ch : Object.assign({}, ch, {clientDept: 'ジャパンマーケティング部インストアメディア推進グループ',
    clientTitle: 'シニアマネージャー兼グループリーダー',
    scenarios: ['01-01.製品・サービス開発支援', '01-03.次世代RX店舗', '01-04.顧客情報活用パッケージ', '01-05.バックオフィス業務PF', '01-09.顧客分析パッケージ']})));
  const longTable = plain(g.mtgMovesSlide_(Object.assign({}, s, {changes: long, gaps, scenarioColumn: true})))[0].elements.find(el => el.type === 'table');
  const cells = longTable.rows[1].cells;
  assert.strictEqual(cells[1].text, '01-01\n01-03\n01-04\n01-05\n01-09', 'シナリオは5つとも');
  assert.strictEqual(cells[6].text.replace(/\n/g, ''), 'ジャパンマーケティング部インストアメディア推進グループ', '部門名は全文（「…」で切らない）');
  assert.strictEqual(cells[7].text.replace(/\n/g, ''), 'シニアマネージャー兼グループリーダー', '役職は全文');
  assert.ok(!cells.some(cell => /…/.test(cell.text)));
  // 長い活動状況も全文（2026/11/05 から。行が伸びてページに入らなければ「（続き）」のページに続ける）
  const longText = '・' + '役員より発注意思確認済み。BPR実施予算が27年度予算に先送り。'.repeat(8);
  const many = Array.from({length: 7}, (_, i) => Object.assign({}, changes[i % changes.length], {project: '案件' + i, activity: longText}));
  const moves = plain(g.mtgMovesSlide_(Object.assign({}, s, {changes: many, gaps, scenarioColumn: true})));
  assert.ok(moves.length > 1, '続きのページ');
  assert.deepStrictEqual(moves.map(sl => sl.title).slice(0, 2), ['前回から変化のある案件', '前回から変化のある案件（続き）']);
  const all = [].concat.apply([], moves.map(sl => sl.elements.find(el => el.type === 'table').rows.slice(1)));
  assert.strictEqual(all.length, 7, '7件とも');
  all.forEach(r => assert.strictEqual(r.cells[5].text.replace(/\s/g, ''), longText.replace(/\s/g, ''), '活動状況は全文'));
  moves.forEach(sl => {
    const t = sl.elements.find(el => el.type === 'table');
    assert.ok(t.y + t.rows.reduce((h, r) => h + r.h, 0) <= gas.get('MTG_SLIDE').bottom + 0.01, 'ページに入る');
  });
  // Appendix ①（一覧）も同じ列（シナリオの番号・先方部門・先方役職。責任者の列は無い）に、更新項目を足したもの。見出しはどれも1行
  const appendix = plain(g.mtgAppendixChanges_(Object.assign({}, s, {changes: long, gaps, scenarioColumn: true})));
  const at = appendix[0].elements.find(el => el.type === 'table');
  assert.deepStrictEqual(at.rows[0].cells.map(cell => cell.text.replace(/\n.*/s, '')), ['得意先／案件名', 'シナリオ', 'ステータス', '期待値', '受注月',
    '活動状況（最新）', '更新項目', '先方部門', '先方役職']);
  assert.ok(at.rows[0].cells.every(cell => cell.text.split('\n').length <= 2), '見出しは途中で折り返さない（「前回▶今回」の2行まで）');
  const aRow = at.rows[1].cells;
  assert.strictEqual(aRow[1].text, '01-01\n01-03\n01-04\n01-05\n01-09', 'シナリオはすべて');
  assert.strictEqual(aRow[7].text.replace(/\n/g, ''), 'ジャパンマーケティング部インストアメディア推進グループ', '部門名は全文');
  assert.strictEqual(aRow[8].text.replace(/\n/g, ''), 'シニアマネージャー兼グループリーダー', '役職は全文');
  assert.strictEqual(at.columns.reduce((a, b) => a + b, 0), gas.get('MTG_SLIDE').w);
});

test('RXシナリオのポートフォリオの前回比：前回の時点コピーの案件と比べる。① 期待値の前回比と棒の印、② 得意先の前回比と増えた組み合わせの枠、③ 前回の位置の点線の円と表の前回比', () => {
  const gas = createGas();
  const g = gas.global;
  const S = gas.get('MTG_SLIDE');
  const o = gas.get('MTG_OPTIONS');
  const now = new Date('2026-11-04T12:00:00+09:00');
  const sheet = portfolioSheet(gas, PORTFOLIO_DEALS.concat([['E社', '物流・SCM', 'B-選定中(70%)', '20', '14', '5', '3', '', '']]));
  const table = g.mtgReadDeals_(sheet, gas.get('DIFF_RULES')['新FMT']);
  // 前回（時点コピー）：A社の ID-POS分析だけ（期待値 60・売上 FY26 30）と、B社のサイネージ（期待値 8）。今は ID-POS分析・サイネージ・物流・SCM・未設定
  const gasPrev = createGas();
  const prevSheet = portfolioSheet(gasPrev, [['A社', 'ID-POS分析', 'A-クロージング(90%)', '100', '60', '40', '20', '10', ''],
    ['B社', 'サイネージ', 'D-初期提案(20%)', '40', '8', '10', '', '', '']]);
  const prevTable = gasPrev.global.mtgReadDeals_(prevSheet, gasPrev.get('DIFF_RULES')['新FMT']);
  const p = g.mtgPortfolioWithPrevious_(g.mtgPortfolioOf_(table.deals, now, table), {table: prevTable}, {previous: null, now, copyError: ''}, null);
  assert.deepStrictEqual([p.vs, p.previousGap, plain(p.previous.years)], ['前回比', '', ['26', '27']], '前回も今と同じ年度で数える');
  const [progress, heat, map] = plain(g.mtgPortfolioSlides_(p));
  const inside = slide => slide.elements.every(el => el.x >= 0 && el.x + (el.w || 0) <= S.width + 0.01 && el.y >= S.top - 30 && el.y + (el.h || 0) <= S.bottom + 0.01);
  [progress, heat, map].forEach(slide => assert.ok(inside(slide), slide.title));
  // ① 期待値の前回比：ID-POS分析 105 − 60 = +45、サイネージ 23 − 8 = +15、前回に無いシナリオは「新規」。前回の期待値の印（細い縦線）
  assert.deepStrictEqual(roleOf(progress, 'portfolio-delta').map(el => [el.text, el.color]), [['+45', o.colors.greenText], ['+15', o.colors.greenText],
    ['新規', o.colors.greenText], ['新規', o.colors.greenText]]);
  // 前回の期待値は、0 から前回の期待値までの点線の箱（前回の棒の輪郭。塗らない）。前回にあったシナリオだけ
  const boxes = roleOf(progress, 'portfolio-prev');
  assert.strictEqual(boxes.length, 2, '前回にあったシナリオだけ');
  assert.ok(boxes.every(b => b.dash && !b.fill && b.shape === 'RECTANGLE'));
  const bars = roleOf(progress, 'portfolio-bar');
  const unit = (bars[0].w + bars[1].w) / 105;
  assert.ok(Math.abs(boxes[0].x - bars[0].x) < 0.01 && Math.abs(boxes[0].w - 60 * unit) < 0.01, '0 から前回の期待値（60）まで');
  assert.match(pLead(progress), /^期待値（失注除く）163百万円（前回比 \+95）・案件 5件/);
  assert.ok(roleOf(progress, 'legend').some(el => el.text === '前回の期待値'));
  // 減ったとき：点線の箱（前回）が今の棒より長い。期待値の合計は今の棒の右（0 なら棒の左端）
  const down = g.mtgPortfolioWithPrevious_(g.mtgPortfolioOf_(prevTable.deals, now, prevTable), {table: table}, {previous: null, now, copyError: ''}, null);
  const downSlide = plain(g.mtgPortfolioSlides_(down))[0];
  const dBars = roleOf(downSlide, 'portfolio-bar');
  const dBox = roleOf(downSlide, 'portfolio-prev')[0];
  assert.ok(Math.abs(dBox.x - dBars[0].x) < 0.01 && dBox.w > dBars.filter(b => b.y === dBars[0].y).reduce((a, b) => a + b.w, 0), '点線の箱は 0 から。今の棒より長い');
  const zero = Object.assign({}, plain(down), {deals: plain(down).deals.map(d => Object.assign({}, d, {weighted: 0}))});
  const zeroSlide = plain(g.mtgPortfolioSlides_(zero))[0];
  const barX = roleOf(zeroSlide, 'portfolio-prev')[0].x;
  roleOf(zeroSlide, 'portfolio-bar-total').forEach(el => {
    assert.strictEqual(el.text, '0');
    assert.ok(el.x + S.padX / 2 - barX < 6, '期待値が 0 なら棒の左端（前回の位置まで飛ばさない）');
  });
  // ② 得意先の前回比（売上の合計の増減）と、前回から増えた組み合わせ（A社のサイネージ・C社の未設定は前回に無い）の枠
  o.portfolio.heatRows = 2;
  const heat2 = plain(g.mtgPortfolioHeatmapSlide_(p, g.mtgPortfolioTotals_(p), g.mtgPortfolioTotals_(p.previous)));
  assert.deepStrictEqual(roleOf(heat2, 'heat-delta').map(el => el.text), ['+45', '+5', '+3'], 'A社 75 − 30、C社 5 − 0、その他（B社・E社）3 − 0');
  assert.strictEqual(roleOf(heat2, 'heat-foot-delta')[0].text, '+53');
  // 前回から変わったセルは、数字の下に小さく増減「(+30)」（オレンジの字・枠は使わない）。A社の ID-POS分析（FY26 30 → 60、FY27 0 → 5）・
  // サイネージ（前回なし → FY26 10）、C社の未設定（前回なし → FY26 5）
  const values2 = roleOf(heat2, 'heat-value');
  assert.deepStrictEqual(values2.map(el => el.text), ['60\n(+30)', '5\n(+5)', '10\n(+10)', '5\n(+5)']);
  assert.ok(values2.every(el => el.spans && el.spans[0].size === 5 && el.spans[0].start === el.text.indexOf('\n') + 1 && el.lineSpacing === 85));
  assert.ok(!heat2.elements.some(el => el.line === '#ED7D31' || el.color === '#C55A11'), 'オレンジの枠・字は使わない');
  assert.match(roleOf(heat2, 'heat-legend-changed')[0].text, /^\(\+10\)＝前回からの増減（変わったセルだけ）$/);
  // 見切れない：シナリオが多く（年度の列が細い）、数字が大きく（4桁）、得意先が多くても、数字・増減は列の幅に入り、2行のセルの行は 14pt 以上
  const scen = ['S1', 'S2', 'S3', 'S4', 'S5', 'S6'];
  const many = [];
  for (let i = 0; i < 20; i++) many.push(['得意先' + i, scen[i % 6] + ', ' + scen[(i + 1) % 6], 'C-提案中(50%)', '3000', '1500', '100', String(1000 + i * 37), '999', '1234']);
  const gasM = createGas();
  gasM.get('MTG_OPTIONS').portfolio.heatColumns = 9;
  const tM = gasM.global.mtgReadDeals_(portfolioSheet(gasM, many), gasM.get('DIFF_RULES')['新FMT']);
  const prevM = gasM.global.mtgReadDeals_(portfolioSheet(createGas(), many.map(d => d.slice(0, 6).concat(['500', '', '']))), gasM.get('DIFF_RULES')['新FMT']);
  const pM = gasM.global.mtgPortfolioWithPrevious_(gasM.global.mtgPortfolioOf_(tM.deals, now, tM), {table: prevM}, {previous: null, now, copyError: ''}, null);
  const heatM = plain(gasM.global.mtgPortfolioSlides_(pM))[1];
  const valuesM = roleOf(heatM, 'heat-value').concat(roleOf(heatM, 'heat-foot-value'), roleOf(heatM, 'heat-year'));
  assert.ok(valuesM.length > 10);
  valuesM.forEach(el => {
    const [main, sub] = el.text.split('\n');
    const colW = el.w - S.padX;
    assert.ok(gasM.global.mtgTextWidth_(main, el.size) <= colW, '数字が列に入る：' + main + ' ' + el.size + 'pt');
    if (sub) assert.ok(gasM.global.mtgTextWidth_(sub, el.spans[0].size) <= colW, '増減が列に入る：' + sub);
  });
  const hsM = roleOf(heatM, 'heat-head').concat(roleOf(heatM, 'heat-year')).map(el => el.size);
  assert.ok(hsM.every(v => v === hsM[0]), '列が細くても見出しは同じ大きさ（そろって小さくなる）');
  assert.ok(!roleOf(heatM, 'heat-head').some(el => /…/.test(el.text)), '見出しは全文');
  const rowH = roleOf(heatM, 'heat-name-cell').map(el => el.h);
  assert.ok(rowH.every(h => h >= 14), '2行のセルの行は 14pt 以上（入らなければ上位の得意先を減らす）');
  assert.ok(heatM.elements.every(el => el.y + (el.h || 0) <= S.bottom + 0.01), 'ページの下に見切れない');
  // 0 になったセルも「0」と増減を書く
  const dropped = g.mtgPortfolioWithPrevious_(g.mtgPortfolioOf_(prevTable.deals, now, prevTable), {table}, {previous: null, now, copyError: ''}, null);
  const droppedHeat = plain(g.mtgPortfolioHeatmapSlide_(dropped, g.mtgPortfolioTotals_(dropped), g.mtgPortfolioTotals_(dropped.previous)));
  assert.ok(roleOf(droppedHeat, 'heat-value').some(el => /^0\n\(▲5\)$/.test(el.text)), 'A社の ID-POS分析 FY27：5 → 0');
  // 変わっていなければ今までの色（前回と同じ案件）
  const same = g.mtgPortfolioWithPrevious_(g.mtgPortfolioOf_(table.deals, now, table), {table}, {previous: null, now, copyError: ''}, null);
  const sameHeat = plain(g.mtgPortfolioHeatmapSlide_(same, g.mtgPortfolioTotals_(same), g.mtgPortfolioTotals_(same.previous)));
  assert.deepStrictEqual(roleOf(sameHeat, 'heat-value').map(el => el.text), ['60', '5', '10', '5'], '変わっていなければ数字だけ');
  assert.match(pLead(heat2), /売上の合計は前回比 \+53。/);
  // ③ 前回の位置の点線の円（前回にあったシナリオで、位置が変わったもの）と、表の前回比（売上の増減。前回に無ければ「新規」）
  assert.ok(roleOf(map, 'map-prev').length >= 1 && roleOf(map, 'map-prev').every(el => el.dash && !el.fill && el.shape === 'ELLIPSE'));
  // 前回の位置から今の円への矢印（前回の円に灰色の番号）。矢印の先は今の円のふち
  const moves = roleOf(map, 'map-move');
  assert.ok(moves.length >= 1 && moves.every(m => m.type === 'line' && m.arrow && m.x2 != null));
  const bubbles = roleOf(map, 'map-bubble').map(b => ({cx: b.x + b.w / 2, cy: b.y + b.h / 2, r: b.w / 2}));
  moves.forEach(m => assert.ok(bubbles.some(b => Math.abs(Math.hypot(m.x2 - b.cx, m.y2 - b.cy) - (b.r + 1)) < 0.01), '矢印の先は今の円のふち'));
  assert.strictEqual(roleOf(map, 'map-prev-number').length, roleOf(map, 'map-prev').length);
  // 斜めの線は Slides API では箱を裏返して引く（左・上へ向かう線は倍率 -1）
  const req = g.mtgSlideRequests_({title: 'x', elements: [{type: 'line', x: 100, y: 100, x2: 60, y2: 40, color: '#595959', weight: 1, arrow: true}]}, 'pageMove1', 0);
  const created = req.find(r => r.createLine).createLine.elementProperties;
  assert.deepStrictEqual([created.size.width.magnitude, created.size.height.magnitude, created.transform.scaleX, created.transform.scaleY,
    created.transform.translateX, created.transform.translateY], [40, 60, -1, -1, 100, 100]);
  assert.strictEqual(req.find(r => r.updateLineProperties).updateLineProperties.lineProperties.endArrow, 'FILL_ARROW');
  assert.deepStrictEqual(roleOf(map, 'map-table-head').map(el => el.text), ['No.', 'シナリオ', 'FY26〜27', '前回比', '確度', '件数']);
  assert.deepStrictEqual(roleOf(map, 'map-table-delta').map(el => el.text), ['+35', '+10', '新規']);
  roleOf(map, 'map-table-head').forEach(el => assert.ok(g.mtgTextWidth_(el.text, el.size) <= el.w - S.padX, '表の見出しは1行：' + el.text));
  assert.match(roleOf(map, 'map-legend-prev')[0].text, /^点線の円＝前回の位置/);
  // 比べる時点が基準・選んだ時点なら、列の見出しは「10/17比」など
  const chosen = g.mtgPortfolioWithPrevious_(g.mtgPortfolioOf_(table.deals, now, table), {table: prevTable},
    {previous: {baseline: true, cutoff: new Date('2026-10-17T10:00:00+09:00').getTime()}, now, copyError: ''}, null);
  assert.strictEqual(chosen.vs, '10/17比');
  // 時点コピーを開けないときは、理由を書く
  const failed = g.mtgPortfolioWithPrevious_(g.mtgPortfolioOf_(table.deals, now, table), null, {previous: null, now, copyError: '開けない'}, null);
  assert.deepStrictEqual([failed.previous, failed.previousGap], [null, '時点コピーを開けない']);
});


test('Sheets API で読む（readMode: api）：SpreadsheetApp で読んだときと同じ中身になる（値・日時・表示・数式・入力規則（一覧・範囲））。元のシートは SpreadsheetApp で読まない', () => {
  const {gas, g} = setup();
  const names = ['新FMT', '新FMT2'];
  // 新FMT2 のステータスのプルダウンは、ほかのシートの範囲から（定義の範囲）
  const list = gas.addSheet('選択肢', STATUSES.map(st => [st]));
  const sheet2 = gas.ss.getSheetByName('新FMT2');
  gas.asUser(() => sheet2.getRange('F3:F20').setDataValidation(g.SpreadsheetApp.newDataValidation().requireValueInRange(list.getRange('A1:A6'), true).build()));
  // 期待値の列を数式にした行（数式かどうかで前回の値の取り方が変わる）
  const cell = gas.ss.getSheetByName('新FMT').cell(3, COL.weighted, true);
  cell.f = '=G3*0.5';
  const meeting = g.mtgParseDate_('10/23', new Date());
  const now = new Date();
  const live = plain(g.mtgSummaries_(gas.ss, names, now, false, meeting).summaries);
  gas.enableSheetsApi();
  gas.reads.length = 0;
  const book = g.mtgApiBook_(gas.ss, names);
  const api = plain(g.mtgSummaries_(book, names, now, false, meeting).summaries);
  assert.deepStrictEqual(api, live);
  assert.deepStrictEqual(gas.reads.filter(r => names.concat(['変更履歴_差分', '変更時点スナップショット', '選択肢']).indexOf(r.sheet) >= 0), [],
    '元のシートは SpreadsheetApp で読まない');
  // 呼び出しは、シートの一覧・追跡シートとステータスの定義（1回）・記録のシート（1回）・プルダウンの範囲のシート（読んでいなかったので、そのときに1回）
  assert.deepStrictEqual(gas.sheetsApiCalls.map(c => c.method + (c.args && c.args.includeGridData ? '(grid ' + c.args.ranges.join(',') + ')' : '')),
    ["get", "get(grid '新FMT','新FMT2')", 'batchGet', "get(grid '選択肢')"]);
  const table = g.mtgReadDeals_(book.getSheetByName('新FMT2'), gas.get('DIFF_RULES')['新FMT2']);
  assert.deepStrictEqual(plain(table.statusOrder), STATUSES, '範囲のプルダウンの選択肢も読む');
  assert.strictEqual(g.mtgReadDeals_(book.getSheetByName('新FMT'), gas.get('DIFF_RULES')['新FMT']).weightedFormula, true);
});

test('previewBusinessMtgSummaries（readMode: api）：Sheets API でまとめて読んで作る（中身は SpreadsheetApp で読んだときと同じ）。Sheets API が無ければ SpreadsheetApp で読んで知らせる', () => {
  const run = api => {
    const {gas, g} = setup();
    gas.get('MTG_OPTIONS').run.readMode = 'api';
    if (api) gas.enableSheetsApi();
    gas.reads.length = 0;
    gas.promptAnswers = ['1', '10/23'];
    g.previewBusinessMtgSummaries();
    return {gas, message: gas.alerts[gas.alerts.length - 1].message};
  };
  const withApi = run(true);
  assert.match(withApi.message, /「新FMT」：.*（変化のある案件 4・停滞 0・確認事項 3）/);
  assert.doesNotMatch(withApi.message, /※ Sheets API/);
  assert.ok(withApi.gas.sheetsApiCalls.some(c => c.args && c.args.includeGridData), 'Sheets API で読む');
  assert.deepStrictEqual(withApi.gas.reads.filter(r => ['新FMT', '変更履歴_差分', '変更時点スナップショット'].indexOf(r.sheet) >= 0).map(r => r.sheet), [],
    '確かめ・作成で、元のシートを SpreadsheetApp で読まない');
  const without = run(false);
  assert.match(without.message, /（変化のある案件 4・停滞 0・確認事項 3）/);
  assert.match(without.message, /※ Sheets API（拡張サービス）が使えません。資料は、このスプレッドシートを SpreadsheetApp で読んで作りました/);
});

test('createBusinessMtgSummaries（readMode: api）：本番の時点コピーの、数式で出している列（数式と、配列の数式が広げたセル）を元の値にする（期待値の列は数式のまま）', () => {
  const {gas, g} = setup();
  gas.get('MTG_OPTIONS').run.readMode = 'api';
  gas.enableSheetsApi();
  const sheet = gas.ss.getSheetByName('新FMT');
  const last = sheet.getLastRow();
  const col = 20;   // 配列の数式の列（先頭の行だけに数式があり、下の行は広げた値）
  for (let r = 3; r <= last; r++) {
    const c = sheet.cell(r, col, true);
    c.v = 10 * r;
    if (r === 3) c.f = '=ARRAYFORMULA(IMPORTRANGE("x","y!A3:A"))';
    else c.spill = true;
  }
  sheet.cell(2, col, true).v = '見込金額';
  const weighted = sheet.cell(3, COL.weighted, true);
  weighted.f = '=G3*0.5';
  // コピーの中では計算し直されて 0 になる（ほかのファイルを読めない）
  const save = g.mtgSaveCopy_;
  g.mtgSaveCopy_ = function () {
    const copy = save.apply(null, arguments);
    const book = g.SpreadsheetApp.openById(copy.id).getSheetByName('新FMT');
    for (let r = 3; r <= last; r++) book.cell(r, col, true).v = 0;
    return copy;
  };
  gas.promptAnswers = ['1', '10/23'];
  g.createBusinessMtgSummaries();
  // 資料の中身を読んだ実行では直さず、新しい実行（続き）で直す（メモリが足りなくならないように。2026/11/05）
  assert.match(gas.alerts[gas.alerts.length - 1].message, /^時間がかかるため、ここで区切りました/);
  const copySheet = gas.created[gas.created.length - 1].getSheetByName('新FMT');
  assert.strictEqual(copySheet.getRange(3, col).getValue(), 0, 'まだ直していない');
  const reads = gas.sheetsApiCalls.length;
  g.continueBusinessMtgSummaries();
  const fixReads = gas.sheetsApiCalls.slice(reads).filter(c => c.args && c.args.includeGridData);
  assert.ok(fixReads.length >= 1 && fixReads.every(c => c.args.ranges.length === 1 && !/formattedValue|dataValidation/.test(c.args.fields)),
    '1シートずつ、値と数式だけを読む');
  for (let r = 3; r <= last; r++) assert.strictEqual(copySheet.getRange(r, col).getValue(), 10 * r, r + '行目は元の値');
  assert.strictEqual(copySheet.getRange(3, col).getFormula(), '', '値にする');
  assert.strictEqual(copySheet.getRange(3, COL.weighted).getFormula(), '=G3*0.5', '期待値の列は数式のまま');
  g.showBusinessMtgSummariesResult();
  assert.match(gas.alerts[gas.alerts.length - 1].message, /時点コピーの、数式で出している列は、元のスプレッドシートの値にしました（新FMT のT列（見込金額））。/);
});

test('Sheets API は sheetsPerRead シートずつ読む（全シートを一度に読むとメモリが足りない）。記録のシートは同じ実行の中で1回だけ読む。中身は一度に読んだときと同じ', () => {
  const run = perRead => {
    const {gas, g} = setup();
    const o = gas.get('MTG_OPTIONS');
    o.run.readMode = 'api';
    o.run.sheetsPerRead = perRead;
    gas.enableSheetsApi();
    gas.promptAnswers = ['1,2', '10/23'];
    g.previewBusinessMtgSummaries();
    const message = gas.alerts[gas.alerts.length - 1].message.replace(/https:\/\/\S+/g, 'URL');
    const grids = gas.sheetsApiCalls.filter(c => c.args && c.args.includeGridData).map(c => c.args.ranges.filter(r => /新FMT/.test(r)).join(','));
    const records = gas.sheetsApiCalls.filter(c => c.method === 'batchGet').length;
    return {message, grids, records};
  };
  const one = run(1);
  const all = run(3);
  assert.deepStrictEqual(one.grids, ["'新FMT'", "'新FMT2'"], '1シートずつ読む');
  assert.deepStrictEqual(all.grids, ["'新FMT','新FMT2'"]);
  assert.deepStrictEqual([one.records, all.records], [2, 2], '記録のシートは「次へ（確かめる）」で1回・作るときに1回だけ（シートを分けて読んでも増えない）');
  assert.strictEqual(one.message, all.message);
  assert.match(one.message, /「新FMT」：.*\n[\s\S]*「新FMT2」：/);
});

test('統合版（readMode: api）：Sheets API で sheetsPerRead シートずつ読んで作る。中身（スライド）は SpreadsheetApp で読んだときと同じ。元の追跡シートは SpreadsheetApp で読まない', () => {
  const run = (mode, perRead) => {
    const {gas, g} = setup();
    const o = gas.get('MTG_OPTIONS');
    o.combined.enabled = true;
    meetingFolders(gas, []);
    gas.promptAnswers = ['', '10/23'];
    g.createBusinessMtgSummaries();
    o.run.readMode = mode;
    o.run.sheetsPerRead = perRead;
    if (mode === 'api') gas.enableSheetsApi();
    gas.reads.length = 0;
    gas.promptAnswers = ['10/23'];
    g.createBusinessMtgCombinedSummary();
    const deck = gas.decks[gas.decks.length - 1];
    const grids = (gas.sheetsApiCalls || []).filter(c => c.args && c.args.includeGridData).map(c => c.args.ranges.filter(r => /新FMT/.test(r)).join(','));
    const text = stableRequests(deck.requests);
    return {gas, deck, grids, text, message: gas.alerts[gas.alerts.length - 1].message};
  };
  const sheet = run('sheet', 3);
  const api = run('api', 1);
  assert.match(api.deck.title, /_全サブインダストリー_RX Business Meeting用資料$/);
  assert.deepStrictEqual(api.grids, ["'新FMT'", "'新FMT2'"], '1シートずつ読む');
  assert.deepStrictEqual(api.gas.reads.filter(r => /^新FMT/.test(r.sheet)).map(r => r.sheet), [], '追跡シートは SpreadsheetApp で読まない');
  assert.doesNotMatch(api.message, /※ Sheets API/);
  assert.strictEqual(api.text, sheet.text, 'スライドの中身は同じ');
});

/* ---------------- 統合版も区切って続ける ---------------- */

/** 統合版の前に、すべてのサブインダストリーの本番の資料を作っておく */
function combinedReady(gas, g) {
  const o = gas.get('MTG_OPTIONS');
  o.combined.enabled = true;
  const meeting = g.mtgParseDate_('10/23', new Date());
  meetingFolders(gas, [yymmdd(meeting) + '_第5回会議']);
  gas.promptAnswers = ['', '10/23'];
  g.createBusinessMtgSummaries();
  return {o, meeting};
}

/**
 * 別々に作った資料を比べるためのリクエストの文字（時刻は除く。テストの変更の記録は同じ日に続けて書くので、同じ日の動き（直近2か月の動き）の
 * 並びはミリ秒の違いで入れ替わる。文字の行は並べ替えて比べる）
 */
function stableRequests(requests) {
  return JSON.stringify(requests.map(r => (r.insertText ? Object.assign({}, r, {insertText: Object.assign({}, r.insertText,
    {text: String(r.insertText.text).split('\n').sort().join('\n')})}) : r))).replace(/(\d{4}[\/-])?\d{1,2}[\/-]\d{1,2} \d{1,2}:\d{2}/g, 'TIME');
}

/** 資料のスライドの並び（ID）と、作ったときのリクエスト（stableRequests） */
function deckShape(deck) {
  return {slides: deck.slides.map(sl => sl.objectId), requests: stableRequests(deck.requests)};
}

test('統合版：時間がかかれば、サブインダストリーの資料のページを足したところで区切り、続き（continueBusinessMtgSummaries）で残りのページ・表紙などのページ・PDF・格納を作る。できあがりは区切らずに作ったときと同じ', () => {
  const once = (() => {
    const {gas, g} = setup();
    combinedReady(gas, g);
    gas.promptAnswers = ['10/23'];
    g.createBusinessMtgCombinedSummary();
    return {gas, deck: deckShape(gas.decks[gas.decks.length - 1]), message: gas.alerts[gas.alerts.length - 1].message};
  })();
  assert.match(once.message, /「全サブインダストリー」（統合版）：.*（19ページ）/);
  assert.deepStrictEqual(once.deck.slides, Array.from({length: 19}, (_, i) => 'mtg_p' + (i + 1)), '表紙などのページは最後に足して、番号の順に並べる');

  const {gas, g} = setup();
  const {o} = combinedReady(gas, g);
  const sprops = g.PropertiesService.getScriptProperties();
  const handlers = () => gas.triggers.filter(t => t.getHandlerFunction() === 'continueBusinessMtgSummaries');
  // スライドを足すたびに 100秒かかる時計。資料1つ分（100秒）＋次の見積もり（読む 30秒・資料 55秒）は入らない
  const clock = {t: 0};
  g.mtgNow_ = () => clock.t;
  const add = g.mtgDeckAdd_;
  g.mtgDeckAdd_ = (...args) => { clock.t += 100000; return add(...args); };
  o.run.limitMs = 150000;
  const decks = gas.decks.length;
  gas.promptAnswers = ['10/23'];
  g.createBusinessMtgCombinedSummary();
  const first = gas.alerts[gas.alerts.length - 1].message;
  assert.match(first, /^時間がかかるため、ここで区切りました（Apps Script の1回の実行は6分まで）。残りは約1分後に自動で続けます：資料 1件（新FMT2）のページ・表紙・目次・状況のページと PDF・会議のフォルダへの格納とインデックス。/);
  assert.match(first, /統合版（全サブインダストリー）：1\/2サブインダストリーのページを作りました。/);
  assert.strictEqual(gas.decks.length, decks + 1, '資料は1つだけ作り、続きで足していく');
  assert.deepStrictEqual(handlers().map(t => t.options.after), [60000]);
  const saved = JSON.parse(sprops.getProperty('MTG_JOB'));
  assert.strictEqual(saved.kind, 'combined');
  assert.ok(JSON.stringify(saved).length < 9000, 'スクリプトのプロパティの1つの値に入る');
  assert.ok(sprops.getProperty('MTG_JOB_ITEM_0').length < 9000);
  assert.deepStrictEqual([saved.deck.added, saved.page], [7, 12], '足したスライドの数（1つ目の資料の表紙と本編の7枚）と、次の資料の前のページの数（前のページ 5枚 ＋ 7枚）');

  // 途中：統合版も個別の資料も、すぐには作らない（画面に作っている途中の知らせ。「やめて新しく作る」を選ばなければ作らない）
  gas.confirmAnswer = 'NO';
  gas.promptAnswers = ['10/23'];
  g.createBusinessMtgCombinedSummary();
  assert.match(gas.alerts[gas.alerts.length - 1].message, /^前に始めた統合版（全サブインダストリー。会議日 \d{4}\/10\/23。1\/2サブインダストリーのページ。.*「やめて新しく作る」にチェックを入れてください/);
  assert.ok(sprops.getProperty('MTG_JOB'));
  g.showBusinessMtgSummariesResult();
  assert.match(gas.alerts[gas.alerts.length - 1].message, /統合版（全サブインダストリー）を作っている途中です（会議日 \d{4}\/10\/23。1\/2サブインダストリーのページ）。自動で続けています。/);
  gas.confirmAnswer = 'NO';
  gas.promptAnswers = ['', '10/23'];
  g.createBusinessMtgSummaries();
  assert.match(gas.alerts[gas.alerts.length - 1].message, /前に始めた統合版（全サブインダストリー。会議日 \d{4}\/10\/23。1\/2サブインダストリーのページ。/);
  gas.confirmAnswer = 'YES';

  // 続き：1回目は残りの資料のページ、2回目で仕上げ（見積もり 150秒が入らないので、もう一度区切る）
  o.run.limitMs = 230000;   // 資料（100秒）のあと、仕上げの見積もり（150秒）は入らない
  clock.t = 0;
  g.continueBusinessMtgSummaries();
  assert.ok(sprops.getProperty('MTG_JOB'), 'まだ続く');
  assert.strictEqual(JSON.parse(sprops.getProperty('MTG_JOB')).items, 2);
  o.run.limitMs = 400000;
  clock.t = 0;
  g.continueBusinessMtgSummaries();
  assert.deepStrictEqual([sprops.getProperty('MTG_JOB'), handlers().length], [null, 0]);
  const deck = gas.decks[gas.decks.length - 1];
  assert.strictEqual(gas.decks.length, decks + 1);
  assert.deepStrictEqual(deckShape(deck), once.deck, '区切らずに作ったときと同じ');
  g.showBusinessMtgSummariesResult();
  const done = gas.alerts[gas.alerts.length - 1].message;
  assert.match(done, /に終わりました。\n\n「全サブインダストリー」（統合版）：\d{8}_全サブインダストリー_RX Business Meeting用資料\.pdf（19ページ）/);
  assert.match(done, /会議のフォルダ「\d{6}_第5回会議」に格納しました/);
  const index = gas.ss.getSheetByName('INDEX_会議資料');
  assert.match(index.getRange(2, 3).getDisplayValue(), /_全サブインダストリー_RX Business Meeting用資料\.pdf$/);
});

test('統合版：作っている途中でやめた・止まったときは、作りかけの資料をゴミ箱に移す', () => {
  const {gas, g} = setup();
  const {o} = combinedReady(gas, g);
  const clock = {t: 0};
  g.mtgNow_ = () => clock.t;
  const add = g.mtgDeckAdd_;
  g.mtgDeckAdd_ = (...args) => { clock.t += 100000; return add(...args); };
  o.run.limitMs = 150000;
  gas.promptAnswers = ['10/23'];
  g.createBusinessMtgCombinedSummary();
  const deck1 = gas.decks[gas.decks.length - 1].id;
  // 個別の資料を「やめて新しく作る」：作りかけの統合版はゴミ箱へ
  g.mtgNow_ = () => 0;
  g.mtgDeckAdd_ = add;
  gas.promptAnswers = ['1', '10/23'];
  g.previewBusinessMtgSummaries();
  assert.ok(gas.trashed.indexOf(deck1) >= 0, 'やめた統合版はゴミ箱へ');
  assert.strictEqual(g.PropertiesService.getScriptProperties().getProperty('MTG_JOB'), null);
  // 続きで止まった：ゴミ箱に移して、作り直しを案内する
  g.mtgNow_ = () => clock.t;
  g.mtgDeckAdd_ = (...args) => { clock.t += 100000; return add(...args); };
  clock.t = 0;
  gas.promptAnswers = ['10/23'];
  g.createBusinessMtgCombinedSummary();
  const deck2 = gas.decks[gas.decks.length - 1].id;
  g.mtgDeckAdd_ = () => { throw new Error('Slides API の失敗'); };
  clock.t = 0;
  o.run.limitMs = 400000;
  g.continueBusinessMtgSummaries();
  assert.ok(gas.trashed.indexOf(deck2) >= 0, '止まった統合版はゴミ箱へ');
  g.showBusinessMtgSummariesResult();
  assert.match(gas.alerts[gas.alerts.length - 1].message, /統合版（全サブインダストリー）を作る途中で止まりました：Slides API の失敗\ncreateBusinessMtgCombinedSummary\(\) で、作り直してください。/);
});

test('統合版・ひな形（区切って作る）：表紙はひな形のページを毎回複製して使い（文字の枠の ID は複製のときに決める）、元のページは仕上げで消して、番号の順に並べる', () => {
  const {gas, g} = setup();
  const id = '1AbCdEfGhIjKlMnOpQrStUvWxYz0123456789';
  gas.slideTemplates[id] = pptxTemplate();
  g.PropertiesService.getScriptProperties().setProperty('MTG_TEMPLATE_URL', 'https://docs.google.com/presentation/d/' + id + '/edit');
  combinedReady(gas, g);
  gas.promptAnswers = ['10/23'];
  g.createBusinessMtgCombinedSummary();
  const deck = gas.decks[gas.decks.length - 1];
  assert.match(deck.title, /_全サブインダストリー_RX Business Meeting用資料$/);
  assert.strictEqual(deck.slides.length, 19);
  // 複製した表紙の、決まった文字の枠（見出し・会議の名前・日付・名前の4つ）だけ ID を決める
  const dup = deck.requests.find(r => r.duplicateObject).duplicateObject;
  assert.deepStrictEqual(Object.keys(dup.objectIds).sort(), ['g_cover', 'g_cover_date', 'g_cover_name', 'g_cover_subtitle', 'g_cover_title']);
  // 表紙（1・6・13ページ）は複製、ほかは足したスライド
  assert.deepStrictEqual(deck.slides.map(sl => sl.objectId), Array.from({length: 19}, (_, i) => ([0, 5, 12].indexOf(i) >= 0 ? 'mtg_t' : 'mtg_p') + (i + 1)));
  const dups = deck.requests.filter(r => r.duplicateObject);
  assert.deepStrictEqual(dups.map(r => r.duplicateObject.objectIds[r.duplicateObject.objectId]), ['mtg_t6', 'mtg_t13', 'mtg_t1']);
  assert.ok(dups.every(r => r.duplicateObject.objectId === gas.slideTemplates[id].slides[0].objectId), 'どれも元のひな形の1枚目（緑）から');
  // 元のひな形のページはどれも消す
  const removed = deck.requests.filter(r => r.deleteObject).map(r => r.deleteObject.objectId);
  gas.slideTemplates[id].slides.forEach(sl => assert.ok(removed.indexOf(sl.objectId) >= 0, sl.objectId));
  // ひな形の文字（見出し）は複製の枠に書く
  const titles = deck.requests.filter(r => r.insertText && /^mtg_t\d+_k\d+$/.test(r.insertText.objectId)).map(r => r.insertText.text);
  assert.ok(titles.indexOf('全サブインダストリー') >= 0 && titles.indexOf('新FMT') >= 0 && titles.indexOf('新FMT2') >= 0, JSON.stringify(titles));
  // 目次のリンク：資料の表紙は複製の ID
  const links = deck.requests.filter(r => r.updateTextStyle && r.updateTextStyle.style.link).map(r => r.updateTextStyle.style.link.pageObjectId);
  assert.deepStrictEqual(plain(links), ['mtg_p3', 'mtg_p3', 'mtg_p4', 'mtg_p4', 'mtg_t6', 'mtg_t6', 'mtg_t13', 'mtg_t13']);
  // 区切って作っても（ひな形のページの文字の枠は仕事に保存して続きで使う）同じ資料
  const again = setup();
  again.gas.slideTemplates[id] = pptxTemplate();
  again.g.PropertiesService.getScriptProperties().setProperty('MTG_TEMPLATE_URL', 'https://docs.google.com/presentation/d/' + id + '/edit');
  const {o} = combinedReady(again.gas, again.g);
  const clock = {t: 0};
  again.g.mtgNow_ = () => clock.t;
  const add = again.g.mtgDeckAdd_;
  again.g.mtgDeckAdd_ = (...args) => { clock.t += 100000; return add(...args); };
  o.run.limitMs = 150000;
  again.gas.promptAnswers = ['10/23'];
  again.g.createBusinessMtgCombinedSummary();
  for (let n = 0; n < 5 && again.g.PropertiesService.getScriptProperties().getProperty('MTG_JOB'); n++) {
    clock.t = 0;
    o.run.limitMs = 400000;
    again.g.continueBusinessMtgSummaries();
  }
  assert.deepStrictEqual(deckShape(again.gas.decks[again.gas.decks.length - 1]), deckShape(deck));
});

test('統合版の前のページ（表紙・目次・状況・計画）は、会議サマリの中身の一部（mtgCombinedLite_。JSON にして保存できる形）からでも同じに作る', () => {
  const {gas, g} = setup();
  const summaries = [summarize(g, '新FMT'), summarize(g, '新FMT2')];
  const now = summaries[0].now;
  const sections = summaries.map((s, i) => ({summary: s, start: 6 + i * 7}));
  const lite = sections.map(x => ({summary: JSON.parse(JSON.stringify(g.mtgCombinedLite_(x.summary))), start: x.start}));
  assert.ok(lite.every(x => JSON.stringify(x.summary).length < 9000), 'スクリプトのプロパティの1つの値に入る');
  assert.deepStrictEqual(plain(g.mtgCombinedFront_(lite, '2026/10/23', true, now)), plain(g.mtgCombinedFront_(sections, '2026/10/23', true, now)));
  // 基準・選んだ時点と比べたとき（前回比の書き方が変わる）も同じ
  summaries[1].previous = Object.assign({}, summaries[1].previous || {}, {baseline: true, cutoff: new Date(2026, 9, 17).getTime(), date: '2026/10/17'});
  const lite2 = sections.map(x => ({summary: JSON.parse(JSON.stringify(g.mtgCombinedLite_(x.summary))), start: x.start}));
  assert.deepStrictEqual(plain(g.mtgCombinedFront_(lite2, '2026/10/23', false, now)), plain(g.mtgCombinedFront_(sections, '2026/10/23', false, now)));
  // 前のページの数と、一度に作る並び（mtgCombinedSlides_）の前のページは同じ
  assert.strictEqual(g.mtgCombinedFrontCount_(), 5);
  assert.deepStrictEqual(plain(g.mtgCombinedSlides_(summaries, '2026/10/23', true).slice(0, 5)), plain(g.mtgCombinedFront_(
    [{summary: summaries[0], start: 6}, {summary: summaries[1], start: 6 + g.mtgSlides_(summaries[0], 5, {appendix: false}).length}], '2026/10/23', true, now)));
});

test('資料の件数・想定売上合計・期待値合計は、シートの行のうちステータスに「失注」を含む行だけを除いた件数・列の合計と必ず同じ（得意先・案件名が空の行も数える。文字の値は足さない。辞退などは除かない）。diagnoseBusinessMtgTotals で突き合わせる', () => {
  const {gas, g, sheet} = setup({edits: false});
  const rules = gas.get('DIFF_RULES');
  const before = g.mtgReadDeals_(sheet, rules['新FMT']);   // 前回の時点コピーの代わり（9行目以降を足す前）
  // 3行目〜8行目：A社 30/10（初回訪問）・B社 50/50（受注）・C社 20/5（提案中）・D社 空・E社 80/40・F社 10/3。9行目以降に足す
  const put = (row, values) => Object.keys(values).forEach(key => sheet.getRange(row, COL[key]).setValue(values[key]));
  put(9, {customer: 'G社', status: 'C-失注', amount: 7, weighted: 1});
  put(10, {customer: 'H社', status: '辞退', amount: 4, weighted: 2});   // 失注ではない（シートの「失注」だけを除く）
  put(11, {amount: 2.5, weighted: 0.5});                                // 得意先・案件名が空の行（シートの合計には入るので数える）
  put(12, {customer: 'I社', amount: '約100'});                          // 文字（シートの合計にも入らないので足さない）
  const last = sheet.getLastRow() - 2;
  const column = key => sheet.getRange(3, COL[key], last, 1).getValues().map(r => r[0]);
  const statuses = sheet.getRange(3, COL.status, last, 1).getDisplayValues().map(r => r[0]);
  const keep = statuses.map(st => st.indexOf('失注') < 0);
  const sheetSum = key => column(key).reduce((a, v, i) => a + (typeof v === 'number' && keep[i] ? v : 0), 0);
  assert.deepStrictEqual([sheetSum('amount'), sheetSum('weighted')], [30 + 50 + 20 + 80 + 10 + 4 + 2.5, 10 + 50 + 5 + 40 + 3 + 2 + 0.5]);
  const raw = summarize(g, '新FMT');
  const s = plain(raw);
  assert.deepStrictEqual([s.kpi.counted, s.kpi.countedAmount, s.kpi.countedWeighted, s.bridge.endCount, s.bridge.amountEnd, s.bridge.end],
    [9, sheetSum('amount'), sheetSum('weighted'), 9, sheetSum('amount'), sheetSum('weighted')], 'シートで失注の行を除いて数えた・足したのと同じ（A〜F・H・11行目・I社）');
  const slide = plain(g.mtgSlides_(raw))[1];
  assert.deepStrictEqual(roleOf(slide, 'tile-value').slice(0, 3).map(el => el.text.split('　')[0]), ['9件', '196.5', '110.5']);
  assert.match(textOf(plain(g.mtgSlides_(raw))[3]), /期待値（失注除く）は|期待値の増減（失注除く・百万円）/);
  assert.strictEqual(raw.quarters.reduce((a, q) => a + q.value, 0), sheetSum('weighted'), '受注月別の期待値を合わせると期待値合計');
  assert.strictEqual(raw.stages.filter(st => st.kind !== 'lost').reduce((a, st) => a + st.weighted, 0), sheetSum('weighted'), 'ステータス別も');
  assert.strictEqual(g.mtgDealLabel_(raw.changes.concat(raw.focus).find(d => d.row === 11) || {row: 11}), '（得意先・案件名なし：11行目）');

  // 前回：時点コピーの同じ行を同じ数え方で（足した行は新規）
  const withCopy = plain(summarize(g, '新FMT', {copy: {table: before, title: '時点コピー', url: 'u'}}));
  assert.deepStrictEqual([withCopy.bridge.startCount, withCopy.bridge.amountStart, withCopy.bridge.start], [6, 190, 108]);

  // 突き合わせ（読むだけ）
  gas.promptAnswers = ['1'];
  g.diagnoseBusinessMtgTotals();
  const text = gas.alerts[gas.alerts.length - 1].message;
  assert.match(text, /■ 新FMT\n　数える行：見出しの下で、得意先・案件名・ステータス・想定売上・期待値のどれかが入っている 10行（失注 1行）\n　案件数（失注除く）：9件/);
  assert.match(text, new RegExp('　想定売上（' + g.diffColumnLetter_(COL.amount) + '列）：列の合計 203.5 − 失注の行 7 ＝ 資料 196.5\\n　　数値でない値（文字・エラー。足していません）：12行目「約100」'));
  assert.match(text, new RegExp('　期待値（' + g.diffColumnLetter_(COL.weighted) + '列）：列の合計 111.5 − 失注の行 1 ＝ 資料 110.5'));
  assert.match(text, /得意先・案件名が空の行（数えています）：11行目/);
  assert.match(text, /　　列の中身：数式なし（手入力の値）/);
  // 空のセル（D社は想定売上・期待値とも空。I社は想定売上が文字・期待値が空）：ステータスごとの行数と例の行
  assert.deepStrictEqual(text.split('\n').filter(l => /空のセル/.test(l)),
    ['　　空のセル（失注を除く 1行）：（空欄） 1行（6行目）', '　　空のセル（失注を除く 2行）：（空欄） 2行（6行目・12行目）']);
  assert.match(text, /　　C-失注：1件・7・1　← 除く\n/);
  assert.match(text, /　　辞退：1件・4・2\n/);
});

test('列の見出しを変えても（受注月 → 受注予定月。columnAliases）、前の見出しの時点コピー・変更の記録・変更時点スナップショット・削除した行の記録を同じ列として読む（見出しを変えただけでは変化にしない）。設定を新しい見出しにしたときも同じ', () => {
  const {gas, g, sheet} = setup({edits: false});
  const rules = g.DIFF_RULES || null;
  const before = g.mtgReadDeals_(sheet, rules ? rules['新FMT'] : {headerRow: 2});   // 前の見出し（受注月）のときの時点コピーの代わり
  sheet.getRange(2, COL.orderMonth).setValue('受注予定月');
  assert.strictEqual(g.mtgCanonicalLabel_('受注予定月'), g.credNormalize_('受注月'), 'どの見出しも設定の見出しにそろえる');
  assert.strictEqual(g.mtgCanonicalLabel_('受注月\n(yy/mm)'), g.credNormalize_('受注月'));
  const after = g.mtgReadDeals_(sheet, rules ? rules['新FMT'] : {headerRow: 2});
  assert.deepStrictEqual(after.deals.map(d => d.orderMonthText), before.deals.map(d => d.orderMonthText), '今の見出しで読める');
  assert.deepStrictEqual(Object.keys(after.deals[0].cells).sort(), Object.keys(before.deals[0].cells).sort(), '時点コピーと今の行を同じキーで比べる');
  const s = plain(summarize(g, '新FMT', {copy: {table: before, title: '時点コピー', url: 'u'}}));
  assert.ok(!s.changes.some(c => (c.columns || []).some(col => /受注/.test(col))), '見出しを変えただけでは変化にしない');
  // 前の見出しで記録した削除した行
  const removed = g.mtgParseRemoved_('得意先: X社\n案件名: Y案件\n案件ステータス: 提案中\n受注月: 2026/12', after.headers);
  assert.deepStrictEqual([removed.customer, removed.project, removed.orderMonthText], ['X社', 'Y案件', '2026/12']);
  // 必須項目の未入力は、シートに書いてある見出しで出す
  sheet.getRange(3, COL.orderMonth).setValue('');
  assert.ok(g.mtgReadDeals_(sheet, rules ? rules['新FMT'] : {headerRow: 2}).deals[0].missing.indexOf('受注予定月') >= 0);
  // 設定も新しい見出しにしたとき（columns を「受注予定月」、前の見出しを columnAliases に）：前の見出しの記録も新しい見出しにそろえる
  const o = gas.get('MTG_OPTIONS');
  o.columns.orderMonth = '受注予定月';
  o.columnAliases.orderMonth = ['受注月(yy/mm)', '受注月'];
  assert.strictEqual(g.mtgCanonicalLabel_('受注月'), g.credNormalize_('受注予定月'));
  sheet.getRange(3, COL.orderMonth).setValue(before.deals[0].orderMonthText);
  // 時点コピー（前の見出し「受注月」のまま）は、資料を作るときに今の設定で読む
  sheet.getRange(2, COL.orderMonth).setValue('受注月');
  const oldCopy = g.mtgReadDeals_(sheet, rules ? rules['新FMT'] : {headerRow: 2});
  sheet.getRange(2, COL.orderMonth).setValue('受注予定月');
  const renamed = plain(summarize(g, '新FMT', {copy: {table: oldCopy, title: '時点コピー', url: 'u'}}));
  assert.ok(!renamed.changes.some(c => (c.columns || []).some(col => /受注/.test(col))));
  assert.ok(renamed.gaps.orderMonth === undefined, '受注予定月の列として読める');
});

test('リード文は中身にかからない：名前に改行（CR など）が入っていても、行の数を数えて、入らなければ小さくし、それでも入らなければ「…」で切る。資料の文字の CR は改行にそろえる', () => {
  const gas = createGas();
  const g = gas.global;
  const S = gas.get('MTG_SLIDE');
  // 長いシナリオの名前（CR 入り。シートの値に入っていることがある）
  const long1 = '11-02.制作・本部業務の生産性を高め\r成長原資を創出する';
  const long2 = '11-01.組合員の本音を起点とした商品開発・組合員獲得手法の変革';
  const sheet = portfolioSheet(gas, [['A社', long1, 'A-受注済み(100%)', '300', '300', '5', '3', '', ''], ['B社', long2, 'B-選定中(70%)', '200', '140', '5', '3', '', ''],
    ['C社', long1 + ', ' + long2, 'C-提案中(50%)', '100', '50', '5', '3', '', ''], ['D社', long2, 'D-ヒアリング中(20%)', '50', '10', '5', '3', '', '']]);
  const table = g.mtgReadDeals_(sheet, gas.get('DIFF_RULES')['新FMT']);
  const p = g.mtgPortfolioOf_(table.deals, new Date('2026-11-04T12:00:00+09:00'), table);
  const raw = g.mtgPortfolioSlides_(p)[0];
  const slide = plain(g.mtgNumberSlides_({source: '新FMT'}, [raw], 1)[0]);
  const leads = slide.elements.filter(el => el.role === 'lead');
  assert.ok(leads.length >= 1);
  const bottom = Math.max.apply(null, leads.map(el => el.y + el.h));
  assert.ok(bottom <= g.mtgContentTop_(raw) + 0.01, 'リード文が中身にかかる：' + bottom + ' > ' + g.mtgContentTop_(raw));
  assert.ok(leads.every(el => !/\r/.test(el.text)), 'リード文に CR を残さない');
  const lines = leads.reduce((n, el) => n + el.text.split('\n').length, 0);
  assert.ok(bottom - S.leadY >= lines * leads[0].size * S.leadLine - 0.01, '行の数（名前の中の改行も）を数えた高さ');
  // 資料の文字（Slides に送る文字）にも CR を残さない
  const requests = plain(g.mtgSlideRequests_(slide, 'p1', 1));
  assert.ok(requests.filter(r => r.insertText).every(r => !/\r/.test(r.insertText.text)));

  // とても長いリード文：小さくしても入らなければ、入る行で「…」で切る（中身にはかからない）
  const huge = plain(g.mtgLead_('あ'.repeat(400) + '\n' + 'い'.repeat(400), S.top));
  const hb = Math.max.apply(null, huge.map(el => el.y + el.h));
  assert.ok(hb <= S.top + 0.01);
  assert.ok(huge.every(el => el.size === S.leadMinSize));
  assert.match(huge[huge.length - 1].text, /…$/);
  // 短いリード文は大きさを変えない
  assert.ok(plain(g.mtgLead_('短い文。\n補足。')).every(el => el.size === S.leadSize));
});

/** 実行の強制終了（メモリ不足など。catch できない）のまねをする：fn の中では、仕事とトリガーを消さない（catch の片付けが動かなかったことにする） */
function crashing(g, fn) {
  const keep = ['mtgJobClear_', 'mtgJobDeleteTriggers_', 'mtgDeckDiscard_'].map(k => [k, g[k]]);
  keep.forEach(([k]) => { g[k] = () => {}; });
  try {
    assert.throws(fn, /メモリ不足/);
  } finally {
    keep.forEach(([k, f]) => { g[k] = f; });
  }
}

test('実行が強制終了されても（メモリ不足など）、資料ごとに保存した進み具合から、安全のためのトリガーで続ける。同じところで何度も止められたら、知らせを残してやめる', () => {
  const {gas, g} = setup();
  const sprops = g.PropertiesService.getScriptProperties();
  const handlers = () => gas.triggers.filter(t => t.getHandlerFunction() === 'continueBusinessMtgSummaries');
  const exportDeck = g.mtgExportDeck_;
  let calls = 0;
  g.mtgExportDeck_ = (...args) => { if (++calls === 2) throw new Error('メモリ不足のためエラーが発生しました。'); return exportDeck(...args); };
  gas.promptAnswers = ['', '10/23'];
  crashing(g, () => g.mtgRunStart_(false, g.mtgParseDate_('10/23', new Date()), ['新FMT', '新FMT2'], false, null));
  const saved = JSON.parse(sprops.getProperty('MTG_JOB'));
  assert.deepStrictEqual([saved.items, saved.running], [1, true], '1つ目の資料まで保存してある（実行中のまま）');
  assert.deepStrictEqual(handlers().map(t => t.options.after), [420000], '安全のためのトリガー（6分の上限より後）');
  // 続き：止められた回数を数え、2つ目の資料から続ける（1つ目は作り直さない）
  g.mtgExportDeck_ = exportDeck;
  const decks = gas.decks.length;
  g.continueBusinessMtgSummaries();
  assert.deepStrictEqual(gas.decks.slice(decks).map(d => d.title.replace(/^\d{8}_/, '')), ['新FMT2_RX Business Meeting用資料_試作']);
  assert.deepStrictEqual([sprops.getProperty('MTG_JOB'), handlers().length], [null, 0], '終わったら仕事とトリガーを消す');
  g.showBusinessMtgSummariesResult();
  assert.match(gas.alerts[gas.alerts.length - 1].message, /「新FMT」：[\s\S]*「新FMT2」：/);

  // 同じところで maxCrashes（2）回を超えて止められたら、やめて知らせを残す
  calls = 0;
  g.mtgExportDeck_ = (...args) => { if (++calls === 2) throw new Error('メモリ不足のためエラーが発生しました。'); return exportDeck(...args); };
  crashing(g, () => g.mtgRunStart_(false, g.mtgParseDate_('10/23', new Date()), ['新FMT', '新FMT2'], false, null));
  const job = JSON.parse(sprops.getProperty('MTG_JOB'));
  sprops.setProperty('MTG_JOB', JSON.stringify(Object.assign(job, {crashes: 2})));
  g.continueBusinessMtgSummaries();
  assert.deepStrictEqual([sprops.getProperty('MTG_JOB'), handlers().length], [null, 0]);
  g.showBusinessMtgSummariesResult();
  assert.match(gas.alerts[gas.alerts.length - 1].message, /会議サマリを作る実行が、同じところで 3回止められました（メモリ不足・6分の上限など。/);
  g.mtgExportDeck_ = exportDeck;
});

test('統合版：実行が強制終了されたら、足しかけたスライドを消して、保存した資料の次から続ける（できあがりは止められなかったときと同じ）', () => {
  const once = (() => {
    const {gas, g} = setup();
    combinedReady(gas, g);
    gas.promptAnswers = ['10/23'];
    g.createBusinessMtgCombinedSummary();
    return deckShape(gas.decks[gas.decks.length - 1]).slides;
  })();
  const {gas, g} = setup();
  combinedReady(gas, g);
  const sprops = g.PropertiesService.getScriptProperties();
  const add = g.mtgDeckAdd_;
  let calls = 0;
  // 2つ目の資料のスライドを足したところで止められる（進み具合は保存されない）
  g.mtgDeckAdd_ = (...args) => { add(...args); if (++calls === 2) throw new Error('メモリ不足のためエラーが発生しました。'); };
  crashing(g, () => g.mtgCombinedStart_(g.mtgParseDate_('10/23', new Date()), null));
  const saved = JSON.parse(sprops.getProperty('MTG_JOB'));
  assert.deepStrictEqual([saved.kind, saved.items, saved.running], ['combined', 1, true]);
  const deck = gas.decks[gas.decks.length - 1];
  assert.ok(deck.slides.length > 7, '足しかけたスライドが残っている');
  g.mtgDeckAdd_ = add;
  g.continueBusinessMtgSummaries();
  assert.strictEqual(sprops.getProperty('MTG_JOB'), null);
  assert.deepStrictEqual(deck.slides.map(sl => sl.objectId), once, '止められなかったときと同じ並び');
  g.showBusinessMtgSummariesResult();
  assert.match(gas.alerts[gas.alerts.length - 1].message, /「全サブインダストリー」（統合版）：.*（19ページ）/);
});

test('上書き（画面の「前に作った同じ資料を上書きする」）：前に作った同じ資料の PDF の中身を書き換え、ファイル（リンク）を変えない。外すと新しいファイル。上書きできなければ新しいファイルに作る', () => {
  const {gas, g} = setup();
  const {meeting} = combinedReady(gas, g);   // 本番（新FMT・新FMT2）を会議のフォルダに格納してある
  const file = meeting.replace(/\//g, '') + '_新FMT_RX Business Meeting用資料.pdf';
  const live = () => gas.driveFiles.filter(f => f.name === file && gas.trashed.indexOf(f.id) < 0);
  const first = live();
  assert.strictEqual(first.length, 1);
  const index = gas.ss.getSheetByName('INDEX_会議資料');
  const indexText = () => JSON.stringify(plain(index.getRange(2, 1, 1, index.getLastColumn()).getDisplayValues()));
  const before = indexText();
  // 上書きする：同じファイルの中身を Drive API で書き換える（新しい PDF は作らない）
  const fetched = gas.fetches.length;
  const r1 = g.runMeetingMaterials('business', true, meeting, ['新FMT'], false, '', true);
  const uploads = gas.fetches.slice(fetched).filter(f => /\/upload\/drive\/v3\/files\//.test(f.url));
  assert.strictEqual(uploads.length, 1, 'Drive API で中身を書き換える');
  assert.ok(uploads[0].url.indexOf('/files/' + first[0].id + '?uploadType=media') > 0);
  assert.strictEqual(uploads[0].params.method, 'patch');
  assert.deepStrictEqual(live().map(f => [f.id, f.folder]), [[first[0].id, first[0].folder]], '同じファイルが会議のフォルダに1つ');
  assert.match(r1.message, /（前の資料に上書き。リンクはそのまま）/);
  assert.strictEqual(indexText(), before, 'インデックスのリンクも同じ');
  // 外す：新しいファイルに作り、前のファイルはゴミ箱へ（リンクが変わる）
  const r2 = g.runMeetingMaterials('business', true, meeting, ['新FMT'], false, '', false);
  assert.strictEqual(live().length, 1);
  assert.notStrictEqual(live()[0].id, first[0].id, 'リンクが変わる');
  assert.ok(gas.trashed.indexOf(first[0].id) >= 0);
  assert.doesNotMatch(r2.message, /前の資料に上書き/);
  // 上書きできない（権限など）：新しいファイルに作る（止めない）
  const now = live()[0].id;
  gas.fetchStatuses = [403];
  const r3 = g.runMeetingMaterials('business', true, meeting, ['新FMT'], false, '', true);
  assert.notStrictEqual(live()[0].id, now);
  assert.doesNotMatch(r3.message, /前の資料に上書き/);
  // 試作も、保存先の同じ名前の試作を上書きする
  g.runMeetingMaterials('business', false, meeting, ['新FMT2'], false, '', true);
  const draftName = meeting.replace(/\//g, '') + '_新FMT2_RX Business Meeting用資料_試作.pdf';
  const draft = gas.driveFiles.filter(f => f.name === draftName && gas.trashed.indexOf(f.id) < 0);
  g.runMeetingMaterials('business', false, meeting, ['新FMT2'], false, '', true);
  assert.deepStrictEqual(gas.driveFiles.filter(f => f.name === draftName && gas.trashed.indexOf(f.id) < 0).map(f => f.id), draft.map(f => f.id));
  // 統合版も
  g.runMeetingMaterials('combined', true, meeting, [], false, '', false);
  const combinedName = meeting.replace(/\//g, '') + '_全サブインダストリー_RX Business Meeting用資料.pdf';
  const c1 = gas.driveFiles.filter(f => f.name === combinedName && gas.trashed.indexOf(f.id) < 0).map(f => f.id);
  const rc = g.runMeetingMaterials('combined', true, meeting, [], false, '', true);
  assert.deepStrictEqual(gas.driveFiles.filter(f => f.name === combinedName && gas.trashed.indexOf(f.id) < 0).map(f => f.id), c1);
  assert.match(rc.message, /（前の資料に上書き。リンクはそのまま）/);
});

test('期待値の週次推移（試作）：直近12週の週末の期待値（失注除く）を、変更の記録から案件ごとに出し、前の週からの増減で色を付ける。動いた案件は増減の大きい順', () => {
  const {gas, g, sheet} = setup({edits: false});
  // A社：30日前に期待値 10 → 15。C社：10日前に失注（5 → 0）。E社：今日 40 → 60。B社（受注 50）・D社（空）・F社（3）は動かない
  aged(gas, 30, () => g.recordDiffEdit(gas.edit(sheet, 'H3', '15')));
  aged(gas, 10, () => g.recordDiffEdit(gas.edit(sheet, 'F5', '失注')));
  aged(gas, 20, () => g.recordDiffEdit(gas.edit(sheet, 'F3', 'B-クロージング中(70%)')));   // A社：20日前に確度 B に（確度の無いステータス → B）
  g.recordDiffEdit(gas.edit(sheet, 'H7', '60'));
  const now = new Date();
  const data = plain(g.mtgWeeklyData_(gas.ss, ['新FMT'], now));
  const weeks = data.weeks.list;
  assert.strictEqual(weeks.length, 12);
  assert.ok(weeks[weeks.length - 1].current && weeks.slice(0, -1).every((w, k) => w.end === weeks[k + 1].start), '週は続いている（月曜〜日曜。最後は今週）');
  const x = data.sheets[0];
  assert.deepStrictEqual(x.deals.map(d => d.customer), ['E社', 'A社', 'C社'], '動いた案件だけ。増減の大きい順（同じなら今の期待値の大きい順）');
  const [e, a, cc] = x.deals;
  const ago = days => now.getTime() - days * 86400000;
  assert.deepStrictEqual([a.before, a.values[a.values.length - 1]], [10, 15]);
  a.values.forEach((v, k) => assert.strictEqual(v, weeks[k].end < ago(30) ? 10 : 15, weeks[k].label));
  assert.deepStrictEqual([cc.before, cc.values[cc.values.length - 1]], [5, 0], '失注の週からは 0');
  cc.values.forEach((v, k) => assert.strictEqual(v, weeks[k].end < ago(10) ? 5 : 0, weeks[k].label));
  assert.deepStrictEqual([e.before, e.values.slice(-2)], [40, [40, 60]], '今週だけ増えた');
  assert.strictEqual(x.unchanged, 3);
  assert.deepStrictEqual([x.before, x.totals[x.totals.length - 1]], [10 + 50 + 5 + 40 + 3, 15 + 50 + 0 + 60 + 3], '合計は失注を除く（動かなかった案件も含む）');
  // 確度別（週末のステータスの確度）：A社は 20日前から B。ほかは確度の無いステータスなので「未設定」。合わせると合計
  x.ranks.forEach((m, k) => {
    assert.strictEqual(m.B, weeks[k].end < ago(20) ? 0 : 15, weeks[k].label + ' の B');
    assert.strictEqual(Object.keys(m).reduce((sum, key) => sum + m[key], 0), x.totals[k], weeks[k].label + ' の合計');
  });
  assert.deepStrictEqual(Object.keys(x.ranksBefore), ['A', 'B', 'C', 'D', '創注', '未設定']);
  // スライド：確度別（行は週、列は確度と合計）→ 案件別（見出しの行（名前・12週・期間の増減）、合計の行、案件の行）。色は前の週からの増減
  const slides = plain(g.mtgWeeklySlides_(data, now));
  assert.deepStrictEqual(slides.map(sl => sl.title), ['期待値の週次推移（新FMT・確度別）', '期待値の週次推移（新FMT）']);
  const rankSlide = slides.shift();
  assert.deepStrictEqual(roleOf(rankSlide, 'rank-head').map(el => el.text), ['週（週末の期待値）', 'A', 'B', 'C', 'D', '創注', '未設定', '合計']);
  assert.strictEqual(roleOf(rankSlide, 'rank-week').length, 13, '12週と期間の増減');
  assert.deepStrictEqual(roleOf(rankSlide, 'rank-delta').map(el => el.text), ['±0', '+15', '±0', '±0', '±0', '+5', '+20']);
  const S = gas.get('MTG_SLIDE');
  rankSlide.elements.filter(el => /^(rank|legend)/.test(el.role || '')).forEach(el => assert.ok(el.y + el.h <= S.bottom + 0.01, 'ページに入る：' + (el.text || el.role)));
  const table = slides[0].elements.find(el => el.type === 'table');
  assert.strictEqual(table.columns.length, 14);
  assert.match(table.rows[0].cells[12].text, /（今）$/);
  assert.deepStrictEqual(table.rows.slice(1).map(r => r.cells[0].text), ['合計（失注除く）', 'E社／販促DX', 'A社／アプリ刷新', 'C社／店舗什器']);
  const o = gas.get('MTG_OPTIONS').weekly;
  const eRow = table.rows[2].cells;
  assert.strictEqual(eRow[12].fill, o.upColors[2], '今週の増（いちばん大きい）は濃い緑');
  assert.strictEqual(eRow[13].text, '+20');
  const cRow = table.rows[4].cells;
  assert.ok(cRow.slice(1, 13).some(cell => o.downColors.indexOf(cell.fill) >= 0), '減は灰');
  assert.ok(roleOf(slides[0], 'legend').some(el => el.text === '増（大）'));
  assert.match(leadOf(slides[0]), /^直近12週（\d+\/\d+週〜）の期待値（失注除く）は 108 → 128百万円（\+20）。/);
  // 2つ以上のシートなら、最初にサブインダストリーごとの合計
  const two = plain(g.mtgWeeklySlides_(plain(g.mtgWeeklyData_(gas.ss, ['新FMT', '新FMT2'], now)), now));
  assert.deepStrictEqual(two.slice(0, 4).map(sl => sl.title), ['期待値の週次推移（サブインダストリー別）', '期待値の週次推移（確度別・2サブインダストリー）',
    '期待値の週次推移（新FMT・確度別）', '期待値の週次推移（新FMT）']);
  assert.deepStrictEqual(two[0].elements.find(el => el.type === 'table').rows.slice(1).map(r => r.cells[0].text), ['合計', '新FMT', '新FMT2']);
  // エディタから：シートを選んで PDF（試作）を保存先に作る
  gas.promptAnswers = ['1'];
  g.createBusinessMtgWeeklyHeatmap();
  assert.match(gas.alerts[gas.alerts.length - 1].message, /^期待値の週次推移の資料（試作）を作りました：\d{8}_期待値の週次推移_試作\.pdf（2ページ）/);
});

test('backfillBusinessMtgWeeklyRecords：週次推移のスプレッドシートの「記録_週次」に、記録の無い終わった週の値を逆算して書く（記録のある週・シートは書かない。何度実行しても重ねない）', () => {
  const {gas, g, sheet} = setup({edits: false});
  aged(gas, 30, () => g.recordDiffEdit(gas.edit(sheet, 'H3', '15')));   // A社：期待値 10 → 15（30日前）
  aged(gas, 10, () => g.recordDiffEdit(gas.edit(sheet, 'F5', '失注')));  // C社：失注（10日前）
  const props = g.PropertiesService.getScriptProperties();
  const o = gas.get('MTG_OPTIONS').weekly;
  assert.throws(() => g.backfillBusinessMtgWeeklyRecords(), /スクリプトのプロパティ「MTG_WEEKLY_SPREADSHEET」に、期待値の週次推移のスプレッドシートの URL を入れてください/);
  const book = g.SpreadsheetApp.create('期待値の週次推移');
  props.setProperty('MTG_WEEKLY_SPREADSHEET', book.getUrl());
  assert.throws(() => g.backfillBusinessMtgWeeklyRecords(), /「記録_週次」シートがありません。.*updateWeeklyHeatmap\(\) を1回実行してから/);
  const record = book.insertSheet('記録_週次');
  record.getRange(1, 1, 1, 7).setValues([['週', 'サブインダストリー', '時点', '出どころ', '記録日時', '分割', '案件']]);
  assert.throws(() => g.backfillBusinessMtgWeeklyRecords(), /1行目の見出しが「週（月曜）・サブインダストリー・時点・出どころ・記録日時・分割・案件（JSON）」ではありません/);
  record.getRange(1, 1, 1, 7).setValues([o.recordHeader]);
  // 時点コピーから記録した週（週次推移のスプレッドシートのプロジェクトが書いた行）は書かない
  const weeks = g.mtgWeeklyWeeks_(new gas.Date(), o.weeks);
  const key = k => g.Utilities.formatDate(new gas.Date(weeks.list[k].start), 'Asia/Tokyo', 'yyyy/MM/dd');
  record.getRange(2, 1, 1, 7).setValues([[key(10), '新FMT', '', '時点コピー', '', '1/1', '[]']]);
  const message = g.backfillBusinessMtgWeeklyRecords();
  assert.match(message, /^期待値の週次推移の記録（逆算）を書きました（12週・23行。/, '終わった11週と、その前の週 × 2シート（時点コピーの記録がある1つを除く）');
  const rows = record.getRange(3, 1, record.getLastRow() - 2, 7).getValues();
  assert.strictEqual(rows.length, 23);
  assert.ok(rows.every(r => r[3] === '逆算' && r[5] === '1/1'));
  assert.ok(!rows.some(r => r[0] === key(10) && r[1] === '新FMT'));
  assert.strictEqual(record.getRange(3, 7).getNumberFormat(), '@', '文字として書く（「=」で始まる名前も数式にならない）');
  const items = (week, name) => JSON.parse(rows.find(r => r[0] === week && r[1] === name)[6]);
  const deal = (list, customer) => list.find(x => x[0] === customer);
  // 最初の週の前の週：A社は 10（30日前に 15 に変えた）
  const first = g.Utilities.formatDate(new gas.Date(weeks.before - 7 * 86400000), 'Asia/Tokyo', 'yyyy/MM/dd');
  assert.strictEqual(rows[0][0], first);
  assert.strictEqual(rows[0][2], g.Utilities.formatDate(new gas.Date(weeks.before), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm'), '時点は週の終わり（次の月曜 0時）');
  assert.strictEqual(deal(items(first, '新FMT'), 'A社')[3], 10);
  assert.strictEqual(deal(items(first, '新FMT'), 'A社')[4], 3, '行');
  // 2〜3週前の週：A社は 15、C社は失注の前（失注にしたのは10日前）
  const mid = items(key(8), '新FMT');
  assert.strictEqual(deal(mid, 'A社')[3], 15);
  assert.notStrictEqual(deal(mid, 'C社')[2], '失注');
  assert.ok(items(key(8), '新FMT2').length > 0);
  // 2回目：書く週は無い
  assert.match(g.backfillBusinessMtgWeeklyRecords(), /^逆算して書く週はありません/);
  assert.strictEqual(record.getLastRow(), 25);
});
