'use strict';

const {test, assert} = require('./lib/harness');
const {createGas: createMockGas, plain} = require('./lib/gas-mock');
const {withRunDialog} = require('./lib/meeting-run');
const createGas = options => withRunDialog(createMockGas(options));

/*
 * 会議サマリの報告案件版（MeetingReport.gs）
 * 追跡シート（2行目が見出し。追跡範囲は D3:AF）：D 得意先 / E 案件名 / F 案件ステータス / G 想定売上 / H 期待値 / I 受注月 /
 *   J 活動状況 / K 活動における課題 / L アカウント責任者 / M 先方部門 / N 先方担当役職 / O 次回アクション / P RXシナリオ構成 /
 *   Q サービスパッケージ合算 / R 商談記録 / S 戦略 / T 価値創出 / AG 最終更新日時 / AJ 報告フラグ（追跡範囲の外）
 */
const WIDTH = 36;
const COL = {customer: 4, project: 5, status: 6, amount: 7, weighted: 8, orderMonth: 9, activity: 10, issue: 11, owner: 12,
  clientDept: 13, clientTitle: 14, nextAction: 15, scenario: 16, scenarioAmount: 17, record: 18, strategy: 19, valueCase: 20, bx: 21,
  stamp: 33, reportFlag: 36};
const HEADERS = {customer: '得意先', project: '案件名', status: '案件ステータス', amount: '想定売上規模（百万）',
  weighted: '期待値調整済\n想定売上規模（百万）', orderMonth: '受注月', activity: '活動状況', issue: '活動における課題',
  owner: 'アカウント責任者', clientDept: '先方部門', clientTitle: '先方担当役職', nextAction: '次回アクション', scenario: 'RXシナリオ構成',
  scenarioAmount: 'サービスパッケージ合算（百万円）', record: '商談記録（ＵＲＬ）', strategy: '提案を勝ち取るための戦略・差異化要素',
  valueCase: '想定される価値創出のケース／期待される導入効果', bx: 'BX担当', stamp: '最終更新日時', reportFlag: '報告フラグ'};
const STATUSES = ['創注-仮検討(10%)', 'D-ヒアリング中(20%)', 'C-提案中(50%)', 'B-クロージング中(70%)', 'A-受注済み(100%)', '失注'];

function row(values) {
  const line = new Array(WIDTH).fill('');
  Object.keys(values).forEach(key => { line[COL[key] - 1] = values[key]; });
  return line;
}

const DEALS = [
  {customer: 'A社', project: '店舗DX基盤の刷新', status: 'C-提案中(50%)', amount: 100, weighted: 50, orderMonth: '2026/12', activity: '11/2 役員向けに最終提案',
    issue: '情報システム部門の稼働が逼迫', owner: '佐藤', clientDept: '経営企画部', clientTitle: '部長', nextAction: '11/15 稟議資料の事前確認',
    scenario: '店舗オペレーション効率化, 需要予測', scenarioAmount: 80, record: 'https://drive.google.com/drive/folders/abc',
    strategy: '業務設計から運用定着まで一括で提案する', valueCase: '', bx: '山田', reportFlag: true},
  {customer: 'B社', project: '需要予測', status: 'D-ヒアリング中(20%)', amount: 30, weighted: 6, orderMonth: '2027/03', owner: '鈴木', reportFlag: false},
  {customer: 'C社', project: '販促最適化', status: 'C-提案中(50%)', amount: 40, weighted: 20, orderMonth: '2027/01', owner: '田中', reportFlag: true}
];

function setup(options) {
  const o = options || {};
  const gas = createGas();
  const g = gas.global;
  const headers = Object.assign({}, HEADERS);
  if (o.noFlagColumn) delete headers.reportFlag;
  const deals = o.deals || DEALS;
  const lines = [row({customer: '新FMT'}), row(headers)].concat(deals.map(d => row(d)));
  const sheet = gas.addSheet('新FMT', lines, {rows: 20, columns: WIDTH});
  sheet.getRange('F3:F20').setDataValidation(g.SpreadsheetApp.newDataValidation().requireValueInList(STATUSES, true).build());
  gas.addSheet('新FMT2', [row({customer: '新FMT2'}), row(HEADERS)], {rows: 10, columns: WIDTH});
  g.setupDiffTracking();
  if (o.edits !== false) {
    g.recordDiffEdit(gas.edit(sheet, 'F3', 'B-クロージング中(70%)'));   // A社：C → B
    g.recordDiffEdit(gas.edit(sheet, 'H3', 70));                       // A社：期待値 50 → 70
    g.recordDiffEdit(gas.edit(sheet, 'I3', '2027/02'));                // A社：受注月 2026/12 → 2027/02（延期）
  }
  gas.writes.length = 0;
  return {gas, g, sheet};
}

function summarize(g, name) {
  const ss = g.SpreadsheetApp.getActiveSpreadsheet();
  const windowStart = new Date(Date.now() - 180 * 86400000);
  // 報告案件版の資料を作るときと同じく、前回の会議の宿題事項も読む（mtgJobRun_）
  return Object.assign(summarizeOnly(g, ss, name, windowStart), {homework: g.mtgHomeworkOf_(ss, name, '2026/10/23')});
}

function summarizeOnly(g, ss, name, windowStart) {
  return g.mtgSummarize_(ss, name, {
    since: new Date(Date.now() - 14 * 86400000), previous: null, legacy: null, baseline: null, draft: null, final: true, now: new Date(),
    meeting: '2026/10/23', windowStart, copy: null, copyError: '', trackedSince: g.mtgLogStart_(ss),
    log: g.mtgReadLog_(ss, windowStart), snapshots: g.mtgReadSnapshots_(ss, windowStart), credentials: g.hsCredentialIndex_(ss)
  });
}

const texts = slide => slide.elements.filter(el => el.text != null).map(el => String(el.text));
const byRole = (slide, role) => slide.elements.filter(el => el.role === role);

test('報告案件：報告フラグにチェックのある案件だけを、前回の値（変化が無ければ今の値）と一緒に取り出す（シートの順）', () => {
  const {g} = setup();
  const s = summarize(g, '新FMT');
  assert.strictEqual(s.reportColumn, true);
  const items = plain(s.reported).map(d => [d.customer, d.status, d.prevStatus, d.weighted, d.prevWeighted, d.orderMonthText, d.prevMonthText, d.isNew]);
  assert.deepStrictEqual(items, [
    ['A社', 'B-クロージング中(70%)', 'C-提案中(50%)', 70, 50, '2027/02', '2026/12', false],
    ['C社', 'C-提案中(50%)', 'C-提案中(50%)', 20, 20, '2027/01', '2027/01', false]
  ]);
  assert.strictEqual(s.reported[0].strategy, '業務設計から運用定着まで一括で提案する');
  assert.strictEqual(s.reported[0].valueCase, '');
  assert.strictEqual(g.mtgReportFlag_('TRUE', 'TRUE'), true, '文字の TRUE もチェックとみなす');
  assert.strictEqual(g.mtgReportFlag_(false, 'FALSE'), false);
  assert.deepStrictEqual(['A-受注済み(100%)', 'Ｂ-クロージング中(70%)', '創注-仮検討(10%)', '失注', ''].map(g.mtgReportRank_), ['A', 'B', '創注', '', '']);
});

test('報告案件版のスライド：表紙と数字のページは会議サマリと同じで、そのあとに報告案件を1件1枚、最後に前回から変化のある案件（期待値上位案件・Appendix は入れない）', () => {
  const {gas, g} = setup();
  const s = summarize(g, '新FMT');
  const normal = plain(g.mtgSlides_(s));
  const slides = plain(g.mtgReportSlides_(s));
  const titles = slides.map(sl => sl.title);
  // 数字のページは会議サマリと同じ（計画に対する積み上げは期待値と計画の1枚。2026/12/03 に FY26売上のページを隠し、計画入りに戻した）
  const numbers = normal.slice(0, normal.findIndex(sl => sl.title === gas.get('MTG_TITLES').progress)).map(sl => sl.title);
  assert.ok(numbers.indexOf(gas.get('MTG_TITLES').plan) > 0);
  // 表紙のあと・サマリーの前に「前回の宿題事項」（宿題事項のシートが無いので「データなし」の1枚）
  assert.deepStrictEqual(titles.slice(0, numbers.length + 1), [numbers[0], '前回の宿題事項'].concat(numbers.slice(1)), '表紙・宿題・数字のページ');
  assert.deepStrictEqual(titles.slice(numbers.length + 1), ['RXシナリオ進捗における報告案件①：A社／店舗DX基盤の刷新', 'RXシナリオ進捗における報告案件②：C社／販促最適化', 'ふりかえり',
    '前回から変化のある案件'], '報告案件のあとに、前回から変化のある案件');
  assert.ok(!slides.some(sl => sl.divider || /Appendix|期待値上位案件/.test(sl.title)), 'Appendix・期待値上位案件のページは入れない');
  // サマリーは「現在の状態（進行中案件）」の表を出さない（前の版のサマリーには出す）
  const summaryOf = list => list.find(sl => sl.title === gas.get('MTG_TITLES').summary);
  assert.ok(!texts(summaryOf(slides)).some(t => /現在の状態/.test(t)), '報告案件版のサマリーに「現在の状態」は無い');
  assert.strictEqual(summaryOf(slides).elements.filter(el => el.type === 'table').length, 1, '表は「前回以降の動き」だけ');
  assert.ok(texts(summaryOf(normal)).some(t => /現在の状態/.test(t)), '前の版のサマリーには残す');
  // 表の金額の列は期待値（A社 70・C社 20）。4つ目の数字はシナリオ見込額（失注除く。A社 80）
  const table = summaryOf(slides).elements.find(el => el.type === 'table');
  assert.strictEqual(table.rows[0].cells[2].text, '期待値\n（増減）');
  // 件数・期待値は今の構成（失注を除くすべての案件。変化の無い案件も数える）と、値の右の（）に前回比（前回のステータスのまとまりで数えた構成との差）。
  // 前回比の列は無い（2026/12/10）。いちばん下に合計（上の案件数・期待値合計と前回比）。2026/12/04。初めての資料（直近14日間）は見出しの（）が「増減」
  assert.deepStrictEqual(table.rows[0].cells.map(cell => cell.text),
    ['今回のステータス', '件数\n（増減）', '期待値\n（増減）', '変化のあった案件（期待値順。（）は変わったこと）', 'FY' + g.mtgFiscalYearKey_(new Date()) + '売上\n（増減）', '想定粗利\n（増減）']);
  const rowOf = label => table.rows.find(r => r.cells[0].text.indexOf(label) === 0);
  const nums = label => [1, 2, 4].map(i => rowOf(label).cells[i].text);
  // 今年度の売上の列が無いシートなので、売上は灰色の「データなし」
  const G = gas.get('MTG_OPTIONS').gapText;
  assert.deepStrictEqual(nums('B'), ['1件（+1）', '70（+70）', G], 'A社：C（50）→ B（70）。期待値 70（想定売上は 100）');
  assert.deepStrictEqual(nums('C'), ['1件（▲1）', '20（▲50）', G], 'C社（20）は変化なしでも数える。前回は A社（50）もいた');
  assert.deepStrictEqual(nums('D'), ['1件（±0）', '6（±0）', G], 'B社：変化なし');
  assert.deepStrictEqual(nums('合計'), [s.bridge.endCount + '件（±0）', '96（+20）', G]);
  // いちばん下のまとまりは「失注」で、件数は今の失注の件数と前回比（黒の字）、金額は「—」（2026/12/15）
  assert.ok(!rowOf('失注・保留・削除'), '報告案件版は「失注・保留・削除」と書かない');
  assert.deepStrictEqual([1, 2, 4, 5].map(i => rowOf('失注').cells[i].text), ['0件（±0）', '—', '—', '—'], '件数は今の失注の件数と前回比、金額は「—」');
  // （）の前回比は、増えたら青・減ったら赤・同じなら薄い字
  const color = cell => cell.spans[1].color;
  const C = gas.get('MTG_OPTIONS').colors;
  assert.deepStrictEqual([color(rowOf('B').cells[2]), color(rowOf('C').cells[2]), color(rowOf('D').cells[2])], [C.plus, C.minus, C.faint]);
  assert.strictEqual(rowOf('B').cells[4].fill, gas.get('MTG_OPTIONS').colors.gap);
  assert.strictEqual(rowOf('B').cells[5].fill, gas.get('MTG_OPTIONS').colors.gap, '粗利の列が無いシートは粗利も「データなし」');
  assert.deepStrictEqual([s.bridge.end, s.bridge.end - s.bridge.start], [96, 20], '合計の行は上の期待値合計と前回比');
  assert.ok(table.columns.reduce((x, y) => x + y, 0) <= gas.get('MTG_SLIDE').w + 0.01, '表がページの幅に入る');
  assert.match(texts(summaryOf(slides)).find(t => /の動き/.test(t)), /^期待値の構成と/);
  // 下の出典の行は小さくして下に寄せ、表をその分下まで使う（2026/12/15）。前の版の会議サマリは今のまま
  const S = gas.get('MTG_SLIDE');
  const summaryFoot = byRole(summaryOf(slides), 'footer')[0];
  assert.deepStrictEqual([summaryFoot.size, summaryFoot.y], [7, S.compactFootY], '出典の行は 7pt で下に寄せる');
  assert.ok(table.y + table.rows.reduce((t, r) => t + r.h, 0) <= S.compactBottom + 0.01, '表は出典の行の上まで');
  assert.strictEqual(byRole(summaryOf(normal), 'footer')[0].size, 9, '前の版は今のまま');
  const held = Object.assign({}, s, {first: false, previous: {date: '2026/11/20', cutoff: 1}});
  const versus = plain(g.mtgSummarySlide_(held, {states: false, weighted: true, scenarioTile: true}));
  assert.strictEqual(versus.elements.find(el => el.type === 'table').rows[0].cells[1].text, '件数\n（' + g.mtgVersus_(held).trim() + '）', '前回の会議と比べれば、見出しは数字の箱の前回比と同じ言い方');
  // 前の版（会議サマリ）は2つの表で列をそろえるので、増減の列は足さない
  assert.strictEqual(plain(g.mtgSummarySlide_(s)).elements.find(el => el.type === 'table').rows[0].cells.length, 4);
  // 上の段は6つ（今年度の売上合計・粗利合計を足したので、見出しの「・百万円」「（失注除く）」を省く。単位と失注を除くことは出典の行）
  assert.ok(texts(summaryOf(slides)).some(t => t === 'シナリオ見込額'));
  assert.ok(texts(summaryOf(slides)).some(t => t === '想定粗利合計'));
  assert.ok(texts(summaryOf(slides)).some(t => /^FY\d+粗利\(売上×粗利率\)$/.test(t)));
  assert.ok(texts(summaryOf(slides)).some(t => t === '80'), 'シナリオ見込額 80');
  assert.strictEqual(summaryOf(slides).elements.filter(el => el.role === 'tile').length, 7);
  assert.ok(texts(summaryOf(normal)).some(t => t === '期待値合計（失注除く・百万円）'), '前の版は4つのまま');
  assert.ok(!texts(summaryOf(slides)).some(t => /入力内容の確認事項/.test(t)));
  const oldTable = summaryOf(normal).elements.find(el => el.type === 'table');
  assert.strictEqual(oldTable.rows[0].cells[2].text, '想定売上', '前の版は想定売上のまま');
  assert.ok(texts(summaryOf(normal)).some(t => /入力内容の確認事項/.test(t)), '前の版は確認事項のまま');

  const a = slides[numbers.length + 1];
  assert.ok(!byRole(a, 'title').length, '見出し（タイトル）は付けない');
  const head = byRole(a, 'report-title')[0];
  assert.strictEqual(head.text, 'RXシナリオ進捗における報告案件①', '見出しは番号だけ（案件名・得意先名は左上の案件・得意先情報の枠）');
  assert.strictEqual(head.size, 21, '見出しはほかのスライドと同じ大きさ（長くなっても1行に入る）');
  assert.strictEqual(gas.get('MTG_OPTIONS').report.title, 'RXシナリオ進捗における報告案件');
  assert.ok(!(head.spans || []).length && head.color === '#1A1A1A', '色を付けない');

  assert.ok(!byRole(a, 'report-rule').length, '見出しの下の線は無い');
  assert.strictEqual(g.mtgReportTitle_('X', 21), 'RXシナリオ進捗における報告案件(21)：X');
  const all = texts(a).join('\n');
  ['案件・得意先情報', '店舗DX基盤の刷新\n \nA社\n経営企画部／部長', 'B-クロージング中(70%)', '前回：C-提案中(50%)', '前回：50', '想定売上：100', '2027/02', '前回：2026/12（延期）',
    'RXシナリオ', '見込金額 80百万円', '店舗オペレーション効率化', '需要予測', '提案を勝ち取るための戦略・差異化要素', '業務設計から運用定着まで一括で提案する',
    '想定される価値創出のケース／期待される導入効果', '11/2 役員向けに最終提案', '情報システム部門の稼働が逼迫', '11/15 稟議資料の事前確認']
    .forEach(t => assert.ok(all.indexOf(t) >= 0, t + ' が無い：\n' + all));
  const staff = byRole(a, 'report-staff')[0];
  assert.strictEqual(staff.text, '担当営業：佐藤\nBX担当：山田', '右上に担当営業と BX担当の2行');
  assert.ok(staff.size * 2 === head.size && staff.y === head.y && staff.h === head.h && staff.align === 'END', '2行の高さが見出しの行と同じ（右寄せ）');
  assert.ok(head.x + head.w <= staff.x + 0.01, '見出しは担当の左まで');
  // 枠の中の字は、枠の見出し（8pt）より大きくしない（左の列の値・前回の帯・確度の段・シナリオの枠も）
  const heading = Math.max.apply(null, byRole(a, 'report-frame').map(el => el.size));
  ['report-value', 'report-text', 'report-prev', 'report-step', 'report-chip'].forEach(role => byRole(a, role).forEach(el => {
    [el.size].concat((el.spans || []).map(sp => sp.size).filter(Boolean)).forEach(size => assert.ok(size <= heading, role + '：' + size + 'pt'));
  }));
  const bodies = byRole(a, 'report-text');
  assert.strictEqual(bodies.length, 5);
  assert.strictEqual(new Set(bodies.map(b => b.size)).size, 1, '文章の枠の字の大きさはスライドの中で同じ');
  assert.strictEqual(bodies[0].size, gas.get('MTG_OPTIONS').report.maxSize, '短ければいちばん大きい大きさ（枠の見出しと同じ 8pt）');
  assert.strictEqual(bodies[1].text, '未入力', '空の項目は「未入力」');
  // 確度の段：今（B）は緑・前回（C）は薄い緑
  const steps = byRole(a, 'report-step');
  assert.deepStrictEqual(steps.map(st => st.text), ['創注', 'D', 'C', 'B', 'A']);
  assert.deepStrictEqual(steps.map(st => st.fill), ['#EDEDED', '#EDEDED', '#E2EFDA', '#70AD47', '#EDEDED']);
  // 右下の商談記録はリンク（出典の行は、その分だけ狭い）
  const record = byRole(a, 'footer-right')[0];
  assert.strictEqual(record.text, '商談記録：格納先リンク', 'URL は見せずに「格納先リンク」をハイパーリンクに');
  assert.deepStrictEqual(record.spans.map(sp => [sp.url, record.text.slice(sp.start, sp.end)]), [['https://drive.google.com/drive/folders/abc', '格納先リンク']]);
  assert.ok(byRole(a, 'footer')[0].w < 676 - 60, '出典の行は商談記録の分だけ狭い');
  const foot = byRole(a, 'footer')[0];
  assert.match(foot.text, /^出典：「新FMT」シート 3行目（\d{4}\/\d{2}\/\d{2} \d{2}:\d{2} 時点）$/,
    'どのシートの何行目を、いつ読んだか：' + foot.text);
  assert.strictEqual(foot.size, 8);
  assert.match(byRole(slides[numbers.length + 2], 'footer')[0].text, /「新FMT」シート 5行目/, 'C社は5行目');
  assert.ok(byRole(a, 'page').length === 1, 'ページ番号は付ける');

  const cSlide = slides[numbers.length + 2];
  assert.ok(texts(cSlide).join('\n').indexOf('前回：C-提案中(50%)') >= 0, '変化が無ければ前回も今と同じ');
  assert.strictEqual(byRole(cSlide, 'footer-right')[0].text, '商談記録：未入力');
  // 期待値の増減は、数字の右の色付きの字（バッジにしない）
  const valueRow = sl => sl.elements.find(el => el.role === 'report-value' && /^\d+　/.test(el.text || ''));
  assert.strictEqual(valueRow(cSlide).text, '20　±0', '期待値が同じなら ±0');
  const up = valueRow(a);
  assert.strictEqual(up.text, '70　+20');
  assert.deepStrictEqual(up.spans.map(sp => [up.text.slice(sp.start, sp.end), sp.color]), [['70', '#1A1A1A'], ['　+20', '#0070C0']], '増えたら青の字（減ったら赤）');
  assert.ok(!byRole(a, 'report-delta').length, 'バッジにしない');
  assert.ok(a.elements.every(el => el.shape !== 'ROUND_RECTANGLE'), '角の丸い四角は使わない');
});

test('報告案件版の計画に対する積み上げ：既定は期待値と計画の1枚（FY26売上のページは隠す）。設定で FY26売上と計画・計画を入れない期待値の2枚', () => {
  const {gas, g} = setup();
  const s = summarize(g, '新FMT');
  const fy = 'FY' + g.mtgFiscalYearKey_(s.now);
  const roles = sl => sl.elements.map(el => el.role);
  // 受注月で積み上げたもの（今年度の売上・期待値。ここでは同じ案件で作り、ページの形を確かめる）
  const year = g.mtgFiscalYearKey_(s.now);
  const deals = [{status: 'C-提案中(50%)', weighted: 30, planMonth: g.mtgPlanMonth_('20' + year + '/12')},
    {status: 'B-クロージング中(70%)', weighted: 45, planMonth: g.mtgPlanMonth_('20' + (Number(year) + 1) + '/02')}];
  const p = g.mtgPlanOf_(deals, '新FMT', s.now, null, 'weighted');
  // 既定（2026/12/03 から）：FY26売上のページは出さず、期待値と計画の「計画に対する積み上げ」の1枚
  const now1 = plain(g.mtgReportPlanSlides_(Object.assign({}, s, {planSalesByMonth: p, plan: p})));
  assert.deepStrictEqual(now1.map(sl => sl.title), [gas.get('MTG_TITLES').plan]);
  assert.ok(roles(now1[0]).indexOf('plan-plan') >= 0 && roles(now1[0]).indexOf('plan-line') >= 0, '計画の棒・線を入れる');
  assert.ok(/計画 .+百万円に対して/.test(now1[0].lead));
  // 設定で前の2枚（FY26売上と計画・計画を入れない期待値）
  const R = gas.get('MTG_OPTIONS').report;
  R.salesPlanPage = true;
  R.weightedNoPlan = true;
  const [sales, weighted] = plain(g.mtgReportPlanSlides_(Object.assign({}, s, {planSalesByMonth: p, plan: p})));
  assert.strictEqual(sales.title, '計画に対する積み上げ（' + fy + '売上）');
  assert.ok(['plan-plan', 'plan-line', 'plan-gap'].every(r => roles(sales).indexOf(r) >= 0), '計画の棒・線・不足：' + sales.lead + JSON.stringify(roles(sales)));
  assert.match(sales.lead, new RegExp('^今年度（.+）の' + fy + '売上の積み上げは .+計画 .+百万円に対して'));
  assert.strictEqual(weighted.title, '期待値の積み上げ');
  assert.ok(['plan-plan', 'plan-line', 'plan-gap'].every(r => roles(weighted).indexOf(r) < 0), '計画は入れない');
  assert.ok(!weighted.elements.some(el => el.role === 'legend' && el.text === '計画'), '凡例に計画が無い');
  assert.ok(weighted.elements.some(el => el.role === 'plan-label' && el.text === '合計'));
  assert.match(weighted.lead, new RegExp('^今年度（.+）の期待値の積み上げは .+百万円（計画との比べは ' + fy + '売上のページ）。'));
  assert.ok(!/達成率|不足/.test(weighted.lead));
  // 計画を入れないときは、12か月と合計の13本で図の幅を使う（計画・不足の分の幅も棒に）
  const width = sl => sl.elements.find(el => el.role === 'plan-month' || el.role === 'plan-total').w;
  assert.ok(width(weighted) >= width(sales), '棒は狭くならない');
  // 今年度の売上の列が無いシートは「データなし」（期待値のページは出す）
  const [gap, still] = plain(g.mtgReportPlanSlides_(s));
  assert.ok(gap.lead.indexOf(gas.get('MTG_OPTIONS').gapText) >= 0, gap.lead);
  assert.strictEqual(still.title, '期待値の積み上げ');
  // 設定のときは報告案件版の資料に2枚とも入る（前の版は期待値と計画の1枚のまま）
  const titles = plain(g.mtgReportSlides_(s)).map(sl => sl.title);
  assert.ok(titles.indexOf('計画に対する積み上げ（' + fy + '売上）') >= 0 && titles.indexOf('期待値の積み上げ') === titles.indexOf('計画に対する積み上げ（' + fy + '売上）') + 1);
  const normal = plain(g.mtgSlides_(s)).map(sl => sl.title);
  assert.ok(normal.indexOf('計画に対する積み上げ') >= 0 && normal.indexOf('期待値の積み上げ') < 0);
});

test('報告案件のスライド：受注月の枠を左右に分け、右半分に売上（今年度から3年度分。年度ごとの前半期＋後半期）。列が無いシートは「データなし」', () => {
  const {gas, g} = setup();
  const s = summarize(g, '新FMT');
  const year = g.mtgFiscalYearKey_(new Date());
  const fy = k => ('0' + ((Number(year) + k) % 100)).slice(-2);
  const item = Object.assign({}, s.reported[0], {sales: {[fy(0)]: 30, [fy(1)]: 55}});
  const slide = plain(g.mtgReportSlide_(Object.assign({}, s, {salesYears: [fy(0), fy(1), fy(2)]}), item, 1));
  assert.deepStrictEqual(byRole(slide, 'report-sales-head').map(el => el.text), ['FY' + fy(0), 'FY' + fy(1), 'FY' + fy(2)]);
  assert.deepStrictEqual(byRole(slide, 'report-sales').map(el => el.text), ['30', '55', '−'], '空の年度は「−」');
  // 受注月と年度別売上は同じ段で、左右に並ぶ。右の枠は見出しが1行に入る幅。見出しの（）書きは小さく
  const frames = slide.elements.filter(el => el.text === '受注月' || el.text === '年度別売上（百万）');
  assert.strictEqual(frames.length, 2);
  assert.ok(frames[0].y === frames[1].y && frames[1].x > frames[0].x, '左に受注月・右に年度別売上');
  assert.ok(g.mtgReportHeadWidth_(frames[1].text) <= frames[1].w - 14.4, '見出しは1行');
  const R = gas.get('MTG_OPTIONS').report;
  assert.deepStrictEqual(plain(frames[1].spans), [{start: 5, end: 9, size: R.headNoteSize}]);
  const value = slide.elements.find(el => el.text === '期待値（百万円）');
  assert.deepStrictEqual(plain(value.spans), [{start: 3, end: 8, size: R.headNoteSize}], '期待値の（）書きも小さく');
  // 年度別の売上の列が無いシート
  const none = plain(g.mtgReportSlide_(Object.assign({}, s, {salesYears: []}), item, 1));
  assert.deepStrictEqual(byRole(none, 'report-sales').map(el => el.text), [gas.get('MTG_OPTIONS').gapText]);
});

test('報告案件版のスライド：報告案件のあとの「前回から変化のある案件」は、報告フラグのある案件を除く全件（Appendix が無いので7件までにしない・「Appendix ① を参照」と書かない）。前の版は今のまま', () => {
  const {gas, g} = setup();
  const s = summarize(g, '新FMT');
  const movesOf = list => plain(list).filter(sl => /^前回から変化のある案件/.test(sl.title));
  const rowsOf = list => [].concat.apply([], list.map(sl => sl.elements.find(el => el.type === 'table').rows.slice(1)));
  const leadOf = sl => byRole(sl, 'lead').map(el => el.text).join('\n');   // リード文（見出しの下。番号を付けたスライドでは部品の中）
  // 変化のあった案件は A社（ステータス・期待値・受注月）だけ。A社は報告案件（報告フラグあり）なので、こちらの表には出さない（2026/11/11）
  const one = movesOf(g.mtgReportSlides_(s));
  assert.strictEqual(one.length, 1);
  assert.strictEqual(leadOf(one[0]), '直近14日間、ステータス・期待値・受注月・活動状況に変化のある案件なし（報告案件 1件を除く）。');
  assert.ok(byRole(one[0], 'title').length === 1 && byRole(one[0], 'page').length === 1, 'ふつうの見出しとページ番号を付ける');
  // 報告フラグの無い案件は載せる
  const unflagged = movesOf(g.mtgReportSlides_(Object.assign({}, s, {reported: []})));
  assert.deepStrictEqual(rowsOf(unflagged).map(r => r.cells[0].text.replace(/\n/g, '／')), ['A社／店舗DX基盤の刷新']);
  assert.strictEqual(leadOf(unflagged[0]), '直近14日間に変化のある案件は 1件。');
  // 前の版（会議サマリ）は、報告フラグがあっても載せる
  assert.deepStrictEqual(rowsOf(movesOf(g.mtgSlides_(s))).map(r => r.cells[0].text.replace(/\n/g, '／')), ['A社／店舗DX基盤の刷新']);
  const slides = plain(g.mtgReportSlides_(s));
  assert.strictEqual(slides[slides.length - 1].title, '前回から変化のある案件', '資料の最後（報告案件のあと）');
  assert.strictEqual(slides[slides.length - 2].title, 'ふりかえり', 'その前にふりかえり（2026/12/17）');
  assert.match(slides[slides.length - 3].title, /報告案件②：/);

  // 変化のあった案件が多いとき（10件・その他の項目のみの更新 2件）：前の版は7件までで残りは Appendix ①、報告案件版は10件とも
  const many = Array.from({length: 10}, (_, i) => Object.assign({}, s.changes[0], {key: 'k' + i, project: '案件' + i}));
  const big = Object.assign({}, s, {changes: many, kpi: Object.assign({}, s.kpi, {updated: 2})});
  const report = movesOf(g.mtgReportSlides_(big));
  assert.deepStrictEqual(rowsOf(report).map(r => r.cells[0].text.split('\n').pop()), many.map(ch => ch.project), '10件とも（シートの値の順のまま）');
  assert.ok(report.length > 1, '入らなければ続きのページ');
  assert.deepStrictEqual(report.map(sl => sl.title).slice(0, 2), ['前回から変化のある案件', '前回から変化のある案件（続き）']);
  report.forEach(sl => {
    assert.strictEqual(leadOf(sl), '直近14日間に変化のある案件は 10件（ほかに、その他の項目のみの更新 2件）。', 'Appendix の案内・空の2行目は無い');
    const t = sl.elements.find(el => el.type === 'table');
    assert.ok(t.y + t.rows.reduce((h, r) => h + r.h, 0) <= gas.get('MTG_SLIDE').bottom + 0.01, 'ページに入る');
  });
  assert.ok(!plain(g.mtgReportSlides_(big)).some(sl => texts(sl).some(t => /Appendix/.test(t))), '報告案件版のどのページにも「Appendix」と書かない');
  const normal = movesOf(g.mtgSlides_(big));
  assert.strictEqual(rowsOf(normal).length, gas.get('MTG_OPTIONS').mainRows.changes, '前の版は7件まで');
  assert.match(leadOf(normal[0]), /に 7件を掲載。全件は Appendix ① を参照。$/);
  // ページ番号は表紙から通し（報告案件・変化のある案件にも続けて付く）
  const pages = plain(g.mtgReportSlides_(big)).map(sl => (byRole(sl, 'page')[0] || {}).text);
  assert.deepStrictEqual(pages.slice(1), pages.slice(1).map((_, i) => String(i + 2)));
});

test('報告案件版のスライド：文章の字は枠ごとに、入るいちばん大きい大きさ（見出しより大きくしない）。文の多い枠だけ小さくし、最小でも入らなくても省略しない（全文）', () => {
  const long = 'あいうえおかきくけこ'.repeat(60);
  const huge = 'あいうえおかきくけこ'.repeat(200);
  const {gas, g} = setup({edits: false, deals: [Object.assign({}, DEALS[0], {strategy: long}), Object.assign({}, DEALS[2], {activity: huge, reportFlag: true})]});
  const s = summarize(g, '新FMT');
  const slides = plain(g.mtgReportSlides_(s)).filter(sl => /報告案件[①-⑳]：/.test(sl.title));
  const sizeOf = sl => byRole(sl, 'report-text')[0].size;
  const R = gas.get('MTG_OPTIONS').report;
  assert.ok(sizeOf(slides[0]) < R.maxSize && sizeOf(slides[0]) >= R.minSize, '長い戦略の分だけ小さく：' + sizeOf(slides[0]));
  // ほかの枠（短い文）は見出しと同じ大きさのまま（文の多い枠に合わせて小さくしない。2026/11/11 から）
  assert.ok(byRole(slides[0], 'report-text').slice(1).every(b => b.size === R.maxSize), '短い文の枠は小さくしない');
  // 活動状況が入りきらない2枚目も、戦略の枠は見出しと同じ大きさ
  assert.strictEqual(sizeOf(slides[1]), R.maxSize);
  assert.ok(!slides[0].cut);
  assert.ok(byRole(slides[0], 'report-text')[0].text === long, '入れば全文');
  assert.strictEqual(slides[1].cut, true);
  const activity = byRole(slides[1], 'report-text')[3];   // 戦略・価値創出・課題・活動状況・次回アクションの順
  assert.strictEqual(activity.size, R.minSize, '入らなければ最小の大きさ');
  assert.strictEqual(activity.text, huge, '最小でも入らなくても省略しない');
  // 枠の見出しは、枠の線から離す（段落の上の余白）
  assert.ok(byRole(slides[0], 'report-frame').every(b => b.spaceAbove === R.headTop && R.headTop > 0));
});

test('報告案件版のスライド：チェックのある案件が無ければ「該当なし」、報告フラグの列が無ければ「データなし」の1枚', () => {
  const none = setup({edits: false, deals: DEALS.map(d => Object.assign({}, d, {reportFlag: false}))});
  const s1 = summarize(none.g, '新FMT');
  // 報告案件のページ（番号の無い見出し。そのあとは前回から変化のある案件）
  const emptyOf = (g, s) => plain(g.mtgReportSlides_(s)).find(sl => sl.title === 'RXシナリオ進捗における報告案件');
  const last1 = emptyOf(none.g, s1);
  assert.strictEqual(last1.empty, 'none');
  assert.strictEqual(byRole(last1, 'report-title')[0].text, 'RXシナリオ進捗における報告案件', '報告案件が無いときの見出しは番号なし');
  assert.ok(texts(last1).some(t => /報告フラグにチェックの入った案件がありません/.test(t)));

  const gap = setup({edits: false, noFlagColumn: true});
  const s2 = summarize(gap.g, '新FMT');
  assert.strictEqual(s2.reportColumn, false);
  assert.deepStrictEqual(plain(s2.reported), []);
  const last2 = emptyOf(gap.g, s2);
  assert.strictEqual(last2.empty, 'gap');
  assert.ok(texts(last2).some(t => /シートに「報告フラグ」の列が無い/.test(t)));
});

test('報告案件版を作る関数：前の関数はそのままで、ファイル名に「_報告案件版」が付く（試作は「_報告案件版_試作」）', () => {
  const {gas, g} = setup();
  assert.strictEqual(g.mtgFileName_('新FMT', '2026/10/23', true, 'report'), '20261023_新FMT_RX Business Meeting用資料_報告案件版');
  assert.strictEqual(g.mtgFileName_('新FMT', '2026/10/23', false, 'report'), '20261023_新FMT_RX Business Meeting用資料_報告案件版_試作');
  assert.strictEqual(g.mtgFileName_('新FMT', '2026/10/23', false), '20261023_新FMT_RX Business Meeting用資料_試作');

  gas.promptAnswers = ['1', '10/23'];
  g.previewBusinessMtgReportSummaries();
  const meeting = g.mtgParseDate_('10/23', new Date()).replace(/\//g, '');
  assert.ok(gas.driveFiles.some(f => f.name === meeting + '_新FMT_RX Business Meeting用資料_報告案件版_試作.pdf'),
    gas.driveFiles.map(f => f.name).join('\n'));
  assert.match(gas.alerts[gas.alerts.length - 1].message, /_報告案件版_試作/);

  gas.promptAnswers = ['1', '10/23'];
  g.previewBusinessMtgSummaries();
  assert.ok(gas.driveFiles.some(f => f.name === meeting + '_新FMT_RX Business Meeting用資料_試作.pdf'), '前の関数は前のファイル名');

  // 本番の確かめの文に、報告案件版の説明が付く
  const check = g.checkMeetingRun('report', true, '10/23', ['新FMT'], '');
  assert.match(check.text, /^【報告案件版】/);
  assert.match(check.text, /そのあとに「前回から変化のある案件」（報告案件を除く全件）を載せます（期待値上位案件・Appendix は入れません）/);
  assert.doesNotMatch(g.checkMeetingRun('business', true, '10/23', ['新FMT'], '').text, /報告案件版/);
  assert.match(g.getMeetingRunData('report', true).title, /報告案件版/);
});

test('その会議日の時点で作る：過去の会議日の資料を、その会議日の資料作成時の時点コピーの値（案件・数字・報告フラグ）で作り直す。会議日の記録・時点コピーは変えない', () => {
  const {gas, g, sheet} = setup();
  const props = g.PropertiesService.getDocumentProperties();
  const meetingsOf = () => JSON.parse(props.getProperty(gas.get('MTG_OPTIONS').meetingsKeyPrefix + '新FMT'));
  gas.confirmAnswer = 'YES';
  gas.promptAnswers = ['1', '10/23'];
  g.createBusinessMtgReportSummaries();   // 本番：10/23 の会議日と時点コピーを記録する（報告フラグは A社・C社）
  const recorded = meetingsOf();
  const copies = gas.driveCopies.length;
  // 会議のあと：A社の報告フラグを外す
  sheet.getRange('AJ3').setValue(false);
  const titlesOf = deck => deck.requests.filter(r => r.insertText).map(r => r.insertText.text).filter(t => /^RXシナリオ進捗における報告案件/.test(t));
  // 今のシートで作る（今までどおり）：報告案件は C社だけ
  gas.promptAnswers = ['1', '10/23'];
  g.createBusinessMtgReportSummaries();
  assert.strictEqual(titlesOf(gas.decks[gas.decks.length - 1]).length, 1, '今のシートでは報告案件は1件');
  const copiesNow = gas.driveCopies.length;
  assert.ok(copiesNow > copies, '今のシートで本番を作り直すと、時点コピーを作り直す（今までどおり）');
  const afterNow = meetingsOf();
  // その会議日の時点で作る：10/23 のいちばん古い「資料作成時」の時点コピー（最初に作ったとき。A社・C社にチェック）の値。
  // 今のシートで作り直したときに会議日の記録は新しいコピーに変わったが、それは使わない
  sheet.getRange('AJ5').setValue(false);   // 今のシートでは C社のチェックも外す
  gas.runAsOf = true;
  gas.promptAnswers = ['1', '10/23'];
  g.createBusinessMtgReportSummaries();
  const confirm = gas.alerts.filter(a => a.title === 'MeetingRunDialog').map(a => a.message).filter(m => /その会議日の時点で作ります/.test(m)).pop();
  assert.ok(confirm, '確かめの文に、その会議日の時点で作ると書く');
  assert.ok(!/作り直すと、次の会議の起点が今になります/.test(confirm), '会議日の記録を変えないので、起点が変わる注意は出さない');
  const asOfTitles = titlesOf(gas.decks[gas.decks.length - 1]);
  assert.strictEqual(asOfTitles.length, 2, '最初に資料を作ったときの報告フラグ（A社・C社）');
  assert.ok(gas.decks[gas.decks.length - 1].requests.some(r => r.insertText && /店舗DX基盤の刷新/.test(r.insertText.text)), 'A社の報告案件のページ');
  assert.match(confirm, /時点コピー「時点コピー_[^」]+」の値/, 'どの時点コピーを使うかを書く');
  assert.deepStrictEqual(meetingsOf(), afterNow, '会議日の記録は変えない（次の会議の起点はそのまま）');
  assert.strictEqual(gas.driveCopies.length, copiesNow, '時点コピーを作らない');
  assert.ok(recorded.length === afterNow.length);
  // 使う時点を時点コピーの一覧から選ぶ（画面の「使う時点」）：2つ目の時点コピー（今のシートで作り直したとき。C社だけ）を選ぶと、その値
  gas.runAsOf = data => {
    const copies = data.points.filter(p => p.key.indexOf('copy:') === 0);
    return copies[0].key;   // 新しい順のいちばん上（作り直したとき）
  };
  gas.promptAnswers = ['1', '10/23'];
  g.createBusinessMtgReportSummaries();
  const chosen = gas.alerts.filter(a => a.title === 'MeetingRunDialog').map(a => a.message).filter(m => /選んだ時点で作ります/.test(m)).pop();
  assert.ok(chosen && /時点コピー「時点コピー_/.test(chosen), '確かめの文に選んだ時点コピーを書く');
  assert.strictEqual(titlesOf(gas.decks[gas.decks.length - 1]).length, 1, '選んだ時点コピーの報告フラグ（C社だけ）');
  assert.deepStrictEqual(meetingsOf(), afterNow, '会議日の記録は変えない');
  // 使う時点が比べる時点より前なら止める
  assert.throws(() => g.mtgAsOfCheckPoint_({byName: {新FMT: {at: 1000}}, at: 1000}, {date: '2026/10/01', cutoff: 2000, chosen: true}, '2026/10/23', ['新FMT']),
    /使う時点（.+）が、「新FMT」の比べる時点（.+）より前です/);
  // 時点コピーの記録が無い会議日は作れない（知らせる。前の版のチェック）
  gas.runAsOf = true;
  gas.promptAnswers = ['1', '10/30'];
  g.createBusinessMtgReportSummaries();
  assert.match(gas.alerts[gas.alerts.length - 1].message, /会議日 10\/30 の本番の資料を作ったときの時点コピーの記録が無いシートがあります（「新FMT」）/);
  gas.runAsOf = false;
});

test('diagnoseBusinessMtgScenarioAmount：シナリオ見込額の前回比を、前回の時点コピーと案件ごとに突き合わせる（合計・違う行と値・列が数式か。得意先名は出さない）', () => {
  const {gas, g, sheet} = setup();
  gas.confirmAnswer = 'YES';
  gas.promptAnswers = ['1', '10/23'];
  g.createBusinessMtgSummaries();   // 本番：10/23 の会議日と時点コピーを記録する
  const ss = g.SpreadsheetApp.getActiveSpreadsheet();
  sheet.getRange('Q3').setValue(60);           // A社：80 → 60
  sheet.getRange('Q5').setValue('#N/A');       // C社：数値でない値
  const lines = g.mtgScenarioAmountLines_(ss, ['新FMT'], g.mtgParseDate_('10/30', new Date())).join('\n');
  assert.match(lines, /前回：10\/23 の時点コピー「時点コピー_/);
  assert.match(lines, /合計（失注除く）：前回 80 → 今 60（▲20）/);
  assert.match(lines, /前回 3行目 80 → 今 3行目 60/);
  assert.match(lines, /前回 5行目 空 → 今 5行目 「#N\/A」（数値でない）/);
  assert.match(lines, /列の中身：今のシート Q列は数式 0行・時点コピーは数式 0行/);
  assert.ok(lines.indexOf('A社') < 0 && lines.indexOf('C社') < 0, '得意先名は出さない');
  // 前回が時点コピーでなければ、そう書く
  const none = g.mtgScenarioAmountLines_(ss, ['新FMT'], g.mtgParseDate_('10/20', new Date())).join('\n');
  assert.match(none, /時点コピーと比べないので、シナリオ見込額の前回比は出ません/);
});

test('addBusinessMtgReportFlagColumn：各シートの AG列に「報告フラグ」の見出しとチェックボックスを足す（値は書かない）。2回目は付け直すだけ', () => {
  const gas = createGas();
  const g = gas.global;
  gas.get('MTG_OPTIONS').report.flagColumn = 'AG';   // 粗利の列を足す前（2026/12/10 まで）の並び：A〜AF の32列で、報告フラグは AG
  // 本物と同じく、最終更新日時は A列（AG列は空ける）
  const plainHeaders = Object.assign({}, HEADERS);
  delete plainHeaders.reportFlag;
  delete plainHeaders.stamp;
  const headerLine = () => Object.assign(row(plainHeaders), {0: HEADERS.stamp});
  const lines = [row({customer: '新FMT'}), headerLine(), row({customer: 'A社', project: 'X', status: 'C-提案中(50%)'})].map(l => l.slice(0, 32));
  // 新FMT：A〜AF の32列（本物と同じ）。新FMT2：AG列に値がある
  const sheet = gas.addSheet('新FMT', lines, {rows: 10, columns: 32});
  gas.addSheet('新FMT2', [row({customer: '新FMT2'}), headerLine()].concat([Object.assign(row({}), {32: 'メモ'})]), {rows: 10, columns: WIDTH});
  g.setupDiffTracking();
  gas.writes.length = 0;
  const result = g.addBusinessMtgReportFlagColumn();
  assert.deepStrictEqual(plain(result), [
    '「新FMT」：AG列に「報告フラグ」の列を足しました（3行目から下をチェックボックスに。列が増えたので、変更履歴の比較基準を取り直しました）。',
    '「新FMT2」：AG列に値があるため、足しませんでした（AG3：「メモ」）。MTG_OPTIONS.report.flagColumn を空いている列にしてください。'
  ]);
  assert.strictEqual(sheet.getMaxColumns(), 33);
  assert.strictEqual(sheet.getRange('AG2').getValue(), '報告フラグ');
  assert.strictEqual(sheet.getRange('AG3').getDataValidation().getCriteriaType(), 'CHECKBOX');
  assert.strictEqual(sheet.getRange('AG10').getDataValidation().getCriteriaType(), 'CHECKBOX');
  assert.strictEqual(sheet.getRange('AG3').getValue(), '', '値は書かない（最後の行を変えない）');
  assert.strictEqual(sheet.getLastRow(), 3);
  assert.strictEqual(gas.ss.getSheetByName('新FMT2').getRange('AG3').getValue(), 'メモ', '上書きしない');

  // 足した列を資料が読む（チェックした案件が報告案件になる）
  sheet.getRange('AG3').setValue(true);
  assert.deepStrictEqual(plain(summarize(g, '新FMT').reported).map(d => d.customer), ['A社']);

  // 2回目：もうある列は付け直すだけ
  assert.strictEqual(g.addBusinessMtgReportFlagColumn()[0], '「新FMT」：「報告フラグ」の列は AG列にあります（チェックボックスを付け直しました）。');
  assert.strictEqual(sheet.getMaxColumns(), 33);

  // いいえなら何もしない
  gas.confirmAnswer = 'NO';
  assert.strictEqual(g.addBusinessMtgReportFlagColumn(), undefined);
});

test('addBusinessMtgReportFlagColumn：AF列まで無いシート・追跡範囲の中の列には足さない', () => {
  const gas = createGas();
  const g = gas.global;
  gas.get('MTG_OPTIONS').report.flagColumn = 'AG';
  // 本物と同じく、最終更新日時は A列（AG列は空ける）
  const plainHeaders = Object.assign({}, HEADERS);
  delete plainHeaders.reportFlag;
  delete plainHeaders.stamp;
  const headerLine = () => Object.assign(row(plainHeaders), {0: HEADERS.stamp});
  gas.addSheet('新FMT', [row({customer: '新FMT'}), headerLine()].map(l => l.slice(0, 27)), {rows: 10, columns: 27});
  gas.addSheet('新FMT2', [row({customer: '新FMT2'}), headerLine()], {rows: 10, columns: WIDTH});
  g.setupDiffTracking();
  gas.get('MTG_OPTIONS').report.flagColumn = 'AE';
  assert.match(g.addBusinessMtgReportFlagColumn()[1], /^「新FMT2」：AE列が追跡範囲（D3:AF）の中のため、足しませんでした/);
  gas.get('MTG_OPTIONS').report.flagColumn = 'AG';
  const result = g.addBusinessMtgReportFlagColumn();
  assert.strictEqual(result[0], '「新FMT」：AF列まで無いため、足しませんでした（今は AA列まで）。');
  assert.strictEqual(gas.ss.getSheetByName('新FMT').getMaxColumns(), 27);
  assert.deepStrictEqual([g.mtgColumnNumber_('AG'), g.mtgColumnLetter_(33), g.mtgColumnLetter_(27), g.mtgColumnLetter_(26)], [33, 'AG', 'AA', 'Z']);
});

/** 本物と同じ形（最終更新日時が A列・A〜AF の32列）の追跡シートを2つ作り、差分追跡を始める */
function realLayout() {
  const gas = createGas();
  const g = gas.global;
  const plainHeaders = Object.assign({}, HEADERS);
  delete plainHeaders.reportFlag;
  delete plainHeaders.stamp;
  const header = Object.assign(row(plainHeaders), {0: HEADERS.stamp}).slice(0, 32);
  const deal = row({customer: 'A社', project: 'X', status: 'C-提案中(50%)', activity: '提案'}).slice(0, 32);
  const sheet = gas.addSheet('新FMT', [row({}).slice(0, 32), header, deal], {rows: 10, columns: 32});
  gas.addSheet('新FMT2', [row({}).slice(0, 32), header], {rows: 10, columns: 32});
  g.setupDiffTracking();
  gas.get('MTG_OPTIONS').report.flagColumn = 'AG';   // 粗利の列を足す前の並び（A〜AF の32列）では、報告フラグは AG
  return {gas, g, sheet};
}

const logRows = gas => gas.ss.getSheetByName('変更履歴_差分').getLastRow();
const diffState = (gas, g) => JSON.parse(g.PropertiesService.getDocumentProperties().getProperty(gas.get('DIFF_OPTIONS').stateKey));

test('報告フラグの列を足しても差分追跡は止まらない（列を増やしたシートは比較基準を取り直す）。チェックは変更の記録・最終更新日時・行の内容に残さない', () => {
  const {gas, g, sheet} = realLayout();
  const lines = g.addBusinessMtgReportFlagColumn();
  assert.match(lines[0], /列が増えたので、変更履歴の比較基準を取り直しました/);
  assert.ok(Object.values(diffState(gas, g)).every(s => !s.paused && s.gridColumns === 33), '止まっていない');

  // 追跡範囲の編集は今までどおり記録される
  const before = logRows(gas);
  g.recordDiffEdit(gas.edit(sheet, 'J3', '11/6 再提案'));
  assert.strictEqual(logRows(gas), before + 1, '活動状況の変更を記録する');
  assert.ok(Object.values(diffState(gas, g)).every(s => !s.paused));
  const stamp = sheet.getRange('A3').getValue();

  // 報告フラグのチェックは記録しない・最終更新日時を変えない
  g.recordDiffEdit(gas.edit(sheet, 'AG3', true));
  g.onCredentialLauncherEdit(gas.edit(sheet, 'AG3', true));
  assert.strictEqual(logRows(gas), before + 1, 'チェックは変更の記録に残らない');
  assert.strictEqual(sheet.getRange('A3').getValue(), stamp, '最終更新日時は変わらない');
  assert.strictEqual(sheet.getRange('AG3').getValue(), true, 'ボタン列ではないので、チェックは戻さない');

  // チェックの入った行を編集しても、行の内容（スナップショット）に報告フラグは入れない
  g.recordDiffEdit(gas.edit(sheet, 'K3', '課題あり'));
  const snap = gas.ss.getSheetByName('変更時点スナップショット');
  const content = snap.getRange(snap.getLastRow(), 1, 1, snap.getLastColumn()).getDisplayValues()[0].join('\n');
  assert.match(content, /課題あり/);
  assert.doesNotMatch(content, /報告フラグ/);
});

test('報告フラグの列を足すとき、まだ記録していない編集（取りこぼし回収の印）があるシートには足さない', () => {
  const {gas, g, sheet} = realLayout();
  const props = g.PropertiesService.getDocumentProperties();
  props.setProperty(gas.get('DIFF_OPTIONS').dirtyPrefix + sheet.getSheetId(), 'x');
  const lines = g.addBusinessMtgReportFlagColumn();
  assert.strictEqual(lines[0], '「新FMT」：まだ変更の記録に書いていない編集があるため、足しませんでした（数分ごとの取りこぼし回収のあとで、もう一度実行してください）。');
  assert.strictEqual(sheet.getMaxColumns(), 32);
  assert.match(lines[1], /^「新FMT2」：AG列に「報告フラグ」の列を足しました/);
});

test('報告案件：活動状況・次回アクションの下に前回の内容。前回から変わっていなければ「今回と同じ（前回から更新なし）」と「更新なし」の印', () => {
  const {gas, g, sheet} = setup();
  g.recordDiffEdit(gas.edit(sheet, 'J3', '11/9 稟議の事前説明'));   // A社：活動状況を書き換える（次回アクションはそのまま）
  const s = summarize(g, '新FMT');
  const a = plain(s.reported[0]);
  assert.deepStrictEqual([a.activity, a.prevActivity, a.nextAction, a.prevNextAction],
    ['11/9 稟議の事前説明', '11/2 役員向けに最終提案', '11/15 稟議資料の事前確認', '11/15 稟議資料の事前確認']);
  const slide = plain(g.mtgReportSlides_(s)).find(sl => sl.title === 'RXシナリオ進捗における報告案件①：A社／店舗DX基盤の刷新');
  const prev = byRole(slide, 'report-prev').map(el => el.text);
  assert.deepStrictEqual(prev, ['今回と同じ（前回から更新なし）', '11/2 役員向けに最終提案', '今回と同じ（前回から更新なし）'],
    '課題・活動状況・次回アクションの順。活動状況は前回の文、課題・次回アクションは更新なし');
  assert.deepStrictEqual(byRole(slide, 'report-prev-frame').map(el => el.text), ['前回', '前回', '前回'], '前回の会議が無いときは見出しは「前回」だけ');
  const stale = byRole(slide, 'report-stale');
  assert.strictEqual(stale.length, 2, '「更新なし」の印は課題と次回アクションの枠');
  assert.ok(stale[1].x > byRole(slide, 'report-text')[4].x, '次回アクションの枠の右上');
  assert.strictEqual(a.prevIssue, '情報システム部門の稼働が逼迫');
  // 前回の会議の資料と比べるときは、見出しに会議日
  assert.strictEqual(g.mtgReportPrevLabel_({previous: {date: '2026/10/30', cutoff: 0}}), '前回（10/30 会議）');
  assert.strictEqual(g.mtgReportPrevLabel_({previous: {date: '2026/10/30', cutoff: 0, chosen: true}}), '前回');
  // 前回に無かった案件・前回の値が分からない案件
  const fresh = plain(g.mtgReportPrevious_({x: 0, y: 0, w: 300, h: 160, text: 'a'}, {isNew: true}, undefined, 10, '前回'));
  assert.strictEqual(fresh.find(el => el.role === 'report-prev').text, '新規の案件のため、前回はありません');
  const unknown = plain(g.mtgReportPrevious_({x: 0, y: 0, w: 300, h: 160, text: 'a'}, {isNew: false}, undefined, 10, '前回'));
  assert.strictEqual(unknown.find(el => el.role === 'report-prev').text, 'データなし');
});

test('報告案件：商談記録の「格納先リンク」は、セルのリンク（ラベル付きのリンク・HYPERLINK の数式・文字の中の URL）を開く。Sheets API で読んでも同じ', () => {
  const run = api => {
    const {gas, g, sheet} = setup({edits: false});
    // A社：「提案資料」という文字にリンク。C社：HYPERLINK の数式と、文字の中の URL の2つ
    sheet.getRange('R3').setRichTextValues([[g.SpreadsheetApp.newRichTextValue().setText('提案資料').setLinkUrl('https://drive.google.com/x').build()]]);
    sheet.getRange('R5').setFormula('=HYPERLINK("https://drive.google.com/y","音声")');
    if (api) gas.enableSheetsApi();
    const ss = api ? g.mtgApiBook_(g.SpreadsheetApp.getActiveSpreadsheet(), ['新FMT'], {}) : g.SpreadsheetApp.getActiveSpreadsheet();
    const table = g.mtgReadDeals_(ss.getSheetByName('新FMT'), {headerRow: 2});
    return plain(table.deals.map(d => d.recordLinks));
  };
  assert.deepStrictEqual(run(false), [['https://drive.google.com/x'], [], ['https://drive.google.com/y']]);
  assert.deepStrictEqual(run(true), [['https://drive.google.com/x'], [], ['https://drive.google.com/y']], 'Sheets API（hyperlink）でも読む');

  const {gas, g} = setup({edits: false});
  const record = (text, links) => plain(g.mtgReportRecord_(text, true, links));
  const two = record('a', ['https://a', 'https://b']);
  assert.strictEqual(two.text, '商談記録：格納先リンク①　格納先リンク②');
  assert.deepStrictEqual(two.spans.map(sp => [sp.url, two.text.slice(sp.start, sp.end)]), [['https://a', '格納先リンク①'], ['https://b', '格納先リンク②']]);
  assert.strictEqual(record('共有ドライブの「提案」フォルダ', []).text, '商談記録：共有ドライブの「提案」フォルダ', 'リンクが無ければ文字のまま');
  assert.strictEqual(record('', []).text, '商談記録：未入力');
  assert.deepStrictEqual(g.mtgCellLinks_(gas.ss.getSheetByName('新FMT').getRange('R3')).map(x => plain(x)),
    [['https://drive.google.com/drive/folders/abc']], '文字の中の URL');
});

test('報告案件：RXシナリオは右の列のいちばん上の低い帯に、見込金額と、番号と名前の全文で（戦略・差異化要素の枠の上。左の列は4つの枠）', () => {
  const deal = Object.assign({}, DEALS[0], {scenario: '01-05 店舗オペレーション効率化, 02-03.需要予測パッケージ'});
  const {gas, g} = setup({edits: false, deals: [deal]});
  const pad = gas.get('MTG_SLIDE').padX;
  const slide = plain(g.mtgReportSlides_(summarize(g, '新FMT'))).find(sl => /報告案件①/.test(sl.title));
  const L = plain(g.mtgReportLayout_());
  assert.deepStrictEqual(byRole(slide, 'report-chip').map(el => el.text), ['01-05', '02-03'], '番号はバッジ');
  const names = byRole(slide, 'report-scenario');
  assert.deepStrictEqual(names.map(el => el.text), ['店舗オペレーション効率化', '需要予測パッケージ'], '名前は全文（番号の後ろの「.」・空白は除く）');
  const frames = byRole(slide, 'report-frame');
  const band = byRole(slide, 'report-band')[0];
  const strategy = frames.find(el => /戦略・差異化要素/.test(el.text));
  assert.ok(band && strategy, '帯と戦略の枠がある');
  assert.ok(band.x === L.right.x && band.w === L.right.w && band.y === L.top, '右の列のいちばん上（幅は右の列いっぱい）');
  assert.ok(band.h <= 22, '1行なら低い帯（見出しは枠の上でなく1行目の左）：' + band.h);
  const head = byRole(slide, 'report-band-head')[0];
  assert.ok(head.text === 'RXシナリオ' && head.size === 8 && head.bold, '見出しはほかの枠の見出しと同じ字');
  assert.ok(head && head.y >= band.y && head.y + head.h <= band.y + band.h + 0.01 && head.valign === 'MIDDLE', '見出しは帯の中');
  assert.ok(Math.abs(strategy.y - (band.y + band.h + L.gap)) < 0.01, '戦略の枠は帯のすぐ下');
  assert.ok(Math.abs(strategy.y + strategy.h - (L.top + L.strategyH)) < 0.01, '戦略の枠の下端は前と同じ（左の案件・得意先情報の枠とそろう）');
  const client = frames.find(el => el.text === '案件・得意先情報');
  assert.ok(Math.abs(client.y + client.h - (strategy.y + strategy.h)) < 0.01);
  // 1行に入る数なら1行（字は 8pt）。バッジと名前は帯の中で、互いに重ならない
  const parts = byRole(slide, 'report-chip').concat(names);
  assert.ok(new Set(parts.map(el => el.y)).size === 1 && parts.every(el => el.size === 8), '1行・8pt');
  parts.forEach(el => assert.ok(el.x >= band.x && el.x + el.w <= band.x + band.w + 0.01 && el.y >= band.y && el.y + el.h <= band.y + band.h + 0.01, el.text + ' が帯の外'));
  const sorted = parts.slice().sort((a, b) => a.x - b.x);
  sorted.slice(1).forEach((el, k) => assert.ok(sorted[k].x + sorted[k].w - pad / 2 <= el.x + pad / 2 + 0.01, '重ならない：' + el.text));
  // 名前の箱は1行に入る幅（折り返さない）
  names.forEach(el => assert.strictEqual(g.mtgWrap_(el.text, el.w, el.size, 9).length, 1, el.text));
  // 見込金額は見出しの右（シナリオの左。区切りの縦線の左）
  const amount = byRole(slide, 'report-amount')[0];
  assert.strictEqual(amount.text, '見込金額 80百万円');
  const divider = byRole(slide, 'report-band-divider')[0];
  assert.ok(head.x + head.w <= amount.x + pad + 0.01 && amount.x + amount.w - pad / 2 <= divider.x && divider.x < Math.min.apply(null, parts.map(el => el.x)));
  assert.ok(g.mtgTextWidth_('見込金額 ', 7) + g.mtgTextWidth_('80百万円', 8) <= (amount.w - pad) * 0.92 + 0.01, '見込金額は1行に入る幅');
  // 左の列は4つの枠（案件・得意先情報・ステータス・期待値・受注月）。シナリオ見込金額の枠は無い。期待値と受注月で下の段を2つに分ける
  assert.ok(!frames.some(el => /見込金額/.test(el.text)));
  const value = frames.find(el => /^期待値/.test(el.text));
  const month = frames.find(el => el.text === '受注月');
  const lower = frames.find(el => el.text === '活動状況');
  assert.ok(Math.abs(value.y - lower.y) < 0.01 && Math.abs(month.y + month.h - (lower.y + lower.h)) < 0.01, '下の段の高さにそろえる');

  // 1行に入らなければ2行にする（4件なら 8pt のまま2行）
  const four = Object.assign({}, deal, {scenario: ['01-01.顧客情報活用パッケージ', '01-02.店舗オペレーション効率化', '01-03.需要予測パッケージ', '01-04.会員データ統合'].join(', ')});
  const s4 = setup({edits: false, deals: [four]});
  const names4 = byRole(plain(s4.g.mtgReportSlides_(summarize(s4.g, '新FMT'))).find(sl => /報告案件①/.test(sl.title)), 'report-scenario');
  assert.strictEqual(new Set(names4.map(el => el.y)).size, 2, '2行');
  assert.ok(names4.every(el => el.size === 8), '8pt のまま：' + names4.map(el => el.size));
  // 帯を高くしない：6件でも2行（見出しと見込金額を左に2段に積み、字を小さくする。scenarioMinSize まで）。帯は約 30pt まで
  const six = Object.assign({}, deal, {scenario: ['01-01.顧客情報活用パッケージ', '01-02.店舗オペレーション効率化', '01-03.需要予測パッケージ', '01-04.会員データ統合',
    '01-05.在庫最適化', '01-06.店舗DXパッケージ'].join(', ')});
  const s6 = setup({edits: false, deals: [six]});
  const slide6 = plain(s6.g.mtgReportSlides_(summarize(s6.g, '新FMT'))).find(sl => /報告案件①/.test(sl.title));
  const names6 = byRole(slide6, 'report-scenario');
  const band6 = byRole(slide6, 'report-band')[0];
  assert.strictEqual(new Set(names6.map(el => el.y)).size, 2, '2行');
  assert.ok(band6.h <= 31, '帯は低いまま：' + band6.h);
  assert.ok(names6.every(el => el.size >= s6.gas.get('MTG_OPTIONS').report.scenarioMinSize));
  // 列をそろえる：2行目のバッジ・名前の左端は、1行目の同じ列とそろう（バッジの幅もすべて同じ）
  const chips6 = byRole(slide6, 'report-chip');
  const rows6 = [...new Set(chips6.map(el => el.y))];
  const cols6 = chips6.filter(el => el.y === rows6[0]).length;
  assert.ok(cols6 >= 3, '列の数：' + cols6);
  chips6.forEach((el, i) => assert.ok(Math.abs(el.x - chips6[i % cols6].x) < 0.01 && Math.abs(el.w - chips6[0].w) < 0.01, 'バッジの列：' + el.text));
  names6.forEach((el, i) => assert.ok(Math.abs(el.x - names6[i % cols6].x) < 0.01, '名前の列：' + el.text));
  // バッジはコンパクト（地の四角は字の幅＋左右 3pt ずつ）で、名前の字はバッジから 5pt あける
  const pad6 = s6.gas.get('MTG_SLIDE').padX;
  const fills6 = byRole(slide6, 'report-chip-fill');
  assert.strictEqual(fills6.length, 6);
  fills6.forEach((f, i) => {
    assert.ok(f.w <= Math.max.apply(null, chips6.map(ch => Math.ceil(s6.g.mtgTextWidth_(ch.text, ch.size) / 0.92))) + 6 + 0.01, 'コンパクト（いちばん広い番号に合わせる）：' + f.w);
    assert.ok(Math.abs(names6[i].x + pad6 / 2 - (f.x + f.w + 5)) < 0.01, '名前はバッジから 5pt');
  });
  const head6 = byRole(slide6, 'report-band-head')[0];
  const amount6 = byRole(slide6, 'report-amount')[0];
  assert.ok(head6.y + head6.h <= amount6.y + 0.01 && head6.x === amount6.x, '見出しの下に見込金額（2段）');
  [head6, amount6].concat(names6).forEach(el => assert.ok(el.y >= band6.y - 0.01 && el.y + el.h <= band6.y + band6.h + 0.01, el.text + ' が帯の外'));
  // それでも2行に入らないほど多ければ、下限の字のまま行を増やす（省略しない）。戦略の枠はその分低く
  const many = Object.assign({}, deal, {scenario: Array.from({length: 12}, (_, i) => '0' + (i % 9 + 1) + '-0' + (i % 7 + 1) + ' とても長いシナリオの名前' + i).join(', ')});
  const s2 = setup({edits: false, deals: [many]});
  const slide2 = plain(s2.g.mtgReportSlides_(summarize(s2.g, '新FMT'))).find(sl => /報告案件①/.test(sl.title));
  const names2 = byRole(slide2, 'report-scenario');
  assert.strictEqual(names2.length, 12, 'すべて');
  assert.ok(names2.every(el => el.size === s2.gas.get('MTG_OPTIONS').report.scenarioMinSize), '下限まで小さく');
  assert.ok(new Set(names2.map(el => el.y)).size > 1, '折り返す');
  const band2 = byRole(slide2, 'report-band')[0];
  const strategy2 = byRole(slide2, 'report-frame').find(el => /戦略・差異化要素/.test(el.text));
  assert.ok(band2.h > band.h && Math.abs(strategy2.y - (band2.y + band2.h + L.gap)) < 0.01, '帯を高くし、戦略の枠をその分下げる');
  names2.concat(byRole(slide2, 'report-chip')).forEach(el => assert.ok(el.y + el.h <= band2.y + band2.h + 0.01, '帯の中'));

  // 選んでいなければ「未入力」、列が無ければ「データなし」
  const none = setup({edits: false, deals: [Object.assign({}, deal, {scenario: ''})]});
  const slide3 = plain(none.g.mtgReportSlides_(summarize(none.g, '新FMT'))).find(sl => /報告案件①/.test(sl.title));
  assert.deepStrictEqual(byRole(slide3, 'report-scenario').map(el => el.text), ['未入力']);
  assert.ok(byRole(slide3, 'report-band')[0].h <= 22);
});

test('報告案件：RXシナリオのバッジは番号。案件・得意先情報は、長い得意先名・部門／役職も全文（入らなければ字を小さくする。省略しない）', () => {
  const long = Object.assign({}, DEALS[0], {customer: '株式会社サンプルリテールホールディングスジャパン', clientDept: 'デジタルマーケティング本部 本部長室',
    clientTitle: '本部長', scenario: '01-05 店舗オペレーション効率化, 02-03 需要予測'});
  const {gas, g} = setup({edits: false, deals: [long]});
  const slide = plain(g.mtgReportSlides_(summarize(g, '新FMT'))).find(sl => /報告案件①/.test(sl.title));
  assert.deepStrictEqual(byRole(slide, 'report-chip').map(el => el.text), ['01-05', '02-03'], 'バッジは番号（名前は隣の箱）');
  const client = byRole(slide, 'report-value')[0].text;
  assert.ok(client.indexOf('…') < 0, '切らない：' + client);
  assert.strictEqual(client.replace(/\n/g, ''), '店舗DX基盤の刷新 株式会社サンプルリテールホールディングスジャパンデジタルマーケティング本部 本部長室／本部長');
  // 枠に入らなければ、字を小さくして全文を入れる
  const huge = Object.assign({}, long, {project: 'とても長い案件名'.repeat(20), scenario: Array.from({length: 12}, (_, i) => '0' + (i % 9 + 1) + '-0' + (i % 7 + 1) + ' シナリオ' + i).join(', ')});
  const s2 = setup({edits: false, deals: [huge]});
  const slide2 = plain(s2.g.mtgReportSlides_(summarize(s2.g, '新FMT'))).find(sl => /報告案件①/.test(sl.title));
  const box = slide2.elements.find(el => el.role === 'report-value');
  assert.ok(box.text.indexOf('とても長い案件名'.repeat(20)) === 0, '案件名は全文');
  assert.ok(box.spans[0].size < 8, '字を小さくして入れる：' + box.spans[0].size);
  assert.strictEqual(byRole(slide2, 'report-chip').length, 12, 'シナリオのバッジもすべて（「ほか N件」にしない）');
  // どの部品にも「…」で省略した文が無い
  slide2.elements.concat(slide.elements).forEach(el => assert.ok(!/…/.test(String(el.text || '')), '省略しない：' + el.role + ' ' + el.text));
});

test('前回の宿題事項：宿題のシート（列＝会議日の「会議資料」「宿題」・行＝サブインダストリー）から、今の会議日より前のいちばん新しい RX Business Meeting の、この資料のサブインダストリーの宿題だけを出す', () => {
  const {gas, g} = setup({edits: false});
  // 1行目 日付（結合したセルは左の列だけ）・2行目 会議名・3行目 サブインダストリー（会議資料／宿題）
  gas.addSheet('宿題事項', [
    ['日付', '2026/10/09', '', '2026/10/16', '', '2026/10/23', '', '2026/10/30', ''],
    ['会議名', 'RX Business Meeting', '', 'RX Business Meeting', '', 'RX Service Meeting', '', 'RX Business Meeting', ''],
    ['サブインダストリー', '会議資料', '宿題', '会議資料', '宿題', '会議資料', '宿題', '会議資料', '宿題'],
    ['新FMT', '', '古い宿題', '', '・A社の決裁者を確認する\n①B社の見積もりを再提出する', '', 'サービス会議の宿題', '', '先の宿題'],
    ['新FMT2', '', '', '', '1. ドラッグストアの攻略方針を整理する', '', '', '', '']
  ], {rows: 10, columns: 9});
  const s = summarize(g, '新FMT');   // 会議日 2026/10/23（10/23 の RX Service Meeting と 10/30 は使わない）
  assert.deepStrictEqual(plain(s.homework), {date: '2026/10/16', gap: '', sheet: '宿題事項', rows: [
    {name: '新FMT', items: ['A社の決裁者を確認する', 'B社の見積もりを再提出する']},
    {name: '新FMT2', items: ['ドラッグストアの攻略方針を整理する']}
  ]});
  const slides = plain(g.mtgReportSlides_(s));
  const hw = slides[1];
  assert.strictEqual(hw.title, '前回の宿題事項');
  assert.match(texts(hw).join('\n'), /前回会議（10\/16）で出た宿題 2件。/);
  const tables = hw.elements.filter(el => el.type === 'table');
  assert.strictEqual(tables.length, 1, 'ページの幅いっぱいの1つの表');
  assert.deepStrictEqual(tables[0].rows.map(r => r.cells.map(cell => cell.text.replace(/\n/g, ''))),
    [['No.', '指摘事項'], ['1', 'A社の決裁者を確認する'], ['2', 'B社の見積もりを再提出する']], 'この資料のサブインダストリーの宿題だけ');
  assert.strictEqual(tables[0].rows[1].cells[1].size, 10.5, '件数が少なければ読みやすい大きさ');
  assert.strictEqual(slides[2].title, gas.get('MTG_TITLES').summary, '宿題のあとにサマリー');
  // 前回の宿題が空なら「該当なし」。シートにこのサブインダストリーの行が無いときも
  gas.ss.getSheetByName('宿題事項').getRange('E4').setValue('');
  assert.match(texts(plain(g.mtgReportSlides_(summarize(g, '新FMT')))[1]).join('\n'), /前回会議（10\/16）の宿題は登録されていない/);
  assert.match(texts(plain(g.mtgReportSlides_(summarize(g, '新FMT2')))[1]).join('\n'), /前回会議（10\/16）で出た宿題 1件。/);
  gas.ss.getSheetByName('宿題事項').getRange('A4').setValue('百貨店');
  assert.match(texts(plain(g.mtgReportSlides_(summarize(g, '新FMT')))[1]).join('\n'), /「宿題事項」シートに「新FMT」の行が無い/);
});

test('前回の宿題事項：多ければ字を小さくし（8pt まで）、それでも入らなければ続きのページに分けて全件を出す。宿題のシートが無ければ「データなし」', () => {
  const {gas, g} = setup({edits: false});
  const gap = plain(g.mtgReportSlides_(summarize(g, '新FMT')))[1];
  assert.match(texts(gap).join('\n'), /「宿題事項」シート（または名前が「INDEX_会議資料」で始まり、「宿題」の列があるシート）が無い/);
  const list = n => Array.from({length: n}, (_, i) => '宿題その' + (i + 1) + '：' + 'ていねいに確認して報告する'.repeat(3)).join('\n');
  gas.addSheet('宿題事項', [['日付', '2026/10/16', ''], ['会議名', 'RX Business Meeting', ''], ['サブインダストリー', '会議資料', '宿題'], ['新FMT', '', list(8)]],
    {rows: 6, columns: 3});
  const mid = plain(g.mtgReportSlides_(summarize(g, '新FMT'))).filter(sl => /^前回の宿題事項/.test(sl.title));
  assert.strictEqual(mid.length, 1, '8件なら1枚');
  const size = mid[0].elements.find(el => el.type === 'table').rows[1].cells[1].size;
  assert.ok(size < 10.5 && size >= 8, '字を小さくして入れる：' + size);
  gas.ss.getSheetByName('宿題事項').getRange('C4').setValue(list(30));
  const slides = plain(g.mtgReportSlides_(summarize(g, '新FMT'))).filter(sl => /^前回の宿題事項/.test(sl.title));
  assert.ok(slides.length >= 2, '続きのページ：' + slides.length);
  assert.strictEqual(slides[1].title, '前回の宿題事項（続き）');
  assert.strictEqual(slides.reduce((n, sl) => n + sl.elements.find(el => el.type === 'table').rows.length - 1, 0), 30, '全件');
  // コピーして貼り付けられるように、指摘事項のセルには見積もりの改行を入れない（シートの文のまま）
  slides.forEach(sl => sl.elements.find(el => el.type === 'table').rows.slice(1).forEach(r =>
    assert.ok(r.cells[1].text.indexOf('\n') < 0 && /^宿題その\d+：(ていねいに確認して報告する){3}$/.test(r.cells[1].text), r.cells[1].text)));
  slides.forEach(sl => { const t = sl.elements.find(el => el.type === 'table'); assert.ok(t.y + t.rows.reduce((a, r) => a + r.h, 0) <= gas.get('MTG_SLIDE').bottom + 0.01); });
});

test('前回の宿題事項：「宿題事項」シートが無ければ、名前が INDEX_会議資料 で始まるシート（「INDEX_会議資料_」など）の「宿題」の列から読む。今の INDEX_会議資料（行＝会議日）は読まない', () => {
  const {gas, g} = setup({edits: false});
  // 今の INDEX_会議資料（行＝会議日・列＝サブインダストリー）
  gas.addSheet('INDEX_会議資料', [['日付', '会議名', '新FMT'], ['2026/10/16', 'RX Business Meeting', '20261016_新FMT.pdf']], {rows: 5, columns: 3});
  // 宿題の列がある INDEX（列＝会議日。10/30 の RX Service Meeting は会議資料だけ）
  gas.addSheet('INDEX_会議資料_', [
    ['日付', '2026/10/09', '', '2026/10/12', '2026/10/16', ''],
    ['会議名', 'RX Business Meeting', '', 'RX Service Meeting', 'RX Business Meeting', ''],
    ['サブインダストリー', '会議資料', '宿題', '会議資料', '会議資料', '宿題'],
    ['全サブインダストリー', '20261009_全サブインダストリー.pdf', '', '', '20261016_全サブインダストリー.pdf', ''],
    ['新FMT', '20261009_新FMT.pdf', '古い宿題', '', '20261016_新FMT.pdf', '①ドラッグへの入り込みに関して中部薬品、ツルハへの提案を通じて検討し報告\n②PB商品の販促やデザインを含めた販売構成案']
  ], {rows: 8, columns: 6});
  const s = summarize(g, '新FMT');
  assert.strictEqual(s.homework.sheet, 'INDEX_会議資料_');
  assert.deepStrictEqual(plain(s.homework.rows.find(r => r.name === '新FMT').items),
    ['ドラッグへの入り込みに関して中部薬品、ツルハへの提案を通じて検討し報告', 'PB商品の販促やデザインを含めた販売構成案']);
  const hw = plain(g.mtgReportSlides_(s))[1];
  assert.match(texts(hw).join('\n'), /前回会議（10\/16）で出た宿題 2件。/);
  // どちらにも宿題の列が無ければ「データなし」
  const only = setup({edits: false});
  only.gas.addSheet('INDEX_会議資料', [['日付', '会議名', '新FMT'], ['2026/10/16', 'RX Business Meeting', 'x']], {rows: 5, columns: 3});
  assert.match(texts(plain(only.g.mtgReportSlides_(summarize(only.g, '新FMT')))[1]).join('\n'), /前回の会議の宿題事項はデータなし/);
});

test('addBusinessMtgGrossProfitColumn（2026/12/10）：期待値の列の右に「粗利（百万）」の列を挿入し、追跡範囲を D3:AG にした差分追跡をその場で取り直す。2回目は足さない。資料の「その他更新」に出さない', () => {
  const {gas, g, sheet} = realLayout();
  const rules = gas.get('DIFF_RULES');
  // 本物の流れ：test.gs（追跡範囲 D3:AG）を貼ってから関数を実行する。貼った直後は比較基準と範囲が違うので、編集は記録されずに待つ
  Object.keys(rules).forEach(name => { rules[name].ranges = ['D3:AG']; });
  const colOf = label => sheet.getRange(2, 1, 1, sheet.getMaxColumns()).getDisplayValues()[0].findIndex(h => g.credNormalize_(h) === g.credNormalize_(label)) + 1;
  const weightedCol = colOf(HEADERS.weighted);
  const monthCol = colOf(HEADERS.orderMonth);
  assert.strictEqual(monthCol, weightedCol + 1, '受注月は期待値の右');
  sheet.getRange(3, monthCol).setValue('2027/01');
  const result = plain(g.addBusinessMtgGrossProfitColumn());
  assert.deepStrictEqual(result, [
    '「新FMT」：' + g.mtgColumnLetter_(weightedCol + 1) + '列に「粗利（百万）」の列を足しました（変更履歴の比較基準を取り直しました）。',
    '「新FMT2」：' + g.mtgColumnLetter_(weightedCol + 1) + '列に「粗利（百万）」の列を足しました（変更履歴の比較基準を取り直しました）。'
  ]);
  assert.strictEqual(sheet.getMaxColumns(), 33);
  assert.strictEqual(colOf('粗利（百万）'), weightedCol + 1, '期待値の右');
  assert.strictEqual(colOf(HEADERS.orderMonth), monthCol + 1, '受注月は1列右へ');
  assert.strictEqual(sheet.getRange(3, monthCol + 1).getValue(), '2027/01', '値も一緒に動く');
  assert.strictEqual(sheet.getRange(3, weightedCol + 1).getValue(), '', '粗利の値は入れない');
  // 差分追跡は止まらずに続く：粗利の入力も変更履歴に残る
  const before = gas.ss.getSheetByName(gas.get('DIFF_OPTIONS').logSheet).getLastRow();
  g.recordDiffEdit(gas.edit(sheet, g.mtgColumnLetter_(weightedCol + 1) + '3', 12));
  const log = gas.ss.getSheetByName(gas.get('DIFF_OPTIONS').logSheet);
  assert.strictEqual(log.getLastRow(), before + 1, '粗利の入力が記録される');
  assert.strictEqual(g.credNormalize_(log.getRange(log.getLastRow(), 6).getValue()), g.credNormalize_('粗利（百万）'));
  // 資料：粗利だけを直した案件は「その他更新」に出ない（ignoreHeaders）。ほかの列は見出しで読むので位置が変わっても読める
  const s = summarize(g, '新FMT');
  assert.ok(!s.changes.some(ch => ch.category === 'updated' && (ch.columns || []).some(c => /粗利/.test(c))), '粗利の変更は資料の変化に出さない');
  assert.strictEqual(s.reported.length + 0 >= 0, true);
  // 2回目：もうあるので足さない（比較基準も合っているので取り直さない）
  assert.strictEqual(plain(g.addBusinessMtgGrossProfitColumn())[0], '「新FMT」：「粗利（百万）」の列は ' + g.mtgColumnLetter_(weightedCol + 1) + '列にあります（足しませんでした）。');
  assert.strictEqual(sheet.getMaxColumns(), 33);
  // いいえなら何もしない
  gas.confirmAnswer = 'NO';
  assert.strictEqual(g.addBusinessMtgGrossProfitColumn(), undefined);
});

test('addBusinessMtgGrossProfitColumn：期待値の見出しが無いシートには足さない（ほかのシートは足す）', () => {
  const {gas, g} = realLayout();
  const other = gas.ss.getSheetByName('新FMT2');
  const col = other.getRange(2, 1, 1, other.getMaxColumns()).getDisplayValues()[0].findIndex(h => g.credNormalize_(h) === g.credNormalize_(HEADERS.weighted)) + 1;
  other.getRange(2, col).setValue('別の見出し');
  const result = plain(g.addBusinessMtgGrossProfitColumn());
  assert.match(result[0], /列に「粗利（百万）」の列を足しました/);
  assert.strictEqual(result[1], '「新FMT2」：「期待値調整済想定売上規模（百万）」の見出しが無いため、足しませんでした。');
  assert.strictEqual(other.getMaxColumns(), 32);
});

test('報告案件の期待値の枠（2026/12/10）：3行目に想定売上と粗利。粗利が空なら「未入力」（薄い字）、シートに粗利の列が無ければ想定売上だけ。枠の中に収まる', () => {
  const {g} = setup({edits: false});
  const L = g.mtgReportLayout_();
  const b = {x: L.left.x, y: 200, w: L.left.w, h: L.leftH[2]};
  const base = {weighted: 70, prevWeighted: 50, amount: 100, isNew: false};
  const lines = item => plain(g.mtgReportValue_(b, Object.assign({}, base, item))).filter(el => el.role === 'report-value');
  const full = lines({hasGrossProfit: true, grossProfit: 32});
  assert.deepStrictEqual(full.map(el => el.text), ['70　+20', '前回：50', '想定売上：100　／　想定粗利：32']);
  full.forEach(el => assert.ok(el.y + el.h <= b.y + b.h, '枠の中に収まる：' + el.text));
  assert.strictEqual(full[1].size, full[2].size, '2行目と3行目は同じ大きさ');
  const blank = lines({hasGrossProfit: true, grossProfit: null})[2];
  assert.strictEqual(blank.text, '想定売上：100　／　想定粗利：未入力');
  assert.deepStrictEqual(blank.spans.map(sp => blank.text.slice(sp.start, sp.end)), ['未入力']);
  assert.strictEqual(lines({hasGrossProfit: false, grossProfit: 32})[2].text, '想定売上：100', '粗利の列が無ければ想定売上だけ');
});

test('報告案件の粗利：シートの「粗利（百万）」の列を読む（mtgReadDeals_ → 報告案件）。列が無ければ hasGrossProfit は false', () => {
  const before = summarize(setup({edits: false}).g, '新FMT');
  assert.strictEqual(before.reported[0].hasGrossProfit, false);
  const {g, sheet} = setup({edits: false});
  sheet.getRange('V2').setValue('粗利（百万）');
  sheet.getRange('V3').setValue(32);
  const s = summarize(g, '新FMT');
  assert.deepStrictEqual(plain(s.reported).map(d => [d.customer, d.hasGrossProfit, d.grossProfit]), [['A社', true, 32], ['C社', true, null]]);
});

test('報告案件版のサマリー（2026/12/10）：いちばん右に粗利の列（ステータスのまとまりごとの今の粗利。失注除く・空は 0）と合計', () => {
  const {gas, g, sheet} = setup({edits: false});
  sheet.getRange('V2').setValue('粗利（百万）');
  sheet.getRange('V3').setValue(32);
  sheet.getRange('V4').setValue(8);
  const s = summarize(g, '新FMT');
  assert.deepStrictEqual([s.composition.hasGross, s.composition.grossTotal], [true, 40]);
  const slide = plain(g.mtgSummarySlide_(s, {states: false, weighted: true, scenarioTile: true}));
  const table = slide.elements.find(el => el.type === 'table');
  assert.strictEqual(table.rows[0].cells[5].text, '想定粗利', '変更の記録が無いので、見出しに（）の説明を付けない');
  const at = slide.elements.findIndex(el => el.role === 'tile' && el.text === '想定粗利合計');
  assert.ok(at >= 0 && slide.elements[at + 1].text === '40', '上の段の6つ目に粗利合計');
  // 前回の時点に粗利の列が無い（前回より前の記録が無い）ので、（）の前回比は付けない
  const cell = label => table.rows.find(r => r.cells[0].text.indexOf(label) === 0).cells[5].text;
  assert.deepStrictEqual([cell('C'), cell('D'), cell('A'), cell('合計')], ['32', '8', '—', '40'], 'A社・C社（C）は 32＋空、B社（D）は 8');
  assert.ok(table.columns.reduce((x, y) => x + y, 0) <= gas.get('MTG_SLIDE').w + 0.01, '表がページの幅に入る');
});

test('報告案件版のサマリー：粗利合計の前回比（2026/12/10）。前回の時点の粗利は前回より前の行の内容の記録・前回より後の最初の変更の「変更前」から。前回の時点に粗利の列が無ければ「データなし」', () => {
  const {gas, g, sheet} = setup({edits: false});
  sheet.getRange('V2').setValue('粗利（百万）');
  g.setupDiffTracking();
  const ss = g.SpreadsheetApp.getActiveSpreadsheet();
  const windowStart = new Date(Date.now() - 180 * 86400000);
  const read = since => g.mtgSummarize_(ss, '新FMT', {since, previous: null, legacy: null, baseline: null, draft: null, final: true, now: new Date(),
    meeting: '2026/10/23', windowStart, copy: null, copyError: '', trackedSince: g.mtgLogStart_(ss),
    log: g.mtgReadLog_(ss, windowStart), snapshots: g.mtgReadSnapshots_(ss, windowStart), credentials: g.hsCredentialIndex_(ss)});
  g.recordDiffEdit(gas.edit(sheet, 'V3', 30));   // A社：前回の時点で 30
  const wait = Date.now() + 1100;
  while (Date.now() < wait) { /* 記録の時刻を分ける */ }
  const since = new Date(Date.now() - 500);
  g.recordDiffEdit(gas.edit(sheet, 'V3', 40));   // A社：30 → 40
  g.recordDiffEdit(gas.edit(sheet, 'V5', 10));   // C社：空 → 10
  const s = read(since);
  assert.deepStrictEqual(plain(s.grossBridge), {start: 30, end: 50, known: true, baseStart: {amount: 100, gross: 30}}, '前回の粗利率の元は、前回粗利の入っていた A社（想定売上 100・粗利 30）だけ');
  const slide = plain(g.mtgSummarySlide_(s, {states: false, weighted: true, scenarioTile: true}));
  const at = slide.elements.findIndex(el => el.role === 'tile' && el.text === '想定粗利合計');
  assert.deepStrictEqual([slide.elements[at + 1].text, slide.elements[at + 2].text], ['50', '増減\n+20'], '比べ方が箱に入らない言い方（直近14日間で）なので「増減」');
  // 上の段の前回比の数字も、表の（）と同じ色（増えたら青）
  const sub = slide.elements[at + 2];
  assert.deepStrictEqual(sub.spans.map(sp => [sub.text.slice(sp.start, sp.end), sp.color]), [['+20', gas.get('MTG_OPTIONS').colors.plus]]);
  // 表の粗利の列も、値の右の（）に前回比（A社・C社とも C のまとまり）
  const table = slide.elements.find(el => el.type === 'table');
  const gross = label => table.rows.find(r => r.cells[0].text.indexOf(label) === 0).cells[5].text;
  assert.deepStrictEqual([gross('C'), gross('合計')], ['50（+20）', '50（+20）']);
  // 前回が粗利の列を足す前（前回より前に粗利の列を含む記録が無い）なら、前回比は「データなし」
  const early = read(new Date(Date.now() - 86400000));
  assert.strictEqual(early.grossBridge.known, false);
  const slide2 = plain(g.mtgSummarySlide_(early, {states: false, weighted: true, scenarioTile: true}));
  const at2 = slide2.elements.findIndex(el => el.role === 'tile' && el.text === '想定粗利合計');
  assert.strictEqual(slide2.elements[at2 + 2].text, '増減\n' + gas.get('MTG_OPTIONS').gapText);
});

test('報告案件版のサマリーの上の段（2026/12/10）：金額は小数点以下を切り上げた整数で、前回比は切り上げた今と前回の差。大きな数字と前回比は箱の左右に余裕をもって入る', () => {
  const {gas, g} = setup();
  const s = summarize(g, '新FMT');
  const big = Object.assign({}, s, {bridge: Object.assign({}, s.bridge, {endCount: 61, startCount: 45, amountEnd: 3185.6, amountStart: 2533, end: 1429.6, start: 986.6}),
    scenarioTotal: {end: 6125.8, start: 0.4}});
  const slide = plain(g.mtgSummarySlide_(big, {states: false, weighted: true, scenarioTile: true}));
  const values = slide.elements.filter(el => el.role === 'tile-value').map(el => el.text);
  assert.deepStrictEqual(values.slice(0, 5), ['61件', '3,186', gas.get('MTG_OPTIONS').gapText, '1,430', '6,126'], '3つ目は想定粗利合計（粗利の列が無いのでデータなし）');
  const subs = slide.elements.filter(el => el.role === 'tile-sub').map(el => el.text.split('\n')[1]);
  assert.deepStrictEqual(subs.slice(0, 4), ['+16件', '+653', '+443', '+6,125'], '3,186 − 2,533 = 653・1,430 − 987 = 443・6,126 − 1 = 6,125');
  // 箱の中に、左右に余裕をもって入る（数字・前回比の箱の内側の字の幅が、箱の幅から両側 8pt を除いた中に入る）
  const S = gas.get('MTG_SLIDE');
  const tw = (S.w - 6 * 8) / 7;
  slide.elements.filter(el => el.role === 'tile-sub').forEach(sub => {
    const value = slide.elements[slide.elements.indexOf(sub) - 1];
    const i = Math.floor((value.x + S.padX / 2 - S.x) / (tw + 8));
    const x = S.x + i * (tw + 8);
    assert.ok(value.x + S.padX / 2 >= x + 8 - 0.01 && sub.x + sub.w - S.padX / 2 <= x + tw - 8 + 2.01, (i + 1) + 'つ目：' + value.text);
  });
  // 前の版の会議サマリ（箱が4つ）は今までどおり小数第1位まで
  const old = plain(g.mtgSummarySlide_(big));
  assert.ok(old.elements.some(el => el.role === 'tile-value' && /3,185\.6/.test(el.text)));
});

test('報告案件版のサマリーの「失注」の行（2026/12/15）：前回のあとで失注になった案件は、件数が今の失注の件数と（+1）、元のまとまりは（▲1）', () => {
  const {gas, g, sheet} = setup();
  g.recordDiffEdit(gas.edit(sheet, 'F4', '失注'));   // B社：D → 失注
  const s = summarize(g, '新FMT');
  const table = plain(g.mtgSummarySlide_(s, {states: false, weighted: true, scenarioTile: true})).elements.find(el => el.type === 'table');
  const rowOf = label => table.rows.find(r => r.cells[0].text.indexOf(label) === 0);
  assert.strictEqual(rowOf('失注').cells[1].text, '1件（+1）');
  assert.strictEqual(rowOf('D').cells[1].text, '0件（▲1）');
  assert.match(rowOf('失注').cells[3].text, /B社/, '変化のあった案件に B社');
  assert.strictEqual(rowOf('合計').cells[1].text, (s.bridge.endCount + 1) + '件（±0）', '合計の件数は失注も足す（D から失注に動いただけなので ±0）');
  // 表の行の件数を足すと合計（シートの行の数）
  const rows = table.rows.slice(1).filter(r => r.cells[0].text !== '合計');
  assert.strictEqual(rows.reduce((t, r) => t + Number(r.cells[1].text.split('件')[0]), 0), s.bridge.endCount + 1);
});

test('報告案件版のサマリーの「失注」の行（2026/12/15）：字は黒。削除した行は件数にも変化のあった案件にも出さない（シートの失注の行の数と合うように）', () => {
  const {gas, g, sheet} = setup();
  g.recordDiffEdit(gas.edit(sheet, 'F4', '失注'));   // B社：失注に
  const s = summarize(g, '新FMT');
  const removed = Object.assign({}, s, {changes: s.changes.concat([{key: 'X', customer: 'Z社', project: '消した案件', removed: true, category: 'removed',
    statusFrom: '失注', statusTo: '', amount: 10, base: {status: '失注', weighted: 0}}])});
  const table = plain(g.mtgSummarySlide_(removed, {states: false, weighted: true, scenarioTile: true})).elements.find(el => el.type === 'table');
  const row = table.rows.find(r => r.cells[0].text === '失注');
  assert.ok(row, '行の名前は「失注」');
  assert.strictEqual(row.cells[1].text, '1件（+1）');
  const ink = gas.get('MTG_OPTIONS').colors.ink;
  assert.ok([row.cells[1].color].concat(row.cells[1].spans.map(sp => sp.color)).every(color => color === ink), '件数と前回比は黒');
  assert.match(row.cells[3].text, /B社/);
  assert.ok(!/Z社|削除/.test(row.cells[3].text), '削除した行は出さない：' + row.cells[3].text);
});

test('報告案件版のサマリー（2026/12/15）：確度の無い案件（ステータスが空など）と期待値が空・数値でない案件は「未計上」の行にまとめ、※で内訳。確度の行には入れない。行の件数を足すと合計。無ければ行を出さない', () => {
  const deals = DEALS.concat([{customer: 'D社', project: '店頭検証', status: '', amount: 20, weighted: 5, orderMonth: '2027/01', owner: '佐藤'},
    {customer: 'E社', project: '会員基盤', status: 'C-提案中(50%)', amount: 30, weighted: '', orderMonth: '2027/01', owner: '佐藤'}]);
  const {gas, g} = setup({deals});
  const s = summarize(g, '新FMT');
  const table = plain(g.mtgSummarySlide_(s, {states: false, weighted: true, scenarioTile: true})).elements.find(el => el.type === 'table');
  const rowOf = label => table.rows.find(r => r.cells[0].text.indexOf(label) === 0);
  const labels = table.rows.slice(1).map(r => r.cells[0].text.split(' ')[0]);
  assert.deepStrictEqual(labels.slice(-3), ['未計上', '失注', '合計'], '失注の前に置く');
  const row = rowOf('未計上');
  assert.deepStrictEqual([row.cells[1].text, row.cells[2].text, row.cells[3].text], ['2件（±0）', '5（±0）', '※ ステータス未入力 1件・期待値未入力 1件'],
    '期待値は、期待値のある D社の 5 だけ（E社は空）');
  assert.strictEqual(row.cells[3].color, gas.get('MTG_OPTIONS').colors.muted);
  assert.strictEqual(rowOf('C').cells[1].text.split('（')[0], '1件', 'E社は C の行に入れない（C社だけ）');
  // 確度の行・未計上の行を足すと合計の行（件数・期待値とも）
  const body = table.rows.slice(1).filter(r => ['失注', '合計'].indexOf(r.cells[0].text) < 0);
  assert.strictEqual(body.reduce((t, r) => t + Number(r.cells[1].text.split('件')[0]), 0), s.bridge.endCount);
  assert.strictEqual(body.reduce((t, r) => t + (Number(r.cells[2].text.split('（')[0]) || 0), 0), s.bridge.end);
  // 該当する案件が無ければ行を出さない
  const plainTable = plain(g.mtgSummarySlide_(summarize(setup().g, '新FMT'), {states: false, weighted: true, scenarioTile: true})).elements.find(el => el.type === 'table');
  assert.ok(!plainTable.rows.some(r => r.cells[0].text === '未計上'));
});

test('報告案件版のサマリーの上の段（2026/12/15）：想定粗利合計は想定売上の右、いちばん右は今年度の粗利（今年度の売上 × 粗利率。粗利率は粗利の入った案件の想定粗利 ÷ 想定売上）と計算のしかた', () => {
  const {gas, g} = setup();
  const s = summarize(g, '新FMT');
  const year = g.mtgFiscalYearKey_(new Date());
  const made = Object.assign({}, s, {composition: Object.assign({}, s.composition, {salesYear: year, hasGross: true, grossBase: {amount: 200, gross: 50, count: 2}}),
    salesBridge: Object.assign({}, s.salesBridge, {end: 101, start: 80}), grossBridge: {start: 40, end: 50, known: true, baseStart: {amount: 200, gross: 40}}});
  const slide = plain(g.mtgSummarySlide_(made, {states: false, weighted: true, scenarioTile: true}));
  const labels = slide.elements.filter(el => el.role === 'tile').map(el => el.text);
  assert.deepStrictEqual(labels, ['案件数', '想定売上合計', '想定粗利合計', '期待値合計', 'シナリオ見込額', 'FY' + year + '売上合計', 'FY' + year + '粗利(売上×粗利率)'], '計算のしかたは見出しの括弧に小さく書く');
  const at = slide.elements.findIndex(el => el.role === 'tile' && el.text === 'FY' + year + '粗利(売上×粗利率)');
  // 今：101 × 50 ÷ 200 = 25.25 → 切り上げて 26。前回：80 × 40 ÷ 200 = 16 → 前回比 +10
  assert.deepStrictEqual([slide.elements[at + 1].text, slide.elements[at + 2].text], ['26', '増減\n+10']);
  // 前回の時点に粗利の列が無ければ（known: false）、前回比は「データなし」
  const unknown = plain(g.mtgSummarySlide_(Object.assign({}, made, {grossBridge: {start: 0, end: 50, known: false, baseStart: {amount: 0, gross: 0}}}),
    {states: false, weighted: true, scenarioTile: true}));
  const at2 = unknown.elements.findIndex(el => el.role === 'tile' && el.text === 'FY' + year + '粗利(売上×粗利率)');
  assert.strictEqual(unknown.elements[at2 + 2].text, '増減\n' + gas.get('MTG_OPTIONS').gapText);
  const head = slide.elements[at];
  assert.deepStrictEqual(head.spans.map(sp => head.text.slice(sp.start, sp.end)), ['(売上×粗利率)']);
  assert.ok(head.spans[0].size < head.size, '括弧の中は見出しより小さい字');
  assert.strictEqual(slide.elements[at + 2].color, gas.get('MTG_OPTIONS').colors.muted, '前回比の1段目は灰色の小さな字');
  // 数字の大きさはすべての箱でそろえる
  assert.strictEqual(new Set(slide.elements.filter(el => el.role === 'tile-value' && el.role !== 'gap' && el.text !== gas.get('MTG_OPTIONS').gapText).map(el => el.size)).size, 1);
  // 粗利率の出し方は出典の行に書く
  assert.match(slide.note, /粗利率＝想定粗利÷想定売上（粗利入力済み案件。今回 25\.0%）/, '今回の粗利率は出典の行に');
});

test('ふりかえり（2026/12/16）：「ふりかえり資料」シートの、この資料のサブインダストリーの行を、B列から順に項目を縦に並べた1枚にする（報告案件と前回から変化のある案件の間）。2行目の目安は読まない', () => {
  const {gas, g} = setup({edits: false});
  gas.addSheet('ふりかえり資料', [
    ['会議名', '3Qの成果', '3Qの課題', '4Qの注力ポイント', '来期に向けた施策'],
    ['サブインダストリー', '150文字程度', '150文字程度', '150文字程度', '150文字程度'],
    ['新FMT2', 'ほかの成果', '', '', ''],
    ['新FMT', '期待値が拡大した', '検証の実績が不足', '効果検証を進める', '']], {rows: 8, columns: 5});
  const ss = g.SpreadsheetApp.getActiveSpreadsheet();
  const r = plain(g.mtgReviewOf_(ss, '新FMT'));
  assert.deepStrictEqual([r.found, r.gap], [true, '']);
  assert.deepStrictEqual(r.items, [{head: '3Qの成果', text: '期待値が拡大した'}, {head: '3Qの課題', text: '検証の実績が不足'},
    {head: '4Qの注力ポイント', text: '効果検証を進める'}, {head: '来期に向けた施策', text: ''}]);
  const s = Object.assign(summarize(g, '新FMT'), {review: r});
  const slides = plain(g.mtgReportSlides_(s));
  const at = slides.findIndex(sl => sl.title === 'ふりかえり');
  assert.match(slides[at - 1].title, /^RXシナリオ進捗における報告案件/, '報告案件のあと（2026/12/17）');
  assert.strictEqual(slides[at + 1].title, gas.get('MTG_TITLES').progress, '前回から変化のある案件の前');
  const table = slides[at].elements.find(el => el.type === 'table');
  assert.deepStrictEqual(table.rows.map(row => [row.cells[0].text, row.cells[1].text]), [
    ['3Qの成果', '期待値が拡大した'], ['3Qの課題', '検証の実績が不足'], ['4Qの注力ポイント', '効果検証を進める'], ['来期に向けた施策', '未入力']]);
  assert.strictEqual(table.rows[0].cells[1].size, 10.5, '短ければ読みやすい大きさ');
  assert.ok(table.columns[0] <= 110 && table.columns[0] >= 60, '見出しの列は、いちばん長い見出しが1行に入る幅（狭く）：' + table.columns[0]);
  assert.ok(table.y + table.rows.reduce((t, row) => t + row.h, 0) <= gas.get('MTG_SLIDE').bottom + 0.01, '1枚に入る');
  // 行が無い・シートが無い
  const none = plain(g.mtgReviewOf_(ss, '新FMT3'));
  assert.strictEqual(none.found, false);
  assert.match(plain(g.mtgReviewSlides_(Object.assign({}, s, {name: '新FMT3', review: none})))[0].lead, /「ふりかえり資料」シートに「新FMT3」の行が無い/);
  const {g: g2} = setup({edits: false});
  const gap = plain(g2.mtgReviewOf_(g2.SpreadsheetApp.getActiveSpreadsheet(), '新FMT'));
  assert.strictEqual(gap.gap, '「ふりかえり資料」シートが無い');
  assert.match(plain(g2.mtgReviewSlides_(Object.assign({}, s, {review: gap})))[0].lead, /^ふりかえりはデータなし/);
});

test('ふりかえり（2026/12/17）：A列の名前に補足を足しても読む（改行・括弧のあとは名前に含めない）。ほかのサブインダストリーの名前の頭が同じでも取り違えない', () => {
  const {gas, g} = setup({edits: false});
  gas.addSheet('ふりかえり資料', [['会議名', '3Qの成果'], ['サブインダストリー', '150文字程度'],
    ['新FMT2', '2の成果'], ['新FMT\n（先行5社：A・B／後発2社：C）', '新FMTの成果']], {rows: 5, columns: 2});
  const ss = g.SpreadsheetApp.getActiveSpreadsheet();
  assert.deepStrictEqual(plain(g.mtgReviewOf_(ss, '新FMT')).items, [{head: '3Qの成果', text: '新FMTの成果'}]);
  assert.deepStrictEqual(plain(g.mtgReviewOf_(ss, '新FMT2')).items, [{head: '3Qの成果', text: '2の成果'}]);
  const {gas: gas2, g: g2} = setup({edits: false});
  gas2.addSheet('ふりかえり資料', [['会議名', '3Qの成果'], ['サブインダストリー', ''], ['新FMT（先行5社）', '括弧つき']], {rows: 4, columns: 2});
  assert.strictEqual(plain(g2.mtgReviewOf_(g2.SpreadsheetApp.getActiveSpreadsheet(), '新FMT')).items[0].text, '括弧つき');
});

test('ふりかえり：長い文は字を小さくして1枚に入れる（省略しない）', () => {
  const {gas, g} = setup({edits: false});
  const long = 'サンプルの文章です。'.repeat(30);
  gas.addSheet('ふりかえり資料', [['会議名', 'A', 'B', 'C', 'D'], ['サブインダストリー', '', '', '', ''], ['新FMT', long, long, long, long]], {rows: 4, columns: 5});
  const s = Object.assign(summarize(g, '新FMT'), {review: g.mtgReviewOf_(g.SpreadsheetApp.getActiveSpreadsheet(), '新FMT')});
  const table = plain(g.mtgReviewSlides_(s))[0].elements.find(el => el.type === 'table');
  assert.ok(table.rows[0].cells[1].size < 10.5);
  assert.ok(table.rows.every(row => row.cells[1].text === long), '全文');
});
