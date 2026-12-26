/**
 * 通訳案件 自動お断り・自動登録スクリプト（Google Apps Script）【共有版】
 *
 * ★最初に「===== 設定 =====」と「AGENCIES」の ★ が付いた行を、自分用に書き換えてください。
 *   書き換えないまま実行すると、エラーで止まります（誤動作を防ぐため）。
 * ★必ず MODE: 'DRAFT'（下書きのみ）で十分に試してから使ってください。判定を間違えることがあります。
 *   自動送信（'SEND'）にする場合は自己責任でお願いします。
 *
 * 決まった間隔で案件メールを確認し、Googleカレンダーと照合します。
 *  A) 新しい案件相談：全日程が埋まっていれば断りの返信（最初は下書きのみ）。空き・要確認はラベルを付けて、すぐ通知する
 *  B) 自分が「対応可能です」などと返信した案件：カレンダーに【仮】で登録
 *  C) 登録した案件の続報：確定なら【確定】に変更、キャンセルなら【キャンセル?】を付ける（予定は削除しない）
 * AIは使わないため、トークンもAPI料金もかかりません。
 *
 * 使う関数： 1) testRecent（お試し。何も変更しない）  2) setup（開始）  3) stop（停止）
 *            4) changeInterval（動かしたまま確認の間隔だけを変える。記録はリセットしない）
 *   練習用： demo1_start → demo2_check → demo3_confirm → demo4_cancel → demo9_cleanup（客先には何も送らない）
 */

// ===== 設定 =====
const CONFIG = {
  MODE: 'DRAFT',               // 'DRAFT' = 下書きのみ / 'SEND' = 自動送信（十分に試してから）
  CALENDAR_ID: 'your.name@example.com', // ★照合するGoogleカレンダー（ふつうは自分のGmailアドレス）
  MY_ADDRESS: 'your.name@example.com',  // ★案件メールを受け取る自分のメールアドレス
  SHORT_NAME: '山田',          // ★お断りの文面で名乗る名前（例：「山田です。」）
  EVERY_MINUTES: 5,            // 1, 5, 10, 15, 30 のいずれか。無料のGmailアカウントは5分以上がおすすめ
  OVERLAP_MINUTES: 5,          // 取りこぼし防止に、前回の確認より何分前までさかのぼるか
  NEAR_MINUTES: 60,            // 前後の予定との間がこれより短ければ「要確認」
  PRIVATE_COLORS: ['4'],       // 私用の予定に使っているカレンダーの色の番号（'4' = フラミンゴ）。これだけと重なる場合は「要確認」
  ALL_DAY_HOURS: ['9:00', '17:30'], // 「終日」とだけ書かれたときの時間帯
  AUTO_ADD: true,              // 受けた案件をカレンダーに登録する
  HOME_BUFFER: [30, 30],       // 在宅の前後に足す時間（分）
  ONSITE_BUFFER: [60, 60],     // 現地の前後に足す時間（分）
  NOTIFY: 'NEEDED',            // 'NEEDED' = 対応が必要なとき（空きあり・要確認を含む）だけ / 'ALL' = すべて / 'OFF' = 知らせない
  SIGNATURE: '山田 花子',      // ★お断りの文面の最後に入れる署名
};

// ★取引のある通訳エージェントを書く。domain はメールアドレスの @ より後ろ
//   company = お断りの文面の宛名に使う正式名 / alias = メール本文の名乗り（「〇〇の田中です」の〇〇）
//   color = 受けた案件をカレンダーに登録するときの色の番号（'' なら色を付けない）
//   行を増やしたり減らしたりして構いません。例の行は消してください
const AGENCIES = [
  { domain: 'agency-a.example.com', company: '株式会社エージェントA', alias: 'エージェントA', color: '6' },
  { domain: 'agency-b.example.com', company: '株式会社エージェントB', alias: 'エージェントB', color: '' },
];

const LABELS = { decline: '案件/お断り', open: '案件/空きあり', review: '案件/要確認' };

function declineText(company, person, dates) {
  return company + '\n' + person + '\n\n' +
    'いつも大変お世話になっております。\n' + CONFIG.SHORT_NAME + 'です。\n\n' +
    'ご連絡いただきました' + dates + 'の件ですが、あいにく先約（別件）が入っており、' +
    '対応が難しい状況でございます。\n\n' +
    'せっかくお声がけいただきましたのに、お力になれず大変申し訳ございません。\n\n' +
    'またの機会がございましたら、ぜひよろしくお願いいたします。\n\n' +
    CONFIG.SIGNATURE;
}

// ===== 実行する関数 =====
/** 設定が書き換えられているか確認する（書き換え忘れによる誤動作を防ぐ） */
function checkConfig_() {
  const left = [CONFIG.CALENDAR_ID, CONFIG.MY_ADDRESS].concat(AGENCIES.map(a => a.domain))
    .filter(x => /example\.com$/.test(x));
  if (left.length) throw new Error('設定の ★ の行を自分用に書き換えてください（まだ例のままです: ' + left.join(', ') + '）');
}

/** 開始。これ以降に届いたメールだけが対象になる（記録をリセットする。動かしている途中で間隔だけ変えるときは changeInterval を使う） */
function setup() {
  checkConfig_();
  stop();
  if (!CalendarApp.getCalendarById(CONFIG.CALENDAR_ID)) throw new Error('カレンダーが見つかりません');
  Object.keys(LABELS).forEach(k => getLabel_(LABELS[k]));
  PropertiesService.getScriptProperties().setProperties({ START: String(Date.now()), LAST: '0', DONE: '[]' });
  ScriptApp.newTrigger('checkJobMails').timeBased().everyMinutes(CONFIG.EVERY_MINUTES).create();
  console.log('開始しました。モード: ' + CONFIG.MODE + ' / 間隔: ' + CONFIG.EVERY_MINUTES + '分');
}

/** 停止 */
function stop() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'checkJobMails')
    .forEach(t => ScriptApp.deleteTrigger(t));
}

/** 確認の間隔だけを変える。開始時刻や処理済みの記録はそのまま残すので、取りこぼしが起きない */
function changeInterval() {
  checkConfig_();
  stop();
  ScriptApp.newTrigger('checkJobMails').timeBased().everyMinutes(CONFIG.EVERY_MINUTES).create();
  console.log('確認の間隔を ' + CONFIG.EVERY_MINUTES + ' 分に変更しました');
}

/** お試し。過去30日のメールの判定をログに出すだけで、何も変更しない。
 *  今のカレンダーと照合するので、受けた案件は自分自身の予定と重なり「お断り」「登録しない」と出る */
function testRecent() {
  checkConfig_();
  GmailApp.search('newer_than:30d ' + agencyQuery_(), 0, 100).forEach(t => {
    const msgs = t.getMessages().filter(m => !m.isDraft());
    const m = msgs[0];
    if (!m || !isNewRequest(m.getSubject(), m.getPlainBody(), from_(m))) return;
    const r = judge_(m);
    let log = '[' + { decline: 'お断り', open: '空きあり', review: '要確認' }[r.result] + '] ' + m.getSubject() + '\n  ' + r.reason;
    msgs.filter(isMine_).forEach(x => {
      const p = planAdd_(m, x);
      if (p.kind !== 'none') log += '\n  自分の返信 → ' + p.note;
    });
    console.log(log);
  });
}

/** 定期実行される本体 */
function checkJobMails() { run_('', agencyQuery_()); }

function run_(prefix, query) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) { console.log('ほかの処理が実行中です。少し待ってからもう一度実行してください'); return []; }
  const props = PropertiesService.getScriptProperties();
  const done = JSON.parse(props.getProperty(prefix + 'DONE') || '[]');
  const report = [];
  try {
    const now = Date.now();
    const start = Number(props.getProperty(prefix + 'START') || now);
    // 前回の確認以降（念のため OVERLAP_MINUTES 分重ねる）に届いた・送ったメールだけを見る
    const since = Math.max(start, Number(props.getProperty(prefix + 'LAST') || 0) - CONFIG.OVERLAP_MINUTES * 60000);
    const threads = GmailApp.search('after:' + Math.floor(since / 1000) + ' ' + query, 0, 100)
      .map(t => ({ t: t, msgs: t.getMessages().filter(m => !m.isDraft()) })).filter(x => x.msgs.length);
    if (CONFIG.AUTO_ADD) threads.forEach(x => followThread_(x.t, x.msgs, start, done, report));
    threads.forEach(x => checkNew_(x.t, x.msgs, start, report));
    props.setProperty(prefix + 'LAST', String(now));
  } finally {
    props.setProperty(prefix + 'DONE', JSON.stringify(done.slice(-300)));
    lock.releaseLock();
  }
  const send = report.filter(x => CONFIG.NOTIFY === 'ALL' || (CONFIG.NOTIFY === 'NEEDED' && x.need));
  if (send.length) notify_(send);
  return report;
}

// ===== 練習（ダミーのメールと予定。メールはすべて自分宛て） =====
let DEMO = false;
const DEMO_WORD = '案件テスト';
const DEMO_MARK = '（練習用のダミーメールです）';
const DEMO_AGENCY = { domain: 'dummy.test', company: '株式会社ダミーエージェント', alias: 'ダミー', color: '8' };

/** 練習1) ダミーの予定2件とメール4通を作り、判定する */
function demo1_start() {
  if (/example\.com$/.test(CONFIG.MY_ADDRESS) || /example\.com$/.test(CONFIG.CALENDAR_ID)) throw new Error('CALENDAR_ID と MY_ADDRESS を自分のアドレスに書き換えてください');
  demo9_cleanup();
  const cal = CalendarApp.getCalendarById(CONFIG.CALENDAR_ID);
  // 本物の予定に影響しないよう、約8か月先の、予定が1つもない平日を5日選ぶ
  const days = [];
  const base = Math.floor((Date.now() + 9 * 3600000) / 86400000) * 86400000;
  for (let i = 240; i < 330 && days.length < 5; i++) {
    const u = base + i * 86400000, w = new Date(u).getUTCDay(), s = u - 9 * 3600000;
    if (w > 0 && w < 6 && !cal.getEvents(new Date(s), new Date(s + 86400000)).length) days.push({ y: new Date(u).getUTCFullYear(), u: u });
  }
  if (days.length < 5) throw new Error('練習に使える空き日が見つかりません');
  const props = PropertiesService.getScriptProperties();
  const no = new Date(Date.now() + 9 * 3600000).toISOString().slice(11, 16).replace(':', '');
  props.setProperties({ DEMO_START: String(Date.now() - 60000), DEMO_LAST: '0', DEMO_DONE: '[]' });

  [['【テスト】確定済みの仕事', days[0]], ['【仮】テスト用の仮予定', days[2]]].forEach(x =>
    cal.createEvent(x[0], new Date(at_(x[1], 540)), new Date(at_(x[1], 780))).setTag('demo', '1'));

  const mail = (label, client, list, time, place) => {
    const md = list.map(d => (new Date(d.u).getUTCMonth() + 1) + '/' + new Date(d.u).getUTCDate()).join('・');
    const subject = '【' + DEMO_WORD + no + '-' + label + '】【新規案件】' + md + ' ' + client;
    const body = DEMO_MARK + '\n' + CONFIG.SHORT_NAME + '様\n\nいつもお世話になっております。ダミー山田です。\n下記案件、ご都合いかがでしょうか。\n\n' +
      '■顧客：' + client + '\n■日程：\n' + list.map(d => d.y + '年' + dayLabel_(d) + time).join('\n') +
      '\n■場所：' + place + '\n■形態：日英同通2名体制\n■ステイタス：仮\n\n何卒よろしくお願いいたします。';
    GmailApp.sendEmail(CONFIG.MY_ADDRESS, subject, body);
    return { subject: subject, body: body };
  };
  mail('1', 'テスト銀行', [days[0]], '10:00～12:00', '東京都港区');
  const second = mail('2', 'テスト製薬', [days[1]], '10:00～12:00', 'ご自宅でオンライン');
  mail('3', 'テスト商事', [days[2]], '10:00～12:00', '東京都港区');
  mail('4', 'テスト電機', [days[3], days[4]], '14:00～16:00', '東京都港区');
  props.setProperty('DEMO_MAIL', JSON.stringify(second));
  console.log('ダミーメール4通を自分宛てに送り、ダミーの予定2件を作りました（' + days.map(dayLabel_).join('、') + '）');
  Utilities.sleep(10000);
  demo2_check();
}

/** 練習2) 本番で定期的に行う確認を、今すぐ1回行う */
function demo2_check() {
  DEMO = true;
  const r = run_('DEMO_', demoQuery_());
  console.log(r.length ? r.map(x => '[' + x.word + '] ' + x.subject + '\n  ' + x.reason).join('\n') : '新しく処理するメールはありませんでした。返信や送信の直後なら、1分ほど待ってもう一度実行してください');
}

/** 練習3) テスト製薬の「確定」の連絡が来たことにする */
function demo3_confirm() { demoFollow_('【確定】RE: ', 'お陰様で本件、確定いたしました。正式にご予定をお願いいたします。'); }

/** 練習4) テスト製薬の「キャンセル」の連絡が来たことにする */
function demo4_cancel() { demoFollow_('【ご放念のお願い】RE: ', '大変申し訳ございませんが、本件はキャンセルとなりました。'); }

function demoFollow_(head, text) {
  const saved = PropertiesService.getScriptProperties().getProperty('DEMO_MAIL');
  if (!saved) throw new Error('先に demo1_start を実行してください');
  const m = JSON.parse(saved);
  GmailApp.sendEmail(CONFIG.MY_ADDRESS, head + m.subject, DEMO_MARK + '\n' + text + '\n\n' + m.body.replace(DEMO_MARK, ''));
  Utilities.sleep(10000);
  demo2_check();
}

/** 練習の後片付け。練習で作った予定・下書き・メールだけを消す（メールはゴミ箱へ） */
function demo9_cleanup() {
  const events = CalendarApp.getCalendarById(CONFIG.CALENDAR_ID)
    .getEvents(new Date(), new Date(Date.now() + 500 * 86400000))
    .filter(e => e.getTag('demo') === '1' || e.getTag('domain') === DEMO_AGENCY.domain);
  events.forEach(e => e.deleteEvent());
  const key = new RegExp('【' + DEMO_WORD + '(\\d{4}-\\d)?】');
  const drafts = GmailApp.getDrafts().filter(d => key.test(d.getMessage().getSubject()));
  drafts.forEach(d => d.deleteDraft());
  const threads = GmailApp.search('newer_than:30d ' + demoQuery_(), 0, 200)
    .filter(t => key.test(t.getFirstMessageSubject()) && t.getMessages().every(m => m.getFrom().indexOf(CONFIG.MY_ADDRESS) >= 0));
  threads.forEach(t => t.moveToTrash());
  ['DEMO_START', 'DEMO_LAST', 'DEMO_DONE', 'DEMO_MAIL'].forEach(k => PropertiesService.getScriptProperties().deleteProperty(k));
  console.log('後片付け: 予定' + events.length + '件、下書き' + drafts.length + '件、メール' + threads.length + '件');
}

function demoQuery_() { return '-in:trash from:' + CONFIG.MY_ADDRESS + ' to:' + CONFIG.MY_ADDRESS; }

/** 差出人。練習中だけ、目印のあるメールをエージェントからのメールとして扱う */
function from_(m) {
  if (DEMO && ownText(m.getPlainBody()).indexOf(normalize(DEMO_MARK)) >= 0) return '山田 太郎 <yamada@' + DEMO_AGENCY.domain + '>';
  return m.getFrom();
}

/** A) 新しい案件相談 */
function checkNew_(t, msgs, start, report) {
  const m = msgs[0];
  const names = Object.keys(LABELS).map(k => LABELS[k]);
  if (m.getDate().getTime() < start || msgs.some(isMine_)) return;
  if (t.getLabels().some(l => names.indexOf(l.getName()) >= 0)) return;
  if (!isNewRequest(m.getSubject(), m.getPlainBody(), from_(m))) return;
  let r;
  try {
    r = msgs.length > 1 ? { result: 'review', reason: '続報が届いています' } : judge_(m);
  } catch (e) {
    r = { result: 'review', reason: '処理エラー: ' + e.message };
  }
  t.addLabel(getLabel_(LABELS[r.result])); // 二重返信を防ぐため先に付ける
  if (r.result === 'decline') {
    try {
      const text = declineText(r.company, r.person, r.dates);
      if (CONFIG.MODE === 'SEND' && !DEMO) m.replyAll(text); else m.createDraftReplyAll(text);
    } catch (e) {
      r.reason += '\n  ★返信を作れませんでした。手動で対応してください: ' + e.message;
    }
  }
  const word = { decline: CONFIG.MODE === 'SEND' && !DEMO ? '断りを送信' : '断りの下書き', open: '空きあり', review: '要確認' };
  // 早い者勝ち対応：空きあり・要確認はすぐ知らせる。お断りはエラーのときだけ知らせる
  report.push({ need: r.result !== 'decline' || /★|処理エラー/.test(r.reason), word: word[r.result], reason: r.reason, subject: m.getSubject(), url: link_(t) });
}

/** B) 自分の返信 と C) エージェントからの続報 */
function followThread_(t, msgs, start, done, report) {
  const first = msgs[0];
  const firstIsNew = isNewRequest(first.getSubject(), first.getPlainBody(), from_(first));
  msgs.forEach((m, i) => {
    const id = m.getId();
    if (m.getDate().getTime() < start || done.indexOf(id) >= 0) return;
    done.push(id);
    let r = null;
    try {
      if (isMine_(m)) {
        const key = 'A' + t.getId();
        if (!firstIsNew || done.indexOf(key) >= 0) return;
        const p = planAdd_(first, m);
        if (p.kind === 'none') return;
        done.push(key);
        if (p.kind === 'add') addEvents_(p, first, t);
        r = { word: p.kind === 'add' ? 'カレンダーに登録' : '要登録', reason: p.note };
      } else if (!(i === 0 && firstIsNew)) {
        r = followUp_(m, t);
      }
    } catch (e) {
      r = { word: '要確認', reason: 'カレンダー処理のエラー: ' + e.message };
    }
    if (r) report.push({ need: r.word !== '確定の連絡' || /★|複数の日程/.test(r.reason), word: r.word, reason: r.reason, subject: m.getSubject(), url: link_(t) });
  });
}

/** 返信の内容から、登録するかどうかを決める（ここでは登録しない） */
function planAdd_(request, reply) {
  const p = parseRequest(request.getPlainBody(), request.getDate());
  const kind = replyKind(reply.getPlainBody(), p.slots || [], reply.getDate());
  if (kind === 'none') return { kind: 'none' };
  if (p.problem) return { kind: 'manual', note: '登録しません。' + p.problem };
  const all = p.slots.map(label_).join('\n  ');
  if (kind === 'partial') return { kind: 'manual', note: '一部の日程や条件付きの返信のため、登録しません。依頼の日程:\n  ' + all };
  const cal = CalendarApp.getCalendarById(CONFIG.CALENDAR_ID);
  const hit = [];
  p.slots.forEach(s => cal.getEvents(new Date(s.start), new Date(s.end)).forEach(e => {
    if (!e.isAllDayEvent() && e.getMyStatus() !== CalendarApp.GuestStatus.NO) hit.push(label_(s) + '（' + e.getTitle() + '）');
  }));
  if (hit.length) return { kind: 'manual', note: 'すでに予定があるため、登録しません:\n  ' + hit.join('\n  ') };
  const info = jobInfo(request.getSubject(), request.getPlainBody());
  return { kind: 'add', slots: p.slots, info: info,
           note: '【仮】' + info.client + '（' + (info.home ? '在宅' : '現地') + '）\n  ' + all };
}

function addEvents_(plan, request, t) {
  const cal = CalendarApp.getCalendarById(CONFIG.CALENDAR_ID);
  const agency = agencyOf_(from_(request));
  const buf = plan.info.home ? CONFIG.HOME_BUFFER : CONFIG.ONSITE_BUFFER;
  plan.slots.forEach(s => {
    const e = cal.createEvent('【仮】' + plan.info.client,
      new Date(s.start - buf[0] * 60000), new Date(s.end + buf[1] * 60000),
      { description: ('案件の時間: ' + label_(s) + '（予定は前後の余裕を含む）\n\n' + request.getPlainBody()).slice(0, 8000),
        location: plan.info.place });
    if (agency.color) e.setColor(agency.color);
    e.setTag('job', t.getId());
    e.setTag('domain', agency.domain);
    e.setTag('subject', coreSubject(request.getSubject()).slice(0, 500));
    e.setTag('slot', s.start + ',' + s.end);
  });
}

/** 確定・キャンセルの連絡を、このスクリプトが登録した予定に反映する */
function followUp_(m, t) {
  const kind = followKind(m.getSubject(), m.getPlainBody());
  if (!kind) return null;
  const domain = agencyOf_(from_(m)).domain;
  const subject = squeeze_(m.getSubject());
  const mine = CalendarApp.getCalendarById(CONFIG.CALENDAR_ID)
    .getEvents(new Date(Date.now() - 86400000), new Date(Date.now() + 500 * 86400000))
    .filter(e => e.getTag('job') && e.getTag('domain') === domain);
  let events = mine.filter(e => e.getTag('job') === t.getId());
  if (!events.length) events = mine.filter(e => e.getTag('subject') && subject.indexOf(e.getTag('subject')) >= 0);
  const mark = kind === 'cancel' ? '【キャンセル?】' : '【確定】';
  const word = kind === 'cancel' ? 'キャンセルの連絡' : '確定の連絡';
  const todo = events.filter(e => /^【仮】/.test(e.getTitle()) || (kind === 'cancel' && /^【確定】/.test(e.getTitle())));
  if (!todo.length) return null;
  const list = todo.map(e => e.getTitle() + ' ' + slotOf_(e)).join('\n  ');
  if (todo.length > 1) return { word: word, reason: '複数の日程があるため、予定は変更していません。確認してください:\n  ' + list };
  const e = todo[0];
  e.setTitle(mark + e.getTitle().replace(/^【(仮|確定)】/, ''));
  let reason = 'タイトルを変更しました: ' + e.getTitle() + ' ' + slotOf_(e);
  if (kind === 'cancel') reason += '\n  間違いなければ、予定を削除してください';
  else {
    const p = parseRequest(ownText(m.getPlainBody()), m.getDate());
    const same = p.slots && p.slots.some(s => s.start + ',' + s.end === e.getTag('slot'));
    if (p.slots && !same) reason += '\n  ★日時が変わっているようです。予定の時間は直していません。メールの日時: ' + p.slots.map(label_).join('、');
    else if (/変更/.test(ownText(m.getPlainBody()))) reason += '\n  ★本文に「変更」とあります。内容を確認してください';
  }
  return { word: word, reason: reason };
}
function slotOf_(e) {
  const v = e.getTag('slot').split(',').map(Number);
  return label_({ day: { u: Math.floor((v[0] + 9 * 3600000) / 86400000) * 86400000 }, start: v[0], end: v[1] });
}

// ===== 判定 =====
function judge_(m) {
  const body = m.getPlainBody();
  const who = addressee(body, from_(m));
  const p = parseRequest(body, m.getDate());
  if (p.problem) return { result: 'review', reason: p.problem };
  const cal = CalendarApp.getCalendarById(CONFIG.CALENDAR_ID);
  const pad = CONFIG.NEAR_MINUTES * 60000;
  const slots = p.slots.map(s => {
    const events = cal.getEvents(new Date(s.start - pad), new Date(s.end + pad))
      .filter(e => e.getMyStatus() !== CalendarApp.GuestStatus.NO)
      .map(e => ({ title: e.getTitle(), start: e.getStartTime().getTime(), end: e.getEndTime().getTime(),
                   allDay: e.isAllDayEvent(), color: String(e.getColor() || '') }));
    return { slot: s, status: slotStatus(s, events) };
  });
  const d = decide(slots, p.flexible);
  return { result: d.result, reason: d.reason, company: who.company, person: who.person, dates: dateList(p.slots) };
}

/** 1つの時間枠の状態: busy / near / soft / free */
function slotStatus(s, events) {
  const hit = events.filter(e => e.start < s.end && e.end > s.start);
  const work = hit.filter(e => !e.allDay && CONFIG.PRIVATE_COLORS.indexOf(e.color) < 0 && !/^【キャンセル/.test(e.title));
  const firm = work.filter(e => !/^【仮】/.test(e.title));
  if (firm.length) return { kind: 'busy', why: firm.map(e => e.title).join('、') };
  if (work.length) return { kind: 'soft', why: '仮予定と重複: ' + work.map(e => e.title).join('、') };
  if (hit.length) return { kind: 'soft', why: '私用・終日・キャンセル?の予定と重複: ' + hit.map(e => e.title).join('、') };
  const near = events.filter(e => !e.allDay);
  if (near.length) return { kind: 'near', why: '前後の予定が近い: ' + near.map(e => e.title).join('、') };
  return { kind: 'free', why: '空き' };
}

function decide(slots, flexible) {
  const reason = slots.map(x => label_(x.slot) + ' → ' +
    (x.status.kind === 'busy' ? '埋まり（' + x.status.why + '）' : x.status.why)).join('\n  ');
  const kinds = slots.map(x => x.status.kind);
  if (kinds.every(k => k === 'free')) return { result: 'open', reason: reason };
  if (kinds.every(k => k === 'busy')) {
    if (flexible) return { result: 'review', reason: reason + '\n  一部だけの対応や日程調整の余地がありそうです' };
    return { result: 'decline', reason: reason };
  }
  return { result: 'review', reason: reason };
}

// ===== メールの読み取り =====
function normalize(s) {
  return s.replace(/[\u2460-\u2473\u2780-\u2793]/g, ' ').normalize('NFKC')
    .replace(/[\u301c\uff5e\u2013\u2014\u2212\u2010\u2011]/g, '~').replace(/\r/g, '');
}

function isNewRequest(subject, body, from) {
  const s = normalize(subject), f = from.toLowerCase();
  if (/no-?reply|account@|assist@/.test(f)) return false;
  if (!agencyOf_(f).domain) return false;
  if (/\b(re|fw|fwd)\s*:/i.test(s)) return false;
  if (/仮予定/.test(s) && !/新規/.test(s)) return false;
  if (/放念|キャンセル|リリースのお願い|取り下げ|依頼書|資料|支払|御礼|お礼|自動配信|前日確認|挨拶|実績表|連絡票/.test(s)) return false;
  if (/【確定】/.test(s)) return false;
  return /(ご?都合|対応いただくことは可能|お力添え).{0,30}(か|幸い)/.test(normalize(body).replace(/\n/g, ''));
}

const DATE_RE = /(?:(20\d{2})\s*[年\/.]\s*|令和\s*(\d{1,2})\s*年\s*)?(\d{1,2})\s*[月\/]\s*(\d{1,2})(?!\d)\s*日?(?:\s*\(\s*([日月火水木金土])[^)]*\)|\s*\n\s*([日月火水木金土])\s*\n)?/g;

function parseRequest(rawBody, received) {
  const body = normalize(rawBody);
  const flexible = /半日でも|のみでも|だけでも|一部でも|1日程|(日程|日時|時間)[^\n]{0,8}(調整|変更)(が|は|も)?可能|対応可能な(日程|日時|時間)|候補日/.test(body);
  const sec = dateSection_(body);
  if (!sec) return { problem: '日程の欄が見つかりません' };
  const text = sec.replace(/https?:\/\/\S+/g, '');
  const found = [];
  let m;
  DATE_RE.lastIndex = 0;
  while ((m = DATE_RE.exec(text))) {
    found.push({ at: m.index, end: m.index + m[0].length,
      y: m[1] ? +m[1] : m[2] ? 2018 + (+m[2]) : null, mo: +m[3], d: +m[4], w: m[5] || m[6] || '' });
  }
  if (!found.length) return { problem: '日付を読み取れません' };

  const slots = [];
  let i = 0;
  while (i < found.length) {
    const a = found[i];
    const first = toDay_(a, received);
    if (!first) return { problem: '日付と曜日が合いません（' + a.mo + '/' + a.d + '）' };
    let days = [first], tailFrom = a.end, next = i + 1;
    // 「1/18(月)~21(木)」「28日(木)または29日(金)」
    let rest = text.slice(a.end), k;
    while ((k = /^\s*(~|-|または|又は|もしくは|および|及び|、|,|・|と)\s*(\d{1,2})(?:日\s*(?:\(([日月火水木金土])[^)]*\))?|\s*\(([日月火水木金土])[^)]*\))/.exec(rest))) {
      const to = toDay_({ y: first.y, mo: a.mo, d: +k[2], w: k[3] || k[4] || '' }, received);
      if (!to) return { problem: '日付と曜日が合いません（' + a.mo + '/' + k[2] + '）' };
      days = /~|-/.test(k[1]) ? range_(days[days.length - 1], to, days) : days.concat([to]);
      tailFrom += k[0].length; rest = rest.slice(k[0].length);
    }
    // 「12月14日(月)~12月17日(木)」
    if (found[next] && /^\s*[~-]\s*$/.test(text.slice(tailFrom, found[next].at))) {
      const to = toDay_(found[next], received);
      if (!to) return { problem: '日付と曜日が合いません（' + found[next].mo + '/' + found[next].d + '）' };
      days = range_(days[days.length - 1], to, days);
      tailFrom = found[next].end; next++;
    }
    if (!days.length || days.length > 31) return { problem: '日程の範囲を読み取れません' };
    let win = times_(text.slice(tailFrom, found[next] ? found[next].at : text.length));
    if (!win && found.length === 1) win = times_(scheduleSection_(body));
    if (!win) return { problem: label_({ day: first }) + ' の開始・終了時刻を読み取れません' };
    days.forEach(d => slots.push({ day: d, start: at_(d, win[0]), end: at_(d, win[1]) }));
    i = next;
  }
  if (slots.some(s => s.end < received.getTime())) return { problem: '過去の日付が含まれています' };
  return { slots: slots, flexible: flexible };
}

/** 引用部分を除いた、そのメールで書かれた文章 */
function ownText(raw) {
  const out = [];
  normalize(raw).split('\n').some(l => {
    if (/^\s*>|^\s*(From|差出人)\s*:|^\s*20\d\d年\d{1,2}月\d{1,2}日\s*\([^)]*\)\s*\d{1,2}:\d{2}|^-+\s*Original/i.test(l)) return true;
    out.push(l); return false;
  });
  return out.join('\n');
}

/** 自分の返信の種類: accept（全日程を受諾）/ partial（一部・条件付き）/ none（受諾ではない） */
function replyKind(raw, slots, sent) {
  const text = ownText(raw).split(/\n\s*-{10,}/)[0];
  const flat = text.replace(/\s/g, '');
  const yes = /(対応|引き?受け|お受け)(いただくことが|することが)?可能(です(?!か)|で(ござ|す)い?ます|でございます(?!か)|と存じ|となっ)|(引き?受け|お受け|対応)(いたします|致します|させていただきます|させて頂きます|できます|したく存じます|させていただきたく)/.test(flat);
  if (!yes) return 'none';
  if (/のみ|以外|(?<!いた)だけ|除[きくい]|一部|または|もしくは|条件|でしたら|難し|できません|できかね|つかず|添え|あいにく|申し訳|午前中|午後から|時まで|時から/.test(flat)) return 'partial';
  const days = daysIn_(text, sent);
  if (days === null) return 'partial';
  const want = slots.map(s => s.day.u);
  if (days.length && (want.some(u => days.indexOf(u) < 0) || days.some(u => want.indexOf(u) < 0))) return 'partial';
  return 'accept';
}

/** 文中の日付（読み取りに矛盾があれば null） */
function daysIn_(text, received) {
  const out = []; let m;
  DATE_RE.lastIndex = 0;
  while ((m = DATE_RE.exec(text))) {
    const d = toDay_({ y: m[1] ? +m[1] : m[2] ? 2018 + (+m[2]) : null, mo: +m[3], d: +m[4], w: m[5] || '' }, received);
    if (!d) return null;
    out.push(d.u);
    let rest = text.slice(m.index + m[0].length), k;
    while ((k = /^\s*(~|-|から|および|及び|、|,|・|&|と)\s*(\d{1,2})日\s*(?:\(([日月火水木金土])[^)]*\))?/.exec(rest))) {
      const e = toDay_({ y: d.y, mo: +m[3], d: +k[2], w: k[3] || '' }, received);
      if (!e) return null;
      if (/~|-|から/.test(k[1])) for (let u = out[out.length - 1] + 86400000; u < e.u; u += 86400000) out.push(u);
      out.push(e.u); rest = rest.slice(k[0].length);
    }
  }
  return out;
}

/** 続報の種類: cancel / confirm / 空文字 */
function followKind(subject, raw) {
  const s = squeeze_(subject), b = ownText(raw).replace(/\s/g, '');
  if (/放念|キャンセル(?!料|規定|ポリシー|待ち)|リリースのお願い|取り下げ|失注/.test(s)) return 'cancel';
  if (/(キャンセル|失注|見送り|他社様?受注|取り下げ)(とな|にな|いたし|との)(?!.{0,4}場合)/.test(b)) return 'cancel';
  if (/確定(?!可否|次第|前|し次第|案件)/.test(s.replace(/未確定/g, ''))) return 'confirm';
  if (/(正式に確定|確定いたしました|確定致しました|確定となりました|確定しました)/.test(b)) return 'confirm';
  return '';
}

/** 続報の件名と照合するための、元の件名の中心部分 */
function coreSubject(subject) {
  const s = squeeze_(subject);
  const c = s.replace(/^(【[^】]*】)+/, '');
  return c.length >= 8 && /\d/.test(c) ? c : /\d/.test(s) ? s : '';
}
function squeeze_(s) { return normalize(s).replace(/\s/g, ''); }

/** 顧客名・場所・在宅かどうか */
function jobInfo(subject, raw) {
  const body = normalize(raw);
  const field = names => {
    const m = new RegExp('^[ \\t■●◆・【\\[]*(?:' + names + ')\\s*[】\\]:]\\s*:?[ \\t]*(\\S.*)$', 'm').exec(body);
    return m ? m[1].replace(/<?https?:.*$/, '').trim() : '';
  };
  const client = field('顧客名?|クライアント名?|依頼主').replace(/\(.*$/, '').replace(/様\s*$/, '').trim().slice(0, 30);
  const place = field('場所|会場');
  const home = place ? /自宅|在宅|^(オンライン|リモート|zoom|teams|web)/i.test(place) : /自宅|在宅/.test(normalize(subject) + body);
  return { client: client || normalize(subject).slice(0, 40), place: place.slice(0, 200), home: home };
}

/** 「■日程：」などの欄を、次の項目の手前まで切り出す */
function dateSection_(body) {
  const head = /^[\s■●◆・【\[]*(?:案件|実施|開催)?(?:日程|日時|案件日|日にち)(?:日時)?\s*\d*\s*[】\]]?\s*[::]?\s*(.*)$/;
  const other = /^\s*(?:[■●◆【\[]|-{5,}|<|[^\d\s::※*(]{1,12}\s*:)/;
  let on = false; const out = [];
  body.split('\n').forEach(line => {
    const h = /(?:[■●◆【\[]|[::])/.test(line) ? head.exec(line) : null;
    if (h) { on = true; out.push(h[1]); }
    else if (on && other.test(line)) on = false;
    else if (on) out.push(line);
  });
  return out.join('\n').trim();
}

function scheduleSection_(body) {
  const m = /スケジュール\s*[】:]\s*\n?((?:[^\n]*\d{1,2}:\d{2}[^\n]*\n?)+)/.exec(body);
  return m ? m[1] : '';
}

/** 文中の最も早い時刻と最も遅い時刻（分） */
function times_(s) {
  const t = []; let m;
  const re = /(午後|PM\s*)?(\d{1,2})\s*(?::\s*(\d{2})|時(?!間)\s*(?:(\d{1,2})分|(半))?)/gi;
  while ((m = re.exec(s))) {
    let h = +m[2];
    if (m[1] && h < 12) h += 12;
    const v = h * 60 + (m[3] ? +m[3] : m[4] ? +m[4] : m[5] ? 30 : 0);
    if (h <= 24) t.push(v);
  }
  const re2 = /(?:^|[^\d])([01]?\d|2[0-4])([0-5]\d)\s*[~-]\s*([01]?\d|2[0-4])([0-5]\d)(?!\d)/g;
  while ((m = re2.exec(s))) t.push(+m[1] * 60 + +m[2], +m[3] * 60 + +m[4]);
  if (t.length) {
    const lo = Math.min.apply(null, t), hi = Math.max.apply(null, t);
    return hi > lo ? [lo, hi] : null;
  }
  if (/終日/.test(s)) return CONFIG.ALL_DAY_HOURS.map(x => +x.split(':')[0] * 60 + +x.split(':')[1]);
  return null;
}

function toDay_(p, received) {
  const jst = new Date(received.getTime() + 9 * 3600000);
  let y = p.y || jst.getUTCFullYear();
  let u = Date.UTC(y, p.mo - 1, p.d);
  if (!p.y && u < received.getTime() - 60 * 86400000) u = Date.UTC(++y, p.mo - 1, p.d);
  const d = new Date(u);
  if (d.getUTCMonth() !== p.mo - 1 || d.getUTCDate() !== p.d) return null;
  if (p.w && '日月火水木金土'[d.getUTCDay()] !== p.w) return null;
  return { y: y, u: u };
}
function range_(from, to, days) {
  const out = days.slice();
  if (to.u < from.u || to.u - from.u > 31 * 86400000) return [];
  for (let u = from.u + 86400000; u <= to.u; u += 86400000) out.push({ y: new Date(u).getUTCFullYear(), u: u });
  return out;
}
function at_(day, minutes) { return day.u - 9 * 3600000 + minutes * 60000; } // 日本時間
function dayLabel_(day) {
  const d = new Date(day.u);
  return (d.getUTCMonth() + 1) + '月' + d.getUTCDate() + '日（' + '日月火水木金土'[d.getUTCDay()] + '）';
}
function label_(s) {
  const hm = t => new Date(t + 9 * 3600000).toISOString().slice(11, 16);
  return dayLabel_(s.day) + (s.start ? ' ' + hm(s.start) + '-' + hm(s.end) : '');
}
function dateList(slots) {
  const a = slots.map(s => dayLabel_(s.day)).filter((x, i, all) => all.indexOf(x) === i);
  return a.length > 3 ? a[0] + 'など計' + a.length + '日程' : a.join('、');
}

/** 宛名。本文の名乗り → 差出人名 → ご担当者様 の順に探す */
function addressee(body, from) {
  const a = agencyOf_(from);
  const intro = new RegExp(normalize(a.alias) + '\\s*の?\\s*([一-龠々ヶ]{1,4})で(?:す|ござ)').exec(normalize(body));
  let name = intro && intro[1];
  if (!name) {
    const n = /^"?\s*([一-龠々ヶ]{1,4})[\s　]+[一-龠々ぁ-んァ-ヶ]+\s*"?\s*</.exec(from);
    name = n && n[1];
  }
  return { company: a.company, person: name ? name + '様' : 'ご担当者様' };
}

// ===== Gmail =====
function agencyQuery_() {
  return '-in:trash {' + AGENCIES.map(a => 'from:' + a.domain + ' to:' + a.domain).join(' ') + '}';
}
function agencyOf_(from) { return AGENCIES.concat(DEMO ? [DEMO_AGENCY] : []).filter(x => from.toLowerCase().indexOf('@' + x.domain) >= 0)[0] || {}; }
function isMine_(m) { return from_(m).indexOf(CONFIG.MY_ADDRESS) >= 0; }
/** 複数のGoogleアカウントでログインしていても、正しいアカウントで開くリンク */
function link_(t) { return 'https://mail.google.com/mail/?authuser=' + CONFIG.MY_ADDRESS + '#all/' + t.getId(); }
function getLabel_(name) { return GmailApp.getUserLabelByName(name) || GmailApp.createLabel(name); }
function notify_(report) {
  const words = report.map(x => x.word).filter((w, i, all) => all.indexOf(w) === i);
  GmailApp.sendEmail(CONFIG.MY_ADDRESS, (DEMO ? '【' + DEMO_WORD + '】' : '') + '【案件チェック】' + words.join('、'),
    report.map(x => '■' + x.word + '\n' + x.subject + '\n  ' + x.reason + '\n' + x.url).join('\n\n'));
}
