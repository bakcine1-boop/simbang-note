/**
 * @OnlyCurrentDoc  (이 시트 하나에만 접근하도록 권한을 좁힘)
 */
/**
 * 심방 노트 – 구글 시트 연결용 Apps Script
 * 이 스크립트는 목사님 구글 시트에 붙어서 동작합니다.
 *  - 앱(index.html)을 목사님 계정으로만 열리는 웹 주소로 보여 줍니다.
 *  - 앱에서 적은 내용을 이 시트에 저장하고, 시트에서 고친 내용을 앱으로 보냅니다.
 *  - 매일 아침 "오늘 챙길 일" 메일을 보내고, 원하면 구글 캘린더에 일정을 넣습니다.
 * 교인 정보는 이 시트(목사님 계정)에만 있고 다른 곳으로 보내지 않습니다.
 */

const HEAD = {
  가정: ['가정이름', '속회·구역', '전화', '주소', '결혼기념일', '기도제목', '메모'],
  가족: ['가정이름', '이름', '관계·직분', '생일'],
  일정: ['가정이름', '종류', '내용', '시작일', '끝나는날', '매년'],
  심방기록: ['가정이름', '날짜', '들은이야기', '기도제목', '다음에물어볼것', '확인']
};
const WIDTH = {
  가정: [220, 90, 130, 300, 110, 240, 240],
  가족: [220, 100, 130, 110],
  일정: [220, 110, 300, 110, 110, 60],
  심방기록: [220, 110, 460, 240, 240, 60]
};
const APP_ICON = 'https://bakcine1-boop.github.io/simbang-note/favicon-32.png';
const TYPES = { family: '가족 방문', korea: '한국 방문', travel: '여행·출타', hospital: '병원·수술', birthday: '생일', anniv: '결혼기념일', memorial: '추모일', school: '졸업·입학', move: '이사', etc: '기타' };
const YEARLY = { birthday: 1, anniv: 1, memorial: 1 };
const PHASE = { korea: ['출국', '귀국'], family: ['도착', '떠남'], travel: ['출발', '돌아옴'], hospital: ['입원·시작', '퇴원·마침'], move: ['이사', '이사 마침'] };
const HINT = {
  korea: { start: '출국 전 안부 전화, 여행 기도', end: '귀국 인사 연락', ongoing: '한국에 가 계심' },
  family: { start: '가족이 와 있는 동안 인사드릴 기회', single: '가족이 와 있는 동안 인사드릴 기회', end: '가족 떠난 뒤 안부', ongoing: '가족이 와 있음' },
  travel: { start: '출발 전 안부', end: '돌아온 뒤 안부', ongoing: '출타 중' },
  hospital: { start: '수술·입원 기도, 병문안', single: '수술·검사 기도, 결과 안부', end: '회복 안부 연락', ongoing: '치료 중' },
  birthday: { yearly: '축하 전화·문자' }, anniv: { yearly: '축하 인사' }, memorial: { yearly: '유족 위로 연락' },
  school: { single: '축하 인사', start: '축하 인사' }, move: { start: '이사 심방 일정 잡기', single: '이사 심방 일정 잡기' }
};
const DEFAULT_SETTINGS = { mail: 'smart', hour: 6, cal: false };

/* ---------- 메뉴·웹 주소 ---------- */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('심방 노트')
    .addItem('1. 처음 설정 (한 번만)', 'setup')
    .addItem('2. 앱 주소 보기', 'showAppUrl')
    .addItem('시험 메일 보내기', 'menuTestMail')
    .addToUi();
}
// 시트를 직접 고치면 번호를 올려, 앱이 오래된 내용으로 덮어쓰지 않게 합니다.
function onEdit() { bump_(); }

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('심방 노트')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setFaviconUrl(APP_ICON);
}

/* ---------- 처음 설정 ---------- */
function setup() {
  const ss = ss_();
  let guide = ss.getSheetByName('사용법');
  if (!guide) {
    const first = ss.getSheets()[0];
    if (ss.getSheets().length === 1 && first.getLastRow() === 0 && !HEAD[first.getName()]) { guide = first.setName('사용법'); }
    else guide = ss.insertSheet('사용법', 0);
  }
  guide.clear();
  const lines = [
    ['심방 노트 · 교인 정보 원본'],
    ['이 시트에는 교인 개인정보가 들어갑니다. 공유 설정을 바꾸지 마시고, 다른 사람에게 링크를 보내지 마세요.'],
    [''],
    ['· 앱(웹 주소)에서 적으면 이 시트에 바로 저장됩니다. 이 시트에서 직접 고쳐도 앱에 반영됩니다.'],
    ['· 가족·일정·심방기록 시트의 "가정이름"은 가정 시트의 이름과 띄어쓰기까지 같아야 합니다.'],
    ['· 날짜는 2026-12-20 처럼, 생일·결혼기념일은 1952-03-12 또는 연도를 모르면 03-12 처럼 적습니다.'],
    ['· 종류: ' + Object.keys(TYPES).map(function (k) { return TYPES[k]; }).join(', ')],
    ['· 매년·확인 칸에는 해당되면 O 를 적습니다.'],
    ['· 열 이름(첫 줄)은 바꾸지 마세요. 열을 새로 끼워 넣으면 앱이 지울 수 있습니다.'],
    [''],
    ['메뉴 "심방 노트 > 2. 앱 주소 보기"에서 휴대폰에 넣을 주소를 확인하세요.']
  ];
  guide.getRange(1, 1, lines.length, 1).setValues(lines).setWrap(true).setFontFamily('Noto Sans KR');
  guide.getRange(1, 1).setFontSize(16).setFontWeight('bold');
  guide.getRange(2, 1).setFontColor('#a2552c').setFontWeight('bold');
  guide.setColumnWidth(1, 760);
  Object.keys(HEAD).forEach(function (n) { ensureSheet_(ss, n, true); });
  const st = settings_();
  installTrigger_(st.hour);
  bump_();
  const url = ScriptApp.getService().getUrl();
  const html = HtmlService.createHtmlOutput(
    '<div style="font-family:sans-serif;font-size:14px;line-height:1.6">' +
    '<p><b>시트 준비가 끝났습니다.</b> 아침 메일도 켜 두었습니다(오늘·내일 챙길 일이 있는 날만, 오전 ' + st.hour + '시 무렵).</p>' +
    (url ? '<p>앱 주소: <a target="_blank" href="' + url + '">' + url + '</a></p>' :
      '<p><b>남은 한 단계: 앱 주소 만들기</b><br>1) 메뉴 <b>확장 프로그램 &gt; Apps Script</b><br>2) 오른쪽 위 <b>배포 &gt; 새 배포</b><br>3) 톱니바퀴에서 <b>웹 앱</b> 선택<br>4) 실행: <b>나</b>, 액세스 권한: <b>나만</b><br>5) <b>배포</b> → 나온 주소를 휴대폰에서 열고 "홈 화면에 추가"</p>') +
    '</div>').setWidth(460).setHeight(330);
  SpreadsheetApp.getUi().showModalDialog(html, '심방 노트 처음 설정');
}

function showAppUrl() {
  const url = ScriptApp.getService().getUrl();
  const html = HtmlService.createHtmlOutput('<div style="font-family:sans-serif;font-size:14px;line-height:1.6">' +
    (url ? '<p>이 주소를 휴대폰에서 열고 "홈 화면에 추가"하세요. 목사님 구글 계정으로 로그인해야만 열립니다.</p><p><a target="_blank" href="' + url + '">' + url + '</a></p>'
      : '<p>아직 앱 주소가 없습니다. 확장 프로그램 &gt; Apps Script &gt; 배포 &gt; 새 배포 &gt; 웹 앱 (실행: 나, 액세스: 나만)으로 만들어 주세요.</p>') +
    '</div>').setWidth(460).setHeight(200);
  SpreadsheetApp.getUi().showModalDialog(html, '심방 노트 앱 주소');
}
function menuTestMail() { SpreadsheetApp.getUi().alert(sendBriefing(true)); }

/* ---------- 앱과 주고받기 ---------- */
function getData() {
  const ss = ss_(), tz = ss.getSpreadsheetTimeZone(), out = {};
  Object.keys(HEAD).forEach(function (n) {
    const sh = ensureSheet_(ss, n, false), lr = sh.getLastRow(), lc = Math.max(sh.getLastColumn(), HEAD[n].length);
    if (lr < 2) { out[n] = []; return; }
    const vals = sh.getRange(1, 1, lr, lc).getValues(), head = vals[0].map(function (v) { return String(v).trim(); });
    out[n] = vals.slice(1).map(function (r, i) {
      if (r.every(function (v) { return v === '' || v === null; })) return null;
      const o = { _row: i + 1 }; // 이름 끝에 __ 를 쓰면 앱으로 못 보냄(구글 규칙)
      head.forEach(function (h, j) {
        if (!h) return;
        let v = r[j];
        if (v instanceof Date) v = Utilities.formatDate(v, tz, 'yyyy-MM-dd');
        o[h] = v;
      });
      return o;
    }).filter(Boolean);
  });
  const st = settings_();
  return { rev: rev_(), sheets: out, settings: st, url: ss.getUrl(), id: ss.getId(), email: Session.getEffectiveUser().getEmail(), trigger: hasTrigger_() ? st.hour : null };
}

function saveData(p) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const cur = rev_();
    if (p.baseRev !== null && p.baseRev !== undefined && p.baseRev !== cur) return { conflict: true, rev: cur };
    const ss = ss_();
    Object.keys(HEAD).forEach(function (n) {
      const sh = ensureSheet_(ss, n, false), h = HEAD[n], rows = (p.sheets && p.sheets[n]) || [];
      sh.getRange(1, 1, 1, h.length).setValues([h]);
      const lr = sh.getLastRow();
      if (lr > 1) sh.getRange(2, 1, lr - 1, h.length).clearContent();
      if (rows.length) {
        const data = rows.map(function (r) { return h.map(function (_, i) { return safe_(r[i]); }); });
        const rg = sh.getRange(2, 1, data.length, h.length);
        rg.setNumberFormat('@');
        rg.setValues(data);
      }
    });
    SpreadsheetApp.flush();
    return { ok: true, rev: bump_() };
  } finally { lock.releaseLock(); }
}

function saveSettings(s) {
  const st = {
    mail: ['smart', 'daily', 'off'].indexOf(s.mail) >= 0 ? s.mail : 'smart',
    hour: Math.min(9, Math.max(5, parseInt(s.hour, 10) || 6)),
    cal: !!s.cal
  };
  PropertiesService.getScriptProperties().setProperty('SETTINGS', JSON.stringify(st));
  installTrigger_(st.hour);
  let note = '';
  if (st.cal) { try { note = syncCalendar(); } catch (e) { note = '캘린더 맞추기 실패: ' + e.message; } }
  return { settings: st, trigger: st.hour, note: note };
}

/* ---------- 아침 작업 ---------- */
function morning() {
  const st = settings_();
  if (st.cal) { try { syncCalendar(); } catch (e) { console.error(e); } }
  sendBriefing(false);
}

function sendBriefing(force) {
  const st = settings_();
  if (!force && st.mail === 'off') return '메일 알림이 꺼져 있습니다.';
  const M = model_(), t = today_();
  const todayL = ongoing_(M.ev, t).concat(occ_(M.ev, t, t));
  const tomL = occ_(M.ev, ad_(t, 1), ad_(t, 1));
  const weekL = occ_(M.ev, ad_(t, 2), ad_(t, 7));
  if (!force && st.mail === 'smart' && !todayL.length && !tomL.length) return '오늘·내일 챙길 일이 없어 보내지 않았습니다.';
  const url = ScriptApp.getService().getUrl();
  const item = function (o, showDate) {
    const e = o.e, ph = PHASE[e.type] || ['시작', '마침'];
    const tag = o.kind === 'start' ? TYPES[e.type] + ' · ' + ph[0] : o.kind === 'end' ? TYPES[e.type] + ' · ' + ph[1] : o.kind === 'ongoing' ? TYPES[e.type] + ' · 진행 중' : TYPES[e.type];
    const hint = (HINT[e.type] || {})[o.kind] || '';
    const map = e.h.address ? ' <a href="https://www.google.com/maps/dir/?api=1&destination=' + encodeURIComponent(e.h.address) + '" style="color:#2f5d50">길찾기</a>' : '';
    return '<tr><td style="padding:10px 0;border-bottom:1px solid #eee7da;vertical-align:top">' +
      '<span style="font-size:12px;color:#2f5d50;font-weight:bold">' + esc_(tag) + (showDate ? ' · ' + kd_(o.date) : '') + '</span><br>' +
      '<b style="font-size:16px">' + esc_(short_(e.h.name)) + ' · ' + esc_(e.title) + (o.extra ? ' (' + o.extra + ')' : '') + '</b>' +
      (hint ? '<br><span style="color:#555;font-size:14px">' + esc_(hint) + '</span>' : '') + map + '</td></tr>';
  };
  const sec = function (title, list, showDate) {
    return '<h3 style="font-family:serif;font-size:18px;margin:22px 0 4px">' + title + ' <span style="color:#888;font-size:13px;font-weight:normal">' + list.length + '건</span></h3>' +
      (list.length ? '<table style="width:100%;border-collapse:collapse">' + list.map(function (o) { return item(o, showDate); }).join('') + '</table>' : '<p style="color:#888;font-size:14px;margin:4px 0">없음</p>');
  };
  const asks = M.asks.slice(0, 6);
  const body = '<div style="max-width:560px;margin:0 auto;font-family:-apple-system,\'Apple SD Gothic Neo\',\'Noto Sans KR\',sans-serif;color:#1f2622;line-height:1.5">' +
    '<div style="font-family:serif;color:#6b6f68;letter-spacing:.08em">심방 노트</div>' +
    '<div style="font-family:serif;font-size:24px;font-weight:bold;margin:2px 0 6px">' + kd_(t) + ' 아침 브리핑</div>' +
    sec('오늘 챙길 일', todayL, false) + sec('내일', tomL, false) + sec('이번 주 (모레부터 7일)', weekL, true) +
    (asks.length ? '<h3 style="font-family:serif;font-size:18px;margin:22px 0 4px">다음에 꼭 물어볼 것</h3><ul style="padding-left:18px;margin:4px 0">' +
      asks.map(function (a) { return '<li style="margin:4px 0"><b>' + esc_(short_(a.h.name)) + '</b> · ' + esc_(a.ask) + '</li>'; }).join('') + '</ul>' : '') +
    (url ? '<p style="margin:26px 0 0"><a href="' + url + '" style="display:inline-block;background:#2f5d50;color:#fff;text-decoration:none;padding:12px 18px;border-radius:10px;font-weight:bold">심방 노트 열기</a></p>' : '') +
    '<p style="color:#999;font-size:12px;margin-top:22px">이 메일은 목사님 구글 계정의 심방 노트 시트에서 목사님께만 보내는 것입니다. 알림 설정은 앱의 보관·설정 화면에서 바꿀 수 있습니다.</p></div>';
  const to = Session.getEffectiveUser().getEmail();
  const subject = '[심방 노트] ' + kd_(t) + ' 오늘 ' + todayL.length + '건 · 내일 ' + tomL.length + '건';
  MailApp.sendEmail({ to: to, subject: subject, htmlBody: body, name: '심방 노트' });
  return to + ' 으로 보냈습니다.';
}

function syncCalendar() {
  const st = settings_();
  if (!st.cal) return '캘린더 연동이 꺼져 있습니다.';
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return '다른 작업 중입니다. 잠시 뒤 다시 해 주세요.';
  try {
    const props = PropertiesService.getScriptProperties(), tz = ss_().getSpreadsheetTimeZone();
    let id = props.getProperty('CALID'), cal = id ? CalendarApp.getCalendarById(id) : null;
    if (!cal) {
      cal = CalendarApp.createCalendar('심방 노트', { summary: '심방 노트 앱이 자동으로 채우는 캘린더입니다. 여기서 직접 고친 내용은 다음 날 아침 다시 맞춰집니다.', timeZone: tz });
      props.setProperty('CALID', cal.getId());
    }
    const M = model_(), t = today_(), from = ad_(t, -1), to = ad_(t, 60);
    const want = {};
    M.ev.forEach(function (e) {
      const h = e.h, label = short_(h.name);
      if (!e.yearly && e.end && e.end !== e.start) {
        if (e.start <= to && e.end >= from) {
          const ph = PHASE[e.type] || ['시작', '마침'];
          want['R|' + e.start + '|' + e.end + '|' + label + '|' + e.title] = { title: '[' + TYPES[e.type] + '] ' + label + ' · ' + e.title, s: e.start, e: e.end, loc: h.address,
            desc: ph[0] + ' ' + e.start + ' → ' + ph[1] + ' ' + e.end + '\n' + ((HINT[e.type] || {}).start || '') };
        }
      }
    });
    occ_(M.ev, from, to).forEach(function (o) {
      if (o.kind === 'start' || o.kind === 'end') return; // 기간 일정은 위에서 한 덩어리로 넣음
      const e = o.e, label = short_(e.h.name);
      want['D|' + o.date + '|' + label + '|' + e.title] = { title: '[' + TYPES[e.type] + '] ' + label + ' · ' + e.title + (o.extra ? ' (' + o.extra + ')' : ''), s: o.date, e: o.date, loc: e.h.address,
        desc: (HINT[e.type] || {})[o.kind] || '' };
    });
    const have = cal.getEvents(day_(from, tz), day_(ad_(to, 1), tz));
    let del = 0, add = 0;
    have.forEach(function (ev) {
      const k = ev.getTag('sn');
      if (k && want[k]) { delete want[k]; } else { ev.deleteEvent(); del++; }
    });
    Object.keys(want).forEach(function (k) {
      const w = want[k];
      const ev = w.s === w.e ? cal.createAllDayEvent(w.title, day_(w.s, tz), { location: w.loc || '', description: w.desc })
        : cal.createAllDayEvent(w.title, day_(w.s, tz), day_(ad_(w.e, 1), tz), { location: w.loc || '', description: w.desc });
      ev.setTag('sn', k);
      add++;
    });
    return '캘린더를 맞췄습니다 (새로 넣음 ' + add + '건, 지움 ' + del + '건).';
  } finally { lock.releaseLock(); }
}

/* ---------- 내부 도구 ---------- */
function ss_() {
  // 이 스크립트가 붙어 있는 시트만 씁니다(다른 시트에는 접근하지 않음).
  return SpreadsheetApp.getActiveSpreadsheet();
}
function ensureSheet_(ss, n, style) {
  let sh = ss.getSheetByName(n);
  const isNew = !sh;
  if (!sh) sh = ss.insertSheet(n);
  if (isNew || style) {
    const h = HEAD[n];
    sh.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold').setFontColor('#ffffff').setBackground('#2f5d50').setHorizontalAlignment('center');
    sh.setFrozenRows(1);
    WIDTH[n].forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
    sh.getRange(2, 1, Math.max(sh.getMaxRows() - 1, 1), h.length).setNumberFormat('@').setVerticalAlignment('top');
    const col = function (name) { return h.indexOf(name) + 1; };
    if (n === '일정') {
      sh.getRange(2, col('종류'), sh.getMaxRows() - 1, 1).setDataValidation(SpreadsheetApp.newDataValidation()
        .requireValueInList(Object.keys(TYPES).map(function (k) { return TYPES[k]; }), true).setAllowInvalid(true).build());
      sh.getRange(2, col('매년'), sh.getMaxRows() - 1, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['O'], true).setAllowInvalid(true).build());
    }
    if (n === '심방기록') {
      sh.getRange(2, col('확인'), sh.getMaxRows() - 1, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['O'], true).setAllowInvalid(true).build());
      sh.getRange(2, col('들은이야기'), sh.getMaxRows() - 1, 1).setWrap(true);
    }
  }
  return sh;
}
function safe_(v) {
  if (v === null || v === undefined) return '';
  v = String(v);
  if (/^[=+\-@]/.test(v)) v = '\u200B' + v; // 수식으로 읽히지 않게 (보이지 않는 글자)
  return v.slice(0, 45000);
}
function rev_() { return parseInt(PropertiesService.getScriptProperties().getProperty('REV') || '1', 10); }
function bump_() { const n = rev_() + 1; PropertiesService.getScriptProperties().setProperty('REV', String(n)); return n; }
function settings_() {
  try { const s = JSON.parse(PropertiesService.getScriptProperties().getProperty('SETTINGS') || 'null'); if (s) return s; } catch (e) { }
  return JSON.parse(JSON.stringify(DEFAULT_SETTINGS));
}
function hasTrigger_() { return ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'morning'; }); }
function installTrigger_(hour) {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'morning') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('morning').timeBased().atHour(hour).everyDays(1).inTimezone(ss_().getSpreadsheetTimeZone()).create();
}
function today_() { return Utilities.formatDate(new Date(), ss_().getSpreadsheetTimeZone(), 'yyyy-MM-dd'); }
function ad_(s, n) { const p = s.split('-').map(Number); return new Date(Date.UTC(p[0], p[1] - 1, p[2] + n)).toISOString().slice(0, 10); }
function day_(s, tz) { return Utilities.parseDate(s + ' 12:00', tz, 'yyyy-MM-dd HH:mm'); } // 정오로 잡아 시간대 차이로 날짜가 밀리지 않게
function kd_(s) { const p = s.split('-').map(Number), w = '일월화수목금토'[new Date(Date.UTC(p[0], p[1] - 1, p[2])).getUTCDay()]; return p[1] + '월 ' + p[2] + '일 (' + w + ')'; }
function esc_(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }
function short_(n) { return String(n).replace(/\s*가정\s*$/, '').split('·')[0].trim(); }
function s_(v) { return v == null ? '' : String(v).replace(/^\u200B/, '').trim(); }
function yes_(v) { return /^(o|ㅇ|y|yes|v|✓|✔|true|1|매년|확인|확인함)$/i.test(s_(v)); }
function nd_(v) {
  const s = s_(v); let m;
  if ((m = s.match(/^(\d{4})\s*[-./년]\s*(\d{1,2})\s*[-./월]\s*(\d{1,2})/))) return m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2);
  return '';
}
function md_(v) {
  const s = s_(v); let m;
  if ((m = s.match(/^(\d{4})[-./]\s*(\d{1,2})[-./]\s*(\d{1,2})\.?$/))) return [+m[2], +m[3], +m[1]];
  if ((m = s.match(/^(\d{1,2})[-./](\d{1,2})$/))) return [+m[1], +m[2], null];
  if ((m = s.match(/(?:(\d{4})\s*년\s*)?(\d{1,2})\s*월\s*(\d{1,2})\s*일/))) return [+m[2], +m[3], m[1] ? +m[1] : null];
  return null;
}
function tk_(v) { const s = s_(v); for (const k in TYPES) { if (TYPES[k] === s || k === s || TYPES[k].split('·').indexOf(s) >= 0) return k; } return 'etc'; }
function model_() {
  const d = getData().sheets, H = {}, hs = [], ev = [], asks = [];
  d['가정'].forEach(function (r) { const n = s_(r['가정이름']); if (!n || H[n]) return; H[n] = { name: n, phone: s_(r['전화']), address: s_(r['주소']), wedding: s_(r['결혼기념일']), members: [] }; hs.push(H[n]); });
  d['가족'].forEach(function (r) { const h = H[s_(r['가정이름'])]; if (h && s_(r['이름'])) h.members.push({ name: s_(r['이름']), role: s_(r['관계·직분']), birthday: s_(r['생일']) }); });
  d['일정'].forEach(function (r) {
    const h = H[s_(r['가정이름'])], st = nd_(r['시작일']); if (!h || !st) return;
    const type = tk_(r['종류']); let en = nd_(r['끝나는날']); if (en && en < st) en = '';
    const yearly = yes_(r['매년']) || !!YEARLY[type];
    ev.push({ h: h, type: type, title: s_(r['내용']) || TYPES[type], start: st, end: en, yearly: yearly, md: yearly ? md_(st) : null });
  });
  hs.forEach(function (h) {
    h.members.forEach(function (m) { const md = md_(m.birthday); if (md) ev.push({ h: h, type: 'birthday', title: (short_(h.name).indexOf(m.name) >= 0 ? '' : m.name + ' ') + '생일', md: md, yearly: true }); });
    const w = md_(h.wedding); if (w) ev.push({ h: h, type: 'anniv', title: '결혼기념일', md: w, yearly: true });
  });
  d['심방기록'].forEach(function (r) { const h = H[s_(r['가정이름'])]; if (h && s_(r['다음에물어볼것']) && !yes_(r['확인'])) asks.push({ h: h, date: nd_(r['날짜']), ask: s_(r['다음에물어볼것']) }); });
  asks.sort(function (a, b) { return a.date < b.date ? 1 : -1; });
  return { hs: hs, ev: ev, asks: asks };
}
function occ_(ev, from, to) {
  const res = [], fy = +from.slice(0, 4), ty = +to.slice(0, 4);
  ev.forEach(function (e) {
    if (e.yearly) {
      if (!e.md) return;
      for (let y = fy; y <= ty; y++) {
        let m = e.md[0], d = e.md[1];
        if (m === 2 && d === 29 && !((y % 4 === 0 && y % 100 !== 0) || y % 400 === 0)) d = 28;
        const ds = y + '-' + ('0' + m).slice(-2) + '-' + ('0' + d).slice(-2);
        if (ds >= from && ds <= to) {
          let extra = '';
          if (e.md[2] && y > e.md[2]) { const n = y - e.md[2]; extra = e.type === 'birthday' ? '만 ' + n + '세' : e.type === 'memorial' ? n + '주기' : n + '주년'; }
          res.push({ e: e, date: ds, kind: 'yearly', extra: extra });
        }
      }
    } else {
      const multi = e.end && e.end !== e.start;
      if (e.start >= from && e.start <= to) res.push({ e: e, date: e.start, kind: multi ? 'start' : 'single' });
      if (multi && e.end >= from && e.end <= to) res.push({ e: e, date: e.end, kind: 'end' });
    }
  });
  return res.sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : 0; });
}
function ongoing_(ev, day) {
  return ev.filter(function (e) { return !e.yearly && e.end && e.start < day && e.end > day; }).map(function (e) { return { e: e, date: day, kind: 'ongoing' }; });
}
