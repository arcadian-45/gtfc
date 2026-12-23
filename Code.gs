/**
 * GT FC 기록 웹페이지 (Google Apps Script 웹앱)
 *
 * 이 스크립트는 "GT FC 기록" 구글 시트에 붙어 있어야 합니다.
 * (시트 > 확장 프로그램 > Apps Script 에서 만든 프로젝트)
 *
 * 시트 탭
 *  - 경기: 날짜 | 시간 | 장소 | 상대 | 득점 | 실점 | 세부스코어 | 비고
 *  - 기록: 날짜 | 이름 | 출석 | 골 | 어시 | 비고   (경기 1건당 참석자 1명 = 1행)
 *  - 회원: 등번호 | 이름 | 포지션 | 역할 | 상태 | 비고   (상태: 활동 / 휴면 / 탈퇴, 역할: 운영진 직함)
 *  - 회칙: 구분 | 내용                           (한 줄 = 조항 하나, 구분이 같은 줄끼리 묶어서 표시)
 *  - 설정: 항목 | 값
 *  - 회비납부: 연도 | 이름 | 구분 | 납부 | 비고   (구분: 연납/월납, 납부: 연납은 '완료', 월납은 마지막으로 낸 달 숫자 예: 3)
 *  - 입출금: 날짜 | 구분 | 항목 | 금액 | 잔액 | 이름(비공개) | 비고(비공개)   (통장 거래 1건 = 1행, 날짜순)
 *      구분: 이월(시작 잔액만 적는 줄) / 입금 / 출금
 *
 * 회비 개인정보: 웹페이지는 링크만 있으면 누구나 볼 수 있으므로, 회비납부·입출금 탭은 원본을 보내지 않고
 * 서버에서 인원수·합계로 바꾼 값만 보냅니다(duesSummary_, money_). 이름·개인별 납부 상태·비고는 나가지 않습니다.
 *
 * 화면 디자인: 드라이브 폴더(VIEW_FOLDER_ID)의 최신 'gtfc-view.html' 파일을 씁니다.
 * Claude가 그 폴더에 새 파일만 올리면 재배포 없이 디자인이 바뀝니다(최대 1분 뒤 반영).
 * 파일을 못 읽거나 오류가 나면 이 프로젝트의 Index 파일을 씁니다.
 * 웹페이지 주소 뒤에 ?view=card 를 붙이면 카톡 공유용 대시보드 한 장만, ?view=dues 를 붙이면 회비 메뉴가 바로 열립니다.
 * 회원 탭에 없는 이름(예: 홍길동(용병1))은 용병으로 보고 순위에서 뺍니다.
 */

const TZ = 'Asia/Seoul';
const TAB = { MATCH: '경기', REC: '기록', MEM: '회원', RULE: '회칙', CFG: '설정', DUES: '회비납부', BANK: '입출금' };
const VIEW_FOLDER_ID = '1uRBiAJcviO_N1L4-i5TW1D0jUmOWC279';
const VIEW_FILE = 'gtfc-view.html';

function doGet(e) {
  const view = String((e && e.parameter && e.parameter.view) || '').replace(/[^a-z]/g, '');
  // </script> 깨짐 방지를 위해 < 를 이스케이프
  const payload = JSON.stringify(loadData_()).replace(/</g, '\\u003c');
  let out = null;
  const custom = loadView_();
  if (custom) {
    try {
      const t = HtmlService.createTemplate(custom);
      t.view = view; t.payload = payload;
      out = t.evaluate();
    } catch (err) {
      console.error('화면 파일 오류, Index 파일 사용: ' + err);
    }
  }
  if (!out) {
    const t = HtmlService.createTemplateFromFile('Index');
    t.view = view; t.payload = payload;
    out = t.evaluate();
  }
  return out
    .setTitle('GT FC 기록')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function loadData_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfgRows = readTable_(ss, TAB.CFG);
  const config = {};
  cfgRows.forEach(function (r) { if (r['항목']) config[r['항목']] = r['값'] || ''; });

  const memRows = readTable_(ss, TAB.MEM);
  const dueRows = readTable_(ss, TAB.DUES);

  return {
    config: config,
    members: memRows.map(function (r) {
      return { no: r['등번호'], name: r['이름'], pos: r['포지션'] || '', role: r['역할'] || '', status: r['상태'] || '활동' };
    }).filter(function (m) { return m.name; }),
    matches: readTable_(ss, TAB.MATCH).map(function (r) {
      return {
        date: normDate_(r['날짜']), time: r['시간'], place: r['장소'], opp: r['상대'],
        gf: r['득점'], ga: r['실점'], detail: r['세부스코어'], note: r['비고']
      };
    }).filter(function (m) { return m.date; }),
    records: readTable_(ss, TAB.REC).map(function (r) {
      return {
        date: normDate_(r['날짜']), name: r['이름'],
        att: r['출석'] === '' ? 1 : Number(r['출석']) || 0,
        goal: Number(r['골']) || 0, assist: Number(r['어시']) || 0
      };
    }).filter(function (r) { return r.date && r.name; }),
    rules: readTable_(ss, TAB.RULE).map(function (r) {
      return { sec: r['구분'], text: r['내용'] };
    }).filter(function (r) { return r.text; }),
    duesSummary: duesSummary_(dueRows, memRows),
    money: money_(readTable_(ss, TAB.BANK), memRows.concat(dueRows).map(function (r) { return r['이름']; }), config['통장 기준일']),
    updated: Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm')
  };
}

// 납부 현황을 이름 없이 인원수로만. 올해 행이 없으면 가장 최근 연도. 한 사람은 한 칸에만 셉니다.
// { year, total, yearDone, months: [{ m: 3, n: 5 }, …], unpaid, unset }
function duesSummary_(rows, memRows) {
  const active = {};
  memRows.forEach(function (r) { if (r['이름'] && r['상태'] !== '탈퇴') active[r['이름']] = true; });
  const list = rows.filter(function (r) { return Number(r['연도']) && active[r['이름']]; });
  if (!list.some(function (r) { return r['구분']; })) return null;
  const years = list.map(function (r) { return Number(r['연도']); });
  const now = Number(Utilities.formatDate(new Date(), TZ, 'yyyy'));
  const year = years.indexOf(now) >= 0 ? now : Math.max.apply(null, years);

  const people = {};
  list.forEach(function (r) { if (Number(r['연도']) === year) people[r['이름']] = r; });
  const out = { year: year, total: 0, yearDone: 0, months: [], unpaid: 0, unset: 0 };
  const byMonth = {};
  Object.keys(people).forEach(function (name) {
    const type = people[name]['구분'], paid = people[name]['납부'];
    out.total++;
    if (type.indexOf('연') === 0) {
      if (/^(납부|완료|o|y|✓|\d{4}-\d{1,2}-\d{1,2})/i.test(paid)) out.yearDone++; else out.unpaid++;
    } else if (type.indexOf('월') === 0) {
      const m = Math.min(12, parseInt(paid, 10) || 0);
      if (m > 0) byMonth[m] = (byMonth[m] || 0) + 1; else out.unpaid++;
    } else out.unset++;
  });
  out.months = Object.keys(byMonth).map(Number).sort(function (a, b) { return b - a; })
    .map(function (m) { return { m: m, n: byMonth[m] }; });
  return out;
}

// 통장 내역을 이름 없이 월별로. 입금은 항목별로 묶어 인원·합계만, 출금은 건별로 보냅니다.
// 이름은 시트의 '이름(비공개)' 칸에만 적습니다. 실수로 '항목'에 들어간 회원·입금자 이름은 '회원'으로 바꿉니다.
// { balance, asOf, months: [{ ym, inSum, outSum, ins: [{ label, amt, n, unit }], outs: [{ date, label, amt }] }] }
function money_(rows, names, asOfText) {
  const P_NAME = '이름(비공개)';
  const num = function (s) { return Number(String(s || '').replace(/[^\d.-]/g, '')) || 0; };
  const hide = names.concat(rows.map(function (r) { return r[P_NAME]; }))
    .filter(function (n, i, a) { return n && n.length > 1 && a.indexOf(n) === i; })
    .sort(function (a, b) { return b.length - a.length; });
  const clean = function (s) { return hide.reduce(function (t, n) { return t.split(n).join('회원'); }, String(s || '')).trim(); };

  const list = rows.map(function (r) {
    return { date: normDate_(r['날짜']), kind: r['구분'], label: clean(r['항목']), amt: Math.abs(num(r['금액'])), bal: r['잔액'], who: r[P_NAME] };
  }).filter(function (r) { return r.date; })
    .sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : 0; });
  if (!list.length) return null;

  const withBal = list.filter(function (r) { return r.bal !== '' && r.bal != null; });
  const lastDate = list[list.length - 1].date, asOf = normDate_(asOfText);
  const months = {};
  list.forEach(function (r) {
    if (r.kind !== '입금' && r.kind !== '출금') return;
    const ym = r.date.slice(0, 7);
    const m = months[ym] = months[ym] || { ym: ym, inSum: 0, outSum: 0, ins: [], outs: [] };
    if (r.kind === '출금') {
      m.outSum += r.amt;
      m.outs.push({ date: r.date, label: r.label || '기타 지출', amt: r.amt });
      return;
    }
    const label = r.label || '기타 입금';
    let g = m.ins.filter(function (x) { return x.label === label; })[0];
    if (!g) m.ins.push(g = { label: label, amt: 0, rows: 0, who: {}, noName: false });
    m.inSum += r.amt; g.amt += r.amt; g.rows++;
    if (r.who) g.who[r.who] = true; else g.noName = true;
  });
  return {
    balance: withBal.length ? num(withBal[withBal.length - 1].bal) : null,
    asOf: asOf > lastDate ? asOf : lastDate,
    months: Object.keys(months).sort().map(function (k) {
      const m = months[k];
      m.ins = m.ins.map(function (g) {
        return { label: g.label, amt: g.amt, n: g.noName ? g.rows : Object.keys(g.who).length, unit: g.noName ? '건' : '명' };
      });
      return m;
    })
  };
}

// 드라이브 폴더에서 가장 최근에 올라온 화면 파일 (못 읽으면 빈 문자열). 1분간 캐시.
function loadView_() {
  if (!VIEW_FOLDER_ID) return '';
  const cache = CacheService.getScriptCache();
  const hit = cache.get('view_html');
  if (hit) return hit;
  try {
    const it = DriveApp.getFolderById(VIEW_FOLDER_ID).getFilesByName(VIEW_FILE);
    let best = null;
    while (it.hasNext()) {
      const f = it.next();
      if (!best || f.getDateCreated() > best.getDateCreated()) best = f;
    }
    if (!best) return '';
    const html = best.getBlob().getDataAsString('UTF-8');
    if (html.length < 90000) cache.put('view_html', html, 60);
    return html;
  } catch (err) {
    console.error('화면 파일 읽기 실패: ' + err);
    return '';
  }
}

// 설치 확인용: 실행하면 화면 파일을 읽을 수 있는지 로그에 보여 줍니다. (처음 한 번 권한 허용 필요)
function checkView() {
  CacheService.getScriptCache().remove('view_html');
  const html = loadView_();
  console.log(html ? '화면 파일 확인: ' + html.length + '자' : '화면 파일을 읽지 못했습니다. Index 파일을 사용합니다.');
}

function readTable_(ss, name) {
  const sh = ss.getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) return [];
  const v = sh.getDataRange().getDisplayValues();
  const head = v[0].map(function (s) { return String(s).trim(); });
  return v.slice(1)
    .filter(function (r) { return r.some(function (c) { return String(c).trim() !== ''; }); })
    .map(function (r) {
      const o = {};
      head.forEach(function (h, i) { o[h] = String(r[i] == null ? '' : r[i]).trim(); });
      return o;
    });
}

// "2027-02-06", "2027. 2. 6", "2027/2/6" 등을 "2027-02-06"으로
function normDate_(s) {
  const m = String(s || '').match(/(\d{4})\D+(\d{1,2})\D+(\d{1,2})/);
  if (!m) return '';
  return m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2);
}

/**
 * 처음 한 번만 실행: 탭과 머리글을 만듭니다. (이미 있는 탭은 건드리지 않음)
 * Apps Script 편집기에서 함수 목록의 setup 을 선택하고 실행하세요.
 */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.setSpreadsheetLocale('ko_KR');
  ss.setSpreadsheetTimeZone(TZ);

  const defs = [
    [TAB.MATCH, ['날짜', '시간', '장소', '상대', '득점', '실점', '세부스코어', '비고']],
    [TAB.REC, ['날짜', '이름', '출석', '골', '어시', '비고']],
    [TAB.MEM, ['등번호', '이름', '포지션', '역할', '상태', '비고']],
    [TAB.RULE, ['구분', '내용']],
    [TAB.CFG, ['항목', '값']],
    [TAB.DUES, ['연도', '이름', '구분', '납부', '비고']],
    [TAB.BANK, ['날짜', '구분', '항목', '금액', '잔액', '이름(비공개)', '비고(비공개)']]
  ];
  defs.forEach(function (d) {
    let sh = ss.getSheetByName(d[0]);
    if (sh) return;
    sh = ss.insertSheet(d[0]);
    sh.getRange(1, 1, 1, d[1].length).setValues([d[1]])
      .setFontWeight('bold').setBackground('#13294b').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  });

  ss.getSheetByName(TAB.MATCH).getRange('A2:A').setNumberFormat('yyyy-mm-dd');
  ss.getSheetByName(TAB.REC).getRange('A2:A').setNumberFormat('yyyy-mm-dd');
  ss.getSheetByName(TAB.BANK).getRange('A2:A').setNumberFormat('yyyy-mm-dd');
  ss.getSheetByName(TAB.BANK).getRange('D2:E').setNumberFormat('#,##0');

  const cfg = ss.getSheetByName(TAB.CFG);
  if (cfg.getLastRow() < 2) {
    cfg.getRange(2, 1, 4, 2).setValues([
      ['팀명', 'GT FC'],
      ['소개', '2019년 창단 · 토요일 06:00 수원 월드컵경기장 보조구장'],
      ['공지', ''],
      ['회칙 제목', '2026 GT 회칙']
    ]);
  }

  const mem = ss.getSheetByName(TAB.MEM);
  if (mem.getLastRow() < 2 && ROSTER_.length) {
    const rows = ROSTER_.map(function (m) { return [m[0], m[1], '', ROLES_[m[1]] || '', '활동', '']; });
    mem.getRange(2, 1, rows.length, 6).setValues(rows);
  }

  const rule = ss.getSheetByName(TAB.RULE);
  if (rule.getLastRow() < 2) {
    rule.getRange(2, 1, RULES_.length, 2).setValues(RULES_);
    rule.setColumnWidth(2, 700);
    rule.getRange('B:B').setWrap(true);
  }

  const first = ss.getSheetByName('시트1') || ss.getSheetByName('Sheet1');
  if (first && first.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(first);
}

// 운영진 직함 예: { '홍길동': '회장' }. 실제 명단은 시트 회원 탭에서 관리합니다.
const ROLES_ = {};

// 2026 GT 회칙 (계좌번호는 공개 링크라 넣지 않음). 개정하면 시트의 회칙 탭만 고치면 됩니다.
const RULES_ = [
  ['운영진', '회장의 임기는 2년이며, 1회 연임 가능'],
  ['운영진', '회장은 단독 출마 시 찬반투표에서 과반수 찬성으로 선출하고, 복수 출마 시 투표로 선출'],
  ['운영진', '감독, 코치, 총무 등 운영진은 회장이 선임'],
  ['운영진', '팀 내 의사결정은 운영진 투표로 진행하고, 특별한 사유가 있으면 회장 결정을 따른다'],
  ['운영진', '운영진도 일반 회원과 똑같이 회비를 납부하며, 팀을 위해 봉사하는 마음으로 업무에 임한다'],
  ['회원 모집 및 운영', '총 인원 35명 전후로 운영하며, 무분별한 회원 모집은 지양한다'],
  ['회원 모집 및 운영', '열정과 책임감을 가지고 즐거운 마음으로 운동한다'],
  ['회원 모집 및 운영', '독단적인 개인플레이를 지양하고 패스 위주의 팀플레이를 지향한다'],
  ['회원 모집 및 운영', '일정 수준 이상의 볼 소유 및 패스가 가능해야 한다'],
  ['회원 모집 및 운영', '가입 여부는 운영진이 판단하며, 지인 추천 시 특별한 결격사유가 없으면 운영진 승인 후 가입'],
  ['회원 모집 및 운영', '운영진 지시에 3회 이상 불응하면 회비 정산 후 강제 탈퇴될 수 있다'],
  ['회원 모집 및 운영', '토요일 06:00~09:00 수원 월드컵경기장 보조구장에서 정기 운동'],
  ['회원 모집 및 운영', '조퇴·늦참 시 밴드 투표 댓글에 시간을 남긴다'],
  ['회원 모집 및 운영', '타 회원에게 폭언·비난·질책·과도한 지시, 상대팀과 과도한 언쟁 시 이유 불문 방출 찬반투표 시행 (운영진 포함)'],
  ['회원 모집 및 운영', '과반수 찬성 시 즉시 방출(1스트라이크 아웃), 과반수 미달 시 구두 경고 및 단톡방 사과문 게시'],
  ['회원 모집 및 운영', '동일인이 2회 이상 찬반투표에 회부되면 운영진 전원 미동의 시에만 퇴출 유보'],
  ['휴면 및 탈퇴', '부상 등 납득할 만한 사유(운영진 판단) 없이 2개월 장기 미참석 시 자동 탈퇴'],
  ['휴면 및 탈퇴', '탈퇴 시점 이후 회비는 차액 공제 후 반환'],
  ['휴면 및 탈퇴', '일반 휴면은 불가. 탈퇴 후 재가입은 1회 가능하며 재가입 시 가입비 발생'],
  ['휴면 및 탈퇴', '부상자는 운영진에게 알린 후 휴면 가능하며 기납부 회비는 환불'],
  ['휴면 및 탈퇴', '휴면 중인 회원은 팀 단체복 등 회비로 제공되는 혜택에서 제외'],
  ['휴면 및 탈퇴', '부상·수술로 장기간 휴면 시 위로금 5만원 지급'],
  ['회비', '연회비 또는 분기회비로만 납부 가능'],
  ['회비', '월 회비 2만원 (전 연령), 골키퍼는 절반'],
  ['회비', '연회비로 일시 납부 시 1개월분 감면 (7월 이후 가입 시 감면 없음)'],
  ['회비', '분기회비: 1분기 4만원, 2~4분기 6만원. 각 분기 말일까지 다음 분기 회비 납부'],
  ['회비', '가입비 10만원 (유니폼 포함, 회비 별도)'],
  ['회비', '회비는 운영진 5명이 공동 관리하는 카카오뱅크 모임통장에서 관리 (계좌는 단톡방 공지 참고)'],
  ['포상', '반기 출석왕: 최다 출석 1명 5만원 (운영진 포함, 2명 동률 시 각 5만원, 3명 이상 동률 시 10만원 1/n)'],
  ['포상', '반기 MVP: 회원 투표 최다 득표 1명 5만원 (운영진 제외, 연속 수상 불가)'],
  ['포상', '운동장 예약 1회당 커피쿠폰 1개'],
  ['경기 운영', '1월은 휴식기, 2월~12월 정상 운영'],
  ['경기 운영', '1~4경기는 선착순 엔트리로 감독·코치가 결정, 5·6경기는 자율 포지션'],
  ['경기 운영', '조퇴·늦참은 당일 참석 인원에 따라 경기 수가 제한될 수 있다']
];

// 처음 설치할 때 넣을 회원 명단 [등번호, '이름']. 실제 명단은 시트 회원 탭에서 관리합니다(개인정보라 코드에 두지 않음).
const ROSTER_ = [];
