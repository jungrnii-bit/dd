/**
 * 아이기스랩 1팀 캠페인 시스템 v1.1 (표준 템플릿 v1 연동)
 *
 * 하는 일
 *  1) 기준 고정: 캠페인 폴더 구조, 캠페인 내부 시트 탭, 구글폼 문항을 하나로 통일
 *  2) 캠페인 마스터: 1행 = 1캠페인. 매출·마진·업로드·투입시간의 단일 원본
 *  3) 신규 캠페인 버튼: 폴더(01~08) + 광고주용 시트 + 내부 시트 + 구글폼을 만들고 마스터에 행 추가
 *  4) 집계: 내부 시트 '00. 요약'(비용·업로드·시간) + 광고주용 시트 '00. 캠페인 요약'(조회수·참여율·리드타임)을
 *     읽어 마스터에 반영 → 월별·광고주별 표 갱신
 *
 * 표준 템플릿: '[템플릿] 광고주용_캠페인시트_v1', '[템플릿] 내부용_캠페인시트_v1' (드라이브에 올려 구글시트로 변환 후
 *             설정 탭에 링크 입력)
 *
 * 설치: 기존 1팀 대시보드 구글시트 > 확장 프로그램 > Apps Script 에 이 파일 전체를 붙여넣기.
 *       기존 탭은 건드리지 않고 '캠페인 마스터', '월별 매출', '광고주별 매출', '설정' 탭만 추가합니다.
 */

// ───────────────────────── 이름·구조 정의 ─────────────────────────

const SHEET = {
  MASTER: '캠페인 마스터',
  MONTHLY: '월별 매출',
  CLIENT: '광고주별 매출',
  SETTINGS: '설정',
};

// 마스터 열. auto: 캠페인 시트에서 자동으로 채워지는 열(직접 입력 금지), formula: 수식 열
const MASTER_COLS = [
  { name: '캠페인ID' },
  { name: '광고주' },
  { name: '브랜드' },
  { name: '국가' },
  { name: '유형' },
  { name: '차수' },
  { name: '목표인원' },
  { name: '담당' },
  { name: '진행단계' },
  { name: '포함기준' },
  { name: '시작월' },
  { name: '시작일' },
  { name: '실제종료일' },
  { name: '계약금액(원)' },
  { name: '확정인원', auto: true },
  { name: '크리에이터비용(USD)', auto: true },
  { name: '크리에이터비용(원)', formula: true },
  { name: '마진(원)', formula: true },
  { name: '마진율', formula: true },
  { name: '업로드수', auto: true },
  { name: '투입시간(h)', auto: true },
  { name: 'AI사용시간(h)', auto: true },
  { name: '총조회수(D+7)', auto: true },
  { name: '평균참여율', auto: true },
  { name: '10만+영상', auto: true },
  { name: '리드타임(일)', auto: true },
  { name: '결과보고서 담당' },
  { name: '결과보고서 제출일' },
  { name: '폴더' },
  { name: '광고주시트' },
  { name: '내부시트' },
  { name: '구글폼' },
  { name: '시트ID' },
  { name: '광고주시트ID' },
  { name: '생성일' },
  { name: '마지막 집계', auto: true },
  { name: '메모' },
];

// 캠페인 내부 시트 표준 탭
const CAMP = {
  SUMMARY: '00. 요약',
  FORM: '01. 설문지 응답',
  REMIND: '02. 연락 리마인드',
  CONFIRM: '03. 확정',
  TIME: '04. 시간기록',
};
const CLIENT_SUMMARY = '00. 캠페인 요약'; // 광고주용 시트의 요약 탭

// 공식 8단계 (광고주용 타임라인 1~6단계 + 계약·정산)
const STAGES = ['0. 계약', '1. 섭외·가이드라인', '2. 배송', '3. 제작·검수', '4. 업로드', '5. 종료', '6. 결과보고', '7. 정산'];

// 내부용 템플릿 v1과 같은 열 (요약 수식이 열 위치를 씁니다: 03 확정 H=단가, I=확정, N=업로드, T=정산 / 04 시간기록 D, E)
const CAMP_HEADERS = {
  [CAMP.REMIND]: ['번호', '제품', '닉네임', '틱톡 아이디', '틱톡 주소', '팔로워', '제안 단가($)', '연락 이메일',
    '1차 연락일', '리마인드1', '리마인드2', '상태', '메모'],
  [CAMP.CONFIRM]: ['번호', '차수', '제품', '닉네임', '틱톡 아이디', '틱톡 주소', '팔로워', '확정 단가($)', '확정',
    '연락 이메일', '페이팔', '제품 도착', '마감일', '업로드', '업로드일', '영상 링크', '애드코드', '애드코드 전달',
    '클린본', '정산', '정산일', '담당(국내/VA)', '크리에이터 평가', '메모'],
  [CAMP.TIME]: ['날짜', '단계', '담당', '소요시간(h)', 'AI사용', '내용'],
};
const CONFIRM_CHECKBOXES = ['확정', '제품 도착', '업로드', '애드코드 전달', '클린본', '정산'];
const REMIND_STATUS = ['연락전', '소통중', '금액협상', '샘플승인', '확정', '거절', '무응답'];
const CREATOR_RATING = ['우수', '보통', '주의', '재섭외 불가'];

// '00. 요약' 탭: 마스터가 읽는 값. 라벨로 찾으므로 순서가 바뀌어도 됩니다.
const SUMMARY_ROWS = [
  ['캠페인ID', ''],
  ['확정인원', "=COUNTIF('03. 확정'!I2:I,TRUE)"],
  ['크리에이터비용(USD)', "=SUMIFS('03. 확정'!H2:H,'03. 확정'!I2:I,TRUE)"],
  ['업로드수', "=COUNTIF('03. 확정'!N2:N,TRUE)"],
  ['투입시간(h)', "=SUM('04. 시간기록'!D2:D)"],
  ['AI사용시간(h)', "=SUMIFS('04. 시간기록'!D2:D,'04. 시간기록'!E2:E,TRUE)"],
  ['평균 단가(USD)', "=IFERROR(AVERAGEIFS('03. 확정'!H2:H,'03. 확정'!I2:I,TRUE),\"\")"],
  ['정산완료 인원', "=COUNTIF('03. 확정'!T2:T,TRUE)"],
  ['정산금액(USD)', "=SUMIFS('03. 확정'!H2:H,'03. 확정'!T2:T,TRUE)"],
  ['미정산 인원', '=B5-B9'],
];

// 설정 탭 기본값
const SETTINGS_KV = [
  ['상위폴더ID', '', '캠페인 폴더가 만들어질 드라이브 폴더 (링크를 붙여넣어도 됨)'],
  ['광고주시트템플릿ID', '', "'[템플릿] 광고주용_캠페인시트_v1'을 구글시트로 변환한 파일 링크 (비우면 광고주용 시트는 만들지 않음)"],
  ['캠페인시트템플릿ID', '', "(선택) '[템플릿] 내부용_캠페인시트_v1' 링크. 비우면 같은 구조를 새로 만듦. 폼과 연결되지 않은 시트여야 함"],
  ['폼템플릿ID', '', '(선택) 비우면 표준 구글폼을 새로 만듦'],
  ['환율(원/USD)', 1400, '크리에이터비용(원)·마진 계산에 사용'],
  ['집계 포함기준', '1팀 실적', '월별·광고주별 표에 넣을 포함기준 값'],
  ['집계 제외 단계', '협의중,보류,취소', '이 단계의 캠페인은 매출 표에서 뺌 (쉼표로 구분)'],
  ['표준 리드타임(일)', 35, '섭외 시작 → 결과보고 전달. 이보다 길면 월별 표에서 지연 건수로 셉니다'],
];

const SETTINGS_LISTS = {
  '진행단계': ['협의중'].concat(STAGES, ['완료', '보류', '취소']),
  '캠페인유형': ['A. 리뷰·시딩형', 'B. 챌린지형', 'C. 틱톡샵 어필리에이트형'],
  '차수': ['1차', '2차', '3차', '4차', '5차'],
  '포함기준': ['1팀 실적', '타팀', '지원건', '확인필요'],
  '담당자': ['담당자1', '담당자2', '담당자3'],
  '국가': ['US', 'PH', 'TH', 'VN', 'ID', 'MY', 'SG', 'TW', 'JP', 'SA', 'AE', 'KR', 'GLOBAL'],
  '폴더구조': ['01_계약', '02_가이드라인', '03_광고주제공', '04_영상·검수', '05_애드코드', '06_발송리스트', '07_영수증', '08_결과보고서'],
};
const LIST_FIRST_COL = 5; // E열부터 목록 (A~C: 항목/값/설명, D: 빈 칸)

// ───────────────────────── 메뉴 ─────────────────────────

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('아이기스 시스템')
    .addItem('➕ 신규 캠페인 만들기', 'showCreateDialog')
    .addItem('🔄 집계 새로고침', 'refreshAll')
    .addSeparator()
    .addItem('① 초기 설정 (탭 만들기)', 'setup')
    .addItem('② 표준 캠페인 시트 템플릿 만들기', 'createStandardTemplate')
    .addItem('③ 매일 아침 자동 집계 켜기', 'installDailyTrigger')
    .addToUi();
}

// ───────────────────────── ① 초기 설정 ─────────────────────────

function setup() {
  const ss = SpreadsheetApp.getActive();
  setupSettings_(ss);
  setupMaster_(ss);
  getOrCreateSheet_(ss, SHEET.MONTHLY);
  getOrCreateSheet_(ss, SHEET.CLIENT);
  SpreadsheetApp.getUi().alert(
    '초기 설정 완료',
    "'설정' 탭의 상위폴더ID에 캠페인 폴더를 만들 드라이브 폴더 링크를 붙여넣어 주세요.\n" +
    '담당자·국가·폴더구조 목록도 설정 탭에서 바꿀 수 있습니다.',
    SpreadsheetApp.getUi().ButtonSet.OK);
}

function setupSettings_(ss) {
  const sh = getOrCreateSheet_(ss, SHEET.SETTINGS);
  if (sh.getRange('A1').getValue() === '') {
    sh.getRange(1, 1, 1, 3).setValues([['항목', '값', '설명']]);
    sh.getRange(2, 1, SETTINGS_KV.length, 3).setValues(SETTINGS_KV);
    let c = LIST_FIRST_COL;
    Object.keys(SETTINGS_LISTS).forEach(key => {
      const vals = SETTINGS_LISTS[key];
      sh.getRange(1, c).setValue(key);
      sh.getRange(2, c, vals.length, 1).setValues(vals.map(v => [v]));
      c++;
    });
    sh.getRange(1, 1, 1, c).setFontWeight('bold').setBackground('#f1f3f4');
    sh.setFrozenRows(1);
    sh.setColumnWidth(1, 150); sh.setColumnWidth(2, 260); sh.setColumnWidth(3, 380);
  }
  const rateRow = SETTINGS_KV.findIndex(r => r[0] === '환율(원/USD)') + 2;
  ss.setNamedRange('KRW_PER_USD', sh.getRange(rateRow, 2));
}

function setupMaster_(ss) {
  const sh = getOrCreateSheet_(ss, SHEET.MASTER);
  const n = MASTER_COLS.length;
  if (sh.getRange('A1').getValue() === '') {
    sh.getRange(1, 1, 1, n).setValues([MASTER_COLS.map(c => c.name)]);
  }
  // 수식 열 (헤더 셀에 배열수식 → 행을 추가·정렬해도 깨지지 않음)
  const K = L_('계약금액(원)'), M = L_('크리에이터비용(USD)');
  const usdToKrw = `IF(${M}2:${M}="",0,${M}2:${M}*KRW_PER_USD)`;
  setHeaderFormula_(sh, '크리에이터비용(원)',
    `={"크리에이터비용(원)";ARRAYFORMULA(IF(${M}2:${M}="","",${M}2:${M}*KRW_PER_USD))}`);
  setHeaderFormula_(sh, '마진(원)',
    `={"마진(원)";ARRAYFORMULA(IF(${K}2:${K}="","",${K}2:${K}-${usdToKrw}))}`);
  setHeaderFormula_(sh, '마진율',
    `={"마진율";ARRAYFORMULA(IFERROR(IF(${K}2:${K}="","",(${K}2:${K}-${usdToKrw})/${K}2:${K}),""))}`);

  // 헤더 스타일: 직접 입력 = 흰색 굵게, 자동 = 회색, 수식 = 연파랑
  const header = sh.getRange(1, 1, 1, n);
  header.setFontWeight('bold').setBackground('#ffffff').setWrap(true);
  MASTER_COLS.forEach((c, i) => {
    const cell = sh.getRange(1, i + 1);
    if (c.auto) cell.setBackground('#e8eaed').setNote('자동 집계 열 — 직접 입력하지 마세요 (캠페인 시트에서 가져옴)');
    if (c.formula) cell.setBackground('#e8f0fe').setNote('수식 열 — 직접 입력하지 마세요');
  });
  sh.setFrozenRows(1);
  sh.setFrozenColumns(1);

  // 서식
  const rows = sh.getMaxRows() - 1;
  const fmt = (name, f) => sh.getRange(2, col_(name), rows, 1).setNumberFormat(f);
  fmt('시작월', '@');
  ['시작일', '실제종료일', '결과보고서 제출일', '생성일'].forEach(c => fmt(c, 'yyyy-mm-dd'));
  ['계약금액(원)', '크리에이터비용(원)', '마진(원)'].forEach(c => fmt(c, '#,##0'));
  fmt('크리에이터비용(USD)', '#,##0.00');
  fmt('마진율', '0.0%');
  fmt('마지막 집계', 'yyyy-mm-dd hh:mm');

  // 드롭다운 (목록 밖 값은 경고만 — 과거 데이터 이관을 막지 않도록)
  const settings = ss.getSheetByName(SHEET.SETTINGS);
  const listRange = key => {
    const c = LIST_FIRST_COL + Object.keys(SETTINGS_LISTS).indexOf(key);
    return settings.getRange(2, c, settings.getMaxRows() - 1, 1);
  };
  const dv = key => SpreadsheetApp.newDataValidation()
    .requireValueInRange(listRange(key), true).setAllowInvalid(true).build();
  sh.getRange(2, col_('진행단계'), rows, 1).setDataValidation(dv('진행단계'));
  sh.getRange(2, col_('포함기준'), rows, 1).setDataValidation(dv('포함기준'));
  sh.getRange(2, col_('담당'), rows, 1).setDataValidation(dv('담당자'));
  sh.getRange(2, col_('결과보고서 담당'), rows, 1).setDataValidation(dv('담당자'));
  sh.getRange(2, col_('국가'), rows, 1).setDataValidation(dv('국가'));
  sh.getRange(2, col_('유형'), rows, 1).setDataValidation(dv('캠페인유형'));
  sh.getRange(2, col_('차수'), rows, 1).setDataValidation(dv('차수'));
  ['총조회수(D+7)', '10만+영상'].forEach(c => fmt(c, '#,##0'));
  fmt('평균참여율', '0.0%');

  sh.hideColumns(col_('시트ID'));
  sh.hideColumns(col_('광고주시트ID'));
}

function setHeaderFormula_(sh, name, formula) {
  sh.getRange(1, col_(name)).setFormula(formula);
}

// ───────────────────────── ② 표준 캠페인 시트 ─────────────────────────

function createStandardTemplate() {
  const parent = getParentFolder_();
  const ss = SpreadsheetApp.create('[템플릿] 캠페인 내부 시트');
  DriveApp.getFileById(ss.getId()).moveTo(parent);
  buildCampaignSheet_(ss);
  SpreadsheetApp.getUi().alert(
    '템플릿 생성 완료',
    '상위 폴더에 "[템플릿] 캠페인 내부 시트"를 만들었습니다.\n' +
    '필요하면 열 너비·색 등을 다듬고, 그 링크를 설정 탭 "캠페인시트템플릿ID"에 붙여넣으세요.\n' +
    '(비워두면 매번 같은 표준 시트를 새로 만듭니다.)\n\n' + ss.getUrl(),
    SpreadsheetApp.getUi().ButtonSet.OK);
}

function buildCampaignSheet_(ss) {
  const first = ss.getSheets()[0];
  Object.keys(CAMP_HEADERS).forEach(name => {
    const sh = ss.getSheetByName(name) || ss.insertSheet(name);
    const h = CAMP_HEADERS[name];
    sh.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold').setBackground('#f1f3f4');
    sh.setFrozenRows(1);
  });
  const rows = 500;
  const idx = (tab, h) => CAMP_HEADERS[tab].indexOf(h) + 1;
  const list = vals => SpreadsheetApp.newDataValidation().requireValueInList(vals, true).build();
  const remind = ss.getSheetByName(CAMP.REMIND);
  remind.getRange(2, idx(CAMP.REMIND, '상태'), rows, 1).setDataValidation(list(REMIND_STATUS));
  remind.getRange(2, idx(CAMP.REMIND, '제안 단가($)'), rows, 1).setNumberFormat('#,##0.00');
  const confirm = ss.getSheetByName(CAMP.CONFIRM);
  CONFIRM_CHECKBOXES.forEach(h => confirm.getRange(2, idx(CAMP.CONFIRM, h), rows, 1).insertCheckboxes());
  confirm.getRange(2, idx(CAMP.CONFIRM, '확정 단가($)'), rows, 1).setNumberFormat('#,##0.00');
  confirm.getRange(2, idx(CAMP.CONFIRM, '크리에이터 평가'), rows, 1).setDataValidation(list(CREATOR_RATING));
  confirm.getRange(2, idx(CAMP.CONFIRM, '차수'), rows, 1).setDataValidation(list(SETTINGS_LISTS['차수']));
  ['마감일', '업로드일', '정산일'].forEach(h =>
    confirm.getRange(2, idx(CAMP.CONFIRM, h), rows, 1).setNumberFormat('yyyy-mm-dd'));
  const time = ss.getSheetByName(CAMP.TIME);
  time.getRange(2, 2, rows, 1).setDataValidation(list(STAGES));
  time.getRange(2, 5, rows, 1).insertCheckboxes();
  time.getRange(2, 1, rows, 1).setNumberFormat('yyyy-mm-dd');
  ensureSummary_(ss);
  if (first.getName() !== CAMP.SUMMARY && first.getLastRow() === 0 && ss.getSheets().length > 1) {
    ss.deleteSheet(first); // 기본 '시트1' 제거
  }
}

function ensureSummary_(ss) {
  let sh = ss.getSheetByName(CAMP.SUMMARY);
  if (!sh) sh = ss.insertSheet(CAMP.SUMMARY, 0);
  sh.getRange(1, 1, 1, 2).setValues([['항목', '값']]).setFontWeight('bold').setBackground('#f1f3f4');
  SUMMARY_ROWS.forEach((r, i) => {
    sh.getRange(i + 2, 1).setValue(r[0]);
    if (r[1]) sh.getRange(i + 2, 2).setFormula(r[1]);
  });
  sh.getRange(SUMMARY_ROWS.length + 3, 1)
    .setValue('이 탭은 마스터 시트가 자동으로 읽습니다. 항목 이름을 바꾸지 마세요.')
    .setFontColor('#80868b');
  sh.setColumnWidth(1, 180);
  return sh;
}

// ───────────────────────── ③ 신규 캠페인 ─────────────────────────

function showCreateDialog() {
  const opts = key => getList_(key).map(v => `<option>${esc_(v)}</option>`).join('');
  const now = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM');
  const html = `
<style>
  body{font-family:Arial,sans-serif;font-size:13px;margin:0;padding:4px 8px}
  label{display:block;margin-top:10px;font-weight:bold}
  input,select{width:100%;padding:6px;box-sizing:border-box;margin-top:3px}
  .hint{color:#80868b;font-weight:normal;font-size:12px}
  button{margin-top:16px;padding:8px 16px;background:#1a73e8;color:#fff;border:0;border-radius:4px;cursor:pointer}
  button:disabled{background:#9aa0a6}
  #out{margin-top:12px;line-height:1.6}
  .err{color:#d93025}
</style>
<label>광고주 <span class="hint">(계약 주체, 예: 파마리서치)</span></label><input id="client" required>
<label>브랜드 <span class="hint">(예: 리쥬란)</span></label><input id="brand" required>
<label>브랜드 영문코드 <span class="hint">(캠페인ID에 들어감, 예: REJURAN)</span></label><input id="brandCode" required>
<label>국가</label><select id="country">${opts('국가')}</select>
<label>캠페인 유형</label><select id="type">${opts('캠페인유형')}</select>
<label>차수</label><select id="round">${opts('차수')}</select>
<label>목표 인원</label><input id="target" type="number" placeholder="예: 50">
<label>시작월</label><input id="startMonth" type="month" value="${now}">
<label>담당</label><select id="owner">${opts('담당자')}</select>
<label>진행단계</label><select id="stage">${opts('진행단계')}</select>
<label>포함기준</label><select id="include">${opts('포함기준')}</select>
<label>계약금액(원) <span class="hint">(모르면 비워두고 나중에 마스터에 입력)</span></label><input id="amount" type="number">
<button id="go" onclick="go()">만들기</button>
<div id="out"></div>
<script>
function go(){
  const v = id => document.getElementById(id).value.trim();
  const d = {client:v('client'),brand:v('brand'),brandCode:v('brandCode'),country:v('country'),
    startMonth:v('startMonth'),owner:v('owner'),stage:v('stage'),include:v('include'),amount:v('amount'),
    type:v('type'),round:v('round'),target:v('target')};
  if(!d.client||!d.brand||!d.brandCode){out('광고주·브랜드·영문코드는 필수입니다.',true);return;}
  document.getElementById('go').disabled=true; out('만드는 중… (10~30초)');
  google.script.run.withSuccessHandler(r=>{
    out('<b>'+r.id+'</b> 생성 완료<br><a target="_blank" href="'+r.folderUrl+'">폴더</a> · '+
        (r.clientUrl?'<a target="_blank" href="'+r.clientUrl+'">광고주용 시트</a> · ':'')+
        '<a target="_blank" href="'+r.sheetUrl+'">내부 시트</a> · '+
        '<a target="_blank" href="'+r.formUrl+'">구글폼(응답 링크)</a>');
  }).withFailureHandler(e=>{document.getElementById('go').disabled=false;out(e.message,true);})
    .createCampaign(d);
}
function out(m,err){const o=document.getElementById('out');o.innerHTML=m;o.className=err?'err':'';}
</script>`;
  SpreadsheetApp.getUi().showModalDialog(
    HtmlService.createHtmlOutput(html).setWidth(420).setHeight(780), '신규 캠페인 만들기');
}

function createCampaign(input) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = SpreadsheetApp.getActive();
    const master = ss.getSheetByName(SHEET.MASTER);
    if (!master) throw new Error("먼저 메뉴에서 '① 초기 설정'을 실행해 주세요.");

    const month = String(input.startMonth || '');
    if (!/^\d{4}-\d{2}$/.test(month)) throw new Error('시작월 형식이 올바르지 않습니다 (예: 2027-01).');
    const code = clean_(input.brandCode);
    const country = clean_(input.country);
    if (!code) throw new Error('브랜드 영문코드는 영문·숫자로 입력해 주세요.');

    const round = String(input.round || '').replace(/\D/g, '');
    const id = uniqueId_(master, [month, code, country, round && round !== '1' ? 'R' + round : ''].filter(Boolean).join('-'));
    const title = `${id} ${input.brand}`;

    // 1) 폴더 + 하위폴더
    const folder = getParentFolder_().createFolder(title);
    getList_('폴더구조').forEach(name => folder.createFolder(name));

    // 2) 내부 시트
    let campSs;
    const tplSheetId = parseId_(getSetting_('캠페인시트템플릿ID'));
    if (tplSheetId) {
      const copy = DriveApp.getFileById(tplSheetId).makeCopy(`${title} 내부 시트`, folder);
      campSs = SpreadsheetApp.openById(copy.getId());
      ensureSummary_(campSs);
      applyCheckboxes_(campSs, { [CAMP.CONFIRM]: CONFIRM_CHECKBOXES, [CAMP.TIME]: ['AI사용'] });
    } else {
      campSs = SpreadsheetApp.create(`${title} 내부 시트`);
      DriveApp.getFileById(campSs.getId()).moveTo(folder);
      buildCampaignSheet_(campSs);
    }
    campSs.getSheetByName(CAMP.SUMMARY).getRange(2, 2).setValue(id);

    // 2-1) 광고주용 시트 (템플릿이 있을 때만) → '00. 캠페인 요약'에 기본 정보 채움
    let clientSs = null;
    const tplClientId = parseId_(getSetting_('광고주시트템플릿ID'));
    if (tplClientId) {
      const copy = DriveApp.getFileById(tplClientId).makeCopy(`${title} (광고주용)`, folder);
      clientSs = SpreadsheetApp.openById(copy.getId());
      applyCheckboxes_(clientSs, { '2. 크리에이터 리스트': ['최종 승인'] });
      fillByLabel_(clientSs.getSheetByName(CLIENT_SUMMARY), {
        '캠페인ID': id, '광고주': input.client, '브랜드': input.brand, '국가': input.country,
        '캠페인 유형': input.type, '차수': input.round, '목표 인원': input.target ? Number(input.target) : '',
        '담당': input.owner,
      });
    }

    // 3) 구글폼 → 내부 시트 '01. 설문지 응답'에 연결
    let form;
    const tplFormId = parseId_(getSetting_('폼템플릿ID'));
    if (tplFormId) {
      const copy = DriveApp.getFileById(tplFormId).makeCopy(`${title} 크리에이터 모집`, folder);
      form = FormApp.openById(copy.getId());
    } else {
      form = FormApp.create(`${title} 크리에이터 모집`);
      DriveApp.getFileById(form.getId()).moveTo(folder);
      buildStandardForm_(form);
    }
    form.setTitle(`${input.brand} X AEGIS LAB Paid TikTok Collaboration`);
    form.setDestination(FormApp.DestinationType.SPREADSHEET, campSs.getId());
    renameFormSheet_(campSs.getId());

    // 4) 마스터에 행 추가
    const row = {
      '캠페인ID': id,
      '광고주': input.client,
      '브랜드': input.brand,
      '국가': input.country,
      '유형': input.type,
      '차수': input.round,
      '목표인원': input.target ? Number(input.target) : '',
      '담당': input.owner,
      '진행단계': input.stage,
      '포함기준': input.include,
      '시작월': month,
      '계약금액(원)': input.amount === '' || input.amount == null ? '' : Number(input.amount),
      '폴더': folder.getUrl(),
      '내부시트': campSs.getUrl(),
      '구글폼': form.getPublishedUrl(),
      '시트ID': campSs.getId(),
      '광고주시트': clientSs ? clientSs.getUrl() : '',
      '광고주시트ID': clientSs ? clientSs.getId() : '',
      '생성일': new Date(),
    };
    const r = lastRowInCol_(master, 1) + 1;
    MASTER_COLS.forEach((c, i) => {
      if (c.formula || !(c.name in row)) return;
      master.getRange(r, i + 1).setValue(row[c.name]);
    });

    return { id, folderUrl: folder.getUrl(), sheetUrl: campSs.getUrl(), formUrl: form.getPublishedUrl(),
      clientUrl: clientSs ? clientSs.getUrl() : '' };
  } finally {
    lock.releaseLock();
  }
}

function buildStandardForm_(form) {
  form.setDescription('Thank you for your interest! Please fill out the form below.');
  form.addTextItem().setTitle('Nickname').setRequired(true);
  form.addTextItem().setTitle('TikTok ID (@)').setRequired(true);
  form.addTextItem().setTitle('TikTok profile link').setRequired(true);
  form.addTextItem().setTitle('Followers').setRequired(true)
    .setValidation(FormApp.createTextValidation().requireNumber().build());
  form.addTextItem().setTitle('Rate per video (USD)').setRequired(true)
    .setValidation(FormApp.createTextValidation().requireNumber().build());
  form.addTextItem().setTitle('Country').setRequired(true);
  form.addTextItem().setTitle('Language').setRequired(true);
  form.addParagraphTextItem().setTitle('Availability (when can you upload?)').setRequired(true);
  form.addCheckboxItem().setTitle('Agreement')
    .setChoiceValues(['I agree to the collaboration terms and to my content being used for paid ads (Spark Ads).'])
    .setRequired(true);
}

function renameFormSheet_(ssId) {
  // 폼 연결 직후 생긴 응답 탭을 '01. 설문지 응답'으로 바꾸고 두 번째 위치로
  for (let i = 0; i < 5; i++) {
    SpreadsheetApp.flush();
    const ss = SpreadsheetApp.openById(ssId);
    const sh = ss.getSheets().find(s => s.getFormUrl());
    if (sh) {
      if (!ss.getSheetByName(CAMP.FORM)) sh.setName(CAMP.FORM);
      ss.setActiveSheet(sh);
      ss.moveActiveSheet(2);
      return;
    }
    Utilities.sleep(1500);
  }
}

// ───────────────────────── ④ 집계 ─────────────────────────

function refreshAll() {
  const ss = SpreadsheetApp.getActive();
  const master = ss.getSheetByName(SHEET.MASTER);
  if (!master) throw new Error("먼저 '① 초기 설정'을 실행해 주세요.");
  const last = lastRowInCol_(master, 1);
  const n = MASTER_COLS.length;
  const data = last >= 2 ? master.getRange(2, 1, last - 1, n).getValues() : [];

  const idCol = col_('시트ID') - 1;
  const autoMap = { // 마스터 열 ← 요약 탭 항목
    '확정인원': '확정인원',
    '크리에이터비용(USD)': '크리에이터비용(USD)',
    '업로드수': '업로드수',
    '투입시간(h)': '투입시간(h)',
    'AI사용시간(h)': 'AI사용시간(h)',
  };
  const clientIdCol = col_('광고주시트ID') - 1;
  const clientMap = { // 마스터 열 ← 광고주용 '00. 캠페인 요약' 항목
    '총조회수(D+7)': '총 조회수(D+7)',
    '평균참여율': '평균 참여율',
    '10만+영상': '10만+ 영상 수',
    '리드타임(일)': '리드타임(일)',
  };
  const stampCol = col_('마지막 집계') - 1;
  let ok = 0, fail = 0;

  data.forEach(row => {
    const sheetId = String(row[idCol] || '').trim();
    if (!sheetId) return; // 과거 캠페인(직접 입력) → 그대로 둠
    try {
      const sum = SpreadsheetApp.openById(sheetId).getSheetByName(CAMP.SUMMARY);
      if (!sum) throw new Error("'00. 요약' 탭 없음");
      const kv = readKv_(sum);
      Object.keys(autoMap).forEach(mc => { row[col_(mc) - 1] = toNum_(kv[autoMap[mc]]); });
      const clientId = String(row[clientIdCol] || '').trim();
      if (clientId) {
        const cs = SpreadsheetApp.openById(clientId).getSheetByName(CLIENT_SUMMARY);
        if (!cs) throw new Error("광고주용 시트에 '00. 캠페인 요약' 탭 없음");
        const ckv = readKv_(cs);
        Object.keys(clientMap).forEach(mc => {
          const v = ckv[clientMap[mc]];
          row[col_(mc) - 1] = v === '' || v == null ? '' : toNum_(v);
        });
      }
      row[stampCol] = new Date();
      ok++;
    } catch (e) {
      row[stampCol] = '집계 실패: ' + e.message;
      fail++;
    }
  });

  // 자동 열만 다시 씀 (직접 입력 열은 건드리지 않음)
  if (data.length) {
    MASTER_COLS.forEach((c, i) => {
      if (!c.auto) return;
      master.getRange(2, i + 1, data.length, 1).setValues(data.map(r => [r[i]]));
    });
  }

  const rate = toNum_(getSetting_('환율(원/USD)')) || 0;
  const include = String(getSetting_('집계 포함기준') || '1팀 실적');
  const exclude = String(getSetting_('집계 제외 단계') || '').split(',').map(s => s.trim()).filter(Boolean);
  const standardLead = toNum_(getSetting_('표준 리드타임(일)')) || 35;
  const tables = buildTables_(data, { rate, include, exclude, standardLead });
  writeTables_(ss, tables, { include, exclude, standardLead });

  if (!isTrigger_()) {
    ss.toast(`캠페인 시트 ${ok}건 집계${fail ? `, 실패 ${fail}건 (마지막 집계 열 확인)` : ''}`, '집계 완료', 6);
  }
}

/** 순수 계산: 마스터 행 → 월별·광고주별 표 (테스트 가능하도록 분리) */
function buildTables_(data, opts) {
  const ix = name => col_(name) - 1;
  const rows = data
    .filter(r => String(r[ix('캠페인ID')]).trim() !== '')
    .filter(r => String(r[ix('포함기준')]).trim() === opts.include)
    .filter(r => opts.exclude.indexOf(String(r[ix('진행단계')]).trim()) < 0)
    .map(r => {
      const revenue = toNum_(r[ix('계약금액(원)')]);
      const costKrw = toNum_(r[ix('크리에이터비용(USD)')]) * opts.rate;
      return {
        month: monthKey_(r[ix('시작월')]),
        client: String(r[ix('광고주')]).trim() || '(미입력)',
        revenue, costKrw, margin: revenue - costKrw,
        uploads: toNum_(r[ix('업로드수')]),
        hours: toNum_(r[ix('투입시간(h)')]),
        aiHours: toNum_(r[ix('AI사용시간(h)')]),
        views: toNum_(r[ix('총조회수(D+7)')]),
        late: toNum_(r[ix('리드타임(일)')]) > (opts.standardLead || 35) ? 1 : 0,
      };
    });

  const group = (key) => rows.reduce((m, r) => {
    const k = r[key];
    m[k] = m[k] || { n: 0, revenue: 0, costKrw: 0, margin: 0, uploads: 0, hours: 0, aiHours: 0, views: 0, late: 0, months: [] };
    const g = m[k];
    g.n++; g.revenue += r.revenue; g.costKrw += r.costKrw; g.margin += r.margin;
    g.uploads += r.uploads; g.hours += r.hours; g.aiHours += r.aiHours; g.views += r.views; g.late += r.late;
    g.months.push(r.month);
    return m;
  }, {});

  const byMonth = group('month');
  const monthly = Object.keys(byMonth).sort().map(k => {
    const g = byMonth[k];
    return [k, g.n, g.revenue, g.costKrw, g.margin, g.revenue ? g.margin / g.revenue : '',
      g.uploads, g.views, g.views ? g.revenue / g.views : '', g.late, g.hours, g.n ? g.hours / g.n : ''];
  });
  const tot = rows.reduce((t, r) => {
    t.n++; t.revenue += r.revenue; t.costKrw += r.costKrw; t.margin += r.margin;
    t.uploads += r.uploads; t.hours += r.hours; t.views += r.views; t.late += r.late; return t;
  }, { n: 0, revenue: 0, costKrw: 0, margin: 0, uploads: 0, hours: 0, views: 0, late: 0 });
  const monthlyTotal = ['합계', tot.n, tot.revenue, tot.costKrw, tot.margin,
    tot.revenue ? tot.margin / tot.revenue : '', tot.uploads, tot.views, tot.views ? tot.revenue / tot.views : '',
    tot.late, tot.hours, tot.n ? tot.hours / tot.n : ''];

  const byClient = group('client');
  const clients = Object.keys(byClient).map(k => {
    const g = byClient[k];
    const ms = g.months.filter(Boolean).sort();
    return [k, g.n, g.revenue, g.margin, g.views, tot.revenue ? g.revenue / tot.revenue : '',
      ms[0] || '', ms[ms.length - 1] || '', g.n >= 2 ? '반복' : ''];
  }).sort((a, b) => b[2] - a[2] || b[1] - a[1]);

  const repeat = clients.filter(c => c[8] === '반복');
  const repeatRevenue = repeat.reduce((s, c) => s + c[2], 0);
  const repeatCount = repeat.reduce((s, c) => s + c[1], 0);
  const clientSummary = {
    clients: clients.length,
    repeatClients: repeat.length,
    repeatCampaigns: repeatCount,
    repeatCampaignShare: tot.n ? repeatCount / tot.n : 0,
    repeatRevenueShare: tot.revenue ? repeatRevenue / tot.revenue : 0,
  };

  return { monthly, monthlyTotal, clients, clientSummary };
}

function writeTables_(ss, t, opts) {
  const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
  const note = `기준: 포함기준 = ${opts.include} · 제외 단계 = ${opts.exclude.join(', ') || '없음'} · 갱신 ${stamp}`;

  const m = getOrCreateSheet_(ss, SHEET.MONTHLY);
  m.clear();
  m.getRange(1, 1).setValue(note).setFontColor('#80868b');
  const mh = ['월', '캠페인 수', '매출(원)', '크리에이터비용(원)', '마진(원)', '마진율', '업로드 수', '총 조회수(D+7)',
    'CPV(원/조회)', `지연(리드타임>${opts.standardLead || 35}일)`, '투입시간(h)', '캠페인당 투입시간(h)'];
  m.getRange(2, 1, 1, mh.length).setValues([mh]).setFontWeight('bold').setBackground('#f1f3f4');
  const mBody = t.monthly.concat([t.monthlyTotal]);
  m.getRange(3, 1, mBody.length, mh.length).setValues(mBody);
  m.getRange(3, 1, mBody.length, 1).setNumberFormat('@');
  m.getRange(3, 3, mBody.length, 3).setNumberFormat('#,##0');
  m.getRange(3, 6, mBody.length, 1).setNumberFormat('0.0%');
  m.getRange(3, 8, mBody.length, 1).setNumberFormat('#,##0');
  m.getRange(3, 9, mBody.length, 1).setNumberFormat('#,##0.0');
  m.getRange(3, 11, mBody.length, 2).setNumberFormat('0.0');
  m.getRange(2 + mBody.length, 1, 1, mh.length).setFontWeight('bold').setBorder(true, null, null, null, null, null);
  m.setFrozenRows(2);

  const c = getOrCreateSheet_(ss, SHEET.CLIENT);
  c.clear();
  c.getRange(1, 1).setValue(note).setFontColor('#80868b');
  const s = t.clientSummary;
  c.getRange(2, 1, 1, 2).setValues([[
    `광고주 ${s.clients}곳 · 2건 이상 맡긴 광고주 ${s.repeatClients}곳`,
    `반복 광고주 비중: 캠페인 ${(s.repeatCampaignShare * 100).toFixed(0)}% · 매출 ${(s.repeatRevenueShare * 100).toFixed(0)}%`,
  ]]).setFontWeight('bold');
  const ch = ['광고주', '캠페인 수', '매출(원)', '마진(원)', '총 조회수(D+7)', '매출 비중', '첫 캠페인월', '최근 캠페인월', '반복'];
  c.getRange(4, 1, 1, ch.length).setValues([ch]).setFontWeight('bold').setBackground('#f1f3f4');
  if (t.clients.length) {
    c.getRange(5, 1, t.clients.length, ch.length).setValues(t.clients);
    c.getRange(5, 3, t.clients.length, 3).setNumberFormat('#,##0');
    c.getRange(5, 6, t.clients.length, 1).setNumberFormat('0.0%');
    c.getRange(5, 7, t.clients.length, 2).setNumberFormat('@');
  }
  c.setFrozenRows(4);
}

function installDailyTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'refreshAll')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('refreshAll').timeBased().everyDays(1).atHour(7).create();
  SpreadsheetApp.getUi().alert('매일 오전 7시쯤 자동 집계가 돌도록 설정했습니다.');
}

// ───────────────────────── 도우미 ─────────────────────────

/** 템플릿(엑셀 변환본)의 TRUE/FALSE 칸을 체크박스로: 탭별 헤더 이름 기준 */
function applyCheckboxes_(ss, spec) {
  Object.keys(spec).forEach(tab => {
    const sh = ss.getSheetByName(tab);
    if (!sh) return;
    const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(h => String(h).trim());
    spec[tab].forEach(h => {
      const c = headers.indexOf(h) + 1;
      if (c > 0) sh.getRange(2, c, Math.max(sh.getMaxRows() - 1, 1), 1).insertCheckboxes();
    });
  });
}

/** A열 라벨 → B열 값 */
function readKv_(sh) {
  const kv = {};
  sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), 2).getValues().forEach(([k, v]) => { kv[String(k).trim()] = v; });
  return kv;
}

/** A열 라벨을 찾아 B열에 값 채우기 (라벨이 없으면 건너뜀) */
function fillByLabel_(sh, values) {
  if (!sh) return;
  const labels = sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), 1).getValues().map(r => String(r[0]).trim());
  Object.keys(values).forEach(k => {
    const i = labels.indexOf(k);
    if (i >= 0 && values[k] !== '' && values[k] != null) sh.getRange(i + 1, 2).setValue(values[k]);
  });
}

function col_(name) {
  const i = MASTER_COLS.findIndex(c => c.name === name);
  if (i < 0) throw new Error('마스터 열 없음: ' + name);
  return i + 1;
}

function L_(name) { return colLetter_(col_(name)); }

function colLetter_(n) {
  let s = '';
  while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
  return s;
}

function getOrCreateSheet_(ss, name) {
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function getSetting_(key) {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET.SETTINGS);
  if (!sh) return '';
  const vals = sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), 2).getValues();
  const hit = vals.find(r => String(r[0]).trim() === key);
  return hit ? hit[1] : '';
}

function getList_(key) {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET.SETTINGS);
  if (!sh) return SETTINGS_LISTS[key] || [];
  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  const c = headers.indexOf(key) + 1;
  if (c < 1) return SETTINGS_LISTS[key] || [];
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, c, last - 1, 1).getValues().map(r => String(r[0]).trim()).filter(Boolean);
}

function getParentFolder_() {
  const id = parseId_(getSetting_('상위폴더ID'));
  if (!id) throw new Error("'설정' 탭의 상위폴더ID에 드라이브 폴더 링크를 먼저 넣어 주세요.");
  return DriveApp.getFolderById(id);
}

/** 드라이브 링크든 ID든 받아서 ID만 꺼냄 */
function parseId_(v) {
  const s = String(v || '').trim();
  if (!s) return '';
  const m = s.match(/\/(?:d|folders)\/([-\w]{20,})/) || s.match(/[?&]id=([-\w]{20,})/) || s.match(/^([-\w]{20,})$/);
  return m ? m[1] : '';
}

function uniqueId_(master, base) {
  const last = lastRowInCol_(master, 1);
  const ids = last >= 2 ? master.getRange(2, 1, last - 1, 1).getValues().map(r => String(r[0])) : [];
  let id = base, k = 2;
  while (ids.indexOf(id) >= 0) id = `${base}-${k++}`;
  return id;
}

/** A열 기준 마지막 데이터 행 (배열수식 열 때문에 getLastRow를 쓰지 않음) */
function lastRowInCol_(sh, col) {
  const vals = sh.getRange(1, col, sh.getMaxRows(), 1).getValues();
  for (let i = vals.length - 1; i >= 0; i--) if (String(vals[i][0]).trim() !== '') return i + 1;
  return 0;
}

/** '1,200,000원', '$350' 같은 값도 숫자로 */
function toNum_(v) {
  if (typeof v === 'number') return isFinite(v) ? v : 0;
  const s = String(v == null ? '' : v).replace(/[^0-9.\-]/g, '');
  const n = parseFloat(s);
  return isFinite(n) ? n : 0;
}

/** '2027-01' / Date / '2027.1' → 'yyyy-MM' */
function monthKey_(v) {
  if (Object.prototype.toString.call(v) === '[object Date]') return `${v.getFullYear()}-${String(v.getMonth() + 1).padStart(2, '0')}`;
  const m = String(v || '').match(/(\d{4})\D*(\d{1,2})/);
  return m ? `${m[1]}-${m[2].padStart(2, '0')}` : '(월 미입력)';
}

function clean_(v) { return String(v || '').toUpperCase().replace(/[^A-Z0-9]/g, ''); }

function esc_(s) {
  return String(s).replace(/[&<>"']/g, ch => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[ch]));
}

function isTrigger_() {
  try { SpreadsheetApp.getUi(); return false; } catch (e) { return true; }
}
