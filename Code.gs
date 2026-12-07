var APP_CFG = {
  PROP_KEY: 'WEEKLY_GUIDE_CONFIG_V4',
  JUDGE_MARK: 'HSTACK(IF(rsn',
  JUDGE_DESC: '시수 판정',
  SHORTAGE_REASON: '시간표배정불가(칸부족)',
  OPEN_FN: 'openTimetableSidebar',
  OPEN_TITLE: '시간표 도구 열기',
  BTN_W: 300,
  BTN_H: 42,
  BTN_MARK: 'wg-btn-v2',
  COL_W_CELL: 52,
  COL_W_GAP: 32,
  COL_W_NOTE: 40,
  DAYS: ['월', '화', '수', '목', '금'],
  DEFAULT_PERIODS: [6, 6, 5, 6, 6],
  COLORS: {
    PE_RED: '#cc0000',
    PE_BLUE: '#1155cc',
    PE_PINK_BG: '#f4cccc',
    PE_SKY_BG: '#cfe2f3',
    NO_CLASS_BG: '#e0e0e0',
    MATCH_BLUE: '#0b5394',
    MISMATCH_RED: '#cc0000',
    DONGARI_PURPLE: '#5e35b1',
    DEFAULT: '#000000'
  }
};

var SUBJECT_COLOR_PRESETS = {
  '영어': '#e67c00',
  '과학': '#1155cc',
  '도덕': '#0b8043',
  '보건': '#274e13',
  '체육(보)': '#274e13',
  '음악': '#ad1457',
  '미술': '#8d4004',
  '실과': '#283593',
  '자율(연)': '#00838f',
  '동아리(방)': '#5e35b1',
  '동아리(우)': '#5e35b1',
  '즐생': '#00796b',
  '체육': '#000000'
};

var UNIQUE_COLOR_PALETTE = [
  '#e67c00', '#1155cc', '#0b8043', '#ad1457', '#8d4004',
  '#283593', '#00838f', '#5e35b1', '#274e13', '#c62828',
  '#00695c', '#4527a0', '#6a1b9a', '#1565c0'
];

var HWPX_CFG = {
  VERSION: '2026-11-17.1',
  TEMPLATE_SHEET: '_hwpx양식',
  CACHE_SHEET: '_hwpx저장',
  CHUNK: 40000,
  JUDGE_MARK: 'HSTACK(IF(rsn',
  MIN_FONT: 700
};

function onOpen() {
  try {
    SpreadsheetApp.getUi()
      .createMenu('📅 주간학습안내 도구')
      .addItem('🎛️ 시간표 도구 사이드바 열기', 'openTimetableSidebar')
      .addItem('📘 설치 안내·설명서 시트 만들기', 'buildManualCoverSheet')
      .addSeparator()
      .addItem('전담시간표 임의 배치', 'autoAssignSpecialistTimetable')
      .addItem('학급시간표 임의 배치 (전체 반)', 'autoAssignClassTimetable')
      .addItem('다음주 추가', 'addNextWeekTab')
      .addItem('주간학습안내 hwpx파일 작성', 'makeWeeklyHwpx')
      .addSeparator()
      .addItem('시수 판정 칸 자동 보호 실행', 'setupTrigger')
      .addItem('수업 없는 칸 연회색 칠하기', 'applyNoClassBackgroundsHere')
      .addItem('시간표 열 너비 맞추기 (현재 탭)', 'applyTimetableColumnWidthsHere')
      .addSeparator()
      .addItem('시트 버튼 새 디자인으로 바꾸기', 'refreshSheetButtons')
      .addItem('hwpx 양식 다시 등록하기', 'resetHwpxTemplateFromMenu')
      .addSeparator()
      .addItem('🔄 프로그램 업데이트 확인', 'upCheckAndUpdate')
      .addSeparator()
      .addItem('ⓘ 프로그램 개발자 : 교사 백천재', 'showAboutInfo')
      .addToUi();
    upWarnLeftoverFiles_();
  } catch (e) {}

  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheets = ss.getSheets();
    if (sheets.length === 1 && sheets[0].getLastRow() === 0 && sheets[0].getLastColumn() === 0) {
      buildManualCoverSheet();
    }
  } catch (e2) {}
}

function openInstallSidebar() {
  try {
    CacheService.getUserCache().put('TT_FORCE_OPEN_TAB', 'setup', 60);
  } catch (e) {}
  openTimetableSidebar();
}

function buildManualCoverSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var targetName = '사용설명서(설치)';
  var sh = ss.getSheetByName(targetName);

  if (!sh) {
    var s1 = ss.getSheetByName('시트1');
    if (s1 && ttHeaderRow_(s1) < 0) {
      sh = s1;
      sh.setName(targetName);
    } else {
      var active = ss.getActiveSheet();
      if (active && active.getLastRow() === 0 && active.getLastColumn() === 0) {
        sh = active;
        sh.setName(targetName);
      } else {
        sh = ss.insertSheet(targetName, 0);
      }
    }
  }

  sh.clear();
  try { sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).breakApart(); } catch (eBreak) {}
  sh.setHiddenGridlines(true);
  sh.getImages().forEach(function (img) {
    try { img.remove(); } catch (e) {}
  });

  var sections = mnManualSections_();
  var bodyRowCount = 0;
  sections.forEach(function (sec) { bodyRowCount += 2 + sec.rows.length; });
  var needRows = 8 + bodyRowCount + 6;
  if (sh.getMaxRows() < needRows) sh.insertRowsAfter(sh.getMaxRows(), needRows - sh.getMaxRows());
  if (sh.getMaxColumns() < 6) sh.insertColumnsAfter(sh.getMaxColumns(), 6 - sh.getMaxColumns());

  var W_B = 150, W_C = 200, W_D = 640;
  sh.setColumnWidth(1, 24);
  sh.setColumnWidth(2, W_B);
  sh.setColumnWidth(3, W_C);
  sh.setColumnWidth(4, W_D);
  sh.setColumnWidth(5, 24);

  var NAVY = '#1f3b63';

  sh.setRowHeight(1, 12);
  sh.getRange(2, 2, 1, 3).merge()
    .setValue('📅 주간학습안내 자동화 프로그램 — 설치 및 사용 설명서')
    .setFontSize(15).setFontWeight('bold')
    .setBackground(NAVY).setFontColor('#ffffff')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');
  sh.setRowHeight(2, 44);

  sh.getRange(3, 2, 2, 1).merge()
    .setBackground('#e8f0fe')
    .setHorizontalAlignment('center').setVerticalAlignment('middle')
    .setBorder(true, true, true, false, false, false, '#8ab4f8', SpreadsheetApp.BorderStyle.SOLID);

  sh.getRange(3, 3, 2, 2).merge()
    .setValue('◀ 왼쪽 [설치하기] 버튼을 누르면 오른쪽에 설정 창이 열립니다.\n' +
              '처음 누를 때는 권한 승인 창이 한 번 뜹니다(아래 ① 참고). 승인한 뒤 버튼을 한 번 더 눌러 주세요.')
    .setFontSize(10.5).setFontWeight('bold').setFontColor(NAVY)
    .setBackground('#e8f0fe').setWrap(true)
    .setHorizontalAlignment('left').setVerticalAlignment('middle')
    .setBorder(true, false, true, true, false, false, '#8ab4f8', SpreadsheetApp.BorderStyle.SOLID);
  sh.setRowHeight(3, 28);
  sh.setRowHeight(4, 28);

  if (!sbPlaceInstallButton_(sh)) {
    sh.getRange(3, 2).setValue('▶ 메뉴 [📅 주간학습안내 도구]에서 열기').setFontWeight('bold').setFontColor('#0b5394').setWrap(true);
  }

  sh.setRowHeight(5, 12);

  sh.getRange(6, 2, 1, 3).setValues([['무엇을', '버튼 · 위치', '어떻게']])
    .setFontSize(11).setFontWeight('bold')
    .setBackground('#f1f3f4').setFontColor('#202124')
    .setHorizontalAlignment('center').setVerticalAlignment('middle')
    .setBorder(true, true, true, true, true, true, '#9aa0a6', SpreadsheetApp.BorderStyle.SOLID);
  sh.setRowHeight(6, 30);

  var capB = Math.floor((W_B - 16) / 14.5);
  var capC = Math.floor((W_C - 16) / 13.6);
  var capD = Math.floor((W_D - 16) / 13.6);
  var capCD = Math.floor((W_C + W_D - 16) / 13.6);
  var curRow = 7;

  sections.forEach(function (sec) {
    sh.setRowHeight(curRow, 10);
    curRow++;

    sh.getRange(curRow, 2, 1, 3).merge()
      .setValue(sec.title)
      .setFontSize(11.5).setFontWeight('bold')
      .setBackground('#dfe8f5').setFontColor(NAVY)
      .setHorizontalAlignment('left').setVerticalAlignment('middle')
      .setBorder(true, true, true, true, false, false, '#9aa0a6', SpreadsheetApp.BorderStyle.SOLID);
    sh.setRowHeight(curRow, 30);
    curRow++;

    sec.rows.forEach(function (rData) {
      var wide = !rData[1];
      var rng = sh.getRange(curRow, 2, 1, 3);
      rng.setFontSize(10).setVerticalAlignment('middle').setWrap(true)
        .setBorder(true, true, true, true, true, true, '#bdc1c6', SpreadsheetApp.BorderStyle.SOLID);

      sh.getRange(curRow, 2).setValue(rData[0])
        .setFontWeight('bold').setBackground('#f8f9fa').setFontColor(NAVY).setHorizontalAlignment('center');

      var lines;
      if (wide) {
        sh.getRange(curRow, 3, 1, 2).merge().setValue(rData[2])
          .setBackground('#ffffff').setFontColor('#3c4043').setHorizontalAlignment('left');
        lines = Math.max(hwpxCountLines_(rData[0], capB), hwpxCountLines_(rData[2], capCD));
      } else {
        sh.getRange(curRow, 3).setValue(rData[1])
          .setFontWeight('bold').setBackground('#ffffff').setFontColor('#202124').setHorizontalAlignment('center');
        sh.getRange(curRow, 4).setValue(rData[2])
          .setBackground('#ffffff').setFontColor('#3c4043').setHorizontalAlignment('left');
        lines = Math.max(hwpxCountLines_(rData[0], capB), hwpxCountLines_(rData[1], capC), hwpxCountLines_(rData[2], capD));
      }
      sh.setRowHeight(curRow, Math.max(30, lines * 18 + 12));
      curRow++;
    });
  });

  sh.setRowHeight(curRow, 12);
  curRow++;

  sh.getRange(curRow, 2, 1, 3).merge()
    .setValue('주간학습안내 프로그램 개발자 : 교사 백천재')
    .setFontSize(11).setFontWeight('bold')
    .setBackground('#e8eef5').setFontColor(NAVY)
    .setHorizontalAlignment('center').setVerticalAlignment('middle')
    .setBorder(true, true, false, true, false, false, '#9aa0a6', SpreadsheetApp.BorderStyle.SOLID);
  sh.setRowHeight(curRow, 28);
  curRow++;

  sh.getRange(curRow, 2, 1, 3).merge()
    .setValue('Copyright © 2026 교사 백천재  |  학교 교육활동을 위해 사본을 만들어 자유롭게 쓸 수 있습니다. 재배포와 상업적 이용은 금합니다.')
    .setFontSize(9.5).setFontColor('#5f6368')
    .setBackground('#f8f9fa')
    .setHorizontalAlignment('center').setVerticalAlignment('middle')
    .setBorder(false, true, true, true, false, false, '#9aa0a6', SpreadsheetApp.BorderStyle.SOLID);
  sh.setRowHeight(curRow, 26);

  sh.setFrozenRows(0);
  ss.setActiveSheet(sh);
  sh.setActiveSelection('A1');
  SpreadsheetApp.flush();

  try {
    ss.toast('[설치하기] 버튼이 안 보이면 새로고침(F5)을 한 번 해 주세요.', '사용설명서를 만들었습니다', 10);
  } catch (eToast) {}
}

function mnManualSections_() {
  return [
    {
      title: '① 시작 전 준비 — 선생님마다 처음 한 번',
      rows: [
        ['사본 만들기', '[파일] → [사본 만들기]',
          '• 받은 파일을 그대로 쓰지 말고 [파일] → [사본 만들기]로 내 드라이브에 복사해서 씁니다.\n' +
          '• 복사한 파일을 같은 학년 선생님들에게 "편집자"로 공유하면 한 파일에서 함께 작업할 수 있습니다.'],
        ['권한 승인', '버튼을 처음 누를 때',
          '• 버튼이나 메뉴를 처음 누르면 "승인 필요" 창이 뜹니다. [확인] → 내 계정 선택 → "Google에서 확인하지 않은 앱" 화면에서 [고급] → [(파일 이름)(으)로 이동] → [허용]을 누릅니다.\n' +
          '• 승인은 선생님마다 한 번만 하면 됩니다. 승인한 뒤에는 버튼을 한 번 더 눌러야 실행됩니다.'],
        ['도구 창 열기', '[설치하기]\n[시간표 도구 열기]\n메뉴 [📅 주간학습안내 도구]',
          '• 이 탭의 [설치하기]나 주차 탭 B36 칸의 [시간표 도구 열기]를 누르면 오른쪽에 도구 창이 열립니다.\n' +
          '• 버튼이 안 보이거나 실수로 지웠으면 맨 위 메뉴 [📅 주간학습안내 도구]에서 같은 기능을 쓸 수 있습니다.\n' +
          '• 버튼과 도구 창은 PC에서만 됩니다. 휴대폰 앱에서는 보기만 됩니다.']
      ]
    },
    {
      title: '② 설치 — 주간학습담당이 처음 한 번  (도구 창의 [⚙️ 학년·전담 설치설정])',
      rows: [
        ['기본 정보', '1번 칸',
          '• 학년, 학기, 학급 수, 시작 주차, 점심시간 위치를 고릅니다.\n' +
          '• "첫날"에는 만들 주에 들어 있는 아무 날짜나 넣으면 그 주 월~금으로 자동 계산됩니다.\n' +
          '• 학교 이름은 1~2학년 hwpx 1면에 들어갑니다. 비워 두면 양식에 적힌 이름을 그대로 씁니다.'],
        ['교과 · 시수', '2번 칸',
          '• 기준 = 학기 기준 시수, 전주 = 지난주까지 누계, 실시 = 이번 주 시수입니다. 실시를 모두 더한 값이 한 주 수업시수(예: 29)와 같아야 합니다.\n' +
          '• [연강]을 체크한 과목(미술 등)은 점심시간에 걸치지 않게 2시간을 붙여서 배치합니다.'],
        ['전담 과목', '3번 칸',
          '• 전담표명 = 전담시간표 제목, 학급표명 = 학급시간표 칸에 적히는 이름입니다(예: 보건 → 체육(보)).\n' +
          '• 합산교과 = 그 전담 시수가 들어가는 교과입니다(예: 보건 → 체육, 동아리(우) → 창체). 적으면 시수표 오른쪽에 매주 시수를 넣는 노란 칸이 생깁니다.\n' +
          '• 요일·교시 표를 눌러 그 시간에 받을 수 있는 반 수를 정합니다(1반 / 2반 동시 / - 불가).\n' +
          '• 하루 수업 수(일일 차시), 공강 없이 붙여 배치, 글자색도 여기서 정합니다. hwpx 판정을 "제외"로 두면 그 전담표가 불일치여도 hwpx를 만들 수 있습니다.'],
        ['체육 장소', '4번 칸',
          '• 체육 시간표가 있을 때만 보입니다. 칸을 누르면 파랑(강당) → 빨강(운동장) → 미지정 순서로 바뀝니다.'],
        ['판정 낱말', '5번 칸',
          '• 창체로 세는 낱말: 학급시간표에 이 낱말을 적으면 창체 시수로 셉니다(자율, 동아리, 선거 등).\n' +
          '• 시수에서 빼는 낱말: 방학, 휴업처럼 수업시수에 넣지 않을 낱말입니다.'],
        ['설치하기', '[설정 저장 및 주간학습안내 탭 설치]',
          '• 누르면 첫 주차 탭이 만들어지고 파일 이름이 "○학년 주간학습안내(○○년 ○학기)"로 바뀝니다.\n' +
          '• 같은 주차 탭이 이미 있으면 새 빈 탭으로 바꿀지 먼저 물어봅니다.'],
        ['설정만 바꾸기', '[설정만 저장]',
          '• 글자색, 배정 조건(요일·교시 표, 일일 차시, 연강), 점심시간, 체육 기본 장소, 학교 이름은 탭을 새로 만들지 않고 바꿀 수 있습니다.\n' +
          '• 바꾼 글자색은 앞으로 새로 배치·입력하는 칸부터 적용됩니다. 이미 칠해진 칸의 색은 그대로입니다.\n' +
          '• 학년, 학급 수, 과목·전담 구성, 판정 낱말은 이미 만든 탭의 표와 수식에 들어 있어서, 바꾸려면 새 탭을 설치해야 합니다.']
      ]
    },
    {
      title: '③ 매주 하는 일  (도구 창의 [📅 주간 시간표 도구])',
      rows: [
        ['담당 1\n새 주 만들기', '[다음주 추가]',
          '• 지난주 탭을 연 상태에서 누릅니다. 날짜가 다음 주로 바뀌고, 전담시간표와 학급시간표의 전담 칸은 그대로 남고, 나머지 과목과 학습내용(B~E열)은 비워집니다.\n' +
          '• 시수표의 "전주"는 지난주 누계와 자동으로 이어집니다.'],
        ['담당 2\n시수 맞추기', '시수표 "실시" 줄\nB35 수업시수 칸',
          '• 시수표의 "실시" 줄에 이번 주 과목별 시수를 넣습니다.\n' +
          '• B35 칸에 월~금 수업 교시 수를 5자리로 넣습니다(예: 66566, 금요일이 휴업일이면 66560). 수업이 없는 교시는 회색이 되고, 실시 합계와 같으면 C35에 "일치"가 뜹니다.\n' +
          '• 합산교과 전담(보건 등)은 시수표 오른쪽 노란 칸에 이번 주 시수를 넣습니다(수업이 없는 주는 0).'],
        ['담당 3\n전담시간표', '[전담시간표 임의 배치]',
          '• 꼭 그 시간에 해야 하는 수업은 전담시간표에 먼저 적어 둡니다(예: 5-1, 두 반이면 5-1/5-2). 적어 둔 칸은 그대로 두고 나머지만 배치합니다.\n' +
          '• 출장·행사로 수업할 수 없는 칸에 X나 "선거"처럼 글자를 적어 두면 그 칸을 피해서 배치합니다.\n' +
          '• 전담시간표에 반을 적으면 그 반 학급시간표에도 자동으로 들어가고, 학급시간표에 전담 과목을 적어도 전담시간표에 들어갑니다.'],
        ['담당 4\n체육 장소', '[기타 시트 관리 도구]',
          '• 행사로 강당·운동장 배정이 바뀐 주에만 씁니다. 칸을 눌러 고친 뒤 [현재 시트 체육 시간표에 반영]을 누릅니다.'],
        ['담임 1\n학습내용 쓰기', 'A~E열',
          '• 과목별로 학습내용, 쪽수, 차시를 적습니다. 1~2학년은 한 줄이 1차시입니다.\n' +
          '• 창체는 자율·동아리·진로 칸에 내용을 적은 줄 수가 시수표의 창체 시수와 같아야 합니다.'],
        ['담임 2\n내 반 시간표', '담임용 내 학급 임의 배치\n(내 반 번호 버튼)',
          '• 전담시간표가 끝난 뒤 내 반 번호만 누릅니다. 남은 빈칸에 일반 과목이 채워지고, 이미 적어 둔 칸은 바뀌지 않습니다.\n' +
          '• 직접 고쳐도 됩니다. 과목 이름은 시수표의 과목명과 똑같이 적습니다.'],
        ['담임 3\n판정 확인', '시간표 아래 일치/불일치',
          '• 내 반 시간표 아래가 파란 "일치"면 끝입니다. "불일치"면 옆 칸의 사유를 보고 고칩니다(④ 참고).'],
        ['담당 5\n문서 만들기', '[주간학습안내 hwpx파일 작성]',
          '• 모든 판정이 "일치"가 된 뒤에 누릅니다(⑤ 참고).']
      ]
    },
    {
      title: '④ 입력 규칙과 판정 사유',
      rows: [
        ['전담시간표 칸', '5-1  ·  5-1/5-2  ·  X',
          '• 반은 "5-1"처럼 적습니다(숫자 "1"만 적어도 바뀝니다). 두 반이 함께면 "5-1/5-2"로 적습니다.\n' +
          '• 그 밖의 글자(X, 선거, 출장 등)는 "이 시간은 배정할 수 없음"이라는 뜻입니다.'],
        ['학급시간표 칸', '과목명  ·  괄호  ·  낱말',
          '• 시수표의 과목명과 같게 적습니다. 전담은 학급표명으로 적습니다.\n' +
          '• 괄호는 판정에서 빼고 셉니다(국어(도) → 국어).\n' +
          '• 창체로 세는 낱말은 창체로, 시수에서 빼는 낱말은 수업이 아닌 칸으로 셉니다.'],
        ['보결 표시', '체육(4)  ·  국어(1)',
          '• 다른 반 선생님이 들어가는 보결 시간은 과목 뒤 괄호에 그 선생님 반 번호를 적습니다(체육(4) = 4반 선생님).\n' +
          '• 괄호 안이 숫자이면 그 과목으로 셉니다. 체육(4)는 체육 표에도 들어가고, 판정도 체육으로 셉니다.\n' +
          '• 주간학습안내(hwpx)에는 괄호 없이 "체육"으로 나옵니다. [다음주 추가]를 하면 새 탭의 전담 칸에는 괄호 없이 과목 이름만 남습니다.'],
        ['판정 사유 읽기', '"불일치" 옆 칸',
          '• 미입력 / 작성중(○칸 남음): 아직 빈칸이 있습니다.\n' +
          '• 확인필요(○칸): 시수표에 없는 과목 이름이 있습니다(오타를 확인합니다).\n' +
          '• 국어 1초과 / 수학 1부족: 그 과목이 실시 시수보다 많거나 적습니다.\n' +
          '• 다른 전담과 ○칸 겹침: 같은 반이 같은 시간에 두 전담에 들어가 있습니다.\n' +
          '• 시간표배정불가(칸부족): 조건에 맞는 빈 시간이 모자랍니다. 가능 칸을 늘리거나 미리 적은 칸·X 칸을 줄이고 다시 배치합니다.']
      ]
    },
    {
      title: '⑤ hwpx 문서 만들기',
      rows: [
        ['양식 등록', '처음 한 번',
          '• 처음 누르면 양식을 묻습니다. 학교에서 쓰던 주간학습안내 .hwpx 파일을 고릅니다(.hwp 파일은 한글에서 [다른 이름으로 저장] → hwpx로 바꿉니다).\n' +
          '• 3~6학년 양식: "과목 / 학습 내용 / 쪽수 / 차시 / 비고" 표와, "5-1 시간표"처럼 적힌 학급 시간표 표가 있어야 합니다.\n' +
          '• 1~2학년 양식: 1교시~5교시 시간표 모양의 1면과, "◈ 2학년 1반 ◈" 제목이 붙은 학급 시간표가 있어야 합니다.\n' +
          '• 양식을 바꾸려면 메뉴 [hwpx 양식 다시 등록하기]를 누릅니다.'],
        ['만들어지는 내용', '3~6학년: 파일 1개\n1~2학년: 반별 파일 묶음(ZIP)',
          '• 1면: 날짜, 학습내용, 시수계가 채워집니다. 1~2학년은 반마다 실제 시간표 순서대로 진도가 들어갑니다(국어(도) 같은 외부강사·전담 시간에도 그 교과 진도가 들어갑니다).\n' +
          '• 학급시간표와 전담표: 시트의 글자색(전담 색, 체육 파랑·빨강)이 그대로 들어갑니다. 칸 바탕색은 옮기지 않습니다.\n' +
          '• 가정통신과 준비물은 한글에서 직접 적습니다.'],
        ['알림 읽기', '⚠ 표시',
          '• 1~2학년에서 시간표 칸에 맞는 학습내용 줄이 없으면 다른 과목 내용을 끌어오지 않고 비워 둔 뒤, 어느 반 어느 과목인지 알려 줍니다. 학습내용 줄 수와 시수를 맞추고 다시 만듭니다.\n' +
          '• 시트를 고치지 않고 다시 누르면 저장해 둔 파일을 그대로 내려받습니다.']
      ]
    },
    {
      title: '⑥ 색과 표시',
      rows: [
        ['글자색', '', '• 전담 과목 = 설정에서 정한 과목 색   • 체육 = 파랑(강당) · 빨강(운동장)   • 동아리 = 보라'],
        ['바탕색', '', '• 회색 = 그 요일에 수업이 없는 교시(B35 기준)   • 체육 전담표의 연파랑·연분홍 = 강당·운동장 배정   • 노란 칸 = 숫자를 직접 넣는 칸(B35, 합산교과 시수)\n' +
                         '• 학급시간표에 선생님이 직접 칠한 바탕색(특수학급 표시 등)은 배치·삭제·다음주 추가를 해도 그대로 남습니다. 다만 수업 없는 교시가 되어 회색으로 바뀐 칸은 원래 색으로 돌아오지 않습니다.'],
        ['판정 칸', '', '• 파랑 "일치", 빨강 "불일치"입니다. 판정 칸은 실수로 지워지지 않게 보호됩니다.\n' +
                         '• 파일 주인이 메뉴 [시수 판정 칸 자동 보호 실행]을 한 번 눌러 두면 새로 만든 탭에도 자동으로 적용됩니다.']
      ]
    },
    {
      title: '⑦ 자주 생기는 문제',
      rows: [
        ['버튼이\n안 보여요', '', '• 설명서나 새 주차 탭을 만든 직후에는 버튼이 화면에 바로 안 나타날 때가 있습니다. 새로고침(F5)을 한 번 하면 보입니다.\n' +
                                    '• 그래도 없으면 메뉴 [시트 버튼 새 디자인으로 바꾸기]를 누르거나, 메뉴 [📅 주간학습안내 도구]로 바로 실행합니다.'],
        ['버튼을 눌러도\n반응이 없어요', '', '• 권한 승인을 했는지 확인하고 한 번 더 누릅니다. 그래도 안 되면 맨 위 메뉴 [📅 주간학습안내 도구]로 실행합니다.\n' +
                                              '• 휴대폰 앱에서는 버튼이 동작하지 않습니다.'],
        ['도구 창이\n사라졌어요', '', '• [시간표 도구 열기] 버튼이나 메뉴로 다시 엽니다. 다른 주차 탭으로 옮기면 도구 창 맨 위 목록도 따라 바뀝니다.'],
        ['잘못 배치했거나\n지웠어요', '', '• [파일] → [버전 기록] → [버전 기록 보기]에서 이전 시점으로 되돌립니다. 방금 한 일이면 Ctrl+Z로 되돌아가기도 합니다.'],
        ['전담 배치가\n안 돼요', '', '• B35 합계와 실시 합계가 같은지, 회색(수업 없는) 칸에 전담이 적혀 있지 않은지, 미리 적어 둔 시수가 주당 시수를 넘지 않는지 확인합니다.'],
        ['행을 넣었더니\n이상해요', '', '• 학습내용 칸(3~33행) 중간이나 오른쪽 시수표 사이에는 행을 넣지 마세요. 수업시수(B35) 칸·시수표·시간표 위치가 어긋납니다.\n' +
                                           '• 제목보다 위(맨 위쪽)에 행을 넣는 것은 괜찮습니다. 잘못 넣었다면 Ctrl+Z로 되돌립니다.'],
        ['hwpx가 예전\n내용 그대로예요', '', '• 시트에 바뀐 내용이 없으면 저장해 둔 파일을 다시 줍니다. 시트를 고친 뒤 다시 누르면 새로 만듭니다.'],
        ['버튼 모양이\n예전 것이에요', '', '• 메뉴 [시트 버튼 새 디자인으로 바꾸기]를 누르면 모든 주차 탭과 이 탭의 버튼이 새 모양으로 바뀝니다.']
      ]
    },
    {
      title: '⑧ 프로그램 업데이트 — 개발자가 고친 내용을 내 파일에 받기',
      rows: [
        ['새 버전 확인', '주차 탭 아래 [업데이트] 버튼\n메뉴 [🔄 프로그램 업데이트 확인]\n도구 창 맨 아래',
          '• 새 버전이 있으면 바뀐 내용과 [업데이트 도우미] 창이 열립니다. 도구 창을 열면 새 버전이 있다고 알려 주기도 합니다.\n' +
          '• 도구 창 맨 아래와 메뉴 [ⓘ 프로그램 개발자]에서 지금 버전을 볼 수 있습니다.'],
        ['바꾸는 방법', '[업데이트 도우미] 창',
          '• 창을 열어 둔 채 메뉴 [확장 프로그램] → [Apps Script]를 엽니다.\n' +
          '• 노란색으로 표시된 파일마다 [복사]를 누르고, Apps Script에서 같은 파일을 눌러 Ctrl+A → Ctrl+V로 통째로 바꾼 뒤 Ctrl+S로 저장합니다.\n' +
          '• 끝나면 스프레드시트를 새로고침(F5)합니다. 시간표와 설정은 그대로 남습니다.'],
        ['꼭 해야 하나요?', '',
          '• 아니요. 업데이트는 선택입니다. 지금 사용하는 데 문제가 없거나, Apps Script를 다루기 어려우시면 업데이트하지 않으셔도 됩니다.\n' +
          '• 새 버전은 오류를 고치거나 기능을 더한 것이라, 필요하다고 느낄 때만 하시면 됩니다.'],
        ['처음 한 번', '[업데이트]를 처음 누를 때',
          '• 업데이트 기능이 없던 예전 버전에서 바꾼 경우, 외부 연결(GitHub에서 새 버전 확인) 권한 승인 창이 한 번 뜹니다. 승인해 주세요. (처음부터 새 버전으로 설치했다면 설치 때 이미 승인했습니다.)\n' +
          '• 새 버전 확인과 복사만 자동이고, 코드를 바꾸는 붙여넣기는 선생님이 직접 합니다. (구글이 스크립트가 스스로 코드를 고치는 것을 막아 두었기 때문입니다.)']
      ]
    },
    {
      title: '⑨ 나이스 시간표 자동입력 연동 — 쓰는 학년만 (선택)',
      rows: [
        ['연결 주소 만들기', '도구 창 [⚙️ 학년·전담 설치설정]\n→ 6. 나이스 시간표 자동입력 연동',
          '• [확장 프로그램] → [Apps Script] → 오른쪽 위 [배포] → [새 배포] → 유형 "웹 앱", 실행 사용자 "나", 액세스 권한 "모든 사용자" → [배포]\n' +
          '• 나온 웹 앱 URL(…/exec)을 6번 카드에 붙여 넣고 [저장]합니다. [주소 복사]로 저장된 주소를 학년 선생님들께 전해 주세요.\n' +
          '• 선생님들은 나이스 입력기 창의 [연결 주소]에 붙여 넣고 [연결 확인]을 누릅니다.'],
        ['주소 공유', '',
          '• 주소를 아는 사람은 이 시트의 학년 시간표와 학교 이름을 볼 수 있습니다. 같은 학년 선생님끼리만 공유해 주세요.'],
        ['보결 칸', '체육(4) · 영어(4)',
          '• 나이스에는 보결이어도 원래 선생님으로 들어갑니다. 영어(4)는 영어 전담 선생님, 국어(1)은 그 반 담임 선생님입니다.\n' +
          '• 다른 반 선생님 이름은 보결 담당이 나중에 기안으로 바꿉니다.'],
        ['외부강사 수업', '설치설정 3번의 전담마다\n"나이스에는 담임 선생님 이름으로 입력"',
          '• 외부강사 수업처럼 전담 선생님이 따로 없는 전담은 이 칸을 체크하면 나이스에 담임 선생님 이름으로 들어갑니다.\n' +
          '• 체크를 바꾼 뒤에는 [설정만 저장]을 눌러 주세요.'],
        ['업데이트 뒤', '[배포] → [배포 관리]',
          '• 웹앱은 배포할 때의 코드로 고정됩니다. 프로그램을 업데이트한 뒤에는 [배포 관리] → 연필 → 버전 "새 버전" → [배포]를 해 주세요. (주소는 그대로)\n' +
          '• 6번 카드를 열면 웹앱이 최신 코드인지 확인해 알려 줍니다. 빨간 글씨로 "예전 코드"가 뜨면 위처럼 새 버전으로 배포해 주세요.'],
        ['판정 확인', '',
          '• 입력기는 반마다 판정(일치·불일치)도 함께 받습니다. 나이스에 넣기 전에 판정이 모두 "일치"인지 먼저 확인해 주세요.\n' +
          '• 판정은 과목별 개수만 셉니다. 수업 없는 교시(회색 칸)에 적은 글은 hwpx 만들기 때 따로 알려 주니, 그 칸을 비워 주세요.']
      ]
    }
  ];
}

function sbFindPeBlocks_(layout, config) {
  var found = [];
  (config.specialists || []).forEach(function (sp) {
    if (found.length || !(sp.peColorMode || ttIsSpecialistPe_(sp))) return;
    found = layout.specialistsBySubj[ttNorm_(sp.subject)] || [];
  });
  return found.length ? found : (layout.specialistsBySubj['체육'] || []);
}

function sbButtonBlob_(kind) {
  var b64 = kind === 'install' ? BTN_IMG.INSTALL : (kind === 'update' ? BTN_IMG.UPDATE : BTN_IMG.OPEN);
  return Utilities.newBlob(Utilities.base64Decode(b64), 'image/png', kind + '_btn.png');
}

function sbPlaceInstallButton_(sh) {
  sh.getImages().forEach(function (img) {
    try { if (img.getScript() === 'openInstallSidebar') img.remove(); } catch (e) {}
  });
  try {
    var btnImg = sh.insertImage(sbButtonBlob_('install'), 2, 3, 10, 7);
    btnImg.setWidth(130).setHeight(42).assignScript('openInstallSidebar');
    try { btnImg.setAltTextTitle('설치하기'); btnImg.setAltTextDescription(APP_CFG.BTN_MARK); } catch (e2) {}
    try {
      sh.getImages().forEach(function (im) {
        try { if (im.getScript() === UPDATE_CFG.BTN_FN) im.remove(); } catch (e4) {}
      });
      var upImg = sh.insertImage(sbButtonBlob_('update'), 2, 3, 146, 7);
      upImg.setWidth(130).setHeight(42).assignScript(UPDATE_CFG.BTN_FN);
      try { upImg.setAltTextTitle('업데이트'); upImg.setAltTextDescription(APP_CFG.BTN_MARK); } catch (e5) {}
    } catch (e3) {}
    return true;
  } catch (err) {
    return false;
  }
}

function refreshSheetButtons() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var n = 0;
  ss.getSheets().forEach(function (sh) {
    if (sh.getName().charAt(0) === '_' || ttHeaderRow_(sh) < 0) return;
    sbEnsureSidebarButton_(sh, true);
    n++;
  });
  var manual = ss.getSheetByName('사용설명서(설치)');
  if (manual) sbPlaceInstallButton_(manual);
  ss.toast('주차 탭 ' + n + '개의 버튼을 새 디자인으로 바꿨습니다. 버튼이 안 보이면 새로고침(F5)을 한 번 해 주세요.', '버튼 새 디자인', 10);
}

function openTimetableSidebar() {
  var html = HtmlService.createHtmlOutputFromFile('TimetableSidebar')
    .setTitle('주간학습안내 통합 도구');
  SpreadsheetApp.getUi().showSidebar(html);
}

function getDefaultPeGrid_() {
  var grid = [];
  for (var p = 0; p < 6; p++) {
    var row = ['', '', '', '', ''];
    if (p !== 3) { row[0] = 'red'; row[1] = 'red'; }
    if (p === 3) { row[2] = 'blue'; }
    row[3] = 'blue';
    row[4] = 'blue';
    grid.push(row);
  }
  return grid;
}

function getDefaultConfig_() {
  return {
    grade: 5,
    semester: 1,
    classCount: 7,
    startWeek: 1,
    firstDate: Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Seoul', 'yyyy-MM-dd'),
    lunchAfterPeriod: 4,
    schoolName: '',
    peGrid: getDefaultPeGrid_(),
    specialists: [
      { id: 'sp1', subject: '영어', classLabel: '영어', parentSubject: '', weeklyHours: 0, color: '#e67c00', hwpxCheck: true,  allowedDays: [1, 1, 1, 1, 1], periodRule: 'all',     minDaily: 4, maxDaily: 5, noGap: true,  peColorMode: false },
      { id: 'sp2', subject: '과학', classLabel: '과학', parentSubject: '', weeklyHours: 0, color: '#1155cc', hwpxCheck: true,  allowedDays: [1, 1, 1, 1, 1], periodRule: 'all',     minDaily: 4, maxDaily: 5, noGap: true,  peColorMode: false },
      { id: 'sp3', subject: '도덕', classLabel: '도덕', parentSubject: '', weeklyHours: 0, color: '#0b8043', hwpxCheck: true,  allowedDays: [1, 1, 1, 1, 1], periodRule: 'morning', minDaily: 1, maxDaily: 3, noGap: false, peColorMode: false },
      { id: 'sp4', subject: '체육', classLabel: '체육', parentSubject: '', weeklyHours: 0, color: '#000000', hwpxCheck: false, allowedDays: [1, 1, 1, 1, 1], periodRule: 'all',     minDaily: 1, maxDaily: 5, noGap: false, peColorMode: true  },
      { id: 'sp5', subject: '보건', classLabel: '체육(보)', parentSubject: '체육', weeklyHours: 0, color: '#274e13', hwpxCheck: false, allowedDays: [1, 1, 1, 1, 1], periodRule: 'morning', minDaily: 1, maxDaily: 2, noGap: false, peColorMode: false }
    ],
    curriculum: [
      { subject: '국어', standard: 102, prevCum: 0, actual: 5, isConsecutive: false },
      { subject: '사회', standard: 53,  prevCum: 0, actual: 3, isConsecutive: false },
      { subject: '도덕', standard: 15,  prevCum: 0, actual: 1, isConsecutive: false },
      { subject: '수학', standard: 68,  prevCum: 0, actual: 4, isConsecutive: false },
      { subject: '과학', standard: 53,  prevCum: 0, actual: 3, isConsecutive: false },
      { subject: '실과', standard: 32,  prevCum: 0, actual: 2, isConsecutive: false },
      { subject: '체육', standard: 51,  prevCum: 0, actual: 3, isConsecutive: false },
      { subject: '음악', standard: 34,  prevCum: 0, actual: 2, isConsecutive: false },
      { subject: '미술', standard: 34,  prevCum: 0, actual: 2, isConsecutive: true  },
      { subject: '영어', standard: 51,  prevCum: 0, actual: 3, isConsecutive: false },
      { subject: '창체', standard: 51,  prevCum: 0, actual: 1, isConsecutive: false }
    ],
    changcheKeywords: '자율, 동아리, 진로, 창체, 봉사, 선거, 시업식, 종업식, 개학식, 방학식, 졸업식',
    excludeKeywords: '방학, 휴업, 휴일'
  };
}

function ttNormalizeSlotGrid_(sp) {
  if (sp && Array.isArray(sp.slotGrid) && sp.slotGrid.length === 6) {
    var valid = true;
    var out = [];
    for (var p = 0; p < 6; p++) {
      if (!Array.isArray(sp.slotGrid[p]) || sp.slotGrid[p].length !== 5) {
        valid = false;
        break;
      }
      var row = [];
      for (var d = 0; d < 5; d++) {
        var n = Number(sp.slotGrid[p][d]);
        row.push(n === 2 ? 2 : (n === 1 ? 1 : 0));
      }
      out.push(row);
    }
    if (valid) return out;
  }

  var allowedDays = (sp && Array.isArray(sp.allowedDays) && sp.allowedDays.length === 5)
    ? sp.allowedDays
    : [1, 1, 1, 1, 1];
  var rule = (sp && sp.periodRule) || 'all';
  var fallback = [];
  for (var p2 = 0; p2 < 6; p2++) {
    var row2 = [];
    for (var d2 = 0; d2 < 5; d2++) {
      var ok = !!allowedDays[d2];
      if (rule === 'morning' && p2 > 2) ok = false;
      if (rule === 'afternoon' && p2 < 3) ok = false;
      row2.push(ok ? 1 : 0);
    }
    fallback.push(row2);
  }
  return fallback;
}

function loadAppConfig_() {
  var raw = PropertiesService.getDocumentProperties().getProperty(APP_CFG.PROP_KEY);
  if (!raw) return getDefaultConfig_();
  try {
    var parsed = JSON.parse(raw);
    var def = getDefaultConfig_();
    var g = Number(parsed.grade) || def.grade;
    var lunch = Number(parsed.lunchAfterPeriod);
    if (lunch !== 3 && lunch !== 4 && lunch !== 5) lunch = g <= 3 ? 3 : 4;

    var specs = Array.isArray(parsed.specialists) ? parsed.specialists : def.specialists;
    specs.forEach(function (sp) {
      sp.slotGrid = ttNormalizeSlotGrid_(sp);
    });

    return {
      grade: g,
      semester: Number(parsed.semester) || def.semester,
      classCount: Number(parsed.classCount) || def.classCount,
      startWeek: Number(parsed.startWeek) || def.startWeek,
      firstDate: parsed.firstDate || def.firstDate,
      lunchAfterPeriod: lunch,
      schoolName: String(parsed.schoolName || ''),
      peGrid: Array.isArray(parsed.peGrid) && parsed.peGrid.length === 6 ? parsed.peGrid : def.peGrid,
      specialists: specs,
      curriculum: Array.isArray(parsed.curriculum) && parsed.curriculum.length ? parsed.curriculum : def.curriculum,
      changcheKeywords: parsed.changcheKeywords || def.changcheKeywords,
      excludeKeywords: parsed.excludeKeywords || def.excludeKeywords
    };
  } catch (e) {
    return getDefaultConfig_();
  }
}

function saveAppConfig_(config) {
  PropertiesService.getDocumentProperties().setProperty(APP_CFG.PROP_KEY, JSON.stringify(config));
}

function getInitialAppState() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var activeSh = ss.getActiveSheet();
  var activeName = activeSh ? activeSh.getName() : '';
  var hasSaved = !!PropertiesService.getDocumentProperties().getProperty(APP_CFG.PROP_KEY);
  var config = loadAppConfig_();

  var forceSetup = false;
  try {
    var cache = CacheService.getUserCache();
    if (cache.get('TT_FORCE_OPEN_TAB') === 'setup') {
      forceSetup = true;
      cache.remove('TT_FORCE_OPEN_TAB');
    }
  } catch (e) {}

  var weekList = [];
  ss.getSheets().forEach(function (sh) {
    if (sh.isSheetHidden()) return;
    var nm = sh.getName();
    if (nm.charAt(0) === '_') return;
    var m = /^\s*(\d+)\s*주/.exec(nm);
    if (m || ttHeaderRow_(sh) > 0) {
      weekList.push({
        sheetId: String(sh.getSheetId()),
        name: nm,
        week: m ? Number(m[1]) : 0,
        isActive: nm === activeName
      });
    }
  });

  var isInstalled = !forceSetup && (hasSaved || weekList.length > 0);
  var selectedName = weekList.some(function (w) { return w.isActive; })
    ? activeName
    : (weekList.length ? weekList[0].name : activeName);

  var targetSheet = selectedName ? ss.getSheetByName(selectedName) : activeSh;
  var guideData = sbBuildGuideData_(targetSheet, config);

  return {
    isInstalled: isInstalled,
    config: config,
    weekList: weekList,
    selectedSheetName: selectedName,
    guideData: guideData
  };
}

function sbPollStatus(selectedName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var config = loadAppConfig_();
  var target = ss.getActiveSheet();
  var g = sbBuildGuideData_(target, config);
  if (!g.isWeekly && selectedName) {
    var sel = ss.getSheetByName(selectedName);
    if (sel) g = sbBuildGuideData_(sel, config);
  }
  return { selectedSheetName: g.sheetName, guideData: g };
}

function activateWeekSheet(sheetName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(sheetName);
  if (sh) ss.setActiveSheet(sh);
  return getInitialAppState();
}

function sbGetSheetStatus(sheetName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = sheetName ? ss.getSheetByName(sheetName) : ss.getActiveSheet();
  if (!sh) sh = ss.getActiveSheet();
  var config = loadAppConfig_();
  return sbBuildGuideData_(sh, config);
}

function sbBuildGuideData_(sh, config) {
  if (!sh) return { isWeekly: false, sheetName: '' };
  var name = sh.getName();
  if (name.charAt(0) === '_') return { isWeekly: false, sheetName: name };

  var hr = ttHeaderRow_(sh);
  if (hr < 0) return { isWeekly: false, sheetName: name };

  var layout = ttScanLayout_(sh, hr, config);
  var sisuInfo = ttReadSisuInfo_(sh, hr);
  var auxSisuMap = ttReadAuxSpecialistSisu_(sh, hr);
  var b35Info = ttEvaluateB35AndMarkC35_(sh, hr, sisuInfo);
  var changcheDetail = ttReadChangcheBreakdown_(sh, hr);

  var sisu = sisuInfo ? sisuInfo.counts : {};
  var numClasses = layout.classes.length;
  var classNums = layout.classes.map(function (cb) { return cb.cls; }).sort(function (a, b) { return Number(a) - Number(b); });

  var classSubjCounts = {};
  var classJudgments = [];

  layout.classes.forEach(function (cb) {
    classSubjCounts[cb.cls] = {};
    var vals = ttLayoutSlice_(sh, layout, 'vals', cb.row + 1, cb.col + 1, 6, 5);
    for (var p = 0; p < 6; p++) {
      for (var d = 0; d < 5; d++) {
        var v = ttNormalizeSubject_(vals[p][d]);
        if (v) classSubjCounts[cb.cls][v] = (classSubjCounts[cb.cls][v] || 0) + 1;
      }
    }
    var jRow = ttLayoutSlice_(sh, layout, 'vals', cb.row + 7, cb.col, 1, 2)[0];
    var jStatus = String(jRow[0] || '').trim();
    var jReason = String(jRow[1] || '').trim();
    classJudgments.push({
      cls: cb.cls,
      ok: jStatus === '일치',
      reason: jStatus === '일치' ? '' : (jReason || jStatus || '미판정')
    });
  });

  var currentPeGrid = config.peGrid || getDefaultPeGrid_();
  var peBlocks = sbFindPeBlocks_(layout, config);
  if (peBlocks.length > 0) {
    var bgs = sh.getRange(peBlocks[0].row + 1, peBlocks[0].col + 1, 6, 5).getBackgrounds();
    currentPeGrid = [];
    for (var pr = 0; pr < 6; pr++) {
      var gRow = [];
      for (var pd = 0; pd < 5; pd++) {
        gRow.push(ttClassifyBgColor_(bgs[pr][pd]));
      }
      currentPeGrid.push(gRow);
    }
  }

  var specialists = [];
  (config.specialists || []).forEach(function (sp) {
    var sName = ttNorm_(sp.subject);
    if (!sName) return;
    var cLabel = ttNorm_(sp.classLabel) || sName;
    var parentSubj = ttNorm_(sp.parentSubject);
    var perClassReq = ttResolveSpecialistWeeklyHours_(sp, sisu, auxSisuMap);

    var specTableCount = 0;
    (layout.specialistsBySubj[sName] || []).forEach(function (sb) {
      var sVals = ttLayoutSlice_(sh, layout, 'vals', sb.row + 1, sb.col + 1, 6, 5);
      for (var p = 0; p < 6; p++) {
        for (var d = 0; d < 5; d++) {
          specTableCount += ttParseClassNumList_(sVals[p][d]).length;
        }
      }
    });

    if (!parentSubj) {
      (config.specialists || []).forEach(function (child) {
        if (ttNorm_(child.parentSubject) === sName && ttNorm_(child.subject) !== sName) {
          (layout.specialistsBySubj[ttNorm_(child.subject)] || []).forEach(function (csb) {
            var csVals = ttLayoutSlice_(sh, layout, 'vals', csb.row + 1, csb.col + 1, 6, 5);
            for (var p2 = 0; p2 < 6; p2++) {
              for (var d2 = 0; d2 < 5; d2++) {
                specTableCount += ttParseClassNumList_(csVals[p2][d2]).length;
              }
            }
          });
        }
      });
    }

    var classTableCount = 0;
    classNums.forEach(function (cNum) {
      var cnt = classSubjCounts[cNum][cLabel] || 0;
      if (!parentSubj) {
        (config.specialists || []).forEach(function (child) {
          if (ttNorm_(child.parentSubject) === sName) {
            var chLabel = ttNorm_(child.classLabel) || ttNorm_(child.subject);
            if (chLabel !== cLabel) cnt += (classSubjCounts[cNum][chLabel] || 0);
          }
        });
      }
      classTableCount += cnt;
    });

    var totalReq = perClassReq * numClasses;
    var assigned = Math.max(specTableCount, classTableCount);
    var auxCellTag = auxSisuMap[sName] ? (' [' + auxSisuMap[sName].a1 + ':' + perClassReq + ']') : '';
    specialists.push({
      name: (sName === cLabel ? sName : (sName + '→' + cLabel)) + auxCellTag,
      assigned: assigned,
      required: totalReq,
      done: assigned === totalReq
    });
  });

  return {
    isWeekly: true,
    sheetName: name,
    gradePrefix: layout.gradePrefix,
    hasSpecialists: (config.specialists || []).length > 0,
    hasPeSpecialist: peBlocks.length > 0,
    currentPeGrid: currentPeGrid,
    lunchAfterPeriod: Number(config.lunchAfterPeriod) || (Number(config.grade) <= 3 ? 3 : 4),
    classes: classNums,
    b35: b35Info.hasB35 ? b35Info.digits.join('') : (b35Info.raw || '미입력'),
    b35Row: b35Info.b35Row || 35,
    b35Status: !b35Info.hasB35 ? (b35Info.invalid ? '확인필요' : '미입력') : (b35Info.isMatch ? '일치' : '불일치'),
    b35Sum: b35Info.b35Sum || 0,
    sisuTotal: b35Info.sisuTotal || 0,
    changche: changcheDetail.counts,
    specialists: specialists,
    classJudgments: classJudgments
  };
}

function ttWaitLock_(lock) {
  try {
    lock.waitLock(30000);
  } catch (e) {
    throw new Error('다른 선생님의 작업이 아직 끝나지 않았습니다. 잠시 뒤에 다시 눌러 주세요.');
  }
}

function ttYearForMonth_(config, month) {
  var mon = ttFirstWeekMonday_(config);
  if (!mon) return new Date().getFullYear();

  var y = mon.getFullYear();
  var firstMonth = mon.getMonth() + 1;
  return Number(month) < firstMonth ? y + 1 : y;
}

function ttFirstWeekMonday_(config) {
  var m = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(String((config && config.firstDate) || ''));
  if (!m) return null;
  var base = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]), 12, 0, 0);
  var dow = base.getDay();
  var offsetToMon = (dow === 0) ? 1 : (dow === 6 ? 2 : -(dow - 1));
  return new Date(base.getFullYear(), base.getMonth(), base.getDate() + offsetToMon, 12, 0, 0);
}

function ttCleanConfig_(config, opts) {
  config = config || {};
  opts = opts || {};
  var def = getDefaultConfig_();

  var grade = Number(config.grade);
  var semester = Number(config.semester);
  var classCount = Number(config.classCount);
  var startWeek = Number(config.startWeek);
  var lunchAfter = Number(config.lunchAfterPeriod);
  if (lunchAfter !== 3 && lunchAfter !== 4 && lunchAfter !== 5) {
    lunchAfter = grade <= 3 ? 3 : 4;
  }

  if (!(grade >= 1 && grade <= 6)) throw new Error('학년은 1~6 사이여야 합니다.');
  if (!(semester === 1 || semester === 2)) throw new Error('학기는 1 또는 2여야 합니다.');
  if (!(classCount >= 1 && classCount <= 15)) throw new Error('학급 수는 1~15 사이여야 합니다.');
  if (!(startWeek >= 1 && startWeek <= 52)) throw new Error('주차는 1~52 사이여야 합니다.');
  if (!/^\d{4}-\d{1,2}-\d{1,2}$/.test(String(config.firstDate || ''))) throw new Error('첫날을 입력해 주세요.');
  classCount = Math.floor(classCount);
  startWeek = Math.floor(startWeek);

  if (!Array.isArray(config.curriculum) || !config.curriculum.length) {
    throw new Error('교과별 시수표에 최소 1개 이상의 과목이 필요합니다.');
  }

  var cleanedCurriculum = [];
  var currNames = {};
  var totalActualHours = 0;

  config.curriculum.forEach(function (c, idx) {
    var sn = ttNorm_(c.subject);
    if (!sn) {
      throw new Error('교과별 시수표 ' + (idx + 1) + '번째 줄의 과목명이 비어 있습니다. 공란 없이 입력하거나 불필요한 행을 삭제해 주세요.');
    }
    if (currNames[sn]) throw new Error('교과별 시수표에 중복된 과목명이 있습니다: ' + sn);
    if (c.standard === '' || c.standard == null || isNaN(Number(c.standard)) || Number(c.standard) < 0) {
      throw new Error('[' + sn + ']의 기준 시수를 0 이상의 숫자로 입력해 주세요.');
    }
    if (c.prevCum === '' || c.prevCum == null || isNaN(Number(c.prevCum)) || Number(c.prevCum) < 0) {
      throw new Error('[' + sn + ']의 전주 누계를 0 이상의 숫자로 입력해 주세요.');
    }
    if (c.actual === '' || c.actual == null || isNaN(Number(c.actual)) || Number(c.actual) < 0) {
      throw new Error('[' + sn + ']의 금주 실시 시수를 0 이상의 숫자로 입력해 주세요.');
    }

    currNames[sn] = true;
    var actNum = Number(c.actual);
    totalActualHours += actNum;
    cleanedCurriculum.push({
      subject: sn,
      standard: Number(c.standard),
      prevCum: Number(c.prevCum),
      actual: actNum,
      isConsecutive: !!c.isConsecutive
    });
  });

  var ccWords = { '창체': true };
  String(String(config.changcheKeywords || '').trim() || def.changcheKeywords).split(',').forEach(function (w) {
    var k = ttNorm_(w); if (k) ccWords[k] = true;
  });
  var cleanedSpecialists = [];
  var seenSpec = {};
  var seenClassLabel = {};
  var usedColors = {};

  (config.specialists || []).forEach(function (sp, idx) {
    var sn = ttNorm_(sp.subject);
    if (!sn) {
      throw new Error('전담과목 ' + (idx + 1) + '번째 항목의 과목명이 비어 있습니다. 공란 없이 입력하거나 삭제(✕)해 주세요.');
    }
    if (seenSpec[sn]) throw new Error('전담표 이름이 중복되었습니다: ' + sn);
    seenSpec[sn] = true;

    var cLabel = ttNorm_(sp.classLabel) || sn;
    if (seenClassLabel[cLabel]) throw new Error('학급표 입력명이 중복되었습니다: ' + cLabel);
    seenClassLabel[cLabel] = true;

    var labelBase = cLabel.replace(/\([^)]*\)/g, '');
    var parent = ttNorm_(sp.parentSubject);
    var labelOk = parent
      ? (labelBase === parent || (parent === '창체' && !!ccWords[labelBase]))
      : (!!currNames[labelBase] || !!ccWords[labelBase]);
    if (!labelOk && !opts.skipLabelCheck) {
      throw new Error('전담과목 [' + sn + ']의 학급표 입력명 [' + cLabel + ']은 괄호를 뺀 이름(' + labelBase + ')이 ' +
        (parent ? '합산 교과(' + parent + ')와 달라' : '교과 시수표에 없어') + ' 시수 판정이 맞지 않습니다.\n' +
        '예: 체육 시수에 합산하는 보건이면 학급표 입력명을 체육(보)처럼 합산 교과 이름 뒤에 괄호를 붙여 적어 주세요.');
    }

    if (parent && !currNames[parent]) {
      throw new Error('전담과목 [' + sn + ']의 합산 교과 [' + parent + ']이(가) 위 교과 시수표에 없습니다.');
    }
    if (!parent && !currNames[sn]) {
      throw new Error('전담과목 [' + sn + ']이(가) 위 교과 시수표에 없습니다. 다른 교과 시수에 합산된다면 합산 교과를 입력해 주세요.');
    }

    var minDaily = Math.max(1, Math.floor(Number(sp.minDaily) || 1));
    var maxDaily = Math.max(1, Math.floor(Number(sp.maxDaily) || 5));
    if (minDaily > maxDaily) {
      throw new Error('전담과목 [' + sn + ']의 일일 차시는 최소(' + minDaily + ')가 최대(' + maxDaily + ')보다 클 수 없습니다.');
    }

    var wHours = Math.max(0, Number(sp.weeklyHours) || 0);
    var isSpecPe = /^체육\(전/.test(sn) || /^체육\(전/.test(cLabel);

    var peMode = !isSpecPe && sn === '체육' && !parent;
    var color = String(sp.color || '').toLowerCase() || SUBJECT_COLOR_PRESETS[sn] || '#0b5394';
    if (!peMode && usedColors[color]) {
      color = pickAvailableColor_(usedColors, sn);
    }
    if (!peMode) usedColors[color] = true;

    var slotGrid = ttNormalizeSlotGrid_(sp);
    var derivedDays = [0, 0, 0, 0, 0];
    for (var gd = 0; gd < 5; gd++) {
      for (var gp = 0; gp < 6; gp++) {
        if (slotGrid[gp][gd] > 0) derivedDays[gd] = 1;
      }
    }

    cleanedSpecialists.push({
      id: sp.id || ('sp_' + (idx + 1)),
      subject: sn,
      classLabel: cLabel,
      parentSubject: parent,
      weeklyHours: wHours,
      color: color,
      hwpxCheck: sp.hwpxCheck !== false,
      homeroomNeis: !!sp.homeroomNeis && !peMode,
      allowedDays: derivedDays,
      slotGrid: slotGrid,
      periodRule: sp.periodRule || 'all',
      minDaily: minDaily,
      maxDaily: maxDaily,
      noGap: !!sp.noGap,
      peColorMode: peMode
    });
  });

  return {
    totalActualHours: totalActualHours,
    config: {
      grade: grade,
      semester: semester,
      classCount: classCount,
      startWeek: startWeek,
      firstDate: String(config.firstDate),
      lunchAfterPeriod: lunchAfter,
      schoolName: String(config.schoolName || '').replace(/\s+/g, ' ').trim(),
      peGrid: Array.isArray(config.peGrid) && config.peGrid.length === 6 ? config.peGrid : getDefaultPeGrid_(),
      specialists: cleanedSpecialists,
      curriculum: cleanedCurriculum,
      changcheKeywords: String(config.changcheKeywords || '').trim() || def.changcheKeywords,
      excludeKeywords: String(config.excludeKeywords || '').trim() || def.excludeKeywords
    }
  };
}

function ttStructuralDiff_(prev, next) {
  var diff = [];
  var words = function (s) {
    return String(s || '').split(',').map(function (x) { return ttNorm_(x); }).filter(Boolean).join(',');
  };
  var currNames = function (cfg) {
    return (cfg.curriculum || []).map(function (c) { return ttNorm_(c.subject); }).join(',');
  };
  var specSig = function (cfg) {
    return (cfg.specialists || []).map(function (sp) {
      var parent = ttNorm_(sp.parentSubject);
      var fixedHours = parent ? '' : String(Math.max(0, Number(sp.weeklyHours) || 0));
      return [ttNorm_(sp.subject), ttNorm_(sp.classLabel) || ttNorm_(sp.subject), parent, fixedHours].join('|');
    }).join(',');
  };

  if (Number(prev.grade) !== Number(next.grade)) diff.push('학년');
  if (Number(prev.classCount) !== Number(next.classCount)) diff.push('학급 수');
  if (currNames(prev) !== currNames(next)) diff.push('교과 구성(과목 이름·순서·추가·삭제)');
  if (specSig(prev) !== specSig(next)) diff.push('전담 구성(전담표명·학급표명·합산교과·초기시수·추가·삭제)');
  if (words(prev.changcheKeywords) !== words(next.changcheKeywords)) diff.push('창체로 세는 낱말');
  if (words(prev.excludeKeywords) !== words(next.excludeKeywords)) diff.push('시수에서 빼는 낱말');

  if (String(prev.firstDate || '') !== String(next.firstDate || '')) diff.push('첫날');
  if (Number(prev.startWeek) !== Number(next.startWeek)) diff.push('시작 주차');
  if (Number(prev.semester) !== Number(next.semester)) diff.push('학기');
  return diff;
}

function saveWeeklyGuideSettings(config) {
  var raw = PropertiesService.getDocumentProperties().getProperty(APP_CFG.PROP_KEY);
  if (!raw) {
    throw new Error('아직 설치 전입니다. 먼저 [설정 저장 및 주간학습안내 탭 설치]를 눌러 주세요.');
  }
  var prev = loadAppConfig_();

  var cleaned = ttCleanConfig_(config, { skipLabelCheck: true }).config;

  var storedFirst = '';
  try { storedFirst = String(JSON.parse(raw).firstDate || ''); } catch (e) {}
  if (!storedFirst) prev.firstDate = cleaned.firstDate;
  var diff = ttStructuralDiff_(prev, cleaned);
  if (diff.length) {
    throw new Error(
      '아래 항목은 이미 만든 탭의 표와 판정 수식에 들어 있어 [설정만 저장]으로는 바꿀 수 없습니다.\n• ' +
      diff.join('\n• ') +
      '\n\n이 항목을 바꾸려면 [설정 저장 및 주간학습안내 탭 설치]로 새 탭을 만들어 주세요.'
    );
  }
  saveAppConfig_(cleaned);
  return getInitialAppState();
}

function applyNoClassBackgroundsHere() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getActiveSheet();
  var config = loadAppConfig_();
  var hr = ttHeaderRow_(sh);
  if (hr < 0) throw new Error('주간학습안내 탭에서 실행해 주세요.');
  var layout = ttScanLayout_(sh, hr, config);
  var rule = ttResolveDailyPeriods_(sh, hr, layout, ttReadSisuInfo_(sh, hr));
  if (rule.b35Invalid) throw new Error(ttB35InvalidMsg_(rule));
  ttApplyNoClassBackgrounds_(sh, layout, rule.periods, config);
  ss.toast('수업이 없는 교시를 회색으로 칠했습니다.', '수업 없는 칸', 4);
}

function resetHwpxTemplateFromMenu() {
  var ui = SpreadsheetApp.getUi();
  var res = ui.alert(
    'hwpx 양식 다시 등록',
    '등록해 둔 hwpx 양식과 저장해 둔 파일을 지웁니다.\n다음에 [주간학습안내 hwpx파일 작성]을 누르면 양식을 다시 고르게 됩니다. 계속할까요?',
    ui.ButtonSet.OK_CANCEL
  );
  if (res !== ui.Button.OK) return;
  resetHwpxTemplate();
  SpreadsheetApp.getActiveSpreadsheet().toast('양식을 지웠습니다. hwpx 작성 버튼을 누르면 새 양식을 고를 수 있습니다.', 'hwpx 양식', 5);
}

function installWeeklyGuideSystem(config, overwrite) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var lock = LockService.getDocumentLock();
  ttWaitLock_(lock);

  try {
    var cleaned = ttCleanConfig_(config);
    config = cleaned.config;
    var grade = config.grade;
    var semester = config.semester;
    var classCount = config.classCount;
    var startWeek = config.startWeek;
    var cleanedCurriculum = config.curriculum;
    var cleanedSpecialists = config.specialists;
    var totalActualHours = cleaned.totalActualHours;

    var mon = ttFirstWeekMonday_(config);
    var days = [];
    for (var i = 0; i < 5; i++) {
      days.push(new Date(mon.getFullYear(), mon.getMonth(), mon.getDate() + i, 12, 0, 0));
    }
    var fri = days[4];

    var tabName = startWeek + '주(' + (mon.getMonth() + 1) + '.' + mon.getDate() + '~' + (fri.getMonth() + 1) + '.' + fri.getDate() + '.) 주간학습안내';
    var exist = ss.getSheetByName(tabName);
    if (exist && !overwrite) {

      return { ok: false, needConfirm: true, tabName: tabName };
    }

    var schoolYear = (semester === 2 && (mon.getMonth() + 1) <= 2) ? (mon.getFullYear() - 1) : mon.getFullYear();
    var yy = String(schoolYear).slice(-2);
    ss.rename(grade + '학년 주간학습안내(' + yy + '년 ' + semester + '학기)');

    saveAppConfig_(config);

    var sh = ss.insertSheet(tabName + '_tmp_' + Date.now(), 0);
    if (exist) ss.deleteSheet(exist);
    sh.setName(tabName);
    sh.setHiddenGridlines(false);

    var partialSpecs = cleanedSpecialists.filter(function (sp) { return !!sp.parentSubject; });
    var sisuEndCol = 8 + cleanedCurriculum.length + 1;
    var auxStartCol = sisuEndCol + 2;
    var auxEndCol = partialSpecs.length > 0 ? (auxStartCol + partialSpecs.length - 1) : sisuEndCol;

    var blockColsCount = Math.min(4, Math.max(classCount, Math.max(1, cleanedSpecialists.length)));
    var maxRightCol = Math.max(auxEndCol, 7 + blockColsCount * 7 - 1);

    var classRowsCount = Math.ceil(classCount / 4);
    var specRowsCount = cleanedSpecialists.length > 0 ? Math.ceil(cleanedSpecialists.length / 4) : 0;
    var totalNeededRows = Math.max(42, 9 + (classRowsCount + specRowsCount) * 9 + 4);

    if (sh.getMaxRows() < totalNeededRows) sh.insertRowsAfter(sh.getMaxRows(), totalNeededRows - sh.getMaxRows());
    if (sh.getMaxColumns() < maxRightCol + 2) sh.insertColumnsAfter(sh.getMaxColumns(), maxRightCol + 2 - sh.getMaxColumns());

    var leftWidths = [64, 320, 62, 48, APP_CFG.COL_W_NOTE, 16];
    for (var c = 1; c <= 6; c++) sh.setColumnWidth(c, leftWidths[c - 1]);
    ttApplyTimetableColumnWidths_(sh, maxRightCol);

    var mdRangeStr = (mon.getMonth() + 1) + '.' + mon.getDate() + ' ~ ' + (fri.getMonth() + 1) + '.' + fri.getDate();
    sh.getRange(1, 1, 1, 6).merge()
      .setValue(grade + '학년 주간학습안내 (' + mdRangeStr + ', ' + startWeek + '주)')
      .setFontSize(14).setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle')
      .setBackground('#e8eef5').setFontColor('#1f3b63');

    sh.getRange(1, 7, 1, maxRightCol - 6).merge()
      .setValue('시수표 및 시간표(' + mdRangeStr + ', ' + startWeek + '주)')
      .setFontSize(14).setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle')
      .setBackground('#e8eef5').setFontColor('#1f3b63');
    sh.setRowHeight(1, 34);

    sh.getRange(2, 1, 1, 5).setValues([['과 목', '학 습 내 용', '쪽 수', '차시', '비 고']])
      .setFontWeight('bold').setFontSize(10).setHorizontalAlignment('center').setVerticalAlignment('middle')
      .setBackground('#f1f3f4')
      .setBorder(true, true, true, true, true, true, '#9aa0a6', SpreadsheetApp.BorderStyle.SOLID);
    sh.setRowHeight(2, 24);

    var lessonSubjects = [];
    cleanedCurriculum.forEach(function (c) {
      if (c.subject === '창체') {
        lessonSubjects.push('자 율', '동 아 리', '진 로');
      } else {
        lessonSubjects.push(c.subject.length <= 3 ? c.subject.split('').join(' ') : c.subject);
      }
    });

    var curRow = 3;
    var rowsPerSubj = Math.max(1, Math.floor(30 / Math.max(1, lessonSubjects.length)));
    lessonSubjects.forEach(function (sLabel) {
      if (curRow > 32) return;
      var span = Math.min(rowsPerSubj, 33 - curRow);
      if (span > 1) sh.getRange(curRow, 1, span, 1).merge();
      sh.getRange(curRow, 1).setValue(sLabel).setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle');
      sh.getRange(curRow, 1, span, 5)
        .setFontSize(10).setVerticalAlignment('middle')
        .setBorder(true, true, true, true, true, true, '#bdc1c6', SpreadsheetApp.BorderStyle.SOLID);
      sh.getRange(curRow, 3, span, 2).setHorizontalAlignment('center');
      curRow += span;
    });

    sh.getRange(4, 7, 4, 1).merge().setValue('시수계')
      .setFontWeight('bold').setFontSize(10).setHorizontalAlignment('center').setVerticalAlignment('middle')
      .setBackground('#f1f3f4')
      .setBorder(true, true, true, true, true, true, '#9aa0a6', SpreadsheetApp.BorderStyle.SOLID);

    var sisuHdr = ['과목'].concat(cleanedCurriculum.map(function (c) { return c.subject; })).concat(['합계']);
    var rowPrev = ['전주'].concat(cleanedCurriculum.map(function (c) { return c.prevCum; })).concat(['=SUM(I3:' + nwA1_(3, sisuEndCol - 1) + ')']);
    var rowPlan = ['계획'].concat(cleanedCurriculum.map(function (c) { return c.actual; })).concat(['=SUM(I4:' + nwA1_(4, sisuEndCol - 1) + ')']);
    var rowAct  = ['실시'].concat(cleanedCurriculum.map(function (c) { return c.actual; })).concat(['=SUM(I5:' + nwA1_(5, sisuEndCol - 1) + ')']);
    var rowCum  = ['누계'];
    for (var ci = 0; ci < cleanedCurriculum.length; ci++) {
      var colA1 = nwA1_(3, 9 + ci).replace('3', '');
      rowCum.push('=SUM(' + colA1 + '3,' + colA1 + '5)');
    }
    rowCum.push('=SUM(I6:' + nwA1_(6, sisuEndCol - 1) + ')');
    var rowStd  = ['기준'].concat(cleanedCurriculum.map(function (c) { return c.standard; })).concat(['=SUM(I7:' + nwA1_(7, sisuEndCol - 1) + ')']);

    var sisuRng = sh.getRange(2, 8, 6, sisuHdr.length);
    sisuRng.setValues([sisuHdr, rowPrev, rowPlan, rowAct, rowCum, rowStd])
      .setFontSize(10).setHorizontalAlignment('center').setVerticalAlignment('middle')
      .setWrap(false)
      .setBorder(true, true, true, true, true, true, '#9aa0a6', SpreadsheetApp.BorderStyle.SOLID);
    sh.getRange(2, 8, 1, sisuHdr.length).setFontWeight('bold').setBackground('#e8f0fe');
    sh.getRange(2, 8, 6, 1).setFontWeight('bold').setBackground('#f1f3f4');
    sh.getRange(2, sisuEndCol, 6, 1).setFontWeight('bold').setBackground('#f8f9fa');

    var auxCellBySpec = {};
    var cfRules = [];

    partialSpecs.forEach(function (psp, pIdx) {
      var colIdx = auxStartCol + pIdx;
      var colLetter = nwA1_(2, colIdx).replace('2', '');
      auxCellBySpec[psp.subject] = '$' + colLetter + '$5';

      var parentColIdx = 9;
      for (var k = 0; k < cleanedCurriculum.length; k++) {
        if (cleanedCurriculum[k].subject === psp.parentSubject) {
          parentColIdx = 9 + k;
          break;
        }
      }
      var parentActA1 = '$' + nwA1_(5, parentColIdx).replace('5', '') + '$5';

      sh.getRange(2, colIdx).setValue(psp.subject)
        .setFontWeight('bold').setFontSize(10).setHorizontalAlignment('center').setVerticalAlignment('middle')
        .setBackground('#e8f0fe')
        .setBorder(true, true, true, true, false, false, '#9aa0a6', SpreadsheetApp.BorderStyle.SOLID);

      sh.getRange(3, colIdx, 2, 1).merge()
        .setValue(psp.parentSubject + '\n포함')
        .setFontSize(8).setFontColor('#5f6368').setHorizontalAlignment('center').setVerticalAlignment('middle')
        .setBackground('#f8f9fa')
        .setBorder(true, true, true, true, false, false, '#bdc1c6', SpreadsheetApp.BorderStyle.SOLID);

      var inputCell = sh.getRange(5, colIdx);
      inputCell.setValue(Number(psp.weeklyHours) || 0)
        .setFontWeight('bold').setFontSize(12).setFontColor('#1f3b63')
        .setHorizontalAlignment('center').setVerticalAlignment('middle')
        .setBackground('#fff8e1')
        .setBorder(true, true, true, true, false, false, '#f9ab00', SpreadsheetApp.BorderStyle.SOLID_MEDIUM)
        .setNote(psp.subject + ' 주당 시수 입력 칸 (' + psp.parentSubject + ' 시수에 포함됨)\n수업이 없는 주간은 0, 있는 주간은 1 이상을 입력하세요.');

      sh.getRange(6, colIdx).setValue('▲ 시수입력')
        .setFontSize(8).setFontWeight('bold').setFontColor('#b06000')
        .setHorizontalAlignment('center').setVerticalAlignment('top');

      cfRules.push(
        SpreadsheetApp.newConditionalFormatRule()
          .whenFormulaSatisfied('=' + inputCell.getA1Notation() + '>' + parentActA1)
          .setBackground('#fce8e6')
          .setFontColor('#cc0000')
          .setRanges([inputCell])
          .build()
      );
    });

    var dayHeaders = days.map(function (dt, idx) {
      return (dt.getMonth() + 1) + '/' + dt.getDate() + '\n(' + APP_CFG.DAYS[idx] + ')';
    });

    var subHdrA1 = '$I$2:$' + nwA1_(2, sisuEndCol - 1).replace('2', '') + '$2';
    var actValA1 = '$I$5:$' + nwA1_(5, sisuEndCol - 1).replace('5', '') + '$5';

    for (var clsIdx = 0; clsIdx < classCount; clsIdx++) {
      var bRow = 9 + Math.floor(clsIdx / 4) * 9;
      var bCol = 7 + (clsIdx % 4) * 7;
      var clsNum = clsIdx + 1;

      sh.getRange(bRow, bCol, 1, 6).setValues([[clsNum + '반'].concat(dayHeaders)])
        .setFontWeight('bold').setFontSize(9).setHorizontalAlignment('center').setVerticalAlignment('middle')
        .setBackground('#e8eef5')
        .setBorder(true, true, true, true, true, true, '#9aa0a6', SpreadsheetApp.BorderStyle.SOLID);

      var pRows = [];
      for (var p = 1; p <= 6; p++) pRows.push([p, '', '', '', '', '']);
      sh.getRange(bRow + 1, bCol, 6, 6).setValues(pRows)
        .setNumberFormat('@')
        .setFontSize(10).setHorizontalAlignment('center').setVerticalAlignment('middle')
        .setBorder(true, true, true, true, true, true, '#bdc1c6', SpreadsheetApp.BorderStyle.SOLID);
      sh.getRange(bRow + 1, bCol, 6, 1).setFontWeight('bold').setBackground('#f8f9fa');

      var dataA1 = nwA1_(bRow + 1, bCol + 1) + ':' + nwA1_(bRow + 6, bCol + 5);
      var judgeCell = sh.getRange(bRow + 7, bCol);
      judgeCell.setFormula(buildClassJudgeFormula_(dataA1, subHdrA1, actValA1, config));
      judgeCell.setFontWeight('bold').setFontSize(10).setHorizontalAlignment('center').setVerticalAlignment('middle');
      sh.getRange(bRow + 7, bCol + 1, 1, 5).merge()
        .setFontSize(9).setFontColor('#5f6368').setHorizontalAlignment('left').setVerticalAlignment('middle');
      sh.getRange(bRow + 7, bCol, 1, 6)
        .setBorder(true, true, true, true, false, false, '#9aa0a6', SpreadsheetApp.BorderStyle.SOLID);

      cfRules.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('일치').setFontColor('#0044E5').setBold(true).setRanges([judgeCell]).build());
      cfRules.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('불일치').setFontColor('#D80000').setBold(true).setRanges([judgeCell]).build());
    }

    if (cleanedSpecialists.length > 0) {
      var specStartRow = 9 + classRowsCount * 9;
      var specMetaList = cleanedSpecialists.map(function (sp, sIdx) {
        var sRow = specStartRow + Math.floor(sIdx / 4) * 9;
        var sCol = 7 + (sIdx % 4) * 7;
        var gridA1 = nwA1_(sRow + 1, sCol + 1) + ':' + nwA1_(sRow + 6, sCol + 5);
        return {
          idx: sIdx,
          subject: sp.subject,
          classLabel: sp.classLabel,
          parentSubject: sp.parentSubject || sp.subject,
          hasParent: !!sp.parentSubject,
          auxCellA1: auxCellBySpec[sp.subject] || '',
          weeklyHours: sp.weeklyHours || 0,
          row: sRow,
          col: sCol,
          gridA1: gridA1
        };
      });

      specMetaList.forEach(function (sm, sIdx) {
        var sp = cleanedSpecialists[sIdx];
        sh.getRange(sm.row, sm.col, 1, 6).setValues([[sm.subject].concat(dayHeaders)])
          .setFontWeight('bold').setFontSize(9).setHorizontalAlignment('center').setVerticalAlignment('middle')
          .setBackground('#fce8e6')
          .setBorder(true, true, true, true, true, true, '#9aa0a6', SpreadsheetApp.BorderStyle.SOLID);

        var pRows = [];
        for (var p = 1; p <= 6; p++) pRows.push([p, '', '', '', '', '']);
        sh.getRange(sm.row + 1, sm.col, 6, 6).setValues(pRows)
          .setNumberFormat('@')
          .setFontSize(10).setHorizontalAlignment('center').setVerticalAlignment('middle')
          .setBorder(true, true, true, true, true, true, '#bdc1c6', SpreadsheetApp.BorderStyle.SOLID);
        sh.getRange(sm.row + 1, sm.col, 6, 1).setFontWeight('bold').setBackground('#f8f9fa');

        if (sp.peColorMode || ttIsSpecialistPe_(sp)) {
          var bgs = peGridToHexMatrix_(config.peGrid);
          sh.getRange(sm.row + 1, sm.col + 1, 6, 5).setBackgrounds(bgs);
        }

        var judgeCell = sh.getRange(sm.row + 7, sm.col);
        judgeCell.setFormula(buildSpecialistJudgeFormula_(sm, specMetaList, cleanedCurriculum, config));
        judgeCell.setFontWeight('bold').setFontSize(10).setHorizontalAlignment('center').setVerticalAlignment('middle');
        sh.getRange(sm.row + 7, sm.col + 1, 1, 5).merge()
          .setFontSize(9).setFontColor('#5f6368').setHorizontalAlignment('left').setVerticalAlignment('middle');
        sh.getRange(sm.row + 7, sm.col, 1, 6)
          .setBorder(true, true, true, true, false, false, '#9aa0a6', SpreadsheetApp.BorderStyle.SOLID);

        cfRules.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('일치').setFontColor('#0044E5').setBold(true).setRanges([judgeCell]).build());
        cfRules.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('불일치').setFontColor('#D80000').setBold(true).setRanges([judgeCell]).build());
      });
    }

    sh.setConditionalFormatRules(cfRules);

    var autoB35 = buildDefaultB35FromTotal_(totalActualHours);
    sh.getRange(ttGetB35Row_(2), 2).setNumberFormat('@').setValue(autoB35);
    designSisuBox_(sh);

    var layout = ttScanLayout_(sh, 2, config);
    var sisuInfo = ttReadSisuInfo_(sh, 2);
    var rule = ttResolveDailyPeriods_(sh, 2, layout, sisuInfo);
    ttApplyNoClassBackgrounds_(sh, layout, rule.periods, config);
    sbEnsureSidebarButton_(sh);
    protectAllSheets(sh);

    ss.setActiveSheet(sh);
    sh.setActiveSelection('A1');
    SpreadsheetApp.flush();

    return { ok: true, createdTabName: tabName };
  } finally {
    lock.releaseLock();
  }
}

function ttApplyTimetableColumnWidths_(sh, maxRightCol) {
  for (var start = 7; start <= maxRightCol; start += 7) {
    var cellCols = Math.min(6, maxRightCol - start + 1);
    sh.setColumnWidths(start, cellCols, APP_CFG.COL_W_CELL);
    if (start + 6 <= maxRightCol) sh.setColumnWidth(start + 6, APP_CFG.COL_W_GAP);
  }
}

function applyTimetableColumnWidthsHere() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getActiveSheet();
  var hr = ttHeaderRow_(sh);
  if (hr < 0) throw new Error('주간학습안내 탭에서 실행해 주세요.');
  var layout = ttScanLayout_(sh, hr, loadAppConfig_());
  var maxRightCol = 0;
  layout.classes.concat(layout.specialists).forEach(function (b) {
    if (b.col + 5 > maxRightCol) maxRightCol = b.col + 5;
  });
  if (!maxRightCol) throw new Error('이 탭에서 시간표를 찾지 못했습니다.');
  ttApplyTimetableColumnWidths_(sh, maxRightCol);
  sh.setColumnWidth(5, APP_CFG.COL_W_NOTE);
  ss.toast('시간표 칸 열 너비를 ' + APP_CFG.COL_W_CELL + ', 비고(E열)를 ' + APP_CFG.COL_W_NOTE + '으로 맞췄습니다.', '열 너비', 4);
}

function peGridToHexMatrix_(peGrid) {
  var src = Array.isArray(peGrid) && peGrid.length === 6 ? peGrid : getDefaultPeGrid_();
  var out = [];
  for (var p = 0; p < 6; p++) {
    var row = [];
    for (var d = 0; d < 5; d++) {
      var kind = src[p] ? src[p][d] : '';
      if (kind === 'blue') row.push(APP_CFG.COLORS.PE_SKY_BG);
      else if (kind === 'red') row.push(APP_CFG.COLORS.PE_PINK_BG);
      else row.push('#ffffff');
    }
    out.push(row);
  }
  return out;
}

function applyPeGridToActiveSheet(peGrid) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getActiveSheet();
  var config = loadAppConfig_();
  var hr = ttHeaderRow_(sh);
  if (hr < 0) throw new Error('주간학습안내 탭에서 실행해 주세요.');

  var layout = ttScanLayout_(sh, hr, config);
  var peBlocks = [];
  (config.specialists || []).forEach(function (sp) {
    if (sp.peColorMode || ttIsSpecialistPe_(sp)) {
      var list = layout.specialistsBySubj[ttNorm_(sp.subject)] || [];
      list.forEach(function (b) { peBlocks.push(b); });
    }
  });
  if (!peBlocks.length) throw new Error('현재 시트에서 체육(또는 체육(전)) 시간표를 찾지 못했습니다.');

  var sisuInfo = ttReadSisuInfo_(sh, hr);
  var rule = ttResolveDailyPeriods_(sh, hr, layout, sisuInfo);
  if (rule.b35Invalid) throw new Error(ttB35InvalidMsg_(rule));
  var allowedPeriods = rule.periods;
  var hexMatrix = peGridToHexMatrix_(peGrid);

  var peMaps = ttBuildSpecialistMaps_(config);
  var clsColorA1 = {};
  peBlocks.forEach(function (pb) {
    var pbSpec = peMaps.bySpecHeader[pb.subj] || {};
    var pbLabel = ttNorm_(pbSpec.classLabel) || ttNorm_(pbSpec.subject) || pb.subj;
    var rng = sh.getRange(pb.row + 1, pb.col + 1, 6, 5);
    var vals = rng.getDisplayValues();
    var bgs = [];
    var fColors = [];

    for (var p = 0; p < 6; p++) {
      var bgRow = [];
      var fcRow = [];
      for (var d = 0; d < 5; d++) {
        if (p >= allowedPeriods[d]) {
          bgRow.push(APP_CFG.COLORS.NO_CLASS_BG);
          fcRow.push(APP_CFG.COLORS.DEFAULT);
        } else {
          var bg = hexMatrix[p][d];
          var kind = peGrid[p] ? peGrid[p][d] : '';
          var fc = kind === 'blue' ? APP_CFG.COLORS.PE_BLUE : (kind === 'red' ? APP_CFG.COLORS.PE_RED : APP_CFG.COLORS.DEFAULT);
          bgRow.push(bg);
          fcRow.push(fc);

          var cList = ttParseClassNumList_(vals[p][d]);
          cList.forEach(function (cNum) {
            var cb = layout.classesByNum[cNum];
            if (!cb) return;
            var clsVal = ttNormalizeSubject_(ttGetLayoutVal_(layout, cb.row + 1 + p, cb.col + 1 + d));
            if (clsVal && clsVal === pbLabel) {
              (clsColorA1[fc] = clsColorA1[fc] || []).push(nwA1_(cb.row + 1 + p, cb.col + 1 + d));
            }
          });
        }
      }
      bgs.push(bgRow);
      fColors.push(fcRow);
    }
    rng.setBackgrounds(bgs).setFontColors(fColors);
  });
  Object.keys(clsColorA1).forEach(function (fc) { sh.getRangeList(clsColorA1[fc]).setFontColor(fc); });

  SpreadsheetApp.flush();
  ss.toast('현재 탭의 체육 강당(파랑)·운동장(빨강) 시간표 색상을 반영했습니다.', '체육 시간표 반영', 4);
  return getInitialAppState();
}

function pickAvailableColor_(usedMap, subjectName) {
  var preset = SUBJECT_COLOR_PRESETS[subjectName];
  if (preset && preset !== '#000000' && !usedMap[preset]) return preset;
  for (var i = 0; i < UNIQUE_COLOR_PALETTE.length; i++) {
    if (!usedMap[UNIQUE_COLOR_PALETTE[i]]) return UNIQUE_COLOR_PALETTE[i];
  }

  var n = Object.keys(usedMap).length;
  var hx = function (v) { return ('0' + (v % 150).toString(16)).slice(-2); };
  return '#' + hx(40 + n * 67) + hx(20 + n * 101) + hx(60 + n * 43);
}

function buildDefaultB35FromTotal_(total) {
  var t = Math.max(0, Math.min(30, Math.round(Number(total) || 29)));
  var base = Math.floor(t / 5);
  var rem = t % 5;
  var arr = [base, base, base, base, base];
  var order = [0, 1, 3, 4, 2];
  for (var i = 0; i < rem; i++) arr[order[i]]++;
  return arr.join('');
}

function buildClassJudgeFormula_(dataA1, subHdrA1, actValA1, config) {

  var forFormula = function (w) { return ttRegexEscape_(w).replace(/"/g, '""'); };
  var ccWords = String(config.changcheKeywords || '자율,동아리,진로,창체')
    .split(',').map(function (s) { return ttNorm_(s); }).filter(Boolean).map(forFormula);
  var exWords = String(config.excludeKeywords || '방학,휴업,휴일')
    .split(',').map(function (s) { return ttNorm_(s); }).filter(Boolean).map(forFormula);

  var ccRe = '^(' + (ccWords.length ? ccWords.join('|') : '창체') + ')$';
  var exRe = '^(' + (exWords.length ? exWords.join('|') : '휴일') + ')$';

  return '=LET(' +
    'rawRng,' + dataA1 + ',' +
    'subHdr,' + subHdrA1 + ',' +
    'actVal,' + actValA1 + ',' +
    'exRe,"' + exRe + '",' +
    'ccRe,"' + ccRe + '",' +
    'cln,MAP(rawRng,LAMBDA(x,REGEXREPLACE(REGEXREPLACE(TRIM(TO_TEXT(x)),"\\s*\\([^)]*\\)",""),"\\s+",""))),' +
    'filled,SUMPRODUCT((cln<>"")*(NOT(REGEXMATCH(cln,exRe)))),' +
    'reqTot,SUM(actVal),' +
    'mapped,MAP(cln,LAMBDA(x,IF(x="","",IF(REGEXMATCH(x,ccRe),"창체",x)))),' +
    'diffs,BYCOL(subHdr,LAMBDA(hdr,LET(sn,REGEXREPLACE(TO_TEXT(hdr),"\\s+",""),rq,INDEX(actVal,1,COLUMN(hdr)-COLUMN(INDEX(subHdr,1,1))+1),cnt,SUMPRODUCT(--(mapped=sn)),df,cnt-rq,IF(df>0,sn&" "&df&"초과",IF(df<0,sn&" "&ABS(df)&"부족",""))))),' +
    'unk,SUMPRODUCT((mapped<>"")*(NOT(REGEXMATCH(mapped,exRe)))*(ISNA(MATCH(mapped,subHdr,0)))),' +
    'rsn,IF(filled<reqTot,"작성중("&(reqTot-filled)&"칸 남음)",IF(unk>0,"확인필요("&unk&"칸)",TEXTJOIN(", ",TRUE,diffs))),' +
    'HSTACK(IF(rsn="","일치","불일치"),rsn))';
}

function buildSpecialistJudgeFormula_(sm, allSpecMeta, currList, config) {
  var grade = Number(config.grade) || 5;
  var classCount = Number(config.classCount) || 7;
  var clsTokens = [];
  for (var c = 1; c <= classCount; c++) clsTokens.push('"' + grade + '-' + c + '"');
  var clsArrExpr = '{' + clsTokens.join(';') + '}';

  var targetSubj = sm.parentSubject || sm.subject;
  var targetColIdx = 9;
  for (var i = 0; i < currList.length; i++) {
    if (ttNorm_(currList[i].subject) === targetSubj) {
      targetColIdx = 9 + i;
      break;
    }
  }
  var reqExpr = sm.auxCellA1
    ? sm.auxCellA1
    : (sm.weeklyHours > 0 ? String(sm.weeklyHours) : ('$' + nwA1_(5, targetColIdx).replace('5', '') + '$5'));

  var groupBlocks = sm.hasParent
    ? [sm]
    : allSpecMeta.filter(function (m) { return m.parentSubject === targetSubj; });
  var otherBlocks = allSpecMeta.filter(function (m) { return m.subject !== sm.subject; });

  var cellPattern = '^' + grade + '-[0-9]+(/' + grade + '-[0-9]+)*$';
  var countExprParts = groupBlocks.map(function (gb) {
    return 'SUMPRODUCT(--(REGEXMATCH("/"&TO_TEXT(' + gb.gridA1 + ')&"/","/"&cls&"/")))';
  });
  var totalFilledParts = groupBlocks.map(function (gb) {
    return 'SUMPRODUCT((REGEXMATCH(TO_TEXT(' + gb.gridA1 + '),"' + cellPattern + '"))*(LEN(TO_TEXT(' + gb.gridA1 + '))-LEN(SUBSTITUTE(TO_TEXT(' + gb.gridA1 + '),"/",""))+1))';
  });
  var ovlParts = otherBlocks.map(function (ob) {

    return 'SUMPRODUCT((REGEXMATCH(TO_TEXT(' + sm.gridA1 + '),"' + cellPattern + '"))*IFERROR(REGEXMATCH("/"&TO_TEXT(' + ob.gridA1 + ')&"/","/("&SUBSTITUTE(TO_TEXT(' + sm.gridA1 + '),"/","|")&")/"),FALSE))';
  });
  var ovlExpr = ovlParts.length ? ovlParts.join('+') : '0';

  return '=LET(' +
    'clsList,' + clsArrExpr + ',' +
    'reqVal,N(' + reqExpr + '),' +
    'ovlCnt,' + ovlExpr + ',' +
    'totFill,' + totalFilledParts.join('+') + ',' +
    'totReq,reqVal*' + classCount + ',' +
    'diffs,MAP(clsList,LAMBDA(cls,LET(cnt,' + countExprParts.join('+') + ',df,cnt-reqVal,IF(df>0,cls&" "&df&"초과",IF(df<0,cls&" "&ABS(df)&"부족",""))))),' +
    'rsnCnt,IF(totReq=0,IF(totFill>0,TEXTJOIN(", ",TRUE,diffs),""),IF(totFill=0,"미입력",IF(totFill<totReq,"작성중("&(totReq-totFill)&"칸 남음)",TEXTJOIN(", ",TRUE,diffs)))),' +
    'rsnOvl,IF(ovlCnt>0,"다른 전담과 "&ovlCnt&"칸 겹침",""),' +
    'rsn,TEXTJOIN(" / ",TRUE,rsnOvl,rsnCnt),' +
    'HSTACK(IF(rsn="","일치","불일치"),rsn))';
}

function setupTrigger() {
  var ss = SpreadsheetApp.getActive();
  ScriptApp.getProjectTriggers()
    .filter(function (t) { return t.getHandlerFunction() === 'onSheetChange'; })
    .forEach(function (t) { ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('onSheetChange').forSpreadsheet(ss).onChange().create();
  protectAllSheets();
}

function onSheetChange(e) {
  if (e && e.changeType && e.changeType !== 'INSERT_GRID' && e.changeType !== 'OTHER') return;
  protectAllSheets();
}

function protectAllSheets(onlySheet) {
  var ss = SpreadsheetApp.getActive();
  var me = Session.getEffectiveUser();

  (onlySheet && typeof onlySheet.getSheetId === 'function' ? [onlySheet] : ss.getSheets()).forEach(function (sheet) {
    var cells = sheet.createTextFinder(APP_CFG.JUDGE_MARK).matchFormulaText(true).findAll();
    if (!cells.length) return;

    var protectedA1 = {};
    sheet.getProtections(SpreadsheetApp.ProtectionType.RANGE).forEach(function (p) {
      try { protectedA1[p.getRange().getA1Notation()] = true; } catch (e) {}
    });

    cells.forEach(function (cell) {
      var target = cell.offset(0, 0, 1, 2);
      if (protectedA1[target.getA1Notation()]) return;
      try {
        var p = target.protect().setDescription(APP_CFG.JUDGE_DESC);
        p.addEditor(me);
        p.removeEditors(p.getEditors());
        if (p.canDomainEdit()) p.setDomainEdit(false);
      } catch (e) {}
    });
  });
}

function onEdit(e) {
  if (!e || !e.range) return;
  var sheet = e.range.getSheet();
  if (!sheet || sheet.getName().charAt(0) === '_') return;

  var r1 = e.range.getRow();
  var c1 = e.range.getColumn();
  var numR = e.range.getNumRows();
  var numC = e.range.getNumColumns();
  var r2 = r1 + numR - 1;
  var c2 = c1 + numC - 1;

  if (c2 < 6 && !(c1 <= 2 && c2 >= 2 && r1 <= ttGetB35Row_(8) && r2 >= ttGetB35Row_(1))) return;

  var hr = ttHeaderRow_(sheet);
  if (hr < 0) return;

  var b35Row = ttGetB35Row_(hr);
  var touchesB35 = (c1 <= 2 && c2 >= 2 && r1 <= b35Row && r2 >= b35Row);
  var touchesSisu = (r1 <= hr + 8 && r2 >= hr && c2 >= 6 && c1 <= 30);
  var touchesGrid = !(r2 <= hr || r1 > hr + 80 || c2 < 7 || c1 > 40);
  if (!touchesB35 && !touchesSisu && !touchesGrid) return;

  var config = loadAppConfig_();

  if (touchesB35 || touchesSisu) {
    var sisuInfo = ttReadSisuInfo_(sheet, hr);
    ttEvaluateB35AndMarkC35_(sheet, hr, sisuInfo);
    if (touchesB35) {
      var b35Layout = ttScanLayout_(sheet, hr, config);
      var rule = (b35Layout.classes.length || b35Layout.specialists.length)
        ? ttResolveDailyPeriods_(sheet, hr, b35Layout, sisuInfo) : null;

      if (rule && rule.hasB35) {

        var clr = ttApplyNoClassBackgrounds_(sheet, b35Layout, rule.periods, config, rule.hasB35);
        if (clr && (clr.cls || clr.spec)) {
          try {
            SpreadsheetApp.getActiveSpreadsheet().toast(
              '수업이 없는 교시에 남아 있던 내용을 지웠습니다. (학급 ' + clr.cls + '칸, 전담 ' + clr.spec + '칸)',
              '시간표 정리', 5);
          } catch (te) {}
        }
      }
    }
  }

  if (!touchesGrid) return;
  if (numR * numC > 600) return;

  var layout = ttScanLayout_(sheet, hr, config);
  if (!layout.classes.length && !layout.specialists.length) return;

  var editedVals = e.range.getDisplayValues();
  var singleCell = (numR === 1 && numC === 1);
  var oldVal = singleCell && e.oldValue != null ? String(e.oldValue) : '';

  var startDr = Math.max(0, (hr + 1) - r1);
  var endDr = Math.min(numR - 1, (hr + 80) - r1);
  var startDc = Math.max(0, 7 - c1);
  var endDc = Math.min(numC - 1, 40 - c1);
  var touchedTimetable = false;

  for (var dr = startDr; dr <= endDr; dr++) {
    for (var dc = startDc; dc <= endDc; dc++) {
      var r = r1 + dr;
      var c = c1 + dc;
      var newVal = String(editedVals[dr][dc] || '').replace(/\r/g, '').trim();

      var clsHit = ttFindHitBlock_(layout.classes, r, c);
      if (clsHit) {
        touchedTimetable = true;
        ttHandleClassCellEdit_(sheet, layout, clsHit, r, c, newVal, singleCell ? oldVal : '', config);
        continue;
      }

      var specHit = ttFindHitBlock_(layout.specialists, r, c);
      if (specHit) {
        touchedTimetable = true;
        ttHandleSpecCellEdit_(sheet, layout, specHit, r, c, newVal, singleCell ? oldVal : '', config);
      }
    }
  }

  if (touchedTimetable && ttHasShortageBackup_(sheet)) {
    layout.specialists.forEach(function (sb) {
      ttRestoreSpecialistJudgment_(sheet, sb);
    });
  }
}

function ttHasShortageBackup_(sheet) {
  var prefix = 'TT_FX_' + sheet.getSheetId() + '_';
  return PropertiesService.getDocumentProperties().getKeys().some(function (k) { return k.indexOf(prefix) === 0; });
}

function ttHandleClassCellEdit_(sheet, layout, hit, r, c, newVal, oldVal, config) {
  var subj = ttNormalizeSubject_(newVal);
  var oldSubj = ttNormalizeSubject_(oldVal);
  var clsNum = hit.block.cls;
  var p = hit.period;
  var d = hit.day;
  var cell = sheet.getRange(r, c);

  var maps = ttBuildSpecialistMaps_(config);
  var byClassLabel = maps.byClassLabel;

  if (oldSubj) {
    if (oldSubj !== subj && byClassLabel[oldSubj]) {
      var oldMeta = byClassLabel[oldSubj];
      ttClearSpecEntryIfMatch_(sheet, layout, ttNorm_(oldMeta.subject), p, d, clsNum, ttSpecFontColorArg_(oldMeta));
    }
  } else {
    Object.keys(byClassLabel).forEach(function (cl) {
      if (cl !== subj) {
        var m = byClassLabel[cl];
        ttClearSpecEntryIfMatch_(sheet, layout, ttNorm_(m.subject), p, d, clsNum, ttSpecFontColorArg_(m));
      }
    });
  }

  var specMeta = byClassLabel[subj];
  if (specMeta) {
    var specSubj = ttNorm_(specMeta.subject);
    var cLabel = ttNorm_(specMeta.classLabel) || specSubj;
    var fontColor = specMeta.color || APP_CFG.COLORS.DEFAULT;
    var specBlocks = layout.specialistsBySubj[specSubj] || [];

    var isHomeroomPe = !!specMeta.peColorMode && !ttIsSpecialistPe_(specMeta);
    var bgKind = '';
    if ((specMeta.peColorMode || ttIsSpecialistPe_(specMeta)) && specBlocks.length > 0) {
      var peCell = sheet.getRange(specBlocks[0].row + 1 + p, specBlocks[0].col + 1 + d);
      bgKind = ttClassifyBgColor_(peCell.getBackground());
      if (bgKind === 'red') fontColor = APP_CFG.COLORS.PE_RED;
      else if (bgKind === 'blue') fontColor = APP_CFG.COLORS.PE_BLUE;
    }

    cell.setFontColor(fontColor);

    if (specBlocks.length > 0) {
      var slotGrid = ttNormalizeSlotGrid_(specMeta);
      var maxCap = (slotGrid[p] && Number(slotGrid[p][d]) === 2) ? 2 : 1;

      var firstVal = ttGetLayoutVal_(layout, specBlocks[0].row + 1 + p, specBlocks[0].col + 1 + d);
      var existingList = ttParseClassNumList_(firstVal);

      var overCap = false;
      if (existingList.indexOf(clsNum) < 0 && isHomeroomPe) {
        if (bgKind && existingList.length >= maxCap) overCap = true;
        existingList.push(clsNum);
      } else if (existingList.indexOf(clsNum) < 0) {

        while (existingList.length >= maxCap) {
          var evictedCls = existingList.shift();
          var evictedBlock = layout.classesByNum[evictedCls];
          if (evictedBlock) {
            var evR = evictedBlock.row + 1 + p;
            var evC = evictedBlock.col + 1 + d;
            var evCell = sheet.getRange(evR, evC);
            var evSubj = ttNormalizeSubject_(evCell.getDisplayValue());
            if (evSubj === cLabel || evSubj === specSubj) {
              evCell.clearContent().setFontColor(APP_CFG.COLORS.DEFAULT);
              ttSetLayoutCell_(layout, evR, evC, '', APP_CFG.COLORS.DEFAULT);
            }
          }
        }
        existingList.push(clsNum);
      }

      specBlocks.forEach(function (sb) {
        var target = sheet.getRange(sb.row + 1 + p, sb.col + 1 + d);
        var formatted = ttFormatSpecCell_(sheet, target, existingList, layout.gradePrefix, fontColor);
        ttSetLayoutCell_(layout, sb.row + 1 + p, sb.col + 1 + d, formatted, fontColor);
      });
      if (overCap) {
        try {
          SpreadsheetApp.getActiveSpreadsheet().toast(
            APP_CFG.DAYS[d] + '요일 ' + (p + 1) + '교시 ' + (bgKind === 'blue' ? '강당' : '운동장') + ' 정원(' + maxCap + '반)을 넘었습니다: ' +
            existingList.map(function (n) { return layout.gradePrefix + n; }).join('/') +
            '\n다른 시간으로 옮기거나, 교실 체육이면 체육 표 그 칸의 바탕색을 지워 주세요.', '⚠ 체육 정원 초과', 10);
        } catch (te) {}
      }
    }
  } else if (subj.indexOf('동아리') >= 0) {
    cell.setFontColor(APP_CFG.COLORS.DONGARI_PURPLE);
  } else {
    cell.setFontColor(APP_CFG.COLORS.DEFAULT);
  }
}

function ttHandleSpecCellEdit_(sheet, layout, hit, r, c, newVal, oldVal, config) {
  var specSubj = hit.block.subj;
  var maps = ttBuildSpecialistMaps_(config);
  var specMeta = maps.bySpecHeader[specSubj] || {};
  var targetClassText = ttNorm_(specMeta.classLabel) || specSubj;

  var p = hit.period;
  var d = hit.day;
  var cell = sheet.getRange(r, c);

  var newClsList = ttParseClassNumList_(newVal);
  var oldClsList = ttParseClassNumList_(oldVal);

  if (oldClsList.length > 0) {
    oldClsList.forEach(function (oc) {
      if (newClsList.indexOf(oc) >= 0) return;
      var oldClsBlock = layout.classesByNum[oc];
      if (oldClsBlock) {
        var oldTarget = sheet.getRange(oldClsBlock.row + 1 + p, oldClsBlock.col + 1 + d);
        if (ttNormalizeSubject_(oldTarget.getDisplayValue()) === targetClassText) {
          oldTarget.clearContent().setFontColor(APP_CFG.COLORS.DEFAULT);
          ttSetLayoutCell_(layout, oldClsBlock.row + 1 + p, oldClsBlock.col + 1 + d, '', APP_CFG.COLORS.DEFAULT);
        }
      }
    });
  } else {
    var activeCls = {};
    (layout.specialistsBySubj[specSubj] || []).forEach(function (sb) {
      var v = (sb.row + 1 + p === r && sb.col + 1 + d === c)
        ? newVal
        : ttGetLayoutVal_(layout, sb.row + 1 + p, sb.col + 1 + d);
      ttParseClassNumList_(v).forEach(function (cn) { activeCls[cn] = true; });
    });

    layout.classes.forEach(function (cb) {
      if (activeCls[cb.cls]) return;
      var cr = cb.row + 1 + p;
      var cc = cb.col + 1 + d;
      if (ttNormalizeSubject_(ttGetLayoutVal_(layout, cr, cc)) !== targetClassText) return;

      var target = sheet.getRange(cr, cc);
      target.clearContent().setFontColor(APP_CFG.COLORS.DEFAULT);
      ttSetLayoutCell_(layout, cr, cc, '', APP_CFG.COLORS.DEFAULT);
    });
  }

  if (!newClsList.length) {
    cell.setFontColor(APP_CFG.COLORS.DEFAULT).setFontSize(10);
    ttSetLayoutCell_(layout, r, c, '', APP_CFG.COLORS.DEFAULT);
    return;
  }

  var fontColor = specMeta.color || APP_CFG.COLORS.DEFAULT;
  if (specMeta.peColorMode || ttIsSpecialistPe_(specMeta)) {
    var bgKind = ttClassifyBgColor_(cell.getBackground());
    if (bgKind === 'red') fontColor = APP_CFG.COLORS.PE_RED;
    else if (bgKind === 'blue') fontColor = APP_CFG.COLORS.PE_BLUE;
  }

  var formatted = ttFormatSpecCell_(sheet, cell, newClsList, layout.gradePrefix, fontColor);
  ttSetLayoutCell_(layout, r, c, formatted, fontColor);

  newClsList.forEach(function (clsNum) {
    var clsBlock = layout.classesByNum[clsNum];
    if (clsBlock) {

      var prevLabel = ttNormalizeSubject_(ttGetLayoutVal_(layout, clsBlock.row + 1 + p, clsBlock.col + 1 + d));
      var prevMeta = prevLabel && prevLabel !== targetClassText ? maps.byClassLabel[prevLabel] : null;
      if (prevMeta && ttNorm_(prevMeta.subject) !== specSubj) {
        ttClearSpecEntryIfMatch_(sheet, layout, ttNorm_(prevMeta.subject), p, d, clsNum, ttSpecFontColorArg_(prevMeta));
      }
      var targetCell = sheet.getRange(clsBlock.row + 1 + p, clsBlock.col + 1 + d);
      if (prevLabel === targetClassText) {

        targetCell.setFontColor(fontColor);
        ttSetLayoutCell_(layout, clsBlock.row + 1 + p, clsBlock.col + 1 + d,
          ttGetLayoutVal_(layout, clsBlock.row + 1 + p, clsBlock.col + 1 + d), fontColor);
      } else {
        targetCell.setValue(targetClassText);
        targetCell.setFontColor(fontColor);
        ttSetLayoutCell_(layout, clsBlock.row + 1 + p, clsBlock.col + 1 + d, targetClassText, fontColor);
      }
    }
  });
}

function autoAssignSpecialistTimetable() {
  var tStart = Date.now();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getActiveSheet();
  var config = loadAppConfig_();

  if (!config.specialists || !config.specialists.length) {
    throw new Error('설정된 전담과목이 없습니다. 저학년 등 전담이 없는 경우 바로 [학급시간표 임의 배치]를 눌러 주세요.');
  }

  var hr = ttHeaderRow_(sheet);
  if (hr < 0) throw new Error('주간학습안내 탭에서 실행해 주세요.');

  var layout = ttScanLayout_(sheet, hr, config);
  if (!layout.classes.length) throw new Error('학급 시간표를 찾지 못했습니다.');

  var sisuInfo = ttReadSisuInfo_(sheet, hr);
  if (!sisuInfo) throw new Error('시수계의 실시 행을 찾지 못했습니다.');
  var sisu = sisuInfo.counts;
  var auxSisuMap = ttReadAuxSpecialistSisu_(sheet, hr);

  var schedRule = ttResolveDailyPeriods_(sheet, hr, layout, sisuInfo);
  if (schedRule.b35Invalid) throw new Error(ttB35InvalidMsg_(schedRule));
  ttApplyNoClassBackgrounds_(sheet, layout, schedRule.periods, config);

  if (schedRule.hasB35 && !schedRule.isMatch) {
    throw new Error('B' + schedRule.b35Row + ' 수업시수 합계(' + schedRule.b35Sum + ')와 실시 합계(' + schedRule.sisuTotal + ')가 일치하지 않습니다.');
  }

  var allowedPeriods = schedRule.periods;
  var lunchAfter = Number(config.lunchAfterPeriod) || (Number(config.grade) <= 3 ? 3 : 4);
  var classNums = layout.classes.map(function (cb) { return cb.cls; }).sort(function (a, b) { return Number(a) - Number(b); });

  var homeroomPeSpecs = [];
  var cycleSpecs = [];
  config.specialists.forEach(function (sp) {
    var targetK = ttResolveSpecialistWeeklyHours_(sp, sisu, auxSisuMap);
    if (targetK <= 0) {
      (layout.specialistsBySubj[ttNorm_(sp.subject)] || []).forEach(function (sb) {
        ttRestoreSpecialistJudgment_(sheet, sb);
      });
      return;
    }
    if (sp.peColorMode && !ttIsSpecialistPe_(sp)) homeroomPeSpecs.push(sp);
    else cycleSpecs.push(sp);
  });

  var maps = ttBuildSpecialistMaps_(config);
  var classGrid = {};
  var classValMat = {};
  var classColorMat = {};
  var classDirty = {};
  var specBusy = {};
  var validSpecByClassSlot = {};

  classNums.forEach(function (c) {
    validSpecByClassSlot[c] = [];
    for (var p0 = 0; p0 < 6; p0++) validSpecByClassSlot[c].push(['', '', '', '', '']);
  });

  var specBlockCache = {};
  var preSubjBySlot = {};
  (config.specialists || []).forEach(function (sp) {
    var s = ttNorm_(sp.subject);
    var cLabel = ttNorm_(sp.classLabel) || s;
    specBlockCache[s] = [];
    (layout.specialistsBySubj[s] || []).forEach(function (sb) {
      var rng = sheet.getRange(sb.row + 1, sb.col + 1, 6, 5);
      var vals = ttLayoutSlice_(sheet, layout, 'vals', sb.row + 1, sb.col + 1, 6, 5);
      var fCols = ttLayoutSlice_(sheet, layout, 'colors', sb.row + 1, sb.col + 1, 6, 5);
      var bgs = ttLayoutSlice_(sheet, layout, 'bgs', sb.row + 1, sb.col + 1, 6, 5);
      specBlockCache[s].push({ block: sb, rng: rng, vals: vals, fCols: fCols, bgs: bgs });

      for (var p = 0; p < 6; p++) {
        for (var d = 0; d < 5; d++) {
          var preList = ttParseClassNumList_(vals[p][d]);
          preList.forEach(function (clsNum) {
            if (validSpecByClassSlot[clsNum] && p < allowedPeriods[d]) {
              validSpecByClassSlot[clsNum][p][d] = cLabel;
              var slotKey = clsNum + '|' + p + '|' + d;
              var subjList = preSubjBySlot[slotKey] || (preSubjBySlot[slotKey] = []);
              if (subjList.indexOf(s) < 0) subjList.push(s);
            }
          });
        }
      }
    });
  });

  var preOverlapMsgs = [];
  Object.keys(preSubjBySlot).forEach(function (k) {
    var subjList = preSubjBySlot[k];
    if (subjList.length < 2) return;
    var parts = k.split('|');
    preOverlapMsgs.push(layout.gradePrefix + parts[0] + ' ' + APP_CFG.DAYS[+parts[2]] + '요일 ' + (+parts[1] + 1) + '교시 (' + subjList.join(', ') + ')');
  });
  if (preOverlapMsgs.length) {
    preOverlapMsgs.sort();
    throw new Error('같은 반이 같은 시간에 두 전담표에 미리 적혀 있습니다.\n• ' + preOverlapMsgs.join('\n• ') +
      '\n\n한쪽 전담표에서 그 반을 지운 뒤 다시 실행해 주세요.');
  }

  layout.classes.forEach(function (cb) {
    classGrid[cb.cls] = [];
    specBusy[cb.cls] = [];
    classDirty[cb.cls] = false;
    var vals = ttLayoutSlice_(sheet, layout, 'vals', cb.row + 1, cb.col + 1, 6, 5);
    var fCols = ttLayoutSlice_(sheet, layout, 'colors', cb.row + 1, cb.col + 1, 6, 5);
    classValMat[cb.cls] = vals;
    classColorMat[cb.cls] = fCols;

    for (var p = 0; p < 6; p++) {
      classGrid[cb.cls][p] = [];
      specBusy[cb.cls][p] = [false, false, false, false, false];
      for (var d = 0; d < 5; d++) {
        var v = ttNormalizeSubject_(vals[p][d]);
        if (maps.byClassLabel[v]) {
          var expected = validSpecByClassSlot[cb.cls] ? validSpecByClassSlot[cb.cls][p][d] : '';
          if (expected === v) {
            classGrid[cb.cls][p][d] = v;
            specBusy[cb.cls][p][d] = true;
          } else {
            vals[p][d] = '';
            fCols[p][d] = APP_CFG.COLORS.DEFAULT;
            classGrid[cb.cls][p][d] = '';
            classDirty[cb.cls] = true;
          }
        } else {
          classGrid[cb.cls][p][d] = v;
        }
      }
    }
  });

  var tRead = Date.now();
  var subjects = cycleSpecs.map(function (sp) { return ttNorm_(sp.subject); });
  var specRuleBySubj = {};
  cycleSpecs.forEach(function (sp) { specRuleBySubj[ttNorm_(sp.subject)] = sp; });

  var exWordSet = {};
  String(config.excludeKeywords || '방학,휴업,휴일').split(',').forEach(function (w) {
    var k = ttNorm_(w); if (k) exWordSet[k] = true;
  });
  var specBlocked = {};
  var fixedGrids = {};
  var peKindGrids = {};
  var overAssignedMsgs = [];
  var invalidPeriodMsgs = [];

  subjects.forEach(function (s) {
    var sp = specRuleBySubj[s];
    var cLabel = ttNorm_(sp.classLabel) || s;
    var isSpecPe = ttIsSpecialistPe_(sp);
    var defaultColor = sp.color || APP_CFG.COLORS.DEFAULT;
    var K = ttResolveSpecialistWeeklyHours_(sp, sisu, auxSisuMap);

    specBlocked[s] = [];
    fixedGrids[s] = [];
    peKindGrids[s] = [];
    for (var p = 0; p < 6; p++) {
      specBlocked[s].push([false, false, false, false, false]);
      fixedGrids[s].push([[], [], [], [], []]);
      peKindGrids[s].push(['', '', '', '', '']);
    }

    (specBlockCache[s] || []).forEach(function (sbObj) {
      var vals = sbObj.vals;
      var bgs = sbObj.bgs;

      for (var p2 = 0; p2 < 6; p2++) {
        for (var d2 = 0; d2 < 5; d2++) {
          if (isSpecPe && bgs) {
            peKindGrids[s][p2][d2] = ttClassifyBgColor_(bgs[p2][d2]);
          }
          var rawCell = String(vals[p2][d2] || '').trim();
          if (!rawCell) continue;
          var preList = ttParseClassNumList_(rawCell);
          if (!preList.length) {
            specBlocked[s][p2][d2] = true;
          } else {
            if (p2 >= allowedPeriods[d2]) {
              invalidPeriodMsgs.push(s + ' ' + APP_CFG.DAYS[d2] + '요일 ' + (p2 + 1) + '교시 (' + rawCell + ')');
              continue;
            }
            var cellColor = defaultColor;
            if (isSpecPe) {
              var knd = peKindGrids[s][p2][d2];
              cellColor = knd === 'blue' ? APP_CFG.COLORS.PE_BLUE : (knd === 'red' ? APP_CFG.COLORS.PE_RED : APP_CFG.COLORS.DEFAULT);
            }
            preList.forEach(function (clsNum) {
              if (classNums.indexOf(clsNum) < 0) return;
              if (fixedGrids[s][p2][d2].indexOf(clsNum) < 0) {
                fixedGrids[s][p2][d2].push(clsNum);
              }
              specBusy[clsNum][p2][d2] = true;
              if (classValMat[clsNum]) {

                var curCv = classGrid[clsNum][p2][d2];
                if (!curCv || (!maps.byClassLabel[curCv] && !exWordSet[curCv.replace(/\([^)]*\)/g, '')])) {
                  classValMat[clsNum][p2][d2] = cLabel;
                  classColorMat[clsNum][p2][d2] = cellColor;
                  classGrid[clsNum][p2][d2] = cLabel;
                  classDirty[clsNum] = true;
                } else if (classGrid[clsNum][p2][d2] === cLabel && classColorMat[clsNum][p2][d2] !== cellColor) {
                  classColorMat[clsNum][p2][d2] = cellColor;
                  classDirty[clsNum] = true;
                }
              }
            });
            fixedGrids[s][p2][d2].sort(function (a, b) { return Number(a) - Number(b); });
          }
        }
      }
    });

    var preCountByCls = {};
    classNums.forEach(function (c) { preCountByCls[c] = 0; });
    for (var p4 = 0; p4 < 6; p4++) {
      for (var d4 = 0; d4 < 5; d4++) {
        fixedGrids[s][p4][d4].forEach(function (c) {
          if (preCountByCls[c] != null) preCountByCls[c]++;
        });
      }
    }
    classNums.forEach(function (c) {
      if (preCountByCls[c] > K) {
        overAssignedMsgs.push(layout.gradePrefix + c + ' ' + s + '(' + preCountByCls[c] + '/' + K + '시간)');
      }
    });
  });

  if (invalidPeriodMsgs.length > 0) {
    throw new Error('수업이 없는 교시(회색 칸)에 전담이 입력되어 있습니다.\n• ' + invalidPeriodMsgs.join('\n• ') + '\n\n해당 칸을 비운 뒤 다시 실행해 주세요.');
  }
  if (overAssignedMsgs.length > 0) {
    throw new Error('이미 배정된 전담 시수가 주당 기준 시수를 초과했습니다.\n• ' + overAssignedMsgs.join('\n• ') + '\n\n초과된 칸을 지우거나 [전담시간표 삭제] 후 다시 실행해 주세요.');
  }

  var solution = null;
  var tSolveStart = Date.now();
  var tSolveEnd = tSolveStart;
  if (subjects.length > 0) {
    for (var attempt = 0; attempt < 75; attempt++) {

      var enforceMinDaily = attempt < 30;
      var allow6thPeriod = attempt >= 45;
      var relaxNoGap = attempt >= 60;
      var relaxBalance = attempt >= 60;

      var cand = ttSolveConfiguredSpecialists_(
        subjects, specRuleBySubj, sisu, auxSisuMap, classNums, classGrid, allowedPeriods,
        specBlocked, fixedGrids, peKindGrids,
        enforceMinDaily, allow6thPeriod, relaxNoGap, relaxBalance, lunchAfter
      );
      if (cand) { solution = cand; break; }
    }

    tSolveEnd = Date.now();
    if (!solution) {
      subjects.forEach(function (s) {
        (layout.specialistsBySubj[s] || []).forEach(function (sb) { ttMarkSpecialistShortage_(sheet, sb); });
      });
      SpreadsheetApp.flush();
      throw new Error('전담 조건(1~' + classNums.length + '반 사이클·일일 차시 균등·6차시 확장) 및 기존 고정 시간표와 겹쳐 배정할 수 없습니다. 판정 란에 칸부족을 표시했습니다.');
    }

    subjects.forEach(function (s) {
      var sp = specRuleBySubj[s];
      var cLabel = ttNorm_(sp.classLabel) || s;
      var isSpecPe = ttIsSpecialistPe_(sp);
      var baseColor = sp.color || APP_CFG.COLORS.DEFAULT;
      var grid = solution[s];

      (specBlockCache[s] || []).forEach(function (sbObj) {
        ttRestoreSpecialistJudgment_(sheet, sbObj.block);
        var vals = sbObj.vals;
        var fCols = sbObj.fCols;
        for (var p = 0; p < 6; p++) {
          for (var d = 0; d < 5; d++) {
            var origRaw = String(vals[p][d] || '').trim();
            if (origRaw !== '' && !ttParseClassNumList_(origRaw).length) continue;
            var clsList = (grid[p][d] || []).slice().sort(function (a, b) { return Number(a) - Number(b); });
            var cellColor = baseColor;
            if (isSpecPe) {
              var knd = peKindGrids[s][p][d];
              cellColor = knd === 'blue' ? APP_CFG.COLORS.PE_BLUE : (knd === 'red' ? APP_CFG.COLORS.PE_RED : APP_CFG.COLORS.DEFAULT);
            }
            if (clsList.length > 0) {
              vals[p][d] = clsList.map(function (c) { return layout.gradePrefix + c; }).join('/');
              fCols[p][d] = cellColor;
            } else {
              vals[p][d] = '';
              fCols[p][d] = APP_CFG.COLORS.DEFAULT;
            }
          }
        }
        sbObj.rng.setValues(vals).setFontColors(fCols).setFontSize(10);
      });

      for (var p2 = 0; p2 < 6; p2++) {
        for (var d2 = 0; d2 < 5; d2++) {
          var clsList2 = grid[p2][d2] || [];
          var cellColor2 = baseColor;
          if (isSpecPe) {
            var knd2 = peKindGrids[s][p2][d2];
            cellColor2 = knd2 === 'blue' ? APP_CFG.COLORS.PE_BLUE : (knd2 === 'red' ? APP_CFG.COLORS.PE_RED : APP_CFG.COLORS.DEFAULT);
          }
          clsList2.forEach(function (cls2) {
            specBusy[cls2][p2][d2] = true;
            if (classValMat[cls2]) {
              if (!classGrid[cls2][p2][d2]) {
                classValMat[cls2][p2][d2] = cLabel;
                classGrid[cls2][p2][d2] = cLabel;
              }
              classColorMat[cls2][p2][d2] = cellColor2;
              classDirty[cls2] = true;
            }
          });
        }
      }
    });
  }

  homeroomPeSpecs.forEach(function (peSp) {
    var peName = ttNorm_(peSp.subject);
    var peClassLabel = ttNorm_(peSp.classLabel) || peName;
    var peBaseTarget = ttResolveSpecialistWeeklyHours_(peSp, sisu, auxSisuMap);
    var peCachedBlocks = specBlockCache[peName] || [];
    if (!peCachedBlocks.length || peBaseTarget <= 0) return;

    var peSlotGrid = ttNormalizeSlotGrid_(peSp);
    var childLabels = [];
    if (!ttNorm_(peSp.parentSubject)) {
      config.specialists.forEach(function (ch) {
        if (ttNorm_(ch.parentSubject) === peName && ttNorm_(ch.subject) !== peName) {
          childLabels.push(ttNorm_(ch.classLabel) || ttNorm_(ch.subject));
        }
      });
    }

    var peSlots = [];
    peCachedBlocks.forEach(function (pbObj) {
      var pVals = pbObj.vals;
      var pBgs = pbObj.bgs;
      for (var d = 0; d < 5; d++) {
        for (var p = 0; p < allowedPeriods[d]; p++) {
          var rawCell = String(pVals[p][d] || '').trim();
          var cList = ttParseClassNumList_(rawCell);
          if (rawCell && !cList.length) continue;

          var kind = ttClassifyBgColor_(pBgs[p][d]);
          var fColor = kind === 'blue' ? APP_CFG.COLORS.PE_BLUE : (kind === 'red' ? APP_CFG.COLORS.PE_RED : APP_CFG.COLORS.DEFAULT);

          if (cList.length > 0) {

            cList.forEach(function (fixedCls) {
              if (!classGrid[fixedCls]) return;
              if (!classGrid[fixedCls][p][d]) {
                classGrid[fixedCls][p][d] = peClassLabel;
                classValMat[fixedCls][p][d] = peClassLabel;
                classColorMat[fixedCls][p][d] = fColor;
                classDirty[fixedCls] = true;
              } else if (classGrid[fixedCls][p][d] === peClassLabel) {
                classColorMat[fixedCls][p][d] = fColor;
                classDirty[fixedCls] = true;
              }
              specBusy[fixedCls][p][d] = true;
            });
            peSlots.push({ pbObj: pbObj, p: p, d: d, kind: kind, used: true });
          } else {
            if (!peSlotGrid[p] || (Number(peSlotGrid[p][d]) || 0) <= 0) continue;
            peSlots.push({ pbObj: pbObj, p: p, d: d, kind: kind, used: false });
          }
        }
      }
    });

    var peRes = ttAssignPeByCycles_(
      sheet, layout, classNums, classGrid, classValMat, classColorMat, classDirty,
      specBusy, peCachedBlocks, peSlots, peBaseTarget, allowedPeriods, peClassLabel, childLabels
    );
    var shortCls = classNums.filter(function (c) { return peRes.peRemain[c] > 0; });
    peCachedBlocks.forEach(function (pbObj) {
      if (shortCls.length) ttMarkSpecialistShortage_(sheet, pbObj.block);
      else ttRestoreSpecialistJudgment_(sheet, pbObj.block);
    });
  });

  layout.classes.forEach(function (cb) {
    if (!classDirty[cb.cls]) return;
    sheet.getRange(cb.row + 1, cb.col + 1, 6, 5)
      .setValues(classValMat[cb.cls])
      .setFontColors(classColorMat[cb.cls]);
  });

  SpreadsheetApp.flush();
  var tEnd = Date.now();
  var sec = function (ms) { return (Math.round(ms / 100) / 10) + '초'; };
  try {
    console.log('전담 배치 걸린 시간 — 읽기 ' + sec(tRead - tStart) + ' · 계산 ' + sec(tSolveEnd - tSolveStart) +
      ' · 쓰기 ' + sec(tEnd - tSolveEnd) + ' · 합계 ' + sec(tEnd - tStart));
  } catch (eLog) {}
  ss.toast('전담 사이클 및 일일 균등 배치를 완료했습니다. (' + sec(tEnd - tStart) + ')', '전담시간표 배치', 4);
}

function ttIsSpecialistPe_(sp) {
  if (!sp) return false;
  var s = ttNorm_(sp.subject);
  var c = ttNorm_(sp.classLabel);
  return /^체육\(전/.test(s) || /^체육\(전/.test(c);
}

function ttSolveConfiguredSpecialists_(subjects, specRuleBySubj, sisu, auxSisuMap, classNums, baseClassGrid, allowedPeriods, specBlocked, fixedGrids, peKindGrids, enforceMinDaily, allow6thPeriod, relaxNoGap, relaxBalance, lunchAfter) {
  var numClasses = classNums.length;
  var busy = {};
  classNums.forEach(function (cls) {
    busy[cls] = [];
    for (var p = 0; p < 6; p++) {
      busy[cls][p] = [];
      for (var d = 0; d < 5; d++) {
        busy[cls][p][d] = (p >= allowedPeriods[d]) || !!baseClassGrid[cls][p][d];
      }
    }
  });

  var activeDays = [];
  for (var dAct = 0; dAct < 5; dAct++) {
    if ((allowedPeriods[dAct] || 0) > 0) activeDays.push(dAct);
  }
  var numActiveDays = Math.max(1, activeDays.length);

  var totalSpecHoursPerClass = 0;
  subjects.forEach(function (s) {
    totalSpecHoursPerClass += ttResolveSpecialistWeeklyHours_(specRuleBySubj[s], sisu, auxSisuMap);
  });

  var orderedSubjects = subjects.slice().sort(function (a, b) {
    var spA = specRuleBySubj[a];
    var spB = specRuleBySubj[b];
    var kA = ttResolveSpecialistWeeklyHours_(spA, sisu, auxSisuMap);
    var kB = ttResolveSpecialistWeeklyHours_(spB, sisu, auxSisuMap);
    if (kA === 0 && kB !== 0) return -1;
    if (kB === 0 && kA !== 0) return 1;
    var priA = ttIsSpecialistPe_(spA) ? 0 : (spA.periodRule !== 'all' ? 1 : 2);
    var priB = ttIsSpecialistPe_(spB) ? 0 : (spB.periodRule !== 'all' ? 1 : 2);
    return (priA - priB) || (kB - kA);
  });

  var sumRemKByOrder = new Array(orderedSubjects.length + 1);
  sumRemKByOrder[orderedSubjects.length] = 0;
  for (var oi = orderedSubjects.length - 1; oi >= 0; oi--) {
    var kCur = ttResolveSpecialistWeeklyHours_(specRuleBySubj[orderedSubjects[oi]], sisu, auxSisuMap);
    sumRemKByOrder[oi] = sumRemKByOrder[oi + 1] + kCur;
  }

  var rawMinPerDay = Math.floor(totalSpecHoursPerClass / numActiveDays);
  var rawMaxPerDay = Math.ceil(totalSpecHoursPerClass / numActiveDays);
  var minSpecPerDay = relaxBalance ? Math.max(0, rawMinPerDay - 1) : rawMinPerDay;
  var maxSpecPerDay = Math.max(1, rawMaxPerDay);

  var classTotalSpecPerDay = {};
  classNums.forEach(function (c) {
    classTotalSpecPerDay[c] = [0, 0, 0, 0, 0];
  });
  subjects.forEach(function (s) {
    for (var p = 0; p < 6; p++) {
      for (var d = 0; d < 5; d++) {
        var pre = (fixedGrids && fixedGrids[s] && fixedGrids[s][p][d]) ? fixedGrids[s][p][d] : [];
        pre.forEach(function (c) {
          if (classTotalSpecPerDay[c]) classTotalSpecPerDay[c][d]++;
        });
      }
    }
  });

  var resultGrids = {};
  var nodeCount = 0;

  function solveSubj(ordIdx) {
    if (ordIdx >= orderedSubjects.length) {
      for (var ci = 0; ci < classNums.length; ci++) {
        var c = classNums[ci];
        for (var di = 0; di < activeDays.length; di++) {
          var d = activeDays[di];
          if (classTotalSpecPerDay[c][d] < minSpecPerDay) return false;
        }
      }
      return true;
    }

    var s = orderedSubjects[ordIdx];
    var sp = specRuleBySubj[s];
    var K = ttResolveSpecialistWeeklyHours_(sp, sisu, auxSisuMap);
    var isSpecPe = ttIsSpecialistPe_(sp);
    var enforceNoGap = !!(sp.noGap && !relaxNoGap);
    var sumRemK = sumRemKByOrder[ordIdx + 1];

    var grid = [];
    for (var p0 = 0; p0 < 6; p0++) grid.push([[], [], [], [], []]);

    if (K === 0) {
      resultGrids[s] = grid;
      return solveSubj(ordIdx + 1);
    }

    var slotGrid = ttNormalizeSlotGrid_(sp);
    var isConsec2 = (sp.periodRule === 'consecutive2');
    var totalTargetLessons = numClasses * K;

    var subSlots = [];
    var dayFixedCount = [0, 0, 0, 0, 0];
    var hasMultiCap = false;
    var maxDayCap = 0;
    var hasPreFixedGapOnDay = [false, false, false, false, false];

    for (var d = 0; d < 5; d++) {
      var dOpenCap = 0;
      var prePeriodsOnD = [];
      for (var p = 0; p < allowedPeriods[d]; p++) {
        var preList = (fixedGrids && fixedGrids[s] && fixedGrids[s][p][d]) ? fixedGrids[s][p][d].slice() : [];
        preList.sort(function (a, b) { return Number(a) - Number(b); });
        dayFixedCount[d] += preList.length;
        if (preList.length > 0) prePeriodsOnD.push(p);

        if (specBlocked[s][p][d]) continue;
        var cap = slotGrid[p] ? (Number(slotGrid[p][d]) || 0) : 0;
        if (cap >= 2) hasMultiCap = true;
        var effectiveCap = Math.max(cap, preList.length);
        if (effectiveCap <= 0) continue;
        dOpenCap += effectiveCap;

        var peKind = (isSpecPe && peKindGrids && peKindGrids[s]) ? peKindGrids[s][p][d] : '';
        var pePriority = peKind === 'blue' ? 0 : (peKind === 'red' ? 1 : 2);

        for (var sub = 0; sub < effectiveCap; sub++) {
          var fixedCls = sub < preList.length ? preList[sub] : null;
          subSlots.push({
            idx: subSlots.length,
            d: d,
            p: p,
            sub: sub,
            fixedCls: fixedCls,
            peKind: peKind,
            pePriority: pePriority
          });
        }
      }
      if (dOpenCap > maxDayCap) maxDayCap = dOpenCap;
      if (prePeriodsOnD.length >= 2) {
        var span = prePeriodsOnD[prePeriodsOnD.length - 1] - prePeriodsOnD[0] + 1;
        if (span > prePeriodsOnD.length) hasPreFixedGapOnDay[d] = true;
      }
    }

    if (subSlots.length < totalTargetLessons) return false;

    var remOpenFromSlot = new Array(subSlots.length + 1);
    remOpenFromSlot[subSlots.length] = [0, 0, 0, 0, 0];
    for (var siR = subSlots.length - 1; siR >= 0; siR--) {
      var copyArr = remOpenFromSlot[siR + 1].slice();
      copyArr[subSlots[siR].d]++;
      remOpenFromSlot[siR] = copyArr;
    }

    var openDaysList = [];
    for (var od = 0; od < 5; od++) {
      if (remOpenFromSlot[0][od] > 0) openDaysList.push(od);
    }
    var numOpenDays = Math.max(1, openDaysList.length);

    var idealMin = Math.floor(totalTargetLessons / numOpenDays);
    var idealMax = Math.ceil(totalTargetLessons / numOpenDays);
    var cfgMin = Number(sp.minDaily) || 1;
    var cfgMax = Number(sp.maxDaily) || 5;

    var effectiveMin = enforceMinDaily ? Math.min(cfgMin, idealMin) : 0;
    var baseMax = hasMultiCap
      ? Math.max(cfgMax, maxDayCap, idealMax)
      : Math.max(cfgMax, idealMax);
    var maxFixedDay = Math.max.apply(null, dayFixedCount);
    var dayCapLimit = allow6thPeriod
      ? Math.max(baseMax, maxFixedDay, 6)
      : Math.max(baseMax, maxFixedDay);

    var extraDaysCount = totalTargetLessons % numOpenDays;
    var preferredMaxDayMap = {};
    var shuffledOpenDays = ttShuffle_(openDaysList.slice());
    for (var ex = 0; ex < extraDaysCount; ex++) {
      preferredMaxDayMap[shuffledOpenDays[ex]] = true;
    }

    var preFixedAfter = [];
    var remColoredAfter = new Array(subSlots.length + 1);
    for (var z = 0; z <= subSlots.length; z++) remColoredAfter[z] = 0;
    for (var siInit = 0; siInit <= subSlots.length; siInit++) {
      var mapObj = {};
      classNums.forEach(function (c) { mapObj[c] = 0; });
      preFixedAfter.push(mapObj);
    }
    for (var siBack = subSlots.length - 1; siBack >= 0; siBack--) {
      classNums.forEach(function (c) {
        preFixedAfter[siBack][c] = preFixedAfter[siBack + 1][c];
      });
      var fc = subSlots[siBack].fixedCls;
      if (fc && preFixedAfter[siBack][fc] != null) {
        preFixedAfter[siBack][fc]++;
      }
      remColoredAfter[siBack] = remColoredAfter[siBack + 1] + (subSlots[siBack].pePriority < 2 ? 1 : 0);
    }

    var dayCount = [0, 0, 0, 0, 0];
    var dayFirstPeriod = [-1, -1, -1, -1, -1];
    var dayLastPeriod = [-1, -1, -1, -1, -1];
    var placedCountByClass = {};
    var clsDayCount = {};
    var clsDayPeriods = {};
    classNums.forEach(function (c) {
      placedCountByClass[c] = 0;
      clsDayCount[c] = [0, 0, 0, 0, 0];
      clsDayPeriods[c] = [[], [], [], [], []];
    });

    var cycleUsed = [];
    for (var cy = 0; cy < K; cy++) cycleUsed.push({});

    function canProceed(si, lessonIdx) {
      var remLessons = totalTargetLessons - lessonIdx;
      var curD = si < subSlots.length ? subSlots[si].d : 5;
      var curP = si < subSlots.length ? subSlots[si].p : 0;

      for (var dPast = 0; dPast < curD; dPast++) {
        if (remOpenFromSlot[0][dPast] > 0 && dayCount[dPast] < effectiveMin) {
          return false;
        }
      }

      var maxFutureReachable = 0;
      for (var dFut = curD; dFut < 5; dFut++) {
        var remOpen = remOpenFromSlot[si][dFut];
        if (dFut === curD && enforceNoGap && !hasPreFixedGapOnDay[curD] && dayFirstPeriod[curD] !== -1 && curP > dayLastPeriod[curD] + 1) {
          remOpen = 0;
        }
        if (remOpenFromSlot[0][dFut] > 0 && dayCount[dFut] + remOpen < effectiveMin) {
          return false;
        }
        var maxOnDay = Math.min(dayCapLimit, dayCount[dFut] + remOpen);
        maxFutureReachable += Math.max(0, maxOnDay - dayCount[dFut]);
      }
      if (maxFutureReachable < remLessons) return false;

      if (minSpecPerDay > 0) {
        for (var ci = 0; ci < classNums.length; ci++) {
          var c = classNums[ci];
          var totPerDay = classTotalSpecPerDay[c];
          var pastDeficit = 0;
          var totalDeficit = 0;
          for (var ai = 0; ai < activeDays.length; ai++) {
            var ad = activeDays[ai];
            var def = minSpecPerDay - totPerDay[ad];
            if (def > 0) {
              totalDeficit += def;
              if (ad < curD) pastDeficit += def;
            }
          }
          if (pastDeficit > sumRemK) return false;
          var remInCurSubj = K - placedCountByClass[c];
          if (totalDeficit > remInCurSubj + sumRemK) return false;
        }
      }

      return true;
    }

    function assignSlot(si, lessonIdx, lastPlacedCls) {
      nodeCount++;
      if (nodeCount > 15000) return false;

      if (lessonIdx >= totalTargetLessons) {
        if (!canProceed(subSlots.length, lessonIdx)) return false;
        return solveSubj(ordIdx + 1);
      }

      if (si >= subSlots.length) return false;
      var remLessons = totalTargetLessons - lessonIdx;
      var remSlots = subSlots.length - si;
      if (remSlots < remLessons) return false;

      if (!canProceed(si, lessonIdx)) return false;

      var sl = subSlots[si];
      var cycleIdx = Math.floor(lessonIdx / numClasses);

      if (sl.fixedCls) {
        var fCls = sl.fixedCls;
        var wasUsedInCycle = !!cycleUsed[cycleIdx][fCls];
        var prevFirst = dayFirstPeriod[sl.d];
        var prevLast = dayLastPeriod[sl.d];

        cycleUsed[cycleIdx][fCls] = true;
        grid[sl.p][sl.d].push(fCls);
        dayCount[sl.d]++;
        if (dayFirstPeriod[sl.d] === -1) dayFirstPeriod[sl.d] = sl.p;
        dayLastPeriod[sl.d] = sl.p;
        placedCountByClass[fCls]++;
        clsDayCount[fCls][sl.d]++;
        clsDayPeriods[fCls][sl.d].push(sl.p);

        if (assignSlot(si + 1, lessonIdx + 1, fCls)) return true;

        if (!wasUsedInCycle) delete cycleUsed[cycleIdx][fCls];
        grid[sl.p][sl.d].pop();
        dayCount[sl.d]--;
        dayFirstPeriod[sl.d] = prevFirst;
        dayLastPeriod[sl.d] = prevLast;
        placedCountByClass[fCls]--;
        clsDayCount[fCls][sl.d]--;
        clsDayPeriods[fCls][sl.d].pop();
        return false;
      }

      var gapViolation = enforceNoGap &&
        !hasPreFixedGapOnDay[sl.d] &&
        dayFirstPeriod[sl.d] !== -1 &&
        sl.p > dayLastPeriod[sl.d] + 1;

      var canUseSlot = !gapViolation && (dayCount[sl.d] < dayCapLimit);
      var classCands = [];

      if (canUseSlot) {
        classNums.forEach(function (cls) {
          if (cycleUsed[cycleIdx][cls]) return;
          if (placedCountByClass[cls] + 1 + preFixedAfter[si][cls] > K) return;
          if (grid[sl.p][sl.d].indexOf(cls) >= 0) return;
          if (busy[cls][sl.p][sl.d]) return;
          if (classTotalSpecPerDay[cls][sl.d] >= maxSpecPerDay) return;
          if (!isConsec2 && K <= numActiveDays && clsDayCount[cls][sl.d] > 0) return;

          var needTodayBonus = (classTotalSpecPerDay[cls][sl.d] < minSpecPerDay) ? -600 : 0;
          var boundaryPen = (cls === lastPlacedCls) ? 80 : 0;
          var consecBonus = 0;
          if (isConsec2) {
            var prevPs = clsDayPeriods[cls][sl.d];
            if (prevPs.length === 1 && Math.abs(prevPs[0] - sl.p) === 1) {
              var loP = Math.min(prevPs[0], sl.p);
              var hiP = Math.max(prevPs[0], sl.p);
              var crossesLunch = (loP === (lunchAfter - 1) && hiP === lunchAfter);
              consecBonus = crossesLunch ? 400 : -800;
            }
          }
          var score = needTodayBonus + boundaryPen + consecBonus + (classTotalSpecPerDay[cls][sl.d] * 120) + (Math.random() * 25);
          classCands.push({ cls: cls, score: score });
        });
        classCands.sort(function (a, b) { return a.score - b.score; });
      }

      var canSkipSlot = (remSlots - 1 >= remLessons);
      var preferSkip = false;
      if (canSkipSlot) {
        var daySoftCap = preferredMaxDayMap[sl.d] ? idealMax : idealMin;
        if (isSpecPe && sl.pePriority === 2 && remColoredAfter[si + 1] >= remLessons) {
          preferSkip = true;
        } else if (dayCount[sl.d] >= baseMax) {
          preferSkip = true;
        } else if (enforceMinDaily && daySoftCap > 0 && dayCount[sl.d] >= daySoftCap) {
          preferSkip = true;
        } else if (sp.periodRule === 'morning' && sl.p >= 3 && !relaxBalance) {
          preferSkip = true;
        } else if (sp.periodRule === 'afternoon' && sl.p < 3 && !relaxBalance) {
          preferSkip = true;
        }
      }

      function tryPlaceClasses() {
        for (var i = 0; i < classCands.length; i++) {
          var cls = classCands[i].cls;
          var prevFirst = dayFirstPeriod[sl.d];
          var prevLast = dayLastPeriod[sl.d];

          cycleUsed[cycleIdx][cls] = true;
          grid[sl.p][sl.d].push(cls);
          busy[cls][sl.p][sl.d] = true;
          dayCount[sl.d]++;
          if (dayFirstPeriod[sl.d] === -1) dayFirstPeriod[sl.d] = sl.p;
          dayLastPeriod[sl.d] = sl.p;
          placedCountByClass[cls]++;
          clsDayCount[cls][sl.d]++;
          clsDayPeriods[cls][sl.d].push(sl.p);
          classTotalSpecPerDay[cls][sl.d]++;

          if (assignSlot(si + 1, lessonIdx + 1, cls)) return true;

          delete cycleUsed[cycleIdx][cls];
          grid[sl.p][sl.d].pop();
          busy[cls][sl.p][sl.d] = false;
          dayCount[sl.d]--;
          dayFirstPeriod[sl.d] = prevFirst;
          dayLastPeriod[sl.d] = prevLast;
          placedCountByClass[cls]--;
          clsDayCount[cls][sl.d]--;
          clsDayPeriods[cls][sl.d].pop();
          classTotalSpecPerDay[cls][sl.d]--;
        }
        return false;
      }

      if (preferSkip) {
        if (assignSlot(si + 1, lessonIdx, lastPlacedCls)) return true;
        if (tryPlaceClasses()) return true;
      } else {
        if (tryPlaceClasses()) return true;
        if (canSkipSlot && assignSlot(si + 1, lessonIdx, lastPlacedCls)) return true;
      }

      return false;
    }

    if (!assignSlot(0, 0, '')) return false;
    resultGrids[s] = grid;
    return true;
  }

  return solveSubj(0) ? resultGrids : null;
}

function ttIsPeriodAllowedByRule_(pZeroBased, rule) {
  if (rule === 'morning') return pZeroBased <= 2;
  if (rule === 'afternoon') return pZeroBased >= 3;
  return true;
}

function autoAssignClassTimetable() {
  ttRunClassTimetableAssign_(null);
}

function ttRunClassTimetableAssign_(targetCls) {
  var tStart = Date.now();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getActiveSheet();
  var config = loadAppConfig_();

  var hr = ttHeaderRow_(sheet);
  if (hr < 0) throw new Error('주간학습안내 탭에서 실행해 주세요.');

  var layout = ttScanLayout_(sheet, hr, config);
  if (!layout.classes.length) throw new Error('학급 시간표를 찾지 못했습니다.');

  var targetBlocks = targetCls
    ? layout.classes.filter(function (cb) { return cb.cls === String(targetCls); })
    : layout.classes;
  if (!targetBlocks.length) throw new Error(targetCls + '반 시간표를 찾지 못했습니다.');

  var sisuInfo = ttReadSisuInfo_(sheet, hr);
  if (!sisuInfo) throw new Error('시수계의 실시 행을 찾지 못했습니다.');
  var sisu = sisuInfo.counts;
  var auxSisuMap = ttReadAuxSpecialistSisu_(sheet, hr);

  var schedRule = ttResolveDailyPeriods_(sheet, hr, layout, sisuInfo);
  if (schedRule.b35Invalid) throw new Error(ttB35InvalidMsg_(schedRule));
  if (schedRule.hasB35 && !schedRule.isMatch) {
    throw new Error('B' + schedRule.b35Row + ' 수업시수 합계와 실시 합계가 일치하지 않습니다.');
  }
  var allowedPeriods = schedRule.periods;
  var lunchAfter = Number(config.lunchAfterPeriod) || (Number(config.grade) <= 3 ? 3 : 4);

  var changcheSisu = Math.max(0, sisu['창체'] || 0);
  var changcheDetail = ttReadChangcheBreakdown_(sheet, hr);
  if (changcheDetail.total !== changcheSisu) {
    throw new Error('시수계 창체(' + changcheSisu + '시간)와 A·B열 학습내용 창체 합계(' + changcheDetail.total + '시간)가 일치하지 않습니다.');
  }

  var maps = ttBuildSpecialistMaps_(config);
  var classGrid = {};
  var classDisplayGrid = {};
  var classColorGrid = {};
  var specBusy = {};

  layout.classes.forEach(function (cb) {
    classGrid[cb.cls] = [];
    specBusy[cb.cls] = [];
    var vals = ttLayoutSlice_(sheet, layout, 'vals', cb.row + 1, cb.col + 1, 6, 5);
    var fCols = ttLayoutSlice_(sheet, layout, 'colors', cb.row + 1, cb.col + 1, 6, 5);
    classDisplayGrid[cb.cls] = vals;
    classColorGrid[cb.cls] = fCols;

    for (var p = 0; p < 6; p++) {
      classGrid[cb.cls][p] = [];
      specBusy[cb.cls][p] = [false, false, false, false, false];
      for (var d = 0; d < 5; d++) {
        var v = ttNormalizeSubject_(vals[p][d]);
        classGrid[cb.cls][p][d] = v;
        if (maps.byClassLabel[v]) specBusy[cb.cls][p][d] = true;
      }
    }
  });

  var missingSpecs = [];
  (config.specialists || []).forEach(function (sp) {
    var sName = ttNorm_(sp.subject);
    var cLabel = ttNorm_(sp.classLabel) || sName;
    var req = ttResolveSpecialistWeeklyHours_(sp, sisu, auxSisuMap);
    if (req <= 0) return;

    targetBlocks.forEach(function (cb) {
      var cnt = 0;
      for (var p = 0; p < 6; p++) {
        for (var d = 0; d < 5; d++) {
          var v = classGrid[cb.cls][p][d];
          if (v === cLabel) cnt++;
          if (!ttNorm_(sp.parentSubject)) {
            (config.specialists || []).forEach(function (ch) {
              if (ttNorm_(ch.parentSubject) === sName) {
                var chLabel = ttNorm_(ch.classLabel) || ttNorm_(ch.subject);
                if (chLabel !== cLabel && v === chLabel) cnt++;
              }
            });
          }
        }
      }
      if (cnt < req) missingSpecs.push(layout.gradePrefix + cb.cls + ' ' + cLabel + '(' + cnt + '/' + req + ')');
    });
  });

  if (missingSpecs.length > 0) {
    throw new Error('아직 전담시간표가 완성되지 않았습니다.\n• ' + missingSpecs.join('\n• '));
  }

  ttApplyNoClassBackgrounds_(sheet, layout, allowedPeriods, config);

  var fullSpecSubjs = {};
  (config.specialists || []).forEach(function (sp) {
    if (!ttNorm_(sp.parentSubject)) {
      fullSpecSubjs[ttNorm_(sp.subject)] = true;
    }
  });

  (config.curriculum || []).forEach(function (curItem) {
    var subj = ttNorm_(curItem.subject);
    if (!curItem.isConsecutive || fullSpecSubjs[subj] || subj === '창체') return;
    var targetH = Math.max(0, sisu[subj] || 0);
    if (targetH >= 2) {
      ttAssignConsecutiveBlocks_(targetBlocks, classGrid, classDisplayGrid, classColorGrid, specBusy, subj, targetH, allowedPeriods, lunchAfter);
    }
  });

  var ccWordSet = { '창체': true };
  String(config.changcheKeywords || '자율,동아리,진로,창체').split(',').forEach(function (w) {
    var k = ttNorm_(w); if (k) ccWordSet[k] = true;
  });
  var ccLabelSet = {};
  (config.specialists || []).forEach(function (sp) {
    if (ttNorm_(sp.parentSubject) === '창체') ccLabelSet[ttNorm_(sp.classLabel) || ttNorm_(sp.subject)] = true;
  });

  var generalCounts = {};
  Object.keys(sisu).forEach(function (s) {
    if (fullSpecSubjs[s] || s === '창체') return;
    if ((sisu[s] || 0) > 0) generalCounts[s] = sisu[s];
  });
  ['자율', '동아리', '진로'].forEach(function (sub) {
    if ((changcheDetail.counts[sub] || 0) > 0) {
      generalCounts[sub] = (generalCounts[sub] || 0) + changcheDetail.counts[sub];
    }
  });

  var shortMsgs = [];
  targetBlocks.forEach(function (cb) {
    var cls = cb.cls;
    var blanks = [];
    var existingCnt = {};
    var dayCnt = [{}, {}, {}, {}, {}];

    for (var d = 0; d < 5; d++) {
      for (var p = 0; p < allowedPeriods[d]; p++) {
        var cur = classGrid[cls][p][d];
        if (!cur && !specBusy[cls][p][d]) {
          blanks.push({ p: p, d: d });
        } else if (cur) {
          var baseSubj = cur.replace(/\([^)]*\)/g, '');
          existingCnt[cur] = (existingCnt[cur] || 0) + 1;
          if (baseSubj !== cur) existingCnt[baseSubj] = (existingCnt[baseSubj] || 0) + 1;
          dayCnt[d][baseSubj] = (dayCnt[d][baseSubj] || 0) + 1;
        }
      }
    }

    var ccOffset = ttChangcheOffset_(classGrid[cls], allowedPeriods, generalCounts, existingCnt, ccWordSet, ccLabelSet);

    Object.keys(generalCounts).forEach(function (subj) {
      var need = Math.max(0, (generalCounts[subj] || 0) - (existingCnt[subj] || 0) - (ccOffset[subj] || 0));
      for (var k = 0; k < need; k++) {
        if (!blanks.length) { shortMsgs.push(layout.gradePrefix + cls + ' ' + subj + ' ' + (need - k) + '시간'); break; }
        blanks.sort(function (a, b) {
          return ((dayCnt[a.d][subj] || 0) - (dayCnt[b.d][subj] || 0)) || (Math.random() - 0.5);
        });
        var slot = blanks.shift();
        dayCnt[slot.d][subj] = (dayCnt[slot.d][subj] || 0) + 1;
        classGrid[cls][slot.p][slot.d] = subj;
        classDisplayGrid[cls][slot.p][slot.d] = subj;
        classColorGrid[cls][slot.p][slot.d] = subj.indexOf('동아리') >= 0
          ? APP_CFG.COLORS.DONGARI_PURPLE
          : APP_CFG.COLORS.DEFAULT;
      }
    });

    sheet.getRange(cb.row + 1, cb.col + 1, 6, 5)
      .setValues(classDisplayGrid[cls])
      .setFontColors(classColorGrid[cls]);
  });

  SpreadsheetApp.flush();
  var secTaken = (Math.round((Date.now() - tStart) / 100) / 10) + '초';
  if (shortMsgs.length) {
    ss.toast('빈칸이 모자라 넣지 못한 과목: ' + shortMsgs.join(', ') +
      '\n수업시수(B35)·실시 시수와 미리 적어 둔 칸을 확인해 주세요.', '⚠ 학급시간표 배치 (' + secTaken + ')', 12);
  } else {
    ss.toast((targetCls ? layout.gradePrefix + targetCls : '전체 학급') + ' 시간표 배치를 완료했습니다. (' + secTaken + ')', '학급시간표 배치', 4);
  }
}

function ttGetConsecutivePeriodPairs_(lunchAfter) {
  var allPairs = [[0, 1], [1, 2], [2, 3], [3, 4], [4, 5]];
  var crossLo = (Number(lunchAfter) || 4) - 1;
  var crossHi = crossLo + 1;
  var primary = [];
  var fallback = [];
  allPairs.forEach(function (pr) {
    if (pr[0] === crossLo && pr[1] === crossHi) fallback.push(pr);
    else primary.push(pr);
  });
  return { primary: primary, fallback: fallback };
}

function ttAssignConsecutiveBlocks_(targetBlocks, classGrid, classDisplayGrid, classColorGrid, specBusy, subj, targetHours, allowedPeriods, lunchAfter) {
  var pairRule = ttGetConsecutivePeriodPairs_(lunchAfter);
  var PRIMARY_PAIRS = pairRule.primary;
  var FALLBACK_PAIRS = pairRule.fallback;

  function isCellFree(cls, p, d) {
    if (p < 0 || p >= allowedPeriods[d]) return false;
    if (classGrid[cls][p][d]) return false;
    if (specBusy && specBusy[cls] && specBusy[cls][p][d]) return false;
    return true;
  }

  function placeSingle(cb, p, d, daySubjCount) {
    classGrid[cb.cls][p][d] = subj;
    classDisplayGrid[cb.cls][p][d] = subj;
    classColorGrid[cb.cls][p][d] = APP_CFG.COLORS.DEFAULT;
    daySubjCount[d]++;
  }

  targetBlocks.forEach(function (cb) {
    var cls = cb.cls;
    var already = 0;
    var daySubjCount = [0, 0, 0, 0, 0];

    for (var d = 0; d < 5; d++) {
      for (var p = 0; p < allowedPeriods[d]; p++) {
        var base = classGrid[cls][p][d].replace(/\([^)]*\)/g, '');
        if (base === subj) {
          already++;
          daySubjCount[d]++;
        }
      }
    }

    var need = Math.max(0, targetHours - already);
    if (need <= 0) return;

    if (need % 2 === 1) {
      var adjCands = [];
      for (var d0 = 0; d0 < 5; d0++) {
        if (daySubjCount[d0] !== 1) continue;
        for (var p0 = 0; p0 < allowedPeriods[d0]; p0++) {
          if (classGrid[cls][p0][d0].replace(/\([^)]*\)/g, '') !== subj) continue;
          [p0 - 1, p0 + 1].forEach(function (adjP) {
            if (!isCellFree(cls, adjP, d0)) return;
            var lo = Math.min(p0, adjP);
            var hi = Math.max(p0, adjP);
            var isPrimary = PRIMARY_PAIRS.some(function (pr) { return pr[0] === lo && pr[1] === hi; });
            adjCands.push({ p: adjP, d: d0, tier: isPrimary ? 0 : 1, rand: Math.random() });
          });
        }
      }
      if (adjCands.length) {
        adjCands.sort(function (a, b) { return (a.tier - b.tier) || (a.rand - b.rand); });
        placeSingle(cb, adjCands[0].p, adjCands[0].d, daySubjCount);
        need--;
      }
    }

    while (need >= 2) {
      var primaryCands = [];
      for (var d1 = 0; d1 < 5; d1++) {
        PRIMARY_PAIRS.forEach(function (pair) {
          if (isCellFree(cls, pair[0], d1) && isCellFree(cls, pair[1], d1)) {
            primaryCands.push({ d: d1, p1: pair[0], p2: pair[1], dayCnt: daySubjCount[d1], rand: Math.random() });
          }
        });
      }
      if (primaryCands.length) {
        primaryCands.sort(function (a, b) { return (a.dayCnt - b.dayCnt) || (a.rand - b.rand); });
        var pick1 = primaryCands[0];
        placeSingle(cb, pick1.p1, pick1.d, daySubjCount);
        placeSingle(cb, pick1.p2, pick1.d, daySubjCount);
        need -= 2;
        continue;
      }

      var fallbackCands = [];
      for (var d2 = 0; d2 < 5; d2++) {
        FALLBACK_PAIRS.forEach(function (pair) {
          if (isCellFree(cls, pair[0], d2) && isCellFree(cls, pair[1], d2)) {
            fallbackCands.push({ d: d2, p1: pair[0], p2: pair[1], dayCnt: daySubjCount[d2], rand: Math.random() });
          }
        });
      }
      if (fallbackCands.length) {
        fallbackCands.sort(function (a, b) { return (a.dayCnt - b.dayCnt) || (a.rand - b.rand); });
        var pick2 = fallbackCands[0];
        placeSingle(cb, pick2.p1, pick2.d, daySubjCount);
        placeSingle(cb, pick2.p2, pick2.d, daySubjCount);
        need -= 2;
        continue;
      }
      break;
    }
  });
}

function ttAssignPeByCycles_(sheet, layout, classNums, classGrid, classValMat, classColorMat, classDirty, specBusy, peCachedBlocks, peSlots, peTarget, allowedPeriods, peClassLabel, childLabels) {
  var alreadyPe = {};
  var peDayCount = {};
  classNums.forEach(function (cls) {
    var cnt = 0;
    peDayCount[cls] = [0, 0, 0, 0, 0];
    for (var p = 0; p < 6; p++) {
      for (var d = 0; d < 5; d++) {
        var v = classGrid[cls][p][d];
        if (v === peClassLabel || (childLabels && childLabels.indexOf(v) >= 0)) {
          cnt++;
          peDayCount[cls][d]++;
        }
      }
    }
    alreadyPe[cls] = cnt;
  });

  for (var cycle = 1; cycle <= peTarget; cycle++) {
    var order = ttShuffle_(classNums.filter(function (c) { return alreadyPe[c] < cycle; }));
    order.forEach(function (cls) {
      var avail = peSlots.filter(function (sl) {
        return !sl.used && sl.p < allowedPeriods[sl.d] && !classGrid[cls][sl.p][sl.d] && !specBusy[cls][sl.p][sl.d];
      });
      if (!avail.length) return;
      avail.sort(function (a, b) {
        var sameDayA = peDayCount[cls][a.d] > 0 ? 1 : 0;
        var sameDayB = peDayCount[cls][b.d] > 0 ? 1 : 0;
        var pa = a.kind === 'blue' ? 0 : (a.kind === 'red' ? 1 : 2);
        var pb = b.kind === 'blue' ? 0 : (b.kind === 'red' ? 1 : 2);
        return (sameDayA - sameDayB) || (pa - pb) || (Math.random() - 0.5);
      });
      var pick = avail[0];
      var fColor = pick.kind === 'blue' ? APP_CFG.COLORS.PE_BLUE : (pick.kind === 'red' ? APP_CFG.COLORS.PE_RED : APP_CFG.COLORS.DEFAULT);
      pick.used = true;
      alreadyPe[cls]++;
      peDayCount[cls][pick.d]++;
      classGrid[cls][pick.p][pick.d] = peClassLabel;
      pick.pbObj.vals[pick.p][pick.d] = layout.gradePrefix + cls;
      pick.pbObj.fCols[pick.p][pick.d] = fColor;
      classValMat[cls][pick.p][pick.d] = peClassLabel;
      classColorMat[cls][pick.p][pick.d] = fColor;
      classDirty[cls] = true;
    });
  }

  peCachedBlocks.forEach(function (pbObj) {
    pbObj.rng.setValues(pbObj.vals).setFontColors(pbObj.fCols).setFontSize(10);
  });

  var peRemain = {};
  classNums.forEach(function (c) { peRemain[c] = Math.max(0, peTarget - alreadyPe[c]); });
  return { peRemain: peRemain };
}

function addNextWeekTab() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var src = ss.getActiveSheet();
  var config = loadAppConfig_();
  var lock = LockService.getDocumentLock();
  ttWaitLock_(lock);

  try {
    var m = /^\s*(\d+)\s*주\s*\(\s*(\d{1,2})\.(\d{1,2})\.?\s*~\s*(\d{1,2})\.(\d{1,2})\.?\s*\)(.*)$/.exec(src.getName());
    if (!m || ttHeaderRow_(src) < 0) throw new Error('주간학습안내 탭에서 실행해 주세요.');

    var week = Number(m[1]) + 1;
    var baseYear = ttYearForMonth_(config, Number(m[2]));
    var mon = new Date(baseYear, Number(m[2]) - 1, Number(m[3]) + 7, 12, 0, 0);
    var days = [];
    for (var i = 0; i < 5; i++) days.push(new Date(mon.getFullYear(), mon.getMonth(), mon.getDate() + i, 12, 0, 0));
    var fri = days[4];
    var rest = m[6] || ' 주간학습안내';
    var nextName = week + '주(' + (mon.getMonth() + 1) + '.' + mon.getDate() + '~' + (fri.getMonth() + 1) + '.' + fri.getDate() + '.)' + rest;

    var exist = ss.getSheetByName(nextName);
    if (exist) {
      ss.setActiveSheet(exist);
      return;
    }

    var pos = src.getIndex();
    ss.setActiveSheet(src);
    var dst = ss.duplicateActiveSheet();
    dst.setName(nextName);
    ss.setActiveSheet(dst);
    ss.moveActiveSheet(pos);

    var hr = ttHeaderRow_(dst);
    var maxR = Math.min(dst.getMaxRows(), hr + 80);
    var maxC = Math.min(dst.getMaxColumns(), 45);
    var rng = dst.getRange(1, 1, maxR, maxC);
    var vals = rng.getValues(), fx = rng.getFormulas();

    var titleRe = /\(\s*\d{1,2}\.\d{1,2}\.?\s*~\s*\d{1,2}\.\d{1,2}\.?\s*,\s*\d+\s*주\s*\)/;
    var titleText = '(' + (mon.getMonth() + 1) + '.' + mon.getDate() + ' ~ ' + (fri.getMonth() + 1) + '.' + fri.getDate() + ', ' + week + '주)';
    var headWrites = [];
    for (var r = 0; r <= hr; r++) {
      for (var c = 0; c < maxC; c++) {
        if (!fx[r][c] && typeof vals[r][c] === 'string' && titleRe.test(vals[r][c])) {
          headWrites.push({ r: r + 1, c: c + 1, v: vals[r][c].replace(titleRe, titleText) });
        }
      }
    }

    var dayRe = /^\s*(\d{1,2})\s*\/\s*(\d{1,2})(\s*)\(\s*([월화수목금])\s*\)\s*$/;
    for (var r2 = 0; r2 < maxR; r2++) {
      for (var c2 = 0; c2 < maxC; c2++) {
        if (fx[r2][c2] || typeof vals[r2][c2] !== 'string') continue;
        var dm = dayRe.exec(vals[r2][c2]);
        if (!dm) continue;
        var dt = days[APP_CFG.DAYS.indexOf(dm[4])];
        var sep = dm[3].indexOf('\n') >= 0 ? '\n' : dm[3];
        headWrites.push({ r: r2 + 1, c: c2 + 1, v: (dt.getMonth() + 1) + '/' + dt.getDate() + sep + '(' + dm[4] + ')' });
      }
    }
    ttWriteCellsBatched_(dst, headWrites);

    var maps = ttBuildSpecialistMaps_(config);
    var layout = ttScanLayout_(dst, hr, config);
    var nwClearA1 = [];
    var nwTagWrites = [];
    layout.classes.forEach(function (cb) {
      var cVals = ttLayoutSlice_(dst, layout, 'vals', cb.row + 1, cb.col + 1, 6, 5);
      for (var p = 0; p < 6; p++) {
        for (var d = 0; d < 5; d++) {
          var sub = ttNormalizeSubject_(cVals[p][d]);
          if (sub && !maps.byClassLabel[sub]) nwClearA1.push(nwA1_(cb.row + 1 + p, cb.col + 1 + d));

          else if (sub && sub !== ttNorm_(cVals[p][d])) nwTagWrites.push({ r: cb.row + 1 + p, c: cb.col + 1 + d, v: sub });
        }
      }
    });
    ttClearCellsA1_(dst, nwClearA1);
    ttWriteCellsBatched_(dst, nwTagWrites);

    var hRow = -1, hCol = -1;
    for (var rr = 0; rr < Math.min(maxR, 14) && hRow < 0; rr++) {
      for (var cc = 5; cc < Math.min(maxC, 24); cc++) {
        if (ttNorm_(vals[rr][cc]) === '과목') { hRow = rr; hCol = cc; break; }
      }
    }
    if (hRow >= 0) {
      var firstC = hCol + 1, lastC = hCol;
      for (var cc2 = firstC; cc2 < maxC; cc2++) {
        var h = ttNorm_(vals[hRow][cc2]);

        if (!h || h === '합계') break;
        lastC = cc2;
      }
      var rowOf = {};
      for (var rr2 = hRow + 1; rr2 <= Math.min(hRow + 8, maxR - 1); rr2++) {
        var lab = ttNorm_(vals[rr2][hCol]);
        if (lab) rowOf[lab] = rr2 + 1;
      }
      if (rowOf['전주'] && rowOf['누계']) {
        var ref = '\'' + src.getName().replace(/'/g, '\'\'') + '\'!';
        var prevFormulas = [];
        for (var cc3 = firstC + 1; cc3 <= lastC + 1; cc3++) {
          prevFormulas.push('=' + ref + nwA1_(rowOf['누계'], cc3));
        }
        dst.getRange(rowOf['전주'], firstC + 1, 1, prevFormulas.length).setFormulas([prevFormulas]);
      }
    }

    dst.getRange(hr + 1, 2, Math.max(1, ttLearningLastRow_(hr) - hr), 4).clearContent();
    designSisuBox_(dst);

    var fxProps = PropertiesService.getDocumentProperties();
    layout.specialists.forEach(function (sb) {
      var jc = dst.getRange(sb.row + 7, sb.col);
      if (String(jc.getFormula() || '').indexOf(APP_CFG.SHORTAGE_REASON) < 0) return;
      var savedFx = fxProps.getProperty('TT_FX_' + src.getSheetId() + '_' + jc.getA1Notation());
      if (savedFx) jc.setFormula(savedFx);
    });

    var dstSisu = ttReadSisuInfo_(dst, hr);
    var dstRule = ttResolveDailyPeriods_(dst, hr, layout, dstSisu);
    if (!dstRule.b35Invalid) ttApplyNoClassBackgrounds_(dst, layout, dstRule.periods, config);

    protectAllSheets(dst);

    if (typeof neisForgetCurrentWeek_ === 'function') neisForgetCurrentWeek_();
    sbEnsureSidebarButton_(dst);
    SpreadsheetApp.flush();
    var doneMsg = '\'' + nextName + '\' 탭을 생성했습니다. ([시간표 도구 열기] 버튼이 안 보이면 새로고침(F5))';

    var copiedB35 = String(dst.getRange(ttGetB35Row_(hr), 2).getDisplayValue() || '').trim();
    if (/^[0-6]{5}$/.test(copiedB35) && copiedB35.indexOf('0') >= 0) {
      ss.toast(doneMsg + '\n지난주 수업시수(B' + ttGetB35Row_(hr) + ': ' + copiedB35 + ')를 그대로 가져왔습니다. 이번 주 수업시수가 맞는지 확인해 주세요.', '다음주 추가', 12);
    } else {
      ss.toast(doneMsg, '다음주 추가', 7);
    }
  } finally {
    lock.releaseLock();
  }
}

function sbRunAction(action, param, selectedName) {

  if (selectedName) {
    var ss0 = SpreadsheetApp.getActiveSpreadsheet();
    var act0 = ss0.getActiveSheet();
    if (!act0 || ttHeaderRow_(act0) < 0) {
      var sel0 = ss0.getSheetByName(String(selectedName));
      if (sel0 && ttHeaderRow_(sel0) > 0) ss0.setActiveSheet(sel0);
    }
  }
  switch (action) {
    case 'clearSpec':
      sbClearSpecialistTimetable();
      break;
    case 'clearClass':
      sbClearClassTimetable();
      break;
    case 'spec':
      autoAssignSpecialistTimetable();
      break;
    case 'classAll':
      autoAssignClassTimetable();
      break;
    case 'classSingle':
      ttRunClassTimetableAssign_(String(param));
      break;
    case 'nextWeek':
      addNextWeekTab();
      return getInitialAppState();
    case 'hwpx':
      makeWeeklyHwpx();
      break;
    case 'noClassBg':
      applyNoClassBackgroundsHere();
      break;
    case 'sisuBox':
      if (!designSisuBox_(SpreadsheetApp.getActiveSheet())) {
        throw new Error('주차 탭(과목·학습내용 제목이 있는 탭)을 연 상태에서 실행해 주세요.');
      }
      break;
    case 'applyPeGrid':
      return applyPeGridToActiveSheet(param);
    default:
      throw new Error('알 수 없는 작업입니다: ' + action);
  }
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var activeSh = ss.getActiveSheet();
  var config = loadAppConfig_();
  return {
    isInstalled: true,
    config: config,
    selectedSheetName: activeSh.getName(),
    guideData: sbBuildGuideData_(activeSh, config)
  };
}

function sbClearSpecialistTimetable() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getActiveSheet();
  var config = loadAppConfig_();
  var hr = ttHeaderRow_(sh);
  if (hr < 0) throw new Error('주간학습안내 탭에서 실행해 주세요.');

  var layout = ttScanLayout_(sh, hr, config);
  var maps = ttBuildSpecialistMaps_(config);

  layout.specialists.forEach(function (sb) {
    sh.getRange(sb.row + 1, sb.col + 1, 6, 5)
      .clearContent()
      .setFontColor(APP_CFG.COLORS.DEFAULT)
      .setFontSize(10);
    ttRestoreSpecialistJudgment_(sh, sb);
  });

  var clearA1 = [];
  layout.classes.forEach(function (cb) {
    var vals = ttLayoutSlice_(sh, layout, 'vals', cb.row + 1, cb.col + 1, 6, 5);
    for (var p = 0; p < 6; p++) {
      for (var d = 0; d < 5; d++) {
        var v = ttNormalizeSubject_(vals[p][d]);
        if (maps.byClassLabel[v]) clearA1.push(nwA1_(cb.row + 1 + p, cb.col + 1 + d));
      }
    }
  });
  ttClearCellsA1_(sh, clearA1);
  SpreadsheetApp.flush();
  ss.toast('전담시간표 내용을 모두 지웠습니다.', '전담 삭제 완료', 4);
}

function sbClearClassTimetable() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getActiveSheet();
  var config = loadAppConfig_();
  var hr = ttHeaderRow_(sh);
  if (hr < 0) throw new Error('주간학습안내 탭에서 실행해 주세요.');

  var layout = ttScanLayout_(sh, hr, config);
  var maps = ttBuildSpecialistMaps_(config);

  var clearA1 = [];
  layout.classes.forEach(function (cb) {
    var vals = ttLayoutSlice_(sh, layout, 'vals', cb.row + 1, cb.col + 1, 6, 5);
    for (var p = 0; p < 6; p++) {
      for (var d = 0; d < 5; d++) {
        var v = ttNormalizeSubject_(vals[p][d]);
        if (v && !maps.byClassLabel[v]) clearA1.push(nwA1_(cb.row + 1 + p, cb.col + 1 + d));
      }
    }
  });
  ttClearCellsA1_(sh, clearA1);
  SpreadsheetApp.flush();
  ss.toast('일반 학급시간표 내용을 지웠습니다. (전담 수업 칸은 보호됨)', '학급시간표 삭제 완료', 4);
}

function ttApplyNoClassBackgrounds_(sheet, layout, allowedPeriods, config, clearContent) {
  var noClassBg = APP_CFG.COLORS.NO_CLASS_BG;
  var grayKey = String(noClassBg).toLowerCase();
  var cleared = { cls: 0, spec: 0 };
  var clearA1 = [];

  var collectClear = function (b, kind) {
    if (!clearContent) return;
    var vals = ttLayoutSlice_(sheet, layout, 'vals', b.row + 1, b.col + 1, 6, 5);
    for (var p = 0; p < 6; p++) {
      for (var d = 0; d < 5; d++) {
        if (p < allowedPeriods[d]) continue;
        if (String(vals[p][d] || '').trim() === '') continue;
        clearA1.push(nwA1_(b.row + 1 + p, b.col + 1 + d));
        cleared[kind]++;
        ttSetLayoutCell_(layout, b.row + 1 + p, b.col + 1 + d, '', APP_CFG.COLORS.DEFAULT);
      }
    }
  };

  if (layout && layout.vals && layout.vals.length) {
    layout.bgs = sheet.getRange(layout.top, layout.left, layout.vals.length, layout.vals[0].length).getBackgrounds();
  }
  var writeBlock = function (b, bgs) {
    sheet.getRange(b.row + 1, b.col + 1, 6, 5).setBackgrounds(bgs);
    if (!layout.bgs) return;
    for (var p = 0; p < 6; p++) {
      var r = b.row + 1 + p - layout.top;
      if (r < 0 || r >= layout.bgs.length) continue;
      for (var d = 0; d < 5; d++) {
        var c = b.col + 1 + d - layout.left;
        if (c >= 0 && c < layout.bgs[r].length) layout.bgs[r][c] = bgs[p][d];
      }
    }
  };

  layout.classes.forEach(function (cb) {
    collectClear(cb, 'cls');
    var bgs = ttLayoutSlice_(sheet, layout, 'bgs', cb.row + 1, cb.col + 1, 6, 5);
    var changed = false;
    for (var p = 0; p < 6; p++) {
      for (var d = 0; d < 5; d++) {
        var cur = String(bgs[p][d] || '').toLowerCase();
        if (p >= allowedPeriods[d]) {
          if (cur !== grayKey) { bgs[p][d] = noClassBg; changed = true; }
        } else if (cur === grayKey) {
          bgs[p][d] = '#ffffff';
          changed = true;
        }
      }
    }
    if (changed) writeBlock(cb, bgs);
  });

  var cfgBg = config || loadAppConfig_();
  var maps = ttBuildSpecialistMaps_(cfgBg);
  var peHex = null;
  layout.specialists.forEach(function (sb) {
    collectClear(sb, 'spec');
    var bgs = ttLayoutSlice_(sheet, layout, 'bgs', sb.row + 1, sb.col + 1, 6, 5);
    var sp = maps.bySpecHeader[sb.subj] || {};
    var keepPeBg = !!(sp.peColorMode || ttIsSpecialistPe_(sp));
    var changed = false;
    for (var p = 0; p < 6; p++) {
      for (var d = 0; d < 5; d++) {
        var cur = String(bgs[p][d] || '').toLowerCase();
        if (p >= allowedPeriods[d]) {
          if (cur !== grayKey) { bgs[p][d] = noClassBg; changed = true; }
        } else if (keepPeBg) {

          if (cur === grayKey) {
            if (!peHex) peHex = peGridToHexMatrix_(cfgBg.peGrid);
            bgs[p][d] = peHex[p][d];
            changed = true;
          }
        } else if (cur !== '#ffffff') {
          bgs[p][d] = '#ffffff';
          changed = true;
        }
      }
    }
    if (changed) writeBlock(sb, bgs);
  });

  if (clearA1.length) {
    var rl = sheet.getRangeList(clearA1);
    rl.clearContent();
    rl.setFontColor(APP_CFG.COLORS.DEFAULT);
  }
  return cleared;
}

function ttHeaderRow_(sheet) {
  var n = Math.min(8, sheet.getMaxRows());
  var v = sheet.getRange(1, 1, n, 2).getDisplayValues();
  for (var i = 0; i < n; i++) {
    if (ttNorm_(v[i][0]) === '과목' && ttNorm_(v[i][1]) === '학습내용') return i + 1;
  }
  return -1;
}

function ttReadAuxSpecialistSisu_(sheet, hr) {
  var maxC = Math.min(sheet.getMaxColumns(), 34);
  if (maxC < 9) return {};
  var vals = sheet.getRange(hr, 8, 5, maxC - 8 + 1).getDisplayValues();
  var sumIdx = -1;
  for (var c = 0; c < vals[0].length; c++) {
    if (ttNorm_(vals[0][c]) === '합계') { sumIdx = c; break; }
  }
  if (sumIdx < 0) return {};

  var map = {};
  for (var c2 = sumIdx + 1; c2 < vals[0].length; c2++) {
    var subj = ttNorm_(vals[0][c2]);
    if (!subj) continue;
    var actVal = parseInt(String(vals[3][c2] || '').trim(), 10);
    var absCol = 8 + c2;
    map[subj] = {
      hours: isNaN(actVal) ? 0 : Math.max(0, actVal),
      a1: nwA1_(hr + 3, absCol)
    };
  }
  return map;
}

function ttResolveSpecialistWeeklyHours_(sp, sisu, auxSisuMap) {
  var sName = ttNorm_(sp.subject);
  if (auxSisuMap && auxSisuMap[sName]) {
    return auxSisuMap[sName].hours;
  }
  if ((Number(sp.weeklyHours) || 0) > 0) {
    return Number(sp.weeklyHours);
  }
  var reqKey = ttNorm_(sp.parentSubject) || sName;
  return Math.max(0, (sisu && sisu[reqKey]) || 0);
}

function ttBuildSpecialistMaps_(config) {
  var bySpecHeader = {};
  var byClassLabel = {};
  (config.specialists || []).forEach(function (sp) {
    var sn = ttNorm_(sp.subject);
    var cl = ttNorm_(sp.classLabel) || sn;
    if (sn) bySpecHeader[sn] = sp;
    if (cl) byClassLabel[cl] = sp;
  });
  return { bySpecHeader: bySpecHeader, byClassLabel: byClassLabel };
}

function ttScanLayout_(sheet, hr, config) {
  var top = hr + 4;
  var maxR = Math.min(sheet.getMaxRows(), hr + 85);
  var maxC = Math.min(sheet.getMaxColumns(), 45);
  var rows = Math.max(1, maxR - top + 1);
  var cols = Math.max(1, maxC - 7 + 1);

  var rng = sheet.getRange(top, 7, rows, cols);
  var vals = rng.getDisplayValues();
  var colors = rng.getFontColors();

  var maps = ttBuildSpecialistMaps_(config || loadAppConfig_());
  var classes = [];
  var classesByNum = {};
  var specialists = [];
  var specialistsBySubj = {};
  var gradePrefix = ((config && config.grade) || 5) + '-';

  for (var r = 0; r < rows - 6; r++) {
    for (var c = 0; c < cols - 5; c++) {
      var head = ttNorm_(vals[r][c]);
      var nextCell = ttNorm_(vals[r][c + 1]);
      if (!head || nextCell.indexOf('월') < 0) continue;

      var absR = top + r;
      var absC = 7 + c;
      var cm = /^([1-9]\d?)반$/.exec(head);
      if (cm) {
        var cBlock = { cls: cm[1], row: absR, col: absC };
        classes.push(cBlock);
        classesByNum[cm[1]] = cBlock;
        continue;
      }

      var specSubj = maps.bySpecHeader[head] ? head : head.split('-')[0];
      if (maps.bySpecHeader[specSubj] || /^(영어|과학|도덕|체육|보건|음악|미술|실과|자율|동아리|즐생)/.test(specSubj)) {
        var sBlock = { subj: specSubj, row: absR, col: absC };
        specialists.push(sBlock);
        if (!specialistsBySubj[specSubj]) specialistsBySubj[specSubj] = [];
        specialistsBySubj[specSubj].push(sBlock);
      }
    }
  }

  return {
    top: top, left: 7, vals: vals, colors: colors,
    classes: classes, classesByNum: classesByNum,
    specialists: specialists, specialistsBySubj: specialistsBySubj,
    gradePrefix: gradePrefix
  };
}

function ttLayoutSlice_(sheet, layout, kind, row, col, numRows, numCols) {
  var src = layout ? layout[kind] : null;
  if (src && src.length) {
    var r0 = row - layout.top, c0 = col - layout.left;
    if (r0 >= 0 && c0 >= 0 && r0 + numRows <= src.length && c0 + numCols <= src[0].length) {
      var out = [];
      for (var r = 0; r < numRows; r++) out.push(src[r0 + r].slice(c0, c0 + numCols));
      return out;
    }
  }
  var rng = sheet.getRange(row, col, numRows, numCols);
  if (kind === 'colors') return rng.getFontColors();
  if (kind === 'bgs') return rng.getBackgrounds();
  return rng.getDisplayValues();
}

function ttGetLayoutVal_(layout, absR, absC) {
  var r = absR - layout.top, c = absC - layout.left;
  if (r < 0 || r >= layout.vals.length || c < 0 || c >= layout.vals[0].length) return '';
  return String(layout.vals[r][c] || '').trim();
}

function ttSetLayoutCell_(layout, absR, absC, val, color) {
  var r = absR - layout.top, c = absC - layout.left;
  if (r < 0 || r >= layout.vals.length || c < 0 || c >= layout.vals[0].length) return;
  layout.vals[r][c] = val;
  if (color) layout.colors[r][c] = color;
}

function ttFindHitBlock_(blocks, r, c) {
  for (var i = 0; i < blocks.length; i++) {
    var b = blocks[i];
    if (r >= b.row + 1 && r <= b.row + 6 && c >= b.col + 1 && c <= b.col + 5) {
      return { block: b, period: r - b.row - 1, day: c - b.col - 1 };
    }
  }
  return null;
}

function ttSpecFontColorArg_(meta) {
  return (meta && (meta.peColorMode || ttIsSpecialistPe_(meta))) ? null : (meta ? meta.color : null) || APP_CFG.COLORS.DEFAULT;
}

function ttClearSpecEntryIfMatch_(sheet, layout, subj, p, d, clsNum, fontColor) {
  (layout.specialistsBySubj[subj] || []).forEach(function (sb) {
    var sr = sb.row + 1 + p, sc = sb.col + 1 + d;
    var curList = ttParseClassNumList_(ttGetLayoutVal_(layout, sr, sc));
    var idx = curList.indexOf(String(clsNum));
    if (idx >= 0) {
      curList.splice(idx, 1);
      var target = sheet.getRange(sr, sc);
      var color = fontColor;
      if (color == null) {
        var kind = ttClassifyBgColor_(target.getBackground());
        color = kind === 'blue' ? APP_CFG.COLORS.PE_BLUE : (kind === 'red' ? APP_CFG.COLORS.PE_RED : APP_CFG.COLORS.DEFAULT);
      }
      var formatted = ttFormatSpecCell_(sheet, target, curList, layout.gradePrefix, color);
      ttSetLayoutCell_(layout, sr, sc, formatted, curList.length ? color : APP_CFG.COLORS.DEFAULT);
    }
  });
}

function ttParseClassNumList_(text) {
  var raw = String(text == null ? '' : text).trim();
  if (!raw) return [];
  var parts = raw.split(/[,/\s]+/);
  var list = [];
  for (var i = 0; i < parts.length; i++) {
    var tok = parts[i].trim();
    if (!tok) continue;
    var m = /^(?:[1-6]-)?([1-9]\d?)$/.exec(tok);
    if (!m) return [];
    if (list.indexOf(m[1]) < 0) list.push(m[1]);
  }
  return list.sort(function (a, b) { return Number(a) - Number(b); });
}

function ttFormatSpecCell_(sheet, cell, clsNums, gradePrefix, fontColor) {
  var sorted = (clsNums || []).slice().sort(function (a, b) { return Number(a) - Number(b); });
  if (!sorted.length) {
    cell.clearContent().setFontColor(APP_CFG.COLORS.DEFAULT).setFontSize(10);
    return '';
  }
  var text = sorted.map(function (c) { return gradePrefix + c; }).join('/');
  cell.setValue(text)
    .setFontColor(fontColor || APP_CFG.COLORS.DEFAULT)
    .setFontSize(10);
  return text;
}

function ttParseClassNum_(text) {
  var m = /^(?:[1-6]-)?([1-9]\d?)$/.exec(ttNorm_(text));
  return m ? m[1] : '';
}

function ttNormalizeSubject_(s) {
  return ttNorm_(s).replace(TT_COVER_TAG_RE, '');
}

var TT_COVER_TAG_RE = /\(\d{1,2}반?\)$/;

function ttStripCoverTag_(s) {
  return String(s == null ? '' : s).replace(/\s*\(\s*\d{1,2}\s*반?\s*\)\s*$/, '');
}

function ttNorm_(s) {
  return String(s == null ? '' : s).replace(/\s+/g, '');
}

function ttRegexEscape_(s) {
  return String(s == null ? '' : s).replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function ttClassifyBgColor_(hex) {
  var m = /^#?([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})/i.exec(String(hex || ''));
  if (!m) return '';
  var r = parseInt(m[1], 16), g = parseInt(m[2], 16), b = parseInt(m[3], 16);
  if (Math.max(r, g, b) - Math.min(r, g, b) < 18) return '';
  if (r > g + 18 && r > b + 18 && r >= 160) return 'red';
  if (b > r + 18 && b > g + 10 && b >= 160) return 'blue';
  return '';
}

function ttReadSisuInfo_(sheet, hr) {
  var maxR = Math.min(sheet.getMaxRows(), hr + 8);
  var maxC = Math.min(sheet.getMaxColumns(), 30);
  var vals = sheet.getRange(hr, 6, maxR - hr + 1, maxC - 6 + 1).getDisplayValues();
  var hRow = -1, hCol = -1;
  for (var r = 0; r < vals.length && hRow < 0; r++) {
    for (var c = 0; c < vals[r].length; c++) {
      if (ttNorm_(vals[r][c]) === '과목') { hRow = r; hCol = c; break; }
    }
  }
  if (hRow < 0) return null;
  var actualRow = -1;
  for (var r2 = hRow + 1; r2 < vals.length; r2++) {
    if (ttNorm_(vals[r2][hCol]) === '실시') { actualRow = r2; break; }
  }
  if (actualRow < 0) return null;

  var counts = {}, sum = 0, total = null;
  for (var c2 = hCol + 1; c2 < vals[hRow].length; c2++) {
    var subj = ttNorm_(vals[hRow][c2]);
    if (!subj) break;
    var num = parseInt(String(vals[actualRow][c2] || '').trim(), 10) || 0;
    if (subj === '합계') { total = num; break; }
    counts[subj] = num;
    sum += num;
  }
  return { counts: counts, total: total === null ? sum : total };
}

function ttChangcheOffset_(grid, allowedPeriods, generalCounts, existingCnt, ccWordSet, ccLabelSet) {

  var total = 0, byArea = { '자율': 0, '동아리': 0, '진로': 0 };
  for (var d = 0; d < 5; d++) {
    for (var p = 0; p < allowedPeriods[d]; p++) {
      var cur = grid[p][d];
      if (!cur) continue;
      var base = cur.replace(/\([^)]*\)/g, '');
      if (byArea.hasOwnProperty(base)) { byArea[base]++; total++; }
      else if (ccWordSet[base] || ccLabelSet[cur]) total++;
    }
  }

  var matched = 0;
  ['자율', '동아리', '진로'].forEach(function (a) { matched += Math.min(byArea[a], generalCounts[a] || 0); });
  var extra = total - matched;
  var out = {};
  ['자율', '진로', '동아리'].forEach(function (sub) {
    var left = Math.max(0, (generalCounts[sub] || 0) - (existingCnt[sub] || 0));
    var take = Math.min(left, extra);
    out[sub] = take;
    extra -= take;
  });
  return out;
}

function ttReadChangcheBreakdown_(sheet, hr) {
  var counts = { '자율': 0, '동아리': 0, '진로': 0 };
  var first = hr + 1;
  var maxR = Math.min(sheet.getMaxRows(), 33 + (hr - 2));
  if (maxR < first) return { counts: counts, total: 0 };

  var vals = sheet.getRange(first, 1, maxR - first + 1, 2).getDisplayValues();
  var curA = '';
  for (var i = 0; i < vals.length; i++) {
    var a = ttNorm_(vals[i][0]);
    var b = String(vals[i][1] || '').trim();
    if (a) curA = a;
    if (/^자율/.test(curA) && b) counts['자율']++;
    else if (/^동아리/.test(curA) && b) counts['동아리']++;
    else if (/^진로/.test(curA) && b) counts['진로']++;
  }
  return { counts: counts, total: counts['자율'] + counts['동아리'] + counts['진로'] };
}

function ttGetB35Row_(hr) {
  return 35 + ((hr > 0 ? hr : 2) - 2);
}

function ttLearningLastRow_(hr) {
  return ttGetB35Row_(hr) - 2;
}

function ttButtonRow_(sh) {
  return ttGetB35Row_(ttHeaderRow_(sh)) + 1;
}

function designSisuBox_(sh) {
  var hr = ttHeaderRow_(sh);
  if (hr < 0) return false;
  var row = ttGetB35Row_(hr);
  if (row > sh.getMaxRows()) return false;
  var aCell = sh.getRange(row, 1), bCell = sh.getRange(row, 2), cCell = sh.getRange(row, 3);
  var cur = String(bCell.getDisplayValue() || '').trim();
  if (/^\d{1,4}$/.test(cur) && typeof bCell.getValue() === 'number') cur = ('00000' + cur).slice(-5);
  var val = /^[0-6]{5}$/.test(cur) ? cur : '66566';
  bCell.setNumberFormat('@').setValue(val);

  aCell.setValue('시수').setBackground('#1f3b63').setFontColor('#ffffff').setFontWeight('bold')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');
  bCell.setBackground('#fff8e1').setFontColor('#3c4043').setFontWeight('bold').setFontSize(12)
    .setHorizontalAlignment('center').setVerticalAlignment('middle');
  cCell.setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle');

  sh.getRange(row - 1, 2).setValue('▼ 이번 주 수업시수  (월·화·수·목·금 5자리)')
    .setFontSize(9).setFontWeight('bold').setFontColor('#5f6368');

  var keep = sh.getConditionalFormatRules().filter(function (r) {
    var rs = r.getRanges();
    return !(rs.length === 1 && rs[0].getRow() === row && rs[0].getColumn() === 3);
  });
  keep.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('일치').setBackground('#e8f0fe').setRanges([cCell]).build());
  keep.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('불일치').setBackground('#fce8e6').setRanges([cCell]).build());
  sh.setConditionalFormatRules(keep);

  if (hr > 0) ttEvaluateB35AndMarkC35_(sh, hr, null);
  return true;
}

function ttReadB35_(sheet, hr) {
  var bRow = ttGetB35Row_(hr);
  var bCell = sheet.getRange(bRow, 2);
  var raw = String(bCell.getDisplayValue() || '').trim();
  if (/^\d{1,4}$/.test(raw) && typeof bCell.getValue() === 'number') {
    raw = ('00000' + raw).slice(-5);
  }
  var digits = /^[0-6]{5}$/.test(raw) ? raw.split('').map(Number) : null;
  return { raw: raw, digits: digits, b35Row: bRow };
}

function ttEvaluateB35AndMarkC35_(sheet, hr, preloadedSisuInfo) {
  var bRow = ttGetB35Row_(hr);
  var cCell = sheet.getRange(bRow, 3);
  var raw = ttReadB35_(sheet, hr).raw;
  if (!/^[0-6]{5}$/.test(raw)) {

    var badMark = raw ? '확인필요' : '미입력';
    if (String(cCell.getDisplayValue() || '').trim() !== badMark) {
      cCell.setValue(badMark)
        .setFontColor(raw ? APP_CFG.COLORS.MISMATCH_RED : '#80868b')
        .setFontWeight('bold');
    }
    return { hasB35: false, invalid: !!raw, raw: raw, b35Row: bRow };
  }
  var digits = raw.split('').map(function (ch) { return parseInt(ch, 10); });
  var b35Sum = digits.reduce(function (a, b) { return a + b; }, 0);
  var sisuInfo = preloadedSisuInfo || ttReadSisuInfo_(sheet, hr);
  var sisuTotal = sisuInfo ? sisuInfo.total : 0;
  var isMatch = (b35Sum === sisuTotal);
  var wantMark = isMatch ? '일치' : '불일치';
  if (String(cCell.getDisplayValue() || '').trim() !== wantMark) {
    cCell.setValue(wantMark)
      .setFontColor(isMatch ? APP_CFG.COLORS.MATCH_BLUE : APP_CFG.COLORS.MISMATCH_RED)
      .setFontWeight('bold');
  }
  return { hasB35: true, b35Row: bRow, digits: digits, b35Sum: b35Sum, sisuTotal: sisuTotal, isMatch: isMatch };
}

function ttB35InvalidMsg_(rule) {
  return 'B' + rule.b35Row + ' 수업시수가 "' + (rule.b35Raw || rule.raw || '') + '"입니다. 월~금 수업 교시 수를 5자리 숫자로 적어 주세요. 한 자리는 0~6입니다. (예: 66566)';
}

function ttResolveDailyPeriods_(sheet, hr, layout, sisuInfo) {
  var b35Res = ttEvaluateB35AndMarkC35_(sheet, hr, sisuInfo);
  var periods = b35Res.hasB35 ? b35Res.digits.slice() : APP_CFG.DEFAULT_PERIODS.slice();
  return {
    periods: periods,
    hasB35: b35Res.hasB35,
    b35Invalid: !!b35Res.invalid,
    b35Raw: b35Res.raw || '',
    b35Row: b35Res.b35Row,
    b35Sum: b35Res.b35Sum || 0,
    sisuTotal: b35Res.sisuTotal || 0,
    isMatch: b35Res.hasB35 ? b35Res.isMatch : true
  };
}

function ttMarkSpecialistShortage_(sheet, sb) {
  var judgeCell = sheet.getRange(sb.row + 7, sb.col);
  var curFx = String(judgeCell.getFormula() || '');
  if (curFx && curFx.indexOf(APP_CFG.SHORTAGE_REASON) < 0) {
    PropertiesService.getDocumentProperties().setProperty('TT_FX_' + sheet.getSheetId() + '_' + judgeCell.getA1Notation(), curFx);
  }
  judgeCell.setFormula('=IF(LEN("HSTACK(IF(rsn")>0, HSTACK("불일치", "' + APP_CFG.SHORTAGE_REASON + '"), "")');
}

function ttRestoreSpecialistJudgment_(sheet, sb) {
  var judgeCell = sheet.getRange(sb.row + 7, sb.col);
  var curFx = String(judgeCell.getFormula() || '');
  if (curFx.indexOf(APP_CFG.SHORTAGE_REASON) < 0) return;
  var key = 'TT_FX_' + sheet.getSheetId() + '_' + judgeCell.getA1Notation();
  var props = PropertiesService.getDocumentProperties();
  var saved = props.getProperty(key);
  if (saved) {
    judgeCell.setFormula(saved);
    props.deleteProperty(key);
  }
}

function sbEnsureSidebarButton_(sh, force) {
  var btnRow = ttButtonRow_(sh);
  sbEnsureUpdateButton_(sh, force, btnRow);
  var hasNew = false;
  sh.getImages().forEach(function (img) {
    var isOurs = false, isNew = false;
    try { isOurs = img.getScript() === APP_CFG.OPEN_FN; } catch (e) {}
    if (!isOurs) return;
    try { isNew = img.getAltTextDescription() === APP_CFG.BTN_MARK; } catch (e2) {}
    if (isNew && !force && !hasNew) { hasNew = true; return; }
    try { img.remove(); } catch (e3) {}
  });
  if (hasNew) return;
  try {
    var img = sh.insertImage(sbButtonBlob_('open'), 2, btnRow, 6, 2);
    img.setWidth(APP_CFG.BTN_W).setHeight(APP_CFG.BTN_H).assignScript(APP_CFG.OPEN_FN);
    try { img.setAltTextTitle(APP_CFG.OPEN_TITLE); img.setAltTextDescription(APP_CFG.BTN_MARK); } catch (e4) {}
  } catch (err) {}
}

function ttClearCellsA1_(sheet, a1List) {
  if (!a1List.length) return;
  var rl = sheet.getRangeList(a1List);
  rl.clearContent();
  rl.setFontColor(APP_CFG.COLORS.DEFAULT);
}

function ttWriteCellsBatched_(sheet, writes) {
  writes.sort(function (a, b) { return (a.r - b.r) || (a.c - b.c); });
  var i = 0;
  while (i < writes.length) {
    var j = i;
    while (j + 1 < writes.length && writes[j + 1].r === writes[i].r && writes[j + 1].c === writes[j].c + 1) j++;
    var run = writes.slice(i, j + 1).map(function (w) { return w.v; });
    sheet.getRange(writes[i].r, writes[i].c, 1, run.length).setValues([run]);
    i = j + 1;
  }
}

function nwA1_(row, col) {
  var s = '';
  while (col > 0) { var m = (col - 1) % 26; s = String.fromCharCode(65 + m) + s; col = (col - 1 - m) / 26; }
  return s + row;
}

function ttShuffle_(arr) {
  for (var i = arr.length - 1; i > 0; i--) {
    var j = Math.floor(Math.random() * (i + 1));
    var t = arr[i]; arr[i] = arr[j]; arr[j] = t;
  }
  return arr;
}

function makeWeeklyHwpx() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getActiveSheet();
  var config = loadAppConfig_();

  if (!hwpxIsWeeklySheet_(sheet)) {
    throw new Error('주간학습안내 탭에서 실행해 주세요.');
  }
  var bad = hwpxCheckJudgments_(sheet, config);
  if (bad.length) {
    throw new Error('아직 시간표가 완성되지 않았습니다.\n아래 항목의 판정이 \'일치\'가 아닙니다. 모두 \'일치\'가 되면 다시 눌러 주세요.\n\n' + bad.join('\n'));
  }
  var tpl = hwpxLoadTemplate_(ss);
  if (!tpl) {
    hwpxShowDialog_({ mode: 'upload', sheetId: sheet.getSheetId() }, 'hwpx 양식 등록');
    return;
  }
  if ((Number(config.grade) || 5) <= 2 && typeof hwpxGetOrBuildGrade12Zip_ === 'function') {
    var res12 = hwpxGetOrBuildGrade12Zip_(ss, sheet, tpl, config);
    hwpxShowDialog_({ mode: 'result', result: res12 }, '주간학습안내 전체반 zip 파일');
    return;
  }
  var res = hwpxGetOrBuild_(ss, sheet, tpl, config);
  hwpxShowDialog_({ mode: 'result', result: res }, '주간학습안내 hwpx 파일');
}

function hwpxRegisterTemplate(b64, sheetId) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var config = loadAppConfig_();
  var files = hwpxUnzipB64_(b64);
  hwpxValidateTemplate_(files, config);
  hwpxSaveTemplate_(ss, b64);
  var sheet = hwpxSheetById_(ss, sheetId);
  if (!sheet) throw new Error('탭을 찾지 못했습니다. 탭에서 버튼을 다시 눌러 주세요.');
  var bad = hwpxCheckJudgments_(sheet, config);
  if (bad.length) throw new Error('아직 시간표가 완성되지 않았습니다.\n' + bad.join('\n'));
  if ((Number(config.grade) || 5) <= 2 && typeof hwpxGetOrBuildGrade12Zip_ === 'function') {
    return hwpxGetOrBuildGrade12Zip_(ss, sheet, hwpxLoadTemplate_(ss), config);
  }
  return hwpxGetOrBuild_(ss, sheet, hwpxLoadTemplate_(ss), config);
}

function resetHwpxTemplate() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  [HWPX_CFG.TEMPLATE_SHEET, HWPX_CFG.CACHE_SHEET].forEach(function (n) {
    var sh = ss.getSheetByName(n);
    if (!sh) return;
    if (n === HWPX_CFG.TEMPLATE_SHEET) hwpxOpenTemplateSheet_(sh);
    ss.deleteSheet(sh);
  });
}

function hwpxIsWeeklySheet_(sheet) {
  if (!sheet || sheet.getName().charAt(0) === '_') return false;
  return ttHeaderRow_(sheet) > 0;
}

function hwpxOffset_(sheet) {
  var hr = ttHeaderRow_(sheet);
  return hr > 0 ? hr - 2 : 0;
}

function hwpxSheetById_(ss, id) {
  var list = ss.getSheets();
  for (var i = 0; i < list.length; i++) if (String(list[i].getSheetId()) === String(id)) return list[i];
  return null;
}

function hwpxCheckJudgments_(sheet, config) {
  var hr = ttHeaderRow_(sheet);
  var top = hr + 4;
  var rows = Math.min(80, sheet.getMaxRows() - top + 1);
  var cols = Math.min(40, sheet.getMaxColumns() - 7 + 1);
  var rng = sheet.getRange(top, 7, rows, cols);
  var f = rng.getFormulas(), v = rng.getDisplayValues();

  var excludeHwpxSubjs = {};
  (config.specialists || []).forEach(function (sp) {
    if (sp.hwpxCheck === false) excludeHwpxSubjs[hwpxNorm_(sp.subject)] = true;
  });

  var bad = [];
  for (var r = 0; r < rows; r++) {
    for (var c = 0; c < cols; c++) {
      var fx = f[r][c];
      if (!fx || fx.indexOf(HWPX_CFG.JUDGE_MARK) < 0) continue;

      if (String(v[r][c]).trim() === '일치') continue;

      var label = '';
      for (var k = r - 1; k >= 0 && k >= r - 10; k--) {
        var t1 = hwpxNorm_(v[k][c]);
        var t2 = c > 0 ? hwpxNorm_(v[k][c - 1]) : '';
        var cand = (t1 && !/^\d+$/.test(t1)) ? t1 : ((t2 && !/^\d+$/.test(t2)) ? t2 : '');
        if (cand) { label = cand; break; }
      }
      if (label && excludeHwpxSubjs[label]) continue;

      var why = c + 1 < cols ? String(v[r][c + 1]).trim() : '';
      if (!why) why = String(v[r][c]).trim() || '판정 값 없음';
      bad.push('• ' + (label || sheet.getRange(top + r, 7 + c).getA1Notation()) + (why ? ' : ' + why : ''));
    }
  }

  if (hr > 0) {
    var b35 = ttEvaluateB35AndMarkC35_(sheet, hr, null);
    if (b35.invalid) bad.push('• ' + ttB35InvalidMsg_({ b35Row: b35.b35Row, b35Raw: b35.raw }));
    if (b35.hasB35 && !b35.isMatch) {
      bad.push('• 수업시수(B' + b35.b35Row + ') 합계 ' + b35.b35Sum + '시간 ≠ 실시 합계 ' + b35.sisuTotal + '시간');
    }

    if (b35.hasB35) {
      ttFindOffPeriodEntries_(ttScanLayout_(sheet, hr, config), b35.digits, config).forEach(function (o) {
        bad.push('• ' + o.cls + '반 ' + o.day + ' ' + o.period + '교시: 수업 없는 교시(회색 칸)에 "' + o.text + '"가 적혀 있습니다');
      });
    }
  }
  return bad;
}

function ttFindOffPeriodEntries_(layout, periods, config) {
  var out = [];
  if (!layout || !periods) return out;
  var ex = {};
  String((config && config.excludeKeywords) || '').split(',').forEach(function (w) {
    w = ttNorm_(w);
    if (w) ex[w] = true;
  });
  (layout.classes || []).forEach(function (cb) {
    for (var d = 0; d < 5; d++) {
      for (var p = Math.max(0, Number(periods[d]) || 0); p < 6; p++) {
        var text = String(ttGetLayoutVal_(layout, cb.row + 1 + p, cb.col + 1 + d) || '').trim();
        if (!text) continue;
        var base = ttNormalizeSubject_(text).replace(/\([^)]*\)/g, '');
        if (ex[base]) continue;
        out.push({ cls: cb.cls, d: d, p: p, day: APP_CFG.DAYS[d], period: p + 1, text: text });
      }
    }
  });
  return out;
}

function hwpxReadWeek_(sheet, config) {
  var hr = ttHeaderRow_(sheet);
  var off = hr - 2;
  var maxR = Math.min(85 + off, sheet.getMaxRows()), maxC = Math.min(45, sheet.getMaxColumns());
  var v = sheet.getRange(1, 1, maxR, maxC).getDisplayValues();
  var cell = function (r, c) { return (v[r - 1] && v[r - 1][c - 1] != null) ? String(v[r - 1][c - 1]) : ''; };

  var date = hwpxParseWeek_(cell(1 + off, 7)) || hwpxParseWeek_(sheet.getName());
  if (!date) throw new Error('제목 칸이나 탭 이름에서 날짜(예: 3.1 ~ 3.5, 1주)를 찾지 못했습니다.');

  var first = hr + 1;
  var mergeEnd = {};
  sheet.getRange(first, 1, maxR - first + 1, 1).getMergedRanges().forEach(function (m) {
    mergeEnd[m.getRow()] = m.getLastRow();
  });
  var subjects = [], cur = null, r = first;
  while (r <= Math.min(maxR, 33 + off)) {
    var a = cell(r, 1).trim();
    var rowVals = [cell(r, 2), cell(r, 3), cell(r, 4), cell(r, 5)];
    var empty = !a && rowVals.every(function (x) { return !String(x).trim(); });
    if (a) {
      var end = mergeEnd[r] || r;
      cur = { label: a, rows: [], notes: [] };
      subjects.push(cur);
      for (var k = r; k <= end; k++) hwpxPushLesson_(cur, cell(k, 2), cell(k, 3), cell(k, 4), cell(k, 5));
      r = end + 1;
      continue;
    }
    if (empty) { r++; continue; }
    if (cur) hwpxPushLesson_(cur, rowVals[0], rowVals[1], rowVals[2], rowVals[3]);
    r++;
  }
  subjects.forEach(function (s) {
    if (!s.rows.length) s.rows.push({ content: '', pages: '', lesson: '' });
    s.note = s.notes.join('\n');
    delete s.notes;
  });
  if (!subjects.length) throw new Error('A' + first + '부터 학습 내용을 찾지 못했습니다.');

  var sisu = {};
  outer:
  for (var rr = 1; rr <= 10 + off; rr++) {
    for (var cc = 6; cc <= 25; cc++) {
      if (hwpxNorm_(cell(rr, cc)) !== '과목') continue;
      var head = [];
      for (var c2 = cc + 1; c2 <= maxC && hwpxNorm_(cell(rr, c2)); c2++) {
        head.push({ c: c2, name: hwpxNorm_(cell(rr, c2)) });
      }
      for (var r2 = rr + 1; r2 <= rr + 8 && r2 <= maxR; r2++) {
        var lab = hwpxNorm_(cell(r2, cc));
        if (!lab) continue;
        sisu[lab] = {};
        head.forEach(function (h) { sisu[lab][h.name] = cell(r2, h.c).trim(); });
      }
      break outer;
    }
  }

  var layout = ttScanLayout_(sheet, hr, config);
  var sisuInfo = ttReadSisuInfo_(sheet, hr);
  var schedRule = ttResolveDailyPeriods_(sheet, hr, layout, sisuInfo);

  var classes = {};
  var cAll = null;
  if (layout.classes.length) {
    var r0 = Infinity, c0 = Infinity, r1 = 0, c1 = 0;
    layout.classes.forEach(function (cb) {
      r0 = Math.min(r0, cb.row + 1); c0 = Math.min(c0, cb.col + 1);
      r1 = Math.max(r1, cb.row + 6); c1 = Math.max(c1, cb.col + 5);
    });
    var allRng = sheet.getRange(r0, c0, r1 - r0 + 1, c1 - c0 + 1);
    cAll = { r0: r0, c0: c0, vals: allRng.getDisplayValues(), hex: hwpxFontHexGrid_(allRng) };
  }
  var cut = function (m, cb) {
    var out = [];
    for (var i = 0; i < 6; i++) out.push(m[cb.row + 1 - cAll.r0 + i].slice(cb.col + 1 - cAll.c0, cb.col + 1 - cAll.c0 + 5));
    return out;
  };
  layout.classes.forEach(function (cb) {
    var vals = cut(cAll.vals, cb);
    var hexGrid = cut(cAll.hex, cb);
    var grid = [];
    for (var p = 0; p < 6; p++) {
      var line = [];
      for (var d = 0; d < 5; d++) {

        var t = ttStripCoverTag_(String(vals[p][d] || '').replace(/\r/g, '').trim());

        line.push({ t: t, c: t ? hexGrid[p][d] : '#000000' });
      }
      grid.push(line);
    }
    classes[cb.cls] = grid;
  });

  return {
    date: date,
    subjects: subjects,
    sisu: sisu,
    classes: classes,
    allowedPeriods: schedRule.periods
  };
}

function hwpxPushLesson_(group, content, pages, lesson, note) {
  group.rows.push({
    content: String(content).replace(/\r/g, '').trim(),
    pages: String(pages).trim(),
    lesson: String(lesson).trim()
  });
  note = String(note).trim();
  if (note && group.notes.indexOf(note) < 0) group.notes.push(note);
}

function hwpxParseWeek_(s) {
  s = String(s || '');
  var m = /(\d{1,2})\.(\d{1,2})\.?\s*~\s*(\d{1,2})\.(\d{1,2})\.?\s*,\s*(\d+)\s*주/.exec(s);
  if (m) return { m1: +m[1], d1: +m[2], m2: +m[3], d2: +m[4], week: +m[5] };
  m = /(\d+)\s*주\s*\(\s*(\d{1,2})\.(\d{1,2})\.?\s*~\s*(\d{1,2})\.(\d{1,2})/.exec(s);
  if (m) return { m1: +m[2], d1: +m[3], m2: +m[4], d2: +m[5], week: +m[1] };
  return null;
}

function hwpxNormalizeHexColor_(hex) {
  var s = String(hex || '').trim().toUpperCase();
  if (!s || s === 'NONE' || s === '#000' || s === '#000000') return '#000000';
  if (/^#[0-9A-F]{3}$/.test(s)) {
    return '#' + s.charAt(1) + s.charAt(1) + s.charAt(2) + s.charAt(2) + s.charAt(3) + s.charAt(3);
  }
  if (/^#[0-9A-F]{6}$/.test(s)) return s;
  if (/^#[0-9A-F]{8}$/.test(s)) return '#' + s.substring(3);
  return '#000000';
}

function hwpxFontHexGrid_(rng) {
  var hexCols = rng.getFontColors();
  var objs = null;
  try { objs = rng.getFontColorObjects(); } catch (e) {}
  return hexCols.map(function (row, r) {
    return row.map(function (hex, c) {
      var fromObj = '';
      try {
        var o = objs && objs[r] ? objs[r][c] : null;
        if (o && o.getColorType() === SpreadsheetApp.ColorType.RGB) fromObj = o.asRgbColor().asHexString();
      } catch (e2) {}
      return hwpxNormalizeHexColor_(fromObj || hex);
    });
  });
}

function hwpxConfigSig_(config) {
  config = config || {};
  return [
    String(config.schoolName || ''),
    String(config.excludeKeywords || ''),
    (config.specialists || []).map(function (sp) {
      return [sp.subject, sp.classLabel, sp.parentSubject, sp.color, sp.peColorMode ? 1 : 0].join('|');
    }).join(';')
  ].join('#');
}

function hwpxGetOrCreateStyledCharPr_(head, baseId, height, textColor, cache) {
  var baseInfo = head && head.charPr ? head.charPr[baseId] : null;
  if (!baseInfo) return baseId;

  var normColor = hwpxNormalizeHexColor_(textColor);
  var baseColor = hwpxNormalizeHexColor_(baseInfo.color);
  if (baseInfo.height === height && baseColor === normColor) {
    return baseId;
  }

  var cacheKey = baseId + '_' + height + '_' + normColor;
  if (cache && cache[cacheKey]) return cache[cacheKey];

  var xml = head.xml;
  var re = new RegExp('<hh:charPr\\b[^>]*\\sid="' + baseId + '"[\\s\\S]*?</hh:charPr>');
  var m = re.exec(xml);
  if (!m) return baseId;

  var maxId = 0;
  Object.keys(head.charPr).forEach(function (k) { if (+k > maxId) maxId = +k; });
  var newId = String(maxId + 1);

  var openEnd = m[0].indexOf('>');
  var openTag = m[0].substring(0, openEnd + 1)
    .replace(/(\sid=")\d+(")/, '$1' + newId + '$2')
    .replace(/(\sheight=")\d+(")/, '$1' + height + '$2');
  if (/\stextColor="[^"]*"/.test(openTag)) {
    openTag = openTag.replace(/(\stextColor=")[^"]*(")/, '$1' + normColor + '$2');
  } else {
    openTag = openTag.replace(/^<hh:charPr\b/, '<hh:charPr textColor="' + normColor + '"');
  }
  var clone = openTag + m[0].substring(openEnd + 1);

  var endTag = '</hh:charProperties>';
  var pos = xml.indexOf(endTag);
  if (pos < 0) return baseId;

  xml = xml.substring(0, pos) + clone + xml.substring(pos);
  xml = xml.replace(/(<hh:charProperties\b[^>]*\bitemCnt=")(\d+)(")/, function (s, a, n, b) {
    return a + (+n + 1) + b;
  });
  head.xml = xml;
  head.charPr[newId] = { height: height, color: normColor };
  if (cache) cache[cacheKey] = newId;
  return newId;
}

function hwpxGetOrBuild_(ss, sheet, tpl, config) {
  var data = hwpxReadWeek_(sheet, config);
  var gradeNum = Number(config.grade) || 5;

  var hash = hwpxMd5_(JSON.stringify([HWPX_CFG.VERSION, APP_VERSION, tpl.hash, sheet.getName(), gradeNum, hwpxConfigSig_(config), data]));
  var tz = ss.getSpreadsheetTimeZone() || 'Asia/Seoul';
  var lock = LockService.getDocumentLock();
  ttWaitLock_(lock);
  try {
    var cache = hwpxGetSheet_(ss, HWPX_CFG.CACHE_SHEET, false);
    var row = hwpxCacheFindRow_(cache, sheet.getSheetId());
    var prev = row ? hwpxCacheRead_(cache, row) : null;
    if (prev && prev.hash === hash && prev.b64) {
      return { status: 'cached', b64: prev.b64, fileName: prev.fileName, savedAt: prev.savedAt, notes: prev.notes };
    }
    ss.toast(prev ? '마지막 작성 이후 수정된 내용이 있어 새로 작성합니다.' : '주간학습안내 hwpx 파일을 작성하고 있습니다.',
      '주간학습안내', 8);
    var built = hwpxBuild_(tpl.files, data, config);
    var b64 = Utilities.base64Encode(built.bytes);
    var fileName = hwpxFileName_(data.date, gradeNum);
    var savedAt = Utilities.formatDate(new Date(), tz, 'M월 d일 HH:mm');
    hwpxCacheWrite_(ss, cache, row, {
      sheetId: sheet.getSheetId(), tab: sheet.getName(), hash: hash, savedAt: savedAt,
      fileName: fileName, notes: built.notes, b64: b64
    });
    return {
      status: prev ? 'rebuilt' : 'new', b64: b64, fileName: fileName, savedAt: savedAt,
      prevSavedAt: prev ? prev.savedAt : '', notes: built.notes
    };
  } finally {
    lock.releaseLock();
  }
}

function hwpxFileName_(dt, grade) {
  return (grade || 5) + '학년 주간학습안내 ' + dt.week + '주(' + dt.m1 + '.' + dt.d1 + '~' + dt.m2 + '.' + dt.d2 + ').hwpx';
}

function hwpxGetSheet_(ss, name, protect) {
  var sh = ss.getSheetByName(name);
  if (sh) return sh;
  sh = ss.insertSheet(name, ss.getSheets().length);
  sh.hideSheet();
  if (protect) {

    sh.protect().setDescription('hwpx 양식 (스크립트용)').setWarningOnly(true);
  }
  return sh;
}

function hwpxOpenTemplateSheet_(sh) {
  var ps = sh.getProtections(SpreadsheetApp.ProtectionType.SHEET);
  for (var i = 0; i < ps.length; i++) {
    if (ps[i].isWarningOnly()) continue;
    if (!ps[i].canEdit()) {
      throw new Error('hwpx 양식은 처음 등록한 선생님이나 파일 주인만 바꿀 수 있게 잠겨 있습니다.\n' +
        '그 선생님이 [hwpx 양식 다시 등록하기]를 한 번 하면, 그 뒤로는 누구나 바꿀 수 있습니다.');
    }
    try { ps[i].setWarningOnly(true); } catch (e) {}
  }
}

function hwpxChunks_(b64) {
  var out = [];
  for (var i = 0; i < b64.length; i += HWPX_CFG.CHUNK) out.push('x' + b64.substring(i, i + HWPX_CFG.CHUNK));
  return out;
}

function hwpxCacheFindRow_(cache, sheetId) {
  var last = cache.getLastRow();
  if (last < 1) return 0;
  var ids = cache.getRange(1, 1, last, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(sheetId)) return i + 1;
  return 0;
}

function hwpxCacheRead_(cache, row) {
  var head = cache.getRange(row, 1, 1, 7).getValues()[0];
  var n = +head[6] || 0;
  var b64 = '';
  if (n > 0) {
    var parts = cache.getRange(row, 8, 1, n).getValues()[0];
    b64 = parts.map(function (x) { return String(x).substring(1); }).join('');
  }
  var notes = [];
  try { notes = JSON.parse(String(head[5]).substring(1) || '[]'); } catch (e) {}
  return { hash: String(head[2]).substring(1), savedAt: String(head[3]).substring(1),
           fileName: String(head[4]).substring(1), notes: notes, b64: b64 };
}

function hwpxCacheWrite_(ss, cache, row, rec) {
  var chunks = hwpxChunks_(rec.b64);
  var vals = [String(rec.sheetId), 'x' + rec.tab, 'x' + rec.hash, 'x' + rec.savedAt, 'x' + rec.fileName,
              'x' + JSON.stringify(rec.notes || []), chunks.length].concat(chunks);
  if (!row) row = cache.getLastRow() + 1;
  var width = Math.max(cache.getMaxColumns(), vals.length);
  if (cache.getMaxColumns() < vals.length) cache.insertColumnsAfter(cache.getMaxColumns(), vals.length - cache.getMaxColumns());
  cache.getRange(row, 1, 1, width).clearContent();
  var rng = cache.getRange(row, 1, 1, vals.length);
  rng.setNumberFormat('@');
  rng.setValues([vals]);
  var alive = {};
  ss.getSheets().forEach(function (s) { alive[String(s.getSheetId())] = 1; });
  var last = cache.getLastRow();
  var ids = cache.getRange(1, 1, last, 1).getValues();
  for (var i = ids.length - 1; i >= 0; i--) {
    if (ids[i][0] !== '' && !alive[String(ids[i][0])]) cache.deleteRow(i + 1);
  }
}

function hwpxSaveTemplate_(ss, b64) {
  var lock = LockService.getDocumentLock();
  ttWaitLock_(lock);
  try {
    var sh = hwpxGetSheet_(ss, HWPX_CFG.TEMPLATE_SHEET, true);
    hwpxOpenTemplateSheet_(sh);
    sh.clearContents();
    var chunks = hwpxChunks_(b64);
    if (sh.getMaxRows() < chunks.length + 1) sh.insertRowsAfter(sh.getMaxRows(), chunks.length + 1 - sh.getMaxRows());
    var rng = sh.getRange(1, 1, chunks.length + 1, 1);
    rng.setNumberFormat('@');
    rng.setValues([['x' + hwpxMd5_(b64) + '|' + chunks.length]].concat(chunks.map(function (c) { return [c]; })));
  } finally {
    lock.releaseLock();
  }
}

function hwpxLoadTemplate_(ss) {
  var sh = ss.getSheetByName(HWPX_CFG.TEMPLATE_SHEET);
  if (!sh || sh.getLastRow() < 2) return null;
  var head = String(sh.getRange(1, 1).getValue()).substring(1).split('|');
  var n = +head[1] || 0;
  if (!n) return null;
  var b64 = sh.getRange(2, 1, n, 1).getValues().map(function (r) { return String(r[0]).substring(1); }).join('');
  return { hash: head[0], files: hwpxUnzipB64_(b64) };
}

function hwpxUnzipB64_(b64) {
  var blob = Utilities.newBlob(Utilities.base64Decode(b64), 'application/zip', 'template.zip');
  var list = Utilities.unzip(blob);
  return list.map(function (b) { return { name: b.getName(), blob: b }; });
}

function hwpxValidateTemplate_(files, config) {
  if (Number(config && config.grade) <= 2 && typeof hwpxValidateTemplateGrade12_ === 'function') {
    hwpxValidateTemplateGrade12_(files);
    return;
  }
  var sec = hwpxFileText_(files, 'Contents/section0.xml');
  var head = hwpxFileText_(files, 'Contents/header.xml');
  if (!sec || !head) throw new Error('hwpx 파일이 아닙니다. 한글에서 저장한 .hwpx 파일을 골라 주세요.');
  var doc = hxParse_(sec);
  var t = hwpxFindTables_(doc);
  if (!t.main) throw new Error('양식에서 학습 내용 표(과목/학습 내용/쪽수/차시/비고)를 찾지 못했습니다.');
  if (!t.page2) throw new Error('양식에서 학급별 시간표 표(예: 5-1 시간표 …)를 찾지 못했습니다.');

  var rows = hxKids_(t.main, 'hp:tr'), hIdx = -1, gIdx = -1;
  for (var i = 0; i < rows.length && hIdx < 0; i++) {
    var names = hxKids_(rows[i], 'hp:tc').map(function (tc) { return hwpxNorm_(hwpxCellText_(tc)); });
    if (names.indexOf('과목') >= 0 && names.indexOf('학습내용') >= 0) hIdx = i;
  }
  gIdx = hwpxFindNoticeRow_(rows, hIdx, t.main);
  if (hIdx < 0) throw new Error('양식의 학습 내용 표에서 "과목"·"학습 내용" 제목 줄을 찾지 못했습니다.');
  if (gIdx < 0) {
    throw new Error('양식의 학습 내용 표 아래쪽에서 "가정통신" 줄을 찾지 못했습니다.\n' +
      '학습 내용 칸 바로 아래 줄의 첫 칸에 "가정통신"(또는 가정통신문·알림사항·안내사항·전달사항)이라고 적혀 있어야 합니다.');
  }
}

function hwpxIsNoticeLabel_(text) {
  var t = hwpxNorm_(text).replace(/^[^0-9A-Za-z가-힣]+/, '');
  return /^(가정통신|알림사항|안내사항|전달사항)/.test(t);
}

function hwpxFindNoticeRow_(rows, hIdx, tbl) {
  if (hIdx < 0) return -1;
  var headFirst = hxKids_(rows[hIdx], 'hp:tc')[0];
  var leftCol = headFirst ? hwpxCellInfo_(headFirst, tbl).col : 0;
  for (var j = hIdx + 1; j < rows.length; j++) {
    var first = hxKids_(rows[j], 'hp:tc')[0];
    if (!first || hwpxCellInfo_(first, tbl).col !== leftCol) continue;
    if (hwpxIsNoticeLabel_(hwpxCellText_(first))) return j;
  }
  return -1;
}

function hwpxFileText_(files, name) {
  for (var i = 0; i < files.length; i++) if (files[i].name === name) return files[i].blob.getDataAsString('UTF-8');
  return null;
}

function hwpxBuild_(files, data, config) {
  var header = hwpxFileText_(files, 'Contents/header.xml');
  var section = hwpxFileText_(files, 'Contents/section0.xml');
  var out = hwpxFillSection_(section, header, data, config);
  var entries = [];
  var names = files.map(function (f) { return f.name; });
  if (names.indexOf('mimetype') < 0) names.unshift('mimetype');
  else { names.splice(names.indexOf('mimetype'), 1); names.unshift('mimetype'); }
  names.forEach(function (name) {
    var bytes;
    if (name === 'mimetype') bytes = hwpxUtf8_('application/hwp+zip');
    else if (name === 'Contents/section0.xml') bytes = hwpxUtf8_(out.section);
    else if (name === 'Contents/header.xml') bytes = hwpxUtf8_(out.header);
    else if (name === 'Preview/PrvText.txt') bytes = hwpxUtf8_(out.preview);
    else if (name === 'Preview/PrvImage.png') bytes = Utilities.base64Decode(HWPX_BLANK_PNG);
    else {
      for (var i = 0; i < files.length; i++) if (files[i].name === name) bytes = files[i].blob.getBytes();
    }
    entries.push({ name: name, bytes: bytes, store: name === 'mimetype' });
  });
  return { bytes: hwpxZip_(entries), notes: out.notes };
}

function hwpxUtf8_(str) {
  return Utilities.newBlob('').setDataFromString(str, 'UTF-8').getBytes();
}

function hwpxFillSection_(sectionXml, headerXml, data, config) {
  var doc = hxParse_(sectionXml);
  var head = { xml: headerXml, charPr: hwpxCharPrMap_(headerXml), paraPr: hwpxParaPrMap_(headerXml) };
  var notes = [];
  var t = hwpxFindTables_(doc);
  if (!t.main || !t.page2) throw new Error('등록된 양식에서 표를 찾지 못했습니다. 양식을 다시 등록해 주세요.');

  var sec = hxFirst_(doc, 'hs:sec') || doc;
  var budget = hwpxPageSlack_(sec, t.main);

  var fontNote = hwpxFillMainTable_(t.main, data, head, budget);
  if (fontNote) notes.push(fontNote);

  if (t.small) {
    hwpxApplySmallTableShade_(t.small, head, data.allowedPeriods || APP_CFG.DEFAULT_PERIODS);
  }

  var missing = hwpxFillPage2_(t.page2, data, head, config);
  if (missing.length) notes.push(missing.join(', ') + ' 시간표를 시트에서 찾지 못해 빈칸으로 두었습니다.');

  hwpxSetPage2Break_(sec, t);

  var tops = hxKids_(sec, 'hp:p');
  tops.forEach(function (p) { hxStrip_(p, 'hp:linesegarray'); });
  hxStrip_(t.main, 'hp:linesegarray');
  hxStrip_(t.page2, 'hp:linesegarray');

  return {
    section: hxSerialize_(doc),
    header: head.xml,
    preview: hwpxPreviewText_(data, config),
    notes: notes
  };
}

function hwpxApplySmallTableShade_(smallTbl, head, allowedPeriods) {
  var bfMap = {};
  var maxBfId = 0;
  var re = /<hh:borderFill\b[^>]*\bid="(\d+)"[\s\S]*?<\/hh:borderFill>/g, m;
  while ((m = re.exec(head.xml))) {
    var idNum = +m[1];
    if (idNum > maxBfId) maxBfId = idNum;
    bfMap[m[1]] = m[0];
  }

  var tplGrayBfId = null;
  var tplWhiteBfId = null;
  var grayBrushXml = '<hc:fillBrush><hc:winBrush faceColor="#CCCCCC" hatchColor="#999999" alpha="0"/></hc:fillBrush>';

  hxKids_(smallTbl, 'hp:tr').forEach(function (tr) {
    hxKids_(tr, 'hp:tc').forEach(function (tc) {
      var ci = hwpxCellInfo_(tc, smallTbl);
      if (ci.row < 2 || ci.col < 1) return;
      var bfId = hxAttr_(tc, 'borderFillIDRef');
      if (!bfId || !bfMap[bfId]) return;
      var bfXml = bfMap[bfId];
      var fm = /<hc:winBrush\b[^>]*\bfaceColor="([^"]*)"/i.exec(bfXml);
      var fc = fm ? fm[1].toUpperCase() : 'NONE';
      var isGray = (fc !== 'NONE' && fc !== '#FFFFFF' && fc !== '');
      if (isGray && !tplGrayBfId) {
        tplGrayBfId = bfId;
        var bm = /<([a-zA-Z0-9_]+:fillBrush)\b[\s\S]*?<\/\1>/.exec(bfXml);
        if (bm) grayBrushXml = bm[0];
      } else if (!isGray && !tplWhiteBfId) {
        tplWhiteBfId = bfId;
      }
    });
  });

  function stripFillAndId(xml) {
    return String(xml || '')
      .replace(/\bid="\d+"/, '')
      .replace(/<([a-zA-Z0-9_]+:fillBrush)\b[\s\S]*?<\/\1>/g, '')
      .replace(/\s+/g, '');
  }

  var grayBorderSig = tplGrayBfId ? stripFillAndId(bfMap[tplGrayBfId]) : '';
  var whiteBorderSig = tplWhiteBfId ? stripFillAndId(bfMap[tplWhiteBfId]) : '';
  var bfCache = {};

  function getShadedBorderFillId(baseId, wantGray) {
    if (!baseId || !bfMap[baseId]) return baseId;
    var key = baseId + '_' + (wantGray ? '1' : '0');
    if (bfCache[key]) return bfCache[key];

    var srcXml = bfMap[baseId];
    var fm = /<hc:winBrush\b[^>]*\bfaceColor="([^"]*)"/i.exec(srcXml);
    var curFace = fm ? fm[1].toUpperCase() : 'NONE';
    var curIsGray = (curFace !== 'NONE' && curFace !== '#FFFFFF' && curFace !== '');
    if (curIsGray === wantGray) {
      bfCache[key] = baseId;
      return baseId;
    }

    var curSig = stripFillAndId(srcXml);
    if (wantGray && tplGrayBfId && curSig === grayBorderSig) {
      bfCache[key] = tplGrayBfId;
      return tplGrayBfId;
    }
    if (!wantGray && tplWhiteBfId && curSig === whiteBorderSig) {
      bfCache[key] = tplWhiteBfId;
      return tplWhiteBfId;
    }

    var newId = String(++maxBfId);
    var clone = srcXml.replace(/(\bid=")\d+(")/, '$1' + newId + '$2');

    if (wantGray) {
      if (/<([a-zA-Z0-9_]+:fillBrush)\b[\s\S]*?<\/\1>/.test(clone)) {
        clone = clone.replace(/<([a-zA-Z0-9_]+:fillBrush)\b[\s\S]*?<\/\1>/, grayBrushXml);
      } else {
        clone = clone.replace('</hh:borderFill>', grayBrushXml + '</hh:borderFill>');
      }
    } else {
      clone = clone.replace(/<([a-zA-Z0-9_]+:fillBrush)\b[\s\S]*?<\/\1>/g, '');
    }

    var endTag = '</hh:borderFills>';
    var pos = head.xml.indexOf(endTag);
    if (pos < 0) return baseId;
    head.xml = head.xml.substring(0, pos) + clone + head.xml.substring(pos);
    head.xml = head.xml.replace(/(<hh:borderFills\b[^>]*\bitemCnt=")(\d+)(")/, function (s, a, n, b) {
      return a + (+n + 1) + b;
    });
    bfMap[newId] = clone;
    bfCache[key] = newId;
    return newId;
  }

  hxKids_(smallTbl, 'hp:tr').forEach(function (tr) {
    hxKids_(tr, 'hp:tc').forEach(function (tc) {
      var ci = hwpxCellInfo_(tc, smallTbl);
      if (ci.row >= 2 && ci.col >= 1) {
        hwpxSetCellText_(tc, '');
        var p = ci.row - 2;
        var d = ci.col - 1;
        if (p >= 0 && p < 6 && d >= 0 && d < 5) {
          var wantGray = (p >= allowedPeriods[d]);
          var baseBf = hxAttr_(tc, 'borderFillIDRef');
          if (baseBf) hxSetAttr_(tc, 'borderFillIDRef', getShadedBorderFillId(baseBf, wantGray));
        }
      }
    });
  });
}

function hwpxSetPage2Break_(sec, t) {
  var tops = hxKids_(sec, 'hp:p');
  var mainPIdx = -1, page2PIdx = -1;
  for (var i = 0; i < tops.length; i++) {
    var tbls = hxFindAll_(tops[i], 'hp:tbl');
    if (mainPIdx < 0 && tbls.indexOf(t.main) >= 0) mainPIdx = i;
    if (page2PIdx < 0 && tbls.indexOf(t.page2) >= 0) page2PIdx = i;
  }
  if (mainPIdx < 0 || page2PIdx <= mainPIdx) return;

  var breakIdx = page2PIdx;
  for (var k = mainPIdx + 1; k < page2PIdx; k++) {
    if (hwpxNorm_(hxText_(tops[k])) !== '') {
      breakIdx = k;
      break;
    }
  }
  hxSetAttr_(tops[breakIdx], 'pageBreak', '1');
  for (var j = breakIdx + 1; j <= page2PIdx; j++) {
    if (hxAttr_(tops[j], 'pageBreak') === '1') {
      hxSetAttr_(tops[j], 'pageBreak', '0');
    }
  }

  var drop = [];
  for (var e = mainPIdx + 1; e < breakIdx; e++) {
    if (hwpxIsBlankPara_(tops[e])) drop.push(tops[e]);
  }
  if (drop.length) sec.c = sec.c.filter(function (x) { return drop.indexOf(x) < 0; });
}

function hwpxIsBlankPara_(p) {
  if (!p || p.n !== 'hp:p') return false;
  return (p.c || []).every(function (x) {
    if (typeof x === 'string') return !x.trim();
    if (!x) return true;
    if (x.n === 'hp:linesegarray') return true;
    if (x.n !== 'hp:run') return false;
    return (x.c || []).every(function (y) {
      if (typeof y === 'string') return !y.trim();
      return !!y && y.n === 'hp:t' && !hxText_(y).trim() && (y.c || []).every(function (z) { return typeof z === 'string'; });
    });
  });
}

function hwpxFindTables_(doc) {
  var all = hxFindAll_(doc, 'hp:tbl');
  var res = { main: null, page2: null, small: null };
  all.forEach(function (tbl) {
    var rows = hxKids_(tbl, 'hp:tr');
    for (var i = 0; i < rows.length && i < 4; i++) {
      var txt = hxKids_(rows[i], 'hp:tc').map(function (tc) { return hwpxNorm_(hwpxCellText_(tc)); });
      if (!res.main && txt.indexOf('과목') >= 0 && txt.indexOf('학습내용') >= 0) { res.main = tbl; return; }
      if (!res.page2 && txt.some(function (x) { return /^[1-6]-\d{1,2}시간표$/.test(x); })) { res.page2 = tbl; return; }
    }
  });
  if (res.main) {
    hxFindAll_(res.main, 'hp:tbl').forEach(function (tbl) {
      if (tbl === res.main || res.small) return;
      var first = hxKids_(tbl, 'hp:tr')[0];
      if (first && hwpxNorm_(hxText_(first)) === '시간표') res.small = tbl;
    });
  }
  return res;
}

function hwpxPageSlack_(sec, mainTbl) {
  try {
    var pagePr = hxFirst_(sec, 'hp:pagePr');
    var margin = hxFirst_(pagePr, 'hp:margin');
    var body = +hxAttr_(pagePr, 'height') - (+hxAttr_(margin, 'top')) - (+hxAttr_(margin, 'bottom'))
      - (+hxAttr_(margin, 'header') || 0) - (+hxAttr_(margin, 'footer') || 0);
    if (hxAttr_(pagePr, 'landscape') === 'NARROWLY') body = +hxAttr_(pagePr, 'width') - (+hxAttr_(margin, 'top')) - (+hxAttr_(margin, 'bottom'));
    var tops = hxKids_(sec, 'hp:p');
    for (var i = 0; i < tops.length; i++) {
      if (hxFindAll_(tops[i], 'hp:tbl').indexOf(mainTbl) < 0) continue;
      var ls = hxFirst_(tops[i], 'hp:lineseg');
      var arr = hxKids_(tops[i], 'hp:linesegarray')[0];
      if (arr) ls = hxKids_(arr, 'hp:lineseg')[0];
      if (!ls) return 0;
      var bottom = +hxAttr_(ls, 'vertpos') + (+hxAttr_(ls, 'vertsize'));
      return Math.max(0, body - bottom);
    }
  } catch (e) {}
  return 0;
}

function hwpxFillMainTable_(tbl, data, head, slack) {
  var rows = hxKids_(tbl, 'hp:tr');
  var hIdx = -1, fieldByCol = {};
  for (var i = 0; i < rows.length; i++) {
    var cells = hxKids_(rows[i], 'hp:tc');
    var names = cells.map(function (tc) { return hwpxNorm_(hwpxCellText_(tc)); });
    if (names.indexOf('과목') >= 0 && names.indexOf('학습내용') >= 0) {
      hIdx = i;
      var map = { '과목': 'label', '학습내용': 'content', '쪽수': 'pages', '차시': 'lesson', '비고': 'note' };
      cells.forEach(function (tc, k) { if (map[names[k]]) fieldByCol[hwpxCellInfo_(tc, tbl).col] = map[names[k]]; });
      break;
    }
  }
  var gIdx = hwpxFindNoticeRow_(rows, hIdx, tbl);
  if (hIdx < 0 || gIdx < 0) throw new Error('양식의 학습 내용 표 모양이 예상과 다릅니다.');

  var dt = data.date;

  if (hIdx > 0) {
    var dateCell = hxKids_(rows[0], 'hp:tc')[0];
    hwpxSetCellText_(dateCell, dt.m1 + '월 ' + dt.d1 + '일 - ' + dt.m2 + '월 ' + dt.d2 + '일(' + dt.week + '주)');
  }

  var region = rows.slice(hIdx + 1, gIdx);
  var labelCol = +Object.keys(fieldByCol).filter(function (c) { return fieldByCol[c] === 'label'; })[0];
  var isStart = function (tr) {
    return hxKids_(tr, 'hp:tc').some(function (tc) { return hwpxCellInfo_(tc, tbl).col === labelCol; });
  };
  var starts = region.filter(isStart), conts = region.filter(function (tr) { return !isStart(tr); });
  if (!starts.length) throw new Error('양식의 학습 내용 표에서 과목 칸을 찾지 못했습니다.');
  var pFirst = starts[0], pGroup = starts[1] || starts[0], pCont = conts[0] || null;
  if (!pCont) {
    pCont = hxClone_(pGroup);
    pCont.c = pCont.c.filter(function (x) {
      if (!x || x.n !== 'hp:tc') return true;
      var f = fieldByCol[hwpxCellInfo_(x, tbl).col];
      return f !== 'label' && f !== 'note';
    });
  }

  var oldRegionH = 0;
  region.forEach(function (tr) { oldRegionH += hwpxRowHeight_(tr, tbl); });
  var budget = oldRegionH + slack - 400;

  var protoCell = function (field) {
    var tcs = hxKids_(pCont, 'hp:tc');
    for (var q = 0; q < tcs.length; q++) if (fieldByCol[hwpxCellInfo_(tcs[q], tbl).col] === field) return tcs[q];
    return null;
  };
  var measure = {};
  ['content', 'pages', 'lesson'].forEach(function (f) {
    var tc = protoCell(f);
    if (!tc) return;
    var ci = hwpxCellInfo_(tc, tbl);
    var run = hxFirst_(tc, 'hp:run');
    var p = hxFirst_(tc, 'hp:p');
    var cp = run ? hxAttr_(run, 'charPrIDRef') : null;
    measure[f] = {
      width: ci.w - ci.ml - ci.mr, vpad: ci.mt + ci.mb,
      charPr: cp, h: (head.charPr[cp] && head.charPr[cp].height) || 1000,
      ls: (p && head.paraPr[hxAttr_(p, 'paraPrIDRef')]) || 1
    };
  });
  var labelTc = hxKids_(pGroup, 'hp:tc').filter(function (tc) { return fieldByCol[hwpxCellInfo_(tc, tbl).col] === 'label'; })[0];
  var labelRun = labelTc ? hxFirst_(labelTc, 'hp:run') : null;
  var labelInfo = labelTc ? hwpxCellInfo_(labelTc, tbl) : { mt: 141, mb: 141 };
  var labelMin = ((labelRun && head.charPr[hxAttr_(labelRun, 'charPrIDRef')]) ? head.charPr[hxAttr_(labelRun, 'charPrIDRef')].height : 1000)
    + labelInfo.mt + labelInfo.mb;

  var baseH = measure.content ? measure.content.h : 1000;
  var plan = function (fontH) {
    var groups = data.subjects.map(function (g) {
      var hs = g.rows.map(function (r) {
        var best = 0;
        ['content', 'pages', 'lesson'].forEach(function (f) {
          var m = measure[f];
          if (!m) return;
          var h = fontH * (m.h / baseH);
          var cap = m.width / h;
          var lines = hwpxCountLines_(r[f], cap);
          var need = m.vpad + h + (lines - 1) * h * m.ls;
          if (need > best) best = need;
        });
        return Math.round(best);
      });
      var total = hs.reduce(function (a, b) { return a + b; }, 0);
      if (total < labelMin) { hs[hs.length - 1] += labelMin - total; total = labelMin; }
      return { hs: hs, total: total };
    });
    var sum = groups.reduce(function (a, g) { return a + g.total; }, 0);
    return { groups: groups, sum: sum, fontH: fontH };
  };
  var chosen = plan(baseH);
  for (var fh = baseH - 50; chosen.sum > budget && fh >= HWPX_CFG.MIN_FONT; fh -= 50) chosen = plan(fh);

  if (chosen.sum < oldRegionH && chosen.groups.length > 0) {
    var totalRowsCnt = 0;
    chosen.groups.forEach(function (g) { totalRowsCnt += g.hs.length; });
    if (totalRowsCnt > 0) {
      var remain = oldRegionH - chosen.sum;
      var perRow = Math.floor(remain / totalRowsCnt);
      var extra = remain - (perRow * totalRowsCnt);
      chosen.groups.forEach(function (g) {
        for (var ri = 0; ri < g.hs.length; ri++) {
          var add = perRow + (extra > 0 ? 1 : 0);
          if (extra > 0) extra--;
          g.hs[ri] += add;
          g.total += add;
        }
      });
      chosen.sum = oldRegionH;
    }
  }

  var charMap = {};
  var note = '';
  if (chosen.fontH < baseH) {
    ['content', 'pages', 'lesson'].forEach(function (f) {
      var m = measure[f];
      if (!m || !m.charPr || charMap[m.charPr]) return;
      var newH = Math.round(chosen.fontH * (m.h / baseH));
      charMap[m.charPr] = hwpxAddCharPr_(head, m.charPr, newH);
    });
    note = '학습 내용이 많아 한 장에 들어가도록 학습 내용 글자 크기를 ' + (chosen.fontH / 100) + 'pt로 줄였습니다.';
  }

  var newRows = [], rIdx = hIdx + 1;
  data.subjects.forEach(function (g, gi) {
    var gp = chosen.groups[gi];
    g.rows.forEach(function (row, k) {
      var tr = hxClone_(k === 0 ? (gi === 0 ? pFirst : pGroup) : pCont);
      hxKids_(tr, 'hp:tc').forEach(function (tc) {
        var ci = hwpxCellInfo_(tc, tbl);
        var f = fieldByCol[ci.col];
        hxSetAttr_(tc, 'name', '');
        hwpxSetAddr_(tc, ci.col, rIdx);
        if (f === 'label' || f === 'note') {
          hwpxSetCellText_(tc, f === 'label' ? g.label : g.note);
          hwpxSetSpanSize_(tc, ci.cs, g.rows.length, ci.w, gp.total);
        } else if (f) {
          var cp = charMap[(hxFirst_(tc, 'hp:run') && hxAttr_(hxFirst_(tc, 'hp:run'), 'charPrIDRef'))] || null;
          hwpxSetCellText_(tc, row[f] || '', cp);
          hwpxSetSpanSize_(tc, ci.cs, 1, ci.w, gp.hs[k]);
        } else {
          hwpxSetSpanSize_(tc, ci.cs, 1, ci.w, gp.hs[k]);
        }
      });
      newRows.push(tr);
      rIdx++;
    });
  });

  var tail = rows.slice(gIdx);
  var shift = newRows.length - region.length;
  hwpxClearHomeNote_(tail[0], tbl);
  hwpxFillSisu_(tail, tbl, data.sisu);
  tail.forEach(function (tr) {
    hxKids_(tr, 'hp:tc').forEach(function (tc) {
      var ci = hwpxCellInfo_(tc, tbl);
      hwpxSetAddr_(tc, ci.col, ci.row + shift);
    });
  });

  var keep = tbl.c.filter(function (x) { return !(x && x.n === 'hp:tr'); });
  tbl.c = keep.concat(rows.slice(0, hIdx + 1), newRows, tail);
  hxSetAttr_(tbl, 'rowCnt', String(hIdx + 1 + newRows.length + tail.length));
  var sz = hxKids_(tbl, 'hp:sz')[0];
  if (sz) hxSetAttr_(sz, 'height', String(Math.max(1000, +hxAttr_(sz, 'height') - oldRegionH + chosen.sum)));
  return note;
}

function hwpxClearHomeNote_(tr, tbl) {
  if (!tr) return;
  hxKids_(tr, 'hp:tc').forEach(function (tc, idx) {
    if (idx === 0) return;
    if (hxFindAll_(tc, 'hp:tbl').length) return;
    hwpxSetCellText_(tc, '');
  });
}

function hwpxFillSisu_(tail, tbl, sisu) {
  var headRow = -1, colName = {};
  for (var i = 0; i < tail.length; i++) {
    var cells = hxKids_(tail[i], 'hp:tc');
    var txt = cells.map(function (tc) { return hwpxNorm_(hwpxCellText_(tc)); });
    if (txt.indexOf('과목') < 0 || txt.indexOf('합계') < 0) continue;
    headRow = i;
    cells.forEach(function (tc, k) { if (txt[k] && txt[k] !== '과목') colName[hwpxCellInfo_(tc, tbl).col] = txt[k]; });
    break;
  }
  if (headRow < 0) return;
  for (var r = headRow + 1; r < tail.length; r++) {
    var cells2 = hxKids_(tail[r], 'hp:tc');
    var label = '';
    cells2.forEach(function (tc) {
      var t = hwpxNorm_(hwpxCellText_(tc));
      if (sisu[t]) label = t;
    });
    if (!label) continue;
    cells2.forEach(function (tc) {
      var name = colName[hwpxCellInfo_(tc, tbl).col];
      if (name) hwpxSetCellText_(tc, sisu[label][name] != null ? sisu[label][name] : '');
    });
  }
}

function hwpxFillPage2_(tbl, data, head, config) {
  var gradeNum = Number(config && config.grade) || 5;
  var rows = hxKids_(tbl, 'hp:tr');
  var grid = rows.map(function (tr) {
    return hxKids_(tr, 'hp:tc').map(function (tc) { return { tc: tc, ci: hwpxCellInfo_(tc, tbl) }; });
  });

  var blackCnt = {}, anyCnt = {};
  grid.forEach(function (cells) {
    cells.forEach(function (x) {
      var run = hxFirst_(x.tc, 'hp:run');
      var t = hwpxCellText_(x.tc).trim();
      if (!run || !t || /^\d$/.test(t) || /^[월화수목금]$/.test(t) || /시간표/.test(t)) return;
      var cp = hxAttr_(run, 'charPrIDRef');
      if (!cp || !head.charPr[cp]) return;
      anyCnt[cp] = (anyCnt[cp] || 0) + 1;
      if (hwpxNormalizeHexColor_(head.charPr[cp].color) === '#000000') blackCnt[cp] = (blackCnt[cp] || 0) + 1;
    });
  });
  var pickTop = function (m) {
    return Object.keys(m).sort(function (a, b) { return m[b] - m[a]; })[0] || null;
  };
  var normal = pickTop(blackCnt) || pickTop(anyCnt);

  var byLabel = ttBuildSpecialistMaps_(config || {}).byClassLabel;
  var styledCache = {};
  var colorFor = function (item) {
    var col = hwpxNormalizeHexColor_(item.c);
    if (col === '#000000' && item.t) {

      var sp = byLabel[hwpxNorm_(item.t)];
      if (sp && sp.color && !sp.peColorMode && !ttIsSpecialistPe_(sp)) col = hwpxNormalizeHexColor_(sp.color);
    }
    return col;
  };

  var missing = [];
  grid.forEach(function (cells, r) {
    cells.forEach(function (x) {
      var m = /^([1-6])-(\d{1,2})시간표$/.exec(hwpxNorm_(hwpxCellText_(x.tc)));
      if (!m) return;
      var cls = m[2], c0 = x.ci.col, c1 = x.ci.col + x.ci.cs;
      var tt = data.classes[cls];
      if (!tt) missing.push(gradeNum + '-' + cls);
      for (var p = 1; p <= 6; p++) {
        var line = grid[r + 1 + p];
        if (!line) break;
        var inBlock = line.filter(function (y) { return y.ci.col >= c0 && y.ci.col < c1; })
          .sort(function (a, b) { return a.ci.col - b.ci.col; });
        if (inBlock.length < 6) continue;
        hwpxSetCellText_(inBlock[0].tc, String(p));
        for (var d = 0; d < 5; d++) {
          var item = tt && tt[p - 1] ? tt[p - 1][d] : { t: '', c: '' };
          var tc = inBlock[d + 1].tc;
          var ownRun = hxFirst_(tc, 'hp:run');
          var baseCp = normal || (ownRun ? hxAttr_(ownRun, 'charPrIDRef') : null);
          var cp = baseCp;
          if (baseCp && head.charPr[baseCp]) {
            cp = hwpxGetOrCreateStyledCharPr_(head, baseCp, head.charPr[baseCp].height, colorFor(item), styledCache) || baseCp;
          }
          hwpxSetCellText_(tc, item.t, cp);
        }
      }
    });
  });
  return missing;
}

function hwpxCellInfo_(tc, tbl) {
  var addr = hxKids_(tc, 'hp:cellAddr')[0], span = hxKids_(tc, 'hp:cellSpan')[0];
  var sz = hxKids_(tc, 'hp:cellSz')[0], mg = hxKids_(tc, 'hp:cellMargin')[0];
  var inM = tbl ? hxKids_(tbl, 'hp:inMargin')[0] : null;
  var useOwn = hxAttr_(tc, 'hasMargin') === '1' && mg;
  var src = useOwn ? mg : inM;
  var num = function (n, k, d) { var v = n ? hxAttr_(n, k) : null; return v == null ? d : +v; };
  return {
    col: num(addr, 'colAddr', 0), row: num(addr, 'rowAddr', 0),
    cs: num(span, 'colSpan', 1), rs: num(span, 'rowSpan', 1),
    w: num(sz, 'width', 0), h: num(sz, 'height', 0),
    ml: num(src, 'left', 141), mr: num(src, 'right', 141), mt: num(src, 'top', 141), mb: num(src, 'bottom', 141)
  };
}

function hwpxRowHeight_(tr, tbl) {
  var h = 0;
  hxKids_(tr, 'hp:tc').forEach(function (tc) {
    var ci = hwpxCellInfo_(tc, tbl);
    if (ci.rs === 1 && ci.h > h) h = ci.h;
  });
  return h;
}

function hwpxSetAddr_(tc, col, row) {
  var addr = hxKids_(tc, 'hp:cellAddr')[0];
  hxSetAttr_(addr, 'colAddr', String(col));
  hxSetAttr_(addr, 'rowAddr', String(row));
}

function hwpxSetSpanSize_(tc, cs, rs, w, h) {
  var span = hxKids_(tc, 'hp:cellSpan')[0], sz = hxKids_(tc, 'hp:cellSz')[0];
  hxSetAttr_(span, 'colSpan', String(cs));
  hxSetAttr_(span, 'rowSpan', String(rs));
  hxSetAttr_(sz, 'width', String(w));
  hxSetAttr_(sz, 'height', String(Math.round(h)));
}

function hwpxCellText_(tc) {
  var sub = hxKids_(tc, 'hp:subList')[0];
  if (!sub) return '';
  return hxKids_(sub, 'hp:p').map(function (p) {
    var s = '';
    hxKids_(p, 'hp:run').forEach(function (run) { hxKids_(run, 'hp:t').forEach(function (t) { s += hxText_(t); }); });
    return s;
  }).join('\n');
}

function hwpxSetCellText_(tc, text, charPrOverride) {
  var sub = hxKids_(tc, 'hp:subList')[0];
  if (!sub) return;
  var ps = hxKids_(sub, 'hp:p');
  var base = ps[0] || { n: 'hp:p', a: ' id="0" paraPrIDRef="0" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"', c: [] };
  var baseRun = hxKids_(base, 'hp:run')[0];
  var cp = charPrOverride || (baseRun ? hxAttr_(baseRun, 'charPrIDRef') : '0') || '0';
  var lines = String(text == null ? '' : text).replace(/\r/g, '').split('\n');
  sub.c = lines.map(function (line) {
    var run = { n: 'hp:run', a: ' charPrIDRef="' + cp + '"', c: [] };
    if (line) run.c.push({ n: 'hp:t', a: '', c: [hxEsc_(line)] });
    else run.s = 1;
    return { n: 'hp:p', a: base.a, c: [run] };
  });
}

function hwpxCountLines_(text, cap) {
  var lines = String(text || '').split('\n');
  var n = 0;
  lines.forEach(function (l) {
    var u = 0;
    for (var i = 0; i < l.length; i++) {
      var ch = l.charCodeAt(i);
      u += (ch >= 0x1100 && ch <= 0x11FF) || (ch >= 0x3000 && ch <= 0x9FFF) || (ch >= 0xAC00 && ch <= 0xD7A3) || (ch >= 0xFF00 && ch <= 0xFFEF) ? 1 : 0.5;
    }
    n += Math.max(1, Math.ceil(u / Math.max(1, cap) - 0.01));
  });
  return Math.max(1, n);
}

function hwpxCharPrMap_(xml) {
  var map = {}, re = /<hh:charPr\b([^>]*)>/g, m;
  while ((m = re.exec(xml))) {
    var a = m[1];
    var id = /\sid="(\d+)"/.exec(a), h = /\sheight="(\d+)"/.exec(a), c = /\stextColor="([^"]*)"/.exec(a);
    if (id) map[id[1]] = { height: h ? +h[1] : 1000, color: c ? c[1] : '' };
  }
  return map;
}

function hwpxParaPrMap_(xml) {
  var map = {}, re = /<hh:paraPr\b[^>]*\sid="(\d+)"[\s\S]*?<\/hh:paraPr>/g, m;
  while ((m = re.exec(xml))) {
    var ls = /<hh:lineSpacing\s+type="PERCENT"\s+value="(\d+)"/.exec(m[0]);
    map[m[1]] = ls ? (+ls[1]) / 100 : 1;
  }
  return map;
}

function hwpxAddCharPr_(head, baseId, height) {
  var xml = head.xml;
  var re = new RegExp('<hh:charPr\\b[^>]*\\sid="' + baseId + '"[\\s\\S]*?</hh:charPr>');
  var m = re.exec(xml);
  if (!m) return null;
  var maxId = 0;
  Object.keys(head.charPr).forEach(function (k) { if (+k > maxId) maxId = +k; });
  var newId = String(maxId + 1);
  var clone = m[0].replace(/(\sid=")\d+(")/, '$1' + newId + '$2').replace(/(\sheight=")\d+(")/, '$1' + height + '$2');
  var endTag = '</hh:charProperties>';
  var pos = xml.indexOf(endTag);
  if (pos < 0) return null;
  xml = xml.substring(0, pos) + clone + xml.substring(pos);
  xml = xml.replace(/(<hh:charProperties\b[^>]*\bitemCnt=")(\d+)(")/, function (s, a, n, b) { return a + (+n + 1) + b; });
  head.xml = xml;
  head.charPr[newId] = { height: height, color: head.charPr[baseId] ? head.charPr[baseId].color : '' };
  return newId;
}

function hwpxPreviewText_(data, config) {
  var dt = data.date;
  var gradeStr = (Number(config && config.grade) || 5) + '학년';
  var out = ['주간학습안내',
    '<' + dt.m1 + '월 ' + dt.d1 + '일 - ' + dt.m2 + '월 ' + dt.d2 + '일(' + dt.week + '주)><' + gradeStr + '>',
    '<과 목><학  습  내  용><쪽  수><차시><비 고>'];
  data.subjects.forEach(function (g) {
    out.push('<' + g.label + '>' + g.rows.map(function (r) {
      return '<' + r.content.replace(/\n/g, ' ') + '><' + r.pages + '><' + r.lesson + '>';
    }).join(''));
  });
  return out.join('\r\n') + '\r\n';
}

function hxParse_(s) {
  var root = { n: '#root', a: '', c: [] };
  var stack = [root], pos = 0, L = s.length;
  while (pos < L) {
    var top = stack[stack.length - 1];
    var lt = s.indexOf('<', pos);
    if (lt < 0) { top.c.push(s.substring(pos)); break; }
    if (lt > pos) top.c.push(s.substring(pos, lt));
    var c1 = s.charAt(lt + 1), e;
    if (c1 === '?') { e = s.indexOf('?>', lt) + 2; top.c.push({ raw: s.substring(lt, e) }); pos = e; continue; }
    if (c1 === '!') {
      if (s.substr(lt, 4) === '<!--') e = s.indexOf('-->', lt) + 3;
      else if (s.substr(lt, 9) === '<![CDATA[') e = s.indexOf(']]>', lt) + 3;
      else e = s.indexOf('>', lt) + 1;
      top.c.push({ raw: s.substring(lt, e) }); pos = e; continue;
    }
    if (c1 === '/') { e = s.indexOf('>', lt); stack.pop(); pos = e + 1; continue; }
    var i = lt + 1, q = '';
    while (i < L) {
      var ch = s.charAt(i);
      if (q) { if (ch === q) q = ''; }
      else if (ch === '"' || ch === "'") q = ch;
      else if (ch === '>') break;
      i++;
    }
    var inner = s.substring(lt + 1, i), self = false;
    if (inner.charAt(inner.length - 1) === '/') { self = true; inner = inner.substring(0, inner.length - 1); }
    var name = /^[^\s]+/.exec(inner)[0];
    var node = { n: name, a: inner.substring(name.length), c: [] };
    if (self) node.s = 1;
    top.c.push(node);
    if (!self) stack.push(node);
    pos = i + 1;
  }
  return root;
}

function hxSerialize_(root) {
  var out = [];
  (function walk(x) {
    if (typeof x === 'string') { out.push(x); return; }
    if (x.raw !== undefined) { out.push(x.raw); return; }
    if (x.n === '#root') { x.c.forEach(walk); return; }
    if (x.s && !x.c.length) { out.push('<' + x.n + x.a + '/>'); return; }
    out.push('<' + x.n + x.a + '>');
    x.c.forEach(walk);
    out.push('</' + x.n + '>');
  })(root);
  return out.join('');
}

function hxKids_(node, name) {
  var out = [];
  if (!node || !node.c) return out;
  for (var i = 0; i < node.c.length; i++) { var x = node.c[i]; if (x && x.n === name) out.push(x); }
  return out;
}

function hxFindAll_(node, name, out) {
  out = out || [];
  if (!node || !node.c) return out;
  for (var i = 0; i < node.c.length; i++) {
    var x = node.c[i];
    if (!x || typeof x === 'string' || !x.n) continue;
    if (x.n === name) out.push(x);
    hxFindAll_(x, name, out);
  }
  return out;
}

function hxFirst_(node, name) {
  if (!node || !node.c) return null;
  for (var i = 0; i < node.c.length; i++) {
    var x = node.c[i];
    if (!x || typeof x === 'string' || !x.n) continue;
    if (x.n === name) return x;
    var f = hxFirst_(x, name);
    if (f) return f;
  }
  return null;
}

function hxAttr_(node, k) {
  if (!node) return null;
  var m = new RegExp('(?:^|\\s)' + k + '="([^"]*)"').exec(node.a);
  return m ? m[1] : null;
}

function hxSetAttr_(node, k, v) {
  var re = new RegExp('((?:^|\\s)' + k + '=")[^"]*(")');
  if (re.test(node.a)) node.a = node.a.replace(re, function (s, a, b) { return a + v + b; });
  else node.a += ' ' + k + '="' + v + '"';
}

function hxText_(node) {
  var s = '';
  (function walk(x) {
    if (typeof x === 'string') { s += x; return; }
    if (x && x.c) x.c.forEach(walk);
  })(node);
  return s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
}

function hxEsc_(s) {

  return String(s).replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]/g, '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

function hxClone_(node) { return JSON.parse(JSON.stringify(node)); }

function hxStrip_(node, name) {
  if (!node || !node.c) return;
  node.c = node.c.filter(function (x) { return !(x && x.n === name); });
  node.c.forEach(function (x) { if (x && x.c) hxStrip_(x, name); });
}

function hwpxNorm_(s) { return String(s || '').replace(/\s+/g, ''); }

function hwpxMd5_(s) {
  var d = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, s, Utilities.Charset.UTF_8);
  return d.map(function (b) { return ('0' + (b & 0xFF).toString(16)).slice(-2); }).join('');
}

function hwpxZip_(entries) {
  var out = [], central = [], offset = 0;
  var now = new Date();
  var dTime = ((now.getHours() << 11) | (now.getMinutes() << 5) | (now.getSeconds() >> 1)) & 0xFFFF;
  var dDate = (((now.getFullYear() - 1980) << 9) | ((now.getMonth() + 1) << 5) | now.getDate()) & 0xFFFF;
  var u16 = function (arr, v) { arr.push(v & 0xFF, (v >>> 8) & 0xFF); };
  var u32 = function (arr, v) { arr.push(v & 0xFF, (v >>> 8) & 0xFF, (v >>> 16) & 0xFF, (v >>> 24) & 0xFF); };
  entries.forEach(function (e) {
    var pc = e.pre || hwpxPrecompress_(e.bytes, e.store);
    var size = pc.size, data = pc.data, crc = pc.crc, method = pc.method;
    var name = hwpxUtf8_(e.name);
    var local = [];
    u32(local, 0x04034b50); u16(local, 20); u16(local, 0x0800); u16(local, method);
    u16(local, dTime); u16(local, dDate); u32(local, crc); u32(local, data.length); u32(local, size);
    u16(local, name.length); u16(local, 0);
    var cen = [];
    u32(cen, 0x02014b50); u16(cen, 20); u16(cen, 20); u16(cen, 0x0800); u16(cen, method);
    u16(cen, dTime); u16(cen, dDate); u32(cen, crc); u32(cen, data.length); u32(cen, size);
    u16(cen, name.length); u16(cen, 0); u16(cen, 0); u16(cen, 0); u16(cen, 0); u32(cen, 0); u32(cen, offset);
    var i;
    for (i = 0; i < local.length; i++) out.push(local[i]);
    for (i = 0; i < name.length; i++) out.push(name[i] & 0xFF);
    for (i = 0; i < data.length; i++) out.push(data[i] & 0xFF);
    for (i = 0; i < name.length; i++) cen.push(name[i] & 0xFF);
    central.push(cen);
    offset += local.length + name.length + data.length;
  });
  var cdStart = offset, cdSize = 0;
  central.forEach(function (cen) { for (var i = 0; i < cen.length; i++) out.push(cen[i]); cdSize += cen.length; });
  var end = [];
  u32(end, 0x06054b50); u16(end, 0); u16(end, 0); u16(end, entries.length); u16(end, entries.length);
  u32(end, cdSize); u32(end, cdStart); u16(end, 0);
  for (var k = 0; k < end.length; k++) out.push(end[k]);
  for (var j = 0; j < out.length; j++) if (out[j] > 127) out[j] -= 256;
  return out;
}

function hwpxPrecompress_(raw, store) {
  if (store) return { data: raw, crc: hwpxCrc32_(raw), method: 0, size: raw.length };
  var gz = Utilities.gzip(Utilities.newBlob(raw)).getBytes();
  var hl = hwpxGzipHeaderLen_(gz), n = gz.length;
  var crc = ((gz[n - 8] & 0xFF) | ((gz[n - 7] & 0xFF) << 8) | ((gz[n - 6] & 0xFF) << 16) | ((gz[n - 5] & 0xFF) << 24)) >>> 0;
  return { data: Array.prototype.slice.call(gz, hl, n - 8), crc: crc, method: 8, size: raw.length };
}

function hwpxGzipHeaderLen_(gz) {
  var flg = gz[3] & 0xFF, p = 10;
  if (flg & 4) p += 2 + ((gz[p] & 0xFF) | ((gz[p + 1] & 0xFF) << 8));
  if (flg & 8) { while ((gz[p] & 0xFF) !== 0) p++; p++; }
  if (flg & 16) { while ((gz[p] & 0xFF) !== 0) p++; p++; }
  if (flg & 2) p += 2;
  return p;
}

var HWPX_CRC_TABLE_ = null;
function hwpxCrc32_(bytes) {
  if (!HWPX_CRC_TABLE_) {
    HWPX_CRC_TABLE_ = [];
    for (var n = 0; n < 256; n++) {
      var c = n;
      for (var k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
      HWPX_CRC_TABLE_[n] = c >>> 0;
    }
  }
  var crc = 0xFFFFFFFF;
  for (var i = 0; i < bytes.length; i++) crc = HWPX_CRC_TABLE_[(crc ^ bytes[i]) & 0xFF] ^ (crc >>> 8);
  return (crc ^ 0xFFFFFFFF) >>> 0;
}

function hwpxDialogHeight_(result) {
  var extra = 0;
  ((result && result.notes) || []).forEach(function (n) {
    var text = String(n || '');
    var lines = 0;
    text.split('\n').forEach(function (l) { lines += Math.max(1, Math.ceil(l.length / 34)); });
    extra += lines * 19 + (text.indexOf('⚠') === 0 ? 20 : 6);
  });
  return Math.min(600, 290 + extra);
}

function hwpxShowDialog_(state, title) {
  var json = JSON.stringify(state).replace(/</g, '\\u003c');
  var html = HtmlService.createHtmlOutput(HWPX_DIALOG_HTML.replace('__STATE__', function () { return json; }))
    .setWidth(480).setHeight(state.mode === 'upload' ? 250 : hwpxDialogHeight_(state.result));
  SpreadsheetApp.getUi().showModalDialog(html, title);
}

var HWPX_DIALOG_HTML = [
  '<!DOCTYPE html><html><head><base target="_top"><meta charset="utf-8"><style>',
  'body{font-family:"Malgun Gothic","Apple SD Gothic Neo",sans-serif;font-size:14px;color:#202124;margin:0;padding:16px 20px;line-height:1.6}',
  'p{margin:0 0 10px}',
  '.home{background:#fff4e5;border:1px solid #f0b46c;border-radius:6px;padding:9px 12px;margin:12px 0;font-weight:bold;color:#8a4b00}',
  '.note{color:#5f6368;font-size:12px;margin:6px 0}',
  '.warn{color:#8a4b00;background:#fef7e0;border:1px solid #f4c867;border-radius:6px;padding:7px 10px;font-size:12px;margin:8px 0;white-space:pre-wrap;line-height:1.55}',
  '.btn{background:#1f6fd1;color:#fff;border:0;border-radius:6px;padding:9px 18px;font-size:14px;font-weight:bold;cursor:pointer}',
  '.btn:disabled{background:#9bb8e3;cursor:default}',
  '.file{font-size:12px;color:#5f6368;margin-top:8px;word-break:break-all}',
  '.err{color:#c5221f;white-space:pre-wrap}',
  '</style></head><body><div id="app"></div><script>',
  'var S=__STATE__;',
  'function esc(s){return String(s).replace(/[&<>]/g,function(c){return {"&":"&amp;","<":"&lt;",">":"&gt;"}[c];});}',
  'function result(r){',
  ' var head;',
  ' if(r.status==="cached") head="마지막으로 작성한 뒤("+esc(r.savedAt)+") 시트에 수정된 내용이 없어, 저장해 둔 파일을 내려받습니다.";',
  ' else if(r.status==="rebuilt") head="마지막 작성("+esc(r.prevSavedAt)+") 이후 수정된 내용이 있어 새로 작성했습니다.";',
  ' else head="주간학습안내 hwpx 파일을 새로 작성했습니다.";',
  ' var notes=(r.notes||[]).map(function(n){var w=String(n).indexOf("⚠")===0;return "<div class="+(w?"warn":"note")+">"+(w?"":"※ ")+esc(n)+"</div>";}).join("");',
  ' var isZip=/\\.zip$/i.test(String(r.fileName||""));',
  ' document.getElementById("app").innerHTML="<p>"+head+"</p>"+',
  '  "<div class=home>가정통신 부분은 한글에서 직접 입력하셔야 합니다.</div>"+notes+',
  '  "<button class=btn id=dl>"+(isZip?"ZIP 파일 내려받기":"hwpx 파일 내려받기")+"</button><div class=file>"+esc(r.fileName)+"</div>";',
  ' document.getElementById("dl").onclick=function(){',
  '  var a=document.createElement("a"),url;',
  '  try{var bin=atob(r.b64),u=new Uint8Array(bin.length);for(var i=0;i<bin.length;i++)u[i]=bin.charCodeAt(i);',
  '   url=URL.createObjectURL(new Blob([u],{type:"application/octet-stream"}));}',
  '  catch(e){url="data:application/octet-stream;base64,"+r.b64;}',
  '  a.href=url;a.download=r.fileName;document.body.appendChild(a);a.click();',
  '  setTimeout(function(){a.remove();if(url.indexOf("blob:")===0)URL.revokeObjectURL(url);},3000);this.textContent="다시 내려받기";};',
  '}',
  'function upload(){',
  ' document.getElementById("app").innerHTML="<p>처음 한 번만 <b>hwpx 양식 파일</b>을 등록하면 됩니다.<br>기존 주간학습안내 .hwpx 파일을 골라 주세요.</p>"+',
  '  "<p><input type=file id=f accept=\'.hwpx\'></p><button class=btn id=go disabled>등록하고 파일 만들기</button><p id=st class=note></p>";',
  ' var f=document.getElementById("f"),go=document.getElementById("go"),st=document.getElementById("st");',
  ' f.onchange=function(){go.disabled=!f.files.length;};',
  ' go.onclick=function(){',
  '  var file=f.files[0];if(!file)return;go.disabled=true;st.className="note";st.textContent="양식을 등록하고 파일을 만드는 중입니다…";',
  '  var rd=new FileReader();rd.onload=function(){',
  '   var b64=String(rd.result).split(",")[1];',
  '   google.script.run.withSuccessHandler(result).withFailureHandler(function(e){st.className="err";st.textContent=(e&&e.message)||e;go.disabled=false;})',
  '    .hwpxRegisterTemplate(b64,S.sheetId);};',
  '  rd.readAsDataURL(file);};',
  '}',
  'if(S.mode==="upload")upload();else result(S.result);',
  '</script></body></html>'
].join('\n');

var HWPX_BLANK_PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8DwHwAFBQIAX8jx0gAAAABJRU5ErkJggg==';

function resetCompleteSystemConfig() {
  var props = PropertiesService.getDocumentProperties();
  props.deleteProperty('WEEKLY_GUIDE_CONFIG_V2');
  props.deleteProperty('WEEKLY_GUIDE_CONFIG_V3');
  props.deleteProperty('WEEKLY_GUIDE_CONFIG_V4');

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ['__hwpx양식', '_hwpx양식', '_hwpx저장'].forEach(function(n) {
    var sh = ss.getSheetByName(n);
    if (sh) ss.deleteSheet(sh);
  });

  Logger.log('모든 설정과 양식 캐시가 초기화되었습니다. 사이드바를 다시 열거나 새로고침해 주세요.');
}

var APP_VERSION = '2026-12-07.1';

var UPDATE_CFG = {
  REPO: 'KirmaBeatles/weekly-guide-release',
  BRANCH: 'main',
  MANIFEST: 'version.json',
  BTN_FN: 'upCheckAndUpdate',
  OPTIONAL_NOTE: '※ 업데이트는 선택입니다. 지금 사용하는 데 문제가 없거나, Apps Script를 다루기 어려우시면 업데이트하지 않으셔도 됩니다.',
  FALLBACK_SINCE: '2026-11-26.1',
  LEFTOVER_MSG: '예전에 따로 있던 1~2학년 hwpx 코드 파일이 남아 있어 새 코드와 겹칩니다. [확장 프로그램] → [Apps Script] 왼쪽 목록에서 그 파일(저학년_hwpx · g12 · Grade12Hwpx 같은 이름)의 ⋮ → [삭제]를 누른 뒤 새로고침(F5)해 주세요.',
  LEFTOVER_NEIS_MSG: '예전에 따로 붙여 둔 나이스 연동 코드 파일이 남아 있어 새 코드와 겹칩니다. [Apps Script] 왼쪽 목록에서 그 파일(나이스연동 같은 이름)의 ⋮ → [삭제]를 누른 뒤, [배포] → [배포 관리] → 연필 → 버전 "새 버전" → [배포]를 해 주세요.',
  FILE_LABELS: {
    'Code': '메인 코드 (Code.gs — 배포본에는 1~2학년 hwpx·나이스 연동 코드도 들어 있음)',
    'Grade12Hwpx': '1~2학년 hwpx 코드 (편집기에서 예전 g12 · 저학년 이름의 파일)',
    'TimetableSidebar': '도구 창 화면 (TimetableSidebar.html)',
    'appsscript': '권한 설정 (appsscript.json — 안 보이면 ⚙ 프로젝트 설정 → "appsscript.json 매니페스트 파일 표시" 체크)'
  }
};

function upRawUrl_(path) {
  return 'https://raw.githubusercontent.com/' + UPDATE_CFG.REPO + '/' + UPDATE_CFG.BRANCH + '/' +
    encodeURI(path) + '?t=' + new Date().getTime();
}

function upFetchText_(path) {
  var res;
  try {
    res = UrlFetchApp.fetch(upRawUrl_(path), { muteHttpExceptions: true, followRedirects: true });
  } catch (e) {
    throw new Error('GitHub에 연결하지 못했습니다. 인터넷 연결이나 학교 네트워크 차단을 확인해 주세요.\n(' + e.message + ')');
  }
  var code = res.getResponseCode();
  if (code !== 200) throw new Error('GitHub에서 ' + path + ' 파일을 받지 못했습니다. (응답 코드 ' + code + ')');
  return res.getContentText('UTF-8');
}

function upCompareVersions_(a, b) {
  var pa = String(a || '').split('.'), pb = String(b || '').split('.');
  var da = pa[0] || '', db = pb[0] || '';
  if (da !== db) return da < db ? -1 : 1;
  var na = parseInt(pa[1], 10) || 0, nb = parseInt(pb[1], 10) || 0;
  return na === nb ? 0 : (na < nb ? -1 : 1);
}

function upReadManifest_() {
  var man;
  try {
    man = JSON.parse(upFetchText_(UPDATE_CFG.MANIFEST));
  } catch (e) {
    if (/GitHub/.test(e.message)) throw e;
    throw new Error('version.json 내용을 읽지 못했습니다: ' + e.message);
  }
  if (!man || !man.version || !man.files || !man.files.length) {
    throw new Error('version.json 형식이 올바르지 않습니다.');
  }
  return man;
}

function upCheckInfo() {
  try {
    var man = upReadManifest_();
    return {
      ok: true,
      current: APP_VERSION,
      latest: man.version,
      hasUpdate: upCompareVersions_(APP_VERSION, man.version) < 0,
      notes: man.notes || [],
      date: man.date || '',
      optionalNote: UPDATE_CFG.OPTIONAL_NOTE
    };
  } catch (e) {
    return { ok: false, current: APP_VERSION, message: e.message };
  }
}

function upCheckAndUpdate() {
  var ui = SpreadsheetApp.getUi();
  var info = upCheckInfo();
  if (!info.ok) { ui.alert('업데이트 확인 실패', info.message, ui.ButtonSet.OK); return; }
  if (!info.hasUpdate) {
    ui.alert('최신 버전입니다', '현재 버전: ' + info.current, ui.ButtonSet.OK);
    return;
  }
  var notes = (info.notes || []).map(function (n) { return '• ' + n; }).join('\n');
  var ans = ui.alert('새 버전이 있습니다',
    '현재: ' + info.current + '\n최신: ' + info.latest + (info.date ? ' (' + info.date + ')' : '') + '\n\n' +
    (notes ? '바뀐 내용\n' + notes + '\n\n' : '') +
    UPDATE_CFG.OPTIONAL_NOTE + '\n\n업데이트 도우미 창을 열까요? (새 코드를 복사해 Apps Script에 붙여넣는 방법을 안내합니다)',
    ui.ButtonSet.YES_NO);
  if (ans !== ui.Button.YES) return;
  upOpenUpdateHelper();
}

function upOpenUpdateHelper() {
  var man = upReadManifest_();
  var files = man.files.map(function (f) {
    var since = f.since || UPDATE_CFG.FALLBACK_SINCE;
    return {
      name: f.name,
      path: f.path,
      label: UPDATE_CFG.FILE_LABELS[f.name] || f.path,
      url: 'https://github.com/' + UPDATE_CFG.REPO + '/blob/' + UPDATE_CFG.BRANCH + '/' + encodeURI(f.path),
      needed: upCompareVersions_(APP_VERSION, since) < 0
    };
  });
  var state = {
    current: APP_VERSION,
    latest: man.version,
    date: man.date || '',
    notes: man.notes || [],
    optionalNote: UPDATE_CFG.OPTIONAL_NOTE,
    removed: man.removedFiles || [],
    files: files
  };
  var json = JSON.stringify(state).replace(/</g, '\\u003c');
  var html = HtmlService.createHtmlOutput(UPDATE_HELPER_HTML.replace('__STATE__', function () { return json; }))
    .setWidth(560).setHeight(640);
  SpreadsheetApp.getUi().showModelessDialog(html, '프로그램 업데이트 도우미');
}

function upGetFileText(path) {
  var man = upReadManifest_();
  var ok = man.files.some(function (f) { return f.path === path; });
  if (!ok) throw new Error('배포 목록에 없는 파일입니다: ' + path);
  return upFetchText_(path);
}

function upWarnLeftoverFiles_() {
  var msgs = [];

  if (typeof G12_BUNDLED_VER !== 'undefined' && typeof G12_HWPX_VER !== 'undefined' &&
      G12_BUNDLED_VER !== G12_HWPX_VER) msgs.push(UPDATE_CFG.LEFTOVER_MSG);
  if (typeof NEIS_BUNDLED_VER !== 'undefined' && typeof NEIS_CFG !== 'undefined' &&
      NEIS_BUNDLED_VER !== NEIS_CFG.VER) msgs.push(UPDATE_CFG.LEFTOVER_NEIS_MSG);
  if (!msgs.length) return false;
  try {
    SpreadsheetApp.getActiveSpreadsheet().toast(msgs.join('\n'), '⚠ 예전 코드 파일을 지워 주세요', 30);
  } catch (e) {}
  return true;
}

function showAboutInfo() {
  var ui = SpreadsheetApp.getUi();
  ui.alert('주간학습안내 프로그램',
    '프로그램 개발자 : 교사 백천재\n버전: ' + APP_VERSION + '\n\n학교 교육활동을 위해 사본을 만들어 자유롭게 쓸 수 있습니다.',
    ui.ButtonSet.OK);
}

function upGetVersion() {
  return APP_VERSION;
}

function sbEnsureUpdateButton_(sh, force, btnRow) {
  var has = false;
  sh.getImages().forEach(function (img) {
    var ours = false;
    try { ours = img.getScript() === UPDATE_CFG.BTN_FN; } catch (e) {}
    if (!ours) return;
    if (!force && !has) { has = true; return; }
    try { img.remove(); } catch (e2) {}
  });
  if (has) return;
  try {
    var img2 = sh.insertImage(sbButtonBlob_('update'), 2, btnRow || ttButtonRow_(sh), APP_CFG.BTN_W + 16, 2);
    img2.setWidth(130).setHeight(APP_CFG.BTN_H).assignScript(UPDATE_CFG.BTN_FN);
    try { img2.setAltTextTitle('업데이트'); img2.setAltTextDescription(APP_CFG.BTN_MARK); } catch (e3) {}
  } catch (err) {}
}

var UPDATE_HELPER_HTML = `<!DOCTYPE html>
<html><head><base target="_top"><meta charset="utf-8">
<style>
  body { font-family: "Malgun Gothic","Apple SD Gothic Neo",sans-serif; font-size: 13px; margin: 0; padding: 14px; color: #202124; line-height: 1.5; }
  h2 { font-size: 16px; margin: 0 0 2px 0; }
  .ver { color: #5f6368; margin-bottom: 6px; }
  .removed { display: none; background: #fde8e7; border: 1px solid #f4b4ae; border-radius: 8px; padding: 8px 12px; margin: 8px 0; color: #8c1d18; }
  .optional { background: #fff8e1; border: 1px solid #f0d58a; border-radius: 8px; padding: 8px 12px; margin: 8px 0; font-weight: 700; color: #7a5200; }
  .notes { background: #f1f6ff; border: 1px solid #c6dafc; border-radius: 8px; padding: 8px 12px; margin: 8px 0; }
  .notes div { margin: 2px 0; }
  ol { padding-left: 20px; margin: 8px 0 10px 0; }
  li { margin: 3px 0; }
  .file { display: flex; align-items: center; justify-content: space-between; gap: 10px; border: 1px solid #e0e3e7; border-radius: 8px; padding: 8px 10px; margin: 6px 0; }
  .file.need { border-color: #f0b429; background: #fffaf0; }
  .nm { font-weight: 700; }
  .sub { font-size: 11px; color: #5f6368; margin-top: 2px; }
  .sub.need { color: #b06000; font-weight: 700; }
  button { border: 0; border-radius: 6px; background: #1f3b63; color: #fff; font-weight: 700; padding: 7px 14px; cursor: pointer; white-space: nowrap; }
  button:disabled { background: #bdc1c6; cursor: wait; }
  button.done { background: #188038; }
  .acts { display: flex; flex-direction: column; align-items: flex-end; gap: 4px; }
  .alt { font-size: 11px; color: #1a73e8; cursor: pointer; text-decoration: underline; background: none; border: 0; padding: 0; font-weight: 400; }
  .chk { font-size: 11px; color: #188038; margin-top: 3px; display: none; }
  .manual { display: none; margin: -2px 0 8px 0; padding: 8px 10px; border: 1px dashed #bdc1c6; border-radius: 8px; background: #fafbfc; font-size: 12px; }
  .manual a { color: #1a73e8; }
  textarea { width: 100%; height: 90px; font-size: 11px; margin-top: 6px; display: block; box-sizing: border-box; }
  .foot { margin-top: 10px; font-size: 11px; color: #5f6368; }
</style></head>
<body>
  <h2>새 버전으로 바꾸기</h2>
  <div class="ver" id="ver"></div>
  <div class="optional" id="optional"></div>
  <div class="notes" id="notes"></div>
  <div class="removed" id="removed"></div>
  <ol>
    <li>이 창은 열어 둔 채, 스프레드시트 메뉴 <b>[확장 프로그램] → [Apps Script]</b> 를 엽니다. (새 탭이 열립니다)</li>
    <li>아래 <b>노란색 파일</b>마다 [복사]를 누르고, Apps Script 왼쪽 파일 목록에서 같은 파일을 눌러 <b>Ctrl+A → Ctrl+V</b>로 통째로 바꾼 뒤 <b>Ctrl+S</b>로 저장합니다.</li>
    <li><b>붙여넣은 뒤 파일 맨 위 글자가 파일 아래 "맨 윗줄"과 같은지 확인</b>하세요. 다른 내용이 붙었으면 복사가 안 된 것이니 [복사가 안 되면]을 누르세요.</li>
    <li>끝나면 이 스프레드시트를 새로고침(F5)하세요.</li>
  </ol>
  <div id="files"></div>
  <div class="foot">※ 시간표와 설정은 코드를 바꿔도 그대로 남습니다. 노란색이 아닌 파일은 이번에 바뀌지 않았으니 건너뛰어도 됩니다.</div>
<script>
  var STATE = __STATE__;
  var TEXTS = {};
  function esc(s) { return String(s == null ? '' : s).replace(/[&<>"]/g, function (c) { return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]; }); }

  document.getElementById('ver').textContent = '현재 ' + STATE.current + '  →  최신 ' + STATE.latest + (STATE.date ? ' (' + STATE.date + ')' : '');
  document.getElementById('optional').textContent = STATE.optionalNote;
  if (STATE.removed.length) {
    var rm = document.getElementById('removed');
    rm.style.display = 'block';
    rm.innerHTML = '<b>지워야 할 예전 파일</b> — 붙여넣기를 마친 뒤 Apps Script 왼쪽 목록에서 아래 파일이 보이면 ⋮ → [삭제] 하세요. (새 코드에 합쳐졌습니다)' +
      STATE.removed.map(function (r) { return '<div>• ' + esc(r.hint || r.name) + '</div>'; }).join('');
  }
  document.getElementById('notes').innerHTML = (STATE.notes.length ? '<b>바뀐 내용</b>' + STATE.notes.map(function (n) { return '<div>• ' + esc(n) + '</div>'; }).join('') : '<b>바뀐 내용이 적혀 있지 않습니다.</b>');

  var box = document.getElementById('files');
  STATE.files.forEach(function (f, i) {
    var row = document.createElement('div');
    row.innerHTML =
      '<div class="file' + (f.needed ? ' need' : '') + '">' +
        '<div><div class="nm">' + esc(f.label) + '</div>' +
        '<div class="sub' + (f.needed ? ' need' : '') + '">' + (f.needed ? '이번에 바뀜 — 붙여넣기 필요' : '이번에 바뀌지 않음 — 건너뛰어도 됨') + '</div>' +
        '<div class="chk" id="chk' + i + '"></div></div>' +
        '<div class="acts"><button id="btn' + i + '" disabled>불러오는 중…</button>' +
        '<button class="alt" id="alt' + i + '">복사가 안 되면</button></div>' +
      '</div>' +
      '<div class="manual" id="man' + i + '">' +
        '<b>방법 1.</b> 아래 칸 안을 한 번 클릭한 뒤 <b>Ctrl+A → Ctrl+C</b> 로 복사합니다.<br>' +
        '<b>방법 2.</b> <a href="' + esc(f.url) + '" target="_blank">GitHub에서 열기</a> → 코드 창 오른쪽 위 <b>"Copy raw file"(복사 아이콘)</b> 을 누릅니다.' +
        '<textarea id="ta' + i + '" readonly></textarea>' +
      '</div>';
    box.appendChild(row);
    document.getElementById('btn' + i).onclick = function () { copyFile(i); };
    document.getElementById('alt' + i).onclick = function () { showManual(i); };
    google.script.run
      .withSuccessHandler(function (text) {
        TEXTS[i] = text;
        var b = document.getElementById('btn' + i);
        b.disabled = false; b.textContent = '복사';
        var c = document.getElementById('chk' + i);
        c.style.display = 'block';
        c.textContent = '붙여넣은 뒤 맨 윗줄: ' + firstLine(text);
      })
      .withFailureHandler(function (err) {
        var b = document.getElementById('btn' + i);
        b.textContent = '불러오기 실패'; b.title = err && err.message ? err.message : '';
        showManualLinkOnly(i);
      })
      .upGetFileText(f.path);
  });

  function firstLine(text) {
    var lines = String(text).split('\\n');
    for (var k = 0; k < lines.length && k < 40; k++) {
      var t = lines[k].replace(/^[\\s\\/*=#-]+/, '').replace(/[\\s\\/*=#-]+$/, '');
      if (t.length >= 4) return t.slice(0, 50);
    }
    for (var m = 0; m < lines.length; m++) { if (lines[m].trim()) return lines[m].trim().slice(0, 50); }
    return '';
  }

  function showManual(i) {
    var box2 = document.getElementById('man' + i);
    box2.style.display = 'block';
    var ta = document.getElementById('ta' + i);
    if (TEXTS[i] != null) { ta.value = TEXTS[i]; } else { ta.style.display = 'none'; }
  }
  function showManualLinkOnly(i) { showManual(i); }

  function markDone(i, how) {
    var b = document.getElementById('btn' + i);
    b.classList.add('done');
    b.textContent = '복사했습니다 (' + TEXTS[i].length.toLocaleString() + '자)';
    var c = document.getElementById('chk' + i);
    c.style.display = 'block';
    c.textContent = '붙여넣은 뒤 맨 윗줄: ' + firstLine(TEXTS[i]) + '  ← 이렇게 시작하는지 확인하세요';
  }
  function copyFile(i) {
    var t = TEXTS[i];
    if (t == null) return;
    if (navigator.clipboard && navigator.clipboard.writeText) {
      navigator.clipboard.writeText(t).then(function () { markDone(i); }, function () { legacyCopy(i); });
    } else {
      legacyCopy(i);
    }
  }
  function legacyCopy(i) {
    var t = TEXTS[i], ok = false;
    try {
      var tmp = document.createElement('textarea');
      tmp.value = t; tmp.style.position = 'fixed'; tmp.style.opacity = '0';
      document.body.appendChild(tmp); tmp.focus(); tmp.select();
      ok = document.execCommand('copy');
      document.body.removeChild(tmp);
    } catch (e) { ok = false; }
    showManual(i);
    var b = document.getElementById('btn' + i);
    b.textContent = ok ? '복사 시도함 — 확인 필요' : '복사 안 됨 — 아래 방법 사용';
    var c = document.getElementById('chk' + i);
    c.style.display = 'block';
    c.textContent = '붙여넣은 뒤 맨 윗줄: ' + firstLine(t) + '  ← 다르면 아래 방법으로 복사하세요';
  }
</script>
</body></html>`;

var BTN_IMG = {
  INSTALL: [
    'iVBORw0KGgoAAAANSUhEUgAAAQQAAABUCAYAAABk8UlJAAAo/UlEQVR42u1dd5wdVb3/njIzd27blt2EkAIhhBICaiSAIAFpyhML',
    'ECzYFUFRwPLsiPDU5+OB0hQFsYF09T18IkgxUUCCBukECISQym6y7daZOef83h8zd/bebdnAJmTX+fIZN97dO2fOmTm/+f2+vybw',
    'inEex2II7LYbx5qPAFhGSJAgwWsFBiwRWNwusGYRA556pSfZViwRwC0GQIMAaGo6oJlyAU/uS4IEO1AKcEFkNOtf91T3WPfqOAmE',
    'JQLYl4DzDQC0zDxwviFaxKRzOONiDpf2fDAmQfTK5EyCBAleAYjAGIz2VpFWa0mpvxLx+/v3cB7GsmUq/JvFEqj9e1wEwsAJ8zMX',
    'HsuF+0XpZo90ch3SybZBOi6cVAaMJwpCggSvBbxKGcqvwC/1wCt0QlX6H9de8dK+VN91WLXKA8AjTYFejUDgwHkAzjdNsw4+mkvr',
    'S07TtGPcll2Rae5ALp/XrmOTlIwxMpxti26SIEGC8SAOwl3OmNEGqHqKSsWiKPRuYdXeDaj2rH9S+cXv96156Gd1ZoR+JQJBANAA',
    'Q9PMRd9y8m3nZafujeaOGaYpnyZHggeBYlUvgK80AmVgTCIOEiTY4UKBAbYUkJIj5VhwbAtKM9Nf8ainc5MovrwKld51t2jH/VRh',
    '5T1bRjMh2GjCID/j4FYu2A2ZjjnH5qfvY9rbWyltQZQrPgplH56vQCAwMDCGhDtIkOA1YxIo0s4JlhTIph3k0jaU4aarp2T6Nj4n',
    '+zc8vUr7/qn96x58aCShwIY3E4DsvMWttmF/zE3b641Nu8wNprVlLK0UNveW4QcKnHMwxjBgJiTaQYIEr6XxUNvMhgjGELhgaMun',
    'kUk76OrzVPfGNbJ//RM9XrH/bYX1y5cPJxTYUAGxWICW6ubdDrkrP/OAo9pn7hNMabKsYtlDd18ZjDHwUB1IRECCBDs5t6C1QS7j',
    'oK0pjd6y1l0b14ru55d3eTYdUF75102RAqDrTYMBLFxoYePfVO5nd5yfmzr3oy0z9g6mtqasQsnDlr4yhOCRaZAgQYKJAMEZql4A',
    'P9CY0pTiWrhKQ+bUlo2vqx5z8K/xVDsD1tAwAmGxxMa/qczsRUemc1OuaZ55gJnR0SRLZQ9bekuwhEh0ggQJJqRQ4PAChSBQ6GhJ',
    'c59nlPKrc9mzLyqv7/6lwEIL2EgxX1BnOjBbWN/KdOzJOtpboLVCd18JUnBQIgwSJMBEJRwlZyhVfPQXK5jakhaZ9t2Nlcqek5lz',
    'SAewQtdkgAj/sVACf1P5mQuPcVtmfGPKrH10c9oSm7YUkHgSEySYBEIBAGMM5WqAvGsxkcroalVlgr6Nnte3/l5gXwvoMpFAmMew',
    'ZBFLbyr/NDt1r92m7jKNPN/jhXIVgiekQYIEk0lbMAQ0ZVOs5Bl4vS/vx7Izrw36VvQD4AKABNaolmrTfOHkv9O86zzWlk/z7t7S',
    'QKBRIhMSJJgUagJjDIFSyKcdZrhlSsX+jCl3PeP1bViBfZdYHHPfKgDAKHWInZ0ic7msCYIAXqAGPAqUHMmRHBP+AMBA0MagVPGQ',
    'c1PkZKcQmDwcAOAXmERQCWMMuXWklWmG69hUqVZAZADGEyoxQYLJxiUAqHg+0m6KO+kcE9I5ZOrU/TMv71rxJCyXAHDGxRxhpSAE',
    'mB8ogFiYyZwgQQJMtrClINBgzDBp2WBSTvOYmIKlS1+SeH1OTfEXTiVh7+k4LhgZHqiauZBIhAQJJmMylDIEYzRLpVJGOjk3sPr3',
    'AmNr5OLOTvaYhMUAK8xNIBhtkKgHCRJM8mQoQ1EaAuPEyAYA2dXVwcn4jEsQofYfov9lk9qaYoPisEMZmFR8SvCvwSXU9jmBACIG',
    'ALJU6uREgWj8K4qshcmtJSitY0WIARCC1y3XxAfnrEG0GaLtqvgxHiW+EQGMhT7v7RTZxhjAOY81WQJ2SD0Oxhh4XWzO9pzj9q68',
    'NrDPAQJxEDGpd/EYrSfWuBFo0gsDApDLOJBCxDe2WPZAO6GpNPghBAHamK1+r1j2Gh7WlGPBkmJMc9zWMRljqFZ9BGqgGI8lBVKO',
    'NebxhlNrR/rbINCo+lXUx+u7KWu73wfPD+D5AVgk8Cwp4KbsnfK52foOGPgpiHOccgqXQTnHyfTzfyWBwFkY133luadi4fzdAACF',
    'UhXvPusK9PRXYO0suRtRIIlSGqWK13D9mbQTbiKiES2cw14/F2k3fFgZY3jq+Q3o6i5ACjHy/MY0JgBGDZn4QaCw7x67YNYurdDG',
    'gHOODZ29eGrVhlAIbWW8QCkYTQ3ajZRiyPxqY+3S0Yy9d58GbQwYGPqKZTz2zDoIvn3uHWMMvq8wd1Y75s7qgInm2LmlH4+sXDv6',
    'HCeAQIAA0NnJpFE+g20YEVhoSlCsTUxa7YCF6nMuk0I+mwrXQ7AwbCOqPLMzzJ8xIFAaU1qyOPGYN8Qbu+oFuPtvTyFQGpwN7x5m',
    'DPjeF07CzGmt8WdnfvvX+N+7H0ZTLjOimssZQ9UPsPuMKTjt5MPjMYvlKi677h54vhoyJhcMxVIV7z1+ET5wwsHx5/9zzz9x5gXX',
    'obkp07DZB5s1hVIVZ7znCBx/+AL4gYJtSdz1wJO4/Nf3IpdJNVwrFwzlioc3HTAH3/vCyfHnTzy3Hm//9GVIO/aw68EZG1YL2RqM',
    'MaDoOovlKt562H743IePiX//5+Ur8cEvXwM7JyeU6UB1ez38gHMU92LS6IDVCIVhQ5smsdGgtIlVPaX0Tjd/Fm3O3aa34XufPyn+',
    'vOIFuO/UZ+EFATgXUSVuNqRARrniwxiCUhpSinCObCsaYCSEOlrzeO/xi+KPPT/AlTcuRcXzI9t98Gs+/BtjCJ6v4NgSnh8MGW/w',
    'dXLOoLTGnBnteP0+s+LPV6/rgtEanLMGdTwkxRHX8AyUhiUFylV/xHvHwFCuetH82Tbd2rRrR6YTgTHAD8I51gRX2fMjbWmi7ZnB',
    '10wMlR4mSStmkxUqgDHRMNlVhKicfd0DGqvfO9P8KQo11RrahBuAc4ZCsRpukuggQwi0GiIQWLThagcbfI+jeYu68vmcs9BkIoLW',
    'A2P2FsrgHJCcQ3IeL0/9dQwZb/CaIhQ29RtcCI4gUKhUvQZhUq748AMF3w+g9QB3UTMjGKOGsfgwY8UmhlY4YN4MTGtvijWesb5F',
    'Vzz5IgqlKmREYNa4la2NO3FIxbrr9gtMIsFO7y92HCvatAaCc6RTFmxLRCofQQqGKS1NDdWsWG3zbKXMltIaPX2lRhW+XEVfoVYh',
    'i+LNvaW3iP5iBZaQ8aYWgqM5nx7zfNpbsnXenJAMTDkWsmkHnDMIEW60TNrB9I5mNOfSIZkZeYOJgGKpuk2elnLRwyeWHI4Tjnzd',
    'Nq//CZ+6FI8/uxaOLfGvEKgnyeQZUGBxsELdMYl73URcAQ0N1tip5h+Se9M7mmONgYiQTjvoaMtjY1cfjCHsMbMdt156JqQUNY8f',
    'AMB17GhT8HjiZAbm5iuNqW15nP3BYxpUcj/QmDGtpUHFz6ZT+PInjofvK3DOYEz4ttzY1Ytb7/xHHLkyeKFN9AYyxkBKgWu+/THM',
    '3rUNhmigNich2nCAbYU/337EATj2TfNjQrGmqbywtgvHfuLiYe/PcPcunmugG84zMmcwEIETKI2q5w9wS8NpAYQJuWeGuWY2O6gM',
    '1hAmJ4dQcxENz7KOPv/hv7ujxEF4HYv2373hgRWC4+AD5uChx15AJm2DMSCbdiCEGLPdyBghUArtrTl85tSjRiU2ASCdsnH6KUcM',
    '+f0zqzfhptuXj/LMNK5p2rWRcZ0h4V+D/flScFhpp0GIMxba9GO9dwMBaEC56qG/WIHWpkFDGfycZNNObErWPC2hPKVtHHeicQjR',
    'uk92ecA5gx+oyP++Fa/qoPkP+90d6GGoegFmTmvFUQftGwf+1K77lLctwi9/dz+qng/O2BiEwdC5s0hjeDUIlB79makFv0SHE2kA',
    'bJjNOJppX/udbUnA0NbvXwStDTKujYuv+SMu+9VdGC4SlTOg6ivsMasDN1/y6Tg2pb9UQSkqEkRjnePElgeY1BqCEBylsodp7U3o',
    '2tIP264Pkhn9iRKCjfLdHWDLCYHNvQWc95l3oTkf2tGCc4AhMhM6cNYHj8Y3LvkNuroL+PCXr8LgwOvvfO5kzJjWGl330OIWnDOU',
    'KlU8+OjzDbyCNgb5rIv99pwRn9DzFR5d+VJkKoTXwDjDc2ternuDDrOekWkWfsfg7O/+Gq5jxddZI+m0NgiUjk0JSwoIwUMVngbU',
    '+LBOx1gkeiNXUqp4MOXqiJWJ+4sV7LfnrpBCQGkDKThe3tKPQqkaCiEyY3yTTDSJUJuXGCoQ6vMYJmxRVRoQBpt7CnjT6/fEVRd8',
    'FD+8/m5c8et7MLUtD0NmeBsUNZIu/O7Br5sbf/fy6+5GR2su5h/GPd0heuJrjP/Grl585MQ344PvPBRamyh4R0feAgZtDD79/qOw',
    'obMHV95wL9Z39sCxRORKDd96Xz39hAY7muqyVbQ2sC2JlzZsxslnXd6wOQplD4e9YU/cduXn4g26uaeA93/xSpQrPqRg8UtRcI5M',
    '2oYxQ7uO1z9LhFAbeeCfz8X+byE4PD9AueIjm3HQ0ZpH2rVRqQbo6u5Hf7EKN2XBdew4SnKskZaoZzUibY+PcNNkZEIsmDcj1iqk',
    '4HhhbSfKVQ+OLUGj7Aoa9bc7d6cnGtVkwOQIVOSMoVL1ceSiffDjCz6ClnwG53/2RCht8JMb/4xpU5pGZBstybGlt4CDDtgDv/ze',
    'aWjKpXH+Z08EEXDt/9wPOyK/tsv6UBgxScbgsx84Bud++p3hG5ZC3uCSX96FbNrBJ99zJAJlwBnh2+ecjDkzO3D5tXdhY1cvcplU',
    '5F0Ynjyjuntbc8Fl62x1zsO3clMuXbepGFzHQlPWjb0X8abcmrdt0MuzNpbgHH3FMvacPRXvf/sheMvB+2K3XafAtiR8pbF24xYs',
    '+/szuP73D+C5FzeFWlJk/1e9YNgHPFAKgeAwFLYXrOcKRhMi2oTnXbT/nAbz5NGVLw2YVKPNc6IqCPgXMhmMMfj8x96KlnwGXqBg',
    'CYHvnHMyAMLVNy9F2hlKTkkh0N1bxKEL5+FX/3U68lkXgVKwpMSXP/FvuH3ZI+juK23TW2pbOAOtCQftPwdnfehYLD5wbwCIg4pe',
    'WNuJn9x0LwRnOOqQ+dhjVgeU0uCC42MnHY63vnkBbrnjIdx0+3Js6uqDbYkxE2D1ZF7NFRm7EqNfZTIp5DIpbOktQnAWeg/i5h58',
    'lOelcTxjCIJz9PQV8Y6j3oDvfG4J2pqzDd9wBce83aZh3m7T8N7jF+G8y36LG//wIPK5dJ0mMujeSYG2pgxcx45bmRXL1TGGJAeY',
    'vUsrFi2YE2shxhiseHx1qB0YE/I3w+6LSU0qTo7AJAJgCY7Tz/0Zrr3wDCzYa2aUdMPxnXOWgIPhkl/eCclFA9/QVyjjwAVzcO2F',
    'ZyCXSUVRcBL9xQo++O9XonNzH9KuEz2U4ykMOCpVDxd9+f045W0HxW8tY8Lkme6+Es745s/heT4YY/joV67Ctf99BmbvOgVaG3ha',
    'Y3pHCz71vqNw6x8fAhlT13JjaEDWaPe3Fgg1b9bUhixCx5KYM6Mdz67eCNeWjd8f6ZzDPE9CcPQXyjj20P3w4/M/GhOT1jAxE4HS',
    'yGVcfP+rp8LzFX73p7+jtTnbcL6aFrT/vJm47/pvghCaOC9t3IJTzrocgVJRtOPITUx6ylW8/cgjkI3uuZQCK5/fgKefX4+UY4V5',
    'C4w3ZAduy5ru/IFJgxq7DqdFTOTDEEFaAt19Rbz/iz/CE8+ugyVFvMn+45yTcdgb56GnMBCQU/UCtLVkceX5H60TBiIWBg8+ugrp',
    'tAMdxbaPa+1LFha+vH3ZI3G0nuAclhRY9dLLeN/nr8ATq9ZFrb4lVq/rxEmfvRR3/vUxCMFjH/45370Oz7y4EY5jRW9JA60NdPTT',
    'xHbjyIc2BMeWWLhg95iBr2lDh75hTygdhj+PUsdz1PeQH2g0N6Xxnc+fEqegW5EGdO6lt+LDX/4JvnLRTXj6+TApSulwvS845yRM',
    '62iOSEU2ZCwhOJpyLpqyLvJZF9l0agzrDnhKoaMtj4+c+Ob4nAzA/97zMArlaihMtsHpOMFqrg6ZFx/MCE+Ww2iDdMpGX6Ecbqg6',
    'oQAA1154BvaeMx31qbq/+q/TMXt6G5Q2jcLgkVVoa8pCK73drjWXTuH39/4Tv/jtX+DYEoVSFVff/GecdOYlWPnCBrTWRQPmsy56',
    '+0s4/dxrcNrXf4oVT6zGbfc8jN/f8zDaW3IACJIxNOczkcCwIAQPoxuNGfE6OICq52POjHa8Yd/dYlumFpx03OH7Y0pzFkGghj/H',
    'Vt5EnDMUSxX82+LXYdepLeHbWITC4MQzL8GPfn037n7gCfz0lj/j3Wf+AE8+tw5ScKhAo60pi3cdvRDFUgWcbT2NOpO2t7ruknP0',
    '9ZVwzoeOw/SOFmitIQVHb6GM3/7p78i49kD1sHiOtPUw4Il21M1JjswmTny3o9Ya6ZSN/mIZ7/3c5fjtDz+HebtNg9IGU1pyDX+b',
    'j94s2pgw488L8KEvXYkHH3kObc1ZBEptd84jn03h8mvvxNpNW3Dvg09i5fMb4ge8UpeKTBFxCgDX3XYfbr1jOSwrjJXw/CC+d5//',
    '7nVoyrlRa3COR556EWnXhiEz7P3lgqNU8XDK2w5GyrEGgnhYaMLMmNqKk45bhCtvCD0uA7UPtu0detABezQEIv3s1qVYu2kLdmlv',
    'RqA0WvJpvLy5Dz+58V5cdu6HYu/PwQfMxVU33hPxF1RX5QpYs2EzrrrxXkgpwBjQX6yEph0bnlC0LImu7n6846g34ONLjohfFIwx',
    '/OK3f8GL6zvR1pyD1lub46QPTCLsNPm/4yEUlEI6ZaO7t4CzLvgFbr7s7HDjazOQgFPHNtfs0m9ecgvu+8dKdLQ1hW/EHeAGsgRH',
    'oVjBj677E9yUjazr4OhDF2D3me3QqkZsDbWBjQldjXEPcFYrkFKFiVRuwTksUdMQ+JD7yzlHpeJhz9lTceo7Dw2Zes7QE5GoIXdC',
    'OOtDx+GOvzyCzi39cFOh0BhRQxhkX5MJXbodbfkwqUqEF/rci5uQsiWCQIUZjGSQciysXtcZk72MMbS35mBLgYrnx+PVNvumzl5c',
    '/qs7kXFt6MhVmsukwOJFaRQGW7r7sWjBHPzgax+Ir1UKgdXruvDj6+9CUyYFozXqsrga7W3C1jmUicIh1OohmDqBQEPqrE0eBEoj',
    'n03jkafX4ANf/CGuu+hM5LMujDGxQIiTdTjH175/E675zVK0t+Tg7wBhUC8UGAdamjJgYOjpL+L9J7wJixftMy7nP/P8n2Pl6g1w',
    'bKvBS8AZA4FQ8XxccPbJaM6l4/Teq266B7mMi0+fegz8IAx1vvirp+LUL/wQfqBDzWRE3WAoZ2EMIYjyCmqXYEd+/pCboCh3wMRE',
    'Yy2wKlAauo4HaRCMUqC1OYN0yo5LxelBsRE8CoLq3NyHw964F6757uloipKnasFWX7rwevQXK8hl3IYKUdvCk0xE/UAMRypOOFok',
    'Uh1ZXbpv/ef1R6AUmvNpPPjIczj1C1egv1gB5xxKaaiIcBOc42sX34gfX3832ltyIYFGr3zMVzIfIoLSOgyewthKpY32EtDaIAhU',
    '6I3wg9DHTgPjhS5Eg809BZx/1sk45tAFUaSeQKni4eY/Pohf/m4ZylU/iuLTOPzAffCjb30UWmuUSlVIzoZn4AdHRjKC0gqr13VG',
    'wiGc2+ID90GhWAnrWkZpxX2FMg5bOC8iHsNAshfXdcH3g+H8J/G61Q5tdMN9kYLDDwJs6S3ig+96M2685Cy0tWShozBozjkuuOI3',
    'WLr8SeQzqchUGP7eTy5qcSSTYSyU8U7Yg4YMQRk96C1QU4lZo39dKbQ1ZbH8kefwgS9cgesu/gzyWTf+m69dfCN+fMPd6GjN1xVM',
    'qS+oEf5/EwmQerU9zv1/tSGM1NjC++lV6+KqQXyMjXcZwjiBfefuimw6FUdAxrVKMLB5+/pLsG2Ji758Kj52cmhLE4Wcw5XX34UN',
    'm7oBABf/9P9w7mdOhFahkDnhLQsxbUozvvRf1+OZ1RtGzkOoe56MIUghcPcDj+PjS46EEAKGCB9452H4x+PP43d3/R0s0g7edfQb',
    'cdp73hIGZUWm3V33PxbWNxlJ+DQ8uzSwFoawpb8fM3aZggu/9A6ccvwhsYnIwMAFx2W/vAM/+vWf0JrPQNXqL9BWcuEmH4UwHKk4',
    'cUIVa2plk+vWVfZRqEb++uHmEAQKrZFQeM/Zl+KM9x0NYwx+c+dDuOeBxwc0gxGeBCIDN2XHrj4AKFc8BEqPOOYrIxkJadfBNy+5',
    'GeWqH26UMZ6bszAk+IFbLsCi/edGwUDDh6gdefB8fP5j/4YD998jzhuwpMA/Hn8BV/zqDmSiOgVXXn8XXj9/N7z9yDdAKQ2tDQ7c',
    'fw/84adfwjW3/hlfv/imOqEwvAPbGEIu7WDZ8qdx79+exFsOmQ8/UEg5Fn78H5/AR05ajBfXdWHGtFYc9sa9YzelbQn8/bHncedf',
    'HkU+46K7rzhmcs9QWPvwk+85Cmd9+G2YOqUJxhAMmTiJ6cKrb8NFP/2/gdoL2xS+O5ElwtB5yZ27HsDIEJyjv1zFEQfti6u+/cnY',
    '5v3JDXfhe1fdhinN2QFJP4RTUGjKp/HYyjU47etXxUk2+aw7SBgMjXnf3FvCV953NE5/3zHxmJ/8xlVYuvwp5AfZnRiH8Ov3nnAo',
    '9pkzfZs0BES5DrOmT4nP1RjCSzHL/62zT8Zeu09HEPn3pRRYs2Ezzvjm1dDGwIIIA5NsibMu+DlStoWjD10AIoLnB0i7DsplD359',
    'c+BRagUYAJbk+OL3rsXNl52DubOnxRv04NftiYNft2ecTwAG2JbAuk3dOPs/fjGQadMQfz3888tYuAauY+OmS8/Ggr1mxZGfjDFI',
    'IVAoVfCV/74BN/3hAbQ0ZaNaCDRqY5Ox1mGYUPUQaGu5DBNmUqGGUCMIOedRSWwzNpekazco+KHdybY6ppuyG8YMQ5nNdin5/e5j',
    'DsTRb1qAV957woBqwVR1zDznYZ3BL/7ntbjl8s8j5VhRsdK1OO1rP8GGzh5kXScWcFJwBFrj41/9Mb72qXfjtPccBce28Mdl/8T3',
    'f/4H5DLOmIqMEhnYtkTnlj4s+ewPcP5ZS3DCUQsbokZR1yPjT/c9inN/cDPWbtqCjOtELtOxPfBScHT3FXD/imewYK9ZcXk2ALh/',
    'xTP4+sU34MlV69DanI3KtCVNeiZu6HIk2WpSO1AathXaiw0NZ0ZTy4fVIGirdpcZNCbFY47jukU1CgvFSkh6agMueJyZN/Y0ao6a',
    'veBYMnI7hoReLp3C/f9YiR9ddyc+86G34trf/QUXXn0bSuVqKAzq1seQCWspMsLXL74Bd93/GN53wqG46Orb4DoWSiP1tBjmeTLa',
    'wHUsdPcU8MlvXIU33jQHRxw0H/vtORP5XBrFchVPr1qHpcufwvJHnoMUHJlUGCQkxNhDiMkQXMfGd6/8HQ59415YMG8W1r/cjct+',
    '+Udcf9t9IKKQM1B66/d/jMFXE9btOPGTm+qr/7C6I2Sqw6IW4yvta+dlDA1jbp91G6hZIAVHEPnw//y3J/CXfzyNdMoZc9lvIoKU',
    'HE8++1KYrBMFJmmt0ZRP46qb7sbtyx7GY0+vQTqdgpuy6wJyBrlFGUNrUwb3r1iJvz70FNKuA8eWKJYq22RfG0OwLAHblnj4iRfw',
    '4D+fhRAcnPHYY2BZMsyOJNTljwwXfDs8U0YU5rRUqx7O/f6NOOKg+bjm5nuxcXMPmnOZsCrSKCbi0LmYSRqYNBqHgIlhDw3YQI2f',
    'V70APf0lWFJCaTXORUskevpLQ9JvaTvU1Rt8rppX474VK3HR1b+PyE8zVkoBICCTduA6VmQGsMgVyOB5AZ5etR5N+TSMoUgYDEeQ',
    'Ru3ZYJBxndh3HwdGYVvsaxYJJoa064S5B3WFUBgLPSVaU50qPzrHNfR34YbPpFNY8cQLuO8fK5FxHbTmQxPBwIwwz1HuxyDqgiZy',
    'TcW6n5OCQ6i/NSxitObMmorjj3g9mrPpcSP46onM3mIZc6JMwIGgJrOdmeCBIh5fPO0d+MyH3tZAFI5FO2QMqPoBlnzmYrzw0iak',
    'bDusRBYFQ7lRqPLWa04OhFoPkTivkOU2hmC2YS3G/nuKr9W2ZJS5SKN6kV7lbZqg7dxGMxlogqg/NHCttaAiADjpuINw0nEHYUd5',
    'OuLNOt7rVvMGmGjDmLAwquvYcTXlbUXWhD79sOhHI1NvXs1104BbUWsTH3HtAtoO60IDY3G+lbEIUZWoV8EbxuOaQXOk8Z/jjhIG',
    'NJZ6CJggBAmrbZjQrRZG9w2ocNu7ivNAkxeG3v7SQIeh8RqbhcLAcayoKYgYFw6EDc5sHaeHi0yYXSoER9oNqyJlUs6A8BnXsQi2',
    'JSEEhxChcMxm3AF35Eh5Fa/qjV67H7U52nEFqPGf4w56odYXiB2WQ5hA9Ig2BmnXwd8fX4Xljz6Lgw6Y95pcx9U33oUHH3k2zpQc',
    '3/nZ+MHPfo9rf7e0od/Cq3kGNnb1QEoR10YYDxgiWLbEQ48+h0w6BT8IYFsSf3v4WVjWdhjLEli9rhO3L30YQRBWtHpuzcYwDHs7',
    '5eEYIti2xOMr1+A3dzwYx6A88tTqcZ/jaxioCNYy5+gmpgvTycosb5m+Z27XXabQhk3dTGnzqh/AHdFvIVAKUgiceNzBmDl9yja1',
    '6npVSUiM4bnVG3DrHQ8inbK3Wyn2SjXYBiYcY+hV6GwT/7BNfSg9vyEZzJJyu7RKZwxhO3gviOkLIcIYlB3VDr6+7F7YYRsTrMQg',
    'YcYubegrlM3La1dxU+k+JWfs30/omoq1MFtjCL/4zb2DSLHtD0sK5LLudjNRiIB0ygJj9jhqHtvn3hIRXMdqEI5EGHMg0baui2WJ',
    'hvBxGkJ0bqe2eraEGwVx7ahxk0Yt23iTOANa8pkdHmM2kGK7HSX5BCKrduS1EhH0a7Aur9W4r0lyEw36byLxI2Yc1eoECSY7Rtrn',
    'MtpRDGAs0vEG2oYnSJBgMrcWr8tvYRwAuLJJSsG2MARrAt+HIaKwPp9JFixBgkna/VxyBsE5eVWPGeVXGfiLBatiS1Ie17YoU2DW',
    'a63ma20obkSyPVqWJUiQ4DXmDghShr1KlVKMTNBvDLqoyqUEALvf09WUu1z7lWPLnk8p24pj0xPLIUGCyYNaM1/HthAobQKvKmD0',
    'o2CiW1uBw1nZM16mXRKZFcYvUalYEo5jwY6CLRIkSDC5FATGGHLpFEoVj1RQBoz5e6rJDgBAciutPdOXkkY+ZlR1daVU3D1QTSab',
    'dnh3bxFS8kRLSJBgksCYsMCPkJwK/f3CVIu+4ezeSnfB4cYokWmfaiuVsgVjRRgtmLSO5jJtWpsyvFAsJyuYIMFkMReidPX2tiZ4',
    'vjZ9Pd1cVXr/T3vOVTbXKZIpX6TbZ9tU8Zh0U2ll1PPMBCcoWM2ZTJpStsUKUblyoqS8VIIEE9VQYIxBa4NcxkUum6YNL2+GV9ys',
    'KPD/XVney4qnyZLlQORli6XtDGfcOFqwAtPEGONHeUbo9rY8V1qjWvXjLjsJEiSYeEyi0QQpBaZPbcHL3f26UugVqtJ3uyR5FWBS',
    '8KtVmbK0aGnZXSrL4z4YZCCyZFlPIqgsIPA9As3VtClN3PMDeF4Q5v8nhEKCBBPOTBCcY8a0VvQVKqa3u5v7hc0bGGefVaZaDcjy',
    'pbB9u9ivRUfHfiJwONNFhws7kAgMZ4I9RMo7XhneREzqaW1N3AsCeJ4fNkEZ1CwlQYIEO1cDI9Sl0VtSYMYubahUA+rq2gJV2sKN',
    '8s4io54AWRw2VS3hqRTZWnRPs0VTDzFlSx4wHxCWS4EugtFKGHWspyjlK+hpHc2cc45SpQoyFBc0TfSFBAl2rjiDWg9NE3EG06e2',
    'ore/bDo3dzNd7eW6WvxPMvx/JCjFicqkdOBU8kEmk9YCs2bxaaYdvl3huuRw26mCG5lRgr9Egf8U6eqblaFM2TO6pSnLmnJpZoyB',
    'H/ULrEmERE9IkOA1LoAUlZUDAamUjY4peeSzaXRu7tc9Pd1ClbaQ8ioXai5+JrhyDVAKbOFZUgUpCvSLbQXNsGSJwJNPil165siq',
    'W7Wk7nN98BTjVp4xYcjQHCbwTSuVXyicDFpamnVT1uUAWKlcRbnqIQhU3JAzQYIEO54nEEJACgE3ZSObTkGEzXrN5u5eHlTLUJXe',
    'DWTUtwH9V6OZJIOCBVQCMlU3yHkvt60P0N5uGHAex+KlfO56V/TZFavaKx0rU0qpKk8xjhyICy7JBbGPc2m/izu5ZstOIZPJmFzG',
    'hW1LxhmDMYYl8iBBgtfGThCcExEQKEXFskfFUlH4ngdd7Vek/HsM6R+SobUgLoxAQXJWCQSvOCzw3JJR66YGCivmmKij+RKOhS/w',
    'GS9bsmQHdsBd2yKWUsRSXKsMh3Q1hwLp3QXn7+TcOp5ZqWYmHVi2DSklbNsmwfkEqyyXIMHkMBd83+dKaajAhw48mKCiyARLoc0t',
    'jOgxAFCClKWpqBkqDkelqm0/7ef8jS0vKMyfr3HLLTWBAIbFiznWrxe7lPYWZXutnRJp2wdPKWIpQeQyzrJEhjPFiCSfzRgOAmP7',
    'gvG9GeMtjMs0gSVcQoIEr4GGQDrwQdRPpJ8H6EkytAKEJxknTUSMtChppsoCdtVGueqT46U818/lhFq1a0Vj2TIDIO51FguFuevX',
    'i0Jhd1l1KnZKaisWCkBKE1xO5IbfY0QcFggtgvE8YGaCIKNzMnBea0+YIEGC8eUMah1oADATlTjayAx6NFg3A1UBAMJwrq2KAato',
    '+NVQGKDqac93PMdPp6HWTClqrJhjgFsM0FhCjbCsg1YtLJrZga9NRgTVIpCSGuCSNLiRvtKG8YADKSOREgYcZAogXdTg6wQ4JzIc',
    'ghiMYeHpKREKCRKMY0OSMItAExgnZrjRMEaQ4VGzEkAwwQPytGBVCHgWaY8RPIvKnqeFb2V44MDTazL9BnPmG6y4JW6cyQa5MFHj',
    'E2Zvzopq1RbVlG9pT1u2VLbmlm24tgXjDnFYRpElGLfJQBKHFKQlIEHccIAYKIl3TpBg/GWCJoAR04zAjNGMG2ZIM46AGSgtVMBJ',
    'eJyEr4zyhS18m5RXVSKQrlFuyah1+X4d8QYN5VbZMHENsVCY29fOC2ktg3KfCMpkpay0paSxtK9tw8myBFlGM0nckmS0kMQECcPD',
    'Go2CUUP75URTSJDgVbYqq+8RQWDGMM0NGDeMk9YaiglS3PBAST/gmgXSSL8a8MByrUAWAh2bCXPmmMHCYKR4ogGhsLiToauLz+jP',
    'i0qGS1XhUvuQKZtJbUGaANJIJi0NSUZwkoEgYzggo17soRAgaRJhkCDBqxUJilODgGDaMMaIcaOZtjTnRgcaiktSPCDlOTwQPpSw',
    'fe2UtMpk2vWqpi4zSBhgawKh7vPzGBYv5ejq4rNL7dz3c9zPdwtV4VKnhKBACCcoS7KFMFpykOZkG0ZGcpBhTnQyjxKBkCDBq4UN',
    'gLFQKHiMU6glBMR8Ybg0mvmOroqC5pajeVVpmTLKKjRpyyqYdfl+jfZ2g2VHGOD8ETtdjrZRBzwQS5YwdIbaQr1gMEGaG1XlOlUR',
    'pGwOMszVNifSjBqEQBognQiFBAlesXogCCjXmQycGBNUZlViQhombcPLnmHCMTIVaNmbMbEgcF0KtYJ9aTRhMJYUhEbScckShhde',
    '4KhU2OxSO9faY0GQ46bNZ9qvcDJ5ZnTAapufjEqEQIIE20M+cElggriwiPF+ErZr+BabOO8m286aNZkuMyAIbhlsGtBYNvzYBQOW',
    'MCzuZCgWGSoVBt9ns4NdGQD4fpEP1G9rTQRCggTjDM4dAjYCAISwSAiHLMulVfZLBNclZLOEjg7aFkGwrQJhZMEAAIs7w581AeG6',
    'hEolEQYJEmwvuO7A5s5mw38v6yDgluE2/5jzCf4fWy001j5sGbUAAAAASUVORK5CYII='
  ].join(''),
  OPEN: [
    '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',
    'B/j/AeXMBl3ivYQAAAAAAElFTkSuQmCC'
  ].join(''),
  UPDATE: [
    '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'
  ].join('')
};

var G12_HWPX_VER = '2026-12-06.g12-16';

function hwpxValidateTemplateGrade12_(files) {
  var sec = hwpxFileText_(files, 'Contents/section0.xml');
  var head = hwpxFileText_(files, 'Contents/header.xml');
  if (!sec || !head) {
    throw new Error('hwpx 파일이 아닙니다. 한글에서 저장한 .hwpx 파일을 골라 주세요.');
  }
  var doc = hxParse_(sec);
  var found = hwpxFindTablesGrade12_(doc);
  if (!found.main) {
    throw new Error('1~2학년 양식에서 주간학습 시간표(1교시~5교시 및 시수계)를 찾지 못했습니다.');
  }
  if (!found.classTables.length) {
    throw new Error('1~2학년 양식 2면에서 학급별 시간표(◈ 2학년 1반 ◈ 등)를 찾지 못했습니다.');
  }
}

function hwpxGetOrBuildGrade12Zip_(ss, sheet, tpl, config) {
  var data = hwpxReadWeekGrade12_(sheet, config);
  var gradeNum = Number(config.grade) || 2;
  var classCount = Number(config.classCount) || 7;

  var hash = hwpxMd5_(JSON.stringify([G12_HWPX_VER, APP_VERSION, tpl.hash, sheet.getName(), gradeNum, classCount, hwpxConfigSig_(config), data]));
  var tz = ss.getSpreadsheetTimeZone() || 'Asia/Seoul';

  var lock = LockService.getDocumentLock();
  ttWaitLock_(lock);
  try {
    var cache = hwpxGetSheet_(ss, HWPX_CFG.CACHE_SHEET, false);
    var row = hwpxCacheFindRow_(cache, sheet.getSheetId());
    var prev = row ? hwpxCacheRead_(cache, row) : null;
    if (prev && prev.hash === hash && prev.b64) {
      return { status: 'cached', b64: prev.b64, fileName: prev.fileName, savedAt: prev.savedAt, notes: prev.notes };
    }

    ss.toast(
      prev ? '수정된 내용이 있어 1~' + classCount + '반 HWPX(ZIP)를 새로 작성합니다.'
           : '1~' + classCount + '반 주간학습안내 HWPX 파일을 일괄 작성하고 있습니다.',
      '주간학습안내', 10
    );

    var prep = hwpxPrepareGrade12_(tpl.files, data, config);
    var zipEntries = [];
    var allNotes = [];
    var missingClasses = [];
    var warnGroups = {};
    var warnOrder = [];

    for (var c = 1; c <= classCount; c++) {
      var clsStr = String(c);
      if (!data.classes[clsStr]) missingClasses.push(gradeNum + '-' + clsStr);

      var built = hwpxBuildSingleClassGrade12_(prep, data, config, clsStr);
      (built.warnings || []).forEach(function (w) {
        if (!warnGroups[w]) { warnGroups[w] = []; warnOrder.push(w); }
        if (warnGroups[w].indexOf(clsStr) < 0) warnGroups[w].push(clsStr);
      });
      var innerName = gradeNum + '학년 ' + clsStr + '반 주간학습안내 ' +
        data.date.week + '주(' + data.date.m1 + '.' + data.date.d1 + '~' + data.date.m2 + '.' + data.date.d2 + ').hwpx';

      zipEntries.push({
        name: innerName,
        bytes: built.bytes,
        store: true
      });
    }

    warnOrder.forEach(function (w) {
      var list = warnGroups[w];
      var who = (list.length === classCount && classCount > 1) ? '모든 반' : (list.join('·') + '반');
      allNotes.push('⚠ ' + who + ': ' + w + '\n   학습내용 줄 수와 시간표(시수)를 맞춘 뒤 다시 만들어 주세요.');
    });
    var sixKeys = Object.keys(data.sixthPeriod || {}).sort(function (a, b) { return Number(a) - Number(b); });
    if (sixKeys.length) {
      allNotes.push('⚠ 6교시 수업이 빠졌습니다: ' + sixKeys.map(function (k) {
        return gradeNum + '-' + k + '(' + data.sixthPeriod[k].join('·') + ')';
      }).join(', ') + '\n   1~2학년 양식은 5교시까지라 hwpx에 넣지 못했습니다. 한글에서 직접 적어 주세요.');
    }
    if (missingClasses.length) {
      allNotes.push('⚠ ' + missingClasses.join(', ') + ' 시간표를 시트에서 찾지 못해 빈칸으로 두었습니다.');
    }
    allNotes.push('총 ' + classCount + '개 학급(' + gradeNum + '학년 1반~' + classCount + '반)의 .hwpx 파일이 ZIP 안에 들어 있습니다.');

    var zipBytes = hwpxZip_(zipEntries);
    var b64 = Utilities.base64Encode(zipBytes);
    var zipFileName = gradeNum + '학년 전체반 주간학습안내 ' +
      data.date.week + '주(' + data.date.m1 + '.' + data.date.d1 + '~' + data.date.m2 + '.' + data.date.d2 + ').zip';
    var savedAt = Utilities.formatDate(new Date(), tz, 'M월 d일 HH:mm');

    hwpxCacheWrite_(ss, cache, row, {
      sheetId: sheet.getSheetId(),
      tab: sheet.getName(),
      hash: hash,
      savedAt: savedAt,
      fileName: zipFileName,
      notes: allNotes,
      b64: b64
    });

    return {
      status: prev ? 'rebuilt' : 'new',
      b64: b64,
      fileName: zipFileName,
      savedAt: savedAt,
      prevSavedAt: prev ? prev.savedAt : '',
      notes: allNotes
    };
  } finally {
    lock.releaseLock();
  }
}

function hwpxReadWeekGrade12_(sheet, config) {
  var hr = ttHeaderRow_(sheet);
  var off = hr - 2;
  var maxR = Math.min(85 + off, sheet.getMaxRows());
  var maxC = Math.min(45, sheet.getMaxColumns());
  var v = sheet.getRange(1, 1, maxR, maxC).getDisplayValues();
  var cell = function (r, c) { return (v[r - 1] && v[r - 1][c - 1] != null) ? String(v[r - 1][c - 1]) : ''; };

  var date = hwpxParseWeek_(cell(1 + off, 7)) || hwpxParseWeek_(sheet.getName());
  if (!date) throw new Error('제목 칸이나 탭 이름에서 날짜(예: 11.16 ~ 11.20, 14주)를 찾지 못했습니다.');

  var baseYear = ttYearForMonth_(config, date.m1);
  var monDt = new Date(baseYear, date.m1 - 1, date.d1, 12, 0, 0);
  var weekDates = [];
  for (var i = 0; i < 5; i++) {
    var dObj = new Date(monDt.getFullYear(), monDt.getMonth(), monDt.getDate() + i, 12, 0, 0);
    weekDates.push({ m: dObj.getMonth() + 1, d: dObj.getDate() });
  }

  var first = hr + 1;
  var mergeEnd = {};
  sheet.getRange(first, 1, maxR - first + 1, 1).getMergedRanges().forEach(function (m) {
    mergeEnd[m.getRow()] = m.getLastRow();
  });

  var lessons = [];
  var cur = null;
  var r = first;

  while (r <= Math.min(maxR, 33 + off)) {
    var a = cell(r, 1).trim();
    var rowVals = [cell(r, 2), cell(r, 3), cell(r, 4), cell(r, 5)];
    var empty = !a && rowVals.every(function (x) { return !String(x).trim(); });

    if (a) {
      var end = mergeEnd[r] || r;
      cur = { label: a, normLabel: hwpxNorm_(a), rows: [] };
      lessons.push(cur);
      for (var k = r; k <= end; k++) {
        hwpxPushLessonGrade12_(cur, cell(k, 2), cell(k, 3), cell(k, 4), cell(k, 5));
      }
      r = end + 1;
      continue;
    }
    if (empty) { r++; continue; }
    if (cur) hwpxPushLessonGrade12_(cur, rowVals[0], rowVals[1], rowVals[2], rowVals[3]);
    r++;
  }

  var sisu = {};
  outer:
  for (var rr = 1; rr <= 10 + off; rr++) {
    for (var cc = 6; cc <= 25; cc++) {
      if (hwpxNorm_(cell(rr, cc)) !== '과목') continue;
      var head = [];
      for (var c2 = cc + 1; c2 <= maxC && hwpxNorm_(cell(rr, c2)); c2++) {
        head.push({ c: c2, name: hwpxNorm_(cell(rr, c2)) });
      }
      for (var r2 = rr + 1; r2 <= rr + 8 && r2 <= maxR; r2++) {
        var lab = hwpxNorm_(cell(r2, cc));
        if (!lab) continue;
        sisu[lab] = {};
        head.forEach(function (h) { sisu[lab][h.name] = cell(r2, h.c).trim(); });
      }
      break outer;
    }
  }

  var layout = ttScanLayout_(sheet, hr, config);

  var allBlocks = layout.classes.concat(layout.specialists);
  var hexAll = null, hx0 = 0, hy0 = 0;
  if (allBlocks.length) {
    var br0 = Infinity, bc0 = Infinity, br1 = 0, bc1 = 0;
    allBlocks.forEach(function (b) {
      br0 = Math.min(br0, b.row + 1); bc0 = Math.min(bc0, b.col + 1);
      br1 = Math.max(br1, b.row + 5); bc1 = Math.max(bc1, b.col + 5);
    });
    hy0 = br0; hx0 = bc0;
    hexAll = hwpxFontHexGrid_(sheet.getRange(br0, bc0, br1 - br0 + 1, bc1 - bc0 + 1));
  }
  var hexAt = function (r, c) { return hexAll[r - hy0][c - hx0]; };
  var classes = {};
  var classColors = {};

  var sixthPeriod = {};
  var b35Digits = ttReadB35_(sheet, hr).digits;
  var sixExWords = String((config && config.excludeKeywords) || '방학,휴업,휴일').split(',').map(hwpxNorm_).filter(Boolean);
  var sixExRe = new RegExp('^(' + (sixExWords.length ? sixExWords.map(ttRegexEscape_).join('|') : '휴일') + ')$');
  layout.classes.forEach(function (cb) {
    var days = [];
    for (var sd = 0; sd < 5; sd++) {
      if (b35Digits && b35Digits[sd] < 6) continue;
      var t6 = hwpxNorm_(cell(cb.row + 6, cb.col + 1 + sd)).replace(/\([^)]*\)/g, '');
      if (t6 && !sixExRe.test(t6)) days.push(APP_CFG.DAYS[sd]);
    }
    if (days.length) sixthPeriod[cb.cls] = days;
    var grid = [];
    var cGrid = [];
    for (var p = 0; p < 5; p++) {
      var line = [];
      var cLine = [];
      for (var d = 0; d < 5; d++) {

        line.push(ttStripCoverTag_(String(cell(cb.row + 1 + p, cb.col + 1 + d) || '').replace(/\r/g, '').trim()));
        cLine.push(String(hexAt(cb.row + 1 + p, cb.col + 1 + d) || '').trim());
      }
      grid.push(line);
      cGrid.push(cLine);
    }
    classes[cb.cls] = grid;
    classColors[cb.cls] = cGrid;
  });

  var specialists = {};
  var specColors = {};
  layout.specialists.forEach(function (sb) {

    var key = hwpxNorm_(sb.subj);
    if (!specialists[key]) {
      specialists[key] = [];
      specColors[key] = [];
      for (var p2 = 0; p2 < 5; p2++) {
        specialists[key].push([[], [], [], [], []]);
        specColors[key].push(['', '', '', '', '']);
      }
    }
    for (var p3 = 0; p3 < 5; p3++) {
      for (var d3 = 0; d3 < 5; d3++) {
        var raw = String(cell(sb.row + 1 + p3, sb.col + 1 + d3) || '').trim();
        if (!raw) continue;
        if (!specColors[key][p3][d3] || specColors[key][p3][d3] === '#000000') specColors[key][p3][d3] = hexAt(sb.row + 1 + p3, sb.col + 1 + d3);
        var parts = raw.split(/[,/\s]+/);
        parts.forEach(function (tok) {
          var m = /^(?:[1-6]-)?([1-9]\d?)$/.exec(tok.trim());
          if (m && specialists[key][p3][d3].indexOf(m[1]) < 0) {
            specialists[key][p3][d3].push(m[1]);
          }
        });
        specialists[key][p3][d3].sort(function (a, b) { return Number(a) - Number(b); });
      }
    }
  });

  return {
    date: date,
    weekDates: weekDates,
    lessons: lessons,
    sisu: sisu,
    classes: classes,
    classColors: classColors,
    sixthPeriod: sixthPeriod,
    specialists: specialists,
    specColors: specColors
  };
}

function hwpxPushLessonGrade12_(group, content, pages, lesson, note) {
  var cStr = String(content || '').replace(/\r/g, '').trim();
  var pStr = String(pages || '').trim();
  var lStr = String(lesson || '').trim();
  if (!cStr && !pStr && !lStr) return;

  var lessonShown = lStr.indexOf('/') >= 0 ? (cStr.indexOf(lStr) >= 0) : (cStr.indexOf('(' + lStr + ')') >= 0);
  if (lStr && lStr !== '-' && cStr && !lessonShown) {
    var lines = cStr.split('\n');
    lines[0] = lines[0] + '(' + lStr + ')';
    cStr = lines.join('\n');
  }

  if (pStr && pStr !== '-' && !/쪽$/.test(pStr)) {
    pStr = pStr + '쪽';
  }

  var subPrefix = '';
  if (/\(바\)/.test(cStr) || group.normLabel === '바생') subPrefix = '바생';
  else if (/\(슬\)/.test(cStr) || group.normLabel === '슬생') subPrefix = '슬생';
  else if (/\(즐\)/.test(cStr) || group.normLabel === '즐생') subPrefix = '즐생';

  group.rows.push({
    label: group.label,
    normLabel: group.normLabel,
    content: cStr,
    pages: pStr,
    lesson: lStr,
    note: String(note || '').trim(),
    subPrefix: subPrefix,
    used: false
  });
}

function hwpxMatchClassSlotsGrade12_(clsGrid, lessons, config) {
  var norm = function (s) { return hwpxNorm_(s); };
  var exWords = String((config && config.excludeKeywords) || '방학,휴업,휴일')
    .split(',').map(norm).filter(Boolean);
  var exRe = new RegExp('^(' + (exWords.length ? exWords.map(ttRegexEscape_).join('|') : '휴일') + ')$');

  var ccSet = { '창체': 1, '자율': 1, '동아리': 1, '진로': 1 };
  String((config && config.changcheKeywords) || '').split(',').map(norm).filter(Boolean)
    .forEach(function (w) { ccSet[w] = 1; });

  var areaSet = { '바생': 1, '슬생': 1, '즐생': 1 };
  var stdSet = { '국어': 1, '수학': 1, '바생': 1, '슬생': 1, '즐생': 1, '창체': 1, '자율': 1, '동아리': 1, '진로': 1 };

  var byClassLabel = {};
  ((config && config.specialists) || []).forEach(function (sp) {
    var cl = norm(sp.classLabel) || norm(sp.subject);
    if (cl) byClassLabel[cl] = sp;
  });

  var allItems = [];
  var directQueues = {};
  var integratedQueue = [];
  var ccCombinedQueue = [];

  (lessons || []).forEach(function (grp) {
    grp.rows.forEach(function (r) {
      var item = {
        label: r.label,
        normLabel: r.normLabel,
        content: r.content,
        pages: r.pages,
        subPrefix: r.subPrefix,
        used: false
      };
      allItems.push(item);
      if (!directQueues[grp.normLabel]) directQueues[grp.normLabel] = [];
      directQueues[grp.normLabel].push(item);

      if (!stdSet[grp.normLabel]) {
        integratedQueue.push(item);
      }
      if (/^(창체|자율|동아리|진로)$/.test(grp.normLabel)) {
        ccCombinedQueue.push(item);
      }
    });
  });

  function popFromQueue(q, pred) {
    if (!q) return null;
    for (var i = 0; i < q.length; i++) {
      if (!q[i].used && (!pred || pred(q[i]))) {
        q[i].used = true;
        return q[i];
      }
    }
    return null;
  }

  function resolveSubject(normSubj) {
    var sp = byClassLabel[normSubj];
    if (sp && norm(sp.parentSubject)) return norm(sp.parentSubject);
    var m = /^([^(]+)\(([^)]*)\)$/.exec(normSubj);
    if (!m) return normSubj;
    var tagArea = { '바': '바생', '슬': '슬생', '즐': '즐생' }[m[2]];
    if (tagArea && !directQueues[m[1]] && !areaSet[m[1]]) return tagArea;
    return m[1];
  }

  var slots = [];
  for (var p0 = 0; p0 < 5; p0++) slots.push([null, null, null, null, null]);
  var missing = {};

  for (var d = 0; d < 5; d++) {
    for (var p = 0; p < 5; p++) {
      var rawSubj = clsGrid && clsGrid[p] ? String(clsGrid[p][d] || '').trim() : '';
      var normSubj = norm(rawSubj);

      if (!normSubj || exRe.test(normSubj)) {
        slots[p][d] = { subject: '', content: '', pages: '' };
        continue;
      }

      var want = resolveSubject(normSubj);
      var picked = null;
      if (areaSet[want]) {

        picked = popFromQueue(directQueues[want]) ||
                 popFromQueue(integratedQueue, function (it) { return it.subPrefix === want; }) ||
                 popFromQueue(integratedQueue, function (it) { return !it.subPrefix; });
      } else if (want === '통합') {
        picked = popFromQueue(integratedQueue);
      } else if (ccSet[want]) {
        picked = popFromQueue(directQueues[want]) ||
                 popFromQueue(directQueues['창체']) ||
                 popFromQueue(ccCombinedQueue);
      } else {
        picked = popFromQueue(directQueues[want]);
      }

      if (picked) {
        slots[p][d] = {
          subject: picked.label,
          content: picked.content,
          pages: picked.pages
        };
      } else {
        slots[p][d] = {
          subject: rawSubj,
          content: '',
          pages: ''
        };
        missing[want] = (missing[want] || 0) + 1;
      }
    }
  }

  var leftover = {};
  allItems.forEach(function (it) {
    if (!it.used && it.content) leftover[it.normLabel] = (leftover[it.normLabel] || 0) + 1;
  });

  var warnings = [];
  var missKeys = Object.keys(missing);
  if (missKeys.length) {
    warnings.push(missKeys.map(function (k) { return k + ' ' + missing[k] + '칸'; }).join(', ') +
      '에 넣을 학습내용 줄이 없어 비워 두었습니다.');
  }
  var leftKeys = Object.keys(leftover);
  if (leftKeys.length) {
    warnings.push(leftKeys.map(function (k) { return k + ' ' + leftover[k] + '줄'; }).join(', ') +
      '은 넣을 시간표 칸이 없어 hwpx에 들어가지 않았습니다.');
  }

  return { slots: slots, warnings: clsGrid ? warnings : [] };
}

function hwpxPrepareGrade12_(tplFiles, data, config) {
  var header = hwpxFileText_(tplFiles, 'Contents/header.xml');
  var section = hwpxFileText_(tplFiles, 'Contents/section0.xml');
  var head = {
    xml: header,
    charPr: typeof hwpxCharPrMap_ === 'function' ? hwpxCharPrMap_(header) : {},
    paraPr: typeof hwpxParaPrMap_ === 'function' ? hwpxParaPrMap_(header) : {}
  };
  var doc = hxParse_(section);
  var found = hwpxFindTablesGrade12_(doc);

  hwpxFillPage2Grade12_(found.classTables, data, head, config);

  hwpxFillPage3Grade12_(found.extTables, data, head, config);

  var sec0 = hxFirst_(doc, 'hs:sec') || doc;
  hxKids_(sec0, 'hp:p').forEach(function (p) { hxStrip_(p, 'hp:linesegarray'); });

  var names = tplFiles.map(function (f) { return f.name; });
  if (names.indexOf('mimetype') < 0) names.unshift('mimetype');
  else { names.splice(names.indexOf('mimetype'), 1); names.unshift('mimetype'); }

  var pre = {};
  names.forEach(function (name) {
    if (name === 'mimetype' || name === 'Contents/section0.xml' || name === 'Preview/PrvText.txt') return;
    var bytes;
    if (name === 'Contents/header.xml') bytes = hwpxUtf8_(head.xml);
    else if (name === 'Preview/PrvImage.png') bytes = Utilities.base64Decode(HWPX_BLANK_PNG);
    else {
      for (var i = 0; i < tplFiles.length; i++) if (tplFiles[i].name === name) bytes = tplFiles[i].blob.getBytes();
    }
    pre[name] = hwpxPrecompress_(bytes, false);
  });

  return { docJson: JSON.stringify(doc), names: names, pre: pre };
}

function hwpxBuildSingleClassGrade12_(prep, data, config, cls) {
  if (Array.isArray(prep)) prep = hwpxPrepareGrade12_(prep, data, config);
  var doc = JSON.parse(prep.docJson);
  var found = hwpxFindTablesGrade12_(doc);

  var clsGrid = data.classes[cls] || null;
  var matched = hwpxMatchClassSlotsGrade12_(clsGrid, data.lessons, config);
  var slots = matched.slots;

  hwpxFillPage1Grade12_(found.main, data, config, cls, slots);

  hxStrip_(found.main, 'hp:linesegarray');

  var gradeStr = (Number(config.grade) || 2) + '학년';
  var dt = data.date;
  var preview = [
    '주간학습안내',
    '<' + dt.m1 + '월 ' + dt.d1 + '일 - ' + dt.m2 + '월 ' + dt.d2 + '일(' + dt.week + '주)><' + gradeStr + ' ' + cls + '반>'
  ].join('\r\n') + '\r\n';

  var entries = prep.names.map(function (name) {
    if (name === 'mimetype') return { name: name, bytes: hwpxUtf8_('application/hwp+zip'), store: true };
    if (name === 'Contents/section0.xml') return { name: name, bytes: hwpxUtf8_(hxSerialize_(doc)) };
    if (name === 'Preview/PrvText.txt') return { name: name, bytes: hwpxUtf8_(preview) };
    return { name: name, pre: prep.pre[name] };
  });

  return { bytes: hwpxZip_(entries), warnings: matched.warnings };
}

function hwpxFindTablesGrade12_(doc) {
  var all = hxFindAll_(doc, 'hp:tbl');
  var main = null;
  var classTables = [];
  var extTables = [];

  all.forEach(function (tbl) {
    var rows = hxKids_(tbl, 'hp:tr');
    if (!main && rows.length >= 12) {
      var hasP1 = false;
      for (var ri = 1; ri < 6 && ri < rows.length; ri++) {
        if (hwpxNorm_(hxText_(rows[ri])).indexOf('1교시') >= 0) { hasP1 = true; break; }
      }
      if (hasP1) {
        main = tbl;
        return;
      }
    }
    if (rows.length === 6) {
      var cap = hxFirst_(tbl, 'hp:caption');
      var capTxt = cap ? hwpxNorm_(hxText_(cap)) : '';
      if (/^[1-6]학년\d{1,2}반$/.test(capTxt) || /◈[1-6]학년\d{1,2}반◈/.test(capTxt)) {
        classTables.push(tbl);
      } else {
        var r0Txt = hwpxNorm_(hxText_(rows[0]));
        if (r0Txt.indexOf('월') >= 0 && r0Txt.indexOf('금') >= 0) {
          extTables.push(tbl);
        }
      }
    }
  });

  return { main: main, classTables: classTables, extTables: extTables };
}

function hwpxLocatePage1RowsGrade12_(rows) {
  var txt = rows.map(function (tr) { return hwpxNorm_(hxText_(tr)); });
  var p1 = -1, p2 = -1;
  for (var i = 0; i < txt.length; i++) {
    if (p1 < 0) {
      if (txt[i].indexOf('1교시') >= 0) p1 = i;
    } else if (txt[i].indexOf('2교시') >= 0) {
      p2 = i;
      break;
    }
  }
  if (p1 < 1) p1 = 2;
  var per = (p2 > p1) ? (p2 - p1) : 3;
  if (per > 3) per = 3;
  var after = p1 + 5 * per;
  var find = function (words, from, to, fallback) {
    for (var k = from; k <= to && k < txt.length; k++) {
      for (var w = 0; w < words.length; w++) if (txt[k].indexOf(words[w]) >= 0) return k;
    }
    return fallback;
  };
  var prep = find(['준비물'], after, after + 2, after);

  var home = -1;
  for (var h = after; h <= after + 4 && h < rows.length && home < 0; h++) {
    var firstTc = hxKids_(rows[h], 'hp:tc')[0];
    if (firstTc && hwpxIsNoticeLabel_(hwpxCellText_(firstTc))) home = h;
  }
  if (home < 0) {
    for (var h2 = after; h2 <= after + 4 && h2 < txt.length && home < 0; h2++) {
      if (h2 === prep) continue;
      if (/가정통신|알림사항|안내사항|전달사항/.test(txt[h2])) home = h2;
    }
  }
  if (home < 0) home = after + 1;
  return { dayRow: p1 - 1, p1: p1, per: per, prep: prep, home: home, sisuFrom: Math.max(prep, home) + 1 };
}

function hwpxFillPage1Grade12_(tbl, data, config, cls, slots) {
  var gradeNum = Number(config.grade) || 2;
  var rows = hxKids_(tbl, 'hp:tr');
  var dt = data.date;
  var pos = hwpxLocatePage1RowsGrade12_(rows);

  var r0Cells = hxKids_(rows[0], 'hp:tc');
  if (r0Cells[0]) {
    hwpxSetCellText_(r0Cells[0], dt.m1 + '월' + dt.d1 + '일 -' + dt.m2 + '월' + dt.d2 + '일(' + dt.week + '주)');
  }
  if (r0Cells[1]) {
    var gradeClass = gradeNum + '학년 ' + cls + '반';
    var gcRe = /[1-6]\s*학년\s*\d{1,2}\s*반/;
    var schoolName = String(config.schoolName || '').trim();
    var oldSchool = hwpxCellText_(r0Cells[1]).trim();
    var newSchool;
    if (schoolName) newSchool = schoolName + ' ' + gradeClass;
    else if (gcRe.test(oldSchool)) newSchool = oldSchool.replace(gcRe, gradeClass);
    else newSchool = gradeClass;
    hwpxSetCellText_(r0Cells[1], newSchool);
  }

  function getDayCells(tr) {
    return hxKids_(tr, 'hp:tc')
      .filter(function (tc) { return hwpxCellInfo_(tc, tbl).col >= 2; })
      .sort(function (a, b) { return hwpxCellInfo_(a, tbl).col - hwpxCellInfo_(b, tbl).col; });
  }

  if (rows[pos.dayRow]) {
    var dayCells = getDayCells(rows[pos.dayRow]);
    for (var d0 = 0; d0 < 5 && d0 < dayCells.length; d0++) {
      hwpxSetCellText_(dayCells[d0], APP_CFG.DAYS[d0] + ' (' + data.weekDates[d0].d + '일)');
    }
  }

  for (var p = 0; p < 5; p++) {
    var baseR = pos.p1 + p * pos.per;
    if (baseR + pos.per - 1 >= rows.length) break;
    var subjCells = getDayCells(rows[baseR]);
    var contCells = pos.per >= 2 ? getDayCells(rows[baseR + 1]) : [];
    var pageCells = pos.per >= 3 ? getDayCells(rows[baseR + 2]) : [];

    for (var d = 0; d < 5; d++) {
      var slot = slots[p][d] || { subject: '', content: '', pages: '' };
      if (subjCells[d]) hwpxSetCellText_(subjCells[d], slot.subject);
      if (contCells[d]) hwpxSetCellText_(contCells[d], slot.content);
      if (pageCells[d]) hwpxSetCellText_(pageCells[d], slot.pages);
    }
  }

  if (rows[pos.prep]) {
    getDayCells(rows[pos.prep]).forEach(function (tc) { hwpxSetCellText_(tc, ''); });
  }

  if (rows[pos.home] && pos.home !== pos.prep) {
    hxKids_(rows[pos.home], 'hp:tc').forEach(function (tc) {
      if (hwpxCellInfo_(tc, tbl).col >= 1) hwpxSetCellText_(tc, '');
    });
  }

  if (rows.length > pos.sisuFrom) {
    hwpxFillSisu_(rows.slice(pos.sisuFrom), tbl, data.sisu);
  }
}

function hwpxFillPage2Grade12_(classTables, data, head, config) {
  var gradeNum = Number(config.grade) || 2;
  var styledCpCache = {};
  var tightPpCache = {};

  var specMetaByKey = {};
  var specMetaByLabel = {};
  ((config && config.specialists) || []).forEach(function (sp) {
    var key = hwpxNorm_(sp.subject);
    if (key) {
      specMetaByKey[key] = {
        classLabel: String(sp.classLabel || sp.subject).trim(),
        parentSubject: hwpxNorm_(sp.parentSubject),
        color: sp.peColorMode ? '' : String(sp.color || '').trim()
      };
      var lbl = hwpxNorm_(sp.classLabel) || key;
      if (!sp.peColorMode) specMetaByLabel[lbl] = specMetaByKey[key];
    }
  });

  function calcMaxLineUnits(str) {
    var maxU = 0;
    String(str || '').split('\n').forEach(function (line) {
      var u = 0;
      for (var i = 0; i < line.length; i++) {
        var ch = line.charCodeAt(i);
        u += (ch >= 0x1100 && ch <= 0x11FF) || (ch >= 0x3000 && ch <= 0x9FFF) ||
             (ch >= 0xAC00 && ch <= 0xD7A3) || (ch >= 0xFF00 && ch <= 0xFFEF) ? 1 : 0.5;
      }
      if (u > maxU) maxU = u;
    });
    return maxU;
  }

  var blackCpCount = {};
  var anyCpCount = {};
  classTables.forEach(function (tbl) {
    var rows = hxKids_(tbl, 'hp:tr');
    for (var p = 0; p < 5 && (p + 1) < rows.length; p++) {
      var tcs = hxKids_(rows[p + 1], 'hp:tc')
        .sort(function (a, b) { return hwpxCellInfo_(a, tbl).col - hwpxCellInfo_(b, tbl).col; });
      for (var d = 0; d < 5 && (d + 1) < tcs.length; d++) {
        var run = hxFirst_(tcs[d + 1], 'hp:run');
        var cp = run ? hxAttr_(run, 'charPrIDRef') : null;
        if (!cp || !head || !head.charPr[cp]) continue;
        anyCpCount[cp] = (anyCpCount[cp] || 0) + 1;
        var col = String(head.charPr[cp].color || '').toUpperCase();
        if (!col || col === 'NONE' || col === '#000000' || col === '#000') {
          blackCpCount[cp] = (blackCpCount[cp] || 0) + 1;
        }
      }
    }
  });
  var defaultBlackCp = Object.keys(blackCpCount).sort(function (a, b) { return blackCpCount[b] - blackCpCount[a]; })[0]
    || Object.keys(anyCpCount).sort(function (a, b) { return anyCpCount[b] - anyCpCount[a]; })[0]
    || null;

  classTables.forEach(function (tbl) {
    var cap = hxFirst_(tbl, 'hp:caption');
    var capTxt = cap ? hwpxCellText_(cap) : '';
    var m = /([1-6])\s*학년\s*(\d{1,2})\s*반/.exec(capTxt);
    if (!m) return;
    var cls = m[2];
    if (cap) {
      var capTc = hxFirst_(cap, 'hp:p');
      if (capTc) {
        var run = hxFirst_(capTc, 'hp:run');
        var tNode = run ? hxFirst_(run, 'hp:t') : null;
        if (tNode) tNode.c = [hxEsc_(capTxt.replace(/[1-6]\s*학년\s*\d{1,2}\s*반/, gradeNum + '학년 ' + cls + '반'))];
      }
    }

    var clsGrid = data.classes[cls] || null;
    var clsColorGrid = (data.classColors && data.classColors[cls]) ? data.classColors[cls] : null;
    var rows = hxKids_(tbl, 'hp:tr');

    for (var p = 0; p < 5 && (p + 1) < rows.length; p++) {
      var tcs = hxKids_(rows[p + 1], 'hp:tc')
        .sort(function (a, b) { return hwpxCellInfo_(a, tbl).col - hwpxCellInfo_(b, tbl).col; });
      for (var d = 0; d < 5 && (d + 1) < tcs.length; d++) {
        var tc = tcs[d + 1];
        var txt = clsGrid && clsGrid[p] ? (clsGrid[p][d] || '') : '';
        var rawColor = clsColorGrid && clsColorGrid[p] ? (clsColorGrid[p][d] || '') : '';
        var targetColor = hwpxNormalizeHexColor_(rawColor);

        Object.keys(data.specialists || {}).forEach(function (spKey) {
          var assignedList = data.specialists[spKey][p][d] || [];
          if (assignedList.indexOf(cls) >= 0) {
            var meta = specMetaByKey[spKey];
            var mappedLabel = (meta && meta.classLabel) ? meta.classLabel : spKey;
            var normTxt = hwpxNorm_(txt);
            if (!normTxt || (meta && meta.parentSubject && normTxt === meta.parentSubject)) {
              txt = mappedLabel;
            }
            if (targetColor === '#000000' && meta && meta.color) {
              targetColor = hwpxNormalizeHexColor_(meta.color);
            }
          }
        });

        if (targetColor === '#000000' && txt) {
          var lblMeta = specMetaByLabel[hwpxNorm_(txt)];
          if (lblMeta && lblMeta.color) targetColor = hwpxNormalizeHexColor_(lblMeta.color);
        }

        if (/^[^(]+\([^)]+\)$/.test(txt)) {
          txt = txt.replace(/\s*\(([^)]+)\)$/, '\n($1)');
        }

        var lines = String(txt || '').split('\n');
        var isTwoLines = lines.length >= 2;
        var maxLineUnits = calcMaxLineUnits(txt);

        if (isTwoLines) {
          hwpxSetCellZeroVerticalMargin_(tc, tbl);
          var cellP = hxFirst_(tc, 'hp:p');
          var basePp = cellP ? hxAttr_(cellP, 'paraPrIDRef') : null;
          if (cellP && basePp && head) {
            if (!tightPpCache[basePp]) {
              tightPpCache[basePp] = hwpxAddTightParaPr_(head, basePp, 100);
            }
            if (tightPpCache[basePp]) {
              hxSetAttr_(cellP, 'paraPrIDRef', tightPpCache[basePp]);
            }
          }
        }

        var finalCp = defaultBlackCp;
        if (head && defaultBlackCp && head.charPr[defaultBlackCp]) {
          var origH = head.charPr[defaultBlackCp].height || 1000;
          var ci = typeof hwpxCellInfo_ === 'function' ? hwpxCellInfo_(tc, tbl) : null;
          var innerW = ci ? (ci.w - ci.ml - ci.mr) : 0;
          var targetH = origH;

          if (isTwoLines) {
            var maxHByWidth = innerW > 0 ? Math.floor(innerW / Math.max(2, maxLineUnits * 1.02)) : 800;
            targetH = Math.min(origH, 800, Math.max(650, Math.floor(maxHByWidth / 25) * 25));
          } else if (maxLineUnits > 2.2) {
            var fitW = innerW > 0 ? Math.floor(innerW / (maxLineUnits * 1.05)) : origH;
            var propH = Math.round(origH * (2.2 / maxLineUnits));
            var rawSingle = Math.min(origH, fitW, propH);
            targetH = Math.max(650, Math.floor(rawSingle / 25) * 25);
          }

          finalCp = hwpxGetOrCreateStyledCharPr_(head, defaultBlackCp, targetH, targetColor, styledCpCache) || defaultBlackCp;
        }

        hwpxSetCellText_(tc, txt, finalCp);
      }
    }
  });
}

function hwpxSetCellZeroVerticalMargin_(tc, tbl) {
  var ci = typeof hwpxCellInfo_ === 'function' ? hwpxCellInfo_(tc, tbl) : { ml: 141, mr: 141 };
  hxSetAttr_(tc, 'hasMargin', '1');
  var mg = hxKids_(tc, 'hp:cellMargin')[0];
  if (mg) {
    hxSetAttr_(mg, 'left', String(ci.ml));
    hxSetAttr_(mg, 'right', String(ci.mr));
    hxSetAttr_(mg, 'top', '0');
    hxSetAttr_(mg, 'bottom', '0');
  } else {
    var newMg = {
      n: 'hp:cellMargin',
      a: ' left="' + ci.ml + '" right="' + ci.mr + '" top="0" bottom="0"',
      c: [],
      s: 1
    };
    var szIdx = -1;
    for (var i = 0; i < tc.c.length; i++) {
      if (tc.c[i] && tc.c[i].n === 'hp:cellSz') { szIdx = i; break; }
    }
    if (szIdx >= 0) tc.c.splice(szIdx + 1, 0, newMg);
    else tc.c.push(newMg);
  }
}

function hwpxAddTightParaPr_(head, baseId, lineSpacingPercent) {
  var xml = head.xml;
  var re = new RegExp('<hh:paraPr\\b[^>]*\\bid="' + baseId + '"[\\s\\S]*?</hh:paraPr>');
  var m = re.exec(xml);
  if (!m) return null;

  var maxId = 0;
  var idRe = /<hh:paraPr\b[^>]*\bid="(\d+)"/g, im;
  while ((im = idRe.exec(xml))) {
    if (+im[1] > maxId) maxId = +im[1];
  }
  var newId = String(maxId + 1);

  var clone = m[0].replace(/(\sid=")\d+(")/, '$1' + newId + '$2');
  clone = clone.replace(/<hh:lineSpacing\b[^>]*>/g, function (tag) {
    if (/type="PERCENT"/i.test(tag)) {
      return tag.replace(/(\bvalue=")\d+(")/, '$1' + lineSpacingPercent + '$2');
    }
    return tag;
  });

  var endTag = '</hh:paraProperties>';
  var pos = xml.indexOf(endTag);
  if (pos < 0) return null;
  xml = xml.substring(0, pos) + clone + xml.substring(pos);
  xml = xml.replace(/(<hh:paraProperties\b[^>]*\bitemCnt=")(\d+)(")/, function (s, a, n, b) {
    return a + (+n + 1) + b;
  });
  head.xml = xml;
  return newId;
}

function hwpxResolveSpecKeyGrade12_(captionNorm, data, config) {
  var clean = String(captionNorm || '').replace(/[◈◆]/g, '');
  if (!clean) return null;
  var specs = data.specialists || {};
  if (specs[clean]) return clean;

  var byLabel = null;
  ((config && config.specialists) || []).forEach(function (sp) {
    var key = hwpxNorm_(sp.subject);
    if (!byLabel && hwpxNorm_(sp.classLabel) === clean && specs[key]) byLabel = key;
  });
  if (byLabel) return byLabel;

  var strip = function (s) { return String(s).replace(/\([^)]*\)/g, ''); };
  var cands = Object.keys(specs).filter(function (k) { return strip(k) === strip(clean); });
  return cands.length ? cands[0] : null;
}

function hwpxFillPage3Grade12_(extTables, data, head, config) {
  var gradeNum = Number(config && config.grade) || 2;
  var styledCpCache = {};

  var metaByKey = {};
  ((config && config.specialists) || []).forEach(function (sp) {
    var key = hwpxNorm_(sp.subject);
    if (key) metaByKey[key] = sp;
  });

  extTables.forEach(function (tbl) {
    var cap = hxFirst_(tbl, 'hp:caption');
    var rawTitle = cap ? hwpxNorm_(hxText_(cap)) : '';
    var key = hwpxResolveSpecKeyGrade12_(rawTitle, data, config);
    var spGrid = key ? data.specialists[key] : null;
    var spColors = (key && data.specColors) ? data.specColors[key] : null;
    var meta = key ? metaByKey[key] : null;

    var rows = hxKids_(tbl, 'hp:tr');
    for (var p = 0; p < 5 && (p + 1) < rows.length; p++) {
      var tcs = hxKids_(rows[p + 1], 'hp:tc')
        .sort(function (a, b) { return hwpxCellInfo_(a, tbl).col - hwpxCellInfo_(b, tbl).col; });
      for (var d = 0; d < 5 && (d + 1) < tcs.length; d++) {
        var tc = tcs[d + 1];
        var clsList = (spGrid && spGrid[p] && spGrid[p][d]) ? spGrid[p][d] : [];
        var val = clsList.length
          ? clsList.map(function (c) { return gradeNum + '-' + c; }).join('/')
          : '';

        var color = '#000000';
        if (clsList.length) {
          color = hwpxNormalizeHexColor_(spColors && spColors[p] ? spColors[p][d] : '');
          if (color === '#000000' && meta && meta.color && !meta.peColorMode) {
            color = hwpxNormalizeHexColor_(meta.color);
          }
        }

        var overrideCp = null;
        var run = hxFirst_(tc, 'hp:run');
        var baseCp = run ? hxAttr_(run, 'charPrIDRef') : null;
        if (baseCp && head && head.charPr[baseCp]) {
          var origH = head.charPr[baseCp].height || 1000;
          var targetH = origH;
          if (clsList.length >= 2) {
            var ci = hwpxCellInfo_(tc, tbl);
            var innerW = ci ? (ci.w - ci.ml - ci.mr) : 0;
            var halfUnits = val.length * 0.52;
            var fitH = innerW > 0 ? Math.floor(innerW / Math.max(3.5, halfUnits)) : origH;
            targetH = Math.max(600, Math.min(Math.round(origH * 0.75), fitH));
          }
          overrideCp = hwpxGetOrCreateStyledCharPr_(head, baseCp, targetH, color, styledCpCache);
        }
        hwpxSetCellText_(tc, val, overrideCp);
      }
    }
  });
}

var NEIS_CFG = {
  APP: 'weekly-guide-neis',
  API: 1,
  URL_PROP: 'NEIS_WEBAPP_URL',
  PERIODS: 6,
  CUR_CACHE_KEY: 'neis_current_week',
  CUR_CACHE_SEC: 21600,
  VER: '2026-12-06.n5'
};

function doGet(e) {
  var p = (e && e.parameter) || {};
  var hasQuery = !!(p.action || p.week || p.gid || p.sheet || p['class']);
  if (!hasQuery) return neisLandingPage_();

  var out;
  try {
    var action = String(p.action || '').toLowerCase();
    if (action === 'ping') out = neisPing_();
    else if (action === 'meta') out = neisMeta_();
    else if (action === 'current') out = neisCurrentWeek_();
    else if (!action || action === 'timetable') out = neisTimetable_(p);
    else throw new Error('알 수 없는 요청입니다: ' + p.action);
    out.ok = true;
  } catch (err) {
    out = { ok: false, error: String(err && err.message ? err.message : err) };
  }
  out.app = NEIS_CFG.APP;
  out.api = NEIS_CFG.API;
  out.ver = NEIS_CFG.VER;
  return ContentService.createTextOutput(JSON.stringify(out))
    .setMimeType(ContentService.MimeType.JSON);
}

function neisLandingPage_() {
  var title = '';
  try { title = SpreadsheetApp.getActiveSpreadsheet().getName(); } catch (e) {}
  var esc = function (s) {
    return String(s).replace(/[&<>"']/g, function (c) {
      return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
    });
  };
  var html =
    '<div style="font-family:\'Malgun Gothic\',sans-serif;max-width:560px;margin:40px auto;padding:0 16px;line-height:1.7;color:#1f2937">' +
    '<h2 style="color:#14365d;margin-bottom:6px">나이스 시간표 자동 입력시스템 연결 주소</h2>' +
    (title ? '<p style="margin:0 0 14px;color:#6b7280">연결된 시트: <b>' + esc(title) + '</b></p>' : '') +
    '<p>이 주소는 나이스 입력기가 시간표를 읽어 가는 주소입니다. 여기서는 할 일이 없습니다.</p>' +
    '<p>나이스에 로그인하면 오른쪽에 뜨는 입력기 창의 <b>[연결 주소]</b> 칸에 ' +
    '지금 이 화면의 주소(…/exec 까지)를 붙여 넣고 <b>[연결 확인]</b>을 눌러 주세요.</p>' +
    '<p style="color:#6b7280;font-size:13px">프로그램 개발자 : 교사 백천재</p></div>';
  return HtmlService.createHtmlOutput(html).setTitle('나이스 시간표 자동 입력시스템');
}

function neisState_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var installed = !!PropertiesService.getDocumentProperties().getProperty(APP_CFG.PROP_KEY);
  return { ss: ss, installed: installed, config: loadAppConfig_() };
}

function neisRequireInstalled_() {
  var st = neisState_();
  if (!st.installed) {
    throw new Error('이 시트는 아직 주간학습안내 설치 전입니다. 시트의 도구 창에서 [설정 저장 및 주간학습안내 탭 설치]를 먼저 해 주세요.');
  }
  return st;
}

function neisFileKey_(ss) {
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, ss.getId());
  var out = '';
  for (var i = 0; i < 6; i++) {
    out += ('0' + ((bytes[i] + 256) % 256).toString(16)).slice(-2);
  }
  return out;
}

function neisPing_() {
  var st = neisState_();
  var out = {
    title: st.ss.getName(),
    fileKey: neisFileKey_(st.ss),
    installed: st.installed
  };
  if (st.installed) {
    out.grade = Number(st.config.grade);
    out.semester = Number(st.config.semester);
    out.classCount = Number(st.config.classCount);
  }
  return out;
}

function neisMeta_() {
  var st = neisRequireInstalled_();
  var cfg = st.config;
  var words = function (s) {
    return String(s || '').split(',').map(function (x) { return ttNorm_(x); }).filter(Boolean);
  };
  return {
    title: st.ss.getName(),
    fileKey: neisFileKey_(st.ss),
    installed: true,
    grade: Number(cfg.grade),
    semester: Number(cfg.semester),
    classCount: Number(cfg.classCount),
    schoolName: String(cfg.schoolName || ''),
    periods: NEIS_CFG.PERIODS,
    weeks: neisWeekList_(st.ss, cfg),
    curriculum: (cfg.curriculum || []).map(function (c) { return ttNorm_(c.subject); }),
    specialists: (cfg.specialists || []).map(function (sp) {
      var sn = ttNorm_(sp.subject);
      return {
        subject: sn,
        classLabel: ttNorm_(sp.classLabel) || sn,
        parentSubject: ttNorm_(sp.parentSubject),
        placeOnly: !!sp.peColorMode,
        homeroom: !!sp.homeroomNeis
      };
    }),
    changcheWords: words(cfg.changcheKeywords),
    excludeWords: words(cfg.excludeKeywords)
  };
}

function neisCurrentWeek_() {
  var targetMon = neisTargetMonday_();
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  var hit = neisCachedCurrentWeek_(ss, targetMon);
  if (hit) return hit;

  var st = neisRequireInstalled_();
  var weeks = neisWeekList_(st.ss, st.config);
  var matched = weeks.filter(function (w) { return w.mon === targetMon; })[0] || null;
  var out = {
    targetMon: targetMon,
    gid: matched ? matched.gid : null,
    sheetName: matched ? matched.sheetName : null
  };
  if (matched) {
    try {
      CacheService.getScriptCache().put(NEIS_CFG.CUR_CACHE_KEY, JSON.stringify(out), NEIS_CFG.CUR_CACHE_SEC);
    } catch (e) {}
  }
  return out;
}

function neisTargetMonday_() {

  var parts = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-M-d-u').split('-');
  var y = Number(parts[0]), m = Number(parts[1]), d = Number(parts[2]), u = Number(parts[3]);

  var diff = (u === 6) ? 2 : (u === 7 ? 1 : 1 - u);
  return neisIso_(new Date(y, m - 1, d + diff, 12, 0, 0));
}

function neisCachedCurrentWeek_(ss, targetMon) {
  var raw = null;
  try { raw = CacheService.getScriptCache().get(NEIS_CFG.CUR_CACHE_KEY); } catch (e) { return null; }
  if (!raw) return null;
  var c;
  try { c = JSON.parse(raw); } catch (e) { return null; }
  if (!c || c.targetMon !== targetMon || c.gid == null) return null;
  var sh = null;
  try { sh = ss.getSheetById(Number(c.gid)); } catch (e) { sh = null; }
  if (!sh || sh.getName() !== c.sheetName || sh.isSheetHidden()) return null;
  return { targetMon: c.targetMon, gid: c.gid, sheetName: c.sheetName, cached: true };
}

function neisForgetCurrentWeek_() {
  try { CacheService.getScriptCache().remove(NEIS_CFG.CUR_CACHE_KEY); } catch (e) {}
}

function neisTimetable_(p) {
  var st = neisRequireInstalled_();
  var cfg = st.config;
  var weeks = neisWeekList_(st.ss, cfg);
  var target = null;

  if (p.gid) {
    target = weeks.filter(function (w) { return String(w.gid) === String(p.gid); })[0] || null;
    if (!target) throw new Error('그 주차 탭을 찾지 못했습니다. 입력기에서 [새로고침]을 눌러 주차 목록을 다시 받아 주세요.');
  } else if (p.sheet) {
    target = weeks.filter(function (w) { return w.sheetName === String(p.sheet); })[0] || null;
    if (!target) throw new Error('"' + p.sheet + '" 탭을 찾지 못했습니다.');
  } else {
    var wk = parseInt(p.week, 10);
    if (!(wk >= 1)) throw new Error('주차가 올바르지 않습니다.');
    var same = weeks.filter(function (w) { return w.week === wk; });

    target = neisPickWeekTab_(same, wk, cfg);
    if (!target) throw new Error(wk + '주차 탭이 아직 없습니다. 시트에서 [다음주 추가]로 먼저 만들어 주세요.');
  }

  var sh = st.ss.getSheetByName(target.sheetName);
  var hr = sh ? ttHeaderRow_(sh) : -1;
  if (hr < 0) throw new Error('"' + target.sheetName + '" 탭에서 주간학습안내 표를 찾지 못했습니다.');
  var layout = ttScanLayout_(sh, hr, cfg);
  if (!layout.classes.length) throw new Error('"' + target.sheetName + '" 탭에서 학급시간표를 찾지 못했습니다.');
  var ctx = neisBuildResolveCtx_(cfg);

  var b35 = ttReadB35_(sh, hr);
  var offByCls = {};
  ttFindOffPeriodEntries_(layout, b35.digits, cfg).forEach(function (o) {
    (offByCls[o.cls] = offByCls[o.cls] || []).push({ day: o.d, period: o.period, text: o.text });
  });

  var out = {
    week: target.week,
    sheetName: target.sheetName,
    gid: target.gid,
    mon: target.mon,
    periods: b35.digits,
    b35: { raw: b35.raw, ok: !!b35.digits }
  };

  var clsParam = String(p['class'] == null ? '' : p['class']).trim().toLowerCase();
  var headSource;

  if (clsParam === 'all') {
    out.cls = 'all';
    out.classes = {};
    out.missing = [];
    var count = Number(cfg.classCount) || layout.classes.length;
    for (var c = 1; c <= count; c++) {
      var one = neisReadClassBlock_(layout, String(c), ctx);
      if (one) out.classes[String(c)] = { grid: one.grid, info: one.info, judge: one.judge, off: offByCls[String(c)] || [] };
      else out.missing.push(String(c));
      if (one && !headSource) headSource = one;
    }
    if (!headSource) throw new Error('"' + target.sheetName + '" 탭에서 학급시간표를 찾지 못했습니다.');
  } else {
    var cls = parseInt(clsParam, 10);
    if (!(cls >= 1 && cls <= 15)) throw new Error('반 번호가 올바르지 않습니다.');
    var blk = neisReadClassBlock_(layout, String(cls), ctx);
    if (!blk) throw new Error('"' + target.sheetName + '" 탭에서 ' + cls + '반 시간표를 찾지 못했습니다.');
    out.cls = cls;
    out.grid = blk.grid;
    out.info = blk.info;
    out.judge = blk.judge;
    out.off = offByCls[String(cls)] || [];
    headSource = blk;
  }

  var headCheck = neisCompareHeads_(headSource.heads, target.dates);
  out.matchedBy = headCheck.mismatch ? 'title' : 'dates';
  if (headCheck.mismatch) {
    out.warn = '탭 이름의 날짜와 시간표 머리글의 날짜가 다릅니다. 시트를 확인해 주세요.';
  }
  out.days = APP_CFG.DAYS.map(function (d, i) {
    var parts = target.dates[i].split('-');
    return {
      day: d,
      date: Number(parts[1]) + '/' + Number(parts[2]),
      iso: target.dates[i],
      head: headSource.heads[i]
    };
  });
  return out;
}

function neisPickWeekTab_(same, wk, cfg) {
  if (!same || !same.length) return null;
  var firstMon = ttFirstWeekMonday_(cfg);
  if (!firstMon) return same[same.length - 1];
  var start = Number(cfg.startWeek) || 1;
  var expMon = new Date(firstMon.getFullYear(), firstMon.getMonth(), firstMon.getDate() + 7 * (wk - start), 12, 0, 0);
  var dist = function (w) {
    var q = String(w.mon).split('-');
    return Math.abs(new Date(Number(q[0]), Number(q[1]) - 1, Number(q[2]), 12, 0, 0) - expMon);
  };
  var best = same.slice().sort(function (a, b) { return dist(a) - dist(b); })[0];
  return dist(best) <= 70 * 86400000 ? best : null;
}

function neisWeekList_(ss, config) {
  var list = [];
  ss.getSheets().forEach(function (sh) {
    if (sh.isSheetHidden()) return;
    var nm = sh.getName();
    if (nm.charAt(0) === '_') return;
    var m = /^\s*(\d+)\s*주/.exec(nm);
    if (!m) return;
    var dates = neisWeekDates_(sh, nm, config);
    if (!dates) return;
    list.push({
      week: Number(m[1]),
      sheetName: nm,
      gid: sh.getSheetId(),
      mon: dates[0],
      dates: dates
    });
  });
  list.sort(function (a, b) {
    if (a.mon !== b.mon) return a.mon < b.mon ? -1 : 1;
    return a.week - b.week;
  });
  return list;
}

function neisWeekDates_(sh, name, config) {
  var md = null;
  var pw = hwpxParseWeek_(name);
  if (pw) md = { m: pw.m1, d: pw.d1 };
  if (!md) md = neisFirstHeadDate_(sh, config);
  if (!md) return null;

  var mon = neisMondayOf_(md.m, md.d, config);
  var out = [];
  for (var i = 0; i < 5; i++) {
    out.push(neisIso_(new Date(mon.getFullYear(), mon.getMonth(), mon.getDate() + i, 12, 0, 0)));
  }
  return out;
}

function neisFirstHeadDate_(sh, config) {
  var hr = ttHeaderRow_(sh);
  if (hr < 0) return null;
  var layout = ttScanLayout_(sh, hr, config);
  if (!layout.classes.length) return null;
  var cb = layout.classes[0];
  var m = /(\d{1,2})\s*\/\s*(\d{1,2})/.exec(ttGetLayoutVal_(layout, cb.row, cb.col + 1));
  return m ? { m: Number(m[1]), d: Number(m[2]) } : null;
}

function neisMondayOf_(month, day, config) {
  var base = ttYearForMonth_(config, month);
  var years = [base, base + 1, base - 1];
  var pick = null;
  for (var i = 0; i < years.length && !pick; i++) {
    var dt = new Date(years[i], month - 1, day, 12, 0, 0);
    if (dt.getMonth() !== month - 1) continue;
    var dow = dt.getDay();
    if (dow >= 1 && dow <= 5) pick = dt;
  }
  if (!pick) pick = new Date(base, month - 1, day, 12, 0, 0);
  var back = (pick.getDay() + 6) % 7;
  return new Date(pick.getFullYear(), pick.getMonth(), pick.getDate() - back, 12, 0, 0);
}

function neisIso_(dt) {
  var two = function (n) { return (n < 10 ? '0' : '') + n; };
  return dt.getFullYear() + '-' + two(dt.getMonth() + 1) + '-' + two(dt.getDate());
}

function neisCompareHeads_(heads, dates) {
  var match = 0, mismatch = 0;
  (heads || []).forEach(function (h, i) {
    var m = /(\d{1,2})\s*\/\s*(\d{1,2})/.exec(String(h || ''));
    if (!m || !dates[i]) return;
    var parts = dates[i].split('-');
    if (Number(m[1]) === Number(parts[1]) && Number(m[2]) === Number(parts[2])) match++;
    else mismatch++;
  });
  return { match: match, mismatch: mismatch };
}

function neisReadClassBlock_(layout, cls, ctx) {
  var cb = layout.classesByNum[String(cls)];
  if (!cb) return null;
  var tidy = function (s) { return String(s == null ? '' : s).replace(/\s+/g, ' ').trim(); };

  var heads = [];
  for (var d0 = 0; d0 < 5; d0++) heads.push(tidy(ttGetLayoutVal_(layout, cb.row, cb.col + 1 + d0)));

  var grid = [], info = [];
  for (var p = 0; p < NEIS_CFG.PERIODS; p++) {
    var gRow = [], iRow = [];
    for (var d = 0; d < 5; d++) {
      var text = tidy(ttGetLayoutVal_(layout, cb.row + 1 + p, cb.col + 1 + d));
      gRow.push(ttStripCoverTag_(text));
      iRow.push(neisResolveCell_(text, ctx));
    }
    grid.push(gRow);
    info.push(iRow);
  }
  var jText = tidy(ttGetLayoutVal_(layout, cb.row + 7, cb.col));
  var judge = { ok: jText === '일치', text: jText, reason: tidy(ttGetLayoutVal_(layout, cb.row + 7, cb.col + 1)) };
  return { heads: heads, grid: grid, info: info, judge: judge };
}

function neisBuildResolveCtx_(config) {
  var words = function (s) {
    return String(s || '').split(',').map(function (x) { return ttNorm_(x); }).filter(Boolean);
  };
  var cur = {};
  (config.curriculum || []).forEach(function (c) {
    var sn = ttNorm_(c.subject);
    if (sn) cur[sn] = true;
  });
  var byLabel = {};
  var labels = [];
  (config.specialists || []).forEach(function (sp) {
    var sn = ttNorm_(sp.subject);
    var cl = ttNorm_(sp.classLabel) || sn;
    if (cl && !byLabel[cl]) { byLabel[cl] = sp; labels.push(cl); }
  });
  var cc = {};
  words(config.changcheKeywords || '자율,동아리,진로,창체').forEach(function (w) { cc[w] = true; });
  var ex = {};
  words(config.excludeKeywords || '방학,휴업,휴일').forEach(function (w) { ex[w] = true; });
  return { cur: cur, byLabel: byLabel, labels: labels, cc: cc, ex: ex };
}

function neisFindSpecialist_(norm, ctx) {
  if (ctx.byLabel[norm]) return ctx.byLabel[norm];
  var m = /^([^(]+)\(([^)]+)\)$/.exec(norm);
  if (!m) return null;
  for (var i = 0; i < ctx.labels.length; i++) {
    var lm = /^([^(]+)\(([^)]+)\)$/.exec(ctx.labels[i]);
    if (!lm || lm[1] !== m[1]) continue;
    var sp = ctx.byLabel[ctx.labels[i]];
    if (m[2] === ttNorm_(sp.subject)) return sp;
  }
  return null;
}

function neisResolveCell_(raw, ctx) {
  var whole = ttNorm_(raw);
  if (!whole) return { kind: 'empty' };

  var norm = ttNormalizeSubject_(whole);
  var coverM = whole !== norm ? /\((\d{1,2})반?\)$/.exec(whole) : null;
  var res = neisResolveCellBase_(norm, ctx);
  if (coverM && res.kind !== 'empty' && res.kind !== 'skip') res.cover = coverM[1];
  return res;
}

function neisResolveCellBase_(norm, ctx) {
  if (!norm) return { kind: 'empty' };

  var sp = neisFindSpecialist_(norm, ctx);
  var spec = sp ? ttNorm_(sp.subject) : '';
  var cln = norm.replace(/\([^)]*\)/g, '');

  if (!cln) return { kind: 'unknown', subject: '', spec: spec };
  if (ctx.ex[cln]) return { kind: 'skip' };

  var ccArea = function () {
    return /동아리/.test(norm) ? '동아리' : (/진로/.test(norm) ? '진로' : '자율');
  };
  if (ctx.cc[cln]) return { kind: 'changche', subject: '창체', area: ccArea(), word: cln, spec: spec };

  var subject = '';
  var parent = sp ? ttNorm_(sp.parentSubject) : '';
  if (parent) {
    subject = parent;
  } else if (ctx.cur[cln]) {
    subject = cln;
  } else if (sp) {
    subject = ttNorm_(sp.subject);
  } else {
    var m = /^([^(]+)\(([^)]*)\)$/.exec(norm);
    var tagArea = m ? ({ '바': '바생', '슬': '슬생', '즐': '즐생' })[m[2]] : '';
    if (tagArea && ctx.cur[tagArea]) subject = tagArea;
  }

  if (subject === '창체') return { kind: 'changche', subject: '창체', area: ccArea(), word: cln, spec: spec };
  if (!subject) return { kind: 'unknown', subject: cln, spec: spec };
  return { kind: 'subject', subject: subject, spec: spec };
}

function neisGetLinkInfo() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var props = PropertiesService.getDocumentProperties();
  var config = loadAppConfig_();
  return {
    url: props.getProperty(NEIS_CFG.URL_PROP) || '',
    fileKey: neisFileKey_(ss),
    installed: !!props.getProperty(APP_CFG.PROP_KEY),
    grade: Number(config.grade) || 0,
    title: ss.getName(),
    app: NEIS_CFG.APP,
    codeVer: NEIS_CFG.VER
  };
}

function neisCheckDeployed() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var url = PropertiesService.getDocumentProperties().getProperty(NEIS_CFG.URL_PROP) || '';
  var res = { checked: false, reachable: false, deployedVer: '', codeVer: NEIS_CFG.VER, upToDate: false, sameFile: false, message: '' };
  if (!url) { res.message = '저장된 웹앱 주소가 없습니다.'; return res; }
  res.checked = true;
  var body = null;
  try {
    var r = UrlFetchApp.fetch(url + '?action=ping', { muteHttpExceptions: true, followRedirects: true });
    if (r.getResponseCode() === 200) body = JSON.parse(r.getContentText());
  } catch (e) { body = null; }
  if (!body || body.app !== NEIS_CFG.APP) {
    res.message = '웹앱에 연결하지 못했습니다. 주소가 맞는지, 배포의 액세스 권한이 "모든 사용자"인지 확인해 주세요.';
    return res;
  }
  res.reachable = true;
  res.deployedVer = String(body.ver || '');
  res.sameFile = body.fileKey === neisFileKey_(ss);
  res.upToDate = res.deployedVer === NEIS_CFG.VER;
  if (!res.sameFile) {
    res.message = '이 주소는 다른 시트의 웹앱입니다. 이 시트에서 배포한 웹앱 주소를 저장해 주세요.';
  } else if (!res.upToDate) {
    res.message = '웹앱이 예전 코드입니다' + (res.deployedVer ? ' (' + res.deployedVer + ')' : '') +
      '. [배포] → [배포 관리] → 연필 → 버전 "새 버전" → [배포]를 해 주세요. (주소는 그대로)';
  } else {
    res.message = '웹앱이 최신 코드입니다 (' + NEIS_CFG.VER + ').';
  }
  return res;
}

function neisNormalizeUrl_(url) {
  var u = String(url || '').trim().replace(/[?#].*$/, '').replace(/\/+$/, '');
  if (!u) throw new Error('웹앱 주소를 붙여 넣어 주세요.');
  if (/\/dev$/.test(u)) {
    throw new Error('/dev 로 끝나는 주소는 시험용이라 다른 선생님은 쓸 수 없습니다.\n[배포] → [새 배포]로 만든 /exec 로 끝나는 주소를 붙여 넣어 주세요.');
  }
  if (!/^https:\/\/script\.google\.com\/(?:a\/macros\/[^\/]+|macros)\/s\/[A-Za-z0-9_-]+\/exec$/.test(u)) {
    throw new Error('웹앱 주소 모양이 아닙니다.\nhttps://script.google.com/macros/s/…/exec 처럼 생긴 주소를 붙여 넣어 주세요.');
  }
  return u;
}

function neisSaveLink(url) {
  var u = neisNormalizeUrl_(url);
  PropertiesService.getDocumentProperties().setProperty(NEIS_CFG.URL_PROP, u);
  return neisGetLinkInfo();
}

function neisClearLink() {
  PropertiesService.getDocumentProperties().deleteProperty(NEIS_CFG.URL_PROP);
  return neisGetLinkInfo();
}

var G12_BUNDLED_VER = '2026-12-06.g12-16';
var NEIS_BUNDLED_VER = '2026-12-06.n5';
