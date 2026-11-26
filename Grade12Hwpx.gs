/**
 * ============================================================================
 *  1~2학년 전용 주간학습안내 HWPX 일괄 생성기 (저학년_hwpx.gs)
 *  - 1면: 학급별 실제 시간표(월~금 × 1~5교시) 순서대로 A~E열 진도(물건 2-2 등) 자동 매칭
 *  - 2면: 1~N반 학급별 시간표 (외부강사 수업 겹침 시 줄바꿈 병기)
 *  - 3면: 외부강사(전담) 시간표 자동 기입
 *  - 전체 학급(1반~N반) .hwpx 파일을 하나의 .zip 파일로 묶어 일괄 다운로드
 *  - (2026-11-17) 국어(도)·체육(즐) 등 외부강사·전담 시간에도 교과 진도 연결, 맞는 줄이 없으면 비우고 알림,
 *    전담 이름이 괄호만 다를 때 섞이던 문제 해결, 3면 전담표 글자색 반영
 *  ※ 색·글자모양 공용 함수(hwpxNormalizeHexColor_, hwpxGetOrCreateStyledCharPr_ 등)는 Code.gs에 있습니다.
 * ============================================================================
 */

var G12_HWPX_VER = '2026-11-17.g12-7';

/** 1~2학년 HWPX 양식 유효성 검사 */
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

/** 1~2학년 전체 반 HWPX 생성 후 단일 ZIP으로 압축·캐시 반환 */
function hwpxGetOrBuildGrade12Zip_(ss, sheet, tpl, config) {
  var data = hwpxReadWeekGrade12_(sheet, config);
  var gradeNum = Number(config.grade) || 2;
  var classCount = Number(config.classCount) || 7;
  var hash = hwpxMd5_(JSON.stringify([G12_HWPX_VER, tpl.hash, sheet.getName(), gradeNum, classCount, hwpxConfigSig_(config), data]));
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

    var zipEntries = [];
    var allNotes = [];
    var missingClasses = [];
    var warnGroups = {};   // 같은 알림 문구끼리 반 번호를 모음
    var warnOrder = [];

    for (var c = 1; c <= classCount; c++) {
      var clsStr = String(c);
      if (!data.classes[clsStr]) missingClasses.push(gradeNum + '-' + clsStr);

      var built = hwpxBuildSingleClassGrade12_(tpl.files, data, config, clsStr);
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

/** 시트에서 1~2학년 데이터(날짜, A~E열 진도표, 시수계, 학급 시간표·글자색, 전담/외부강사 시간표) 읽기 */
function hwpxReadWeekGrade12_(sheet, config) {
  var hr = ttHeaderRow_(sheet);
  var off = hr - 2;
  var maxR = Math.min(85 + off, sheet.getMaxRows());
  var maxC = Math.min(45, sheet.getMaxColumns());
  var v = sheet.getRange(1, 1, maxR, maxC).getDisplayValues();
  var cell = function (r, c) { return (v[r - 1] && v[r - 1][c - 1] != null) ? String(v[r - 1][c - 1]) : ''; };

  // 1) 주차 및 월~금 5일 날짜 계산
  var date = hwpxParseWeek_(cell(1 + off, 7)) || hwpxParseWeek_(sheet.getName());
  if (!date) throw new Error('제목 칸이나 탭 이름에서 날짜(예: 11.16 ~ 11.20, 14주)를 찾지 못했습니다.');

  var baseYear = ttYearForMonth_(config, date.m1);
  var monDt = new Date(baseYear, date.m1 - 1, date.d1, 12, 0, 0);
  var weekDates = [];
  for (var i = 0; i < 5; i++) {
    var dObj = new Date(monDt.getFullYear(), monDt.getMonth(), monDt.getDate() + i, 12, 0, 0);
    weekDates.push({ m: dObj.getMonth() + 1, d: dObj.getDate() });
  }

  // 2) 좌측 A~E열 학습 내용 읽기 (A열에 '물건 2-2' 등 주제/과목명 입력)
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

  // 3) 시수계 읽기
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

  // 4) 학급별 시간표(1~5교시) & 글자색 & 전담/외부강사 시간표(1~5교시) 읽기
  var layout = ttScanLayout_(sheet, hr, config);
  var classes = {};
  var classColors = {};
  layout.classes.forEach(function (cb) {
    var rng = sheet.getRange(cb.row + 1, cb.col + 1, 5, 5);
    var vals = rng.getDisplayValues();
    var fCols = hwpxFontHexGrid_(rng);
    var grid = [];
    var cGrid = [];
    for (var p = 0; p < 5; p++) {
      var line = [];
      var cLine = [];
      for (var d = 0; d < 5; d++) {
        line.push(String(vals[p][d] || '').replace(/\r/g, '').trim());
        cLine.push(String(fCols[p][d] || '').trim());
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
    // 동아리(방)·동아리(우), 체육·체육(전)처럼 괄호만 다른 전담이 섞이지 않도록 이름 전체로 구분
    var key = hwpxNorm_(sb.subj);
    if (!specialists[key]) {
      specialists[key] = [];
      specColors[key] = [];
      for (var p2 = 0; p2 < 5; p2++) {
        specialists[key].push([[], [], [], [], []]);
        specColors[key].push(['', '', '', '', '']);
      }
    }
    var sRng = sheet.getRange(sb.row + 1, sb.col + 1, 5, 5);
    var sVals = sRng.getDisplayValues();
    var sHex = hwpxFontHexGrid_(sRng);
    for (var p3 = 0; p3 < 5; p3++) {
      for (var d3 = 0; d3 < 5; d3++) {
        var raw = String(sVals[p3][d3] || '').trim();
        if (!raw) continue;
        if (!specColors[key][p3][d3] || specColors[key][p3][d3] === '#000000') specColors[key][p3][d3] = sHex[p3][d3];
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
    specialists: specialists,
    specColors: specColors
  };
}

function hwpxPushLessonGrade12_(group, content, pages, lesson, note) {
  var cStr = String(content || '').replace(/\r/g, '').trim();
  var pStr = String(pages || '').trim();
  var lStr = String(lesson || '').trim();
  if (!cStr && !pStr && !lStr) return;

  // D열(차시)이 B열 첫 줄에 아직 없으면 괄호로 병기 (예: 6. 매체를 경험해요(1/14))
  // (차시가 '1'처럼 짧으면 내용에 숫자 1이 있다는 이유만으로 생략되지 않도록 괄호까지 붙여 확인)
  var lessonShown = lStr.indexOf('/') >= 0 ? (cStr.indexOf(lStr) >= 0) : (cStr.indexOf('(' + lStr + ')') >= 0);
  if (lStr && lStr !== '-' && cStr && !lessonShown) {
    var lines = cStr.split('\n');
    lines[0] = lines[0] + '(' + lStr + ')';
    cStr = lines.join('\n');
  }

  // C열(쪽수) 뒤에 '쪽' 단위 자동 부여
  if (pStr && pStr !== '-' && !/쪽$/.test(pStr)) {
    pStr = pStr + '쪽';
  }

  // 통합교과 세부 영역 태그((바), (슬), (즐)) 판별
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

/**
 * 특정 반(cls)의 1~5교시 × 월~금 시간표에 맞춰 A~E열 진도를 순서대로 매칭
 *  - 한 줄 = 1차시. 월요일 1교시부터 금요일 5교시까지 차례로 그 과목의 다음 줄을 꺼내 씀
 *  - 국어(도)·체육(즐) 같은 외부강사·전담 시간은 괄호를 뗀 교과(또는 설정의 합산교과) 진도를 넣음
 *  - 맞는 줄이 없으면 다른 영역 내용을 끌어오지 않고 비워 둔 뒤 알림(warnings)으로 돌려줌
 */
function hwpxMatchClassSlotsGrade12_(clsGrid, lessons, config) {
  var norm = function (s) { return hwpxNorm_(s); };
  var exWords = String((config && config.excludeKeywords) || '방학,휴업,휴일')
    .split(',').map(norm).filter(Boolean);
  var exRe = new RegExp('^(' + (exWords.length ? exWords.join('|') : '휴일') + ')$');

  var ccSet = { '창체': 1, '자율': 1, '동아리': 1, '진로': 1 };
  String((config && config.changcheKeywords) || '').split(',').map(norm).filter(Boolean)
    .forEach(function (w) { ccSet[w] = 1; });

  var areaSet = { '바생': 1, '슬생': 1, '즐생': 1 };
  var stdSet = { '국어': 1, '수학': 1, '바생': 1, '슬생': 1, '즐생': 1, '창체': 1, '자율': 1, '동아리': 1, '진로': 1 };

  // 학급표명(예: 국어(도), 체육(즐)) → 설정의 전담 정보
  var byClassLabel = {};
  ((config && config.specialists) || []).forEach(function (sp) {
    var cl = norm(sp.classLabel) || norm(sp.subject);
    if (cl) byClassLabel[cl] = sp;
  });

  // 깊은 복사된 소비용 아이템 목록 구성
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

  // 시간표 칸에 적힌 이름 → 진도를 꺼낼 교과 이름
  function resolveSubject(normSubj) {
    var sp = byClassLabel[normSubj];
    if (sp && norm(sp.parentSubject)) return norm(sp.parentSubject);
    var m = /^([^(]+)\(([^)]*)\)$/.exec(normSubj);
    if (!m) return normSubj;
    var tagArea = { '바': '바생', '슬': '슬생', '즐': '즐생' }[m[2]];
    if (tagArea && !directQueues[m[1]] && !areaSet[m[1]]) return tagArea;
    return m[1];
  }

  // slots[p][d] (p: 0..4, d: 0..4)
  var slots = [];
  for (var p0 = 0; p0 < 5; p0++) slots.push([null, null, null, null, null]);
  var missing = {};

  // 월요일 1~5교시 -> 화요일 1~5교시 -> ... -> 금요일 1~5교시 순으로 차시 배정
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
        // 1순위: A열이 바생/슬생/즐생인 줄 → 2순위: 주제(물건 2-2 등) 줄 중 (바)/(슬)/(즐) 표시가 같은 줄
        // → 3순위: 영역 표시가 없는 주제 줄. 다른 영역 표시가 붙은 줄은 끌어오지 않음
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
          subject: picked.label, // A열에 적은 '물건 2-2', '국 어' 등이 그대로 출력됨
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

  // 시간표 칸보다 학습내용 줄이 많아 들어가지 못한 줄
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

/** 개별 학급(cls) 1개 분량의 완성된 .hwpx 바이트 생성 */
function hwpxBuildSingleClassGrade12_(tplFiles, data, config, cls) {
  var header = hwpxFileText_(tplFiles, 'Contents/header.xml');
  var section = hwpxFileText_(tplFiles, 'Contents/section0.xml');
  var head = {
    xml: header,
    charPr: typeof hwpxCharPrMap_ === 'function' ? hwpxCharPrMap_(header) : {},
    paraPr: typeof hwpxParaPrMap_ === 'function' ? hwpxParaPrMap_(header) : {}
  };
  var doc = hxParse_(section);
  var found = hwpxFindTablesGrade12_(doc);

  var clsGrid = data.classes[cls] || null;
  var matched = hwpxMatchClassSlotsGrade12_(clsGrid, data.lessons, config);
  var slots = matched.slots;

  // 1) 1면: 학급별 진도표 + 날짜 + 학교학반 + 준비물/가정통신 비우기 + 시수계
  hwpxFillPage1Grade12_(found.main, data, config, cls, slots);

  // 2) 2면: 전체 반 시간표 (1~5교시, 국어(도) 2줄 분할 및 여백 0 최적화)
  hwpxFillPage2Grade12_(found.classTables, data, head, config);

  // 3) 3면: 외부강사(전담) 시간표 (복수 학급 배정 시 2-1/2-2 한 줄 자동 축소)
  hwpxFillPage3Grade12_(found.extTables, data, head, config);

  // 줄 배치 캐시 제거 (한글에서 줄 간격·높이 자동 맞춤)
  var sec = hxFirst_(doc, 'hs:sec') || doc;
  hxKids_(sec, 'hp:p').forEach(function (p) { hxStrip_(p, 'hp:linesegarray'); });
  hxStrip_(found.main, 'hp:linesegarray');
  found.classTables.forEach(function (tbl) { hxStrip_(tbl, 'hp:linesegarray'); });
  found.extTables.forEach(function (tbl) { hxStrip_(tbl, 'hp:linesegarray'); });

  var entries = [];
  var names = tplFiles.map(function (f) { return f.name; });
  if (names.indexOf('mimetype') < 0) names.unshift('mimetype');
  else { names.splice(names.indexOf('mimetype'), 1); names.unshift('mimetype'); }

  var gradeStr = (Number(config.grade) || 2) + '학년';
  var dt = data.date;
  var preview = [
    '주간학습안내',
    '<' + dt.m1 + '월 ' + dt.d1 + '일 - ' + dt.m2 + '월 ' + dt.d2 + '일(' + dt.week + '주)><' + gradeStr + ' ' + cls + '반>'
  ].join('\r\n') + '\r\n';

  names.forEach(function (name) {
    var bytes;
    if (name === 'mimetype') bytes = hwpxUtf8_('application/hwp+zip');
    else if (name === 'Contents/section0.xml') bytes = hwpxUtf8_(hxSerialize_(doc));
    else if (name === 'Contents/header.xml') bytes = hwpxUtf8_(head.xml);
    else if (name === 'Preview/PrvText.txt') bytes = hwpxUtf8_(preview);
    else if (name === 'Preview/PrvImage.png') bytes = Utilities.base64Decode(HWPX_BLANK_PNG);
    else {
      for (var i = 0; i < tplFiles.length; i++) if (tplFiles[i].name === name) bytes = tplFiles[i].blob.getBytes();
    }
    entries.push({ name: name, bytes: bytes, store: name === 'mimetype' });
  });

  return { bytes: hwpxZip_(entries), warnings: matched.warnings };
}

/** 1~2학년 양식 XML에서 1면 메인 표, 2면 학급 시간표들, 3면 외부강사 표들을 분류 */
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

/** 1면 표에서 요일 줄·교시 줄·준비물 줄·가정통신 줄의 위치를 글자로 찾음 (못 찾으면 기본 위치 사용) */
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
  var per = (p2 > p1) ? (p2 - p1) : 3;   // 교시 하나가 차지하는 줄 수 (과목/학습내용/쪽수 = 3줄)
  if (per > 3) per = 3;
  var after = p1 + 5 * per;
  var find = function (word, from, to, fallback) {
    for (var k = from; k <= to && k < txt.length; k++) {
      if (txt[k].indexOf(word) >= 0) return k;
    }
    return fallback;
  };
  var prep = find('준비물', after, after + 2, after);
  var home = find('가정통신', after, after + 4, after + 1);
  return { dayRow: p1 - 1, p1: p1, per: per, prep: prep, home: home, sisuFrom: Math.max(prep, home) + 1 };
}

/** 1면 메인 표 채우기 */
function hwpxFillPage1Grade12_(tbl, data, config, cls, slots) {
  var gradeNum = Number(config.grade) || 2;
  var rows = hxKids_(tbl, 'hp:tr');
  var dt = data.date;
  var pos = hwpxLocatePage1RowsGrade12_(rows);

  // 첫 줄: 기간 및 학교·학반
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
    if (schoolName) newSchool = schoolName + ' ' + gradeClass;            // 설정에 적은 학교 이름 우선
    else if (gcRe.test(oldSchool)) newSchool = oldSchool.replace(gcRe, gradeClass); // 양식에 적힌 학교 이름 유지
    else newSchool = gradeClass;
    hwpxSetCellText_(r0Cells[1], newSchool);
  }

  function getDayCells(tr) {
    return hxKids_(tr, 'hp:tc')
      .filter(function (tc) { return hwpxCellInfo_(tc, tbl).col >= 2; })
      .sort(function (a, b) { return hwpxCellInfo_(a, tbl).col - hwpxCellInfo_(b, tbl).col; });
  }

  // 요일 줄: 월 (16일) ~ 금 (20일)
  if (rows[pos.dayRow]) {
    var dayCells = getDayCells(rows[pos.dayRow]);
    for (var d0 = 0; d0 < 5 && d0 < dayCells.length; d0++) {
      hwpxSetCellText_(dayCells[d0], APP_CFG.DAYS[d0] + ' (' + data.weekDates[d0].d + '일)');
    }
  }

  // 1~5교시 (교시마다 과목 줄 / 학습내용 줄 / 쪽수 줄)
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

  // 준비물 칸 비우기
  if (rows[pos.prep]) {
    getDayCells(rows[pos.prep]).forEach(function (tc) { hwpxSetCellText_(tc, ''); });
  }

  // 가정통신 내용 칸 비우기
  if (rows[pos.home] && pos.home !== pos.prep) {
    hxKids_(rows[pos.home], 'hp:tc').forEach(function (tc) {
      if (hwpxCellInfo_(tc, tbl).col >= 1) hwpxSetCellText_(tc, '');
    });
  }

  // 시수계 채우기
  if (rows.length > pos.sisuFrom) {
    hwpxFillSisu_(rows.slice(pos.sisuFrom), tbl, data.sisu);
  }
}


/** 2면 학급별 시간표(1~5교시) 채우기 (양식 기존 색상 초기화 + 시트 글자색 동기화 + 국어(도) 2줄 8pt) */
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

  // 양식 2면 학급시간표에서 가장 많이 쓰인 기본 검은색 글자 스타일(charPrIDRef) 탐색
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

        // 시트에서 검정으로 남아 있는 전담 칸은 설정에 정해 둔 전담 색을 씀
        if (targetColor === '#000000' && txt) {
          var lblMeta = specMetaByLabel[hwpxNorm_(txt)];
          if (lblMeta && lblMeta.color) targetColor = hwpxNormalizeHexColor_(lblMeta.color);
        }

        // 괄호 표기(예: 국어(도), 체육(보))는 '국어\n(도)'처럼 2줄로 분리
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

/** 2줄 표시 셀의 상하 여백(top, bottom)을 0으로 설정하여 행 높이 확장 방지 */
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

/** 2줄 표시 셀용 줄간격(PERCENT) 축소 paraPr 복제 생성 */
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


/** 3면 표 제목(예: ◈ 도서관 ◈)에 해당하는 전담시간표 찾기: 이름이 같은 것 → 학급표명이 같은 것 → 괄호만 다른 것 */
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

/** 3면 외부강사(전담) 시간표 채우기 (시트 글자색 반영, 복수 학급 배정 시 2-1/2-2 한 줄 자동 축소) */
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

        // 글자색: 시트 전담시간표 칸의 색 → 검정이면 설정에 정해 둔 전담 색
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
