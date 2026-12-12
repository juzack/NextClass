/**
 * NextClass(진급 반편성 도우미) - 핵심 순수 로직 (Google Apps Script / Node 공용)
 * ------------------------------------------------------------
 * SpreadsheetApp에 의존하지 않는 순수 함수 모듈입니다.
 */

var RB = {
  SHEET: { GUIDE: '사용안내', SETTINGS: '설정', ROSTER: '학생명단', DASH: '반별현황', NEWLIST: '새반명단', CHECK: '배정점검', BACKUP: '배정백업' },
  HEADERS: ['학생ID', '현재반', '번호', '이름', '성별', '학업성취', '성향', '강점', '지원필요점',
            '생활행동 지원필요', '개별화지도', '맞춤형학습지원', '특수교육대상', '다문화',
            '분리배정(학생ID)', '같은반희망(학생ID)', '같은반필수(학생ID)', '쌍둥이·형제(묶음)', '쌍둥이·형제 배치',
            '고정반', '메모', '배정반', '새번호',
            '국어', '수학', '영어', '평균점수', '성적상위(%)'],
  SCORE_SUBJECTS: ['국어', '수학', '영어'],
  // 체크박스 특성: [설정] ②-1 표에서 사용자가 추가·삭제한다. rbSetFlags_가 실행마다 이 값을 바꾼다.
  FLAGS: ['생활행동 지원필요', '개별화지도', '맞춤형학습지원', '특수교육대상', '다문화'],
  // 기본 체크박스 특성: [이름, 가중치, 반마다 꼭 고루]
  DEFAULT_FLAGS: [
    ['생활행동 지원필요', 8, false], ['개별화지도', 6, false], ['맞춤형학습지원', 6, false],
    ['특수교육대상', 8, true], ['다문화', 3, false]
  ],
  // 예전 이름 → 새 이름 (학생명단 열과 설정 가중치를 옮길 때)
  LEGACY_FLAG_NAMES: { '요주의': '생활행동 지원필요' },
  // '반마다 꼭 고루' 특성의 실효 가중치: 한 반에 1명 더 몰리면 성별 불균형 여러 건보다 비싸다
  STRICT_WEIGHT: 50,
  MAX_FLAGS: 20,
  LEVELS: ['상', '중', '하'],
  GENDERS: ['남', '여'],
  TWIN_MODES: ['분리', '같은 반', '상관없음'],
  DEFAULT_WEIGHTS: [
    ['성별', 10], ['학업성취', 6], ['성향', 3], ['강점', 1], ['지원필요점', 3], ['이전반 고르게', 4], ['점수 고르게', 4]
  ],
  DEFAULT_LISTS: {
    // 성향: 수업에서 관찰된 참여·작업 방식 / 강점: 학교 활동에서 확인된 기여 / 지원필요점: 도움이 된 지원
    '성향 목록': ['말로 생각 나누기', '생각 정리 후 참여', '듣고 살핀 뒤 참여', '의견 조율', '활동 제안',
      '혼자 집중해 작업', '혼자 탐색', '질문하며 탐색', '차근차근 확인', '다양한 방법 시도'],
    '강점 목록': ['읽고 내용 나누기', '수·규칙 탐색', '관찰·탐구', '말·글 표현', '예술 표현', '신체 활동',
      '경청·배려', '맡은 일 이어가기', '어려워도 다시 시도', '디지털 도구 활용'],
    '지원필요점 목록': ['과제 시작 안내', '과제 단계 나누기', '읽기·이해 지원', '기초 수 개념 지원', '쓰기 시작 틀',
      '의사표현 지원', '또래 활동 연결', '갈등 상황 중재', '활동 전환 안내', '집중 환경 조정', '마감 시간 예고', '준비·정리 안내']
  },
  // 기본 목록 항목 설명: [이런 모습이 반복되면 고르세요, 새 담임이 활용할 점] — [사용안내]에 표로 나온다
  LIST_HELP: {
    '성향 목록': [
      ['말로 생각 나누기', '수업 대화·모둠에서 자기 생각을 먼저, 자주 말로 꺼낸다', '발표·토의 진행 역할을 맡기기 좋음. 다른 친구 말할 차례도 함께 안내'],
      ['생각 정리 후 참여', '바로 답하기보다 잠시 생각하거나 글로 정리한 뒤 말한다', '질문 후 기다리는 시간, 먼저 써 보고 말하기 기회를 주면 참여가 늘어남'],
      ['듣고 살핀 뒤 참여', '새 활동·모둠에서 처음엔 지켜보다가 흐름을 알면 의견을 보탠다', '첫 활동은 예시를 먼저 보여 주고 익숙한 친구와 같은 모둠으로 시작'],
      ['의견 조율', '모둠에서 의견이 다를 때 양쪽을 듣고 차례·방법을 맞추려 한다', '모둠 구성 시 조정 역할로 배치하되 늘 중재만 맡지 않도록 유의'],
      ['활동 제안', '놀이·모둠 활동의 방법이나 순서를 먼저 제안하고 이끈다', '역할을 정해 주면 리더십이 잘 드러남. 다른 친구 의견도 묻게 안내'],
      ['혼자 집중해 작업', '개별 과제에서 비교적 오래 몰입해 스스로 이어 간다', '개별 과제·심화 활동에 강함. 모둠 활동에선 역할을 분명히'],
      ['혼자 탐색', '자료를 먼저 살펴보고 스스로 해결 방법을 찾아 시도한다', '탐구·자료 조사형 과제를 주면 좋음. 막혔을 때 질문하는 방법도 안내'],
      ['질문하며 탐색', '진행 중 궁금한 점을 묻고 확인하며 과제를 해 나간다', '질문을 반기는 분위기에서 잘 배움. 질문 시간·질문 메모를 활용'],
      ['차근차근 확인', '순서나 결과를 한 단계씩 확인하며 꼼꼼하게 진행한다', '정확성이 강점. 시간 제한이 짧은 활동은 미리 예고'],
      ['다양한 방법 시도', '한 방법이 막히면 다른 방법·아이디어로 다시 해 본다', '열린 과제·창작 활동에 강함. 마무리 시점은 함께 확인']
    ],
    '강점 목록': [
      ['읽고 내용 나누기', '읽은 글의 핵심을 자기 말로 다른 사람에게 설명한다', '읽기 짝·모둠 요약 역할로 활용'],
      ['수·규칙 탐색', '수·도형·놀이에서 규칙을 찾고 풀이 방법을 설명한다', '수학 모둠에서 풀이 설명 역할, 심화 문제 제공'],
      ['관찰·탐구', '관찰한 것을 비교하고 궁금한 점을 직접 확인해 본다', '과학·체험 활동에서 기록·탐구 역할'],
      ['말·글 표현', '경험·생각을 말이나 글로 또렷하게 전달한다', '발표·글쓰기·학급 소식 등 표현 활동에 활용'],
      ['예술 표현', '그림·음악·만들기·몸짓 등으로 생각과 느낌을 표현한다', '학급 꾸미기·행사·발표 자료 제작에 활용'],
      ['신체 활동', '체육·놀이에서 동작을 빨리 익히고 적극 참여한다', '체육 시범·놀이 진행 역할, 몸을 쓰는 학습 활동 활용'],
      ['경청·배려', '친구 말을 끝까지 듣고 필요할 때 먼저 도움을 건넨다', '새 친구 적응 도우미로 좋음. 다만 늘 돕는 역할만 맡기지 않기'],
      ['맡은 일 이어가기', '1인 1역·과제·약속을 정해진 기간 동안 꾸준히 해낸다', '학급 역할·관리 업무를 믿고 맡길 수 있음'],
      ['어려워도 다시 시도', '잘 안 될 때 포기하지 않고 도움을 구하거나 방법을 바꿔 다시 한다', '도전 과제 제공, 과정 칭찬이 효과적'],
      ['디지털 도구 활용', '수업에서 허용된 기기·앱으로 자료를 만들거나 정리한다', '디지털 활동 도우미, 모둠 자료 정리 역할']
    ],
    '지원필요점 목록': [
      ['과제 시작 안내', '과제가 주어지면 시작을 어려워하다가 첫 단계를 함께 확인하면 시작한다', '과제 시작 시 첫 단계를 짚어 주거나 시작 신호를 약속'],
      ['과제 단계 나누기', '긴 과제·여러 지시를 한꺼번에 받으면 멈추지만 나눠 주면 이어 간다', '짧은 단계·체크리스트로 제시, 단계마다 확인'],
      ['읽기·이해 지원', '안내문·문제를 읽고 뜻을 파악하는 데 함께 읽기·낱말 확인이 필요하다', '핵심 낱말 미리 확인, 함께 읽기, 예시 제공'],
      ['기초 수 개념 지원', '수·연산 활동에서 구체물·그림을 쓰면 풀이에 참여한다', '구체물·그림·풀이 예시 제공, 기초 연산 보충'],
      ['쓰기 시작 틀', '생각은 있으나 글로 시작하기 어려워 문장 틀·예시가 있으면 쓴다', '문장 시작 예시·생각 정리 틀 제공'],
      ['의사표현 지원', '요구·생각을 말로 하기 어려울 때 선택지·그림·글로는 표현한다', '말 외의 응답 방법(카드·쓰기·고르기) 허용'],
      ['또래 활동 연결', '모둠·짝 활동에 스스로 끼기 어려워 역할·짝을 정해 주면 함께한다', '짝·모둠 역할을 미리 정해 주고 잘 맞는 친구와 연결'],
      ['갈등 상황 중재', '친구와 의견 충돌·다툼이 생기면 교사가 차례로 듣고 조율해야 다시 활동한다', '갈등 시 바로 중재, 말로 요청하는 표현 연습. 특정 학생과의 분리가 필요하면 분리배정 칸에 따로'],
      ['활동 전환 안내', '활동·장소가 갑자기 바뀌면 힘들어하지만 미리 알려 주면 옮겨 간다', '일과·변경 사항 미리 예고, 전환 전 남은 시간 안내'],
      ['집중 환경 조정', '주의가 흩어지기 쉬워 자리·과제 양을 조정하면 이어 간다', '앞자리·조용한 자리, 과제 양 나누기, 중간 확인'],
      ['마감 시간 예고', '시간 안에 마무리하기 어려워 남은 시간을 알려 주면 맞춘다', '남은 시간 표시, 마감 전 미리 알림'],
      ['준비·정리 안내', '준비물·정리·제출을 자주 놓쳐 순서표·확인이 있으면 챙긴다', '준비물·정리 순서표, 하루 마무리 확인']
    ]
  },
  // 예전 열·설정 이름 → 새 이름 (기존 시트는 ① 초기 설정 때 이름을 바꾸고, 그 전에도 예전 이름으로 읽힌다)
  LEGACY_HEADERS: { '지도필요점': '지원필요점', '학업수준': '학업성취' },
  LEGACY_LIST_NAMES: { '지도필요점 목록': '지원필요점 목록' },
  NUMBERING: ['남→여 가나다순', '여→남 가나다순', '남녀 섞어 가나다순'],
  SEP_PENALTY: 1000,
  TOGETHER_PENALTY: 300,
  DUPNAME_PENALTY: 30,
  FIX_COLOR: '#fff2cc',
  FLAG_COLOR: '#f4cccc',
  HEAD_COLOR: '#d9e2f3'
};

var RB_OUT_OF_LIST_NOTE = ' 배정 계산에는 반영되고 [반별현황]에는 "(목록 외)" 열로 따로 표시됩니다. 예전 이름이면 목록 항목으로 다시 골라 주세요.';

/* =========================== 파싱 / 정규화 =========================== */

function rbNormId_(s) {
  if (s === null || s === undefined) return null;
  var m = String(s).trim().match(/^(\d+)\s*[-–_.]\s*(\d+)$/);
  if (!m) return null;
  var no = parseInt(m[2], 10);
  return parseInt(m[1], 10) + '-' + (no < 10 ? '0' + no : String(no));
}

function rbParseTags(cell) {
  if (cell === null || cell === undefined) return [];
  var raw = String(cell).split(/[,，]/);
  var out = [];
  var seen = {};
  for (var i = 0; i < raw.length; i++) {
    var t = raw[i].trim();
    if (!t || seen[t]) continue;
    seen[t] = true;
    out.push(t);
  }
  return out;
}

/* =========================== 관계 묶음(#이름) =========================== */

/**
 * 분리배정·같은반희망 칸에 '#이름'(예: #A)을 적은 학생들을 하나의 묶음으로 보고,
 * 묶음 안의 모든 학생 쌍을 sepIds/togIds에 펼친다(1:다, 다:1, 여러 묶음 중복 소속 가능).
 * students[i].sepGroups / togGroups: ['#A', ...]. 학생 객체를 직접 수정한다.
 * 반환: {errors, warnings} (rbValidate 형식)
 */
function rbExpandRelationGroups(students, cfg) {
  cfg = cfg || {};
  var k = cfg.k || 6;
  var N = students.length;
  var maxSize = cfg.maxSize > 0 ? Math.max(cfg.maxSize, Math.ceil(N / k)) : Math.ceil(N / k);
  var errors = [], warnings = [];
  [['sepGroups', 'sepIds', '분리'], ['togGroups', 'togIds', '같은반희망'], ['togHardGroups', 'togHardIds', '필수 같은 반']].forEach(function (spec) {
    var groups = {};
    students.forEach(function (s, i) {
      (s[spec[0]] || []).forEach(function (g) {
        if (!groups[g]) groups[g] = [];
        if (groups[g].indexOf(i) < 0) groups[g].push(i);
      });
    });
    Object.keys(groups).forEach(function (g) {
      var members = groups[g];
      if (members.length < 2) {
        var only = students[members[0]];
        warnings.push({ kind: spec[2] + ' 묶음 1명', who: (only.id ? only.id + ' ' : '') + only.name,
          msg: spec[2] + ' 묶음 "' + g + '"에 학생이 1명뿐입니다(오타 확인).' });
        return;
      }
      if (spec[0] === 'sepGroups' && members.length > k) {
        errors.push({ kind: '분리 묶음 불가', who: '묶음 ' + g,
          msg: '분리 묶음 인원(' + members.length + '명)이 새 학년 반 수(' + k + '개)보다 많아 모두 떼어 놓을 수 없습니다.' });
      }
      if (spec[0] === 'togGroups' && members.length > maxSize) {
        errors.push({ kind: '같은반 묶음 정원 초과', who: '묶음 ' + g,
          msg: '같은반희망 묶음 인원(' + members.length + '명)이 반 정원(' + maxSize + '명)을 초과합니다.' });
      }
      if (spec[0] === 'togHardGroups' && members.length > maxSize) {
        errors.push({ kind: '필수 같은 반 묶음 정원 초과', who: '묶음 ' + g,
          msg: '필수 같은 반 묶음 인원(' + members.length + '명)이 반 정원(' + maxSize + '명)을 초과합니다.' });
      }
      members.forEach(function (i) {
        var s = students[i];
        if (!s[spec[1]]) s[spec[1]] = [];
        members.forEach(function (j) {
          var id = students[j].id;
          if (j !== i && id && s[spec[1]].indexOf(id) < 0) s[spec[1]].push(id);
        });
      });
    });
  });
  return { errors: errors, warnings: warnings };
}

/** 평균점수(avg) 기준 5구간(1=상위 20%). avg가 없으면 0 */
function rbScoreBands_(students) {
  var sc = [];
  students.forEach(function (s, i) {
    if (s.avg !== null && s.avg !== undefined && s.avg !== '' && !isNaN(Number(s.avg))) sc.push({ i: i, v: Number(s.avg) });
  });
  sc.sort(function (a, b) { return b.v - a.v; });
  var bands = students.map(function () { return 0; });
  sc.forEach(function (x, r) { bands[x.i] = 1 + Math.floor(r * 5 / sc.length); });
  return bands;
}

/* =========================== 필수 같은 반 연결 덩어리 =========================== */

function rbHardComponents_(students, twinDefault, idMap) {
  var N = students.length;
  var parent = [];
  for (var i = 0; i < N; i++) parent.push(i);
  function find(x) {
    while (parent[x] !== x) { parent[x] = parent[parent[x]]; x = parent[x]; }
    return x;
  }
  function union(a, b) {
    var ra = find(a), rb = find(b);
    if (ra !== rb) parent[rb] = ra;
  }

  for (i = 0; i < N; i++) {
    var hardIds = students[i].togHardIds || [];
    for (var p = 0; p < hardIds.length; p++) {
      var j = idMap[hardIds[p]];
      if (j !== undefined && j !== i) union(i, j);
    }
  }

  var twinGroups = {};
  for (i = 0; i < N; i++) {
    var g = students[i].twinGroup ? String(students[i].twinGroup).trim() : '';
    if (g) {
      if (!twinGroups[g]) twinGroups[g] = [];
      twinGroups[g].push(i);
    }
  }
  for (var gName in twinGroups) {
    var members = twinGroups[gName];
    if (members.length < 2) continue;
    var allSameMode = true, firstMode = '';
    for (var m = 0; m < members.length; m++) {
      var raw = students[members[m]].twinMode ? String(students[members[m]].twinMode).trim() : '';
      var eff = raw || twinDefault;
      if (m === 0) firstMode = eff;
      else if (eff !== firstMode) { allSameMode = false; break; }
    }
    if (allSameMode && firstMode === '같은 반') {
      for (m = 1; m < members.length; m++) union(members[0], members[m]);
    }
  }

  var compMap = {};
  var comps = [];
  var compOf = new Array(N);
  for (i = 0; i < N; i++) {
    var r = find(i);
    if (compMap[r] === undefined) {
      compMap[r] = comps.length;
      comps.push([]);
    }
    var cid = compMap[r];
    compOf[i] = cid;
    comps[cid].push(i);
  }
  return { compOf: compOf, comps: comps };
}

/* =========================== 입력 검사 =========================== */

/** 현재 반별 학업성취(상·중·하) 인원과 학년 비율에서 크게 벗어난 반. 순수 함수.
 *  담임 판단으로 학업성취를 정할 때(통지표 없음) 반끼리 기준이 어긋났는지 배정 전에 보기 위함. */
function rbLevelByCurrentClass_(students, curK) {
  var rows = [], tot = { '상': 0, '중': 0, '하': 0 }, totN = 0;
  for (var c = 1; c <= curK; c++) {
    var r = { cls: c, '상': 0, '중': 0, '하': 0, blank: 0, n: 0 };
    (students || []).forEach(function (s) {
      if (Number(s.cur) !== c) return;
      r.n++;
      if (RB.LEVELS.indexOf(s.level) >= 0) { r[s.level]++; tot[s.level]++; totN++; } else r.blank++;
    });
    rows.push(r);
  }
  rows.forEach(function (r) {
    var filled = r.n - r.blank, flags = [];
    if (filled >= 5 && totN) {
      RB.LEVELS.forEach(function (lv) {
        var p = r[lv] / filled, P = tot[lv] / totN;
        if (Math.abs(p - P) >= 0.15) flags.push(lv + ' ' + Math.round(p * 100) + '% (학년 ' + Math.round(P * 100) + '%)');
      });
    }
    r.flags = flags;
  });
  return { rows: rows, total: tot, totalN: totN };
}

function rbValidate(students, cfg) {
  var errors = [];
  var warnings = [];
  cfg = cfg || {};
  var k = cfg.k || 6;
  var N = students ? students.length : 0;
  var twinDefault = cfg.twinDefault || '분리';
  var lists = cfg.lists || {};

  if (k < 1) {
    errors.push({ kind: '반 수 오류', who: '설정', msg: '새 학년 반 수는 1 이상이어야 합니다.' });
    return { errors: errors, warnings: warnings };
  }
  if (N === 0) {
    errors.push({ kind: '학생 없음', who: '학생명단', msg: '이름이 입력된 학생이 없습니다.' });
    return { errors: errors, warnings: warnings };
  }

  var maxSize = cfg.maxSize > 0 ? Math.max(cfg.maxSize, Math.ceil(N / k)) : Math.ceil(N / k);

  function whoOf(s) {
    return (s.id ? s.id + ' ' : '') + (s.name || ('행 ' + s.row));
  }

  function toSet(arr) {
    var m = {};
    if (!arr) return null;
    for (var i = 0; i < arr.length; i++) m[arr[i]] = true;
    return m;
  }

  var typeSet = toSet(lists.types);
  var strSet = toSet(lists.strengths);
  var needSet = toSet(lists.needs);

  // 1) 학생ID 누락 및 중복 검사, 이름 집계, 고정반 카운트
  var idMap = {};
  var idDupReported = {};
  var nameGroups = {};
  var fixedCount = [];
  for (var c = 0; c <= k; c++) fixedCount.push(0);

  for (var i = 0; i < N; i++) {
    var s = students[i];
    var who = whoOf(s);
    if (!s.id) {
      errors.push({ kind: '학생ID 누락', who: who, msg: '현재반 또는 번호가 비어 있어 학생ID가 없습니다.' });
    } else if (idMap[s.id] !== undefined) {
      if (!idDupReported[s.id]) {
        idDupReported[s.id] = true;
        errors.push({ kind: '중복 학생ID', who: who, msg: '학생ID "' + s.id + '"가 중복되었습니다.' });
      }
    } else {
      idMap[s.id] = i;
    }

    if (s.name) {
      if (!nameGroups[s.name]) nameGroups[s.name] = [];
      nameGroups[s.name].push(s.id || ('행 ' + s.row));
    }

    if (s.fix) {
      if (s.fix < 1 || s.fix > k) {
        errors.push({ kind: '고정반 범위 오류', who: who, msg: '고정반 ' + s.fix + '은(는) 새 학년 반 수(1~' + k + ')를 벗어났습니다.' });
      } else {
        fixedCount[s.fix]++;
      }
    }

    if (s.gender !== '남' && s.gender !== '여') {
      warnings.push({ kind: '성별 미입력', who: who, msg: '성별이 입력되지 않았거나 남/여가 아닙니다.' });
    }
    // 학업성취 가중치 0이면(저학년 등 학업성취를 고려하지 않음) 미입력 경고를 내지 않는다
    if (RB.LEVELS.indexOf(s.level) < 0 && !(cfg.weights && Number(cfg.weights['학업성취']) === 0)) {
      warnings.push({ kind: '학업성취 미입력', who: who, msg: '학업성취(상/중/하)이 입력되지 않았습니다.' });
    }

    var tags, tIdx;
    if (typeSet) {
      tags = s.types || [];
      for (tIdx = 0; tIdx < tags.length; tIdx++) {
        if (!typeSet[tags[tIdx]]) warnings.push({ kind: '목록 외 태그', who: who, msg: '성향 "' + tags[tIdx] + '"이(가) 설정 목록에 없습니다.' + RB_OUT_OF_LIST_NOTE });
      }
    }
    if (strSet) {
      tags = s.strengths || [];
      for (tIdx = 0; tIdx < tags.length; tIdx++) {
        if (!strSet[tags[tIdx]]) warnings.push({ kind: '목록 외 태그', who: who, msg: '강점 "' + tags[tIdx] + '"이(가) 설정 목록에 없습니다.' + RB_OUT_OF_LIST_NOTE });
      }
    }
    if (needSet) {
      tags = s.needs || [];
      for (tIdx = 0; tIdx < tags.length; tIdx++) {
        if (!needSet[tags[tIdx]]) warnings.push({ kind: '목록 외 태그', who: who, msg: '지원필요점 "' + tags[tIdx] + '"이(가) 설정 목록에 없습니다.' + RB_OUT_OF_LIST_NOTE });
      }
    }
  }

  // 고정 인원 > 정원
  for (c = 1; c <= k; c++) {
    if (fixedCount[c] > maxSize) {
      errors.push({ kind: '고정 인원 초과', who: c + '반', msg: c + '반 고정 인원(' + fixedCount[c] + '명)이 반 정원(' + maxSize + '명)을 초과합니다.' });
    }
  }

  // 동명이인 경고
  for (var nm in nameGroups) {
    if (nameGroups[nm].length > 1) {
      warnings.push({ kind: '동명이인', who: nm, msg: '동명이인 ' + nameGroups[nm].length + '명(' + nameGroups[nm].join(', ') + ')이 있습니다.' });
    }
  }

  // 2) 분리배정 / 같은반희망 / 같은반필수 ID 검사 및 모순 검사
  var sepPairs = {};
  var togPairs = {};
  var togHardPairs = {};

  for (i = 0; i < N; i++) {
    s = students[i];
    who = whoOf(s);
    var badSep = s.sepBad || [];
    for (var b = 0; b < badSep.length; b++) {
      errors.push({ kind: '분리배정 형식 오류', who: who, msg: '분리배정 입력 "' + badSep[b] + '"이(가) 학생ID 형식(예: 3-07)이 아닙니다.' });
    }
    var badTog = s.togBad || [];
    for (b = 0; b < badTog.length; b++) {
      errors.push({ kind: '같은반희망 형식 오류', who: who, msg: '같은반희망 입력 "' + badTog[b] + '"이(가) 학생ID 형식(예: 3-07)이 아닙니다.' });
    }
    var badTogHard = s.togHardBad || [];
    for (b = 0; b < badTogHard.length; b++) {
      errors.push({ kind: '같은반필수 형식 오류', who: who, msg: '같은반필수 입력 "' + badTogHard[b] + '"이(가) 학생ID 형식(예: 3-07)이 아닙니다.' });
    }

    var sepIds = s.sepIds || [];
    for (var p = 0; p < sepIds.length; p++) {
      var sid = sepIds[p];
      var j = idMap[sid];
      if (j === undefined) {
        errors.push({ kind: '없는 ID 참조(분리)', who: who, msg: '분리배정 대상 "' + sid + '" 학생이 명단에 없습니다.' });
      } else if (j === i) {
        errors.push({ kind: '자기 참조', who: who, msg: '분리배정에 자기 자신(' + sid + ')을 적었습니다.' });
      } else {
        sepPairs[Math.min(i, j) + '|' + Math.max(i, j)] = [Math.min(i, j), Math.max(i, j)];
      }
    }

    var togIds = s.togIds || [];
    for (p = 0; p < togIds.length; p++) {
      var tid = togIds[p];
      j = idMap[tid];
      if (j === undefined) {
        errors.push({ kind: '없는 ID 참조(희망)', who: who, msg: '같은반희망 대상 "' + tid + '" 학생이 명단에 없습니다.' });
      } else if (j === i) {
        errors.push({ kind: '자기 참조', who: who, msg: '같은반희망에 자기 자신(' + tid + ')을 적었습니다.' });
      } else {
        togPairs[Math.min(i, j) + '|' + Math.max(i, j)] = [Math.min(i, j), Math.max(i, j)];
      }
    }

    var togHardIds = s.togHardIds || [];
    for (p = 0; p < togHardIds.length; p++) {
      var hid = togHardIds[p];
      j = idMap[hid];
      if (j === undefined) {
        errors.push({ kind: '없는 ID 참조(필수)', who: who, msg: '같은반필수 대상 "' + hid + '" 학생이 명단에 없습니다.' });
      } else if (j === i) {
        errors.push({ kind: '자기 참조', who: who, msg: '같은반필수에 자기 자신(' + hid + ')을 적었습니다.' });
      } else {
        togHardPairs[Math.min(i, j) + '|' + Math.max(i, j)] = [Math.min(i, j), Math.max(i, j)];
      }
    }
  }

  // 분리 + 같은 반 희망 모순 쌍
  for (var pKey in sepPairs) {
    if (togPairs[pKey]) {
      var pair = sepPairs[pKey];
      errors.push({
        kind: '분리·희망 모순',
        who: whoOf(students[pair[0]]) + ' - ' + whoOf(students[pair[1]]),
        msg: '두 학생이 분리배정과 같은반희망에 동시에 지정되었습니다.'
      });
    }
  }

  // 같은반희망 + 같은반필수 중복 경고 (필수가 우선)
  for (var hKey in togHardPairs) {
    if (togPairs[hKey]) {
      var hPair = togHardPairs[hKey];
      warnings.push({
        kind: '희망·필수 중복',
        who: whoOf(students[hPair[0]]) + ' - ' + whoOf(students[hPair[1]]),
        msg: '같은반희망과 같은반필수에 모두 지정되어 필수 같은 반으로 처리됩니다.'
      });
    }
  }

  // 3) 쌍둥이·형제 묶음 검사
  var twinGroups = {};
  for (i = 0; i < N; i++) {
    s = students[i];
    var gName = s.twinGroup ? String(s.twinGroup).trim() : '';
    if (!gName) continue;
    if (!twinGroups[gName]) twinGroups[gName] = [];
    twinGroups[gName].push(i);
  }

  for (gName in twinGroups) {
    var members = twinGroups[gName];
    if (members.length === 1) {
      warnings.push({
        kind: '쌍둥이 묶음 1명',
        who: whoOf(students[members[0]]),
        msg: '쌍둥이·형제 묶음 "' + gName + '"에 학생이 1명뿐입니다(오타 확인).'
      });
      continue;
    }

    var modes = {};
    var modeList = [];
    var invalidMode = false;
    for (var m = 0; m < members.length; m++) {
      var st = students[members[m]];
      var rawMode = st.twinMode ? String(st.twinMode).trim() : '';
      if (rawMode && RB.TWIN_MODES.indexOf(rawMode) < 0) {
        errors.push({ kind: '쌍둥이 배치 값 오류', who: whoOf(st), msg: '쌍둥이·형제 배치 "' + rawMode + '"이(가) 올바르지 않습니다.' });
        invalidMode = true;
        continue;
      }
      var effMode = rawMode || twinDefault;
      if (!modes[effMode]) {
        modes[effMode] = true;
        modeList.push(effMode);
      }
    }
    if (invalidMode) continue;

    if (modeList.length > 1) {
      errors.push({
        kind: '쌍둥이 배치 불일치',
        who: '묶음 ' + gName,
        msg: '같은 묶음 내 배치 방식이 서로 다릅니다(' + modeList.join(', ') + ').'
      });
      continue;
    }

    var groupMode = modeList[0];
    if (groupMode === '분리') {
      if (members.length > k) {
        errors.push({
          kind: '쌍둥이 분리 불가',
          who: '묶음 ' + gName,
          msg: '분리 배치 인원(' + members.length + '명)이 새 학년 반 수(' + k + '개)보다 많습니다.'
        });
      }
      for (var a = 0; a < members.length; a++) {
        for (var b2 = a + 1; b2 < members.length; b2++) {
          var sa = students[members[a]], sb = students[members[b2]];
          if (sa.fix >= 1 && sa.fix <= k && sa.fix === sb.fix) {
            errors.push({
              kind: '쌍둥이 고정반 충돌',
              who: whoOf(sa) + ' - ' + whoOf(sb),
              msg: '쌍둥이 분리 묶음("' + gName + '")인데 두 학생의 고정반이 ' + sa.fix + '반으로 같습니다.'
            });
          }
        }
      }
    } else if (groupMode === '같은 반') {
      if (members.length > maxSize) {
        errors.push({
          kind: '쌍둥이 정원 초과',
          who: '묶음 ' + gName,
          msg: '같은 반 배치 인원(' + members.length + '명)이 반 정원(' + maxSize + '명)을 초과합니다.'
        });
      }
      for (a = 0; a < members.length; a++) {
        for (b2 = a + 1; b2 < members.length; b2++) {
          var ia = members[a], ib = members[b2];
          sa = students[ia]; sb = students[ib];
          if (sa.fix >= 1 && sa.fix <= k && sb.fix >= 1 && sb.fix <= k && sa.fix !== sb.fix) {
            errors.push({
              kind: '쌍둥이 고정반 모순',
              who: whoOf(sa) + ' - ' + whoOf(sb),
              msg: '쌍둥이 같은 반 묶음("' + gName + '")인데 고정반이 서로 다릅니다(' + sa.fix + '반 vs ' + sb.fix + '반).'
            });
          }
          var pk = Math.min(ia, ib) + '|' + Math.max(ia, ib);
          if (sepPairs[pk]) {
            errors.push({
              kind: '쌍둥이 분리·같은반 모순',
              who: whoOf(sa) + ' - ' + whoOf(sb),
              msg: '쌍둥이 같은 반 묶음("' + gName + '")인데 분리배정에도 함께 지정되었습니다.'
            });
          }
        }
      }
    }
  }

  // 4) 필수 같은 반 + 쌍둥이 같은 반 연결 덩어리(Union-Find) 검사
  var twinSepPairs = {};
  for (gName in twinGroups) {
    var tgMembers = twinGroups[gName];
    if (tgMembers.length < 2) continue;
    var tgRaw = students[tgMembers[0]].twinMode ? String(students[tgMembers[0]].twinMode).trim() : '';
    var tgMode = tgRaw || twinDefault;
    var tgConsistent = true;
    for (var tm = 1; tm < tgMembers.length; tm++) {
      var tmRaw = students[tgMembers[tm]].twinMode ? String(students[tgMembers[tm]].twinMode).trim() : '';
      if ((tmRaw || twinDefault) !== tgMode) { tgConsistent = false; break; }
    }
    if (tgConsistent && tgMode === '분리') {
      for (a = 0; a < tgMembers.length; a++) {
        for (b2 = a + 1; b2 < tgMembers.length; b2++) {
          twinSepPairs[Math.min(tgMembers[a], tgMembers[b2]) + '|' + Math.max(tgMembers[a], tgMembers[b2])] = true;
        }
      }
    }
  }

  var hc = rbHardComponents_(students, twinDefault, idMap);
  for (var ci = 0; ci < hc.comps.length; ci++) {
    var comp = hc.comps[ci];
    if (comp.length < 2) continue;
    var compWho = comp.map(function (idx) { return whoOf(students[idx]); }).join(', ');

    if (comp.length > maxSize) {
      errors.push({
        kind: '필수 같은 반 정원 초과',
        who: compWho,
        msg: '필수 같은 반 연결 인원(' + comp.length + '명)이 반 정원(' + maxSize + '명)을 초과합니다.'
      });
    }

    var fixSet = {};
    var fixList = [];
    for (var mIdx = 0; mIdx < comp.length; mIdx++) {
      var fx = students[comp[mIdx]].fix;
      if (fx >= 1 && fx <= k && !fixSet[fx]) {
        fixSet[fx] = true;
        fixList.push(fx);
      }
    }
    if (fixList.length >= 2) {
      errors.push({
        kind: '필수 같은 반 고정반 모순',
        who: compWho,
        msg: '필수 같은 반 덩어리 안의 고정반이 서로 다릅니다(' + fixList.join('반, ') + '반).'
      });
    }

    for (a = 0; a < comp.length; a++) {
      for (b2 = a + 1; b2 < comp.length; b2++) {
        var cia = comp[a], cib = comp[b2];
        var cpk = Math.min(cia, cib) + '|' + Math.max(cia, cib);
        if (sepPairs[cpk] || twinSepPairs[cpk]) {
          errors.push({
            kind: '필수 같은 반·분리 모순',
            who: whoOf(students[cia]) + ' - ' + whoOf(students[cib]),
            msg: '필수 같은 반 덩어리 안에 분리배정(또는 쌍둥이 분리) 대상이 함께 있습니다.'
          });
        }
      }
    }
  }

  return { errors: errors, warnings: warnings };
}

/* =========================== 모델 생성 (공통) =========================== */

function rbDefaultWeightsMap_() {
  var w = {};
  for (var i = 0; i < RB.DEFAULT_WEIGHTS.length; i++) {
    w[RB.DEFAULT_WEIGHTS[i][0]] = RB.DEFAULT_WEIGHTS[i][1];
  }
  for (var j = 0; j < RB.DEFAULT_FLAGS.length; j++) {
    var f = RB.DEFAULT_FLAGS[j];
    w[f[0]] = rbFlagWeight_(f[1], f[2]);
  }
  return w;
}

/** 체크박스 특성의 실효 가중치: '반마다 꼭 고루'면 STRICT_WEIGHT, 아니면 입력 가중치 */
function rbFlagWeight_(weight, strict) {
  var w = Number(weight);
  if (weight === '' || weight === null || weight === undefined || isNaN(w)) w = 0;
  return strict ? RB.STRICT_WEIGHT : w;
}

/** 이번 실행에서 쓸 체크박스 특성 이름 목록을 정한다(설정을 읽을 때 호출). */
function rbSetFlags_(names) {
  RB.FLAGS = (names || []).slice();
  return RB.FLAGS;
}

/** 기본 학생명단 머리글에서 체크박스 특성 자리를 주어진 목록으로 바꾼 머리글 */
function rbRosterHeaders_(flags) {
  var base = RB.HEADERS, out = [], at = base.indexOf('지원필요점');
  var defaults = RB.DEFAULT_FLAGS.map(function (f) { return f[0]; });
  for (var i = 0; i < base.length; i++) {
    if (defaults.indexOf(base[i]) >= 0) continue;
    out.push(base[i]);
    if (i === at) out = out.concat(flags || RB.FLAGS);
  }
  return out;
}

/**
 * 학생명단의 체크박스 열(zone: 지원필요점 다음부터 이어진 특성 열)을 설정 목록(cur)에 맞추는 계획. 순수 함수.
 * - 예전 이름(요주의) → 새 이름은 이름 바꾸기(체크 유지)
 * - 같은 자리에서 이름만 바뀐 항목도 이름 바꾸기
 * - 나머지: 목록에서 빠진 열은 삭제, 새 항목은 추가
 */
function rbFlagColumnPlan_(zone, cur) {
  zone = zone || []; cur = cur || [];
  var renames = [], renamedFrom = {}, renamedTo = {};
  zone.forEach(function (z) {
    var to = RB.LEGACY_FLAG_NAMES[z];
    if (to && cur.indexOf(to) >= 0 && zone.indexOf(to) < 0 && cur.indexOf(z) < 0 && !renamedTo[to]) {
      renames.push([z, to]); renamedFrom[z] = true; renamedTo[to] = true;
    }
  });
  var removed = zone.filter(function (z) { return cur.indexOf(z) < 0 && !renamedFrom[z]; });
  var added = cur.filter(function (c) { return zone.indexOf(c) < 0 && !renamedTo[c]; });
  removed.slice().forEach(function (z) {
    var pos = zone.indexOf(z), to = cur[pos];
    if (to !== undefined && added.indexOf(to) >= 0) {
      renames.push([z, to]);
      removed.splice(removed.indexOf(z), 1);
      added.splice(added.indexOf(to), 1);
    }
  });
  return { renames: renames, removes: removed, adds: added };
}

function rbBuildModel_(students, opts) {
  opts = opts || {};
  var k = opts.k;
  var N = students.length;
  var W = opts.weights || rbDefaultWeightsMap_();
  var twinDefault = opts.twinDefault || '분리';

  var fIndex = {}, fW = [];
  function feat(key, w) {
    if (!w) return -1;
    if (!(key in fIndex)) { fIndex[key] = fW.length; fW.push(w); }
    return fIndex[key];
  }

  var bands = rbScoreBands_(students);
  var feats = students.map(function (s, si) {
    var map = {};
    function add(key, w, val) {
      var f = feat(key, w);
      if (f >= 0) map[f] = (map[f] || 0) + val;
    }
    if (s.gender) add('g:' + s.gender, W['성별'], 1);
    if (s.level) add('lv:' + s.level, W['학업성취'], 1);
    var flagNames = opts.flags || RB.FLAGS;
    for (var fi = 0; fi < flagNames.length; fi++) {
      var fl = flagNames[fi];
      if (s.flags && s.flags[fl]) add('f:' + fl, W[fl], 1);
    }

    var types = s.types && s.types.length ? s.types : (s.type ? rbParseTags(s.type) : []);
    if (types.length) {
      var tw = 1 / types.length;
      for (var ti = 0; ti < types.length; ti++) add('t:' + types[ti], W['성향'], tw);
    }

    var strengths = s.strengths && s.strengths.length ? s.strengths : (s.strength ? rbParseTags(s.strength) : []);
    if (strengths.length) {
      var sw = 1 / strengths.length;
      for (var si = 0; si < strengths.length; si++) add('s:' + strengths[si], W['강점'], sw);
    }

    var needs = s.needs && s.needs.length ? s.needs : (s.need ? rbParseTags(s.need) : []);
    for (var ni = 0; ni < needs.length; ni++) add('n:' + needs[ni], W['지원필요점'], 1);
    // 지원필요점이 하나라도 있는 학생 수도 반마다 고르게 (가상 150명 실험: 반별 차이 3.5~4명 → 약 1명)
    if (needs.length) add('n:*', W['지원필요점'], 1);

    if (s.cur) add('p:' + s.cur, W['이전반 고르게'], 1);
    if (bands[si]) add('q:' + bands[si], W['점수 고르게'], 1);

    var ids = Object.keys(map).map(Number);
    return {
      ids: ids,
      vals: ids.map(function (id) { return map[id]; })
    };
  });
  var F = fW.length;

  var idMap = {};
  students.forEach(function (s, i) { if (s.id) idMap[s.id] = i; });

  var pairs = [];
  var pairSeen = {};
  var unknownSep = [];

  function addPair(i, j, type, wantSame, penalty) {
    if (i === j) return;
    var a = Math.min(i, j), b = Math.max(i, j);
    var key = a + '|' + b + '|' + type;
    if (pairSeen[key]) return;
    pairSeen[key] = true;
    pairs.push({ i: a, j: b, type: type, wantSame: wantSame, penalty: penalty });
  }

  students.forEach(function (s, i) {
    var sepIds = s.sepIds || [];
    for (var x = 0; x < sepIds.length; x++) {
      var sid = sepIds[x];
      var j = idMap[sid];
      if (j === undefined) { unknownSep.push({ from: s.id || s.name, id: sid }); continue; }
      addPair(i, j, 'sep', false, RB.SEP_PENALTY);
    }
    var togIds = s.togIds || [];
    for (x = 0; x < togIds.length; x++) {
      var tid = togIds[x];
      j = idMap[tid];
      if (j === undefined) continue;
      addPair(i, j, 'together', true, RB.TOGETHER_PENALTY);
    }
    var togHardIds = s.togHardIds || [];
    for (x = 0; x < togHardIds.length; x++) {
      var hid = togHardIds[x];
      j = idMap[hid];
      if (j === undefined) continue;
      addPair(i, j, 'togHard', true, RB.SEP_PENALTY);
    }
  });

  // 쌍둥이·형제 묶음 제약
  var twinGroups = {};
  students.forEach(function (s, i) {
    var g = s.twinGroup ? String(s.twinGroup).trim() : '';
    if (g) {
      if (!twinGroups[g]) twinGroups[g] = [];
      twinGroups[g].push(i);
    }
  });
  for (var gName in twinGroups) {
    var members = twinGroups[gName];
    if (members.length < 2) continue;
    var rawMode = students[members[0]].twinMode ? String(students[members[0]].twinMode).trim() : '';
    var effMode = rawMode || twinDefault;
    if (effMode === '상관없음') continue;
    for (var a = 0; a < members.length; a++) {
      for (var b = a + 1; b < members.length; b++) {
        if (effMode === '분리') addPair(members[a], members[b], 'twinSep', false, RB.SEP_PENALTY);
        else if (effMode === '같은 반') addPair(members[a], members[b], 'twinTogether', true, RB.SEP_PENALTY);
      }
    }
  }

  // 동명이인 약한 분리 벌점
  var byName = {};
  students.forEach(function (s, i) {
    if (!s.name) return;
    if (!byName[s.name]) byName[s.name] = [];
    byName[s.name].push(i);
  });
  for (var nm in byName) {
    var list = byName[nm];
    if (list.length < 2) continue;
    for (a = 0; a < list.length; a++) {
      for (b = a + 1; b < list.length; b++) {
        addPair(list[a], list[b], 'dupName', false, RB.DUPNAME_PENALTY);
      }
    }
  }

  var pairsOf = students.map(function () { return []; });
  pairs.forEach(function (p, idx) {
    pairsOf[p.i].push(idx);
    pairsOf[p.j].push(idx);
  });

  var hardComps = rbHardComponents_(students, twinDefault, idMap);

  return {
    N: N, k: k, F: F, fW: fW, feats: feats,
    pairs: pairs, pairsOf: pairsOf, unknownSep: unknownSep,
    hardComps: hardComps
  };
}

function rbTotalCost_(m, cls, cnt) {
  var t = 0;
  for (var f = 0; f < m.F; f++) {
    var tot = 0;
    for (var c = 0; c < m.k; c++) tot += cnt[c][f];
    var avg = tot / m.k;
    for (var c2 = 0; c2 < m.k; c2++) {
      var diff = cnt[c2][f] - avg;
      t += m.fW[f] * diff * diff;
    }
  }
  for (var pi = 0; pi < m.pairs.length; pi++) {
    var p = m.pairs[pi];
    if (cls[p.i] < 0 || cls[p.j] < 0) continue;
    var same = cls[p.i] === cls[p.j];
    if (p.wantSame ? !same : same) t += p.penalty;
  }
  return t;
}

function rbCollectViolations_(m, cls) {
  var viol = [];
  for (var pi = 0; pi < m.pairs.length; pi++) {
    var p = m.pairs[pi];
    if (cls[p.i] < 0 || cls[p.j] < 0) continue;
    var same = cls[p.i] === cls[p.j];
    if (p.wantSame ? !same : same) {
      viol.push({ type: p.type, i: p.i, j: p.j });
    }
  }
  return viol;
}

/* =========================== 배정 알고리즘 (순수 함수) =========================== */

function rbAssignCore(students, opts) {
  opts = opts || {};
  var k = opts.k, N = students.length;
  var rng = opts.rng || Math.random;
  var m = rbBuildModel_(students, opts);
  var F = m.F, fW = m.fW, feats = m.feats, pairs = m.pairs, pairsOf = m.pairsOf;
  var comps = m.hardComps.comps;

  var fixed = students.map(function (s) { return s.fix >= 1 && s.fix <= k ? s.fix - 1 : -1; });
  var minSize = Math.floor(N / k);
  var maxSize = opts.maxSize > 0 ? Math.max(opts.maxSize, Math.ceil(N / k)) : Math.ceil(N / k);

  var compFixed = [];
  var movableComps = [];
  var movableChunks = [];
  var movableSingles = [];
  for (var u = 0; u < comps.length; u++) {
    var cf = -1;
    for (var mi = 0; mi < comps[u].length; mi++) {
      if (fixed[comps[u][mi]] >= 0) { cf = fixed[comps[u][mi]]; break; }
    }
    compFixed.push(cf);
    if (cf < 0) {
      movableComps.push(u);
      if (comps[u].length >= 2) movableChunks.push(u);
      else movableSingles.push(comps[u][0]);
    }
  }

  function runOnce() {
    var cls = new Array(N).fill(-1);
    var cnt = [];
    for (var c = 0; c < k; c++) cnt.push(new Array(F).fill(0));
    var size = new Array(k).fill(0);

    function place(idx, cl) {
      cls[idx] = cl;
      size[cl]++;
      var ft = feats[idx];
      for (var x = 0; x < ft.ids.length; x++) cnt[cl][ft.ids[x]] += ft.vals[x];
    }

    function unplace(idx) {
      var cl = cls[idx];
      size[cl]--;
      var ft = feats[idx];
      for (var x = 0; x < ft.ids.length; x++) cnt[cl][ft.ids[x]] -= ft.vals[x];
      cls[idx] = -1;
    }

    function addCost(idx, cl) {
      var d = 0;
      var ft = feats[idx];
      for (var x = 0; x < ft.ids.length; x++) {
        var f = ft.ids[x], v = ft.vals[x];
        d += fW[f] * (2 * cnt[cl][f] * v + v * v);
      }
      var pList = pairsOf[idx];
      for (x = 0; x < pList.length; x++) {
        var p = pairs[pList[x]];
        var other = p.i === idx ? p.j : p.i;
        var oc = cls[other];
        if (oc < 0) continue;
        if (p.wantSame ? oc !== cl : oc === cl) d += p.penalty;
      }
      return d;
    }

    function removeGain(idx) {
      var cl = cls[idx], d = 0;
      var ft = feats[idx];
      for (var x = 0; x < ft.ids.length; x++) {
        var f = ft.ids[x], v = ft.vals[x];
        d += fW[f] * (-2 * cnt[cl][f] * v + v * v);
      }
      var pList = pairsOf[idx];
      for (x = 0; x < pList.length; x++) {
        var p = pairs[pList[x]];
        var other = p.i === idx ? p.j : p.i;
        var oc = cls[other];
        if (oc < 0) continue;
        if (p.wantSame ? oc !== cl : oc === cl) d -= p.penalty;
      }
      return d;
    }

    function placeComp(members, cl) {
      for (var j = 0; j < members.length; j++) place(members[j], cl);
    }

    function unplaceComp(members) {
      for (var j = 0; j < members.length; j++) unplace(members[j]);
    }

    function addComp(members, cl) {
      var d = 0;
      for (var j = 0; j < members.length; j++) {
        d += addCost(members[j], cl);
        place(members[j], cl);
      }
      return d;
    }

    function removeComp(members) {
      var d = 0;
      for (var j = 0; j < members.length; j++) {
        d += removeGain(members[j]);
        unplace(members[j]);
      }
      return d;
    }

    // 1) 고정 덩어리/학생 먼저
    for (var u2 = 0; u2 < comps.length; u2++) {
      if (compFixed[u2] >= 0) placeComp(comps[u2], compFixed[u2]);
    }

    // 2) 덩어리 큰 순서 + 제약 많은 순서로 탐욕 배치
    var order = movableComps.slice();
    var prMap = {};
    for (var i2 = 0; i2 < order.length; i2++) {
      var uid = order[i2];
      var members = comps[uid];
      var w = 0, pCnt = 0;
      for (var j2 = 0; j2 < members.length; j2++) {
        var idx = members[j2];
        for (var x = 0; x < feats[idx].ids.length; x++) {
          w += fW[feats[idx].ids[x]] * feats[idx].vals[x];
        }
        pCnt += pairsOf[idx].length;
      }
      prMap[uid] = w + pCnt * 50 + rng() * 5;
    }
    order.sort(function (a, b) {
      var sd = comps[b].length - comps[a].length;
      return sd !== 0 ? sd : prMap[b] - prMap[a];
    });
    order.forEach(function (uid2) {
      var members2 = comps[uid2];
      var sz = members2.length;
      var bestCl = -1, bestD = Infinity;
      for (var cl = 0; cl < k; cl++) {
        if (size[cl] + sz > maxSize) continue;
        var d = addComp(members2, cl) + size[cl] * 0.5 + rng() * 0.01;
        unplaceComp(members2);
        if (d < bestD) { bestD = d; bestCl = cl; }
      }
      if (bestCl < 0) bestCl = size.indexOf(Math.min.apply(null, size));
      placeComp(members2, bestCl);
    });

    // 3) 담금질(시뮬레이티드 어닐링)로 개선 (덩어리 단위 이동/교환 + 단독 이동/교환)
    var cost = rbTotalCost_(m, cls, cnt);
    var bestCost = cost, bestCls = cls.slice();
    var C_mov = movableChunks.length;
    var S_mov = movableSingles.length;
    var iters = opts.iters || 40000;

    if ((C_mov > 0 || S_mov >= 2) && k > 1) {
      var singlesInClass = null;
      var posInClass = null;
      if (C_mov > 0) {
        singlesInClass = [];
        for (c = 0; c < k; c++) singlesInClass.push([]);
        posInClass = new Array(N).fill(-1);
        for (var si = 0; si < S_mov; si++) {
          var sIdx = movableSingles[si];
          var sc = cls[sIdx];
          posInClass[sIdx] = singlesInClass[sc].length;
          singlesInClass[sc].push(sIdx);
        }
      }

      function moveSingleTrack(sId, fromCl, toCl) {
        var arr = singlesInClass[fromCl];
        var pos = posInClass[sId];
        var last = arr.pop();
        if (pos < arr.length) { arr[pos] = last; posInClass[last] = pos; }
        posInClass[sId] = singlesInClass[toCl].length;
        singlesInClass[toCl].push(sId);
      }

      var T0 = 5, T1 = 0.02;
      for (var it = 0; it < iters; it++) {
        var T = T0 * Math.pow(T1 / T0, it / iters);
        var delta;
        var doChunk = C_mov > 0 && (S_mov < 2 || rng() < 0.25);

        if (doChunk) {
          var cu = movableChunks[Math.floor(rng() * C_mov)];
          var cMem = comps[cu];
          var cSz = cMem.length;
          var caC = cls[cMem[0]];
          var cbC = Math.floor(rng() * k);
          if (cbC === caC) continue;

          if (size[caC] - cSz >= minSize && size[cbC] + cSz <= maxSize && rng() < 0.4) {
            delta = removeComp(cMem);
            delta += addComp(cMem, cbC);
            if (delta <= 0 || rng() < Math.exp(-delta / T)) {
              cost += delta;
            } else {
              unplaceComp(cMem);
              placeComp(cMem, caC);
            }
          } else {
            var partners = null;
            var swappingChunk = false;
            var pool = singlesInClass[cbC];
            if (pool.length < cSz || rng() < 0.25) {
              var sameSizeChunks = [];
              for (var vc = 0; vc < C_mov; vc++) {
                var vu = movableChunks[vc];
                if (comps[vu].length === cSz && cls[comps[vu][0]] === cbC) sameSizeChunks.push(vu);
              }
              if (sameSizeChunks.length > 0) {
                partners = comps[sameSizeChunks[Math.floor(rng() * sameSizeChunks.length)]];
                swappingChunk = true;
              }
            }
            if (!partners && pool.length >= cSz) {
              partners = [];
              var poolLen = pool.length;
              for (var pk = 0; pk < cSz; pk++) {
                var rIdx = pk + Math.floor(rng() * (poolLen - pk));
                var tmp = pool[pk];
                pool[pk] = pool[rIdx];
                pool[rIdx] = tmp;
                posInClass[pool[pk]] = pk;
                posInClass[pool[rIdx]] = rIdx;
                partners.push(pool[pk]);
              }
            }
            if (!partners) continue;

            delta = removeComp(cMem);
            delta += removeComp(partners);
            delta += addComp(cMem, cbC);
            delta += addComp(partners, caC);
            if (delta <= 0 || rng() < Math.exp(-delta / T)) {
              cost += delta;
              if (!swappingChunk) {
                for (var pi = 0; pi < partners.length; pi++) moveSingleTrack(partners[pi], cbC, caC);
              }
            } else {
              unplaceComp(cMem);
              unplaceComp(partners);
              placeComp(cMem, caC);
              placeComp(partners, cbC);
            }
          }
        } else if (rng() < 0.3) {
          var a = movableSingles[Math.floor(rng() * S_mov)], ca = cls[a];
          var cb = Math.floor(rng() * k);
          if (cb === ca || size[ca] <= minSize || size[cb] >= maxSize) continue;
          delta = removeGain(a); unplace(a); delta += addCost(a, cb);
          if (delta <= 0 || rng() < Math.exp(-delta / T)) {
            place(a, cb); cost += delta;
            if (C_mov > 0) moveSingleTrack(a, ca, cb);
          } else {
            place(a, ca);
          }
        } else {
          var a2 = movableSingles[Math.floor(rng() * S_mov)], ca2 = cls[a2];
          var b = movableSingles[Math.floor(rng() * S_mov)], cb2 = cls[b];
          if (cb2 === ca2) continue;
          delta = removeGain(a2); unplace(a2);
          delta += removeGain(b); unplace(b);
          delta += addCost(a2, cb2); place(a2, cb2);
          delta += addCost(b, ca2);
          if (delta <= 0 || rng() < Math.exp(-delta / T)) {
            place(b, ca2); cost += delta;
            if (C_mov > 0) { moveSingleTrack(a2, ca2, cb2); moveSingleTrack(b, cb2, ca2); }
          } else {
            unplace(a2); place(a2, ca2); place(b, cb2);
          }
        }
        if (cost < bestCost - 1e-9) { bestCost = cost; bestCls = cls.slice(); }
      }
    }

    // 최종 bestCls 기준 정확한 비용 재계산 (부동소수점 누적 오차 제거)
    var exactCnt = [];
    for (c = 0; c < k; c++) exactCnt.push(new Array(F).fill(0));
    for (i2 = 0; i2 < N; i2++) {
      var clFinal = bestCls[i2];
      if (clFinal < 0) continue;
      var ftFinal = feats[i2];
      for (x = 0; x < ftFinal.ids.length; x++) exactCnt[clFinal][ftFinal.ids[x]] += ftFinal.vals[x];
    }
    return { cls: bestCls, cost: rbTotalCost_(m, bestCls, exactCnt) };
  }

  var best = null, restarts = opts.restarts || 3;
  for (var r = 0; r < restarts; r++) {
    var res = runOnce();
    if (!best || res.cost < best.cost) best = res;
  }

  return {
    cls: best.cls.map(function (c) { return c + 1; }),
    cost: best.cost,
    violations: rbCollectViolations_(m, best.cls),
    unknownSep: m.unknownSep
  };
}

/* =========================== 수동 배정 평가 =========================== */

function rbEvaluate(students, opts) {
  opts = opts || {};
  var k = opts.k;
  var m = rbBuildModel_(students, opts);
  var cnt = [];
  for (var c = 0; c < k; c++) cnt.push(new Array(m.F).fill(0));
  var cls = students.map(function (s) {
    return (s.assigned >= 1 && s.assigned <= k) ? s.assigned - 1 : -1;
  });
  for (var i = 0; i < students.length; i++) {
    var cl = cls[i];
    if (cl < 0) continue;
    var ft = m.feats[i];
    for (var x = 0; x < ft.ids.length; x++) cnt[cl][ft.ids[x]] += ft.vals[x];
  }
  return {
    cost: rbTotalCost_(m, cls, cnt),
    violations: rbCollectViolations_(m, cls)
  };
}

/* =========================== 새번호 부여 =========================== */

/** 새번호: 반별로 정렬 방식에 따라 1번부터 */
function rbNumber(students, cls, k, mode) {
  var nums = new Array(students.length).fill(0);
  for (var c = 1; c <= k; c++) {
    var idx = [];
    cls.forEach(function (x, i) { if (x === c) idx.push(i); });
    var gRank = function (g) {
      if (mode === RB.NUMBERING[2]) return 0;
      var first = mode === RB.NUMBERING[1] ? '여' : '남';
      return g === first ? 0 : (g === '남' || g === '여') ? 1 : 2;
    };
    idx.sort(function (a, b) {
      var d = gRank(students[a].gender) - gRank(students[b].gender);
      if (d) return d;
      return students[a].name.localeCompare(students[b].name, 'ko');
    });
    idx.forEach(function (i, n) { nums[i] = n + 1; });
  }
  return nums;
}

// Node 테스트용 (Apps Script 에서는 무시됨)
if (typeof module !== 'undefined') {
  module.exports = {
    RB: RB,
    rbParseTags: rbParseTags,
    rbNormId_: rbNormId_,
    rbExpandRelationGroups: rbExpandRelationGroups,
    rbScoreBands_: rbScoreBands_,
    rbValidate: rbValidate,
    rbAssignCore: rbAssignCore,
    rbEvaluate: rbEvaluate,
    rbNumber: rbNumber,
    rbDefaultWeightsMap_: rbDefaultWeightsMap_,
    rbFlagWeight_: rbFlagWeight_,
    rbSetFlags_: rbSetFlags_,
    rbRosterHeaders_: rbRosterHeaders_,
    rbFlagColumnPlan_: rbFlagColumnPlan_,
    rbLevelByCurrentClass_: rbLevelByCurrentClass_
  };
}
