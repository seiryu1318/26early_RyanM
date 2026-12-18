/**
 * 수시모집 합불 조회/입력 API
 * Google Sheets "편집" 탭(A:U)을 읽고 Q:U만 갱신합니다.
 *
 * 배포 전 Apps Script 프로젝트 설정 > 스크립트 속성에
 * ACCESS_PASSWORD와 SESSION_SECRET을 반드시 등록하세요.
 */

const CONFIG = Object.freeze({
  spreadsheetId: '1giYYR1RO7jBVusFqtOaDdUs-KbE_wYmbm5nonsO54uI',
  sheetName: '편집',
  headerRow: 1,
  firstDataRow: 2,
  totalColumns: 21,
  maxSearchResults: 250,
  lockWaitMs: 20000,
  rowsCacheLockWaitMs: 6000,
  rowsCachePrefix: 'admissions-rows-v8',
  rowsCacheTtlSeconds: 21600,
  rowsCacheChunkChars: 80000,
  rowsCacheMaxChunks: 24,
  searchIndexCachePrefix: 'admissions-search-index-v7',
  searchMatchCachePrefix: 'admissions-search-match-v11',
  metaCachePrefix: 'admissions-meta-v9',
  overallSummaryCachePrefix: 'admissions-overall-summary-v2',
  overallSummaryProperty: 'ADMISSIONS_OVERALL_SUMMARY_V2',
  searchMatchCacheTtlSeconds: 600,
  searchResponseCachePrefix: 'admissions-search-response-v9',
  searchResponseCacheTtlSeconds: 600,
  searchResponseCacheSlots: 64,
  searchCacheMaxValueBytes: 90000,
  mutationReceiptCachePrefix: 'admissions-mutation-receipt-v1',
  mutationReceiptTtlSeconds: 21600,
  // Invalidate all pre-migration snapshots with the old six-field result layout.
  dataRevisionProperty: 'DATA_REVISION_V3',
  // A:P 검색 원자료와 Q:U 결과 리비전을 분리합니다. 결과 저장은 공개
  // data revision만 바꾸고, 검색 인덱스는 source revision을 계속 재사용합니다.
  sourceRevisionProperty: 'SOURCE_REVISION_V1',
  passwordProperty: 'ACCESS_PASSWORD',
  sessionSecretProperty: 'SESSION_SECRET',
  sessionDurationMs: 3 * 60 * 60 * 1000,
});

const EXPECTED_HEADERS = Object.freeze([
  '대학구분', '재학여부', '재학년도', '반', '번호', '성명', '대학명',
  '모집시기', '전형유형', '선발유형', '계열', '전형명', '모집단위',
  '(원본)평가단위명', '생년월일', '수험번호', '1단계 합격', '최종 합격',
  '불합격 사유', '최초 충원번호', '최종 충원번호',
]);

const COL = Object.freeze({
  universityType: 0, // A 대학구분
  enrollment: 1,     // B 재학여부
  schoolYear: 2,     // C 재학년도
  classNo: 3,        // D 반
  studentNo: 4,      // E 번호
  name: 5,           // F 성명
  university: 6,     // G 대학명
  season: 7,         // H 모집시기
  admissionType: 8,  // I 전형유형
  selectionType: 9,  // J 선발유형
  track: 10,         // K 계열
  admissionName: 11, // L 전형명
  department: 12,    // M 모집단위
  originalUnit: 13,  // N 원본 평가단위명
  birthdate: 14,     // O 생년월일
  examNo: 15,        // P 수험번호
  stage1: 16,        // Q 1단계 합격
  finalResult: 17,   // R 최종 합격
  failureReason: 18, // S 불합격 사유
  firstWait: 19,     // T 최초 충원번호
  finalWait: 20,     // U 최종 충원번호
});

const ALLOWED = Object.freeze({
  stage1: ['', '합격', '불합격'],
  finalResult: ['', '합격', '불합격', '충원합격', '예비'],
  failureReason: ['', '미응시', '최저미충족', '불합격', '1단계 불합격', '예비'],
});
const RESULT_KEYS = Object.freeze(['stage1', 'finalResult', 'failureReason', 'firstWait', 'finalWait']);
const WAIT_RANK_MAX_LENGTH = 40;
const SEARCH_FILTER_KEYS = Object.freeze([
  'university', 'name', 'admissionName', 'recruitmentUnit', 'universityType', 'enrollment', 'classNo',
  'detailName', 'detailUniversity', 'track', 'admissionType', 'detailAdmissionName',
  'includeCampuses', 'universityList', 'admissionList', 'unitList',
]);
const SEARCH_VALUE_FILTER_KEYS = Object.freeze(
  SEARCH_FILTER_KEYS.filter(key => key !== 'includeCampuses')
);
const EXACT_CANDIDATE_FIELDS = Object.freeze([
  'universityType', 'enrollment', 'classNo', 'track', 'admissionType',
]);

let RUNTIME_SEARCH_INDEX_ = null;
const SEARCH_METRICS_ = {
  runtimeIndexBuilds: 0,
  normalizedRowsBuilt: 0,
  candidateMapBuilds: 0,
  persistentUniversityCacheHits: 0,
  matchCacheHits: 0,
  matchCacheMisses: 0,
  responseCacheHits: 0,
  responseCacheMisses: 0,
  metaCacheHits: 0,
};

function doGet(e) {
  if (e && e.parameter && String(e.parameter.bridge || '') === '1') {
    const parentOrigin = allowedBridgeParentOrigin_(e.parameter.parentOrigin);
    const bridgeToken = validBridgeToken_(e.parameter.bridgeToken);
    return HtmlService
      .createHtmlOutput(apiBridgeHtml_(parentOrigin, bridgeToken))
      .setTitle('Admissions API Bridge')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
  return json_({
    ok: true,
    service: 'admissions-result-sync',
    message: 'POST 요청을 사용하세요.',
    serverTime: new Date().toISOString(),
  });
}

function doPost(e) {
  try {
    const payload = parsePayload_(e);
    return json_(dispatchApiPayload_(payload));
  } catch (error) {
    return json_(apiErrorResponse_(error));
  }
}

/**
 * HtmlService 브리지의 google.script.run이 호출하는 공개 함수입니다.
 * 기존 POST API와 같은 인증·검증·저장 경로를 그대로 사용합니다.
 */
function bridgeApi(payloadJson) {
  try {
    const payload = JSON.parse(String(payloadJson || '{}'));
    return dispatchApiPayload_(payload);
  } catch (error) {
    return apiErrorResponse_(error);
  }
}

function dispatchApiPayload_(payload) {
  if (String(payload.action || '') === 'login') {
    return login_(payload.password, payload.includeMeta === true, payload.includeOverallSummary === true);
  }
  const scriptProperties = PropertiesService.getScriptProperties().getProperties();
  requireSession_(payload.sessionToken, scriptProperties);

  switch (String(payload.action || '')) {
    case 'health':
      return { ok: true, serverTime: new Date().toISOString() };
    case 'revision':
      return getRevision_(scriptProperties);
    case 'overallSummary':
      return overallSummary_(payload.knownRevision, scriptProperties);
    case 'meta':
      return getMeta_();
    case 'universities':
      return getUniversitySuggestions_(payload.query);
    case 'search':
      return search_(payload.filters || {}, scriptProperties, payload.allowEmpty === true);
    case 'sync':
      return syncSearch_(
        payload.filters || {},
        payload.knownRevision,
        payload.force === true,
        scriptProperties,
        payload.allowEmpty === true
      );
    case 'export':
      return export_(payload.filters || {}, payload.allowEmpty === true);
    case 'save':
      return save_(payload);
    default:
      throw apiError_('UNKNOWN_ACTION', '지원하지 않는 요청입니다.');
  }
}

function apiErrorResponse_(error) {
  return {
    ok: false,
    code: error && error.code ? error.code : 'SERVER_ERROR',
    message: safeErrorMessage_(error),
    details: error && error.details ? error.details : undefined,
    serverTime: new Date().toISOString(),
  };
}

function allowedBridgeParentOrigin_(value) {
  const origin = String(value || '').trim();
  return [
    'https://seiryu1318.github.io',
    'http://127.0.0.1:8765',
    'http://localhost:8765',
  ].indexOf(origin) >= 0 ? origin : '';
}

function validBridgeToken_(value) {
  const token = String(value || '').trim();
  return /^[A-Za-z0-9_-]{16,128}$/.test(token) ? token : '';
}

function apiBridgeHtml_(parentOrigin, bridgeToken) {
  const parentOriginJson = JSON.stringify(String(parentOrigin || ''));
  const bridgeTokenJson = JSON.stringify(String(bridgeToken || ''));
  return `<!doctype html>
<html lang="ko"><head><meta charset="utf-8"><meta name="robots" content="noindex"></head>
<body><script>
(() => {
  'use strict';
  const parentOrigin = ${parentOriginJson};
  const bridgeToken = ${bridgeTokenJson};
  if (!parentOrigin || !bridgeToken) return;

  const send = (target, message) => target.postMessage({ ...message, bridgeToken }, parentOrigin);
  window.addEventListener('message', event => {
    if (event.source !== top || event.origin !== parentOrigin) return;
    const request = event.data || {};
    if (request.type !== 'admissions-bridge-request'
        || request.bridgeToken !== bridgeToken || !request.id) return;
    // WebKit may clear even a captured MessageEvent.source WindowProxy before
    // the asynchronous google.script.run callback. The request was already
    // verified as coming from top, so resolve top again when sending the reply.
    const requestId = request.id;
    const payloadJson = JSON.stringify(request.payload || {});
    google.script.run
      .withSuccessHandler(result => send(top, {
        type: 'admissions-bridge-response', id: requestId, result
      }))
      .withFailureHandler(error => send(top, {
        type: 'admissions-bridge-response', id: requestId,
        error: error && error.message ? error.message : '서버 요청에 실패했습니다.'
      }))
      .bridgeApi(payloadJson);
  });
  send(top, { type: 'admissions-bridge-ready' });
})();
</script></body></html>`;
}

function parsePayload_(e) {
  if (!e || !e.postData || !e.postData.contents) {
    throw apiError_('EMPTY_REQUEST', '요청 내용이 없습니다.');
  }
  try {
    return JSON.parse(e.postData.contents);
  } catch (error) {
    throw apiError_('INVALID_JSON', '요청 형식이 올바르지 않습니다.');
  }
}

function login_(providedPassword, includeMeta, includeOverallSummary) {
  const properties = PropertiesService.getScriptProperties().getProperties();
  const savedPassword = properties[CONFIG.passwordProperty];
  const sessionSecret = properties[CONFIG.sessionSecretProperty];
  if (!savedPassword || !sessionSecret) {
    throw apiError_('AUTH_NOT_CONFIGURED', '관리자가 로그인 설정을 완료하지 않았습니다.');
  }
  if (!providedPassword || !constantTimeEqual_(String(providedPassword), String(savedPassword))) {
    throw apiError_('INVALID_PASSWORD', '비밀번호가 올바르지 않습니다.');
  }

  // includeMeta=false인 대부분의 로그인은 시트를 읽지 않고 인증만 완료합니다.
  // 필요한 경우에만 기존과 같이 meta를 함께 반환합니다.
  const meta = includeMeta ? getMeta_() : null;
  const expiresAt = Date.now() + CONFIG.sessionDurationMs;
  const payload = base64UrlEncode_(JSON.stringify({
    exp: expiresAt,
    nonce: Utilities.getUuid(),
  }));
  const signature = sign_(payload, sessionSecret);
  const revision = meta ? meta.revision : (properties[CONFIG.dataRevisionProperty] || '0');
  return {
    ok: true,
    sessionToken: payload + '.' + signature,
    expiresAt,
    revision,
    sourceRevision: meta ? meta.sourceRevision :
      (properties[CONFIG.sourceRevisionProperty] || properties[CONFIG.dataRevisionProperty] || '0'),
    meta: meta || undefined,
    overallSummary: includeOverallSummary
      ? readPublishedOverallSummary_(revision, properties) || readOverallSummaryCache_(revision) || undefined
      : undefined,
    serverTime: new Date().toISOString(),
  };
}

function requireSession_(token, properties) {
  const source = properties || PropertiesService.getScriptProperties().getProperties();
  const sessionSecret = source[CONFIG.sessionSecretProperty];
  if (!sessionSecret) throw apiError_('AUTH_NOT_CONFIGURED', '관리자가 로그인 설정을 완료하지 않았습니다.');
  const parts = String(token || '').split('.');
  if (parts.length !== 2 || !constantTimeEqual_(parts[1], sign_(parts[0], sessionSecret))) {
    throw apiError_('UNAUTHORIZED', '로그인이 필요합니다.');
  }
  let session;
  try {
    session = JSON.parse(base64UrlDecode_(parts[0]));
  } catch (_) {
    throw apiError_('UNAUTHORIZED', '로그인이 필요합니다.');
  }
  if (!session.exp || Number(session.exp) <= Date.now()) {
    throw apiError_('SESSION_EXPIRED', '로그인 시간이 만료되었습니다.');
  }
}

function getMeta_() {
  const properties = PropertiesService.getScriptProperties().getProperties();
  const revision = properties[CONFIG.dataRevisionProperty] || '0';
  const sourceRevision = properties[CONFIG.sourceRevisionProperty] || revision;
  // 메타는 A:P에서만 만들어지므로 Q:U 결과 저장 뒤에도 그대로 유효합니다.
  // source revision으로 바로 조회하면 rows manifest와 압축 rows를 읽지 않습니다.
  const earlyCached = readMetaCache_(sourceRevision, '');
  if (earlyCached) {
    SEARCH_METRICS_.metaCacheHits += 1;
    return {
      ok: true,
      options: earlyCached.options,
      rowCount: earlyCached.rowCount,
      revision,
      sourceRevision,
      serverTime: new Date().toISOString(),
    };
  }

  const snapshot = getRowsSnapshot_();
  const sourceIdentity = sourceIdentityForSnapshot_(snapshot);
  const cached = readMetaCache_(sourceIdentity, '');
  if (cached) {
    SEARCH_METRICS_.metaCacheHits += 1;
    return {
      ok: true,
      options: cached.options,
      rowCount: cached.rowCount,
      revision: snapshot.revision,
      sourceRevision: sourceIdentity,
      serverTime: new Date().toISOString(),
    };
  }

  const rows = snapshot.rows;
  const options = buildMetaOptions_(rows);

  // 메타데이터를 만들 때 이미 모든 행을 훑으므로 다음 검색을 위한
  // exact 후보 맵도 함께 준비합니다. 대학 맵은 ScriptCache에도 저장되어
  // 다음 요청이 다른 Apps Script 인스턴스에 도착해도 재사용됩니다.
  const searchIndex = getRuntimeSearchIndex_(snapshot);
  ensureCandidateMap_(searchIndex, 'university');

  const result = {
    options,
    rowCount: rows.length,
  };
  writeMetaCache_(sourceIdentity, '', result);
  return {
    ok: true,
    ...result,
    revision: snapshot.revision,
    sourceRevision: sourceIdentity,
    serverTime: new Date().toISOString(),
  };
}

function buildMetaOptions_(rows) {
  const buckets = {
    universityTypes: new Set(),
    enrollments: new Set(),
    classes: new Set(),
    tracks: new Set(),
    admissionTypes: new Set(),
    universities: new Set(),
    names: new Set(),
    admissionNames: new Set(),
    recruitmentUnits: new Set(),
  };
  const universityContexts = Object.create(null);
  const add = (bucket, value) => {
    const cleaned = text_(value).trim();
    if (cleaned) bucket.add(cleaned);
  };
  rows.forEach(row => {
    const admissionName = resolveAdmissionName_(row);
    add(buckets.universityTypes, row[COL.universityType]);
    add(buckets.enrollments, row[COL.enrollment]);
    add(buckets.classes, row[COL.classNo]);
    add(buckets.tracks, row[COL.track]);
    add(buckets.admissionTypes, normalizeAdmissionTypeForRow_(row));
    add(buckets.universities, row[COL.university]);
    add(buckets.names, row[COL.name]);
    add(buckets.admissionNames, admissionName);
    add(buckets.recruitmentUnits, row[COL.department]);
    const university = text_(row[COL.university]).trim();
    if (university) {
      if (!universityContexts[university]) {
        universityContexts[university] = {
          admissionNames: new Set(),
          recruitmentUnits: new Set(),
        };
      }
      add(universityContexts[university].admissionNames, admissionName);
      add(universityContexts[university].recruitmentUnits, row[COL.department]);
    }
  });
  const sorted = bucket => Array.from(bucket).sort((a, b) => a.localeCompare(b, 'ko'));
  const universities = sorted(buckets.universities);
  const admissionNames = sorted(buckets.admissionNames);
  const recruitmentUnits = sorted(buckets.recruitmentUnits);
  const admissionNameIndexes = new Map(admissionNames.map((value, index) => [value, index]));
  const recruitmentUnitIndexes = new Map(recruitmentUnits.map((value, index) => [value, index]));
  const admissionNameIndexesByUniversity = universities.map(university => (
    sorted(universityContexts[university] && universityContexts[university].admissionNames || [])
      .map(value => admissionNameIndexes.get(value))
      .filter(index => Number.isInteger(index))
  ));
  const recruitmentUnitIndexesByUniversity = universities.map(university => (
    sorted(universityContexts[university] && universityContexts[university].recruitmentUnits || [])
      .map(value => recruitmentUnitIndexes.get(value))
      .filter(index => Number.isInteger(index))
  ));
  return {
    universityTypes: sorted(buckets.universityTypes),
    enrollments: sorted(buckets.enrollments),
    classes: Array.from(buckets.classes).sort((a, b) => Number(a) - Number(b)),
    tracks: sorted(buckets.tracks),
    admissionTypes: sorted(buckets.admissionTypes),
    universities,
    names: sorted(buckets.names),
    admissionNames,
    recruitmentUnits,
    admissionNameIndexesByUniversity,
    recruitmentUnitIndexesByUniversity,
  };
}

function getUniversitySuggestions_(query) {
  const q = normalizeUniversity_(query);
  if ([...q].length < 2) {
    return { ok: true, suggestions: [], serverTime: new Date().toISOString() };
  }

  const meta = getMeta_();
  const universities = meta.options.universities || [];
  const requested = universityIdentity_(q);
  const rank = name => {
    const source = universityIdentity_(name);
    if (source.key === requested.key) return 0;
    if (requested.isCampus && source.alias === requested.alias &&
      source.campusAlias === requested.campusAlias) return 0;
    if (!requested.isCampus && source.alias === requested.alias) {
      if (!source.isCampus) return 0;
      return source.campusAlias === primaryCampusAlias_(requested.alias) ? 1 : 2;
    }
    const normalized = normalizeUniversity_(name);
    return normalized.startsWith(q) ? 3 : 4;
  };

  const suggestions = universities
    .filter(name => {
      if (normalizeUniversity_(name).includes(q)) return true;
      if (!requested.isCampus) return false;
      const source = universityIdentity_(name);
      return source.isCampus && source.alias === requested.alias &&
        source.campusAlias === requested.campusAlias;
    })
    .sort((left, right) => rank(left) - rank(right) || left.localeCompare(right, 'ko'));

  return { ok: true, suggestions, serverTime: new Date().toISOString() };
}

function search_(rawFilters, properties, allowEmpty) {
  const filters = sanitizeFilters_(rawFilters);
  if (!hasSearchCondition_(filters) && allowEmpty !== true) {
    throw apiError_('FILTER_REQUIRED', '검색 조건을 한 가지 이상 입력해 주세요.');
  }
  const fullSearch = Boolean(filters.universityList || filters.admissionList || filters.unitList) || (allowEmpty === true && !hasSearchCondition_(filters));

  // Most repeat searches can be answered without downloading and inflating the
  // full rows snapshot. The cache identity includes both the data revision and
  // the concrete snapshot generation, so a refreshed sheet can never reuse an
  // older result even when filters are identical.
  const initialRevision = properties
    ? (properties[CONFIG.dataRevisionProperty] || '0')
    : getRevisionPair_().revision;
  const descriptor = readRowsCacheDescriptor_(initialRevision);
  if (descriptor && !fullSearch) {
    const cachedResponse = readSearchResponseCache_(
      initialRevision,
      descriptor.snapshotToken,
      filters
    );
    const validatedRevisionPair = cachedResponse && getRevisionPair_();
    if (validatedRevisionPair && validatedRevisionPair.revision === initialRevision) {
      SEARCH_METRICS_.responseCacheHits += 1;
      return {
        ok: true,
        ...cachedResponse,
        revision: initialRevision,
        sourceRevision: validatedRevisionPair.sourceRevision,
        serverTime: new Date().toISOString(),
      };
    }
  }
  SEARCH_METRICS_.responseCacheMisses += 1;

  const snapshot = getRowsSnapshot_();
  const rows = snapshot.rows;
  const match = findMatchingRowIndexes_(snapshot, filters);
  const visibleIndexes = fullSearch
    ? match.rowIndexes
    : match.rowIndexes.slice(0, CONFIG.maxSearchResults);
  const versionsByResult = new Map();
  const matches = visibleIndexes.map(rowIndex => (
    toRecord_(rows[rowIndex], CONFIG.firstDataRow + rowIndex, versionsByResult)
  ));
  const totalMatches = match.rowIndexes.length;

  const result = {
    records: matches,
    totalMatches,
    truncated: !fullSearch && totalMatches > matches.length,
    summary: summarizeResultRows_(rows, match.rowIndexes),
  };
  if (!fullSearch) writeSearchResponseCache_(snapshot.revision, snapshot.snapshotToken, filters, result);
  return {
    ok: true,
    ...result,
    revision: snapshot.revision,
    sourceRevision: sourceIdentityForSnapshot_(snapshot),
    serverTime: new Date().toISOString(),
  };
}

function overallSummaryCacheKey_(revision) {
  return CONFIG.overallSummaryCachePrefix + ':' + revision;
}

function readOverallSummaryCache_(revision) {
  try {
    const raw = CacheService.getScriptCache().get(overallSummaryCacheKey_(revision));
    const summary = raw ? JSON.parse(raw) : null;
    return summary && validSearchSummary_(summary, summary.applications) ? summary : null;
  } catch (_) {
    return null;
  }
}

function readPublishedOverallSummary_(revision, properties) {
  try {
    const raw = properties[CONFIG.overallSummaryProperty];
    const saved = raw ? JSON.parse(raw) : null;
    const summary = saved && saved.revision === revision ? saved.summary : null;
    return summary && validSearchSummary_(summary, summary.applications) ? summary : null;
  } catch (_) {
    return null;
  }
}

function publishOverallSummaryIfCurrent_(revision, summary) {
  try {
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(0)) return;
    try {
      if (getDataRevision_() === revision) {
        PropertiesService.getScriptProperties().setProperty(
          CONFIG.overallSummaryProperty, JSON.stringify({ revision, summary })
        );
      }
    } finally {
      lock.releaseLock();
    }
  } catch (_) {
    // The authenticated response can still use the freshly computed summary.
  }
}

function overallSummary_(knownRevision, properties) {
  const current = getRevision_(properties);
  if (cleanText_(knownRevision, 256) === current.revision) return { ...current, notModified: true };
  const published = readPublishedOverallSummary_(current.revision, properties);
  if (published) return { ...current, summary: published };
  const cached = readOverallSummaryCache_(current.revision);
  if (cached) {
    publishOverallSummaryIfCurrent_(current.revision, cached);
    return { ...current, summary: cached };
  }

  const snapshot = getRowsSnapshot_();
  const summary = summarizeResultRows_(snapshot.rows);
  putCacheSafely_(overallSummaryCacheKey_(snapshot.revision), JSON.stringify(summary), CONFIG.rowsCacheTtlSeconds);
  publishOverallSummaryIfCurrent_(snapshot.revision, summary);
  return { ok: true, summary, revision: snapshot.revision,
    sourceRevision: sourceIdentityForSnapshot_(snapshot), serverTime: new Date().toISOString() };
}

function summarizeResultRows_(rows, rowIndexes) {
  const summary = {
    applications: rowIndexes ? rowIndexes.length : rows.length,
    enrollmentApplications: { enrolled: 0, graduates: 0 },
    unentered: 0,
    stage1Passed: 0,
    stage1Enrollment: { enrolled: 0, graduates: 0 },
    initial: { total: 0, enrolled: 0, graduates: 0 },
    waitlist: { total: 0, enrolled: 0, graduates: 0 },
    reserve: { total: 0, enrolled: 0, graduates: 0 },
  };
  for (let index = 0; index < summary.applications; index += 1) {
    adjustSummaryForRow_(summary, rows[rowIndexes ? rowIndexes[index] : index], 1);
  }
  return summary;
}

function adjustSummaryForRow_(summary, row, delta) {
  const enrollment = text_(row[COL.enrollment]).trim();
  const cohort = enrollment === '재학생' ? 'enrolled' : enrollment === '졸업생' ? 'graduates' : '';
  const finalResult = text_(row[COL.finalResult]).trim();
  if (text_(row[COL.stage1]).trim() === '합격') {
    summary.stage1Passed += delta;
    if (cohort) summary.stage1Enrollment[cohort] += delta;
  }
  if (cohort) summary.enrollmentApplications[cohort] += delta;
  if (!finalResult || finalResult === '미입력') summary.unentered += delta;
  const group = finalResult === '합격' ? summary.initial : finalResult === '충원합격' ? summary.waitlist
    : finalResult === '예비' ? summary.reserve : null;
  if (!group) return;
  group.total += delta;
  if (cohort) group[cohort] += delta;
}
function validSearchSummary_(summary, totalMatches) {
  if (!Number.isSafeInteger(totalMatches) || totalMatches < 0
      || !summary || typeof summary !== 'object' || summary.applications !== totalMatches) return false;
  const validCount = count => Number.isInteger(count) && count >= 0 && count <= totalMatches;
  if (!validCount(summary.unentered) || !validCount(summary.stage1Passed)) return false;
  const applications = summary.enrollmentApplications;
  if (!applications || !validCount(applications.enrolled) || !validCount(applications.graduates)
    || applications.enrolled + applications.graduates > totalMatches) return false;
  const stage1 = summary.stage1Enrollment;
  if (!stage1 || !validCount(stage1.enrolled) || !validCount(stage1.graduates)
    || stage1.enrolled + stage1.graduates > summary.stage1Passed
    || stage1.enrolled > applications.enrolled || stage1.graduates > applications.graduates) return false;
  for (const key of ['initial', 'waitlist', 'reserve']) {
    const group = summary[key];
    if (!group || !validCount(group.total) || !validCount(group.enrolled)
      || !validCount(group.graduates) || group.enrolled + group.graduates > group.total) return false;
  }
  if (summary.initial.enrolled + summary.waitlist.enrolled + summary.reserve.enrolled > applications.enrolled
    || summary.initial.graduates + summary.waitlist.graduates + summary.reserve.graduates > applications.graduates) return false;
  return summary.unentered + summary.initial.total + summary.waitlist.total + summary.reserve.total <= totalMatches;
}

function syncSearch_(rawFilters, knownRevision, force, properties, allowEmpty) {
  const filters = sanitizeFilters_(rawFilters);
  if (!hasSearchCondition_(filters) && allowEmpty !== true) {
    throw apiError_('FILTER_REQUIRED', '검색 조건을 한 가지 이상 입력해 주세요.');
  }
  const source = properties || PropertiesService.getScriptProperties().getProperties();
  const revision = source[CONFIG.dataRevisionProperty] || '0';
  if (!force && cleanText_(knownRevision, 256) === revision) {
    return {
      ok: true,
      notModified: true,
      revision,
      sourceRevision: source[CONFIG.sourceRevisionProperty] || revision,
      serverTime: new Date().toISOString(),
    };
  }
  return { ...search_(filters, source, allowEmpty === true), notModified: false };
}

function getRevision_(properties) {
  const source = properties || PropertiesService.getScriptProperties().getProperties();
  return {
    ok: true,
    revision: source[CONFIG.dataRevisionProperty] || '0',
    sourceRevision: source[CONFIG.sourceRevisionProperty] || source[CONFIG.dataRevisionProperty] || '0',
    serverTime: new Date().toISOString(),
  };
}

function export_(rawFilters, allowEmpty) {
  const filters = sanitizeFilters_(rawFilters);
  if (!hasSearchCondition_(filters) && allowEmpty !== true) {
    throw apiError_('FILTER_REQUIRED', '검색 조건을 한 가지 이상 입력해 주세요.');
  }

  const snapshot = getRowsSnapshot_();
  const match = findMatchingRowIndexes_(snapshot, filters);
  const rows = match.rowIndexes.map(rowIndex => snapshot.rows[rowIndex]);
  return {
    ok: true,
    headers: EXPECTED_HEADERS.slice(),
    rows,
    totalMatches: rows.length,
    revision: snapshot.revision,
    sourceRevision: sourceIdentityForSnapshot_(snapshot),
    serverTime: new Date().toISOString(),
  };
}

function save_(payload) {
  const recordId = cleanText_(payload.recordId, 128);
  const expectedVersion = cleanText_(payload.expectedVersion, 128);
  const mutationId = validateMutationId_(payload.mutationId);
  const requestedRowNumber = Number(payload.rowNumber);
  const values = payload.values || {};
  if (!recordId) throw apiError_('RECORD_ID_REQUIRED', '저장할 학생 정보가 없습니다.');
  if (!expectedVersion) {
    throw apiError_('VERSION_REQUIRED', '자료 버전이 없습니다. 다시 검색한 뒤 저장해 주세요.');
  }

  const lock = LockService.getScriptLock();
  let lockHeld = false;
  lock.waitLock(CONFIG.lockWaitMs);
  lockHeld = true;
  try {
    const sheet = getSheet_();
    assertSchema_(sheet);
    const lastRow = sheet.getLastRow();
    if (lastRow < CONFIG.firstDataRow) throw apiError_('NOT_FOUND', '저장할 행을 찾지 못했습니다.');

    let rowIndex = -1;
    let current = null;
    if (Number.isInteger(requestedRowNumber) && requestedRowNumber >= CONFIG.firstDataRow && requestedRowNumber <= lastRow) {
      const candidate = sheet.getRange(requestedRowNumber, 1, 1, CONFIG.totalColumns).getDisplayValues()[0];
      if (makeRecordId_(candidate) === recordId) {
        rowIndex = requestedRowNumber - CONFIG.firstDataRow;
        current = candidate;
      }
    }

    if (!current) {
      const rows = sheet
        .getRange(CONFIG.firstDataRow, 1, lastRow - CONFIG.headerRow, CONFIG.totalColumns)
        .getDisplayValues();
      for (let i = 0; i < rows.length; i += 1) {
        if (makeRecordId_(rows[i]) === recordId) {
          if (rowIndex !== -1) {
            throw apiError_('DUPLICATE_RECORD', '동일한 학생·대학·전형·수험번호 자료가 중복되어 저장하지 않았습니다.');
          }
          rowIndex = i;
          current = rows[i];
        }
      }
    }
    if (rowIndex === -1) throw apiError_('NOT_FOUND', '자료가 변경되었거나 해당 행을 찾지 못했습니다. 다시 검색해 주세요.');

    const sheetRow = CONFIG.firstDataRow + rowIndex;
    if (mutationId && hasMutationReceipt_(recordId, mutationId)) {
      // A response can be lost after the write commits. A completed operation
      // is acknowledged with the CURRENT row, never replayed over later edits.
      return {
        ok: true,
        record: toRecord_(current, sheetRow),
        revision: getDataRevision_(),
        sourceRevision: getSourceRevision_(),
        serverTime: new Date().toISOString(),
      };
    }

    const currentVersion = makeVersion_(current);
    const lockedStage1 = normalize_(current[COL.selectionType]) === '일괄합산' ||
      normalize_(current[COL.stage1]) === '일괄합산';
    const requested = {
      stage1: lockedStage1 ? '일괄합산' : validateEnum_(values.stage1, ALLOWED.stage1, '1단계 합격'),
      finalResult: validateEnum_(values.finalResult, ALLOWED.finalResult, '최종 합격'),
      failureReason: validateEnum_(values.failureReason, ALLOWED.failureReason, '불합격 사유'),
      firstWait: values.firstWait,
      finalWait: values.finalWait,
    };
    const currentValues = resultValuesFromRow_(current, lockedStage1);
    const mergeRequest = normalizeMergeRequest_(payload, currentValues, requested, lockedStage1);
    const changedKeys = mergeRequest.changedKeys;
    if (changedKeys.includes('firstWait')) {
      requested.firstWait = validateRank_(requested.firstWait, currentValues.firstWait, '최초 충원번호');
    }
    if (changedKeys.includes('finalWait')) {
      requested.finalWait = validateRank_(requested.finalWait, currentValues.finalWait, '최종 충원번호');
    }
    const baseValues = mergeRequest.baseValues;
    const effectiveMerge = effectiveMergeRequest_(
      current[COL.selectionType],
      currentValues,
      mergeRequest
    );
    const effectiveChangedKeys = effectiveMerge.changedKeys;
    const effectiveRequested = effectiveMerge.requested;

    if (mutationId && payload.uncertainRetry === true) {
      const uncertainFields = effectiveChangedKeys.filter(key => currentValues[key] !== effectiveRequested[key]);
      if (uncertainFields.length) {
        // Receipt caches can expire or be evicted. Without proof that an
        // ambiguous prior attempt completed, never reapply its intent over
        // another user's later value, including a change back to the base.
        const conflict = apiError_(
          'FIELD_CONFLICT',
          '이전 저장의 완료 여부를 확인할 수 없습니다. 현재 값과 내 입력을 확인해 주세요.'
        );
        conflict.details = {
          current: toRecord_(current, sheetRow),
          conflictingFields: uncertainFields,
          uncertainRetry: true,
        };
        throw conflict;
      }
    }

    if (currentVersion !== expectedVersion && mergeRequest.supportsFieldMerge) {
      const conflictingFields = effectiveChangedKeys.filter(key => (
        currentValues[key] !== baseValues[key] && currentValues[key] !== effectiveRequested[key]
      ));
      if (conflictingFields.length) {
        const conflict = apiError_(
          'FIELD_CONFLICT',
          '같은 항목을 다른 사용자가 먼저 저장했습니다. 먼저 반영된 값을 유지했습니다.'
        );
        conflict.details = {
          current: toRecord_(current, CONFIG.firstDataRow + rowIndex),
          conflictingFields,
        };
        throw conflict;
      }
    } else if (currentVersion !== expectedVersion) {
      const conflict = apiError_('CONFLICT', '다른 사용자가 먼저 수정했습니다. 최신 값을 불러왔습니다.');
      conflict.details = { current: toRecord_(current, CONFIG.firstDataRow + rowIndex) };
      throw conflict;
    }

    const merged = { ...currentValues };
    effectiveChangedKeys.forEach(key => { merged[key] = effectiveRequested[key]; });

    const noChange = RESULT_KEYS.every(key => merged[key] === currentValues[key]);
    if (noChange) {
      rememberMutationReceipt_(recordId, mutationId);
      return {
        ok: true,
        record: toRecord_(current, sheetRow),
        revision: getDataRevision_(),
        sourceRevision: getSourceRevision_(),
        serverTime: new Date().toISOString(),
      };
    }

    // 변경된 결과 셀만 기록합니다. 새 결과 열이 추가되거나 오래 열린
    // 클라이언트가 일부 필드만 보낼 때에도, 무관한 셀의 데이터 확인 규칙을
    // 다시 통과시키지 않아 정상 입력까지 함께 거부되는 일을 막습니다.
    const resultKeysToWrite = RESULT_KEYS.filter(key => merged[key] !== currentValues[key]);
    const properties = PropertiesService.getScriptProperties().getProperties();
    const previousRevision = properties[CONFIG.dataRevisionProperty] || '0';
    const summary = readPublishedOverallSummary_(previousRevision, properties);
    if (summary && summary.applications === lastRow - CONFIG.headerRow) {
      const nextSummaryRow = current.slice();
      if (resultKeysToWrite.includes('stage1')) nextSummaryRow[COL.stage1] = merged.stage1;
      if (resultKeysToWrite.includes('finalResult')) nextSummaryRow[COL.finalResult] = merged.finalResult;
      adjustSummaryForRow_(summary, current, -1);
      adjustSummaryForRow_(summary, nextSummaryRow, 1);
    }
    writeChangedResultValues_(sheet, sheetRow, resultKeysToWrite, merged);
    SpreadsheetApp.flush();
    // 구 배포에서 source revision 속성이 아직 없을 수 있습니다. 공개 data
    // revision을 바꾸기 전에 현재 세대를 고정해야 결과 저장이 검색 인덱스
    // 세대까지 바꾸지 않습니다.
    ensureSourceRevision_();
    const currentSummary = summary && validSearchSummary_(summary, lastRow - CONFIG.headerRow) ? summary : null;
    const revision = bumpDataRevision_(currentSummary);
    rememberMutationReceipt_(recordId, mutationId);

    current[COL.stage1] = merged.stage1;
    current[COL.finalResult] = merged.finalResult;
    current[COL.failureReason] = merged.failureReason;
    current[COL.firstWait] = merged.firstWait;
    current[COL.finalWait] = merged.finalWait;

    // 전체 rows를 다시 inflate/gzip하지 않습니다. 이전 A:P 압축 snapshot을
    // 참조하고 Q:U 한 행 patch만 새 revision에 게시합니다. ScriptLock 안에서
    // descriptor를 마지막에 게시하므로 연속 저장도 patch를 잃지 않습니다.
    promoteRowsCacheWithResultPatch_(
      previousRevision,
      revision,
      rowIndex,
      current,
      lastRow - CONFIG.headerRow
    );
    return {
      ok: true,
      record: toRecord_(current, sheetRow),
      revision,
      sourceRevision: getSourceRevision_(),
      serverTime: new Date().toISOString(),
    };
  } finally {
    if (lockHeld) lock.releaseLock();
  }
}

function validateMutationId_(value) {
  if (value === undefined || value === null || value === '') return '';
  if (typeof value !== 'string' || !/^[A-Za-z0-9_-]{16,128}$/.test(value)) {
    throw apiError_('INVALID_MUTATION_ID', '입력 요청 식별자를 확인할 수 없습니다.');
  }
  return value;
}

function mutationReceiptKey_(recordId, mutationId) {
  return CONFIG.mutationReceiptCachePrefix + ':' + digestHex_(recordId + '\u001f' + mutationId);
}

function hasMutationReceipt_(recordId, mutationId) {
  if (!mutationId) return false;
  try {
    return CacheService.getScriptCache().get(mutationReceiptKey_(recordId, mutationId)) === '1';
  } catch (_) {
    return false;
  }
}

function rememberMutationReceipt_(recordId, mutationId) {
  if (!mutationId) return;
  try {
    CacheService.getScriptCache().put(
      mutationReceiptKey_(recordId, mutationId), '1', CONFIG.mutationReceiptTtlSeconds
    );
  } catch (_) {
    // The cell write already committed. A later uncertain retry without its
    // receipt takes the conservative conflict path instead of replaying it.
  }
}

function writeChangedResultValues_(sheet, sheetRow, changedKeys, values) {
  const cells = changedKeys
    .map(key => ({
      key,
      columnIndex: COL[key],
      asLiteralText: (key === 'firstWait' || key === 'finalWait') && values[key] !== '' && !/^\d{1,6}$/.test(values[key]),
    }))
    .filter(cell => Number.isInteger(cell.columnIndex))
    .sort((left, right) => left.columnIndex - right.columnIndex);
  if (!cells.length) return;

  let group = [cells[0]];
  const writeGroup = items => {
    const startColumn = items[0].columnIndex + 1;
    const range = sheet.getRange(sheetRow, startColumn, 1, items.length);
    if (items[0].asLiteralText) {
      // RichTextValue stores text literally, including a leading equals sign.
      range.setRichTextValues([items.map(item => (
        SpreadsheetApp.newRichTextValue().setText(values[item.key]).build()
      ))]);
    } else {
      range.setValues([items.map(item => values[item.key])]);
    }
  };

  for (let index = 1; index < cells.length; index += 1) {
    const cell = cells[index];
    const previous = group[group.length - 1];
    if (cell.columnIndex === previous.columnIndex + 1 && cell.asLiteralText === previous.asLiteralText) {
      group.push(cell);
    } else {
      writeGroup(group);
      group = [cell];
    }
  }
  writeGroup(group);
}

function getAllRows_() {
  return getRowsSnapshot_().rows;
}

function getRowsSnapshot_() {
  let revisionPair = getRevisionPair_();
  let revision = revisionPair.revision;
  let sourceRevision = revisionPair.sourceRevision;
  let cached = readRowsCache_(revision);
  if (cached) {
    return {
      rows: cached.rows,
      revision,
      sourceRevision,
      snapshotToken: cached.snapshotToken,
    };
  }

  // ScriptLock is shared by every web-app user. A UserLock would allow each
  // user to perform the same cold full-sheet read, and an unlocked fallback
  // could race a save between setValues() and the revision bump.
  const cacheLock = LockService.getScriptLock();
  let cacheLockAcquired = false;
  try {
    if (typeof cacheLock.tryLock === 'function') {
      cacheLockAcquired = cacheLock.tryLock(CONFIG.rowsCacheLockWaitMs);
    } else {
      cacheLock.waitLock(CONFIG.rowsCacheLockWaitMs);
      cacheLockAcquired = true;
    }
    if (!cacheLockAcquired) {
      // The lock owner may have finished warming while this execution waited.
      // Recheck once, but never launch another full-sheet read without the
      // shared lock. The client treats CACHE_WARMING as a retryable read.
      revisionPair = getRevisionPair_();
      revision = revisionPair.revision;
      sourceRevision = revisionPair.sourceRevision;
      cached = readRowsCache_(revision);
      if (cached) {
        return {
          rows: cached.rows,
          revision,
          sourceRevision,
          snapshotToken: cached.snapshotToken,
        };
      }
      throw apiError_('CACHE_WARMING', '최신 자료를 준비하고 있습니다. 잠시 후 자동으로 다시 시도합니다.');
    }
    // 대기 또는 시트 읽기 중 저장이 끝날 수 있으므로 revision을 읽기 전후로
    // 대조합니다. 변경이 겹치면 한 번 다시 읽고, 계속 변하는 경우에는
    // 구 revision 자료를 반환하지 않고 클라이언트 재시도 경로로 넘깁니다.
    for (let attempt = 0; attempt < 2; attempt += 1) {
      revisionPair = getRevisionPair_();
      revision = revisionPair.revision;
      sourceRevision = revisionPair.sourceRevision;
      cached = readRowsCache_(revision);
      if (cached) {
        return {
          rows: cached.rows,
          revision,
          sourceRevision,
          snapshotToken: cached.snapshotToken,
        };
      }

      const sheet = getSheet_();
      const rows = readValidatedRows_(sheet);
      const afterRevision = getDataRevision_();
      if (afterRevision === revision) {
        const snapshotToken = createRowsSnapshotToken_(revision);
        writeRowsCache_(rows, revision, snapshotToken);
        return { rows, revision, sourceRevision, snapshotToken };
      }
    }
    throw apiError_('DATA_CHANGED', '자료가 갱신되어 최신 상태로 다시 확인하고 있습니다.');
  } finally {
    if (cacheLockAcquired) cacheLock.releaseLock();
  }
}

function getDataRevision_() {
  return PropertiesService.getScriptProperties().getProperty(CONFIG.dataRevisionProperty) || '0';
}

function getRevisionPair_() {
  const properties = PropertiesService.getScriptProperties().getProperties();
  const revision = properties[CONFIG.dataRevisionProperty] || '0';
  return {
    revision,
    sourceRevision: properties[CONFIG.sourceRevisionProperty] || revision,
  };
}

function getSourceRevision_() {
  const properties = PropertiesService.getScriptProperties();
  return properties.getProperty(CONFIG.sourceRevisionProperty) ||
    properties.getProperty(CONFIG.dataRevisionProperty) || '0';
}

function ensureSourceRevision_() {
  const properties = PropertiesService.getScriptProperties();
  const existing = properties.getProperty(CONFIG.sourceRevisionProperty);
  if (existing) return existing;
  const sourceRevision = properties.getProperty(CONFIG.dataRevisionProperty) || '0';
  properties.setProperty(CONFIG.sourceRevisionProperty, sourceRevision);
  return sourceRevision;
}

function createRevision_() {
  return String(Date.now()) + '-' + Utilities.getUuid();
}

function bumpDataRevision_(summary) {
  const revision = createRevision_();
  const properties = PropertiesService.getScriptProperties();
  if (summary) {
    properties.setProperties({
      [CONFIG.dataRevisionProperty]: revision,
      [CONFIG.overallSummaryProperty]: JSON.stringify({ revision, summary }),
    }, false);
  } else {
    properties.setProperty(CONFIG.dataRevisionProperty, revision);
  }
  return revision;
}

function bumpSourceAndDataRevision_(summary) {
  const revision = createRevision_();
  const properties = PropertiesService.getScriptProperties();
  if (typeof properties.setProperties === 'function') {
    const updates = {};
    updates[CONFIG.dataRevisionProperty] = revision;
    updates[CONFIG.sourceRevisionProperty] = revision;
    if (summary) updates[CONFIG.overallSummaryProperty] = JSON.stringify({ revision, summary });
    properties.setProperties(updates, false);
  } else {
    properties.setProperty(CONFIG.sourceRevisionProperty, revision);
    properties.setProperty(CONFIG.dataRevisionProperty, revision);
  }
  return revision;
}

/**
 * Google Sheet를 직접 일괄 갱신한 뒤 관리자가 한 번 실행하는 발행 함수입니다.
 * 공개 웹 API에는 노출하지 않으며 Apps Script 편집기 또는 Execution API에서만
 * 실행해 열린 PC·모바일 화면이 새 데이터 세대를 즉시 감지하게 합니다.
 */
function publishAdmissionsDataRevision() {
  const lock = LockService.getScriptLock();
  lock.waitLock(CONFIG.lockWaitMs);
  try {
    const sheet = getSheet_();
    SpreadsheetApp.flush();
    const summary = summarizeResultRows_(readValidatedRows_(sheet));
    const revision = bumpSourceAndDataRevision_(summary);
    return {
      ok: true,
      revision,
      sourceRevision: revision,
      rowCount: summary.applications,
      serverTime: new Date().toISOString(),
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * 배포 직후 관리자가 한 번 실행해 첫 사용자의 rows/meta cold read를 없앱니다.
 * 공개 doPost에는 노출하지 않으며 Apps Script 실행 API에서만 호출합니다.
 */
function warmAdmissionsCaches() {
  const snapshot = getRowsSnapshot_();
  publishOverallSummaryIfCurrent_(snapshot.revision, summarizeResultRows_(snapshot.rows));
  const meta = getMeta_();
  return {
    ok: true,
    revision: snapshot.revision,
    sourceRevision: sourceIdentityForSnapshot_(snapshot),
    rowCount: meta.rowCount,
    serverTime: new Date().toISOString(),
  };
}

function handleAdmissionsSheetEdit(event) {
  const range = event && event.range;
  if (!range) return;
  const sheet = range.getSheet();
  if (!sheet || sheet.getName() !== CONFIG.sheetName) return;
  if (range.getLastRow() < CONFIG.firstDataRow) return;
  if (range.getColumn() > CONFIG.totalColumns || range.getLastColumn() < 1) return;
  // save_와 같은 lock으로 revision bump를 직렬화해야, 편집 직후 save_가
  // 편집 전 snapshot을 최신 revision 아래에 게시하는 경합을 막을 수 있습니다.
  const lock = LockService.getScriptLock();
  lock.waitLock(CONFIG.lockWaitMs);
  try {
    const sourceChanged = range.getColumn() <= COL.examNo + 1 && range.getLastColumn() >= 1;
    if (sourceChanged) {
      bumpSourceAndDataRevision_();
    } else {
      ensureSourceRevision_();
      bumpDataRevision_();
    }
  } finally {
    lock.releaseLock();
  }
}

function rowsCacheKey_(revision, suffix) {
  return CONFIG.rowsCachePrefix + ':' + revision + ':' + suffix;
}

function createRowsSnapshotToken_(revision) {
  return digestHex_(
    text_(revision) + '\u001e' + String(Date.now()) + '\u001e' + Utilities.getUuid()
  );
}

function rowsCacheChunkKey_(revision, snapshotToken, index) {
  return rowsCacheKey_(revision, 'snapshot:' + digestHex_(snapshotToken) + ':' + String(index));
}

function rowsCachePatchChunkKey_(revision, snapshotToken, index) {
  return rowsCacheKey_(revision, 'patch:' + digestHex_(snapshotToken) + ':' + String(index));
}

function readRowsCacheDescriptor_(revision) {
  try {
    const cache = CacheService.getScriptCache();
    const metaRaw = cache.get(rowsCacheKey_(revision, 'meta'));
    if (!metaRaw) return null;
    const meta = JSON.parse(metaRaw);
    const chunkCount = Number(meta.chunks);
    const snapshotToken = text_(meta.snapshotToken);
    const baseRevision = text_(meta.baseRevision) || text_(revision);
    const baseSnapshotToken = text_(meta.baseSnapshotToken) || snapshotToken;
    const resultPatchChunkCount = Number(meta.resultPatchChunks || 0);
    const rowCount = Number(meta.rowCount);
    if (!Number.isInteger(chunkCount) || chunkCount < 1 || chunkCount > CONFIG.rowsCacheMaxChunks) return null;
    if (!snapshotToken) return null;
    if (!baseRevision || !baseSnapshotToken) return null;
    if (!Number.isInteger(resultPatchChunkCount) || resultPatchChunkCount < 0 ||
        resultPatchChunkCount > CONFIG.rowsCacheMaxChunks) return null;
    return {
      revision: text_(revision),
      chunkCount,
      snapshotToken,
      baseRevision,
      baseSnapshotToken,
      resultPatchChunkCount,
      rowCount: Number.isInteger(rowCount) && rowCount >= 0 ? rowCount : null,
    };
  } catch (_) {
    return null;
  }
}

function readRowsResultPatches_(descriptor) {
  if (!descriptor || !descriptor.resultPatchChunkCount) return [];
  const cache = CacheService.getScriptCache();
  const keys = [];
  for (let index = 0; index < descriptor.resultPatchChunkCount; index += 1) {
    keys.push(rowsCachePatchChunkKey_(descriptor.revision, descriptor.snapshotToken, index));
  }
  const stored = cache.getAll(keys);
  const encoded = keys.map(key => stored[key] || '').join('');
  if (!encoded || keys.some(key => !stored[key])) return null;
  const zipped = Utilities.base64DecodeWebSafe(encoded);
  const json = Utilities.ungzip(Utilities.newBlob(zipped)).getDataAsString('UTF-8');
  const patches = JSON.parse(json);
  if (!Array.isArray(patches)) return null;
  for (let index = 0; index < patches.length; index += 1) {
    const patch = patches[index];
    if (!Array.isArray(patch) || !Number.isInteger(patch[0]) || patch[0] < 0 ||
        !Array.isArray(patch[1]) || patch[1].length !== RESULT_KEYS.length) return null;
  }
  return patches;
}

function writeRowsResultPatches_(patches, revision, snapshotToken) {
  if (!patches.length) return 0;
  const json = JSON.stringify(patches);
  const zipped = Utilities.gzip(Utilities.newBlob(json, 'application/json'));
  const encoded = Utilities.base64EncodeWebSafe(zipped.getBytes());
  const chunks = [];
  for (let offset = 0; offset < encoded.length; offset += CONFIG.rowsCacheChunkChars) {
    chunks.push(encoded.slice(offset, offset + CONFIG.rowsCacheChunkChars));
  }
  if (!chunks.length || chunks.length > CONFIG.rowsCacheMaxChunks) return -1;
  const entries = {};
  chunks.forEach((chunk, index) => {
    entries[rowsCachePatchChunkKey_(revision, snapshotToken, index)] = chunk;
  });
  CacheService.getScriptCache().putAll(entries, CONFIG.rowsCacheTtlSeconds);
  return chunks.length;
}

function readRowsCache_(revision) {
  try {
    const descriptor = readRowsCacheDescriptor_(revision);
    if (!descriptor) return null;
    const cache = CacheService.getScriptCache();
    const chunkCount = descriptor.chunkCount;
    const snapshotToken = descriptor.snapshotToken;

    const keys = [];
    for (let index = 0; index < chunkCount; index += 1) {
      keys.push(rowsCacheChunkKey_(
        descriptor.baseRevision,
        descriptor.baseSnapshotToken,
        index
      ));
    }
    const stored = cache.getAll(keys);
    const encoded = keys.map(key => stored[key] || '').join('');
    if (!encoded || keys.some(key => !stored[key])) return null;

    const zipped = Utilities.base64DecodeWebSafe(encoded);
    const json = Utilities.ungzip(Utilities.newBlob(zipped)).getDataAsString('UTF-8');
    const rows = JSON.parse(json);
    if (!Array.isArray(rows)) return null;
    if (descriptor.rowCount !== null && rows.length !== descriptor.rowCount) return null;
    const patches = readRowsResultPatches_(descriptor);
    if (patches === null) return null;
    if (patches.some(patch => patch[0] >= rows.length || !Array.isArray(rows[patch[0]]))) return null;
    patches.forEach(patch => {
      const rowIndex = patch[0];
      for (let offset = 0; offset < RESULT_KEYS.length; offset += 1) {
        rows[rowIndex][COL.stage1 + offset] = patch[1][offset];
      }
    });
    return { rows, snapshotToken };
  } catch (_) {
    return null;
  }
}

function writeRowsCache_(rows, revision, snapshotToken) {
  try {
    if (!snapshotToken) return;
    const json = JSON.stringify(rows);
    const zipped = Utilities.gzip(Utilities.newBlob(json, 'application/json'));
    const encoded = Utilities.base64EncodeWebSafe(zipped.getBytes());
    const chunks = [];
    for (let offset = 0; offset < encoded.length; offset += CONFIG.rowsCacheChunkChars) {
      chunks.push(encoded.slice(offset, offset + CONFIG.rowsCacheChunkChars));
    }
    if (!chunks.length || chunks.length > CONFIG.rowsCacheMaxChunks) return;

    const cache = CacheService.getScriptCache();
    const entries = {};
    chunks.forEach((chunk, index) => {
      entries[rowsCacheChunkKey_(revision, snapshotToken, index)] = chunk;
    });
    cache.putAll(entries, CONFIG.rowsCacheTtlSeconds);
    cache.put(
      rowsCacheKey_(revision, 'meta'),
      JSON.stringify({
        chunks: chunks.length,
        snapshotToken,
        baseRevision: revision,
        baseSnapshotToken: snapshotToken,
        rowCount: rows.length,
        resultPatchChunks: 0,
      }),
      CONFIG.rowsCacheTtlSeconds
    );
  } catch (_) {
    // 캐시를 사용할 수 없어도 원본 시트 조회는 정상적으로 계속합니다.
  }
}

function promoteRowsCacheWithResultPatch_(previousRevision, revision, rowIndex, row, expectedRowCount) {
  try {
    if (!previousRevision || !revision || previousRevision === revision) return false;
    const previous = readRowsCacheDescriptor_(previousRevision);
    if (!previous) return false;
    if (previous.rowCount !== null && previous.rowCount !== expectedRowCount) return false;
    if (!Number.isInteger(rowIndex) || rowIndex < 0 || rowIndex >= expectedRowCount) return false;

    const previousPatches = readRowsResultPatches_(previous);
    if (previousPatches === null) return false;
    const patchMap = new Map(previousPatches.map(patch => [patch[0], patch[1]]));
    patchMap.set(rowIndex, row.slice(COL.stage1, COL.finalWait + 1));
    const patches = Array.from(patchMap.entries()).sort((left, right) => left[0] - right[0]);
    const snapshotToken = createRowsSnapshotToken_(revision);
    const resultPatchChunks = writeRowsResultPatches_(patches, revision, snapshotToken);
    if (resultPatchChunks < 0) return false;

    // 기존 압축 rows chunk를 복사하거나 다시 압축하지 않습니다. 새 descriptor가
    // 같은 base generation을 참조하고, Q:U patch chunk만 새로 가리킵니다.
    // descriptor는 마지막에 게시되어 부분적으로 작성된 cache가 노출되지 않습니다.
    CacheService.getScriptCache().put(
      rowsCacheKey_(revision, 'meta'),
      JSON.stringify({
        chunks: previous.chunkCount,
        snapshotToken,
        baseRevision: previous.baseRevision,
        baseSnapshotToken: previous.baseSnapshotToken,
        rowCount: expectedRowCount,
        resultPatchChunks,
      }),
      CONFIG.rowsCacheTtlSeconds
    );
    return true;
  } catch (_) {
    // 캐시 승계는 최적화입니다. 시트 저장과 공개 revision은 이미 확정됐으며,
    // 실패 시 다음 검색이 ScriptLock 아래 시트를 다시 읽어 정확성을 복구합니다.
    return false;
  }
}

function cacheValueFits_(value) {
  try {
    return Utilities.newBlob(text_(value)).getBytes().length <= CONFIG.searchCacheMaxValueBytes;
  } catch (_) {
    return false;
  }
}

function putCacheSafely_(key, value, ttlSeconds) {
  try {
    if (!cacheValueFits_(value)) return false;
    CacheService.getScriptCache().put(key, value, ttlSeconds);
    return true;
  } catch (_) {
    return false;
  }
}

function metaCacheKey_(revision, snapshotToken) {
  return CONFIG.metaCachePrefix + ':' + digestHex_(revision);
}

function readMetaCache_(revision, snapshotToken) {
  try {
    const raw = CacheService.getScriptCache().get(metaCacheKey_(revision, snapshotToken));
    if (!raw) return null;
    const json = raw.indexOf('j:') === 0
      ? raw.slice(2)
      : Utilities.ungzip(
        Utilities.newBlob(Utilities.base64DecodeWebSafe(raw.indexOf('z:') === 0 ? raw.slice(2) : raw))
      ).getDataAsString('UTF-8');
    const parsed = JSON.parse(json);
    if (!parsed || typeof parsed !== 'object' || !parsed.options || !Number.isInteger(parsed.rowCount)) {
      return null;
    }
    return parsed;
  } catch (_) {
    return null;
  }
}

function writeMetaCache_(revision, snapshotToken, value) {
  const json = JSON.stringify(value);
  const plain = 'j:' + json;
  if (cacheValueFits_(plain)) {
    putCacheSafely_(
      metaCacheKey_(revision, snapshotToken),
      plain,
      CONFIG.rowsCacheTtlSeconds
    );
    return;
  }
  const zipped = Utilities.gzip(Utilities.newBlob(json, 'application/json'));
  const encoded = 'z:' + Utilities.base64EncodeWebSafe(zipped.getBytes());
  putCacheSafely_(
    metaCacheKey_(revision, snapshotToken),
    encoded,
    CONFIG.rowsCacheTtlSeconds
  );
}

function universityIndexCacheKey_(revision, snapshotToken) {
  return CONFIG.searchIndexCachePrefix + ':' +
    digestHex_(revision) + ':university';
}

function readPersistentUniversityMap_(revision, snapshotToken, rowCount) {
  try {
    const raw = CacheService.getScriptCache().get(
      universityIndexCacheKey_(revision, snapshotToken)
    );
    if (!raw) return null;
    const entries = JSON.parse(raw);
    if (!Array.isArray(entries)) return null;
    const map = new Map();
    for (let entryIndex = 0; entryIndex < entries.length; entryIndex += 1) {
      const entry = entries[entryIndex];
      if (!Array.isArray(entry) || typeof entry[0] !== 'string' || !Array.isArray(entry[1])) return null;
      const indexes = entry[1];
      if (indexes.some(index => !Number.isInteger(index) || index < 0 || index >= rowCount)) return null;
      map.set(entry[0], indexes);
    }
    SEARCH_METRICS_.persistentUniversityCacheHits += 1;
    return map;
  } catch (_) {
    return null;
  }
}

function writePersistentUniversityMap_(revision, snapshotToken, map) {
  putCacheSafely_(
    universityIndexCacheKey_(revision, snapshotToken),
    JSON.stringify(Array.from(map.entries())),
    CONFIG.rowsCacheTtlSeconds
  );
}

function sourceIdentityForSnapshot_(snapshot) {
  const explicit = text_(snapshot && snapshot.sourceRevision);
  if (explicit) return explicit;
  // 테스트/구형 호출자가 sourceRevision을 전달하지 않은 경우에는 기존처럼
  // rows generation까지 포함해 A:P 직접 변경을 안전하게 무효화합니다.
  return text_(snapshot && snapshot.revision) + '\u001e' +
    text_(snapshot && snapshot.snapshotToken);
}

function getRuntimeSearchIndex_(snapshot) {
  const now = Date.now();
  const maxAgeMs = CONFIG.rowsCacheTtlSeconds * 1000;
  const sourceRevision = sourceIdentityForSnapshot_(snapshot);
  if (
    RUNTIME_SEARCH_INDEX_ &&
    RUNTIME_SEARCH_INDEX_.sourceRevision === sourceRevision &&
    RUNTIME_SEARCH_INDEX_.rows.length === snapshot.rows.length &&
    now - RUNTIME_SEARCH_INDEX_.createdAt < maxAgeMs
  ) {
    // 후보/정규화 인덱스는 A:P 기준으로 재사용하되, record 생성은 항상
    // 최신 Q:U가 적용된 rows snapshot을 사용합니다.
    RUNTIME_SEARCH_INDEX_.rows = snapshot.rows;
    RUNTIME_SEARCH_INDEX_.revision = snapshot.revision;
    RUNTIME_SEARCH_INDEX_.snapshotToken = snapshot.snapshotToken;
    return RUNTIME_SEARCH_INDEX_;
  }

  RUNTIME_SEARCH_INDEX_ = {
    sourceRevision,
    revision: snapshot.revision,
    snapshotToken: snapshot.snapshotToken,
    rows: snapshot.rows,
    createdAt: now,
    normalizedRows: new Array(snapshot.rows.length),
    candidateMaps: Object.create(null),
    universityQueryCache: new Map(),
    allRowIndexes: Array.from({ length: snapshot.rows.length }, (_, index) => index),
  };
  SEARCH_METRICS_.runtimeIndexBuilds += 1;
  return RUNTIME_SEARCH_INDEX_;
}

function candidateValue_(row, field) {
  switch (field) {
    case 'university': return normalizeUniversity_(row[COL.university]);
    case 'universityType': return normalize_(row[COL.universityType]);
    case 'enrollment': return normalize_(row[COL.enrollment]);
    case 'classNo': return normalize_(row[COL.classNo]);
    case 'track': return normalize_(row[COL.track]);
    case 'admissionType': return normalize_(normalizeAdmissionTypeForRow_(row));
    default: return '';
  }
}

function ensureCandidateMap_(searchIndex, field) {
  if (searchIndex.candidateMaps[field]) return searchIndex.candidateMaps[field];

  if (field === 'university') {
    const persistent = readPersistentUniversityMap_(
      searchIndex.sourceRevision,
      '',
      searchIndex.rows.length
    );
    if (persistent) {
      searchIndex.candidateMaps[field] = persistent;
      return persistent;
    }
  }

  const map = new Map();
  searchIndex.rows.forEach((row, rowIndex) => {
    const value = candidateValue_(row, field);
    if (!value) return;
    if (!map.has(value)) map.set(value, []);
    map.get(value).push(rowIndex);
  });
  searchIndex.candidateMaps[field] = map;
  SEARCH_METRICS_.candidateMapBuilds += 1;
  if (field === 'university') {
    writePersistentUniversityMap_(searchIndex.sourceRevision, '', map);
  }
  return map;
}

function normalizedSearchFilters_(filters) {
  const normalized = {};
  SEARCH_FILTER_KEYS.forEach(key => {
    if (key === 'includeCampuses') {
      normalized[key] = filters[key] === true;
    } else if (key === 'unitList' || key === 'admissionList') {
      normalized[key] = text_(filters[key]).trim();
    } else if (key === 'university' || key === 'detailUniversity' || key === 'universityList') {
      normalized[key] = normalizeUniversity_(filters[key]);
    } else {
      normalized[key] = normalize_(filters[key]);
    }
  });
  return normalized;
}

function normalizedFilterSignature_(filters) {
  return SEARCH_FILTER_KEYS.map(key => (
    key === 'includeCampuses' ? (filters[key] ? '1' : '0') : (filters[key] || '')
  )).join('\u001f');
}

function searchResponseCacheLocation_(revision, snapshotToken, filters) {
  const normalizedFilters = normalizedSearchFilters_(filters);
  const identity = digestHex_(
    revision + '\u001e' + snapshotToken + '\u001e' + normalizedFilterSignature_(normalizedFilters)
  );
  const slot = parseInt(identity.slice(0, 8), 16) % CONFIG.searchResponseCacheSlots;
  return {
    identity,
    key: CONFIG.searchResponseCachePrefix + ':' + String(slot),
  };
}

function readSearchResponseCache_(revision, snapshotToken, filters) {
  try {
    const location = searchResponseCacheLocation_(revision, snapshotToken, filters);
    const raw = CacheService.getScriptCache().get(location.key);
    if (!raw) return null;
    const json = raw.indexOf('j:') === 0
      ? raw.slice(2)
      : Utilities.ungzip(
        Utilities.newBlob(Utilities.base64DecodeWebSafe(raw.indexOf('z:') === 0 ? raw.slice(2) : raw))
      ).getDataAsString('UTF-8');
    const parsed = JSON.parse(json);
    if (!parsed || parsed.identity !== location.identity || !Array.isArray(parsed.records)) return null;
    const totalMatches = Number(parsed.totalMatches);
    if (!Number.isInteger(totalMatches) || totalMatches < parsed.records.length
        || parsed.records.length > CONFIG.maxSearchResults) return null;
    if (!validSearchSummary_(parsed.summary, totalMatches)) return null;
    return {
      records: parsed.records,
      totalMatches,
      truncated: Boolean(parsed.truncated),
      summary: parsed.summary,
    };
  } catch (_) {
    return null;
  }
}

function writeSearchResponseCache_(revision, snapshotToken, filters, result) {
  try {
    const location = searchResponseCacheLocation_(revision, snapshotToken, filters);
    const json = JSON.stringify({
      identity: location.identity,
      records: result.records,
      totalMatches: result.totalMatches,
      truncated: Boolean(result.truncated),
      summary: result.summary,
    });
    const plain = 'j:' + json;
    if (cacheValueFits_(plain)) {
      putCacheSafely_(
        location.key,
        plain,
        CONFIG.searchResponseCacheTtlSeconds
      );
      return;
    }
    const zipped = Utilities.gzip(Utilities.newBlob(json, 'application/json'));
    const encoded = 'z:' + Utilities.base64EncodeWebSafe(zipped.getBytes());
    putCacheSafely_(
      location.key,
      encoded,
      CONFIG.searchResponseCacheTtlSeconds
    );
  } catch (_) {
    // Oversized or unavailable caches must never block a correct live search.
  }
}

function searchMatchCacheKey_(revision, snapshotToken, normalizedFilters) {
  const signature = revision + '\u001e' + normalizedFilterSignature_(normalizedFilters);
  return CONFIG.searchMatchCachePrefix + ':' + digestHex_(signature);
}

function readMatchCache_(revision, snapshotToken, normalizedFilters, rowCount) {
  try {
    const raw = CacheService.getScriptCache().get(
      searchMatchCacheKey_(revision, snapshotToken, normalizedFilters)
    );
    if (!raw) return null;
    const parsed = JSON.parse(raw);
    if (!parsed || !Array.isArray(parsed.rowIndexes)) return null;
    if (parsed.rowIndexes.some(index => !Number.isInteger(index) || index < 0 || index >= rowCount)) return null;
    return {
      rowIndexes: parsed.rowIndexes,
      candidateCount: Number(parsed.candidateCount) || parsed.rowIndexes.length,
    };
  } catch (_) {
    return null;
  }
}

function writeMatchCache_(revision, snapshotToken, normalizedFilters, match) {
  putCacheSafely_(
    searchMatchCacheKey_(revision, snapshotToken, normalizedFilters),
    JSON.stringify({ rowIndexes: match.rowIndexes, candidateCount: match.candidateCount }),
    CONFIG.searchMatchCacheTtlSeconds
  );
}

function normalizeUniversity_(value) {
  let normalized = text_(value);
  try {
    normalized = normalized.normalize('NFKC');
  } catch (_) {
    // Apps Script V8에서는 지원되지만, 구형 런타임에서도 검색은 계속합니다.
  }
  return normalized
    .trim()
    .toLocaleLowerCase('ko-KR')
    .replace(/[\s\u200B-\u200D\u2060\uFEFF]+/g, '')
    .replace(/[（]/g, '(')
    .replace(/[）]/g, ')');
}

function universityIdentity_(value) {
  const key = normalizeUniversity_(value);
  if (!key) {
    return { key: '', baseKey: '', alias: '', isCampus: false, campusAlias: '' };
  }

  let baseKey = key;
  let isCampus = false;
  let campusName = '';
  const parenthesized = key.match(/^(.+?)\([^()]+\)$/);
  if (parenthesized) {
    baseKey = parenthesized[1];
    campusName = key.slice(parenthesized[1].length + 1, -1);
    isCampus = true;
  } else {
    // 괄호 없이 "미래캠퍼스", "세종캠퍼스"처럼 적힌 분교 표기도
    // 본교명과 같은 묶음으로 처리합니다.
    const namedCampus = key.match(/^(.+?대학교).+캠퍼스$/);
    if (namedCampus) {
      baseKey = namedCampus[1];
      campusName = key.slice(namedCampus[1].length, -'캠퍼스'.length);
      isCampus = true;
    }
  }

  // "건국", "건국대", "건국대학교"를 같은 본교 별칭으로 취급합니다.
  // 교명 앞의 "국립"은 정식 명칭에는 보존하되 검색 식별자에서만
  // 제외해 "경국대"로도 "국립경국대학교"를 바로 찾을 수 있게 합니다.
  const alias = baseKey
    .replace(/대학교$/, '')
    .replace(/대학$/, '')
    .replace(/대$/, '')
    .replace(/^국립(?=.+)/, '');
  const normalizedCampusName = campusName.replace(/캠퍼스$/, '');
  const campusAliases = {
    서: '서',
    서울: '서',
    세: '세',
    세종: '세',
    국: '국',
    국제: '국',
    천: '천',
    천안: '천',
    예: '예',
    예산: '예',
    증: '증',
    증평: '증',
    의: '의',
    의왕: '의',
    여: '여',
    여수: '여',
    자: '자',
    자연: '자',
    다: '다',
    다빈치: '다',
    글: '글',
    글로컬: '글',
    글로벌: '글',
    미: '미',
    미래: '미',
    w: 'w',
    wise: 'w',
    경: 'w',
    경주: 'w',
    e: 'e',
    erica: 'e',
    에: 'e',
  };
  const campusAlias = campusAliases[normalizedCampusName] || normalizedCampusName;
  return { key, baseKey, alias, isCampus, campusAlias };
}

function primaryCampusAlias_(universityAlias) {
  const primaryCampuses = {
    홍익: '서',
  };
  return primaryCampuses[universityAlias] || '';
}

function resolveUniqueUniversityQuery_(universityMap, query) {
  const requested = universityIdentity_(query);
  if (!requested.key || universityMap.has(requested.key)) return requested.key;

  // 기존의 정확 일치, X/X대/X대학교 및 선두 "국립" 생략 규칙을
  // 우선합니다. 같은 대학의 여러 캠퍼스는 하나의 baseKey로 묶습니다.
  const directFamilies = new Set();
  universityMap.forEach((_, university) => {
    if (!universityMatchesQuery_(university, requested.key, true)) return;
    directFamilies.add(universityIdentity_(university).baseKey);
  });
  if (directFamilies.size) return requested.key;

  // 자동완성에 공식 교명이 하나만 남는 고유 앞부분도 같은 공식 대학군으로
  // 해석합니다. 예: "울산과학" -> "울산과학기술원". 둘 이상의 대학군이
  // 같은 앞부분을 공유하면 임의로 첫 대학을 고르지 않습니다. 캠퍼스를
  // 명시한 입력은 기존 규칙과 동일하게 그 캠퍼스가 한 건일 때만 확정합니다.
  if ([...requested.alias].length >= 2) {
    const prefixFamilies = new Map();
    universityMap.forEach((_, university) => {
      const source = universityIdentity_(university);
      // `X대`처럼 축약하면서 교명 중간 단어를 건너뛴 값은 공식 교명의
      // 앞부분으로 보지 않습니다. 정규화된 실제 교명 문자열이 그대로
      // 시작하는 경우에만 이 보조 규칙을 적용합니다.
      if (!source.baseKey.startsWith(requested.baseKey)) return;
      if (!prefixFamilies.has(source.baseKey)) prefixFamilies.set(source.baseKey, []);
      prefixFamilies.get(source.baseKey).push(source);
    });
    if (prefixFamilies.size === 1) {
      const [baseKey, family] = prefixFamilies.entries().next().value;
      if (!requested.isCampus) return baseKey;
      const campusMatches = family.filter(source => (
        source.isCampus && source.campusAlias === requested.campusAlias
      ));
      if (campusMatches.length === 1) return campusMatches[0].key;
    }
  }

  // 공식 교명의 접미 약칭이 정확히 한 대학군에만 대응할 때만
  // 직접검색으로 확장합니다. "해양대", "교육대"처럼 둘 이상이
  // 겹치는 표현은 절대로 첫 번째 대학으로 임의 연결하지 않습니다.
  if ([...requested.alias].length < 2) return requested.key;
  const families = new Map();
  universityMap.forEach((_, university) => {
    const source = universityIdentity_(university);
    if (!source.alias.endsWith(requested.alias)) return;
    if (!families.has(source.baseKey)) families.set(source.baseKey, []);
    families.get(source.baseKey).push(source);
  });
  if (families.size !== 1) return requested.key;

  const [baseKey, family] = families.entries().next().value;
  if (!requested.isCampus) return baseKey;
  const campusMatches = family.filter(source => (
    source.isCampus && source.campusAlias === requested.campusAlias
  ));
  return campusMatches.length === 1 ? campusMatches[0].key : requested.key;
}

function resolveUniversityFilters_(searchIndex, filters) {
  const universityMap = ensureCandidateMap_(searchIndex, 'university');
  const cache = searchIndex.universityQueryCache || new Map();
  searchIndex.universityQueryCache = cache;
  const resolve = query => {
    if (!query) return query;
    const key = normalizeUniversity_(query);
    if (!cache.has(key)) {
      cache.set(key, resolveUniqueUniversityQuery_(universityMap, key));
    }
    return cache.get(key);
  };
  return {
    ...filters,
    university: resolve(filters.university),
    detailUniversity: resolve(filters.detailUniversity),
  };
}

function universityMatchesQuery_(university, query, includeCampuses) {
  const source = universityIdentity_(university);
  const requested = universityIdentity_(query);
  if (!requested.key) return true;
  if (source.key === requested.key) return true;

  // 사용자가 특정 캠퍼스명을 직접 입력했다면 그 캠퍼스만 찾습니다. 시트의
  // (세)/(글)과 사용자가 쓰는 (세종)/(글로컬) 표기도 같은 값으로 봅니다.
  if (requested.isCampus) {
    return source.isCampus && source.alias === requested.alias &&
      source.campusAlias === requested.campusAlias;
  }
  if (!requested.alias || source.alias !== requested.alias) return false;
  if (includeCampuses === true || !source.isCampus) return true;
  const primaryCampusAlias = primaryCampusAlias_(requested.alias);
  return Boolean(primaryCampusAlias) && source.campusAlias === primaryCampusAlias;
}

function universityCandidateIndexes_(map, query, includeCampuses) {
  const requested = universityIdentity_(query);
  if (!requested.key) return [];

  // 정확한 대학명/캠퍼스명이 들어온 일반 검색은 Map의 단일 bucket을 바로
  // 사용합니다. 대학교를 바꿔 검색할 때 전체 행을 다시 훑지 않습니다.
  if (map.has(requested.key) && (!includeCampuses || requested.isCampus)) {
    return map.get(requested.key).slice();
  }

  const indexes = [];
  map.forEach((rowIndexes, university) => {
    if (universityMatchesQuery_(university, requested.key, includeCampuses)) {
      indexes.push(...rowIndexes);
    }
  });
  indexes.sort((a, b) => a - b);
  return indexes;
}

function candidateRowIndexes_(searchIndex, filters) {
  const lists = [];
  const universityMapRequired = filters.universityList || filters.university || filters.detailUniversity;
  if (universityMapRequired) {
    const universityMap = ensureCandidateMap_(searchIndex, 'university');
    if (filters.universityList) {
      // Exact campus names share one indexed lookup in search, sync and export.
      const indexes = [];
      for (const name of new Set(filters.universityList.split('|'))) {
        const bucket = universityMap.get(name);
        if (bucket) indexes.push(...bucket);
      }
      lists.push(indexes.sort((a, b) => a - b));
    }
    if (filters.university) {
      lists.push(universityCandidateIndexes_(universityMap, filters.university, filters.includeCampuses));
    }
    if (filters.detailUniversity) {
      lists.push(universityCandidateIndexes_(universityMap, filters.detailUniversity, filters.includeCampuses));
    }
  }

  EXACT_CANDIDATE_FIELDS.forEach(field => {
    const query = filters[field];
    if (!query) return;
    const map = ensureCandidateMap_(searchIndex, field);
    lists.push(map.get(query) || []);
  });

  if (!lists.length) return searchIndex.allRowIndexes;
  if (lists.some(list => list.length === 0)) return [];
  lists.sort((a, b) => a.length - b.length);
  const remaining = lists.slice(1).map(list => new Set(list));
  return lists[0].filter(rowIndex => remaining.every(set => set.has(rowIndex)));
}

function normalizedAdmissionCandidates_(row) {
  const sources = [
    resolveAdmissionName_(row),
    row[COL.admissionName],
    extractAdmissionNameFromOriginalUnit_(
      row[COL.originalUnit],
      row[COL.department],
      row[COL.admissionType]
    ),
  ];
  const seen = Object.create(null);
  const candidates = [];
  sources.forEach(source => {
    [source, normalizeAdmissionName_(source)].forEach(value => {
      const normalized = normalize_(value);
      if (normalized && !seen[normalized]) {
        seen[normalized] = true;
        candidates.push(normalized);
      }
    });
  });
  return candidates;
}

function getNormalizedSearchRow_(searchIndex, rowIndex) {
  if (searchIndex.normalizedRows[rowIndex]) return searchIndex.normalizedRows[rowIndex];
  const row = searchIndex.rows[rowIndex];
  const normalized = {
    university: normalizeUniversity_(row[COL.university]),
    name: normalize_(row[COL.name]),
    recruitmentUnit: normalize_(row[COL.department]),
    universityType: normalize_(row[COL.universityType]),
    enrollment: normalize_(row[COL.enrollment]),
    classNo: normalize_(row[COL.classNo]),
    track: normalize_(row[COL.track]),
    admissionType: normalize_(normalizeAdmissionTypeForRow_(row)),
    admissionNames: null,
  };
  searchIndex.normalizedRows[rowIndex] = normalized;
  SEARCH_METRICS_.normalizedRowsBuilt += 1;
  return normalized;
}

function matchesNormalizedFilters_(searchIndex, rowIndex, filters) {
  const row = getNormalizedSearchRow_(searchIndex, rowIndex);
  if (filters.university && !universityMatchesQuery_(
    row.university,
    filters.university,
    filters.includeCampuses
  )) return false;
  if (filters.name && !row.name.includes(filters.name)) return false;
  if (filters.units && !filters.units.has(text_(searchIndex.rows[rowIndex][COL.department]).trim())) return false;
  if (filters.admissions && !filters.admissions.has(resolveAdmissionName_(searchIndex.rows[rowIndex]))) return false;
  if (filters.recruitmentUnit && !row.recruitmentUnit.includes(filters.recruitmentUnit)) return false;
  if (filters.universityType && row.universityType !== filters.universityType) return false;
  if (filters.enrollment && row.enrollment !== filters.enrollment) return false;
  if (filters.classNo && row.classNo !== filters.classNo) return false;
  if (filters.detailName && !row.name.includes(filters.detailName)) return false;
  if (filters.detailUniversity && !universityMatchesQuery_(
    row.university,
    filters.detailUniversity,
    filters.includeCampuses
  )) return false;
  if (filters.track && row.track !== filters.track) return false;
  if (filters.admissionType && row.admissionType !== filters.admissionType) return false;

  if (filters.admissionName || filters.detailAdmissionName) {
    if (!row.admissionNames) row.admissionNames = normalizedAdmissionCandidates_(searchIndex.rows[rowIndex]);
    if (filters.admissionName && !row.admissionNames.some(value => admissionNameContains_(value, filters.admissionName))) return false;
    if (filters.detailAdmissionName && !row.admissionNames.some(value => admissionNameContains_(value, filters.detailAdmissionName))) return false;
  }
  return true;
}

function findMatchingRowIndexes_(snapshot, filters) {
  const normalizedFilters = normalizedSearchFilters_(filters);
  const sourceRevision = sourceIdentityForSnapshot_(snapshot);
  const cached = readMatchCache_(
    sourceRevision,
    '',
    normalizedFilters,
    snapshot.rows.length
  );
  if (cached) {
    SEARCH_METRICS_.matchCacheHits += 1;
    return { ...cached, cacheHit: true };
  }

  SEARCH_METRICS_.matchCacheMisses += 1;
  const searchIndex = getRuntimeSearchIndex_(snapshot);
  const resolvedFilters = (normalizedFilters.university || normalizedFilters.detailUniversity)
    ? resolveUniversityFilters_(searchIndex, normalizedFilters)
    : normalizedFilters;
  const candidates = candidateRowIndexes_(searchIndex, resolvedFilters);
  const matchFilters = { ...resolvedFilters,
    units: resolvedFilters.unitList ? new Set(resolvedFilters.unitList.split('|')) : null,
    admissions: resolvedFilters.admissionList ? new Set(resolvedFilters.admissionList.split('|')) : null,
  };
  const rowIndexes = candidates.filter(rowIndex => (
    matchesNormalizedFilters_(searchIndex, rowIndex, matchFilters)
  ));
  const result = { rowIndexes, candidateCount: candidates.length, cacheHit: false };
  writeMatchCache_(sourceRevision, '', normalizedFilters, result);
  return result;
}

function getSearchMetricsForTest_() {
  return { ...SEARCH_METRICS_ };
}

function resetSearchRuntimeForTest_() {
  RUNTIME_SEARCH_INDEX_ = null;
  Object.keys(SEARCH_METRICS_).forEach(key => { SEARCH_METRICS_[key] = 0; });
}

function getSheet_() {
  const spreadsheet = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  const sheet = spreadsheet.getSheetByName(CONFIG.sheetName);
  if (!sheet) throw apiError_('SHEET_NOT_FOUND', `시트 탭 '${CONFIG.sheetName}'을 찾지 못했습니다.`);
  return sheet;
}

function assertSchemaValues_(headerValues) {
  const actual = (headerValues || []).map(value => text_(value).trim());
  const mismatch = EXPECTED_HEADERS.findIndex((expected, index) => actual[index] !== expected);
  if (mismatch !== -1) {
    throw apiError_(
      'SCHEMA_MISMATCH',
      `${columnLetter_(mismatch + 1)}열 제목을 확인해 주세요. 저장하지 않았습니다.`
    );
  }
}

function readValidatedRows_(sheet) {
  const lastRow = sheet.getLastRow();
  const rangeLastRow = Math.max(CONFIG.headerRow, lastRow);
  const values = sheet
    .getRange(CONFIG.headerRow, 1, rangeLastRow - CONFIG.headerRow + 1, CONFIG.totalColumns)
    .getDisplayValues();
  assertSchemaValues_(values[0] || []);
  return lastRow < CONFIG.firstDataRow
    ? []
    : values.slice(CONFIG.firstDataRow - CONFIG.headerRow);
}

function assertSchema_(sheet) {
  const header = sheet
    .getRange(CONFIG.headerRow, 1, 1, CONFIG.totalColumns)
    .getDisplayValues()[0];
  assertSchemaValues_(header);
}

function columnLetter_(column) {
  let value = Number(column);
  let result = '';
  while (value > 0) {
    value -= 1;
    result = String.fromCharCode(65 + (value % 26)) + result;
    value = Math.floor(value / 26);
  }
  return result;
}

function sanitizeFilters_(filters) {
  const source = filters && typeof filters === 'object' ? filters : {};
  return {
    university: cleanText_(source.university, 80),
    admissionList: cleanText_(source.admissionList, 32000),
    unitList: cleanText_(source.unitList, 32000),
    universityList: cleanText_(source.universityList, 32000),
    name: cleanText_(source.name, 40),
    admissionName: cleanText_(source.admissionName, 100),
    recruitmentUnit: cleanText_(source.recruitmentUnit, 120),
    universityType: cleanText_(source.universityType, 40),
    enrollment: cleanText_(source.enrollment, 40),
    classNo: cleanText_(source.classNo, 20),
    detailName: cleanText_(source.detailName, 40),
    detailUniversity: cleanText_(source.detailUniversity, 80),
    track: cleanText_(source.track, 40),
    admissionType: cleanText_(source.admissionType, 40),
    detailAdmissionName: cleanText_(source.detailAdmissionName, 100),
    includeCampuses: cleanBoolean_(source.includeCampuses),
  };
}

function hasSearchCondition_(filters) {
  return SEARCH_VALUE_FILTER_KEYS.some(key => normalize_(filters[key]).length > 0);
}

function matchesFilters_(row, f) {
  if (f.universityList && !normalizeUniversity_(f.universityList).split('|').includes(normalizeUniversity_(row[COL.university]))) return false;
  if (!universityMatchesQuery_(row[COL.university], f.university, f.includeCampuses)) return false;
  if (!includes_(row[COL.name], f.name)) return false;
  if (f.admissionList && !f.admissionList.split('|').includes(resolveAdmissionName_(row))) return false;
  if (f.unitList && !f.unitList.split('|').includes(text_(row[COL.department]).trim())) return false;
  if (!includesAdmissionNameRow_(row, f.admissionName)) return false;
  if (!includes_(row[COL.department], f.recruitmentUnit)) return false;
  if (!equals_(row[COL.universityType], f.universityType)) return false;
  if (!equals_(row[COL.enrollment], f.enrollment)) return false;
  if (!equals_(row[COL.classNo], f.classNo)) return false;
  if (!includes_(row[COL.name], f.detailName)) return false;
  if (!universityMatchesQuery_(row[COL.university], f.detailUniversity, f.includeCampuses)) return false;
  if (!equals_(row[COL.track], f.track)) return false;
  if (!equals_(normalizeAdmissionTypeForRow_(row), f.admissionType)) return false;
  if (!includesAdmissionNameRow_(row, f.detailAdmissionName)) return false;
  return true;
}

function resultValuesFromRow_(row, lockedStage1) {
  return {
    stage1: lockedStage1 ? '일괄합산' : text_(row[COL.stage1]),
    finalResult: text_(row[COL.finalResult]),
    failureReason: text_(row[COL.failureReason]),
    firstWait: text_(row[COL.firstWait]),
    finalWait: text_(row[COL.finalWait]),
  };
}

function normalizeMergeRequest_(payload, currentValues, requested, lockedStage1) {
  const supportsFieldMerge = payload.baseValues && typeof payload.baseValues === 'object' &&
    Array.isArray(payload.changedKeys);
  const rawKeys = supportsFieldMerge ? payload.changedKeys : RESULT_KEYS;
  const changedKeys = [...new Set(rawKeys
    .map(value => String(value || ''))
    .filter(key => RESULT_KEYS.indexOf(key) !== -1 && !(lockedStage1 && key === 'stage1')))];
  const rawBase = supportsFieldMerge ? payload.baseValues : currentValues;
  const baseValues = {
    stage1: lockedStage1 ? '일괄합산' : text_(rawBase.stage1),
    finalResult: text_(rawBase.finalResult),
    failureReason: text_(rawBase.failureReason),
    firstWait: text_(rawBase.firstWait),
    finalWait: text_(rawBase.finalWait),
  };
  return { supportsFieldMerge, changedKeys, baseValues, requested };
}

function effectiveMergeRequest_(selectionType, currentValues, mergeRequest) {
  const preview = { ...currentValues };
  mergeRequest.changedKeys.forEach(key => { preview[key] = mergeRequest.requested[key]; });
  const { changedKeys: keys, baseValues: base } = mergeRequest;
  // Derive intent from the editor's starting values so concurrent decisions
  // participate in the same field conflict check as explicit edits.
  let finalResult = preview.finalResult;
  if (!keys.includes('finalResult')) {
    if (keys.includes('failureReason') && preview.failureReason === '예비') {
      finalResult = '예비';
    } else if (keys.includes('failureReason') && base.finalResult === '예비') {
      finalResult = preview.failureReason ? '불합격' : '';
    } else if (keys.includes('firstWait') && preview.firstWait && !base.firstWait &&
               !base.finalResult && !base.failureReason && !keys.includes('failureReason')) {
      finalResult = '예비';
    }
  }
  const cascaded = cascadeStageResult_(
    selectionType,
    preview.stage1,
    finalResult,
    preview.failureReason
  );
  const changedKeys = mergeRequest.changedKeys.slice();
  if (isStepwiseStageFailure_(selectionType, preview.stage1)) {
    ['finalResult', 'failureReason'].forEach(key => {
      if (changedKeys.indexOf(key) === -1) changedKeys.push(key);
    });
  }
  ['finalResult', 'failureReason'].forEach(key => {
    if (cascaded[key] !== preview[key] && changedKeys.indexOf(key) === -1) changedKeys.push(key);
  });
  return {
    changedKeys,
    requested: {
      ...mergeRequest.requested,
      finalResult: cascaded.finalResult,
      failureReason: cascaded.failureReason,
    },
  };
}

function isStepwiseStageFailure_(selectionType, stage1) {
  return normalize_(selectionType).replace(/\s+/g, '').includes('단계별') &&
    text_(stage1) === '불합격';
}

function cascadeStageResult_(selectionType, stage1, finalResult, failureReason) {
  if (isStepwiseStageFailure_(selectionType, stage1)) {
    return { finalResult: '불합격', failureReason: '1단계 불합격' };
  }
  const normalizedFinalResult = text_(finalResult);
  let normalizedFailureReason = text_(failureReason);
  if (normalizedFinalResult === '예비') return { finalResult: '예비', failureReason: '예비' };
  if (normalizedFailureReason === '예비') normalizedFailureReason = '';
  if (normalizedFinalResult === '불합격' && !normalizedFailureReason) normalizedFailureReason = '불합격';
  if (normalizedFinalResult === '합격' || normalizedFinalResult === '충원합격') normalizedFailureReason = '';
  return { finalResult: normalizedFinalResult, failureReason: normalizedFailureReason };
}


function toRecord_(row, rowNumber, versionsByResult) {
  const stage1Locked = normalize_(row[COL.selectionType]) === '일괄합산' ||
    normalize_(row[COL.stage1]) === '일괄합산';
  return {
    id: makeRecordId_(row),
    version: makeVersion_(row, versionsByResult),
    rowNumber: Number(rowNumber) || 0,
    universityType: text_(row[COL.universityType]),
    enrollment: text_(row[COL.enrollment]),
    classNo: text_(row[COL.classNo]),
    studentNo: text_(row[COL.studentNo]),
    name: text_(row[COL.name]),
    university: text_(row[COL.university]),
    track: text_(row[COL.track]),
    admissionType: normalizeAdmissionTypeForRow_(row),
    admissionName: resolveAdmissionName_(row),
    recruitmentUnit: text_(row[COL.department]),
    birthdate: normalizeBirthdate_(row[COL.birthdate]),
    examNo: text_(row[COL.examNo]),
    selectionType: text_(row[COL.selectionType]),
    stage1Locked,
    stage1: stage1Locked ? '일괄합산' : text_(row[COL.stage1]),
    finalResult: text_(row[COL.finalResult]),
    failureReason: text_(row[COL.failureReason]),
    firstWait: text_(row[COL.firstWait]),
    finalWait: text_(row[COL.finalWait]),
  };
}

function makeRecordId_(row) {
  const stable = [
    row[COL.universityType], row[COL.enrollment], row[COL.schoolYear], row[COL.classNo],
    row[COL.studentNo], row[COL.name], row[COL.university], row[COL.season],
    row[COL.admissionType], row[COL.selectionType], row[COL.track], row[COL.admissionName],
    row[COL.department], row[COL.originalUnit], row[COL.birthdate], row[COL.examNo],
  ].map(text_).join('\u001f');
  return digestHex_(stable);
}

function makeVersion_(row, versionsByResult) {
  const values = [
    row[COL.stage1], row[COL.finalResult], row[COL.failureReason],
    row[COL.firstWait], row[COL.finalWait],
  ].map(text_).join('\u001f');
  if (!versionsByResult) return digestHex_(values);
  let version = versionsByResult.get(values);
  if (!version) {
    version = digestHex_(values);
    versionsByResult.set(values, version);
  }
  return version;
}

function normalizeAdmissionType_(value) {
  const raw = inlineText_(value);
  const compact = normalize_(raw).replace(/（/g, '(').replace(/）/g, ')');
  const slashless = compact.replace(/[\/·ㆍ]/g, '');
  if (compact === '교과' || compact === '교과(학생부)' || compact.includes('학생부위주(교과)') || compact.includes('학생부교과')) return '교과(학생부)';
  if (compact === '종합' || compact.includes('학생부위주(종합)') || compact.includes('학생부종합')) return '종합';
  if (compact.includes('논술')) return '논술';
  if (slashless === '실기실적위주' || slashless === '실기실적') return '실기·실적';
  if (compact === '학생부위주' || compact === '학생부') return '교과(학생부)';
  if (compact === '교과(면접)') return '교과(면접)';
  if (compact === '면접위주' || compact === '면접') return '면접';
  return raw;
}

function normalizeAdmissionTypeForRow_(row) {
  // 전형명이나 대학 종류만으로 분류를 추정하지 않습니다.
  // `교과(면접)`은 공식 모집요강에서 교과 성적을 정량 반영하면서
  // 어느 선발 단계에서든 면접을 함께 실시하는 행에 I열로 명시합니다.
  // 반영비율이나 일괄/단계별 여부만으로 다른 유형으로 바꾸지 않습니다.
  return normalizeAdmissionType_(row[COL.admissionType]);
}

function normalizeAdmissionName_(value, admissionType) {
  const original = inlineText_(value);
  if (!original) return '';

  // 일부 대학의 L열은 전형유형을 대괄호 태그로 한 번 더 붙입니다.
  // 태그만 제거하고 뒤의 공식 전형명과 내부 괄호는 그대로 둡니다.
  const withoutLeadingTag = original.replace(
    /^\[\s*(?:학생부\s*종합|학생부\s*교과|실기\s*(?:[/·ㆍ]\s*)?실적)\s*\]\s*/,
    ''
  );
  if (withoutLeadingTag !== original) return withoutLeadingTag || original;

  const type = normalizeAdmissionType_(admissionType);
  const prefixesByType = {
    '교과(학생부)': [
      /^학생부\s*위주\s*[\(（]\s*교과\s*[\)）]/,
      /^학생부\s*교과/,
      /^교과/,
    ],
    '종합': [
      /^학생부\s*위주\s*[\(（]\s*종합\s*[\)）]/,
      /^학생부\s*종합/,
      /^종합/,
    ],
    '논술': [
      /^논술\s*위주/,
      /^논술/,
    ],
    '실기·실적': [
      /^실기\s*(?:[/·ㆍ]\s*)?실적\s*위주/,
      /^실기\s*(?:[/·ㆍ]\s*)?실적/,
      /^실기/,
    ],
    '학생부': [
      /^학생부\s*위주/,
      /^학생부/,
    ],
    '교과(면접)': [
      /^면접\s*위주/,
      /^면접/,
    ],
    '면접': [
      /^면접\s*위주/,
      /^면접/,
    ],
  };
  const prefixes = (prefixesByType[type] || []).slice();
  const rawType = inlineText_(admissionType);
  if (rawType) prefixes.push(new RegExp('^' + escapeRegExp_(rawType)));

  for (let index = 0; index < prefixes.length; index += 1) {
    const match = original.match(prefixes[index]);
    if (!match) continue;

    // 전형유형 바깥쪽 한 겹만 제거합니다. 내부의 "전형", Ⅰ/Ⅱ,
    // 서류형/면접형과 중첩 괄호는 공식 명칭의 일부일 수 있어 보존합니다.
    const rest = original.slice(match[0].length);
    if (!/^\s*(?:[\(（\[【{]|[:：\-–—/|·,，;；])/.test(rest)) continue;

    const withoutPrefix = rest
      .replace(/^\s*(?:[:：\-–—/|·,，;；]+\s*)+/, '')
      .trim();
    const unwrapped = unwrapSingleAdmissionWrapper_(withoutPrefix);
    const beginsWithWrapper = /^[\(（\[【{]/.test(withoutPrefix);
    if (beginsWithWrapper && unwrapped === withoutPrefix) return original;
    return unwrapped || original;
  }

  return original;
}

/**
 * 화면에 표시할 전형명은 다음 우선순위를 따릅니다.
 * 1) 대학어디가/대학 공식 모집요강으로 확인한 교정값
 * 2) L열 전형명(중복된 전형유형 표기만 제거)
 * 3) L열이 비어 있을 때에만 N열의 유효한 전형명 조각
 */
function resolveAdmissionName_(row) {
  const university = inlineText_(row[COL.university]);
  const rawName = inlineText_(row[COL.admissionName]);
  const admissionType = row[COL.admissionType];
  const official = resolveOfficialAdmissionName_(university, rawName);
  if (official) return official;

  const nameFromL = normalizeAdmissionName_(rawName, admissionType);
  const nameFromN = extractAdmissionNameFromOriginalUnit_(
    row[COL.originalUnit],
    row[COL.department],
    admissionType
  );
  return crossCheckAdmissionNames_(nameFromL, nameFromN);
}

function crossCheckAdmissionNames_(nameFromL, nameFromN) {
  const primary = inlineText_(nameFromL);
  const reference = inlineText_(nameFromN);
  if (!primary) return reference;
  if (!reference) return primary;

  const primaryKey = normalize_(primary);
  const referenceKey = normalize_(reference);
  if (primaryKey === referenceKey) return primary;

  // N열은 교차 검토와 검색 보조에만 씁니다. 서로 다른 표기라면
  // 사용자 지정 우선순위에 따라 비어 있지 않은 L열을 유지합니다.
  return primary;
}

function resolveOfficialAdmissionName_(university, rawName) {
  const universityKey = normalize_(university);
  const nameKey = normalize_(rawName)
    .replace(/（/g, '(')
    .replace(/）/g, ')')
    .replace(/[–—]/g, '-');
  if (!universityKey || !nameKey) return '';

  // 아래 교정값은 2027학년도 대학어디가/대학 공식 전형계획에서
  // 명칭을 확인한 경우만 둡니다. 전형유형은 별도 열에 있으므로
  // "학생부교과(...)" 같은 바깥 분류어는 표시값에서 제외합니다.
  if (universityKey === '광운대학교') {
    if (nameKey.includes('광운참빛인재전형ⅰ-면접형') || nameKey.includes('광운참빛인재전형i-면접형')) {
      return '광운참빛인재전형Ⅰ-면접형';
    }
    if (nameKey.includes('광운참빛인재전형ⅱ-서류형') || nameKey.includes('광운참빛인재전형ii-서류형')) {
      return '광운참빛인재전형Ⅱ-서류형';
    }
    if (nameKey.includes('소프트웨어우수인재전형')) return '소프트웨어우수인재전형';
  }

  if (universityKey === '세종대학교') {
    if (nameKey.includes('세종창의인재') || nameKey.includes('세종인재')) {
      if (nameKey.includes('면접형')) return '세종인재 전형(면접형)';
      if (nameKey.includes('서류형')) return '세종인재 전형(서류형)';
    }
  }

  if (universityKey === '건국대학교') {
    if (nameKey.includes('ku자기추천')) return 'KU자기추천';
    if (nameKey.includes('ku지역균형')) return 'KU지역균형';
    if (nameKey.includes('ku논술우수자')) return 'KU논술우수자';
  }

  if (universityKey === '동국대학교') {
    if (nameKey.includes('학교장추천인재')) return '학교장추천인재';
    if (nameKey.includes('dodream')) return 'Do Dream';
    if (nameKey.includes('논술')) return '논술';
  }

  if (universityKey === '청운대학교') {
    if (nameKey.includes('일반전형')) return '일반전형';
    if (nameKey.includes('청운인재전형')) return '청운인재전형';
    if (nameKey.includes('지역인재전형')) return '지역인재전형';
  }

  if (universityKey === '국민대학교' && nameKey.includes('국민프런티어')) {
    return '국민프런티어';
  }

  if (universityKey === '경기대학교' && nameKey.includes('kgu학생부종합')) {
    return 'KGU학생부종합전형';
  }

  if (universityKey === '명지대학교') {
    if (nameKey.includes('명지인재면접')) return '명지인재면접전형';
    if (nameKey.includes('명지인재서류')) return '명지인재서류전형';
  }

  if (universityKey === '한성대학교' && nameKey.includes('한성인재')) {
    return '한성인재';
  }

  return '';
}

function extractAdmissionNameFromOriginalUnit_(value, department, admissionType) {
  const source = inlineText_(value);
  if (!source || isUnusableOriginalUnit_(source)) return '';

  const departmentKey = normalize_(department);
  const candidates = source
    .split(/\s*(?:-|–|—|\||\/|>)\s*/)
    .map(inlineText_)
    .filter(Boolean)
    .filter(candidate => normalize_(candidate) !== departmentKey)
    .filter(candidate => !isUnusableOriginalUnit_(candidate))
    .filter(candidate => /(전형|추천|인재|우수자|논술|실기|특기|교과|종합|균형|면접)/.test(candidate));

  if (!candidates.length) return '';
  return normalizeAdmissionName_(candidates[0], admissionType);
}

function isUnusableOriginalUnit_(value) {
  const compact = normalize_(value);
  if (!compact) return true;
  return /^group\d*$/i.test(compact) ||
    compact === '비블라인드' ||
    compact === '수시전형전체' ||
    compact === '수시모집' ||
    /^20\d{2}학년도.*수시모집$/.test(compact);
}

function escapeRegExp_(value) {
  return String(value).replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function unwrapSingleAdmissionWrapper_(value) {
  const source = inlineText_(value);
  if (!source) return '';

  const closingFor = {
    '(': ')',
    '（': '）',
    '[': ']',
    '【': '】',
    '{': '}',
  };
  const opening = source.charAt(0);
  const expectedClosing = closingFor[opening];
  if (!expectedClosing) return source;

  const stack = [expectedClosing];
  for (let index = 1; index < source.length; index += 1) {
    const character = source.charAt(index);
    if (closingFor[character]) {
      stack.push(closingFor[character]);
    } else if (character === stack[stack.length - 1]) {
      stack.pop();
      if (stack.length === 0) {
        return index === source.length - 1
          ? source.slice(1, -1).trim()
          : source;
      }
    }
  }

  return source;
}

function normalizeBirthdate_(value) {
  const raw = inlineText_(value);
  if (!raw) return '';

  // Preserve a two-digit source year as YYMMDD (for example 08.06.26 ->
  // 080626), while retaining an explicitly supplied four-digit year.
  const parts = raw.match(/\d+/g) || [];
  if (parts.length >= 3 && /^\d{2}$/.test(parts[0]) && /^\d{1,2}$/.test(parts[1]) && /^\d{1,2}$/.test(parts[2])) {
    return parts[0] + parts[1].padStart(2, '0') + parts[2].padStart(2, '0');
  }
  if (parts.length >= 3 && /^\d{4}$/.test(parts[0]) && /^\d{1,2}$/.test(parts[1]) && /^\d{1,2}$/.test(parts[2])) {
    return parts[0] + parts[1].padStart(2, '0') + parts[2].padStart(2, '0');
  }

  const digits = raw.replace(/\D/g, '');
  if (digits.length === 6 || digits.length === 8) return digits;
  return digits.slice(0, 8);
}

function inlineText_(value) {
  return text_(value)
    .replace(/[\r\n\t\f\v]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function includesAdmissionName_(source, query) {
  if (!normalize_(query)) return true;
  return admissionNameContains_(source, query) ||
    admissionNameContains_(normalizeAdmissionName_(source), query);
}

function admissionNameContains_(source, query) {
  const candidate = normalize_(source);
  const target = normalize_(query);
  if (!target) return true;

  let matchIndex = candidate.indexOf(target);
  while (matchIndex !== -1) {
    const suffix = target.match(/(?:[ivx]+|[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]+|\d+)$/i);
    const nextCharacter = candidate.charAt(matchIndex + target.length);
    const continuesNumbering = suffix && (/^\d+$/.test(suffix[0])
      ? /\d/.test(nextCharacter)
      : /[ivxⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]/i.test(nextCharacter));
    if (!continuesNumbering) return true;
    matchIndex = candidate.indexOf(target, matchIndex + 1);
  }
  return false;
}

function includesAdmissionNameRow_(row, query) {
  if (!normalize_(query)) return true;
  const sources = [
    resolveAdmissionName_(row),
    row[COL.admissionName],
    extractAdmissionNameFromOriginalUnit_(
      row[COL.originalUnit],
      row[COL.department],
      row[COL.admissionType]
    ),
  ];
  return sources.some(source => includesAdmissionName_(source, query));
}

function validateEnum_(value, allowed, label) {
  const cleaned = cleanText_(value, 40);
  if (allowed.indexOf(cleaned) === -1) {
    throw apiError_('INVALID_VALUE', `${label} 값이 허용 목록에 없습니다.`);
  }
  return cleaned;
}

function validateRank_(value, currentValue, label) {
  if (value != null && typeof value !== 'string' && typeof value !== 'number') {
    throw apiError_('INVALID_VALUE', `${label}는 숫자 또는 텍스트로 입력해 주세요.`);
  }
  const raw = text_(value);
  if (raw === currentValue) return currentValue;
  const cleaned = raw.replace(/[\u0000-\u001F\u007F]/g, '').trim();
  if (cleaned.length > WAIT_RANK_MAX_LENGTH) {
    throw apiError_('INVALID_VALUE', `${label}는 ${WAIT_RANK_MAX_LENGTH}자까지 입력할 수 있습니다.`);
  }
  return cleaned;
}

function uniqueSorted_(values, numeric) {
  const seen = {};
  values.forEach(value => {
    const text = text_(value).trim();
    if (text) seen[text] = true;
  });
  return Object.keys(seen).sort((a, b) => numeric
    ? Number(a) - Number(b)
    : a.localeCompare(b, 'ko'));
}

function includes_(source, query) {
  const q = normalize_(query);
  return !q || normalize_(source).includes(q);
}

function equals_(source, query) {
  const q = normalize_(query);
  return !q || normalize_(source) === q;
}

function normalize_(value) {
  return text_(value).trim().toLocaleLowerCase('ko-KR').replace(/\s+/g, '');
}

function cleanText_(value, maxLength) {
  return text_(value)
    .replace(/[\u0000-\u001F\u007F]/g, '')
    .trim()
    .slice(0, maxLength);
}

function cleanBoolean_(value) {
  if (value === true || value === 1) return true;
  const normalized = normalize_(value);
  return normalized === 'true' || normalized === '1' || normalized === 'on' || normalized === 'yes';
}

function text_(value) {
  return value === null || value === undefined ? '' : String(value);
}

function digestHex_(value) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, value, Utilities.Charset.UTF_8);
  return bytes.map(byte => {
    const unsigned = byte < 0 ? byte + 256 : byte;
    return ('0' + unsigned.toString(16)).slice(-2);
  }).join('');
}

function sign_(payload, secret) {
  const bytes = Utilities.computeHmacSha256Signature(payload, secret, Utilities.Charset.UTF_8);
  return Utilities.base64EncodeWebSafe(bytes).replace(/=+$/g, '');
}

function base64UrlEncode_(value) {
  return Utilities.base64EncodeWebSafe(value, Utilities.Charset.UTF_8).replace(/=+$/g, '');
}

function base64UrlDecode_(value) {
  const padding = '==='.slice((value.length + 3) % 4);
  return Utilities.newBlob(Utilities.base64DecodeWebSafe(value + padding)).getDataAsString('UTF-8');
}

function constantTimeEqual_(a, b) {
  const left = digestHex_(a);
  const right = digestHex_(b);
  let diff = left.length ^ right.length;
  for (let i = 0; i < Math.max(left.length, right.length); i += 1) {
    diff |= (left.charCodeAt(i) || 0) ^ (right.charCodeAt(i) || 0);
  }
  return diff === 0;
}

function apiError_(code, message) {
  const error = new Error(message);
  error.code = code;
  return error;
}

function safeErrorMessage_(error) {
  if (error && error.message) return String(error.message).slice(0, 240);
  return '알 수 없는 오류가 발생했습니다.';
}

function json_(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}
