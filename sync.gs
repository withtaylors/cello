// Cello — Apps Script 의 Sync 스크립트 파일 내용을 모두 지우고 이 파일 전체를 붙여넣으세요

// ===================== Sync.gs =====================
/**
 * Sync — 다른 기기에서 바꾼 내용이, 이미 열려 있는 화면에 새로고침 없이 나타나게 한다.
 *
 * Apps Script 웹앱은 서버가 화면으로 먼저 알려 줄 방법이 없다. 그래서 화면이 몇 초마다 "다른 곳에서 바뀐 것이 있나?" 하고 묻는다.
 * 이 물음은 자주 오므로 시트를 읽지 않고 번호 하나만 본다.
 *  - 화면의 모든 요청은 api 대신 apiLive 로 들어온다. 무언가를 바꾸는 요청이 끝나면 변경 번호를 1 올리고, 어느 화면이 바꿨는지 함께 적는다
 *  - 화면은 changedSince(마지막으로 본 번호) 로 묻는다. 그 뒤의 변경 중 다른 화면이 한 것이 있으면 시트를 다시 읽는다
 *
 * 번호는 계정마다 따로다 — 내 PC·내 휴대폰·내 다른 탭끼리만 서로 알린다.
 * 원본은 사용자 속성에 두고, 자주 오는 물음은 사용자 캐시에서 답한다. 속성 읽기에는 하루 횟수 제한이 있지만 캐시에는 없어서,
 * 화면이 2초마다 물어도 제한에 닿지 않는다. 캐시가 비었거나 사라지면 속성에서 다시 채운다.
 * 시트를 직접 고친 것과 자동 실행(트리거)이 남긴 것은 번호를 올리지 않는다. 그런 변경은 전처럼 화면을 열거나 탭으로 돌아올 때 보인다.
 * 이 파일이 없어도 앱은 돈다: 화면이 apiLive 가 없는 것을 알아보고 api 를 그대로 부른다 (다른 기기의 변경은 탭으로 돌아올 때 반영).
 */
const Sync = {
  KEY: 'SYNC_REV',
  KEEP: 40,           // 최근 변경을 누가 했는지 기억하는 개수. 이보다 오래 못 본 화면은 따지지 않고 다시 읽게 한다
  CACHE_S: 21600,     // 캐시 보관 시간(초) — 최대값인 6시간

  /** 다른 화면이 보는 내용을 바꾸지 않는 요청 — 번호를 올리지 않는다 */
  QUIET: ['bootstrap', 'agentRuns', 'usage', 'allowOverToday', 'settings', 'saveLLM', 'clearLLM', 'deleteProvider', 'testLLM',
    'saveMail', 'sendBriefingNow', 'backupSheet', 'templateSheet', 'driveResolve', 'chat'],
  /** 오래 걸리는 요청 — 시작할 때도 번호를 올려서, 다른 화면이 '실행 중'을 바로 보게 한다 */
  LONG: ['runPrompt', 'runAgent'],

  /**
   * 지금의 변경 번호와, 최근 변경을 한 화면들 (by 의 마지막이 rev 번째 변경을 한 화면).
   * fresh: 캐시를 건너뛰고 속성(원본)에서 읽는다 — 번호를 올릴 때처럼 정확해야 할 때
   */
  state(fresh) {
    let raw = null;
    if (!fresh) { try { raw = CacheService.getUserCache().get(Sync.KEY); } catch (e) {} }
    if (raw == null) {
      raw = PropertiesService.getUserProperties().getProperty(Sync.KEY) || '{}';
      Sync.remember(raw);
    }
    let saved = {};
    try { saved = JSON.parse(raw) || {}; } catch (e) {}
    return { rev: Number(saved.rev) || 0, by: Array.isArray(saved.by) ? saved.by.map(String) : [] };
  },

  /** 캐시에 담아 둔다. 캐시가 안 되면 다음 물음이 속성에서 읽을 뿐이다 */
  remember(raw) {
    try { CacheService.getUserCache().put(Sync.KEY, raw, Sync.CACHE_S); } catch (e) {}
  },

  /** 변경 하나를 적는다. 같은 계정의 요청이 겹쳐도 번호가 꼬이지 않게 계정별 잠금 안에서 원본을 읽고 쓴다 */
  mark(client) {
    try {
      Lock.run(() => {
        const st = Sync.state(true);
        st.rev++;
        st.by = st.by.concat([Sync.name(client)]).slice(-Sync.KEEP);
        const raw = JSON.stringify(st);
        PropertiesService.getUserProperties().setProperty(Sync.KEY, raw);
        Sync.remember(raw);
      });
    } catch (e) { Util.logError('Sync.mark', e); }   // 번호를 못 올려도 저장은 이미 끝났다 — 다른 화면이 조금 늦게 알 뿐이다
  },

  /** rev 뒤로 다른 화면이 바꾼 것이 있는가. 그 사이의 변경이 모두 물어본 화면 자신의 것이면 없다고 답한다 */
  since(rev, client) {
    const st = Sync.state(), gap = st.rev - (Number(rev) || 0), me = Sync.name(client);
    const allMine = gap >= 0 && gap <= st.by.length && st.by.slice(st.by.length - gap).every(who => who === me);
    return { rev: st.rev, changed: !allMine };
  },

  name: client => String(client || '').slice(0, 40)
};

/** 지금 쓰는 Cello DB 시트의 파일 id (주소에서 꺼낸다). 못 찾으면 '' */
function sheetFileId() {
  return (/\/d\/([\w-]+)/.exec(Lock.run(() => Store.url())) || [])[1] || '';
}

/**
 * Template — 빈 Cello DB 양식을 엑셀로 내려받게 한다.
 * 지금 쓰는 시트를 통째로 복사한 뒤 탭마다 머리줄만 남기고 비운다 (Guide 탭은 그대로). 열 구성·목록 선택·모양이 지금 시트와 똑같다.
 * 복사본은 'Cello DB template' 이라는 이름으로 내 드라이브에 하나만 둔다 — 다시 만들 때 예전 것은 휴지통으로 보낸다.
 * 이름이 'Cello DB' 와 달라서, 앱이 원본 시트로 착각해 이어 쓰는 일은 없다.
 */
const Template = {
  KEY: 'TEMPLATE_ID',
  NAME: 'Cello DB template',
  KEEP_TABS: ['Guide'],

  make() {
    const mine = PropertiesService.getUserProperties(), old = mine.getProperty(Template.KEY);
    if (old) { try { DriveApp.getFileById(old).setTrashed(true); } catch (e) {} }   // 이미 지웠으면 그냥 넘어간다
    const id = sheetFileId();
    if (!id) throw new Error('Cello DB 시트를 찾을 수 없음 — 새로고침 후 다시 시도');
    const copy = DriveApp.getFileById(id).makeCopy(Template.NAME);
    SpreadsheetApp.openById(copy.getId()).getSheets().forEach(sh => {
      if (Template.KEEP_TABS.indexOf(sh.getName()) >= 0) return;
      const last = sh.getLastRow();
      if (last > 1) sh.getRange(2, 1, last - 1, sh.getMaxColumns()).clearContent();
    });
    SpreadsheetApp.flush();
    mine.setProperty(Template.KEY, copy.getId());
    return { name: Template.NAME, url: 'https://docs.google.com/spreadsheets/d/' + copy.getId() + '/export?format=xlsx' };
  }
};

/**
 * Archive — 시트의 용량(줄 수)이 기준을 넘으면 시트를 통째로 보관하고 새 버전으로 넘어간다.
 *
 * 용량 = 모든 탭의 데이터 줄 수를 더한 것 (머리줄과 Guide 탭 제외). 할 일뿐 아니라 변경 이력·AI 사용 기록·에이전트 노트·채팅도
 * 쓰는 만큼 계속 쌓이므로, 완료 건수가 아니라 시트 전체의 줄 수를 기준으로 삼는다. 기준을 넘으면:
 *  1) 지금 시트 전체를 'Cello DB v3 archive 2026-12-10 14:00' 같은 이름으로 내 드라이브에 복사한다 (이것이 보관본 — 모든 탭이 그대로 들어 있다)
 *  2) 쓰던 시트를 비워 새 버전(v4)으로 만든다. 남기는 것과 비우는 것:
 *     - 남김: 끝나지 않은 할 일, 영역, 메모, 프롬프트, 내 상태, 설정, 보관한 영역(archive 탭)
 *     - 비움: 완료(Done)한 할 일, 변경 이력 전부, 오늘 이전의 AI 사용 기록, 화면에 나오지 않는 오래된 에이전트 노트·채팅
 * 쓰던 시트 파일은 그대로 이어 쓴다 — 주소·앱 연결·다른 기기가 바뀌지 않는다. 버전 번호만 하나 오른다.
 * 복사가 끝난 뒤에만 비우므로 잃는 것이 없다. 보관본은 이름이 'Cello DB' 와 달라서 앱이 원본으로 착각해 이어 쓰지 않는다.
 *
 * 자동: 화면이 열릴 때 설정(On · 기준 줄 수)을 보고 넘었으면 run 을 부른다. 서버도 같은 조건을 한 번 더 확인한다.
 *       보관해도 줄어들 것이 거의 없을 때(끝나지 않은 할 일만으로 기준을 넘는 경우)는 자동으로 돌지 않는다 — 열 때마다 보관본이 생기지 않게.
 * 손으로: Settings → My data → Archive now (force).
 * 설정과 버전은 계정마다 사용자 속성 ARCHIVE 에 둔다: { on, rows(기준 줄 수), version, last(마지막 보관일), lastUrl(마지막 보관본 주소) }
 */
const Archive = {
  KEY: 'ARCHIVE',
  LIMITS: [500, 1000, 2000, 5000],
  DEFAULT_LIMIT: 1000,
  SKIP_TABS: ['Guide'],        // 용량에 세지 않는 탭
  KEEP_NOTES: 60,              // 남겨 두는 최근 에이전트 노트 수 (화면에 보내는 수 — Code.gs 의 Runs.KEEP)
  KEEP_CHATS: 200,             // 남겨 두는 최근 채팅 수 (화면에 보내는 수)

  state() {
    let s = {};
    try { s = JSON.parse(PropertiesService.getUserProperties().getProperty(Archive.KEY) || '{}') || {}; } catch (e) {}
    return {
      on: s.on === true,
      rows: Archive.LIMITS.indexOf(Number(s.rows)) >= 0 ? Number(s.rows) : Archive.DEFAULT_LIMIT,
      version: Math.max(1, Math.round(Number(s.version)) || 1),
      last: String(s.last || ''), lastUrl: String(s.lastUrl || '')
    };
  },
  keep(st) {
    PropertiesService.getUserProperties().setProperty(Archive.KEY, JSON.stringify(st));
    return st;
  },

  /** 시트의 용량: 탭마다 데이터 줄 수 (머리줄 제외) → { rows: 합계, tabs: { 탭 이름: 줄 수 } }. 줄 수만 세고 내용은 읽지 않는다 */
  size(id) {
    const tabs = {};
    let rows = 0;
    SpreadsheetApp.openById(id).getSheets().forEach(sh => {
      if (Archive.SKIP_TABS.indexOf(sh.getName()) >= 0) return;
      const n = Math.max(0, sh.getLastRow() - 1);
      tabs[sh.getName()] = n;
      rows += n;
    });
    return { rows, tabs };
  },

  /** 화면에 보내는 값: 설정·버전에 지금 용량을 붙인다 */
  info(st, id) {
    id = id || sheetFileId();
    return Object.assign({}, st, { size: id ? Archive.size(id) : { rows: 0, tabs: {} } });
  },

  /** 화면에서 바꾼 설정 (켜기·끄기, 기준 줄 수). 버전과 보관 기록은 건드리지 않는다 */
  save(p) {
    const st = Archive.state();
    st.on = !!(p && p.on);
    if (p && Archive.LIMITS.indexOf(Number(p.rows)) >= 0) st.rows = Number(p.rows);
    return Archive.info(Archive.keep(st));
  },

  /** 새 버전으로 넘어갈 때 비울 줄: { 탭 이름: [id…] } */
  plan() {
    const today = Util.today(), ids = rows => rows.map(r => r.id);
    const notes = Store.list('agent_runs'), chats = Store.list('chats');
    return {
      tasks: ids(Store.list('tasks', t => t.status === 'done')),
      history: ids(Store.list('history')),
      usage: ids(Store.list('usage', u => String(u.date) !== today)),   // 오늘 기록은 하루 예산을 세는 데 쓰므로 남긴다
      agent_runs: ids(notes.slice(0, Math.max(0, notes.length - Archive.KEEP_NOTES)).filter(n => n.state !== 'running')),
      chats: ids(chats.slice(0, Math.max(0, chats.length - Archive.KEEP_CHATS)))
    };
  },
  /** 자동 보관이 돌려면 적어도 이만큼은 줄어들어야 한다 (기준의 10%, 최소 20줄) */
  minGain: limit => Math.max(20, Math.round(limit * 0.1)),

  /**
   * force: 손으로 누른 보관 — 켜져 있는지, 기준을 넘었는지 따지지 않는다.
   * → { archived: 비운 줄 수, done: 그중 완료한 할 일 수, name, url, info }. 비울 것이 없으면 archived 0
   */
  run(force) {
    const id = sheetFileId();
    return Lock.run(() => {
      const st = Archive.state();
      if (!id) throw new Error('Cello DB 시트를 찾을 수 없음 — 새로고침 후 다시 시도');
      SpreadsheetApp.flush();   // 아직 시트에 반영되지 않은 쓰기가 용량 계산과 보관본에서 빠지지 않게
      const before = Archive.size(id), plan = Archive.plan();
      const gain = Object.keys(plan).reduce((n, tab) => n + plan[tab].length, 0);
      const due = st.on && before.rows > st.rows && gain >= Archive.minGain(st.rows);
      if (!gain || (!force && !due)) return { archived: 0, info: Object.assign({}, st, { size: before }) };

      const name = 'Cello DB v' + st.version + ' archive ' + Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm');
      const copy = DriveApp.getFileById(id).makeCopy(name);   // 여기서 실패하면 아무것도 비우지 않고 끝난다
      Object.keys(plan).forEach(tab => { if (plan[tab].length) Store.removeMany(tab, plan[tab]); });
      History.log([History.row({ title: name, id: '' }, 'Archived', before.rows + ' rows · Done ' + plan.tasks.length, 'v' + (st.version + 1), force ? 'Me' : 'Auto')]);
      st.version++;
      st.last = Util.today();
      st.lastUrl = copy.getUrl();
      Archive.keep(st);
      SpreadsheetApp.flush();   // 비운 뒤의 줄 수를 세기 전에 시트에 반영한다
      return { archived: gain, done: plan.tasks.length, name, url: st.lastUrl, info: Object.assign({}, st, { size: Archive.size(id) }) };
    });
  }
};

/** Code.gs 의 api 에는 없고 이 파일이 맡는 요청 */
const SYNC_API = {
  templateSheet: () => Template.make(),
  archiveInfo: () => Archive.info(Archive.state()),
  saveArchive: p => Archive.save(p),
  archiveSheet: p => Archive.run(!!(p && p.force))
};
/** SYNC_API 의 요청 중 다른 화면이 보는 내용을 바꾸는 것: 답을 보고 바꿨으면 true */
const SYNC_CHANGED = {
  archiveSheet: data => !!(data && data.archived)
};

/**
 * 화면이 부르는 입구. 하는 일과 돌려주는 답은 Code.gs 의 api 와 같고, 여기에 변경 번호 관리와 SYNC_API 의 요청을 더한다.
 * client: 화면이 열릴 때 스스로 정한 이름 (자기가 한 변경과 다른 화면이 한 변경을 구별하는 데만 쓴다)
 */
function apiLive(method, payload, client) {
  if (SYNC_API[method]) {
    try {
      const data = SYNC_API[method](payload || {});
      if (SYNC_CHANGED[method] && SYNC_CHANGED[method](data)) Sync.mark(client);
      return { ok: true, data };
    } catch (err) { console.error(method, 'failed'); return { ok: false, error: Util.safe(err.message || err) }; }
  }
  const rev = Sync.state(true).rev;   // 요청을 처리하기 전의 번호
  if (Sync.LONG.indexOf(method) >= 0) Sync.mark(client);
  const result = api(method, payload);
  if (!result || !result.ok) return result;
  // 화면 전체를 읽어 가는 답에는 읽기 전의 번호를 함께 싣는다 — 읽는 사이에 다른 화면이 바꾼 것도 다음 물음에서 걸리게
  if (method === 'bootstrap') result.data.rev = rev;
  else if (Sync.QUIET.indexOf(method) < 0) Sync.mark(client);
  return result;
}

/** 화면이 몇 초마다 묻는다: rev 뒤로 다른 화면이 바꾼 것이 있나? 시트도 속성도 읽지 않고 캐시만 본다 → { rev, changed } */
function changedSince(rev, client) {
  return Sync.since(rev, client);
}