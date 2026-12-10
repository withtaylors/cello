// Cello — 이 파일 전체를 Apps Script 의 Code.gs 에 붙여넣으세요 (기존 내용은 모두 지우고)

// ===================== Code.gs =====================
/**
 * Cello — 업무 관리 (Google Apps Script)
 * 모든 데이터는 접속한 사람 자신의 드라이브에 있는 Cello DB 시트에 저장한다 (시트가 원본).
 *
 * 설정
 *  - 배포: 실행 주체 = '웹 앱에 액세스하는 사용자' (그래야 시트·메일·API 키가 사람마다 따로 잡힌다)
 *  - 스크립트 속성(선택): GEMINI_API_KEY, LLM_MODEL — 자기 키를 넣지 않은 사람이 쓰는 공용 키
 *  - 사람마다: 앱의 Agent → Connection 에서 자기 API 키·모델, Settings 에서 하루 브리핑 메일
 */

function doGet() {
  Lock.run(() => Store.ensureAll());
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Cello')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
}

/** AI 를 부르는 요청. 답을 기다리는 동안 다른 저장을 막지 않도록, 시트를 읽고 쓰는 구간만 스스로 잠근다 */
const SLOW_METHODS = ['runAgent', 'runPrompt', 'chat', 'testLLM'];

function api(method, payload) {
  try {
    const fn = API[method];
    if (!fn) throw new Error('Unknown method: ' + method);
    const run = () => fn(payload || {});
    return { ok: true, data: SLOW_METHODS.indexOf(method) >= 0 ? run() : Lock.run(run) };
  } catch (err) {
    if (err instanceof BudgetError) return { ok: false, error: 'BUDGET_EXCEEDED', budget: err.status };
    // the person sees the message on screen; the log (which the project owner may see) keeps only which call failed
    console.error(method, 'failed');
    return { ok: false, error: Util.safe(err.message || err) };
  }
}

/**
 * Lock — 같은 사람의 요청이 시트를 동시에 읽고 쓰지 못하게 한 줄로 세운다 (계정별 잠금).
 *
 * 왜 필요한가: 요청마다 시트를 읽어 줄 위치(_row)를 기억한 뒤 그 줄에 쓴다. 두 요청이 겹치면
 * 한쪽이 줄을 옮기거나 지운 사이에 다른 쪽이 옛 위치에 써서 엉뚱한 할 일을 덮어쓴다.
 * 그래서 읽기부터 쓰기까지를 한 잠금 안에서 하고, 잠금을 새로 잡을 때마다 시트를 다시 읽는다.
 */
const Lock = {
  WAIT_MS: 25000,
  depth: 0,

  run(fn) {
    if (Lock.depth > 0) return fn();   // 이미 잠금 안에서 부른 경우
    const lock = LockService.getUserLock();
    if (!lock.tryLock(Lock.WAIT_MS)) throw new Error('앞선 저장이 아직 끝나지 않음 — 잠시 후 다시 시도');
    Lock.depth++;
    Store.forget();                    // 잠금 밖에서 읽어 둔 내용은 믿지 않는다
    try {
      return fn();
    } finally {
      Lock.depth--;
      SpreadsheetApp.flush();          // 다음 요청이 읽기 전에 쓴 내용을 시트에 반영한다
      lock.releaseLock();
    }
  }
};

/** 할 일 쓰기 — 화면에서 고치든 되돌리든 같은 규칙을 거치도록 한곳에 모았다 */
const Tasks = {
  // status: todo(시작 전) · doing(진행 중) · hold(보류·취소) · done(완료) 또는 내가 추가한 상태 이름
  EDITABLE: ['projectId', 'group', 'priority', 'status', 'start', 'due', 'notes', 'title', 'links'],
  RESTORABLE: ['projectId', 'group', 'priority', 'status', 'start', 'due', 'notes', 'title', 'links', 'doneAt', 'capturedOn', 'order', 'createdAt'],
  MISSING: '할 일을 찾을 수 없음 — 새로고침 후 다시 시도',

  /** 화면에서 온 변경 중 고칠 수 있는 칸만 남기고, 완료일을 상태에 맞춘다 */
  clean(patch) {
    const change = {};
    Tasks.EDITABLE.forEach(k => { if (k in patch) change[k] = patch[k]; });
    if ('links' in change) change.links = Links.clean(change.links);
    if ('status' in change) change.doneAt = change.status === 'done' ? Util.today() : '';
    return change;
  },

  update(id, patch, by) {
    const before = Store.get('tasks', id);
    if (!before) throw new Error(Tasks.MISSING);
    const change = Tasks.clean(patch || {});
    History.log(History.diff(before, change, by));
    return Store.upsert('tasks', Object.assign({ id }, change));
  },

  /** 여러 할 일을 시트 쓰기 한 번으로 고친다 ([{ id, patch }]). 그사이 지워진 할 일은 건너뛴다 */
  updateMany(items, by) {
    const rows = [], log = [];
    (items || []).forEach(item => {
      const before = item && Store.get('tasks', item.id);
      if (!before) return;
      const change = Tasks.clean(item.patch || {});
      log.push.apply(log, History.diff(before, change, by));
      rows.push(Object.assign({ id: String(item.id) }, change));
    });
    History.log(log);
    if (rows.length) Store.bulkUpsert('tasks', rows);
    return rows.length;
  },

  /**
   * 되돌리기 — 할 일을 넘겨받은 모습 그대로 돌려놓는다.
   * 그사이 지워진 할 일은 같은 id 로 다시 만들고, removeIds(되돌릴 동작이 새로 만든 할 일)는 지운다.
   */
  restore(tasks, removeIds, by) {
    const rows = [], log = [];
    (tasks || []).forEach(task => {
      if (!task || !task.id || !String(task.title || '').trim()) return;
      const row = { id: String(task.id) };
      Tasks.RESTORABLE.forEach(k => { if (k in task) row[k] = task[k]; });
      if ('links' in row) row.links = Links.clean(row.links);
      const now = Store.get('tasks', row.id);
      if (now) log.push.apply(log, History.diff(now, row, by));
      else log.push(History.row(row, 'Restored', '', '', by));
      rows.push(row);
    });
    const gone = (removeIds || []).map(String).filter(id => Store.get('tasks', id));
    gone.forEach(id => log.push(History.deleted(Store.get('tasks', id), by)));
    History.log(log);
    if (rows.length) Store.bulkUpsert('tasks', rows, Store.byOrder);
    gone.forEach(id => Store.remove('tasks', id));
    return { restored: rows.length, removed: gone.length };
  }
};

const API = {
  bootstrap: () => {
    try { cleanupSyncTriggers(); } catch (e) { Util.logError('cleanupSyncTriggers', e); }
    try { Settings.syncMailTrigger(); } catch (e) { Util.logError('syncMailTrigger', e); }   // 시트에서 On/Off 를 바꿨으면 여기서 맞춘다
    try { dropReviewStatus(); } catch (e) { Util.logError('dropReviewStatus', e); }
    return {
      today: Util.today(),
      projects: Store.list('projects').sort((a, b) => (a.order || 0) - (b.order || 0)),
      tasks: Store.list('tasks', t => t.status !== 'archived'),
      memos: Store.list('memos'),
      prompts: Store.list('prompts'),
      chats: Store.list('chats').slice(-200),
      agentNotes: Runs.recent(),
      statuses: Statuses.list(),
      usage: Usage.today(),
      sheetUrl: Store.url(),
      downloadUrl: Store.downloadUrl(),
      account: Settings.account(),
      sheetLost: Store.lostNotice(),
      archivedAreas: AreaArchive.list()
    };
  },

  // ── 할 일 ──
  addTask: (p) => {
    const row = { title: p.title, projectId: p.projectId || '', group: p.group || '', priority: p.priority == null ? 1 : p.priority,
      start: p.start || '', due: p.due || '', status: p.status || 'todo', capturedOn: Util.today(), notes: p.notes || '', links: Links.clean(p.links) };
    const saved = Store.upsert('tasks', row);
    History.log([History.added(saved, 'Me')]);
    return saved;
  },
  updateTask: ({ id, patch }) => Tasks.update(id, patch, 'Me'),
  /** 여러 할 일을 한 번에: 묶어서 그룹 옮기기, 그룹 이름 바꾸기, 밀린 일 한꺼번에 옮기기 */
  updateTasks: ({ items }) => Tasks.updateMany(items, 'Me'),
  /** 되돌리기 (화면이 10초 동안 들고 있던 이전 모습으로) */
  restoreTasks: ({ tasks, removeIds }) => Tasks.restore(tasks, removeIds, 'Me'),
  toggleTask: ({ id }) => {
    const t = Store.get('tasks', id);
    if (!t) throw new Error(Tasks.MISSING);
    return Tasks.update(id, { status: t.status === 'done' ? 'todo' : 'done' }, 'Me');
  },
  /** 끌어서 바꾼 순서(와 그룹)를 한 번에 저장하고, 시트의 줄 순서도 같은 순서로 맞춘다 (순서가 없는 줄은 맨 아래 그대로) */
  reorderTasks: ({ items }) => {
    const rows = (items || []).filter(i => i && Store.get('tasks', i.id)).map(i => ({ id: i.id, order: Number(i.order) || 0, group: i.group || '' }));
    if (rows.length) Store.bulkUpsert('tasks', rows, Store.byOrder);
    return rows.length;
  },
  /** 영역 순서: 받은 id 순서대로 1, 2, 3… 을 매기고 시트의 줄 순서도 맞춘다 */
  reorderProjects: ({ ids }) => {
    const rows = (ids || []).filter(id => Store.get('projects', id)).map((id, i) => ({ id, order: i + 1 }));
    if (rows.length) Store.bulkUpsert('projects', rows, Store.byOrder);
    return rows.length;
  },
  deleteTask: ({ id }) => API.deleteTasks({ ids: [id] }) > 0,
  /** 여러 할 일을 시트 쓰기 한 번으로 지운다. 그사이 이미 지워진 것은 건너뛴다 */
  deleteTasks: ({ ids }) => {
    const gone = (ids || []).map(id => Store.get('tasks', id)).filter(Boolean);
    History.log(gone.map(t => History.deleted(t, 'Me')));
    return Store.removeMany('tasks', gone.map(t => t.id));
  },

  // ── 메모 ──
  saveMemo: (m) => {
    if (!String(m.body || '').trim()) throw new Error('메모 내용이 비어 있음');
    const row = { body: String(m.body), projectId: m.projectId || '' };
    if (m.id) row.id = m.id; else row.date = Util.today();
    return Store.upsert('memos', row);
  },
  deleteMemo: ({ id }) => Store.remove('memos', id),

  // ── 프로젝트 (자유롭게 추가·수정·삭제) ──
  saveProject: (p) => {
    const all = Store.list('projects');
    const name = String(p.name || '').trim();
    if (!name) throw new Error('이름이 필요함');
    if (all.some(x => x.name === name && x.id !== p.id)) throw new Error('이미 있는 영역: ' + name);
    const row = { name, color: p.color || 'blue' };
    if ('links' in p) row.links = Links.clean(p.links);
    if ('hidden' in p) row.hidden = Areas.isHidden(p) ? 'Yes' : '';   // 끝났거나 당분간 안 보는 영역
    if (p.id) row.id = p.id;
    else row.order = all.reduce((m, x) => Math.max(m, Number(x.order) || 0), 0) + 1;
    // 시트에는 영역을 이름으로 적으므로, 이름이 바뀌면 할 일·메모 시트도 새 이름으로 다시 쓴다
    const old = p.id ? all.find(x => x.id === p.id) : null;
    const renamed = old && old.name !== name;
    if (renamed) { Store.list('tasks'); Store.list('memos'); }
    const saved = Store.upsert('projects', row);
    if (renamed) { Store.bulkUpsert('tasks', []); Store.bulkUpsert('memos', []); }
    return saved;
  },
  deleteProject: ({ id }) => {
    const strip = r => ({ id: r.id, projectId: '' });
    const has = r => r.projectId === id;
    const moved = Store.list('tasks', has).map(strip);
    if (moved.length) Store.bulkUpsert('tasks', moved);
    const memos = Store.list('memos', has).map(strip);
    if (memos.length) Store.bulkUpsert('memos', memos);
    Store.remove('projects', id);
    return { moved: moved.length };
  },
  /** 영역 보관: 영역과 그 할 일·메모를 archive 탭으로 옮긴다 / 되살린다 / 보관한 것을 아주 지운다 */
  archiveArea: ({ id }) => AreaArchive.archive(id),
  restoreArea: ({ id }) => AreaArchive.restore(id),
  deleteArchivedArea: ({ id }) => AreaArchive.remove(id),

  // ── 에이전트 ──
  runAgent: ({ name, input }) => Agent.run(name, input || {}),
  applySuggestions: ({ runId, suggestions }) => {
    const valid = new Set(Store.list('projects').map(p => p.id));
    const items = (suggestions || []).filter(s => s && valid.has(s.projectId)).map(s => ({ id: s.id, patch: { projectId: s.projectId } }));
    Tasks.updateMany(items, 'Agent');
    if (runId) Store.upsert('agent_runs', { id: runId, dismissed: true });
    return true;
  },
  /**
   * 사람이 Apply 를 누른 제안을 서버에서 한 번에 반영한다. 요청이 도착하면 끝까지 처리되므로
   * 누른 뒤 화면을 닫아도 적용되고, 같은 제안이 두 번 적용되지 않게 노트에 적용 표시를 남긴다.
   */
  applyChanges: ({ noteId, changes, areaId }) => {
    const note = noteId ? Store.get('agent_runs', noteId) : null;
    const pl = note && note.payload && typeof note.payload === 'object' ? note.payload : {};
    if (pl.applied) throw new Error('이미 적용한 제안임');
    const today = Util.today(), clamp = v => Math.min(3, Math.max(1, Number(v) || 1));
    const ensureArea = name => {
      const hit = Store.list('projects').find(p => String(p.name).trim().toLowerCase() === String(name).trim().toLowerCase());
      if (hit) return hit.id;
      const n = Store.list('projects').length;
      return API.saveProject({ name: String(name).trim().slice(0, 30), color: Format.COLORS[n % Format.COLORS.length] }).id;
    };
    const ups = [], dels = [], log = []; let done = 0;
    (changes || []).forEach(c => {
      try {
        if (!c) return;
        const aid = c.projectId || (c.newArea ? ensureArea(c.newArea) : '');
        const status = STATUS_LABEL[c.status] && c.status !== 'archived' ? c.status : '';
        if (c.op === 'delete' && c.id) {
          const b = Store.get('tasks', c.id);
          if (b) { dels.push(String(c.id)); log.push(History.deleted(b, 'Agent')); done++; }
        } else if (c.op === 'add' && c.title) {
          ups.push({ title: String(c.title), projectId: aid || areaId || '', group: c.group || '', priority: clamp(c.priority), start: c.start || '', due: c.due || '',
            status: status || 'todo', doneAt: status === 'done' ? today : '', capturedOn: today, notes: '', links: [] });
          log.push(History.added(ups[ups.length - 1], 'Agent')); done++;
        } else if (c.op === 'update' && c.id && Store.get('tasks', c.id)) {
          const p = { id: String(c.id) };
          ['title', 'start', 'due', 'group'].forEach(k => { if (c[k] !== undefined && c[k] !== null && c[k] !== '') p[k] = c[k]; });
          if (status) { p.status = status; p.doneAt = status === 'done' ? today : ''; }
          if (c.priority != null) p.priority = clamp(c.priority);
          if (aid) p.projectId = aid;
          if (Object.keys(p).length > 1) { log.push.apply(log, History.diff(Store.get('tasks', c.id), p, 'Agent')); ups.push(p); done++; }
        }
      } catch (e) { Util.logError('applyChanges', e); }
    });
    History.log(log);
    if (ups.length) Store.bulkUpsert('tasks', ups);
    dels.forEach(id => Store.remove('tasks', id));
    if (note) { pl.applied = true; Store.upsert('agent_runs', { id: noteId, payload: pl, dismissed: true }); }
    return { done, total: (changes || []).length, tasks: Store.list('tasks', t => t.status !== 'archived'), projects: Store.list('projects').sort((a, b) => (a.order || 0) - (b.order || 0)) };
  },
  /** 최근 에이전트 기록. 다른 PC·탭에서 시작한 실행이 끝났는지 화면이 몇 초마다 물어본다 */
  agentRuns: () => Runs.recent(),
  dismissNote: ({ id }) => Store.upsert('agent_runs', { id, dismissed: true }),
  deleteNote: ({ id }) => Store.remove('agent_runs', id),
  appendChat: ({ messages }) => { (messages || []).forEach(m => Store.upsert('chats', { role: m.role, content: String(m.content || ''), mode: m.mode || '', noteId: m.noteId || '' })); return true; },
  clearChat: () => { Store.list('chats').map(c => c.id).forEach(id => Store.remove('chats', id)); return true; },
  clearNotes: () => { const ids = Store.list('agent_runs').map(n => n.id); ids.forEach(id => Store.remove('agent_runs', id)); return ids.length; },

  // ── 저장된 프롬프트 ──
  savePrompt: (p) => {
    const row = { name: String(p.name || '').trim(), scope: p.scope || 'area', mode: p.mode === 'changes' ? 'changes' : 'answer', body: String(p.body || '').trim() };
    if (!row.name || !row.body) throw new Error('이름과 내용이 필요함');
    if (p.id) row.id = p.id;
    return Store.upsert('prompts', row);
  },
  deletePrompt: ({ id }) => Store.remove('prompts', id),
  runPrompt: (p) => Agent.custom(p),
  chat: ({ message, history }) => Agent.chat(message, history || []),

  // ── 내가 추가한 상태 ──
  saveStatus: (p) => Statuses.save(p),
  deleteStatus: ({ id }) => Statuses.remove(id),

  // ── 구글 드라이브 파일·폴더 연결 ──
  driveResolve: ({ url }) => Links.resolve(url),

  // ── 설정 (사람마다 따로) ──
  settings: () => Settings.view(),
  saveLLM: (p) => Settings.saveLLM(p),
  clearLLM: (p) => Settings.clearLLM(p),
  deleteProvider: ({ id }) => Settings.deleteProvider(id),
  testLLM: () => LLM.test(),
  saveMail: (p) => Settings.saveMail(p),
  sendBriefingNow: () => Brief.send(),
  backupSheet: () => Store.backup(),
  /** 내 데이터가 든 다른 Cello DB 시트로 바꾸기 / 빈 시트로 새로 시작하기 */
  connectSheet: ({ url }) => Store.connect(url),
  newSheet: () => Store.startNew(),

  // ── 사용량 ──
  usage: () => Usage.today(),
  allowOverToday: () => Usage.allowOverToday()
};

// ===================== Store.gs =====================
/**
 * Store — Google Sheets 를 작은 문서 DB처럼 쓴다. 시트 하나 = 컬렉션 하나, 1행 = 헤더.
 * 시트가 원본이다. 사람이 시트를 직접 고쳐도 되고, 앱은 열 때마다 시트를 다시 읽는다.
 *  - 사람이 읽기 쉽게 시트에는 상태·우선순위·영역을 이름으로 적는다 (Codec 이 코드 ↔ 이름 변환)
 *  - 시트에 제목만 적은 새 줄은 다음에 읽을 때 id 를 붙여 받아들인다
 *  - 읽고 쓰는 일은 모두 Lock.run 안에서 한다 (요청이 겹쳐도 줄 위치가 어긋나지 않게)
 */

// 열 순서 = 시트에 보이는 순서. 사람이 보는 열을 앞에, 관리용 열(id·시각)은 뒤에 두고 숨긴다.
const SCHEMA = {
  tasks:      ['no', 'title', 'status', 'projectId', 'group', 'priority', 'start', 'due', 'notes', 'links', 'doneAt', 'capturedOn', 'order',
               'id', 'createdAt', 'updatedAt'],
  projects:   ['no', 'name', 'color', 'hidden', 'links', 'keywords', 'order', 'id', 'createdAt', 'updatedAt'],
  memos:      ['no', 'date', 'body', 'projectId', 'id', 'createdAt', 'updatedAt'],
  prompts:    ['no', 'name', 'scope', 'mode', 'body', 'id', 'createdAt', 'updatedAt'],
  statuses:   ['no', 'name', 'color', 'id', 'createdAt', 'updatedAt'],
  settings:   ['name', 'value', 'note', 'id', 'createdAt', 'updatedAt'],
  history:    ['no', 'at', 'task', 'change', 'from', 'to', 'by', 'taskId', 'id', 'createdAt', 'updatedAt'],
  // 보관한 영역: 영역 한 줄(kind = Area)과 그 영역의 할 일·메모가 한 줄씩. data 에 원래 줄이 통째로 들어 있다 (AreaArchive)
  archive:    ['no', 'area', 'kind', 'title', 'status', 'archivedOn', 'areaId', 'data', 'id', 'createdAt', 'updatedAt'],
  // state: running(실행 중) · failed(실패) · 빈칸(끝남). runKey: 같은 요청인지 알아보는 표시. startedAt: 시작 시각(ms)
  agent_runs: ['id', 'agent', 'title', 'body', 'sources', 'payload', 'model', 'dismissed', 'state', 'runKey', 'startedAt', 'createdAt', 'updatedAt'],
  chats:      ['id', 'role', 'content', 'mode', 'noteId', 'createdAt', 'updatedAt'],
  usage:      ['id', 'date', 'model', 'agent', 'inTokens', 'outTokens', 'costUsd', 'createdAt', 'updatedAt']
};

// 시트 1행에 보이는 열 이름. 없는 키는 키 그대로.
const LABELS = {
  tasks:    { no: 'No.', title: 'Title', status: 'Status', projectId: 'Area', group: 'Group', priority: 'Priority', start: 'Start', due: 'Due', notes: 'Notes', links: 'Files', doneAt: 'Done on', capturedOn: 'Added on', order: 'Order' },
  projects: { no: 'No.', name: 'Area', color: 'Color', hidden: 'Hidden', keywords: 'Keywords', links: 'Files', order: 'Order' },
  memos:    { no: 'No.', date: 'Date', body: 'Memo', projectId: 'Area' },
  prompts:  { no: 'No.', name: 'Name', scope: 'Scope', mode: 'Result', body: 'Instruction' },
  statuses: { no: 'No.', name: 'Status', color: 'Color' },
  settings: { name: 'Setting', value: 'Value', note: 'How to fill in' },
  history:  { no: 'No.', at: 'When', task: 'Task', change: 'Change', from: 'Before', to: 'After', by: 'By' },
  archive:  { no: 'No.', area: 'Area', kind: 'Kind', title: 'Title', status: 'Status', archivedOn: 'Archived on', data: 'Data' }
};

const STATUS_LABEL = { todo: 'Not started', doing: 'In progress', hold: 'On hold', done: 'Done', archived: 'Archived' };
const PRI_LABEL = { 1: '★', 2: '★★', 3: '★★★' };

// projects 탭이 비어 있을 때 들어가는 기본 영역. 비워두면 앱에서 '새 영역'으로 직접 만든다.
const SEED_PROJECTS = [];

/** 시트 칸 ↔ 앱 값 변환. 시트에는 이름(Not started · ★★ · 영역 이름), 앱에는 코드(todo · 2 · 영역 id). */
const Codec = (() => {
  let maps = null;
  const STATUS_REV = {};
  Object.keys(STATUS_LABEL).forEach(k => { STATUS_REV[STATUS_LABEL[k].toLowerCase()] = k; });
  STATUS_REV['needs review'] = STATUS_REV.review = 'doing';   // 없앤 상태 — 시트에 남아 있으면 In progress 로 읽는다

  function projects() {
    if (!maps) {
      const byId = {}, byName = {};
      Store.list('projects').forEach(p => { byId[p.id] = String(p.name); byName[String(p.name).trim()] = p.id; });
      maps = { byId, byName };
    }
    return maps;
  }
  const isArea = (name, key) => (name === 'tasks' || name === 'memos') && key === 'projectId';
  const isLinks = (name, key) => (name === 'tasks' || name === 'projects') && key === 'links';
  const parts = v => String(v == null ? '' : v).split(',').map(x => x.trim()).filter(Boolean);

  function enc(name, key, v) {
    if (key === 'no') return '=ROW()-1';   // 줄 번호는 시트가 스스로 센다 (정렬·삭제해도 1부터 이어짐)
    if (name === 'tasks' && key === 'status') return STATUS_LABEL[v === 'waiting' ? 'hold' : v] || Util.toCell(v);
    if (name === 'tasks' && key === 'priority') return PRI_LABEL[Math.min(3, Math.max(1, Number(v) || 1))];
    if (isArea(name, key)) { const m = projects().byId; return parts(v).map(x => m[x] || x).join(', '); }
    if (isLinks(name, key)) return Links.toCell(v);
    return Util.toCell(v);
  }

  function dec(name, key, v) {
    if (name === 'tasks' && key === 'status') { const s = String(v == null ? '' : v).trim(); return STATUS_REV[s.toLowerCase()] || s || 'todo'; }
    if (name === 'tasks' && key === 'priority') { const s = String(v == null ? '' : v).trim(); return Math.min(3, Math.max(1, (/^★+$/.test(s) ? s.length : Number(s)) || 1)); }
    if (isArea(name, key)) { const m = projects(); return parts(v).map(x => m.byId[x] ? x : (m.byName[x] || x)).join(','); }
    if (isLinks(name, key)) return Links.fromCell(v);
    return v;
  }

  return { enc, dec, reset() { maps = null; } };
})();

const Store = (() => {
  let ssCache = null, dirtyFormat = false;
  const cache = {};
  const MAIN = { tasks: 'title', memos: 'body', projects: 'name', statuses: 'name' };   // 이 칸만 적혀 있으면 새 줄로 받아들인다

  const label = (name, k) => (LABELS[name] || {})[k] || k;
  const headers = name => SCHEMA[name].map(k => label(name, k));
  const encodeRow = (name, row) => SCHEMA[name].map(k => Codec.enc(name, k, row[k]));

  // 시트는 접속한 사람마다 따로 (사용자 속성). 배포 설정 '실행 주체: 웹 앱에 액세스하는 사용자' 기준.
  function ss() {
    if (ssCache) return ssCache;
    const mine = PropertiesService.getUserProperties();
    // 이름을 바꾸기 전(Inkwell)에 쓰던 연결과 시트를 그대로 이어받는다 — 이 파일에서 옛 이름이 남은 곳은 이 이어받기뿐
    let id = mine.getProperty('CELLO_SHEET_ID') || mine.getProperty('INKWELL_SHEET_ID');
    // 기억해 둔 시트를 지웠으면(휴지통 포함) 그 시트는 잊는다 — 지운 시트에 계속 쓰거나, 열지 못해 앱이 멈추지 않게
    let lost = false;
    if (id && !usable(id)) { id = ''; lost = true; }
    if (!id) {
      // 속성이 비어 있으면(새 스크립트 프로젝트·새 계정 등) 내 드라이브에서 기존 Cello DB 를 먼저 찾는다
      const found = findMySheet();
      id = found || SpreadsheetApp.create('Cello DB').getId();
      if (lost) mine.setProperty('SHEET_LOST', found ? 'found' : 'new');   // 화면이 한 번 알려 준다 (Store.lostNotice)
    }
    if (mine.getProperty('CELLO_SHEET_ID') !== id) mine.setProperty('CELLO_SHEET_ID', id);
    ssCache = SpreadsheetApp.openById(id);
    try { if (ssCache.getName() === 'Inkwell DB') ssCache.rename('Cello DB'); } catch (e) {}
    return ssCache;
  }

  /** 다른 시트로 바꾼다: 그 시트를 내 시트로 기억하고, 빠진 탭·열을 채운다 */
  function use(id) {
    const mine = PropertiesService.getUserProperties();
    mine.setProperty('CELLO_SHEET_ID', id);
    mine.deleteProperty('SHEET_LOST');
    ssCache = null;
    forget();
    ensureAll();
    return { url: ss().getUrl(), name: ss().getName() };
  }

  /** 붙여넣은 주소의 시트를 내 Cello DB 로 연결한다. 할 일(tasks) 탭이 있는 시트만 받는다 — 엉뚱한 시트를 Cello 양식으로 바꿔 버리지 않게 */
  function connect(url) {
    const text = String(url || '').trim();
    const m = /\/d\/([\w-]+)/.exec(text) || /[?&]id=([\w-]+)/.exec(text) || /^([\w-]{20,})$/.exec(text);
    if (!m) throw new Error('시트 주소가 아님 — Cello DB 시트를 열고 주소창의 주소를 붙여넣기');
    let book;
    try { book = SpreadsheetApp.openById(m[1]); } catch (e) { throw new Error('열 수 없는 시트 — 지금 계정으로 편집할 수 있는 시트인지 확인'); }
    if (!usable(m[1])) throw new Error('휴지통에 있는 시트 — 드라이브 휴지통에서 먼저 복원');
    if (!book.getSheetByName('tasks')) throw new Error('Cello DB 시트가 아님 — tasks 탭이 없음');
    return use(m[1]);
  }

  /** 빈 Cello DB 를 새로 만들어 연결한다 (지금 시트는 드라이브에 그대로 남는다) */
  function startNew() { return use(SpreadsheetApp.create('Cello DB').getId()); }

  /** 기억해 둔 시트가 사라졌을 때 한 번만: 'found'(내 드라이브의 다른 Cello DB 로 이어 감) · 'new'(빈 시트로 시작) · '' */
  function lostNotice() {
    const mine = PropertiesService.getUserProperties(), v = mine.getProperty('SHEET_LOST') || '';
    if (v) mine.deleteProperty('SHEET_LOST');
    return v === 'found' || v === 'new' ? v : '';
  }

  /** 열 수 있고 휴지통에 있지 않은 시트인가 */
  function usable(id) {
    try { SpreadsheetApp.openById(id); } catch (e) { return false; }
    try { return !DriveApp.getFileById(id).isTrashed(); } catch (e) { return true; }   // 드라이브 확인이 안 되면 열리는 시트를 믿는다
  }

  /**
   * 내가 소유한 'Cello DB' 시트 중 데이터가 가장 많은 것 (영역 수 우선, 그다음 할 일 수).
   * 같은 이름이 여러 개면 이 기준으로 하나를 고른다. 휴지통에 있는 것, 남이 공유한 것, 백업 사본(이름이 다름)은 후보가 아니다.
   */
  function findMySheet() {
    try {
      const it = DriveApp.searchFiles("(title = 'Cello DB' or title = 'Inkwell DB') and mimeType = 'application/vnd.google-apps.spreadsheet' and trashed = false and 'me' in owners");
      let best = null, bestScore = -1;
      while (it.hasNext()) {
        const f = it.next();
        try {
          const s = SpreadsheetApp.openById(f.getId());
          const t = s.getSheetByName('tasks'), p = s.getSheetByName('projects');
          if (!t) continue;
          const score = (p ? Math.max(0, p.getLastRow() - 1) : 0) * 1000 + Math.max(0, t.getLastRow() - 1);
          if (score > bestScore) { best = f.getId(); bestScore = score; }
        } catch (e) {}
      }
      return best;
    } catch (e) { Util.logError('findMySheet', e); return null; }
  }

  function sheet(name) {
    if (!SCHEMA[name]) throw new Error('Unknown sheet: ' + name);
    let sh = ss().getSheetByName(name);
    const head = headers(name);
    if (!sh) {
      sh = ss().insertSheet(name);
      sh.getRange(1, 1, 1, head.length).setValues([head]);
      sh.setFrozenRows(1);
      dirtyFormat = true;
    } else {
      // 열 구성이 바뀌었으면 맞춘다 (기존 데이터는 열 이름으로 옮기고, 없어진 열은 버림)
      const cur = sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getValues()[0].map(String);
      if (cur.join('|') !== head.join('|')) { migrate(name, sh, cur); dirtyFormat = true; }
    }
    return sh;
  }

  /**
   * 시트의 칸 수를 쓰려는 범위에 맞게 늘린다. 탭마다 남는 열을 잘라 두기 때문에(Format.tab),
   * 열이 늘어난 새 버전이 예전 시트에 그대로 쓰면 '범위가 시트 크기를 벗어남' 오류가 난다.
   */
  function fit(sh, rows, cols) {
    const haveCols = sh.getMaxColumns(), haveRows = sh.getMaxRows();
    if (cols > haveCols) sh.insertColumnsAfter(haveCols, cols - haveCols);
    if (rows > haveRows) sh.insertRowsAfter(haveRows, rows - haveRows);
  }

  function migrate(name, sh, cur) {
    const keys = SCHEMA[name], rev = {};
    keys.forEach(k => { rev[label(name, k)] = k; });
    const curKeys = cur.map(h => keys.indexOf(h) >= 0 ? h : (rev[h] || h));
    const last = sh.getLastRow();
    const old = last > 1 ? sh.getRange(2, 1, last - 1, cur.length).getValues() : [];
    const rows = old.filter(r => r.some(c => c !== '')).map(r => keys.map(k => {
      const i = curKeys.indexOf(k);
      return Codec.enc(name, k, Codec.dec(name, k, i >= 0 ? Util.fromCell(r[i]) : ''));
    }));
    const f = sh.getFilter(); if (f) f.remove();
    fit(sh, rows.length + 1, keys.length);
    sh.clear();
    sh.getRange(1, 1, 1, keys.length).setValues([headers(name)]);
    if (rows.length) sh.getRange(2, 1, rows.length, keys.length).setValues(rows);
    sh.setFrozenRows(1);
  }

  function ensureAll() {
    Object.keys(SCHEMA).forEach(sheet);
    const d = ss().getSheetByName('Sheet1') || ss().getSheetByName('시트1');
    if (d && ss().getSheets().length > 1) ss().deleteSheet(d);
    if (!list('projects').length) bulkUpsert('projects', SEED_PROJECTS);
    // 예전 smokeTest 가 남긴 테스트 행 정리
    list('tasks', t => t.title === '스모크 테스트 할 일').forEach(t => remove('tasks', t.id));
    Format.ensure(ss(), dirtyFormat);
    dirtyFormat = false;
  }

  function readAll(name) {
    if (cache[name]) return cache[name];
    const sh = sheet(name), last = sh.getLastRow(), keys = SCHEMA[name];
    const all = last < 2 ? [] : sh.getRange(2, 1, last - 1, keys.length).getValues().map((row, i) => {
      if (row.every(c => c === '')) return null;
      const o = { _row: i + 2 };
      keys.forEach((k, j) => { o[k] = Codec.dec(name, k, Util.fromCell(row[j])); if ((k === 'id' || /Id$/.test(k)) && typeof o[k] === 'number') o[k] = String(o[k]); });
      return o;
    }).filter(Boolean);
    adopt(name, sh, all);
    cache[name] = all.filter(o => o.id);
    return cache[name];
  }

  /** 사람이 시트에 직접 적은 줄을 받아들인다: id 없는 새 줄에 id·기본값을 채우고, 완료일을 상태에 맞춘다 */
  function adopt(name, sh, all) {
    const main = MAIN[name];
    if (!main) return;
    const now = Util.now(), today = Util.today(), dirty = [];
    let order = name === 'projects' ? all.reduce((m, o) => Math.max(m, Number(o.order) || 0), 0) : 0;
    all.forEach(o => {
      let touched = false;
      if (!o.id && String(o[main] == null ? '' : o[main]).trim()) {
        o.id = Util.id(); o.createdAt = now; o.updatedAt = now;
        if (name === 'tasks' && !o.capturedOn) o.capturedOn = today;
        if (name === 'memos' && !o.date) o.date = today;
        if (name === 'projects') { if (!o.color) o.color = 'blue'; if (!o.order) o.order = ++order; }
        if (name === 'statuses' && !o.color) o.color = 'gray';
        touched = true;
      }
      if (name === 'tasks' && o.id && o.status === 'done' && !o.doneAt) { o.doneAt = today; touched = true; }
      if (name === 'tasks' && o.id && o.status !== 'done' && o.doneAt) { o.doneAt = ''; touched = true; }
      if (touched) dirty.push(o);
    });
    dirty.forEach(o => sh.getRange(o._row, 1, 1, SCHEMA[name].length).setValues([encodeRow(name, o)]));
    if (dirty.length && name === 'projects') Codec.reset();
  }

  const strip = o => { const c = Object.assign({}, o); delete c._row; return c; };
  function list(name, filter) { const rows = readAll(name).map(strip); return filter ? rows.filter(filter) : rows; }
  function get(name, id) { id = String(id); const r = readAll(name).find(r => String(r.id) === id); return r ? strip(r) : null; }

  function upsert(name, row) {
    const sh = sheet(name), now = Util.now();
    const rows = readAll(name);
    if (row.id != null) row.id = String(row.id);
    const existing = row.id ? rows.find(r => String(r.id) === row.id) : null;
    const merged = Object.assign({}, existing || { id: row.id || Util.id(), createdAt: now }, row, { updatedAt: now });
    if (name === 'projects') Codec.reset();
    const values = encodeRow(name, merged);
    if (existing) { sh.getRange(existing._row, 1, 1, values.length).setValues([values]); Object.assign(existing, merged); }
    else { sh.appendRow(values); merged._row = sh.getLastRow(); rows.push(merged); }
    if (name === 'projects') Codec.reset();
    return strip(merged);
  }

  /**
   * 여러 행을 시트 쓰기 한 번으로 반영한다. row.id 가 이미 있으면 갱신, 없으면 추가.
   * cmp 를 주면 그 기준으로 줄을 다시 늘어놓는다 (같은 값끼리는 원래 순서 유지).
   * items 가 비어 있어도 시트 전체를 다시 쓴다 — 이름으로 적는 칸(영역)을 새 이름으로 고칠 때 쓴다.
   */
  function bulkUpsert(name, items, cmp) {
    const sh = sheet(name), now = Util.now();
    const rows = readAll(name).slice();
    const byId = {}; rows.forEach(r => { byId[String(r.id)] = r; });
    (items || []).forEach(it => {
      if (it.id != null) it.id = String(it.id);
      const ex = it.id && byId[it.id];
      if (ex) Object.assign(ex, it, { updatedAt: now });
      else { const n = Object.assign({ id: it.id || Util.id(), createdAt: now, updatedAt: now }, it); rows.push(n); byId[n.id] = n; }
    });
    if (cmp) rows.sort(cmp);
    if (name === 'projects') Codec.reset();
    writeAll(name, sh, rows);
    return rows.length;
  }

  /** 시트의 데이터 줄을 rows 로 바꾼다. 새 값을 먼저 쓰고 남는 줄만 지운다 — 쓰는 도중에 멈춰도 데이터가 통째로 비지 않게 */
  function writeAll(name, sh, rows) {
    const width = SCHEMA[name].length, before = Math.max(0, sh.getLastRow() - 1);
    fit(sh, rows.length + 1, width);
    if (rows.length) sh.getRange(2, 1, rows.length, width).setValues(rows.map(r => encodeRow(name, r)));
    if (before > rows.length) sh.getRange(rows.length + 2, 1, before - rows.length, width).clearContent();
    delete cache[name];   // 줄 위치가 바뀌었으니 다음에 다시 읽는다
  }

  function remove(name, id) {
    id = String(id);
    const r = readAll(name).find(r => String(r.id) === id);
    if (r) { sheet(name).deleteRow(r._row); delete cache[name]; if (name === 'projects') Codec.reset(); }
    return !!r;
  }

  /** 여러 줄을 한 번에 지운다: 남길 줄만 다시 쓰고 남는 줄을 비운다 (한 줄씩 지우면 줄 번호가 밀린다) */
  function removeMany(name, ids) {
    const drop = new Set((ids || []).map(String)), rows = readAll(name);
    const keep = rows.filter(r => !drop.has(String(r.id)));
    if (keep.length === rows.length) return 0;
    writeAll(name, sheet(name), keep);
    if (name === 'projects') Codec.reset();
    return rows.length - keep.length;
  }

  /** 지금 시트를 통째로 내 드라이브에 복사해 둔다 (중간 저장). 이름이 달라서 앱이 원본으로 착각하지 않는다 */
  function backup() {
    const name = 'Cello DB backup ' + Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm');
    const copy = DriveApp.getFileById(ss().getId()).makeCopy(name);
    return { name, url: copy.getUrl() };
  }

  /** 기존 줄은 건드리지 않고 맨 아래에 여러 줄을 한 번에 덧붙인다 (변경 이력용) */
  function append(name, items) {
    if (!items.length) return 0;
    const sh = sheet(name), now = Util.now();
    const rows = items.map(it => Object.assign({ id: Util.id(), createdAt: now, updatedAt: now }, it));
    fit(sh, sh.getLastRow() + rows.length, SCHEMA[name].length);
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, SCHEMA[name].length).setValues(rows.map(r => encodeRow(name, r)));
    delete cache[name];
    return rows.length;
  }

  /** 읽어 둔 내용을 모두 잊는다. 잠금을 새로 잡을 때마다 불러서 항상 시트의 지금 모습에서 시작한다 */
  function forget() {
    Object.keys(cache).forEach(k => { delete cache[k]; });
    Codec.reset();
  }

  return { ensureAll, list, get, upsert, bulkUpsert, append, remove, removeMany, backup, forget, connect, startNew, lostNotice,
    /** 끌어서 정한 순서대로 (순서가 없는 줄은 맨 아래) */
    byOrder: (a, b) => (Number(a.order) || 1e9) - (Number(b.order) || 1e9),
    restyle: name => Format.tab(ss(), sheet(name), name), url: () => ss().getUrl(),
    downloadUrl: () => 'https://docs.google.com/spreadsheets/d/' + ss().getId() + '/export?format=xlsx',
    reformat: () => Format.ensure(ss(), true) };
})();

// ===================== Format.gs =====================
/**
 * Format — 시트를 사람이 읽고 고치기 좋게 꾸민다 (열 너비, 목록 선택, 색, 숨김 열·탭, Guide 탭).
 * 계정·시트마다 한 번만 돌고, 열 구성이 바뀌면 다시 돈다. 데이터는 건드리지 않는다.
 * 모양이 흐트러졌으면 편집기에서 formatSheet 를 실행.
 */

const FORMAT_V = '12';

const Format = {
  WIDTHS: { title: 360, status: 125, projectId: 140, group: 180, priority: 85, start: 105, due: 105, notes: 340, doneAt: 105, capturedOn: 105, hidden: 80, at: 150, task: 320, change: 110, from: 240, to: 240, by: 80,
    no: 52, links: 300, value: 160, note: 420, name: 200, color: 95, keywords: 340, order: 70, date: 105, body: 520, scope: 110, mode: 110, area: 160, kind: 80, archivedOn: 110 },
  HIDDEN: ['id', 'createdAt', 'updatedAt', 'order', 'taskId', 'keywords', 'areaId', 'data'],
  WRAP: ['title', 'notes', 'body', 'keywords', 'links', 'task', 'from', 'to'],
  DATES: ['start', 'due', 'doneAt', 'capturedOn', 'date', 'archivedOn'],
  LEFT: ['title', 'body', 'task'],
  CENTER: ['status', 'priority', 'start', 'due', 'doneAt', 'capturedOn', 'date', 'color', 'order', 'scope', 'mode'],
  TABS: { tasks: '#191919', projects: '#22579d', memos: '#84620c', prompts: '#5f3f99', statuses: '#7a5232', settings: '#2c6a43', history: '#93928f', archive: '#5e5d5a' },   // 보이는 탭과 순서
  SYSTEM: ['agent_runs', 'chats', 'usage'],                                                // 앱만 쓰는 탭 — 숨김
  CHIP: { 'Not started': ['#efefed', '#5e5d5a'], 'In progress': ['#e1ecfa', '#22579d'],
    'On hold': ['#f3ebe4', '#7a5232'], 'Done': ['#e3f0e6', '#2c6a43'], 'Archived': ['#f7f7f5', '#93928f'] },
  TINT: { gray: ['#efefed', '#5e5d5a'], brown: ['#f3ebe4', '#7a5232'], orange: ['#fbeadb', '#a24f12'], yellow: ['#f9f0d4', '#84620c'], green: ['#e3f0e6', '#2c6a43'],
    blue: ['#e1ecfa', '#22579d'], purple: ['#ece5f7', '#5f3f99'], pink: ['#f8e4ee', '#9a305f'], red: ['#fbe4e2', '#a8312a'] },
  COLORS: ['blue', 'green', 'yellow', 'orange', 'red', 'purple', 'pink', 'brown', 'gray'],

  ensure(ss, force) {
    const mine = PropertiesService.getUserProperties(), key = 'FORMAT_' + ss.getId();
    if (!force && mine.getProperty(key) === FORMAT_V) return;
    try { Format.apply(ss); mine.setProperty(key, FORMAT_V); } catch (e) { Util.logError('Format.apply', e); }
  },

  apply(ss) {
    Object.keys(SCHEMA).forEach(name => { const sh = ss.getSheetByName(name); if (sh) Format.tab(ss, sh, name); });
    Format.guide(ss);
    Object.keys(Format.TABS).concat(['Guide']).forEach((name, i) => {
      try { const sh = ss.getSheetByName(name); if (sh) { ss.setActiveSheet(sh); ss.moveActiveSheet(i + 1); } } catch (e) {}
    });
    try { ss.setActiveSheet(ss.getSheetByName('tasks')); } catch (e) {}
  },

  tab(ss, sh, name) {
    const keys = SCHEMA[name], n = keys.length;
    if (sh.getMaxRows() < 2) sh.insertRowsAfter(1, 100);
    if (sh.getMaxColumns() > n) sh.deleteColumns(n + 1, sh.getMaxColumns() - n);
    const maxR = sh.getMaxRows();
    const col = k => keys.indexOf(k) + 1;
    const has = k => keys.indexOf(k) >= 0;
    const body = k => sh.getRange(2, col(k), maxR - 1, 1);
    const L = k => String.fromCharCode(64 + col(k));

    // 초기화
    sh.showColumns(1, n);
    const f = sh.getFilter(); if (f) f.remove();
    sh.clearConditionalFormatRules();
    const all = sh.getRange(1, 1, maxR, n);
    all.clearDataValidations();
    all.setBackground(null).setFontColor('#191919').setFontWeight('normal').setFontLine('none').setFontSize(10)
      .setVerticalAlignment('middle').setHorizontalAlignment('center').setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);

    // 헤더
    sh.getRange(1, 1, 1, n).setBackground('#191919').setFontColor('#ffffff').setFontWeight('bold');
    sh.setRowHeight(1, 32);
    sh.setFrozenRows(1);

    // 열
    keys.forEach((k, i) => { if (Format.WIDTHS[k]) sh.setColumnWidth(i + 1, Format.WIDTHS[k]); });
    Format.WRAP.filter(has).forEach(k => body(k).setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP));
    Format.DATES.filter(has).forEach(k => body(k).setNumberFormat('yyyy/mm/dd'));
    if (has('at')) body('at').setNumberFormat('yyyy/mm/dd hh:mm');
    Format.LEFT.filter(has).forEach(k => body(k).setHorizontalAlignment('left'));   // 헤더와 나머지 칸은 모두 가운데

    // 목록 선택 (틀린 값도 막지는 않고 경고만 — 예전 값이 남아 있어도 저장이 깨지지 않게)
    const pick = list => SpreadsheetApp.newDataValidation().requireValueInList(list, true).setAllowInvalid(true).build();
    const dateRule = SpreadsheetApp.newDataValidation().requireDate().setAllowInvalid(true).build();
    const cf = () => SpreadsheetApp.newConditionalFormatRule();
    const rules = [];
    if (name === 'tasks' || name === 'memos') {
      const p = ss.getSheetByName('projects');
      if (p) body('projectId').setDataValidation(SpreadsheetApp.newDataValidation()
        .requireValueInRange(p.getRange(2, SCHEMA.projects.indexOf('name') + 1, Math.max(1, p.getMaxRows() - 1), 1), true).setAllowInvalid(true).build());
    }
    if (name === 'projects' || name === 'statuses') body('color').setDataValidation(pick(Format.COLORS));
    if (name === 'tasks') {
      sh.setFrozenColumns(2);
      // 기본 상태 + statuses 탭에 추가한 내 상태
      const custom = Store.list('statuses').filter(s => String(s.name || '').trim());
      const base = Object.keys(STATUS_LABEL).map(k => STATUS_LABEL[k]);
      body('status').setDataValidation(pick(base.slice(0, 4).concat(custom.map(s => String(s.name)), base.slice(4))));
      custom.forEach(s => { const c = Format.TINT[s.color] || Format.TINT.gray; rules.push(cf().whenTextEqualTo(String(s.name)).setBackground(c[0]).setFontColor(c[1]).setRanges([body('status')]).build()); });
      body('priority').setDataValidation(pick([PRI_LABEL[1], PRI_LABEL[2], PRI_LABEL[3]]));
      body('start').setDataValidation(dateRule);
      body('due').setDataValidation(dateRule);
      const S = '$' + L('status') + '2', D = '$' + L('due') + '2';
      Object.keys(Format.CHIP).forEach(t => rules.push(cf().whenTextEqualTo(t).setBackground(Format.CHIP[t][0]).setFontColor(Format.CHIP[t][1]).setRanges([body('status')]).build()));
      rules.push(cf().whenTextEqualTo(PRI_LABEL[3]).setFontColor('#a8312a').setRanges([body('priority')]).build());
      rules.push(cf().whenTextEqualTo(PRI_LABEL[2]).setFontColor('#84620c').setRanges([body('priority')]).build());
      rules.push(cf().whenTextEqualTo(PRI_LABEL[1]).setFontColor('#93928f').setRanges([body('priority')]).build());
      rules.push(cf().whenFormulaSatisfied('=AND(' + D + '<>"",' + D + '<TODAY(),' + S + '<>"Done",' + S + '<>"On hold",' + S + '<>"Archived")').setFontColor('#c4382b').setBold(true).setRanges([body('due')]).build());
      rules.push(cf().whenFormulaSatisfied('=' + S + '="Done"').setStrikethrough(true).setFontColor('#93928f').setRanges([body('title')]).build());
      rules.push(cf().whenFormulaSatisfied('=OR(' + S + '="Done",' + S + '="Archived")').setFontColor('#93928f').setRanges([sh.getRange(2, 1, maxR - 1, n)]).build());
    }
    if (rules.length) sh.setConditionalFormatRules(rules);

    // 관리용 열 숨김, 필터, 탭
    Format.HIDDEN.filter(has).forEach(k => { if (Format.SYSTEM.indexOf(name) < 0) sh.hideColumns(col(k)); });
    sh.getRange(1, 1, maxR, n).createFilter();
    if (Format.TABS[name]) { sh.setTabColor(Format.TABS[name]); sh.showSheet(); }
    else { sh.setTabColor('#c4c4c1'); sh.hideSheet(); }
  },

  guide(ss) {
    let g = ss.getSheetByName('Guide');
    if (!g) g = ss.insertSheet('Guide');
    g.clear();
    const rows = [
      ['Cello DB', ''],
      ['이 시트가 Cello 의 원본 데이터입니다. 여기서 고친 내용은 Cello 를 열거나 새로고침하면 바로 보입니다.', ''],
      ['', ''],
      ['탭', ''],
      ['tasks', '할 일. 한 줄이 할 일 하나입니다.'],
      ['projects', '영역(Area) 목록과 색. Hidden 칸에 Yes 를 적으면 그 영역을 숨깁니다. 끝난 영역을 치워 두려면 앱에서 보관(Archive)하세요.'],
      ['memos', '메모.'],
      ['prompts', '에이전트에 저장해 둔 지시문.'],
      ['statuses', '내가 추가한 상태(Status)와 색. 기본 상태 다섯 개는 여기에 없어도 항상 있습니다.'],
      ['settings', '하루 브리핑 메일 설정. Value 칸만 고칩니다.'],
      ['history', '변경 이력. Cello 앱에서 할 일을 추가·수정·삭제할 때마다 자동으로 한 줄씩 쌓입니다 (읽기용).'],
      ['archive', '보관한 영역과 그 할 일·메모. Cello 앱의 Areas 에서 되살리거나 지웁니다 (읽기용).'],
      ['', ''],
      ['고치는 법', ''],
      ['새 할 일', 'tasks 탭 맨 아래 빈 줄에 Title 만 적으면 됩니다. 나머지는 비워도 됩니다.'],
      ['Status · Priority · Area', '칸을 눌러 목록에서 고릅니다.'],
      ['Start · Due', '날짜를 적습니다 (예: 2026/11/20). 칸을 두 번 누르면 달력이 뜹니다.'],
      ['Files', '연결한 드라이브 파일·폴더. 한 줄에 하나씩 "이름 — 주소" 로 적고, 주소만 붙여넣어도 됩니다.'],
      ['지우기', '줄을 통째로 삭제합니다 (줄 번호 우클릭 → 행 삭제).'],
      ['정렬 · 필터', '1행의 필터 버튼을 쓰면 됩니다. 줄 순서는 바꿔도 괜찮습니다.'],
      ['', ''],
      ['주의', ''],
      ['영역 이름 바꾸기', 'Cello 앱에서 바꾸세요. projects 탭에서 이름을 바꾸면 그 영역의 할 일이 Unsorted 로 보입니다.'],
      ['숨겨진 열 · 탭', 'id · createdAt · updatedAt 열과 agent_runs · chats · usage 탭은 앱이 쓰는 것이라 고치지 않습니다.'],
      ['No.', '줄 번호는 자동입니다. 고치지 않아도 됩니다.'],
      ['1행(열 이름)', '바꾸지 않습니다. 바꾸면 그 열의 내용이 사라질 수 있습니다.']
    ];
    g.getRange(1, 1, rows.length, 2).setValues(rows).setVerticalAlignment('middle').setFontColor('#191919').setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
    g.setColumnWidth(1, 210); g.setColumnWidth(2, 640);
    g.getRange(1, 1).setFontSize(20).setFontWeight('bold');
    g.getRange(2, 1, 1, 2).merge().setFontColor('#5e5d5a');
    [4, 14, 22].forEach(r => g.getRange(r, 1).setFontWeight('bold').setFontSize(12));
    [5, 6, 7, 8, 9, 10, 11, 12, 15, 16, 17, 18, 19, 20, 23, 24, 25, 26].forEach(r => g.getRange(r, 1).setFontColor('#5e5d5a'));
    g.setHiddenGridlines(true);
    g.setTabColor('#93928f');
  }
};

/** 숨긴 영역(Hidden = Yes): 화면·브리핑·에이전트에서 그 영역의 할 일을 빼고 본다. 데이터는 그대로 남는다. */
const Areas = {
  isHidden: p => /^(yes|y|true|1)$/i.test(String((p && p.hidden) === true ? 'yes' : (p && p.hidden) || '')),
  /** 숨기지 않은 영역에 하나라도 속하거나, 영역이 없는 할 일만 통과시키는 필터 */
  visible() {
    const hid = new Set(Store.list('projects', Areas.isHidden).map(p => String(p.id)));
    return t => { const ids = String(t.projectId || '').split(',').map(x => x.trim()).filter(Boolean); return !ids.length || ids.some(id => !hid.has(id)); };
  }
};

/**
 * 영역 보관 — 끝난 영역을 그 할 일·메모와 함께 archive 탭으로 옮겨 둔다. 숨기기(Hidden)와 다른 점:
 *  - 숨기기: 줄은 projects·tasks 탭에 그대로 있고 화면·브리핑에서만 뺀다
 *  - 보관: 줄을 archive 탭으로 옮긴다. 요청마다 읽는 tasks 탭이 가벼워지고, 앱에는 Areas 의 "Archived areas" 에만 보인다
 * archive 탭에는 영역 한 줄(Kind = Area)과 그 영역의 할 일·메모가 한 줄씩 들어간다. 사람이 읽는 칸(Area · Kind · Title · Status)과
 * 원래 줄을 통째로 담은 Data 칸(숨김)이 있어서, 되살리면 id·날짜·그룹·파일 연결까지 그대로 돌아온다.
 * 옮기는 것은 이 영역에만 속한 할 일·메모다. 다른 영역에도 함께 속한 것은 그대로 두고 이 영역 표시만 뗀다 (되살릴 때 다시 붙인다).
 */
const AreaArchive = {
  MAX_CELL: 45000,   // 시트 한 칸에는 5만 자까지 들어간다 — 그보다 긴 줄은 옮기다 잘리지 않게 보관을 멈춘다
  MISSING: '보관한 영역을 찾을 수 없음 — 새로고침 후 다시 시도',

  ids: r => String((r && r.projectId) || '').split(',').map(x => x.trim()).filter(Boolean),
  data: r => (r && r.data && typeof r.data === 'object' ? r.data : {}),
  rows: id => Store.list('archive', r => String(r.areaId) === String(id)),

  /** 화면에 보내는 보관한 영역 목록: [{ id, name, color, archivedOn, tasks, done, memos }]. 읽지 못해도 앱은 열려야 하므로 빈 목록 */
  list() {
    try {
      const rows = Store.list('archive');
      const count = (id, kind, done) => rows.filter(r => String(r.areaId) === id && r.kind === kind && (!done || AreaArchive.data(r).status === 'done')).length;
      return rows.filter(r => r.kind === 'Area').map(a => {
        const id = String(a.areaId), was = AreaArchive.data(a).row || {};
        return { id, name: String(a.area), color: was.color || 'gray', archivedOn: a.archivedOn || '', tasks: count(id, 'Task'), done: count(id, 'Task', true), memos: count(id, 'Memo') };
      });
    } catch (e) { Util.logError('AreaArchive.list', e); return []; }
  },

  archive(id) {
    id = String(id);
    const area = Store.get('projects', id);
    if (!area) throw new Error('영역을 찾을 수 없음 — 새로고침 후 다시 시도');
    const name = String(area.name), today = Util.today();
    const only = r => { const ids = AreaArchive.ids(r); return ids.length === 1 && ids[0] === id; };
    const also = r => { const ids = AreaArchive.ids(r); return ids.length > 1 && ids.indexOf(id) >= 0; };
    const tasks = Store.list('tasks', only), memos = Store.list('memos', only);
    const shared = { tasks: Store.list('tasks', also), memos: Store.list('memos', also) };
    const line = (kind, title, status, data) => ({ area: name, kind, title: String(title || '').slice(0, 300), status, archivedOn: today, areaId: id, data });
    const lines = [line('Area', name, '', { row: area, shared: { tasks: shared.tasks.map(t => t.id), memos: shared.memos.map(m => m.id) } })]
      .concat(tasks.map(t => line('Task', t.title, STATUS_LABEL[t.status] || t.status, t)))
      .concat(memos.map(m => line('Memo', String(m.body || '').split('\n')[0], '', m)));
    const long = lines.filter(l => JSON.stringify(l.data).length > AreaArchive.MAX_CELL)[0];
    if (long) throw new Error('내용이 너무 길어 보관할 수 없는 줄이 있음 — 노트를 줄인 뒤 다시 시도: ' + long.title.slice(0, 40));

    // 먼저 archive 탭에 적고, 그 뒤에 원래 자리에서 지운다 — 도중에 멈춰도 잃는 것이 없게
    Store.append('archive', lines);
    const strip = r => ({ id: r.id, projectId: AreaArchive.ids(r).filter(x => x !== id).join(',') });
    if (shared.tasks.length) Store.bulkUpsert('tasks', shared.tasks.map(strip));
    if (shared.memos.length) Store.bulkUpsert('memos', shared.memos.map(strip));
    if (tasks.length) Store.removeMany('tasks', tasks.map(t => t.id));
    if (memos.length) Store.removeMany('memos', memos.map(m => m.id));
    Store.remove('projects', id);
    History.log([History.row({ title: name, id: '' }, 'Area archived', '', 'Tasks ' + tasks.length + ' · Memos ' + memos.length, 'Me')]);
    return { id, name, tasks: tasks.length, memos: memos.length };
  },

  restore(id) {
    id = String(id);
    const rows = AreaArchive.rows(id), head = rows.filter(r => r.kind === 'Area')[0];
    if (!head) throw new Error(AreaArchive.MISSING);
    const saved = AreaArchive.data(head), area = saved.row || { name: head.area, color: 'blue' }, shared = saved.shared || {};
    // 그사이 같은 이름의 영역이 새로 생겼으면 이름 뒤에 표시를 붙인다 (시트에는 영역을 이름으로 적으므로 이름이 겹치면 안 된다)
    const all = Store.list('projects'), taken = n => all.some(p => String(p.name).trim() === n);
    let name = String(area.name || head.area).trim();
    for (let i = 1; taken(name); i++) name = String(area.name || head.area).trim() + ' (restored' + (i > 1 ? ' ' + i : '') + ')';
    const order = all.reduce((m, p) => Math.max(m, Number(p.order) || 0), 0) + 1;
    Store.upsert('projects', Object.assign({}, area, { id, name, order, hidden: '' }));   // 되살린 영역은 보이는 영역으로, 맨 뒤에

    // 옮겨 둔 줄을 같은 id 로 다시 넣고, 표시만 뗐던 줄에는 이 영역을 다시 붙인다 (그사이 지워진 줄은 건너뛴다)
    const back = (tab, kind, sharedIds) => {
      const items = rows.filter(r => r.kind === kind).map(AreaArchive.data).filter(d => d.id);
      (sharedIds || []).map(x => Store.get(tab, x)).filter(Boolean).forEach(r => {
        items.push({ id: r.id, projectId: AreaArchive.ids(r).filter(x => x !== id).concat([id]).join(',') });
      });
      if (items.length) Store.bulkUpsert(tab, items);
      return items.length;
    };
    const tasks = back('tasks', 'Task', shared.tasks), memos = back('memos', 'Memo', shared.memos);
    Store.removeMany('archive', rows.map(r => r.id));
    History.log([History.row({ title: name, id: '' }, 'Area restored', '', 'Tasks ' + tasks + ' · Memos ' + memos, 'Me')]);
    return { id, name, tasks, memos };
  },

  /** 보관한 영역을 archive 탭에서 아주 지운다 (되살릴 수 없다) */
  remove(id) {
    const rows = AreaArchive.rows(id);
    if (!rows.length) throw new Error(AreaArchive.MISSING);
    const head = rows.filter(r => r.kind === 'Area')[0];
    Store.removeMany('archive', rows.map(r => r.id));
    History.log([History.row({ title: String((head || rows[0]).area), id: '' }, 'Archived area deleted', '', '', 'Me')]);
    return rows.length;
  }
};

/**
 * 변경 이력 — 앱에서 할 일을 추가·수정·삭제할 때마다 history 탭 맨 아래에 한 줄씩 남긴다.
 * 누가(Me / Agent) 무엇을 무엇에서 무엇으로 바꿨는지. 이력 기록이 실패해도 저장은 막지 않는다.
 */
const History = {
  FIELDS: ['title', 'status', 'projectId', 'group', 'priority', 'start', 'due', 'notes', 'links'],
  show(k, v) {
    if (v === undefined || v === null || v === '') return '';
    if (k === 'links') return (v || []).length ? (v || []).map(l => l.name || l.url).join(', ') : '';
    if (k === 'start' || k === 'due') return String(v).replace(/-/g, '/');
    return String(Codec.enc('tasks', k, v)).slice(0, 500);
  },
  row(t, change, from, to, by) { return { at: Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy/MM/dd HH:mm'), task: String(t.title || ''), change, from, to, by, taskId: String(t.id || '') }; },
  added(t, by) { return History.row(t, 'Added', '', '', by); },
  deleted(t, by) { return History.row(t, 'Deleted', '', '', by); },
  diff(before, patch, by) {
    if (!before) return [];
    return History.FIELDS.filter(k => k in patch).map(k => {
      const a = History.show(k, before[k]), b = History.show(k, patch[k]);
      return a === b ? null : History.row(before, LABELS.tasks[k], a, b, by);
    }).filter(Boolean);
  },
  log(rows) { try { rows = (rows || []).filter(Boolean); if (rows.length) Store.append('history', rows); } catch (e) { Util.logError('History.log', e); } }
};

/** 한 번만: 없앤 상태 "Needs review" 가 시트에 남아 있으면 In progress 로 다시 적는다 (읽을 때 이미 그렇게 읽힌다) */
function dropReviewStatus() {
  const mine = PropertiesService.getUserProperties();
  if (mine.getProperty('NO_REVIEW') === '1') return;
  Store.list('tasks'); Store.bulkUpsert('tasks', []);
  mine.setProperty('NO_REVIEW', '1');
}

/** 편집기에서 실행: 내 Cello DB 시트 모양을 다시 맞춘다 (데이터는 그대로) */
function formatSheet() {
  return Lock.run(() => {
    Store.ensureAll();
    Store.reformat();
    return Store.url();
  });
}

const Util = {
  /**
   * 화면·시트·로그로 나가는 글에서 API 키를 가린다.
   * 저장된 키(내 키 전부와 공용 키)는 모양과 상관없이 그 값 그대로 찾아 지우고, 흔한 키 모양과 인증 헤더도 한 번 더 가린다.
   */
  safe: s => {
    let out = String(s);
    Util.secrets().forEach(k => { out = out.split(k).join('…'); });
    return out.replace(/([?&](?:key|api_key|access_token)=)[^&\s]+/gi, '$1…').replace(/(Bearer\s+)[\w.\-]+/gi, '$1…')
      .replace(/(x-(?:goog-)?api-key["':\s]+)[\w.\-]+/gi, '$1…').replace(/\b(?:AIza|AQ\.|sk-|gsk_|xai-)[\w.\-]{16,}/g, '…');
  },
  /** 이 실행에서 알 수 있는 모든 키 값 (8자 이상만 — 짧은 값을 가리면 평범한 글자가 지워진다) */
  secrets: () => {
    const keys = [];
    try { Object.values(Settings.llmState().saved).forEach(v => keys.push(v && v.key)); } catch (e) {}
    try { ['GEMINI_API_KEY', 'ANTHROPIC_API_KEY'].forEach(k => keys.push(Util.prop(k))); } catch (e) {}
    return keys.map(k => String(k || '').trim()).filter(k => k.length >= 8);
  },
  /** 로그는 이 프로젝트 소유자에게 보일 수 있다 — 어디서 무엇이 실패했는지만 남기고, 내용은 키를 가린 짧은 글로 */
  logError: (where, e) => console.error(where, Util.safe((e && e.message) || e).slice(0, 200)),
  id: () => 'k' + Utilities.getUuid().replace(/-/g, '').slice(0, 8),
  now: () => new Date().toISOString(),
  today: () => Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd'),
  toCell: v => (v === undefined || v === null) ? '' : (typeof v === 'object' ? JSON.stringify(v) : v),
  fromCell: v => {
    if (v instanceof Date) return Utilities.formatDate(v, 'Asia/Seoul', 'yyyy-MM-dd');
    if (typeof v === 'string' && (v.startsWith('{') || v.startsWith('['))) { try { return JSON.parse(v); } catch (e) { return v; } }
    return v;
  },
  esc: s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c])),
  /** 모델 답에서 JSON 을 꺼낸다 (코드 펜스나 앞뒤 설명이 붙어 있어도) */
  json: text => {
    const t = String(text || '').replace(/^\s*```(?:json)?/i, '').replace(/```\s*$/, '').trim();
    try { return JSON.parse(t); } catch (e) {}
    const i = t.indexOf('{'), j = t.lastIndexOf('}');
    if (i >= 0 && j > i) return JSON.parse(t.slice(i, j + 1));
    throw new Error('JSON 아님');
  },
  prop: (key, required) => {
    const v = PropertiesService.getScriptProperties().getProperty(key);
    if (!v && required) throw new Error('스크립트 속성 누락: ' + key);
    return v;
  }
};

// ===================== Statuses.gs =====================
/**
 * Statuses — 기본 상태 네 개(Not started · In progress · On hold · Done)에 더해 사람마다 추가하는 상태.
 * 시트의 statuses 탭에 이름과 색으로 저장한다. 할 일의 Status 칸에는 그 이름이 그대로 들어간다.
 */
const Statuses = {
  list() {
    const rows = Store.list('statuses').filter(s => String(s.name || '').trim()).map(s => ({ id: s.id, name: String(s.name).trim(), color: s.color || 'gray' }));
    // 목록이 바뀌었으면 tasks 탭의 Status 목록 선택과 색을 다시 맞춘다
    try {
      const sig = rows.map(s => s.name + ':' + s.color).join('|'), mine = PropertiesService.getUserProperties();
      if ((mine.getProperty('STATUS_SIG') || '') !== sig) { Store.restyle('tasks'); mine.setProperty('STATUS_SIG', sig); }
    } catch (e) { Util.logError('Statuses.restyle', e); }
    return rows;
  },
  isBase(name) { const n = String(name).trim().toLowerCase(); return Object.keys(STATUS_LABEL).some(k => STATUS_LABEL[k].toLowerCase() === n || k === n); },
  save(p) {
    const name = String(p.name || '').trim();
    if (!name) throw new Error('상태 이름이 필요함');
    if (Statuses.isBase(name)) throw new Error('기본 상태와 같은 이름: ' + name);
    const all = Store.list('statuses');
    if (all.some(s => String(s.name).trim().toLowerCase() === name.toLowerCase() && s.id !== p.id)) throw new Error('이미 있는 상태: ' + name);
    const old = p.id ? all.find(s => s.id === p.id) : null;
    const row = { name, color: p.color || (old && old.color) || 'gray' }; if (p.id) row.id = p.id;
    const saved = Store.upsert('statuses', row);
    // 이름을 바꾸면 그 상태를 쓰던 할 일도 새 이름으로
    if (old && String(old.name) !== name) { const moved = Store.list('tasks', t => t.status === old.name).map(t => ({ id: t.id, status: name })); if (moved.length) Store.bulkUpsert('tasks', moved); }
    return { id: saved.id, name: saved.name, color: saved.color };
  },
  remove(id) { return Store.remove('statuses', id); }
};

// ===================== Links.gs =====================
/**
 * Links — 할 일·영역에 구글 드라이브 파일과 폴더를 연결한다.
 * 앱에는 [{name, url, kind}] 로, 시트에는 한 줄에 하나씩 "이름 — 주소" 로 적는다 (주소만 있어도 됨).
 * 링크 확인은 접속한 사람 자신의 드라이브 권한으로 한다.
 */

const Links = {
  MAX: 20,
  kindOfMime(m) {
    m = String(m || '');
    if (m === 'application/vnd.google-apps.folder') return 'folder';
    if (/google-apps\.document|wordprocessingml|msword/.test(m)) return 'doc';
    if (/google-apps\.spreadsheet|spreadsheetml|ms-excel|text\/csv/.test(m)) return 'sheet';
    if (/google-apps\.presentation|presentationml|ms-powerpoint/.test(m)) return 'slide';
    if (/pdf/.test(m)) return 'pdf';
    if (/^image\//.test(m)) return 'image';
    return 'file';
  },
  kindOfUrl(u) {
    u = String(u || '');
    if (/\/folders\//.test(u)) return 'folder';
    if (/docs\.google\.com\/document/.test(u)) return 'doc';
    if (/docs\.google\.com\/spreadsheets/.test(u)) return 'sheet';
    if (/docs\.google\.com\/presentation/.test(u)) return 'slide';
    if (/\.pdf(\?|$)/i.test(u)) return 'pdf';
    return 'file';
  },
  clean(list) {
    const seen = {}, out = [];
    (Array.isArray(list) ? list : []).forEach(l => {
      const url = String((l && l.url) || '').trim();
      if (!/^https?:\/\//.test(url) || seen[url]) return;
      seen[url] = 1;
      out.push({ name: String(l.name || '').trim() || url, url, kind: l.kind || Links.kindOfUrl(url) });
    });
    return out.slice(0, Links.MAX);
  },
  toCell(list) { return Links.clean(list).map(l => (l.name !== l.url ? l.name + ' — ' : '') + l.url).join('\n'); },
  fromCell(v) {
    if (Array.isArray(v)) return Links.clean(v);
    return Links.clean(String(v == null ? '' : v).split(/\r?\n/).map(line => {
      const m = /https?:\/\/\S+/.exec(line);
      if (!m) return null;
      const name = line.slice(0, m.index).replace(/[\s—–:|\-]+$/, '').trim();
      return { name: name || m[0], url: m[0] };
    }).filter(Boolean));
  },
  item(f) {
    const folder = f.getMimeType ? f.getMimeType() === 'application/vnd.google-apps.folder' : true;
    return { name: f.getName(), url: f.getUrl(), kind: folder ? 'folder' : Links.kindOfMime(f.getMimeType()) };
  },
  /** 붙여넣은 드라이브 주소를 확인하고 이름·종류를 가져온다 */
  resolve(url) {
    const s = String(url || '').trim();
    const m = /\/folders\/([\w-]{10,})/.exec(s) || /\/d\/([\w-]{10,})/.exec(s) || /[?&]id=([\w-]{10,})/.exec(s) || /^([\w-]{20,})$/.exec(s);
    if (!m) {
      if (/^https?:\/\//.test(s)) return { name: s.replace(/^https?:\/\//, '').slice(0, 80), url: s, kind: 'file' };   // 드라이브 밖 링크는 그대로
      throw new Error('링크가 아님 — 드라이브 파일이나 폴더 주소를 붙여넣기');
    }
    try { return Links.item(DriveApp.getFileById(m[1])); } catch (e) {}
    try { const f = DriveApp.getFolderById(m[1]); return { name: f.getName(), url: f.getUrl(), kind: 'folder' }; } catch (e) {}
    throw new Error('열 수 없는 링크 — 내 계정으로 볼 수 있는 파일인지 확인');
  }
};

// ===================== Usage.gs =====================
/**
 * Usage — LLM 사용량 가드.
 *
 * - 모든 LLM 호출을 usage 시트에 기록 (요청 수, 입력/출력 토큰, 예상 비용)
 * - 하루 예산(무료 한도 기준)의 80% → 경고, 100% → 차단
 * - 차단 상태에서 사람이 "오늘만 허용"에 동의하면 그날은 계속 진행
 * - 자동 실행(트리거)은 동의할 사람이 없으므로 예산을 넘으면 절대 실행하지 않고 건너뜀
 *
 * Script Properties (모두 선택, 기본값 있음):
 *   BUDGET_DAILY_REQUESTS   하루 요청 수 한도 (기본 200)
 *   BUDGET_DAILY_TOKENS     하루 토큰 한도 (기본 500000)
 *   BUDGET_WARN_RATIO       경고 시작 비율 (기본 0.8)
 *
 * ※ Google 은 무료 한도를 수시로 바꾼다. 실제 내 한도는 AI Studio → Usage / Rate limits 에서 확인하고
 *   그보다 조금 낮게 BUDGET_DAILY_REQUESTS 를 잡을 것.
 */

// 결제를 켰다면 얼마였을지 기록용 참고 단가 (USD / 100만 토큰, input·output). 실제 결제와 무관.
const PRICE_PER_1M = { 'default': [0.30, 2.50] };

class BudgetError extends Error {
  constructor(status) {
    super('BUDGET_EXCEEDED');
    this.status = status;
  }
}

const Usage = {
  limits() {
    return {
      requests: Number(Util.prop('BUDGET_DAILY_REQUESTS')) || 200,
      tokens: Number(Util.prop('BUDGET_DAILY_TOKENS')) || 500000,
      warn: Number(Util.prop('BUDGET_WARN_RATIO')) || 0.8
    };
  },

  /** 오늘 사용량 + 상태 (ok | warn | over) */
  today() {
    const day = Util.today();
    const rows = Store.list('usage', r => r.date === day);
    const used = rows.reduce((a, r) => ({
      requests: a.requests + 1,
      tokens: a.tokens + (Number(r.inTokens) || 0) + (Number(r.outTokens) || 0),
      costUsd: a.costUsd + (Number(r.costUsd) || 0)
    }), { requests: 0, tokens: 0, costUsd: 0 });
    const lim = Usage.limits();
    const ratio = Math.max(used.requests / lim.requests, used.tokens / lim.tokens);
    const allowedOver = PropertiesService.getUserProperties().getProperty('ALLOW_OVER_' + day) === '1';
    const state = ratio >= 1 ? 'over' : ratio >= lim.warn ? 'warn' : 'ok';
    return { date: day, used, limits: lim, ratio, state, allowedOver };
  },

  /** 호출 전 검사. auto=true(트리거)면 동의 없이 넘을 수 없음 */
  check(opts) {
    const s = Usage.today();
    if (s.state !== 'over') return s;
    if (opts && opts.auto) throw new Error('오늘 무료 예산 초과 — 자동 실행 건너뜀');
    if (!s.allowedOver) throw new BudgetError(s);
    return s;
  },

  record(model, inTokens, outTokens, agent) {
    const p = PRICE_PER_1M[model] || PRICE_PER_1M.default;
    const costUsd = (inTokens * p[0] + outTokens * p[1]) / 1e6;
    Store.upsert('usage', { date: Util.today(), model, agent: agent || '', inTokens, outTokens, costUsd: Math.round(costUsd * 1e6) / 1e6 });
  },

  /** 사람이 동의했을 때만 호출됨 (클라이언트 confirm) */
  allowOverToday() {
    PropertiesService.getUserProperties().setProperty('ALLOW_OVER_' + Util.today(), '1');
    return Usage.today();
  }
};

// ===================== Settings.gs =====================
/**
 * Settings — 접속한 사람마다 따로 갖는 설정.
 *  - AI 연결(LLM_USER): 사용자 속성에 저장. 다른 사용자는 읽을 수 없고, 키는 화면으로도 내려보내지 않는다
 *  - 하루 브리핑 메일: 내 시트의 settings 탭 (시트에서 고쳐도 되고 화면에서 고쳐도 됨)
 */

// 기본 연결. baseUrl 이 있는 것은 OpenAI 호환(chat/completions) 방식으로 부른다.
const BUILTIN_PROVIDERS = [
  { id: 'gemini', name: 'Gemini' },
  { id: 'openrouter', name: 'OpenRouter', baseUrl: 'https://openrouter.ai/api/v1' },
  { id: 'openai', name: 'OpenAI', baseUrl: 'https://api.openai.com/v1' },
  { id: 'anthropic', name: 'Claude (Anthropic)' }
];
const MAX_CUSTOM_PROVIDERS = 10;

const Settings = {
  _get(k) { try { return JSON.parse(PropertiesService.getUserProperties().getProperty(k) || '{}') || {}; } catch (e) { return {}; } },
  _set(k, v) { PropertiesService.getUserProperties().setProperty(k, JSON.stringify(v)); },

  // ── AI 연결 ──
  /**
   * 내 AI 연결 전체: { provider: 지금 쓰는 연결 id, saved: { 연결 id: { key, model } }, custom: [{ id, name, baseUrl }] }
   * custom 은 내가 추가한 연결 — OpenAI 호환 주소면 무엇이든 된다. 연결마다 키를 따로 기억해서 바꿔 쓸 수 있다.
   */
  llmState() {
    const raw = Settings._get('LLM_USER');
    const st = { provider: raw.provider || 'gemini', saved: raw.saved || {}, custom: Array.isArray(raw.custom) ? raw.custom : [] };
    // 예전 모양({ provider, key, model } 하나뿐)을 그대로 이어받는다
    if (!raw.saved && raw.key) st.saved[st.provider] = { key: raw.key, model: raw.model || '' };
    if (!Settings.provider(st, st.provider)) st.provider = 'gemini';
    return st;
  },
  providers(st) { return BUILTIN_PROVIDERS.concat(st.custom.map(c => ({ id: c.id, name: c.name, baseUrl: c.baseUrl, custom: true }))); },
  provider(st, id) { return Settings.providers(st).filter(p => p.id === id)[0] || null; },

  /** 지금 쓰는 내 연결. 그 연결에 키를 넣지 않았으면 빈 객체 (→ 공용 키를 쓴다) */
  llm() {
    const st = Settings.llmState(), p = Settings.provider(st, st.provider), mine = st.saved[st.provider];
    return mine && mine.key ? { provider: p.id, name: p.name, baseUrl: p.baseUrl || '', key: mine.key, model: mine.model || '' } : {};
  },

  saveLLM(p) {
    const st = Settings.llmState();
    const id = p.custom ? Settings.saveCustom(st, p.provider, p.custom) : String(p.provider || 'gemini');
    if (!Settings.provider(st, id)) throw new Error('알 수 없는 연결: ' + id);
    // 키 칸을 비워 두면 그 연결에 저장해 둔 키를 그대로 쓴다
    const key = String(p.key || '').trim() || (st.saved[id] || {}).key || '';
    if (!key) throw new Error('API 키를 넣어야 함');
    st.saved[id] = { key, model: String(p.model || '').trim() };
    st.provider = id;
    Settings._set('LLM_USER', st);
    return Settings.view();
  },

  /** 내가 추가한 연결을 만들거나 고친다 (이름 + OpenAI 호환 주소). 그 연결의 id 를 돌려준다 */
  saveCustom(st, id, custom) {
    const name = String((custom && custom.name) || '').trim().slice(0, 30);
    const baseUrl = String((custom && custom.baseUrl) || '').trim().replace(/\/+$/, '').replace(/\/chat\/completions$/i, '');
    if (!name) throw new Error('연결 이름이 필요함');
    if (!/^https:\/\/[^\s\/]+\S*$/.test(baseUrl)) throw new Error('주소는 https:// 로 시작해야 함');
    if (Settings.providers(st).some(p => p.name.toLowerCase() === name.toLowerCase() && p.id !== id)) throw new Error('이미 있는 연결 이름: ' + name);
    const mine = st.custom.filter(c => c.id === id)[0];
    if (mine) { mine.name = name; mine.baseUrl = baseUrl; return mine.id; }
    if (st.custom.length >= MAX_CUSTOM_PROVIDERS) throw new Error('연결은 ' + MAX_CUSTOM_PROVIDERS + '개까지 추가할 수 있음');
    const made = { id: 'p_' + Util.id(), name, baseUrl };
    st.custom.push(made);
    return made.id;
  },

  /** 한 연결에 저장한 키를 지운다 (지정하지 않으면 지금 쓰는 연결). 지금 쓰는 연결이었다면 공용 키로 돌아간다 */
  clearLLM(p) {
    const st = Settings.llmState();
    delete st.saved[String((p && p.provider) || st.provider)];
    Settings._set('LLM_USER', st);
    return Settings.view();
  },

  /** 내가 추가한 연결을 키와 함께 지운다 */
  deleteProvider(id) {
    const st = Settings.llmState();
    st.custom = st.custom.filter(c => c.id !== id);
    delete st.saved[id];
    if (st.provider === id) st.provider = 'gemini';
    Settings._set('LLM_USER', st);
    return Settings.view();
  },

  // ── 하루 브리핑 메일 ──
  MAIL_ROWS: [['Daily email', 'On 또는 Off'], ['Send hour', '0~23 사이 숫자, 한국 시간. 예: 8 = 오전 8시'], ['Days', 'Weekdays(평일만) 또는 Every day(매일)'], ['Text size', '메일 글자 크기: Small · Medium · Large 중 하나']],
  mailRows() {
    let rows = Store.list('settings');
    const missing = Settings.MAIL_ROWS.filter(r => !rows.some(x => String(x.name).trim() === r[0]));
    if (missing.length) {
      // 줄이 없을 때만 채운다 (예전에 계정에 저장했던 값이 있으면 그 값으로) — 이미 있는 값은 절대 덮어쓰지 않음
      const old = Settings._get('MAIL_BRIEF');
      const init = { 'Daily email': old.on ? 'On' : 'Off', 'Send hour': old.hour == null ? 8 : Number(old.hour), 'Days': old.days === 'daily' ? 'Every day' : 'Weekdays', 'Text size': 'Medium' };
      missing.forEach(r => Store.upsert('settings', { name: r[0], value: init[r[0]], note: r[1] }));
      rows = Store.list('settings');
    }
    const by = {}; rows.forEach(r => { by[String(r.name).trim()] = r; });
    return by;
  },
  /** 시트에 적힌 글자 크기 → small · medium · large (알아볼 수 없으면 medium) */
  mailSize(v) { const s = String(v || '').trim().toLowerCase(); return /^(s|small|작)/.test(s) ? 'small' : /^(l|large|big|크|큰)/.test(s) ? 'large' : 'medium'; },
  mail() {
    const by = Settings.mailRows();
    const v = k => String(by[k] && by[k].value != null ? by[k].value : '').trim();
    const h = parseInt(v('Send hour'), 10);
    return { on: /^(on|true|yes|y|1|켜|켬)/i.test(v('Daily email')), hour: isNaN(h) ? 8 : Math.min(23, Math.max(0, h)), days: /every|daily|매일/i.test(v('Days')) ? 'daily' : 'weekdays', size: Settings.mailSize(v('Text size')) };
  },
  account() { try { return Session.getEffectiveUser().getEmail() || ''; } catch (e) { return ''; } },

  /** 화면에 보내는 값. 키 자체는 절대 내려보내지 않는다 (끝 4자리만) */
  view() {
    const st = Settings.llmState();
    const providers = Settings.providers(st).map(p => {
      const mine = st.saved[p.id] || {};
      return { id: p.id, name: p.name, custom: !!p.custom, baseUrl: p.custom ? p.baseUrl : '',
        hasKey: !!mine.key, keyTail: mine.key ? String(mine.key).slice(-4) : '', model: mine.model || '' };
    });
    const active = providers.filter(p => p.id === st.provider)[0];
    return {
      provider: active.id, model: active.model, hasKey: active.hasKey, keyTail: active.keyTail, providers,
      shared: !!Util.prop('GEMINI_API_KEY'), sharedModel: Util.prop('LLM_MODEL') || 'gemini-3.8-flash',
      mail: Settings.mail(), account: Settings.account(), sheetUrl: Store.url(), downloadUrl: Store.downloadUrl()
    };
  },

  saveMail(p) {
    const by = Settings.mailRows();
    const hour = Math.min(23, Math.max(0, Math.round(Number(p.hour))));
    const val = { 'Daily email': p.on ? 'On' : 'Off', 'Send hour': isNaN(hour) ? 8 : hour, 'Days': p.days === 'daily' ? 'Every day' : 'Weekdays',
      'Text size': { small: 'Small', medium: 'Medium', large: 'Large' }[Settings.mailSize(p.size)] };
    Object.keys(val).forEach(k => Store.upsert('settings', { id: by[k].id, value: val[k] }));
    Settings.syncMailTrigger();
    return Settings.view();
  },
  /**
   * 내 계정의 메일 트리거를 설정과 맞춘다. 트리거는 만든 사람 계정으로, 그 사람 시트를 읽어서 돈다.
   * 켜져 있으면 한 시간마다 깨어나 시트의 Send hour 와 맞을 때만 보낸다 — 시트에서 시각을 바꿔도 바로 따라감.
   */
  syncMailTrigger(force) {
    const want = Settings.mail().on ? 'hourly' : 'off';
    const mine = PropertiesService.getUserProperties();
    if (!force && mine.getProperty('MAIL_TRIG') === want) return;
    ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'jobEmailBriefing').forEach(t => ScriptApp.deleteTrigger(t));
    if (want === 'hourly') ScriptApp.newTrigger('jobEmailBriefing').timeBased().everyHours(1).create();
    mine.setProperty('MAIL_TRIG', want);
  }
};

// ===================== LLM.gs =====================
/**
 * LLM — 모델 어댑터. 사람마다 Settings 에 넣은 자기 키·모델을 먼저 쓰고, 없으면 스크립트 속성의 공용 키를 쓴다.
 * 연결: gemini · anthropic · OpenAI 호환(openrouter · openai · 내가 추가한 연결).
 * 모든 호출은 Usage 로 예산을 검사하고 기록한다. AI 답을 기다리는 동안에는 시트를 잠그지 않는다.
 */

const LLM = {
  /** 이번 호출에 쓸 연결 */
  resolve() {
    const mine = Settings.llm();
    if (mine.key) return Object.assign({ own: true }, mine);
    const provider = Util.prop('LLM_PROVIDER') || 'gemini';
    const key = Util.prop(provider === 'anthropic' ? 'ANTHROPIC_API_KEY' : 'GEMINI_API_KEY');
    if (!key) throw new Error('연결된 AI 키가 없음 — Agent → Connection 에서 내 API 키를 넣기');
    const builtin = BUILTIN_PROVIDERS.filter(p => p.id === provider)[0] || {};
    return { provider, name: builtin.name || provider, baseUrl: builtin.baseUrl || '', key, model: Util.prop('LLM_MODEL') || '', own: false };
  },

  /** opts: {json, auto(트리거 실행 여부), agent(기록용 이름), checked(부른 쪽이 예산을 이미 검사함)} */
  complete(system, messages, opts) {
    opts = opts || {};
    if (!opts.checked) Lock.run(() => Usage.check(opts));   // 예산 초과면 여기서 멈춤
    const c = LLM.resolve();
    let out;
    if (c.provider === 'gemini') out = LLM._gemini(c, system, messages, opts);
    else if (c.provider === 'anthropic') out = LLM._anthropic(c, system, messages, opts);
    else if (c.baseUrl) out = LLM._openai(c, system, messages);
    else throw new Error('Unknown provider: ' + c.provider);
    Lock.run(() => Usage.record(out.model, out.inTokens || 0, out.outTokens || 0, opts.agent));
    return out;
  },

  /**
   * 요청 한 번. 응답이 없거나 시간이 넘으면 한 번 더 해 보고, 그래도 안 되면 사람이 읽을 수 있는 말로 알린다.
   * (Apps Script 가 내는 원래 오류 문구에는 주소가 통째로 들어 있어 화면에 그대로 보여 주지 않는다)
   */
  _fetch(url, req) {
    for (let i = 0; ; i++) {
      try { return UrlFetchApp.fetch(url, req); }
      catch (e) {
        Util.logError('LLM fetch', e);
        if (i >= 1) throw new Error('AI 응답이 너무 오래 걸려 중단함 — 요금 없음. 할 일 수를 줄여서(영역 하나씩) 다시 시도');
        Utilities.sleep(1500);
      }
    }
  },

  _gemini(c, system, messages, opts) {
    let model = c.model || 'gemini-3.8-flash';
    const body = {
      systemInstruction: { parts: [{ text: system }] },
      contents: messages.map(m => ({ role: m.role === 'assistant' ? 'model' : 'user', parts: [{ text: m.content }] })),
      generationConfig: Object.assign({ temperature: 0.4 }, opts.json ? { responseMimeType: 'application/json' } : {})
    };
    // 생각 단계는 가장 낮게: 할 일 정리·요약에는 깊은 추론이 필요 없고, 생각이 길수록 답이 늦다.
    // minimal 을 모르는 모델이면 low 로, low 도 모르면 설정을 빼고 다시 보낸다 (한 번 내린 단계는 이번 요청 동안 유지)
    const LEVELS = ['minimal', 'low', ''];
    let level = 0;
    const send = m => {
      for (;;) {
        const t = LEVELS[level];
        if (t) body.generationConfig.thinkingConfig = { thinkingLevel: t }; else delete body.generationConfig.thinkingConfig;
        const r = LLM._fetch('https://generativelanguage.googleapis.com/v1beta/models/' + m + ':generateContent',
          { method: 'post', contentType: 'application/json', headers: { 'x-goog-api-key': c.key }, payload: JSON.stringify(body), muteHttpExceptions: true });
        if (r.getResponseCode() === 400 && t && /thinking/i.test(r.getContentText())) { level++; continue; }
        return r;
      }
    };
    // 붐빔(503·500)이나 한도(429)면 기다리지 않고 바로 다음 모델로 넘어간다 — 모델마다 서버와 한도가 따로다.
    // 다음 모델은 스크립트 속성 LLM_FALLBACK 에 쉼표로 여러 개 적을 수 있다 (예: gemini-4-hydrogen, gemini-3.5-flash-lite).
    // 한 바퀴 다 안 되면 2초 쉬고 붐볐던 모델만 한 바퀴 더. 한도에 걸린 모델(429)과 이름이 틀린 모델은 다시 부르지 않는다.
    const order = [model].concat(String(Util.prop('LLM_FALLBACK') || '').split(',').map(s => s.trim()).filter(Boolean))
      .filter((m, i, all) => all.indexOf(m) === i);
    const dead = {}, trail = [];
    let res = null, code = 0, used = model;
    for (let round = 0; round < 2 && !(res && code < 300); round++) {
      if (round) Utilities.sleep(2000);
      for (const m of order) {
        if (dead[m]) continue;
        const r = send(m), k = r.getResponseCode();
        trail.push(m + ' ' + k);
        if (k < 300) { res = r; code = k; used = m; break; }
        if (k !== 500 && k !== 503) dead[m] = true;   // 429(한도)·404(이름 틀림) 등은 기다려도 안 풀린다
        // 원래 모델의 응답을 오류 안내의 기준으로 삼되, 이름이 틀린 대체 모델(4xx)의 응답으로 덮지 않는다
        if (!res || m === model || k === 429 || k >= 500) { res = r; code = k; used = m; }
      }
    }
    model = used;
    const tried = order.length > 1 ? ' [시도: ' + trail.join(' → ') + ']' : '';
    if (code === 503 || code === 500) throw new Error('Gemini 서버가 지금 붐빔 (' + code + ') — 요금 없음. 몇 분 뒤 다시 시도' + tried);
    if (code === 429) throw new Error('Google 한도 도달 (429) — 잠시 후 또는 내일 다시 시도' + tried);
    if (code >= 300 && tried) throw new Error('Gemini ' + code + ' — 모델 이름이나 키를 확인' + tried);
    if (code === 400 || code === 401 || code === 403) throw new Error('Gemini ' + code + ' — API 키나 모델 이름을 확인: ' + LLM._msg(res));
    if (code >= 300) throw new Error('Gemini ' + code + ': ' + LLM._msg(res));
    const data = JSON.parse(res.getContentText());
    const parts = ((((data.candidates || [])[0] || {}).content || {}).parts) || [];
    const text = parts.map(p => p.text || '').join('');
    const u = data.usageMetadata || {};
    return { text, model, inTokens: u.promptTokenCount || 0, outTokens: (u.candidatesTokenCount || 0) + (u.thoughtsTokenCount || 0) };
  },

  /** OpenAI 호환 chat/completions (OpenRouter · OpenAI · 내가 추가한 연결) */
  _openai(c, system, messages) {
    const label = c.name;
    if (!c.model) throw new Error(label + ' 는 모델 이름이 필요함 — Agent → Connection 에서 Model 칸을 채우기');
    const res = LLM._fetch(c.baseUrl + '/chat/completions', {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      headers: { Authorization: 'Bearer ' + c.key, 'X-Title': 'Cello' },
      payload: JSON.stringify({ model: c.model, messages: [{ role: 'system', content: system }].concat(messages.map(m => ({ role: m.role === 'assistant' ? 'assistant' : 'user', content: m.content }))) })
    });
    const code = res.getResponseCode();
    if (code === 401 || code === 403) throw new Error(label + ' ' + code + ' — API 키가 맞지 않음');
    if (code === 402) throw new Error(label + ' 402 — 크레딧이 부족함');
    if (code === 404) throw new Error(label + ' 404 — 주소나 모델 이름을 확인');
    if (code === 429) throw new Error(label + ' 한도 도달 (429) — 잠시 후 다시 시도');
    if (code >= 300) throw new Error(label + ' ' + code + ': ' + LLM._msg(res));
    let data;
    try { data = JSON.parse(res.getContentText()); } catch (e) { throw new Error(label + ': 답을 읽을 수 없음 — OpenAI 호환 주소인지 확인'); }
    if (data.error) throw new Error(label + ': ' + String(data.error.message || JSON.stringify(data.error)).slice(0, 300));
    const msg = ((data.choices || [])[0] || {}).message || {};
    const text = typeof msg.content === 'string' ? msg.content : (msg.content || []).map(p => p.text || '').join('');
    const u = data.usage || {};
    return { text, model: data.model || c.model, inTokens: u.prompt_tokens || 0, outTokens: u.completion_tokens || 0 };
  },

  _anthropic(c, system, messages, opts) {
    if (!c.model) throw new Error('Claude 는 모델 이름이 필요함 — Agent → Connection 에서 Model 칸을 채우기');
    const res = LLM._fetch('https://api.anthropic.com/v1/messages', {
      method: 'post', contentType: 'application/json',
      headers: { 'x-api-key': c.key, 'anthropic-version': '2023-06-01' },
      payload: JSON.stringify({ model: c.model, max_tokens: 4000, system, messages }), muteHttpExceptions: true
    });
    const code = res.getResponseCode();
    if (code === 401 || code === 403) throw new Error('Anthropic ' + code + ' — API 키가 맞지 않음');
    if (code === 429) throw new Error('Anthropic 한도 도달 (429) — 잠시 후 다시 시도');
    if (code >= 300) throw new Error('Anthropic ' + code + ': ' + LLM._msg(res));
    const data = JSON.parse(res.getContentText());
    return { text: data.content.map(p => p.text || '').join(''), model: c.model, inTokens: data.usage.input_tokens, outTokens: data.usage.output_tokens };
  },

  _msg(res) {
    const t = res.getContentText();
    try { const d = JSON.parse(t); return String((d.error && (d.error.message || d.error)) || t).slice(0, 300); } catch (e) { return t.slice(0, 300); }
  },

  /** 연결 확인 — 지금 설정으로 한 번 불러 본다 */
  test() {
    const c = LLM.resolve();
    const out = LLM.complete('한 단어로만 답한다.', [{ role: 'user', content: '연결 확인. OK 라고만 답해.' }], { agent: 'test' });
    return { provider: c.provider, own: c.own, model: out.model, text: String(out.text || '').trim().slice(0, 80) };
  }
};

// ===================== Brief.gs =====================
/**
 * Brief — 하루 브리핑 메일. AI 를 쓰지 않고 시트의 할 일을 그대로 정리해서 보낸다 (항상 정확하고 무료).
 * 글씨를 크게, 색 대비를 높게 — 작은 화면이나 노안에도 잘 보이도록.
 */

const Brief = {
  DOW: ['일', '월', '화', '수', '목', '금', '토'],
  date(s) { return new Date(s + 'T00:00:00+09:00'); },
  nice(s) { const d = Brief.date(s); return Utilities.formatDate(d, 'Asia/Seoul', 'M/d') + ' (' + Brief.DOW[Number(Utilities.formatDate(d, 'Asia/Seoul', 'u')) % 7] + ')'; },
  days(a, b) { return Math.round((Brief.date(b) - Brief.date(a)) / 864e5); },

  build() {
    const today = Util.today();
    const pmap = {}; Store.list('projects').forEach(p => { pmap[p.id] = p.name; });
    const open = Store.list('tasks', t => t.status !== 'done' && t.status !== 'archived' && t.status !== 'hold').filter(Areas.visible());
    const by = (a, b) => String(a.due || '9999').localeCompare(String(b.due || '9999')) || (Number(b.priority) || 0) - (Number(a.priority) || 0);
    const used = {};
    const take = fn => open.filter(t => !used[t.id] && fn(t)).sort(by).map(t => { used[t.id] = true; return t; });
    const overdue = take(t => t.due && String(t.due) < today);
    const now = take(t => String(t.due) === today || String(t.start) === today);
    const doing = take(t => t.status === 'doing' || (t.start && String(t.start) < today));
    const soon = take(t => t.due && Brief.days(today, String(t.due)) <= 7);
    const rest = open.length - overdue.length - now.length - doing.length - soon.length;
    /** what a task's line says under its title: area, when it is due (and how far that is), whether it is important */
    const facts = t => {
      const n = t.due ? Brief.days(today, String(t.due)) : null;
      return {
        area: pmap[String(t.projectId || '').split(',')[0]] || '',
        when: t.due ? '마감 ' + Brief.nice(String(t.due)) : t.start ? '시작 ' + Brief.nice(String(t.start)) : '',
        left: n === null ? '' : n < 0 ? (-n) + '일 지남' : n === 0 ? '오늘' : n + '일 남음',
        late: n !== null && n < 0,
        key: Number(t.priority) >= 3
      };
    };
    const meta = t => { const f = facts(t); return [f.area, f.when, f.left, f.key ? '중요' : ''].filter(Boolean).join(' · '); };
    // 오늘 할 일은 없어도 없다고 알려 주고, 나머지 묶음은 있을 때만 보여 준다
    const sections = [
      { title: '오늘 할 일', items: now, none: '오늘 마감이거나 시작하는 일이 없어요', always: true },
      { title: '기한이 지난 일', items: overdue },
      { title: '진행 중인 일', items: doing },
      { title: '7일 안에 마감', items: soon }
    ].filter(s => s.always || s.items.length);
    const head = Brief.nice(today);
    const subject = '[Cello] ' + head + ' — ' + (open.length ? '오늘 ' + now.length + '건 · 지난 일 ' + overdue.length + '건 · 남은 일 ' + open.length + '건' : '남은 할 일 없음');
    let appUrl = ''; try { appUrl = ScriptApp.getService().getUrl() || ''; } catch (e) {}
    const hour = Number(Utilities.formatDate(new Date(), 'Asia/Seoul', 'H'));
    const html = Brief.html({ head, sections, facts, appUrl, rest, size: Settings.mail().size, art: 'cid:art',
      hello: hour < 12 ? 'Good morning' : hour < 18 ? 'Good afternoon' : 'Good evening',
      n: { today: now.length, overdue: overdue.length, open: open.length } });

    const text = [head + ' 할 일', open.length ? '남은 일 ' + open.length + '건' : '남은 할 일이 없습니다.', '']
      .concat(open.length ? sections.reduce((a, s) => a.concat(['■ ' + s.title + ' ' + s.items.length + '건'], s.items.length ? s.items.map(t => '- ' + t.title + (meta(t) ? ' (' + meta(t) + ')' : '')) : ['  ' + s.none], ['']), []) : [])
      .concat(rest > 0 ? ['이 밖에 ' + rest + '건'] : [], appUrl ? ['', appUrl] : []).join('\n');
    return { subject, html, text, counts: { open: open.length, today: now.length, overdue: overdue.length } };
  },

  // ── 메일 모양 ── 소개 페이지 첫 장면과 같은 분위기: 진주빛 바탕, 유리 C 로고 그림, 가운데 정렬 인사말, 그 아래 둥근 흰 카드.
  // 메일 프로그램은 표와 inline style 만 믿을 수 있어서 화면 CSS 대신 여기 값으로 직접 그린다.
  INK: '#3a3d48', SUB: '#8b8d98', LINE: '#f0f0f4', CARD: '#fcfcfd',
  // 카드 바탕: 위쪽(그림 자리)은 그림과 같은 단색, 아래로 갈수록 소개 페이지 첫 장면처럼 살짝 진주빛 — 로고 주변만이 아니라 카드 전체에 퍼진다
  GLOW: 'background-color:#fcfcfd;background-image:linear-gradient(180deg,#fcfcfd 0%,#fcfcfd 18%,#f6f6f9 60%,#f0f0f5 100%);',
  PAGE: 'background-color:#eff0f5;background-image:linear-gradient(180deg,#f6f5f9 0%,#eceef5 100%);',   // 그러데이션을 못 그리면 앞의 단색
  TONE: { late: { fg: '#c2566a', bg: '#fdecef' }, today: { fg: '#b8703f', bg: '#fff1e6' }, cool: { fg: '#56709c', bg: '#eaf0fb' }, calm: { fg: '#4f8a72', bg: '#e9f5ef' } },
  // 글꼴: 웹 글꼴을 받아 주는 메일 프로그램(Apple Mail 등)에서는 앱과 같은 IBM Plex Sans KR · Jost, 그 밖(Gmail 등)에서는 기기에 있는 가장 나은 한글 글꼴
  FONTS: '<style>@import url("https://fonts.googleapis.com/css2?family=IBM+Plex+Sans+KR:wght@400;500;600&family=Jost:wght@300;400&display=swap");</style>',
  SANS: '\'IBM Plex Sans KR\',Pretendard,\'Apple SD Gothic Neo\',\'Noto Sans KR\',\'Malgun Gothic\',sans-serif',
  TITLE: 'Jost,\'Helvetica Neue\',\'Segoe UI\',Arial,sans-serif',
  SCALE: { small: 0.88, medium: 1, large: 1.25 },   // Settings 의 Text size
  MAX_ITEMS: 8,                                     // 한 묶음에 보여 주는 할 일 수 — 넘치면 "외 n건"

  /** 할 일 한 줄: 왼쪽에 제목과 (영역 · 마감일), 오른쪽에 남은 날 이름표 */
  item(t, f, px, first) {
    const under = [f.area, f.when, f.key ? '중요' : ''].filter(Boolean).join(' · ');
    const tone = f.late ? Brief.TONE.late : f.left === '오늘' ? Brief.TONE.today : null;
    const top = first ? '' : 'border-top:1px solid ' + Brief.LINE + ';';
    return '<tr><td valign="top" style="padding:12px 10px 12px 18px;' + top + '">'
      + '<div style="font-size:' + px(14) + 'px;line-height:1.5;font-weight:600;letter-spacing:-.01em;color:' + Brief.INK + ';">' + Util.esc(t.title) + '</div>'
      + (under ? '<div style="margin-top:2px;font-size:' + px(12) + 'px;line-height:1.5;color:' + Brief.SUB + ';">' + Util.esc(under) + '</div>' : '') + '</td>'
      + '<td valign="top" align="right" style="padding:12px 16px 12px 0;' + top + 'white-space:nowrap;">' + (f.left
        ? '<span style="display:inline-block;padding:3px 10px;border-radius:999px;font-size:' + px(11.5) + 'px;line-height:1.5;'
          + (tone ? 'font-weight:600;background:' + tone.bg + ';color:' + tone.fg : 'background:#f3f3f7;color:' + Brief.SUB) + ';">' + Util.esc(f.left) + '</span>' : '') + '</td></tr>';
  },

  /** 한 묶음: 작은 제목, 그 아래 둥근 흰 카드 하나에 할 일들 */
  section(s, facts, px) {
    const shown = s.items.slice(0, Brief.MAX_ITEMS), more = s.items.length - shown.length;
    const note = (text, first) => '<tr><td colspan="2" style="padding:13px 18px;' + (first ? '' : 'border-top:1px solid ' + Brief.LINE + ';') + 'font-size:' + px(12.5) + 'px;color:' + Brief.SUB + ';">' + text + '</td></tr>';
    return '<div style="margin:24px 4px 9px;font-size:' + px(13) + 'px;font-weight:600;color:' + Brief.INK + ';">' + s.title
      + ' <span style="font-weight:400;color:' + Brief.SUB + ';">' + s.items.length + '</span></div>'
      + '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="border-radius:18px;background:#ffffff;">'
      + (shown.length ? shown.map((t, i) => Brief.item(t, facts(t), px, !i)).join('') : note(s.none, true))
      + (more > 0 ? note('외 ' + more + '건') : '') + '</table>';
  },

  /** 숫자 칸 셋: 오늘 · 기한 지남 · 남은 일 */
  tiles(n, px) {
    const list = [['오늘', n.today, 'today'], ['기한 지남', n.overdue, n.overdue ? 'late' : 'calm'], ['남은 일', n.open, 'cool']];
    return '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="margin-top:22px;"><tr>' + list.map(([label, count, tone], i) => {
      const c = Brief.TONE[tone];
      return (i ? '<td width="10" style="font-size:0;line-height:0;">&nbsp;</td>' : '') + '<td width="31%" align="center" style="padding:14px 8px;border-radius:18px;background:' + c.bg + ';">'
        + '<div style="font-family:' + Brief.TITLE + ';font-size:' + px(24) + 'px;line-height:1.2;color:' + c.fg + ';">' + count + '</div>'
        + '<div style="margin-top:2px;font-size:' + px(11.5) + 'px;color:' + c.fg + ';">' + label + '</div></td>';
    }).join('') + '</tr></table>';
  },

  /** b.art: 맨 위 그림의 주소 (메일에 함께 실은 그림이면 'cid:…') */
  html(b) {
    const px = v => Math.round(v * (Brief.SCALE[b.size] || 1) * 10) / 10;
    const body = b.n.open
      ? Brief.tiles(b.n, px) + b.sections.map(s => Brief.section(s, b.facts, px)).join('')
        + (b.rest > 0 ? '<div style="margin:16px 4px 0;font-size:' + px(12) + 'px;color:' + Brief.SUB + ';">이 밖에 날짜가 없거나 마감이 먼 일 ' + b.rest + '건</div>' : '')
      : '<div style="margin-top:22px;padding:26px 20px;border-radius:18px;background:#ffffff;font-size:' + px(15) + 'px;font-weight:600;text-align:center;">남은 할 일이 없어요</div>';
    return Brief.FONTS + '<div style="margin:0;padding:28px 12px;' + Brief.PAGE + 'font-family:' + Brief.SANS + ';color:' + Brief.INK + ';">'
      + '<table role="presentation" align="center" cellpadding="0" cellspacing="0" style="width:100%;max-width:560px;margin:0 auto;border-radius:28px;' + Brief.GLOW + '">'
      + (b.art ? '<tr><td style="font-size:0;line-height:0;"><img src="' + b.art + '" width="560" alt="Cello" style="display:block;width:100%;height:auto;border:0;border-radius:28px 28px 0 0;"></td></tr>' : '')
      + '<tr><td style="padding:' + (b.art ? 0 : 30) + 'px 22px 28px;">'
      + '<div style="font-family:' + Brief.TITLE + ';font-size:' + px(32) + 'px;line-height:1.2;font-weight:300;text-align:center;">' + b.hello + '</div>'
      + '<div style="margin-top:8px;font-size:' + px(13) + 'px;color:' + Brief.SUB + ';text-align:center;">' + b.head + ' · 오늘 챙길 일을 한 장에 모았어요</div>'
      + body
      + (b.appUrl ? '<div style="margin-top:26px;text-align:center;"><a href="' + Util.esc(b.appUrl) + '" style="display:inline-block;padding:12px 26px;border-radius:999px;background:' + Brief.INK + ';color:#ffffff;font-size:' + px(13.5) + 'px;font-weight:500;text-decoration:none;">Cello 열기</a></div>' : '')
      + '</td></tr></table>'
      + '<div style="max-width:560px;margin:14px auto 0;font-size:' + px(11) + 'px;color:#a9abb6;text-align:center;">매일 보내는 메일입니다 · 끄거나 글자 크기를 바꾸려면 Cello → Settings</div></div>';
  },

  send() {
    const to = Settings.account();
    if (!to) throw new Error('메일 주소를 알 수 없음 — 권한을 다시 승인해야 함');
    const b = Brief.build();
    const art = Utilities.newBlob(Utilities.base64Decode(BRIEF_ART), 'image/jpeg', 'cello.jpg');
    MailApp.sendEmail({ to, subject: b.subject, body: b.text, htmlBody: b.html, inlineImages: { art }, name: 'Cello' });
    return { to, subject: b.subject };
  }
};

/** 한 시간마다 깨어나, 내 시트 settings 탭의 시각·요일과 맞으면 내 계정으로 브리핑 메일을 보낸다 (하루 한 번) */
function jobEmailBriefing() {
  try {
    Lock.run(() => {
      const m = Settings.mail();
      if (!m.on) return;
      const now = new Date();
      if (Number(Utilities.formatDate(now, 'Asia/Seoul', 'H')) !== m.hour) return;
      if (m.days !== 'daily' && Number(Utilities.formatDate(now, 'Asia/Seoul', 'u')) >= 6) return;   // 6=토, 7=일
      const mine = PropertiesService.getUserProperties(), today = Util.today();
      if (mine.getProperty('MAIL_LAST') === today) return;
      Brief.send();
      mine.setProperty('MAIL_LAST', today);
    });
  } catch (e) { Util.logError('jobEmailBriefing', e); }
}

// ===================== Agent.gs =====================
/**
 * Agent — 에이전트 정의. 결과는 항상 {title, body, sources(, payload)} 로 agent_runs 시트에 저장.
 * 에이전트는 읽고 제안한다. 바꾸는 건 사람이 '적용'을 누를 때만.
 * 흐름은 늘 같다: (잠금) 시트 읽기 → (잠금 없이) AI 호출 → (잠금) 결과 저장.
 */

const PERSONA = `너는 Cello 의 업무 에이전트다. 사용자의 할 일을 정리하고, 요약하고, 계획을 세우는 일을 돕는다.
말투: 짧은 한국어, "~함", "~좋겠음" 체. 단정하지 말고 제안한다. 이모지 금지. 숫자와 날짜는 정확히.
반드시 JSON 으로만 답한다.`;

const STATUS_NAMES = { todo: '시작 전', doing: '진행 중', hold: '보류·취소', waiting: '보류·취소', done: '완료' };

/**
 * A task in the fewest words the model needs to tidy a list (Organize): id, title, area, group, status, due date, priority.
 * About a third of taskBrief — less to read means a faster answer.
 */
function taskLean(t, pmap) {
  const p = pmap[t.projectId], row = { id: t.id, t: t.title, a: p ? p.name : '미분류' };
  if (t.group) row.g = t.group;
  if (t.status && t.status !== 'todo') row.s = t.status;
  if (t.due) row.d = t.due;
  if (Number(t.priority) > 1) row.p = Number(t.priority);
  return row;
}
/** 영역 이름 → 그 영역에서 쓰는 그룹 이름들 (번호 순) */
function groupsByArea(tasks, pmap) {
  const by = {};
  tasks.forEach(t => {
    const g = String(t.group || '').trim();
    if (!g) return;
    const a = pmap[t.projectId] ? String(pmap[t.projectId].name) : '미분류';
    (by[a] = by[a] || new Set()).add(g);
  });
  Object.keys(by).forEach(a => { by[a] = [...by[a]].sort((x, y) => x.localeCompare(y, 'ko', { numeric: true })); });
  return by;
}
/** 번호·괄호·띄어쓰기를 뺀 그룹 이름의 뼈대: '[1] 기능 개발', '1. 기능개발', '01) 기능 개발' 은 모두 '기능개발' */
const groupCore = name => String(name || '').toLowerCase().replace(/^\s*[\[(#]?\s*\d+\s*[\])\].:\-]*\s*/, '').replace(/[\s\[\]().:\-_·]/g, '');
/** 모델이 낸 그룹 이름이 이미 있는 그룹과 같은 뜻이면 이미 있는 이름을 그대로 쓴다 (같은 그룹이 두 개로 갈라지지 않게) */
function sameGroup(name, groups) {
  const g = String(name || '').trim();
  if (!g) return g;
  const core = groupCore(g);
  return (core && groups.find(x => groupCore(x) === core)) || g;
}
const LEAN_LEGEND = '각 할 일: id, t=제목, a=영역, g=그룹, s=상태(없으면 todo), d=마감일, p=우선순위(없으면 1).';

function taskBrief(t, pmap) {
  const p = pmap[t.projectId];
  return { id: t.id, 제목: t.title, 영역: p ? p.name : '미분류', 단계: t.group || '', 상태: STATUS_NAMES[t.status] || t.status,
    우선순위: t.priority, 기록일: t.capturedOn || '', 시작일: t.start || '', 목표일: t.due || '', 메모: String(t.notes || '').slice(0, 200),
    자료: (t.links || []).map(l => l.name).join(', ') };
}

const AGENTS = {
  morning_briefing: {
    gather() {
      const today = Util.today();
      const pmap = {}; Store.list('projects').forEach(p => { pmap[p.id] = p; });
      const open = Store.list('tasks', t => t.status !== 'done' && t.status !== 'archived').filter(Areas.visible());
      return {
        context: { today, tasks: open.map(t => taskBrief(t, pmap)), events: Calendar.todayEvents() },
        sources: ['tasks ' + open.length + '건', 'calendar ' + today]
      };
    },
    user: c => `오늘은 ${c.today}. 아래 할 일과 일정을 보고 아침 브리핑을 써라.
순서: 목표일이 지난 것(며칠 지났는지), 오늘 목표인 것, 진행 중인 것, 확인 필요인 것. 보류·취소는 빼라.
JSON: {"title": "한 문장", "body": "두세 문장 + '- ' 목록 3~5개"}

할 일:\n${JSON.stringify(c.tasks)}\n\n일정:\n${JSON.stringify(c.events)}`
  },

  classify_inbox: {
    gather() {
      const projects = Store.list('projects');
      const inbox = Store.list('tasks', t => !t.projectId && t.status !== 'done' && t.status !== 'archived');
      if (!inbox.length) throw new Error('인박스가 비어 있음');
      const pmap = {}; projects.forEach(p => { pmap[p.id] = p; });
      const examples = Store.list('tasks', t => t.projectId).slice(-40).map(t => ({ 제목: t.title, 영역: pmap[t.projectId] ? pmap[t.projectId].name : '' }));
      return {
        context: { projects: projects.map(p => ({ id: p.id, 이름: p.name, 키워드: p.keywords })), inbox: inbox.map(t => ({ id: t.id, 제목: t.title, 메모: t.notes })), examples },
        sources: ['인박스 ' + inbox.length + '건', 'projects ' + projects.length + '개', '분류된 예시 ' + examples.length + '건']
      };
    },
    user: c => `미분류 할 일을 영역으로 분류하라. 이미 분류된 예시를 참고해 같은 기준을 써라. 확신이 없으면 projectId 를 "" 로.
JSON: {"title": "한 문장 요약", "body": "분류 기준 한두 문장", "suggestions": [{"id": "", "projectId": "", "reason": "짧게"}]}

프로젝트:\n${JSON.stringify(c.projects)}\n\n예시:\n${JSON.stringify(c.examples)}\n\n인박스:\n${JSON.stringify(c.inbox)}`
  },

  weekly_report: {
    gather() {
      const weekAgo = Utilities.formatDate(new Date(Date.now() - 7 * 864e5), 'Asia/Seoul', 'yyyy-MM-dd');
      const pmap = {}; Store.list('projects').forEach(p => { pmap[p.id] = p; });
      const done = Store.list('tasks', t => t.status === 'done' && String(t.doneAt) >= weekAgo).filter(Areas.visible());
      const open = Store.list('tasks', t => t.status !== 'done' && t.status !== 'archived').filter(Areas.visible());
      return { context: { done: done.map(t => taskBrief(t, pmap)), open: open.map(t => taskBrief(t, pmap)) }, sources: ['tasks', weekAgo + ' 이후'] };
    },
    user: c => `주간업무 보고 초안을 프로젝트별로 써라. 각 프로젝트: 이번 주 한 일 / 다음 주 할 일 / 이슈.
JSON: {"title": "한 문장", "body": "프로젝트별 '## 이름' 아래 '- ' 목록"}
완료:${JSON.stringify(c.done)}\n미완:${JSON.stringify(c.open)}`
  },

  meeting_to_actions: {
    gather(input) { return { context: { text: input.text || '' }, sources: ['붙여넣은 회의록 ' + (input.text || '').length + '자'] }; },
    user: c => `회의록에서 액션 아이템을 뽑아라. JSON: {"title": "", "body": "- 할 일 — 담당 — 마감"}\n\n${c.text}`
  },

};

const Agent = {
  MAX_ROWS: 80,   // 한 번에 모델에 보여 주는 할 일 수

  /**
   * 사용자가 쓴 프롬프트를 지정 범위의 할 일에 적용한다 (Organize · Quick · 저장한 프롬프트 · 채팅의 "할 일 변경").
   * 시작하면 agent_runs 에 '실행 중' 줄을 남기고, 끝나면 같은 줄을 결과(또는 실패)로 바꾼다.
   */
  custom(p) {
    const runId = Runs.id(p.runId);
    const job = Lock.run(() => {
      Usage.check();   // 예산을 넘었으면 '실행 중' 줄을 남기기 전에 멈춘다
      const prepared = Agent.prepare(p);
      Runs.start(runId, { agent: 'prompt', title: p.name || 'Prompt', body: '할 일 ' + prepared.rows.length + '건으로 실행 중', runKey: String(p.runKey || '') });
      return prepared;
    });
    let out;
    try {
      out = LLM.complete(PERSONA, [{ role: 'user', content: job.user }], { json: true, agent: 'prompt', checked: true });
    } catch (e) {
      Lock.run(() => Runs.fail(runId, Util.safe(e.message || e)));
      throw e;
    }
    return Lock.run(() => Runs.finish(runId, Agent.result(p, job, out)));
  },

  /** 범위의 할 일을 고르고 모델에 보낼 글을 만든다 */
  prepare(p) {
    const pmap = {}; Store.list('projects').forEach(x => { pmap[x.id] = x; });
    const want = new Set((p.taskIds || []).map(String));
    const live = Store.list('tasks', t => t.status !== 'archived');
    let scoped = live.filter(t => want.has(String(t.id)));
    // 화면 목록과 시트가 어긋났을 때(새로고침 전) 범위를 서버에서 다시 잡는다
    if (!scoped.length && p.areaId) scoped = live.filter(t => String(t.projectId) === String(p.areaId));
    if (!scoped.length && !p.areaId) scoped = live.filter(t => t.status !== 'done');
    const changes = p.mode === 'changes';
    if (!scoped.length && !changes) throw new Error('범위에 할 일이 없음 — 새로고침 후 다시 시도');
    const rows = scoped.slice(0, Agent.MAX_ROWS).map(t => p.lean ? taskLean(t, pmap) : taskBrief(t, pmap));
    const area = p.areaId && pmap[p.areaId] ? pmap[p.areaId].name : '';
    const areas = Object.keys(pmap).map(k => pmap[k]);
    const groups = changes ? groupsByArea(live, pmap) : {};
    const dow = Brief.DOW[Number(Utilities.formatDate(new Date(), 'Asia/Seoul', 'u')) % 7];
    // addOnly (일단 적기): 새 할 일만 만든다. 기존 할 일은 중복을 가리는 데만 쓰므로 짧은 모양으로 보내고, 답에서 빈 칸을 빼게 해 답을 짧게 한다
    const format = changes && p.addOnly ? `JSON: {"title": "한 문장 요약", "body": "", "changes": [
  {"op": "add", "title": "", "area": "<영역 이름>", "group": "", "priority": 2, "start": "YYYY-MM-DD", "due": "YYYY-MM-DD", "status": "doing"}
]}
area 는 [영역 목록]의 이름을 그대로 쓴다(지시가 허락할 때만 새 이름).
값이 없는 필드는 넣지 않는다 (priority 1, status todo 도 넣지 않는다). body 는 지시대로 짧게.`
      : changes && p.lean ? `JSON: {"title": "한 문장 요약", "body": "", "changes": [
  {"op": "update", "id": "<기존 id>", "title": "", "area": "<영역 이름>", "group": "", "priority": 2},
  {"op": "delete", "id": "<기존 id>"}
]}
id 는 목록에 있는 값만 쓴다. 바뀌지 않는 필드는 넣지 않는다.`
      : changes ? `JSON: {"title": "한 문장 요약", "body": "무엇을 왜 바꾸는지 짧게", "changes": [
  {"op": "update", "id": "<기존 id>", "title": "", "area": "<영역 이름>", "status": "todo|doing|hold|done", "start": "YYYY-MM-DD", "due": "YYYY-MM-DD", "priority": 1, "group": ""},
  {"op": "add", "title": "", "area": "<영역 이름>", "status": "todo", "start": "YYYY-MM-DD", "due": "YYYY-MM-DD", "priority": 1, "group": ""},
  {"op": "delete", "id": "<기존 id>"}
]}
area 는 아래 [영역 목록]의 이름을 그대로 쓴다(지시가 허락할 때만 새 이름). start 는 시작일, due 는 마감일(둘 다 선택). update 에는 바뀌는 필드만 넣어라. id 는 반드시 목록에 있는 값만 쓴다. priority 는 1~3 정수.`
      : 'JSON: {"title": "한 문장 요약", "body": "지시의 출력 형식대로 쓴 본문"}';
    const user = `오늘은 ${Util.today()} (${dow}요일).${area ? ' 영역: ' + area + '.' : ''}
아래 지시를 할 일 목록에 적용해서 답하라. 사실만 쓰고, 목록이나 지시에 없는 일을 지어내지 마라.
${format}

[지시]
${p.body}

[영역 목록]
${areas.length ? areas.map(a => String(a.name)).join(', ') : '(아직 없음)'}
${changes ? `
[그룹 목록] 영역별로 이미 쓰고 있는 그룹 이름
${Object.keys(groups).map(a => a + ': ' + groups[a].join(', ')).join('\n') || '(아직 없음)'}
` : ''}
[할 일 ${rows.length}건]${p.lean ? ' ' + LEAN_LEGEND : ''}
${JSON.stringify(rows)}`;
    const areaOf = {}; scoped.forEach(t => { areaOf[t.id] = pmap[t.projectId] ? String(pmap[t.projectId].name) : '미분류'; });
    return { user, rows, areas, groups, areaOf, changes, taskIds: scoped.map(t => String(t.id)) };
  },

  /** 모델의 답을 agent_runs 에 저장할 모양으로 다듬는다 */
  result(p, job, out) {
    let parsed;
    try { parsed = Util.json(out.text); } catch (e) { parsed = { title: p.name, body: out.text }; }
    const known = new Set(job.taskIds);
    const list = job.changes && Array.isArray(parsed.changes)
      ? parsed.changes.filter(c => c && (c.op === 'add' ? c.title : known.has(String(c.id)))).map(c => Agent.cleanChange(c, job.areas, !!p.lockArea, job.groups, job.areaOf))
      : null;
    return {
      agent: 'prompt', title: parsed.title || p.name || 'Prompt', body: parsed.body || '',
      payload: list ? { changes: list, taskIds: job.taskIds, instruction: String(p.instruction || p.body || '').slice(0, 6000) } : '',
      sources: [(p.name || 'prompt'), '할 일 ' + job.rows.length + '건', '생성 ' + Utilities.formatDate(new Date(), 'Asia/Seoul', 'HH:mm'), out.model], model: out.model
    };
  },

  /** 모델이 낸 변경 하나를 화면이 쓰는 모양으로: 영역 이름 → id(없는 이름은 새 영역), 그룹은 이미 있는 이름으로, 우선순위 1~3, 빈 칸 제거 */
  cleanChange(c, areas, lockArea, groups = {}, areaOf = {}) {
    const name = lockArea ? '' : String(c.area || '').trim();   // lockArea: 한 영역 안에서 돌린 요청은 할 일을 다른 영역으로 옮기지 않는다
    const area = name || areaOf[c.id] || '';
    const o = { op: c.op, id: c.id, title: c.title, status: c.status, start: c.start, due: c.due, group: sameGroup(c.group, groups[area] || []) };
    if (name && name !== '미분류') {
      const hit = areas.find(a => String(a.name).trim().toLowerCase() === name.toLowerCase());
      if (hit) o.projectId = hit.id; else o.newArea = name.slice(0, 30);
    }
    if (c.priority != null) o.priority = Math.min(3, Math.max(1, Number(c.priority) || 1));
    Object.keys(o).forEach(k => { if (o[k] === undefined || o[k] === null || o[k] === '') delete o[k]; });
    return o;
  },

  run(name, input, auto) {
    const def = AGENTS[name];
    if (!def) throw new Error('Unknown agent: ' + name);
    const { context, sources } = Lock.run(() => def.gather(input || {}));
    const out = LLM.complete(PERSONA, [{ role: 'user', content: def.user(context) }], { json: true, auto: !!auto, agent: name });
    let parsed;
    try { parsed = Util.json(out.text); } catch (e) { parsed = { title: name, body: out.text }; }
    const payload = parsed.suggestions ? { suggestions: parsed.suggestions.filter(s => s && s.id && s.projectId) } : '';
    return Lock.run(() => Store.upsert('agent_runs', {
      agent: name, title: parsed.title || name, body: parsed.body || '', payload,
      sources: sources.concat(['생성 ' + Utilities.formatDate(new Date(), 'Asia/Seoul', 'HH:mm'), out.model]), model: out.model, dismissed: false
    }));
  },

  chat(message, history) {
    const snapshot = Lock.run(() => {
      const pmap = {}; Store.list('projects').forEach(p => { pmap[p.id] = p; });
      return { tasks: Store.list('tasks', t => t.status !== 'archived' && t.status !== 'done').filter(Areas.visible()).map(t => taskBrief(t, pmap)) };
    });
    const system = PERSONA.replace('반드시 JSON 으로만 답한다.', '평문으로 짧게 답한다.') + `\n\n현재 데이터:\n${JSON.stringify(snapshot)}`;
    return LLM.complete(system, history.concat([{ role: 'user', content: message }]), { agent: 'chat' }).text;
  }
};

// ===================== Runs.gs =====================
/**
 * Runs — 에이전트 실행의 진행 상태를 agent_runs 탭에 남긴다.
 * 시작할 때 'running' 줄을 쓰고 끝나면 같은 줄을 결과로 바꾼다. 상태가 브라우저가 아니라 시트에 있으므로
 * 다른 PC·다른 탭에서 열어도 "지금 돌고 있음"이 보이고, 같은 요청을 또 보내지 않는다.
 */
const Runs = {
  KEEP: 60,                    // 화면에 보내는 최근 기록 수
  STALE_MS: 7 * 60 * 1000,     // 실행 한도(6분)를 넘기고도 running 이면 끝내 답하지 못한 실행으로 본다
  ID: /^run_[A-Za-z0-9]{6,40}$/,

  /** 화면이 정한 id 를 쓴다 (그래야 화면의 진행 표시와 시트의 줄이 같은 것이 된다). 형식이 다르면 새로 만든다 */
  id(wanted) { return Runs.ID.test(String(wanted || '')) ? String(wanted) : 'run_' + Util.id(); },

  start(id, run) {
    return Store.upsert('agent_runs', Object.assign({ id, state: 'running', startedAt: Date.now(), body: '', sources: [], payload: '', model: '', dismissed: false }, run));
  },
  finish(id, result) { return Store.upsert('agent_runs', Object.assign({ id, state: '', dismissed: false }, result)); },
  /** 실패로 표시한다. 그사이 사용자가 그 줄을 지웠으면 다시 만들지 않는다 */
  fail(id, message) { return Store.get('agent_runs', id) ? Store.upsert('agent_runs', { id, state: 'failed', body: String(message) }) : null; },

  /** 최근 기록. 답 없이 멈춘 실행은 여기서 실패로 정리한다 */
  recent() {
    const now = Date.now();
    Store.list('agent_runs', r => r.state === 'running' && now - (Number(r.startedAt) || 0) > Runs.STALE_MS)
      .forEach(r => Runs.fail(r.id, '응답 없이 끝남 — 다시 시도'));
    return Store.list('agent_runs').slice(-Runs.KEEP);
  }
};

const Calendar = {
  todayEvents() {
    try {
      const start = new Date(); start.setHours(0, 0, 0, 0);
      const end = new Date(start); end.setDate(end.getDate() + 1);
      return CalendarApp.getDefaultCalendar().getEvents(start, end).map(e => ({
        title: e.getTitle(), start: Utilities.formatDate(e.getStartTime(), 'Asia/Seoul', 'HH:mm'), end: Utilities.formatDate(e.getEndTime(), 'Asia/Seoul', 'HH:mm')
      }));
    } catch (e) { return []; }
  }
};

// ===================== Triggers.gs =====================
/**
 * Triggers — 자동 실행. 편집기에서 installTriggers 를 한 번 실행하면 등록된다.
 *  - 평일 08:00 아침 브리핑, 금 17:00 주간 리포트 (AI 사용, 예산 넘으면 건너뜀) — 앱의 Agent 노트로 남는다
 * 하루 브리핑 메일(jobEmailBriefing)은 여기가 아니라 각자 앱의 Settings 에서 켠다.
 */

/**
 * 예전 버전이 계정마다 깔아 둔 10분 동기화 트리거를 지운다 (bootstrap 때 계정당 한 번).
 * 남아 있으면 없는 함수를 계속 부르면서 실패 메일이 온다.
 */
function cleanupSyncTriggers() {
  const mine = PropertiesService.getUserProperties();
  if (mine.getProperty('TRIGGERS_V') === 'none') return;
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'jobSyncTasks').forEach(t => ScriptApp.deleteTrigger(t));
  mine.setProperty('TRIGGERS_V', 'none');
}

/** 아직 다시 접속하지 않은 계정의 옛 트리거가 오류를 내지 않도록 남겨 둔 빈 함수. 아무 일도 하지 않는다. */
function jobSyncTasks() {}

function installTriggers() {
  removeTriggers();
  PropertiesService.getUserProperties().setProperty('TRIGGERS_V', 'none');
  ScriptApp.newTrigger('jobMorningBriefing').timeBased().everyDays(1).atHour(8).nearMinute(0).inTimezone('Asia/Seoul').create();
  ScriptApp.newTrigger('jobWeeklyReport').timeBased().onWeekDay(ScriptApp.WeekDay.FRIDAY).atHour(17).inTimezone('Asia/Seoul').create();
  Lock.run(() => Settings.syncMailTrigger(true));   // removeTriggers 가 지운 내 브리핑 메일 트리거를 설정대로 되살린다
  return ScriptApp.getProjectTriggers().map(t => t.getHandlerFunction());
}

/**
 * 소유자용 — 사용자별 시트로 바뀌면서 빈 시트가 새로 생겼을 때, 예전 시트(스크립트 속성 INKWELL_SHEET_ID)를 내 시트로 되돌린다.
 * 편집기에서 한 번 실행. 새로 생겼던 빈 시트는 이름을 바꿔 두니 드라이브에서 지우면 됨.
 */
function claimExistingSheet() {
  const old = PropertiesService.getScriptProperties().getProperty('INKWELL_SHEET_ID');
  if (!old) throw new Error('스크립트 속성 INKWELL_SHEET_ID 가 없음');
  const mine = PropertiesService.getUserProperties();
  const cur = mine.getProperty('CELLO_SHEET_ID') || mine.getProperty('INKWELL_SHEET_ID');
  if (cur && cur !== old) { try { SpreadsheetApp.openById(cur).rename('Cello DB (empty — delete me)'); } catch (e) {} }
  mine.setProperty('CELLO_SHEET_ID', old);
  const ss = SpreadsheetApp.openById(old);
  console.log('내 시트로 설정: ' + ss.getName() + ' / ' + ss.getUrl());
  return ss.getUrl();
}

function removeTriggers() { ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t)); }

function jobMorningBriefing() {
  const day = new Date().getDay();
  if (day === 0 || day === 6) return;
  safeAuto(() => Agent.run('morning_briefing', {}, true));
}

function jobWeeklyReport() { safeAuto(() => Agent.run('weekly_report', {}, true)); }

function safeAuto(fn) {
  try { fn(); } catch (e) {
    Lock.run(() => Store.upsert('agent_runs', { agent: 'system', title: '자동 실행 건너뜀', body: Util.safe(e.message || e), sources: ['usage 시트', Util.today()], model: '-', dismissed: false }));
  }
}

/** 처음 한 번: 시트 준비 + 권한 승인 (AI 안 씀) */
function setup() {
  return Lock.run(() => {
    Store.ensureAll();
    const open = Store.list('tasks', t => t.status !== 'done' && t.status !== 'archived');
    console.log('시트 준비 완료 — 열린 할 일 ' + open.length + '건');
    return { tasks: open.length };
  });
}

/** Gemini 연결 확인 */
function smokeTest() {
  Lock.run(() => Store.ensureAll());
  const note = Agent.run('morning_briefing', {});
  console.log(JSON.stringify(note, null, 2));
  return note;
}
// ===================== BriefArt.gs =====================
/**
 * 하루 브리핑 메일 맨 위에 들어가는 그림 (소개 페이지 첫 장면의 유리 C 로고와 방울을 카드 바탕색(Brief.CARD) 위에 찍은 것, JPEG 1120×348, 로고는 폭의 40% 크기로 가운데).
 * 메일은 바깥 주소의 그림을 막는 경우가 많아서 그림을 메일 안에 함께 실어 보낸다 (Brief.send 의 inlineImages).
 * 그림을 바꾸려면 build-intro.sh 가 만든 소개 페이지에서 다시 찍어 이 값을 통째로 바꾼다.
 */
const BRIEF_ART = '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';