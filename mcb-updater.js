/*
 * mcb-updater: the panel the bookmark opens inside a logged-in MyClassBoard (MCB) page.
 * It talks only to the MCB site it is opened on, with the teacher's own session.
 * Nothing is stored, and nothing is sent anywhere else.
 */
(function () {
  'use strict';
  if (window.__mcbUpdater) { window.__mcbUpdater.toggle(); return; }

  const script = document.currentScript;
  const BASE = script && script.src ? script.src.replace(/[^/]*(\?.*)?$/, '') : '';
  const fakeApi = window.MCB_UPDATER_FAKE_API || null; // set only by test/harness.html
  const onLocalTest = /^(localhost|127\.0\.0\.1)$/.test(location.hostname); // no MCB login exists there
  if (!fakeApi && !onLocalTest && !/(^|\.)myclassboard\.com$/i.test(location.hostname)) {
    alert('Open this bookmark on your MyClassBoard page, after you log in.');
    return;
  }

  const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
  const sleep = (ms) => new Promise((done) => setTimeout(done, ms));

  // ---------- MCB calls ----------
  //
  // Two MCB pages are supported, and each has one api object, so the rest of the panel does not care how MCB works.
  // Both have:
  //   listBranches()                  -> [{id, name}]
  //   listClasses(branchId)           -> [{id, name}]
  //   listSections(branchId, classId) -> [{id, name}]
  //   listExams({branchId, classId, termId}) -> [{id, name, label}]   an examination, or an evaluation such as PA III
  //   listSubjects({branchId, classId, examId, sectionId}) -> [{id, name, max}]   max = null when not known yet
  //   getRoster(ctx)                  -> {students: [{code, name}], subjects: [{id, max}], problems, gradeOnly}
  //   getSection(ctx)                 -> the same with everything an upload needs, and saved: {subjectId: Map | null}
  //   uploadMarks(ctx, subject, students, marks) -> resolves when MCB took the file; throws MCB's message if not
  //   readSaved(ctx, info)            -> {subjectId: Map(code -> mark), or null when MCB's screen was not understood}
  // Scholastic Tests also has listTerms(branchId, classId) and listTests(ctx, subjectId).
  // ctx = {branchId, classId, className, termId, examId, examName, sectionId, sectionName, subjects: [...]}
  // problems = {subjectId: why this subject cannot be uploaded for this section}

  const LOST = 'MCB did not answer as expected. Your login may have ended: reload the MCB page, log in, and click the bookmark again.';
  const enc = encodeURIComponent;
  const query = (path, params) => path + '?' + Object.keys(params).map((k) => k + '=' + enc(params[k])).join('&');

  async function request(path, options) {
    const init = { method: 'POST', credentials: 'same-origin', headers: { 'X-Requested-With': 'XMLHttpRequest' } };
    if (options && options.method) init.method = options.method;
    if (options && options.form) init.body = new URLSearchParams(options.form);
    if (options && options.body) init.body = options.body;
    let response;
    try { response = await fetch(path, init); } catch (e) { throw new Error(LOST); }
    if (!response.ok) throw new Error('MCB answered with an error (' + response.status + ') for ' + path.split('?')[0] + '.');
    return response.text();
  }
  async function json(path, options) {
    const text = await request(path, options);
    try { return JSON.parse(text); } catch (e) { throw new Error(LOST); }
  }

  // The requests of MCB's "Bulk Upload Marks/Grades" page (see README, "MCB endpoints").
  function createOtherExamsApi() {
    let ids = null; // {orgId, branchId, academicYearId}, read once from MCB's Other Exams dashboard
    const sectionsOf = new Map(); // 'branchId|classId' -> sections, so the list is asked for once

    async function start() {
      if (ids) return ids;
      const page = await request('/Examination/OtherExaminationsDashboard/?X-Requested-With=XMLHttpRequest&_=' + Date.now(), { method: 'GET' });
      const found = window.McbCore.parseDashboardIds(page);
      if (!found.orgId || !found.academicYearId) throw new Error(LOST);
      ids = found;
      return ids;
    }

    const api = {
      async listBranches() {
        const { orgId } = await start();
        return window.McbCore.parseBranches(await json('/MasterData/GetBranchLocationsForSearchForstudent', { form: { OrganisationID: orgId } }));
      },
      async listClasses(branchId) {
        return window.McbCore.parseClasses(await json('/AzureClass/GetClassesbyAzure', { form: { BranchID: branchId } }));
      },
      async listSections(branchId, classId) {
        const key = branchId + '|' + classId;
        if (!sectionsOf.has(key)) {
          const { academicYearId } = await start();
          sectionsOf.set(key, window.McbCore.parseSections(await json('/AzureClass/GetSectionsbyAzure?ClassID=' + enc(classId) +
            '&BranchID=' + enc(branchId) + '&AcademicYearID=' + enc(academicYearId))));
        }
        return sectionsOf.get(key);
      },
      async listExams({ branchId, classId }) {
        // MCB lists examinations per section; the first section stands for the class.
        const { academicYearId } = await start();
        const sections = await api.listSections(branchId, classId);
        if (!sections.length) return [];
        return window.McbCore.parseExams(await json('/Examination/GetExamsByBranchSectionByAcademicYearID', {
          form: { classId, BranchSectionID: sections[0].id, AcademicYearID: academicYearId, BranchID: branchId },
        }));
      },
      async listSubjects(pick) {
        const list = window.McbCore.parseSubjectList(await json('/Examination/GetSubjectsByExaminationByBranchID?ExaminationId=' +
          enc(pick.examId) + '&ClassID=' + enc(pick.classId) + '&BranchID=' + enc(pick.branchId)));
        if (!list.length) return [];
        // The maximum marks only come with a section's student list.
        const sections = await api.listSections(pick.branchId, pick.classId);
        const info = sections.length
          ? await api.getSection({ branchId: pick.branchId, examId: pick.examId, sectionId: sections[0].id, subjects: list })
          : { subjects: [] };
        return list.map((s) => {
          const live = info.subjects.find((x) => x.id === s.id);
          return { id: s.id, name: s.name, max: live && live.max > 0 ? live.max : null };
        });
      },
      async getSection(ctx) {
        const { academicYearId } = await start();
        return window.McbCore.parseSectionInfo(await json('/Examination/GetStrudents', {
          form: {
            chksub: window.McbCore.studentsQuerySubjects(ctx.subjects), ExaminationId: ctx.examId,
            BranchSectionID: ctx.sectionId, AcademicYearID: academicYearId, BranchID: ctx.branchId,
          },
        }));
      },
      getRoster: (ctx) => api.getSection(ctx),
      readSaved: async (ctx) => (await api.getSection(ctx)).saved,
      async uploadMarks(ctx, subject, students, marks) {
        const { academicYearId } = await start();
        const data = new FormData();
        const csv = window.McbCore.buildMcbCsv(subject, students, marks);
        data.append('FileUpload2', new Blob([csv], { type: 'text/csv' }), 'BulkUploadExamMarks.csv');
        const fields = window.McbCore.uploadFields(Object.assign({}, ctx, { academicYearId }), subject);
        Object.keys(fields).forEach((name) => data.append(name, fields[name]));
        const outcome = window.McbCore.uploadOutcome(await json('/Examination/SaveBulkExaminationMarksTosheet', { body: data }));
        if (!outcome.ok) throw new Error('MCB did not take the file. ' + (outcome.message || 'It gave no reason.'));
      },
    };
    return api;
  }

  // The requests of MCB's "Scholastic Test Marks Entry" page (see README, "MCB endpoints").
  function createTestsApi() {
    let page = null; // what core.parseTestsPage read from the page
    const sectionsOf = new Map();
    const core = () => window.McbCore;

    async function start() {
      if (page) return page;
      const found = core().parseTestsPage(await request('/GradeBook/TestMarksEntryCreation/?X-Requested-With=XMLHttpRequest&_=' + Date.now(), { method: 'GET' }));
      if (!found) throw new Error(LOST);
      if (found.locked) throw new Error('MCB has locked this academic year, so marks cannot be changed.');
      page = found;
      return page;
    }
    /** The lists MCB answers with are arrays; anything else (an error text, a login page) must not read as "none". */
    async function list(path, options) {
      const answer = await json(path, options);
      if (!Array.isArray(answer)) throw new Error(LOST);
      return answer;
    }
    async function marksFile(ctx, subject, testId) {
      const made = await json(query('/GradeBook/Download_StuTestNameResult', core().testFileQuery(ctx, subject, testId)));
      if (!made || String(made.bit) !== '1') return { problem: (made && made.msg) || 'MCB has no students for this test.' };
      return { csv: core().parseTestCsv(await request(query('/GradeBook/DownloadTestMarksCsv', {
        path: made.FilePath, filename: made.Filename, folder: made.folder,
      }), { method: 'GET' })) };
    }
    /** MCB's "View Marks" screen as plain cells. DOMParser neither runs scripts nor loads anything. */
    async function viewMarks(ctx, subject, live, codes) {
      let html;
      try {
        html = await request(query('/GradeBook/StuListMarksViewManually', core().testViewQuery(ctx, subject, live.testId)));
      } catch (e) { return { marks: null, titles: [] }; }
      const doc = new DOMParser().parseFromString(html, 'text/html');
      const cellText = (cell) => {
        const box = cell.querySelector('select, input:not([type=hidden]):not([type=checkbox])');
        if (!box) return cell.textContent;
        if (box.tagName === 'INPUT') return box.getAttribute('value') || '';
        const option = box.querySelector('option[selected]');
        return option ? option.textContent : '';
      };
      const tables = [...doc.querySelectorAll('table')].map((table) => [...table.rows].map((row) => [...row.cells].map((cell) => (
        { text: cellText(cell), span: cell.colSpan, head: cell.tagName === 'TH' }))));
      return core().readViewMarks(tables, codes, live.testName);
    }
    async function liveSubjects(ctx, full) {
      await start(); // refuses a locked academic year on the upload tab too
      const info = { students: [], subjects: [], problems: {}, saved: {}, gradeOnly: false, titles: [] };
      const byCode = new Map();
      for (const subject of ctx.subjects) {
        const test = core().findTest(await api.listTests(ctx, subject.id), subject);
        if (!test) { info.problems[subject.id] = 'MCB has no open test "' + subject.testName + '" for ' + subject.name + ' here.'; continue; }
        const live = { id: subject.id, name: subject.name, max: test.max, testId: test.id, testName: test.name };
        const file = await marksFile(ctx, subject, test.id);
        if (file.problem) { info.problems[subject.id] = subject.name + ': ' + file.problem; continue; }
        live.csv = file.csv;
        live.codes = new Set(file.csv.rows.map((r) => r.code));
        file.csv.rows.forEach((r) => { if (!byCode.has(r.code)) byCode.set(r.code, { code: r.code, name: r.name }); });
        if (full) {
          const screen = core().parseUploadScreen(await request(query('/GradeBook/UploadStuListMarksEntryManually', core().testScreenQuery(ctx, subject, test.id))));
          if (!screen) throw new Error(LOST);
          if (screen.blocked) info.problems[subject.id] = subject.name + ': ' + screen.blocked;
          else if (screen.title !== live.csv.title) info.problems[subject.id] = subject.name + ': MCB\'s marks file is for "' + live.csv.title + '", not "' + screen.title + '".';
          const seen = await viewMarks(ctx, subject, live, [...live.codes]);
          info.saved[subject.id] = seen.marks;
          if (!seen.marks) info.titles.push(...seen.titles);
        }
        info.subjects.push(live);
      }
      info.students = [...byCode.values()];
      return info;
    }

    const api = {
      async listBranches() {
        const { branchId } = await start();
        const all = core().parseBranches(await json('/MasterData/GetBranchLocationsForSearchForstudent?OrganisationID='));
        return branchId ? all.filter((b) => b.id === branchId) : all;
      },
      listClasses: async (branchId) => core().parseClasses(await list('/AzureClass/GetClassesbyAzure?BranchID=' + enc(branchId))),
      async listSections(branchId, classId) {
        const key = branchId + '|' + classId;
        if (!sectionsOf.has(key)) {
          sectionsOf.set(key, core().parseSections(await list(query('/AzureClass/GetSectionsbyAzure', { ClassID: classId, BranchID: branchId }))));
        }
        return sectionsOf.get(key);
      },
      listTerms: async (branchId, classId) => core().parseOptions(await list(query('/GradeBook/GetAcademicPlaningTerms', { ClassID: classId, BranchID: branchId }))),
      async listExams({ branchId, classId, termId }) {
        const found = core().parseOptions(await list(query('/CCE/GetCCEEvaluations', {
          ClassID: classId, BranchID: branchId, AcademicPlaningTermID: String(termId).split('-')[1],
        })));
        return found.filter((e) => e.name !== 'Spectrometer'); // MCB enters that one on a different screen
      },
      async listSubjects({ branchId, classId }) {
        const { assignedOnly } = await start();
        const found = core().parseTestSubjects(await json('/Subject/' + (assignedOnly
          ? 'BindSubjectsForIsAllowMarks_SubjectsGrouping_New' : 'GetAccessLevelWiseSubjects_Test_SubjectsGrouping_New'), {
          form: { ClassID: classId, BranchID: branchId, BranchSectionID: '0' },
        }));
        return found.map((s) => ({ id: s.id, name: s.name, max: null }));
      },
      listTests: async (ctx, subjectId) => core().parseTests(await list('/GradeBook/GetClassCCEScholasticTestsData', { form: core().testListForm(ctx, subjectId) })),
      getRoster: (ctx) => liveSubjects(ctx, false),
      getSection: (ctx) => liveSubjects(ctx, true),
      async uploadMarks(ctx, subject, students, marks) {
        const file = core().fillTestCsv(subject.csv, marks);
        if (file.missing.length) throw new Error('MCB\'s ' + subject.name + ' file has no line for ' + file.missing.join(', ') + '.');
        const data = new FormData();
        data.append('FileID', new Blob([file.text], { type: 'text/csv' }), 'ScholasticTestMarks_' + subject.name.replace(/[^A-Za-z0-9]+/g, '_') + '.csv');
        const fields = core().testUploadFields(ctx, subject, subject.testId);
        Object.keys(fields).forEach((name) => data.append(name, fields[name]));
        const outcome = core().testUploadOutcome(await json('/GradeBook/UploadBulkTestMarks', { body: data }));
        if (!outcome.ok) throw new Error('MCB did not take the ' + subject.name + ' file. ' + (outcome.message || 'It gave no reason.'));
      },
      async readSaved(ctx, info) {
        const saved = {};
        for (const subject of ctx.subjects) {
          const live = info.subjects.find((x) => x.id === subject.id);
          const seen = await viewMarks(ctx, subject, live, [...live.codes]);
          saved[subject.id] = seen.marks;
          if (!seen.marks) info.titles.push(...seen.titles);
        }
        return saved;
      },
    };
    return api;
  }

  const MODULES = [
    { id: 'tests', label: 'Scholastic Tests (Grade Book)', examLabel: 'Evaluation', create: createTestsApi },
    { id: 'otherExams', label: 'Other Exams', examLabel: 'Examination', create: createOtherExamsApi },
  ];
  const apis = {};
  function apiOf(moduleId) {
    const mod = MODULES.find((m) => m.id === moduleId);
    if (!mod) throw new Error('This sheet was made by a newer version of the updater. Reload the MCB page and click the bookmark again.');
    if (!apis[moduleId]) apis[moduleId] = fakeApi ? fakeApi[moduleId] : mod.create();
    return apis[moduleId];
  }

  // ---------- loading the two libraries ----------

  function loadScript(url) {
    return new Promise((resolve, reject) => {
      const tag = document.createElement('script');
      tag.src = url;
      tag.onload = resolve;
      tag.onerror = () => reject(new Error('Could not load ' + url));
      document.head.appendChild(tag);
    });
  }

  async function loadLibraries() {
    // A page with an AMD loader would take the libraries for its own modules, so hide it while they load.
    const amd = window.define;
    if (typeof amd === 'function' && amd.amd) window.define = undefined;
    try {
      if (!window.ExcelJS) await loadScript(BASE + 'vendor/exceljs.min.js');
      if (!window.McbCore) await loadScript(BASE + 'core.js?v=' + Date.now());
    } finally {
      if (amd) window.define = amd;
    }
  }

  // ---------- tiny DOM helpers (all text goes in as text, never as HTML) ----------

  function el(tag, props, ...kids) {
    const node = document.createElement(tag);
    Object.entries(props || {}).forEach(([key, value]) => {
      if (key === 'class') node.className = value;
      else if (key.startsWith('on')) node.addEventListener(key.slice(2), value);
      else if (key in node) node[key] = value;
      else node.setAttribute(key, value);
    });
    kids.flat().forEach((kid) => { if (kid != null && kid !== false) node.append(kid); });
    return node;
  }

  function say(box, text, kind) {
    box.className = 'status ' + (kind || '');
    box.textContent = text || '';
  }

  function saveFile(name, blob) {
    const url = URL.createObjectURL(blob);
    const link = el('a', { href: url, download: name });
    document.body.appendChild(link);
    link.click();
    link.remove();
    setTimeout(() => URL.revokeObjectURL(url), 10000);
  }

  const CSS = `
    :host { all: initial; }
    * { box-sizing: border-box; }
    [hidden] { display: none !important; }
    .panel { position: fixed; top: 0; right: 0; width: 440px; max-width: 100vw; height: 100vh; z-index: 2147483647;
      display: flex; flex-direction: column; background: #fff; color: #1c2430; border-left: 1px solid #c9d1dc;
      box-shadow: -6px 0 24px rgba(20, 30, 50, .18); font: 14px/1.45 system-ui, -apple-system, "Segoe UI", sans-serif; }
    header { display: flex; align-items: center; gap: 8px; padding: 12px 14px; background: #12233f; color: #fff; }
    header b { font-size: 15px; } header small { opacity: .7; flex: 1; }
    header button { background: none; border: 0; color: #fff; font-size: 20px; cursor: pointer; line-height: 1; }
    nav { display: flex; border-bottom: 1px solid #dde3ea; }
    nav button { flex: 1; padding: 10px 6px; border: 0; background: #f3f6fa; cursor: pointer; font: inherit; color: #45536a;
      border-bottom: 3px solid transparent; }
    nav button.on { background: #fff; color: #12233f; font-weight: 600; border-bottom-color: #1565d8; }
    main { flex: 1; overflow: auto; padding: 14px; }
    label.field { display: block; margin-bottom: 10px; font-weight: 600; font-size: 12px; color: #45536a; }
    select, input[type=text], input[type=url], input[type=number] { display: block; width: 100%; margin-top: 3px; padding: 7px 8px;
      border: 1px solid #b9c3d0; border-radius: 6px; font: inherit; font-weight: 400; color: inherit; background: #fff; }
    .subject { border: 1px solid #dde3ea; border-radius: 6px; padding: 8px 10px; margin-bottom: 8px; }
    .subject label { font-weight: 600; } .subject input[type=number] { margin-top: 6px; }
    .subject label.splitline { display: block; font-weight: 400; font-size: 13px; margin-top: 6px; }
    .picks { max-height: 150px; overflow: auto; columns: 2; margin-top: 4px; } .picks label { display: block; font-size: 13px; }
    .box { padding: 6px 10px; margin-bottom: 10px; } .box summary { padding: 0; font-size: 13px; }
    .parts { margin-top: 6px; padding: 8px 8px 6px; background: #f3f6fa; border-radius: 6px; }
    .partrow { display: grid; grid-template-columns: 1fr 84px 58px; gap: 6px; align-items: center; margin-bottom: 6px; }
    .partrow.head { font-size: 12px; font-weight: 600; color: #5c6b82; margin-bottom: 3px; }
    .subject .partrow input { margin-top: 0; }
    .hint { font-size: 12px; color: #5c6b82; margin-top: 4px; } .hint.bad { color: #b3261e; } .hint.good { color: #1a7f37; }
    button.go { padding: 9px 14px; border: 0; border-radius: 6px; background: #1565d8; color: #fff; font: inherit; font-weight: 600; cursor: pointer; }
    button.go:disabled { background: #9db3d3; cursor: default; }
    button.plain { background: none; border: 0; color: #1565d8; cursor: pointer; font: inherit; padding: 0; text-decoration: underline; }
    .status { margin: 10px 0; min-height: 1.4em; white-space: pre-wrap; } .status.bad { color: #b3261e; } .status.good { color: #1a7f37; }
    .or { text-align: center; color: #7a8799; font-size: 12px; margin: 8px 0; }
    h3 { margin: 14px 0 6px; font-size: 14px; }
    details { border: 1px solid #dde3ea; border-radius: 6px; margin-bottom: 6px; }
    summary { padding: 8px 10px; cursor: pointer; display: flex; gap: 8px; align-items: center; flex-wrap: wrap; }
    summary b { flex: 0 0 auto; } summary .state { flex: 1 1 100%; font-size: 12px; }
    .tag { font-size: 12px; padding: 1px 7px; border-radius: 10px; background: #e8eef7; color: #2a3b55; }
    .tag.bad { background: #fde7e5; color: #b3261e; } .tag.warn { background: #fff1cc; color: #7a5200; } .tag.good { background: #dff3e4; color: #1a7f37; }
    .body { padding: 0 10px 8px; font-size: 13px; } .body p { margin: 6px 0 2px; font-weight: 600; }
    .body ul { margin: 0; padding-left: 18px; } .body li.bad { color: #b3261e; }
    .row { display: flex; gap: 12px; align-items: center; margin-top: 10px; flex-wrap: wrap; }
  `;

  // ---------- the panel ----------

  function start() {
    const core = window.McbCore;
    const host = el('div', { id: 'mcb-updater' });
    const shadow = host.attachShadow({ mode: 'open' });
    shadow.append(el('style', {}, CSS));

    const log = [];
    const note = (text) => log.push(new Date().toISOString() + '  ' + text);

    /** "PHYSICS, CHEMISTRY (Test - 1)": which tests a sheet is for. Other Exams has no test names. */
    function subjectsText(list) {
      const tests = [...new Set(list.map((s) => s.testName || ''))];
      if (tests.length === 1) return list.map((s) => s.name).join(', ') + (tests[0] ? ' (' + tests[0] + ')' : '');
      return list.map((s) => s.name + ' (' + s.testName + ')').join(', ');
    }

    // ----- tab 1: make template -----
    const lists = { branches: [], classes: [], terms: [], exams: [], sections: [] };
    let subjects = [];
    let mod = MODULES[0];
    let api = null;
    const moduleSel = el('select', { onchange: () => step(onModule) },
      MODULES.map((m) => el('option', { value: m.id }, m.label)));
    const branchSel = el('select', { onchange: () => step(onBranch) });
    const classSel = el('select', { onchange: () => step(onClass) });
    const termSel = el('select', { onchange: () => step(onTerm) });
    const termField = el('label', { class: 'field' }, 'Term', termSel);
    const examSel = el('select', { onchange: () => step(onExam) });
    const examLabel = el('span');
    const retryBtn = el('button', { class: 'plain', hidden: true, onclick: () => step(onModule) }, 'Try again');
    const sectionCount = el('summary');
    const sectionTicks = el('div', { class: 'picks' });
    const sectionBox = el('details', { class: 'box', hidden: true }, sectionCount,
      el('div', { class: 'row' },
        el('button', { class: 'plain', onclick: () => tickSections(true) }, 'Tick all'),
        el('button', { class: 'plain', onclick: () => tickSections(false) }, 'Tick none')),
      sectionTicks);
    const subjectBox = el('div');
    const tStatus = el('div', { class: 'status' });
    const makeBtn = el('button', { class: 'go', onclick: () => guard(tStatus, makeTemplate, makeBtn) }, 'Download template');

    function fillSelect(select, items, placeholder) {
      select.replaceChildren(el('option', { value: '' }, placeholder), ...items.map((i) => el('option', { value: String(i.id) }, i.label || i.name)));
    }
    const chosen = (select, items) => items.find((i) => String(i.id) === select.value) || null;

    // Runs one picker step. A list or an error that arrives after a newer choice was made is dropped: every step
    // gets mine(), which is false once another step has started.
    let turn = 0;
    function step(work) {
      turn += 1;
      const now = turn;
      const mine = () => now === turn;
      say(tStatus, '');
      return guard(tStatus, async () => {
        try { await work(mine); } catch (error) { if (mine()) throw error; }
      });
    }

    function clearFrom(step) {
      const steps = ['class', 'term', 'exam', 'subjects'];
      steps.slice(steps.indexOf(step)).forEach((s) => {
        if (s === 'class') { fillSelect(classSel, [], 'Choose a branch first'); showSections([]); }
        if (s === 'term') fillSelect(termSel, [], 'Choose a class first');
        if (s === 'exam') fillSelect(examSel, [], mod.id === 'tests' ? 'Choose a term first' : 'Choose a class first');
        if (s === 'subjects') { subjects = []; subjectBox.replaceChildren(); }
      });
    }
    function showSections(sections) {
      lists.sections = sections.map((s) => Object.assign({ box: el('input', { type: 'checkbox', checked: true, onchange: countSections }) }, s));
      sectionTicks.replaceChildren(...lists.sections.map((s) => el('label', {}, s.box, ' ', s.name)));
      sectionBox.hidden = !sections.length;
      countSections();
    }
    function tickSections(on) { lists.sections.forEach((s) => { s.box.checked = on; }); countSections(); }
    function tickedSections() { return lists.sections.filter((s) => s.box.checked); }
    function countSections() {
      sectionCount.textContent = 'Sections: ' + tickedSections().length + ' of ' + lists.sections.length + ' (click to choose)';
    }

    async function onModule(mine) {
      mod = MODULES.find((m) => m.id === moduleSel.value);
      examLabel.textContent = mod.examLabel;
      termField.hidden = mod.id !== 'tests';
      fillSelect(branchSel, [], 'Reading…');
      clearFrom('class');
      say(tStatus, 'Reading your branches from MCB…');
      api = apiOf(mod.id);
      retryBtn.hidden = true;
      let found;
      try { found = await api.listBranches(); } catch (error) {
        if (mine()) { fillSelect(branchSel, [], 'Not read yet'); retryBtn.hidden = false; }
        throw error;
      }
      if (!mine()) return;
      lists.branches = found;
      fillSelect(branchSel, found, 'Choose a branch');
      say(tStatus, '');
      if (found.length === 1) { branchSel.value = String(found[0].id); await onBranch(mine); }
    }
    async function onBranch(mine) {
      clearFrom('class');
      const found = branchSel.value ? await api.listClasses(branchSel.value) : [];
      if (!mine()) return;
      lists.classes = found;
      fillSelect(classSel, found, 'Choose a class');
    }
    async function onClass(mine) {
      clearFrom('term'); showSections([]);
      if (!classSel.value) return;
      const sections = await api.listSections(branchSel.value, classSel.value);
      if (!mine()) return;
      showSections(sections);
      if (mod.id === 'tests') {
        const found = await api.listTerms(branchSel.value, classSel.value);
        if (!mine()) return;
        lists.terms = found;
        fillSelect(termSel, found, found.length ? 'Choose a term' : 'No terms for this class');
      } else await loadExams(mine);
    }
    async function onTerm(mine) {
      clearFrom('exam');
      if (termSel.value) await loadExams(mine);
    }
    async function loadExams(mine) {
      const found = await api.listExams({ branchId: branchSel.value, classId: classSel.value, termId: termSel.value });
      if (!mine()) return;
      lists.exams = found;
      const what = mod.examLabel.toLowerCase();
      fillSelect(examSel, found, found.length ? 'Choose an ' + what : 'No ' + what + 's found');
    }
    /** The part of ctx that does not depend on the section. */
    function pickedCtx() {
      const cls = chosen(classSel, lists.classes);
      const exam = chosen(examSel, lists.exams);
      return { branchId: branchSel.value, classId: cls.id, className: cls.name, termId: termSel.value, examId: exam.id, examName: exam.name };
    }
    async function onExam(mine) {
      clearFrom('subjects');
      if (!examSel.value) return;
      const found = await api.listSubjects({ branchId: branchSel.value, classId: classSel.value, examId: examSel.value });
      if (!mine()) return;
      subjects = found.map((s) => {
        if (mod.id === 'tests') return testSubjectCard(s);
        const item = { id: s.id, name: s.name, max: s.max, rows: [] };
        item.tick = el('input', { type: 'checkbox', onchange: () => checkSubject(item) });
        item.maxBox = s.max == null
          ? el('input', { type: 'number', min: '1', step: 'any', placeholder: 'Maximum marks', oninput: () => checkSubject(item) })
          : null;
        item.split = el('input', { type: 'checkbox', onchange: () => {
          if (item.split.checked) {
            item.tick.checked = true;
            while (item.rows.length < 3) addPartRow(item);
          }
          item.partsWrap.hidden = !item.split.checked;
          checkSubject(item);
        } });
        item.rowsBox = el('div');
        item.partsWrap = el('div', { class: 'parts', hidden: true },
          el('div', { class: 'partrow head' }, el('span', {}, 'Part'), el('span', {}, 'Maximum'), el('span', {})),
          item.rowsBox,
          el('button', { class: 'plain', onclick: () => { addPartRow(item); checkSubject(item); } }, '+ Add a part'));
        item.hint = el('div', { class: 'hint' });
        item.check = () => checkSubject(item);
        subjectBox.append(el('div', { class: 'subject' },
          el('label', {}, item.tick, ' ', s.name, s.max == null ? '' : ' (max ' + s.max + ')'),
          item.maxBox,
          el('label', { class: 'splitline' }, item.split, ' Split into parts, for example Physics, Chemistry, Biology'),
          item.partsWrap, item.hint));
        return item;
      });
      if (!subjects.length) say(tStatus, 'MCB lists no subjects for this ' + mod.examLabel.toLowerCase() + '.', 'bad');
    }

    /** Scholastic Tests: a subject to tick. Its test and maximum are looked up when it is ticked. */
    function testSubjectCard(s) {
      const item = { id: s.id, name: s.name, tests: null, askedFor: null, looking: false };
      item.testSel = el('select', { hidden: true, onchange: () => item.check() });
      item.hint = el('div', { class: 'hint' });
      item.tick = el('input', { type: 'checkbox', onchange: () => guard(tStatus, () => lookUpTests(item)) });
      item.check = () => {
        const test = item.tests && item.tests.find((t) => t.id === item.testSel.value);
        let problem = null;
        if (item.looking) problem = 'Still looking for its test. Try again in a moment.';
        else if (!item.tests) problem = 'Tick at least one section, then tick ' + s.name + ' again.';
        else if (!test) problem = 'No ' + s.name + ' test is open for marks upload in the ticked sections.';
        else if (!(test.max > 0)) problem = 'MCB gives no maximum marks for "' + test.name + '".';
        item.hint.className = 'hint ' + (!item.tick.checked || item.looking ? '' : problem ? 'bad' : 'good');
        item.hint.textContent = !item.tick.checked ? '' : problem ||
          (test.name + ', marks out of ' + test.max + (test.lastDate ? ', last date ' + test.lastDate : '') + '. Its own column, and its own file to MCB.');
        return { problem, subject: test && { id: s.id, name: s.name, max: test.max, parts: [], testId: test.id, testName: test.name } };
      };
      subjectBox.append(el('div', { class: 'subject' }, el('label', {}, item.tick, ' ', s.name), item.testSel, item.hint));
      return item;
    }
    /** Finds the open test(s) of a ticked subject. Asks again when other sections are ticked than last time. */
    async function lookUpTests(item) {
      const sections = tickedSections();
      const key = sections.map((s) => s.id).join();
      if (item.tick.checked && !item.looking && item.askedFor !== key) {
        const ctx = pickedCtx();
        const testsApi = api;
        const before = item.testSel.value;
        item.looking = true;
        item.tests = null;
        item.hint.className = 'hint';
        item.hint.textContent = 'Looking for its test…';
        try {
          // A section without this test says nothing about the others, so go on until one has it.
          let found = [];
          for (const section of sections) {
            found = await testsApi.listTests(Object.assign({}, ctx, { sectionId: section.id }), item.id);
            if (found.length) break;
          }
          item.tests = sections.length ? found : null;
          item.askedFor = key;
          item.testSel.replaceChildren(...found.map((t) => el('option', { value: t.id }, t.name + ' (out of ' + t.max + ')')));
          if (found.some((t) => t.id === before)) item.testSel.value = before;
          item.testSel.hidden = found.length < 2;
          if (tStatus.classList.contains('bad')) say(tStatus, '');
        } catch (error) {
          item.askedFor = null;
          item.looking = false;
          item.hint.className = 'hint bad';
          item.hint.textContent = 'Its test could not be looked up. Untick and tick it again.';
          if (subjects.includes(item)) throw error; // otherwise she has moved on
          return;
        }
        item.looking = false;
      }
      item.check();
    }

    /** One part of a subject: a name box, a maximum box, and a way to take it out again. */
    function addPartRow(item) {
      const row = {
        name: el('input', { type: 'text', placeholder: 'Part name', oninput: () => checkSubject(item) }),
        max: el('input', { type: 'number', min: '0', step: 'any', placeholder: 'Max', oninput: () => checkSubject(item) }),
      };
      row.node = el('div', { class: 'partrow' }, row.name, row.max,
        el('button', { class: 'plain', title: 'Remove this part', onclick: () => {
          item.rows.splice(item.rows.indexOf(row), 1);
          row.node.remove();
          checkSubject(item);
        } }, 'Remove'));
      item.rows.push(row);
      item.rowsBox.append(row.node);
    }

    /** The subject as it goes into the template, or the reason it cannot. */
    function checkSubject(item) {
      const parts = [];
      let rowProblem = null;
      if (item.split.checked) {
        for (const row of item.rows) {
          const name = row.name.value.trim();
          const max = row.max.value.trim();
          if (!name && !max) continue; // a row left empty is not a part
          if (!name) rowProblem = rowProblem || 'Give a name to the part with maximum ' + max + '.';
          else if (!(Number(max) > 0)) rowProblem = rowProblem || 'Give ' + name + ' a maximum above 0.';
          else parts.push({ name, max: Number(max) });
        }
        if (!rowProblem && !parts.length) rowProblem = 'Fill in the parts, or untick "Split into parts".';
      }
      let max = item.max;
      if (max == null && item.maxBox.value) max = Number(item.maxBox.value);
      if (max == null && parts.length) max = parts.reduce((sum, p) => sum + Math.round(p.max * 100), 0) / 100;
      const problem = rowProblem || core.checkParts(parts, max) || (max > 0 ? null : 'Give the maximum marks.');
      item.hint.className = 'hint ' + (problem ? 'bad' : 'good');
      item.hint.textContent = problem || (parts.length
        ? 'Adds up to ' + max + ' of ' + max + '. The sheet gets a column for ' + parts.map((p) => p.name + ' (' + p.max + ')').join(', ') +
          ', and a TOTAL column that adds them up. Only the total goes to MCB.'
        : 'One column, marks out of ' + max + '.');
      return { problem, subject: { id: item.id, name: item.name, max, parts } };
    }

    async function makeTemplate() {
      const branch = chosen(branchSel, lists.branches);
      const cls = chosen(classSel, lists.classes);
      const exam = chosen(examSel, lists.exams);
      const term = chosen(termSel, lists.terms);
      if (!branch || !cls || !exam) throw new Error('Choose the branch, class and ' + mod.examLabel.toLowerCase() + ' first.');
      if (mod.id === 'tests') {
        for (const s of subjects.filter((x) => x.tick.checked)) await lookUpTests(s); // the sections may have changed
      }
      const picked = subjects.filter((s) => s.tick.checked).map((s) => s.check());
      if (!picked.length) throw new Error('Tick at least one subject.');
      const broken = picked.find((p) => p.problem);
      if (broken) throw new Error((broken.subject ? broken.subject.name + ': ' : '') + broken.problem);
      const wanted = picked.map((p) => p.subject);
      const sections = tickedSections();
      if (!sections.length) throw new Error('Tick at least one section.');
      const ctx = pickedCtx();
      const moduleId = mod.id;
      const moduleApi = api;

      const filled = [];
      const empty = []; // no students
      const leftOut = []; // nothing can be entered there, and why
      const remarks = [];
      for (let i = 0; i < sections.length; i += 1) {
        const section = sections[i];
        say(tStatus, 'Reading the students of ' + section.name + '… (' + (i + 1) + ' of ' + sections.length + ')');
        const info = await moduleApi.getRoster(Object.assign({}, ctx, {
          sectionId: section.id, sectionName: section.name, subjects: wanted,
        }));
        if (info.gradeOnly) throw new Error('MCB takes grades, not marks, for this examination. That is not supported.');
        const problems = Object.values(info.problems || {});
        if (moduleId === 'tests') {
          wanted.forEach((s) => {
            const live = info.subjects.find((x) => x.id === s.id);
            if (live && live.max !== s.max) problems.push(s.name + ' is out of ' + live.max + ' here, not ' + s.max + ', so its marks will not upload from this sheet.');
          });
        }
        if (info.students.length) {
          filled.push({ id: section.id, name: section.name, students: info.students });
          problems.forEach((text) => remarks.push(section.name + ': ' + text));
        } else if (problems.length) leftOut.push(section.name + ' (' + problems.join(' ') + ')');
        else empty.push(section.name);
      }
      if (!filled.length) {
        throw new Error('No template made for ' + cls.name + '. ' + (leftOut.length ? 'MCB gave these reasons:\n' + leftOut.join('\n')
          : 'MCB returned no students in the ticked sections.'));
      }

      const workbook = await core.buildWorkbook(window.ExcelJS, {
        module: moduleId, absentCodes: moduleId === 'tests' ? core.TEST_CODES : core.ABSENT_CODES,
        host: location.hostname, branch, cls, term: moduleId === 'tests' ? term : undefined,
        exam: { id: exam.id, name: exam.name }, subjects: wanted, sections: filled,
      });
      const bytes = await workbook.xlsx.writeBuffer();
      const fileName = [cls.name, exam.name, subjectsText(wanted).replace(/, /g, ' + ')].join(' - ').replace(/[\\/:*?"<>|]+/g, ' ') + '.xlsx';
      saveFile(fileName, new Blob([bytes], { type: XLSX_MIME }));
      const count = filled.reduce((sum, s) => sum + s.students.length, 0);
      note('Template made: ' + fileName + ', ' + filled.length + ' sections, ' + count + ' students.');
      say(tStatus, 'Downloaded "' + fileName + '": ' + filled.length + ' sections, ' + count + ' students.' +
        (empty.length ? '\nNo students in: ' + empty.join(', ') + '.' : '') +
        (leftOut.length ? '\nLeft out: ' + leftOut.join(', ') : '') +
        (remarks.length ? '\n' + remarks.join('\n') : '') +
        '\nUpload it to Google Drive, open it with Google Sheets, and fill in the marks.', 'good');
    }

    // ----- tab 2: upload marks -----
    let plan = null; // { meta, api, items: [{ section, judged, summary, ctx, info, marks, diff, box, state }] }
    const fileBox = el('input', { type: 'file', accept: '.xlsx', onchange: () => { linkBox.value = ''; forgetSheet(); } });
    const linkBox = el('input', { type: 'url', placeholder: 'https://docs.google.com/spreadsheets/d/…', oninput: () => { fileBox.value = ''; forgetSheet(); } });
    const readBtn = el('button', { class: 'go', onclick: () => guard(uStatus, () => withSheetLocked(readChosenSheet), readBtn) }, 'Check the sheet');
    const uStatus = el('div', { class: 'status' });
    const previewBox = el('div');
    const goBtn = el('button', { class: 'go', disabled: true, onclick: () => guard(uStatus, () => withSheetLocked(upload), goBtn) }, 'Upload');
    const firstOnly = el('button', { class: 'plain', hidden: true, onclick: tickFirstOnly }, 'Tick only the first section');
    const logBtn = el('button', { class: 'plain', hidden: true, onclick: () =>
      saveFile('mcb-updater-log.txt', new Blob([log.join('\n') + '\n'], { type: 'text/plain' })) }, 'Download the log');

    /** The checked sheet no longer matches what is chosen, so it must not stay ready to upload. */
    function forgetSheet() {
      plan = null;
      previewBox.replaceChildren();
      say(uStatus, '');
      refreshGo();
    }
    /** While a sheet is checked or uploaded, another one cannot be chosen. */
    async function withSheetLocked(work) {
      const boxes = [fileBox, linkBox, readBtn];
      boxes.forEach((b) => { b.disabled = true; });
      try { await work(); } finally { boxes.forEach((b) => { b.disabled = false; }); }
    }

    async function readChosenSheet() {
      forgetSheet();
      let data;
      if (fileBox.files && fileBox.files[0]) {
        data = await fileBox.files[0].arrayBuffer();
        note('Sheet chosen from a file.');
      } else if (linkBox.value.trim()) {
        const url = core.googleSheetExportUrl(linkBox.value);
        if (!url) throw new Error('That is not a Google Sheets link.');
        say(uStatus, 'Downloading the sheet from Google…');
        const help = 'Could not open that link. In Google Sheets use Share → General access → "Anyone with the link", ' +
          'or use File → Download → Microsoft Excel (.xlsx) and choose that file here.';
        let response;
        try { response = await fetch(url, { credentials: 'omit' }); } catch (e) { throw new Error(help); }
        if (!response.ok || !/spreadsheetml/.test(response.headers.get('content-type') || '')) throw new Error(help);
        data = await response.arrayBuffer();
        note('Sheet downloaded from a Google Sheets link.');
      } else {
        throw new Error('Choose the filled .xlsx file, or paste the Google Sheets link.');
      }
      await readBuffer(data);
    }

    async function readBuffer(data) {
      forgetSheet();
      const { meta, sections } = await core.readWorkbook(window.ExcelJS, data);
      if (!fakeApi && !onLocalTest && meta.host && meta.host !== location.hostname) {
        throw new Error('This sheet was made on ' + meta.host + ', but this page is ' + location.hostname + '.');
      }
      const sheetApi = apiOf(meta.module); // the file decides, not the switch on the other tab
      const isTests = meta.module === 'tests';
      const items = [];
      for (let i = 0; i < sections.length; i += 1) {
        const section = sections[i];
        say(uStatus, 'Checking ' + section.name + ' against MCB… (' + (i + 1) + ' of ' + sections.length + ')');
        const judged = core.evaluateSection(section, meta);
        const item = { section, judged, ctx: null, info: null, marks: {}, diff: {} };
        // Scholastic Tests take several requests per subject, so only the subjects with marks are asked for.
        const asked = isTests ? meta.subjects.filter((s) => core.marksFor(judged, s.id).size) : meta.subjects;
        if (!judged.errors.length && asked.length) {
          item.ctx = {
            branchId: meta.branch.id, classId: meta.cls.id, className: meta.cls.name, termId: meta.term && meta.term.id,
            examId: meta.exam.id, examName: meta.exam.name, sectionId: section.id, sectionName: section.name,
            subjects: asked.map((s) => ({ id: s.id, name: s.name, testId: s.testId, testName: s.testName })),
          };
          item.info = await sheetApi.getSection(item.ctx);
          const problems = item.info.problems || {};
          // With a subject MCB would not open, its student list is incomplete; that subject's error is enough.
          if (!Object.keys(problems).length || item.info.students.length) core.reconcileSection(judged, item.info.students, isTests);
          asked.forEach((s) => {
            item.marks[s.id] = core.marksFor(judged, s.id);
            if (item.info.saved[s.id]) item.diff[s.id] = core.diffMarks(item.marks[s.id], item.info.saved[s.id]);
            else if (isTests && !problems[s.id]) item.unread = true;
            if (!item.marks[s.id].size) return;
            if (problems[s.id]) { judged.errors.push(problems[s.id]); return; }
            const live = item.info.subjects.find((x) => x.id === s.id);
            if (item.info.gradeOnly) judged.errors.push('MCB takes grades, not marks, for this examination.');
            else if (!live) judged.errors.push('MCB does not list ' + s.name + ' for this section and examination.');
            else if (core.entryClosed(live.lastDate)) judged.errors.push('MCB stopped taking ' + s.name + ' marks on ' + live.lastDate + '.');
            else if (live.max !== s.max) judged.errors.push('MCB now has ' + live.max + ' as the maximum for ' + s.name + ', but this sheet was made for ' + s.max + '.');
            else if (live.codes) {
              const others = new Set(item.info.students.map((x) => x.code));
              judged.rows.forEach((row) => {
                if (item.marks[s.id].has(row.code) && others.has(row.code) && !live.codes.has(row.code)) {
                  row.errors.push('MCB does not list this student for ' + s.name + '.');
                }
              });
            }
          });
          noteTitles(item);
        }
        item.summary = core.summarizeSection(judged, meta.subjects);
        items.push(item);
      }
      plan = { meta, api: sheetApi, items };
      note('Sheet checked: ' + meta.cls.name + ', ' + meta.exam.name + ', ' + items.length + ' sections.');
      renderPreview();
    }

    /** MCB's View Marks screen was not understood: keep its column titles (never names or marks) for fixing that. */
    function noteTitles(item) {
      if (item.info.titles && item.info.titles.length) {
        note(item.section.name + ': View Marks was not understood. Its column titles: ' + [...new Set(item.info.titles)].join(' | '));
        item.info.titles.length = 0;
      }
    }

    function renderPreview() {
      const { meta, items } = plan;
      previewBox.replaceChildren(el('h3', {}, meta.cls.name + ' · ' + meta.exam.name + ' · ' + subjectsText(meta.subjects)));
      for (const item of items) {
        const sum = item.summary;
        const usable = !sum.blocked && sum.toWrite > 0;
        item.box = el('input', { type: 'checkbox', checked: usable, disabled: !usable, onclick: (e) => e.stopPropagation(), onchange: refreshGo });
        item.state = el('span', { class: 'state' });
        const nameOf = new Map(item.judged.rows.map((r) => [r.code, r.name]));

        const errors = item.judged.errors.map((text) => el('li', { class: 'bad' }, text));
        const warnings = item.judged.warnings.map((text) => el('li', {}, text));
        for (const row of item.judged.rows) {
          const who = 'Row ' + row.row + (row.name ? ', ' + row.name : '') + ': ';
          row.errors.forEach((text) => errors.push(el('li', { class: 'bad' }, who + text)));
          row.warnings.forEach((text) => warnings.push(el('li', {}, who + text)));
        }
        const changes = [];
        let same = 0;
        let known = false;
        meta.subjects.forEach((s) => {
          const diff = item.diff[s.id];
          if (!diff) return;
          known = true;
          same += diff.same;
          diff.changed.forEach((c) => changes.push(el('li', {},
            (nameOf.get(c.code) || c.code) + (meta.subjects.length > 1 ? ', ' + s.name : '') + ': ' + c.from + ' → ' + c.to)));
        });

        previewBox.append(el('details', { open: sum.blocked },
          el('summary', {}, item.box, el('b', {}, item.section.name),
            sum.blocked
              ? el('span', { class: 'tag bad' }, sum.errors + ' error' + (sum.errors > 1 ? 's' : '') + ', not uploaded')
              : el('span', { class: 'tag good' }, sum.toWrite + ' to upload'),
            sum.absent ? el('span', { class: 'tag' }, sum.absent + ' absent') : null,
            sum.blank ? el('span', { class: 'tag' }, sum.blank + ' not entered') : null,
            changes.length ? el('span', { class: 'tag warn' }, changes.length + ' replace a mark in MCB') : null,
            sum.warnings ? el('span', { class: 'tag warn' }, sum.warnings + ' to look at') : null,
            item.state),
          el('div', { class: 'body' },
            errors.length ? [el('p', {}, 'Fix these in the sheet, then check it again'), el('ul', {}, errors)] : null,
            changes.length ? [el('p', {}, 'MCB already has a different mark for'), el('ul', {}, changes)] : null,
            warnings.length ? [el('p', {}, 'Worth a look'), el('ul', {}, warnings)] : null,
            known && same ? el('p', {}, same + ' mark(s) are already the same in MCB.') : null,
            item.unread ? el('p', {}, 'The marks MCB already has could not be read, so marks that would be replaced are not listed here.') : null,
            !errors.length && !changes.length && !warnings.length && !item.unread ? el('p', {}, 'Nothing to flag.') : null)));
      }
      refreshGo();
      const blocked = items.filter((i) => i.summary.blocked).length;
      say(uStatus, blocked
        ? blocked + ' section(s) have errors and will not be uploaded until the sheet is fixed.'
        : 'The sheet is fine. Review the sections, then upload.', blocked ? 'bad' : 'good');
    }

    const ticked = () => (plan ? plan.items.filter((i) => i.box && i.box.checked) : []);
    function refreshGo() {
      const items = ticked();
      const marks = items.reduce((sum, i) => sum + i.summary.toWrite, 0);
      goBtn.disabled = !items.length;
      goBtn.textContent = items.length ? 'Upload ' + marks + ' marks in ' + items.length + ' section' + (items.length > 1 ? 's' : '') : 'Upload';
      firstOnly.hidden = !plan || plan.items.filter((i) => i.box && !i.box.disabled).length < 2;
    }
    function tickFirstOnly() {
      let done = false;
      plan.items.forEach((i) => { if (!i.box.disabled) { i.box.checked = !done; done = true; } });
      refreshGo();
    }

    async function upload() {
      const { meta, api: sheetApi } = plan;
      const isTests = meta.module === 'tests';
      const items = ticked();
      const marks = items.reduce((sum, i) => sum + i.summary.toWrite, 0);
      const sending = meta.subjects.filter((s) => items.some((i) => i.marks[s.id] && i.marks[s.id].size));
      const question = 'Write ' + marks + ' marks into MCB?\n\n' + meta.cls.name + ' · ' + meta.exam.name + '\n' +
        items.map((i) => i.section.name).join(', ') +
        (isTests ? '\n\nEach subject goes to MCB as its own file: ' + subjectsText(sending) + '.' : '') +
        '\n\nMarks already in MCB for these students are replaced.';
      if (!window.confirm(question)) return;
      logBtn.hidden = false;
      let ok = 0;
      const unchecked = [];
      for (const item of items) {
        const setState = (text, kind) => { item.state.textContent = text; item.state.style.color = kind === 'bad' ? '#b3261e' : kind === 'good' ? '#1a7f37' : kind === 'warn' ? '#7a5200' : ''; };
        item.box.disabled = true;
        const done = []; // subjects MCB has taken for this section
        try {
          let sent = 0;
          for (const s of meta.subjects) {
            const marks = item.marks[s.id];
            if (!marks || !marks.size) continue;
            setState('Uploading ' + s.name + '…');
            await sheetApi.uploadMarks(item.ctx, item.info.subjects.find((x) => x.id === s.id), item.info.students, marks);
            done.push(s.name);
            sent += marks.size;
            await sleep(300);
          }
          setState('Checking what MCB saved…');
          const saved = await sheetApi.readSaved(item.ctx, item.info);
          noteTitles(item);
          const wrong = [];
          const unread = [];
          meta.subjects.forEach((s) => {
            const marks = item.marks[s.id];
            if (!marks || !marks.size) return;
            if (isTests && !saved[s.id]) { unread.push(s.name); return; }
            const { wrong: bad, unclear } = core.splitAbsentDoubt(core.verifyMarks(marks, saved[s.id]), isTests);
            wrong.push(...bad.map((w) => Object.assign({ subject: s.name }, w)));
            if (unclear.length) unread.push(s.name + ' (' + unclear.length + ' absent)');
          });
          if (wrong.length) {
            throw new Error(wrong.length + ' of ' + sent + ' mark(s) in MCB differ from the sheet: ' +
              wrong.map((w) => w.code + ' (' + (meta.subjects.length > 1 ? w.subject + ', ' : '') + 'sent ' + w.sent + ', MCB has ' + (w.found || 'nothing') + ')').join(', ') + '.');
          }
          if (unread.length) {
            unchecked.push(item.section.name);
            setState('MCB says it saved all ' + sent + ' marks. NOT CHECKED: ' + unread.join(', ') + '. Look at this section in MCB\'s View Marks.', 'warn');
            note(item.section.name + ': MCB said saved, ' + sent + ' marks, not checked: ' + unread.join(', ') + '.');
          } else {
            setState('Saved and checked: ' + sent + ' marks.', 'good');
            note(item.section.name + ': saved and checked, ' + sent + ' marks.');
          }
          item.box.checked = false;
          ok += 1;
        } catch (error) {
          const taken = done.length && meta.subjects.length > 1 ? ' MCB had already taken: ' + done.join(', ') + '.' : '';
          const why = error.message.replace(/[^.!?]$/, '$&.') + taken;
          setState('Stopped: ' + why, 'bad');
          note(item.section.name + ': FAILED. ' + why);
          item.box.disabled = false; // try it again, or untick it to go on with the others
          refreshGo();
          throw new Error('Stopped at ' + item.section.name + '. ' + ok + ' section(s) before it were uploaded' +
            (unchecked.length ? ' (not checked: ' + unchecked.join(', ') + ')' : ' and checked') + '; the sections after it were not sent.\nPress Upload to try it again, or untick it to go on with the others.');
        }
        await sleep(400); // go easy on MCB
      }
      refreshGo();
      say(uStatus, 'Done: ' + ok + ' section(s) uploaded.' + (unchecked.length
        ? '\nThe tool could not check ' + unchecked.join(', ') + '. Open View Marks in MCB and compare.' : ''), unchecked.length ? '' : 'good');
    }

    // ----- shell -----
    async function guard(statusBox, work, button) {
      if (button) button.disabled = true;
      try {
        await work();
      } catch (error) {
        say(statusBox, error.message, 'bad');
      } finally {
        if (button && button !== goBtn) button.disabled = false;
        if (button === goBtn) refreshGo();
      }
    }

    const templateTab = el('main', {},
      el('label', { class: 'field' }, 'Where the marks go in MCB', moduleSel),
      el('label', { class: 'field' }, 'Branch', branchSel),
      el('label', { class: 'field' }, 'Class', classSel),
      sectionBox, termField,
      el('label', { class: 'field' }, examLabel, examSel),
      subjectBox, tStatus, el('div', { class: 'row' }, makeBtn, retryBtn),
      el('div', { class: 'hint' }, 'You get one Excel file with a tab for every ticked section, and a column for every ticked subject.'));
    const uploadTab = el('main', { hidden: true },
      el('label', { class: 'field' }, 'The filled sheet, as an .xlsx file', fileBox),
      el('div', { class: 'or' }, 'or'),
      el('label', { class: 'field' }, 'A Google Sheets link (shared as "Anyone with the link")', linkBox),
      readBtn, uStatus, previewBox,
      el('div', { class: 'row' }, goBtn, firstOnly, logBtn));

    const tabButtons = [
      el('button', { class: 'on', onclick: () => show(0) }, '1 · Make template'),
      el('button', { onclick: () => show(1) }, '2 · Upload marks'),
    ];
    function show(index) {
      tabButtons.forEach((b, i) => b.classList.toggle('on', i === index));
      templateTab.hidden = index !== 0;
      uploadTab.hidden = index !== 1;
    }
    const panel = el('div', { class: 'panel' },
      el('header', {}, el('b', {}, 'MCB marks updater'), el('small', {}, 'v' + core.VERSION),
        el('button', { title: 'Close', onclick: () => toggle() }, '×')),
      el('nav', {}, tabButtons), templateTab, uploadTab);
    shadow.append(panel);
    document.body.appendChild(host);

    function toggle() { host.style.display = host.style.display === 'none' ? '' : 'none'; }
    window.__mcbUpdater = {
      toggle,
      // test/harness.html hands a sheet straight in, without the file picker
      readBuffer: (data) => { show(1); return guard(uStatus, () => readBuffer(data)); },
    };
    step(onModule);
  }

  loadLibraries().then(start).catch((error) => alert('MCB marks updater could not start: ' + error.message));
})();
