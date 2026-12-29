/*
 * mcb-updater core: everything that needs no page and no network.
 * Marks arithmetic, sheet checks, MCB's request and response formats, and the .xlsx template (ExcelJS is passed in).
 * Runs in the browser (window.McbCore) and in Node (require) so it can be tested.
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.McbCore = factory();
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  const VERSION = '0.2.0';
  // What MCB accepts in place of a mark. The two MCB pages take different codes.
  const ABSENT_CODES = ['A', 'AB', 'L', 'AM']; // Other Exams
  const TEST_CODES = ['AB', 'Leave', 'AB(I)', 'AB(NI)', 'AM', 'EX', 'DP', 'NA', 'RS', 'UFM', 'LS']; // Scholastic Tests
  const META_SHEET = '_meta';
  const META_TAG = 'mcb-updater';
  const HEAD_SNO = 'S.No';
  const HEAD_CODE = 'Enrollment code';
  const HEAD_NAME = 'Name';

  // ---------- small helpers ----------

  const norm = (s) => String(s == null ? '' : s).replace(/\s+/g, ' ').trim().toUpperCase();
  const normCode = (s) => String(s == null ? '' : s).replace(/\s+/g, '').toUpperCase();
  // Marks are added in hundredths so 3.5 + 6.1 never becomes 9.600000000000001.
  const toHundredths = (n) => Math.round(Number(n) * 100);
  const formatMark = (hundredths) => String(hundredths / 100);

  /** What one sheet cell holds: blank, a number, an absent code, or something that is not a mark. */
  function parseCell(raw, codes) {
    if (raw == null) return { kind: 'blank' };
    if (typeof raw === 'number') {
      return Number.isFinite(raw) ? { kind: 'num', value: raw } : { kind: 'bad', text: String(raw) };
    }
    const text = String(raw).trim();
    if (text === '') return { kind: 'blank' };
    const upper = text.toUpperCase();
    const code = (codes || ABSENT_CODES).find((c) => c.toUpperCase() === upper);
    if (code) return { kind: 'absent', code };
    if (/^\d+(\.\d+)?$/.test(text)) return { kind: 'num', value: Number(text) };
    return { kind: 'bad', text };
  }

  /** Two marks are the same when they are the same number, or the same absent code. */
  function sameMark(a, b) {
    const x = parseCell(a);
    const y = parseCell(b);
    if (x.kind !== y.kind) return false;
    if (x.kind === 'num') return toHundredths(x.value) === toHundredths(y.value);
    if (x.kind === 'absent') return x.code === y.code;
    if (x.kind === 'blank') return true;
    return norm(x.text) === norm(y.text);
  }

  // ---------- subject parts (Science = Physics 7 + Chemistry 6 + Biology 7) ----------

  /** Why these parts cannot be used for this subject, or null when they are fine. */
  function checkParts(parts, subjectMax) {
    if (!parts.length) return null;
    if (parts.length === 1) return 'One part is the same as no parts. Give two or more, or leave it empty.';
    const seen = new Set();
    let sum = 0;
    for (const p of parts) {
      if (!(p.max > 0)) return p.name + ' needs a maximum above 0.';
      if (seen.has(norm(p.name))) return p.name + ' is listed twice.';
      seen.add(norm(p.name));
      sum += toHundredths(p.max);
    }
    if (subjectMax != null && sum !== toHundredths(subjectMax)) {
      return 'The parts add up to ' + formatMark(sum) + ', but MCB expects ' + subjectMax + '.';
    }
    return null;
  }

  /** The columns one subject takes in a section tab. */
  function subjectColumns(subject, manySubjects) {
    const parts = subject.parts || [];
    if (!parts.length) {
      return { columns: [subject.name + ' (' + subject.max + ')'], totalHeader: null };
    }
    const prefix = manySubjects ? subject.name + ': ' : '';
    return {
      columns: parts.map((p) => prefix + p.name + ' (' + p.max + ')'),
      totalHeader: subject.name + ' TOTAL (' + subject.max + ')',
    };
  }

  // ---------- one student's mark for one subject ----------

  /**
   * rawCells: the student's cells for this subject, in column order.
   * Returns { status: 'ok' | 'absent' | 'blank' | 'error', mark, errors, warnings }.
   * mark is the text MCB gets: "14.5", or an absent code. codes: the absent codes allowed (default: Other Exams).
   */
  function computeSubject(rawCells, subject, codes) {
    const cols = subject.parts && subject.parts.length
      ? subject.parts
      : [{ name: subject.name, max: subject.max }];
    const cells = cols.map((_, i) => parseCell(rawCells ? rawCells[i] : null, codes));
    const errors = [];
    const warnings = [];
    if (cells.every((c) => c.kind === 'blank')) return { status: 'blank', mark: null, errors, warnings };

    const absent = [];
    let numbers = 0;
    let total = 0;
    cells.forEach((cell, i) => {
      const col = cols[i];
      if (cell.kind === 'bad') {
        errors.push(col.name + ': "' + cell.text + '" is not a mark. Use a number, or ' +
          (codes || ABSENT_CODES).join(' / ') + '.');
      } else if (cell.kind === 'absent') {
        absent.push(cell.code);
      } else if (cell.kind === 'num') {
        numbers += 1;
        if (cell.value < 0) errors.push(col.name + ': ' + cell.value + ' is below 0.');
        else if (col.max != null && toHundredths(cell.value) > toHundredths(col.max)) {
          errors.push(col.name + ': ' + cell.value + ' is more than the maximum ' + col.max + '.');
        }
        total += toHundredths(cell.value);
      }
    });

    if (absent.length) {
      if (numbers) errors.push('An absent code and marks are in the same row.');
      else if (new Set(absent).size > 1) errors.push('Different absent codes in the same row.');
      if (errors.length) return { status: 'error', mark: null, errors, warnings };
      return { status: 'absent', mark: absent[0], errors, warnings };
    }
    if (errors.length) return { status: 'error', mark: null, errors, warnings };

    cells.forEach((cell, i) => {
      if (cell.kind === 'blank') warnings.push(cols[i].name + ' is blank, counted as 0.');
    });
    if (subject.max != null && total > toHundredths(subject.max)) {
      return {
        status: 'error', mark: null, warnings,
        errors: ['Total ' + formatMark(total) + ' is more than the maximum ' + subject.max + '.'],
      };
    }
    return { status: 'ok', mark: formatMark(total), total: total / 100, errors, warnings };
  }

  // ---------- checking a sheet that was read back ----------

  /**
   * section: one entry of readWorkbook().sections. Returns the section with every row judged:
   * { id, name, tab, errors, warnings, rows: [{ row, code, name, results: {subjectId: computeSubject()}, errors, warnings }] }
   */
  function evaluateSection(section, meta) {
    const out = { id: section.id, name: section.name, tab: section.tab, errors: [], warnings: [], rows: [] };
    if (!section.found) {
      out.errors.push('The tab "' + section.tab + '" is missing. Was it renamed or deleted?');
      return out;
    }
    out.errors.push(...section.problems);
    if (out.errors.length) return out;

    const firstRowOf = new Map();
    for (const r of section.rows) {
      const entry = { row: r.row, code: normCode(r.code), name: String(r.name || '').trim(), results: {}, errors: [], warnings: [] };
      let hasMarks = false;
      for (const subject of meta.subjects) {
        const res = computeSubject(r.cells[subject.id], subject, meta.absentCodes);
        entry.results[subject.id] = res;
        if (res.status !== 'blank') hasMarks = true;
        entry.errors.push(...res.errors);
        entry.warnings.push(...res.warnings);
        const shown = parseCell(r.totals ? r.totals[subject.id] : null);
        if (res.status === 'ok' && shown.kind === 'num' && toHundredths(shown.value) !== toHundredths(res.total)) {
          entry.warnings.push('The TOTAL cell shows ' + shown.value + ' but the parts add up to ' + res.mark + '. ' + res.mark + ' is used.');
        }
      }
      if (!entry.code) {
        if (!hasMarks) continue; // an empty row, or a name with nothing to upload
        entry.errors.push('This row has marks but no enrollment code.');
      } else if (firstRowOf.has(entry.code)) {
        entry.errors.push('Enrollment code ' + entry.code + ' is also in row ' + firstRowOf.get(entry.code) + '.');
      } else {
        firstRowOf.set(entry.code, r.row);
      }
      out.rows.push(entry);
    }
    return out;
  }

  /**
   * Checks a judged section against MCB's current student list for that section: [{code, name}].
   * onlyFilledRows: roster holds only the students of the subjects that have marks, so a blank row proves nothing.
   */
  function reconcileSection(evaluated, roster, onlyFilledRows) {
    const inMcb = new Map(roster.map((s) => [normCode(s.code), s]));
    const inSheet = new Set();
    for (const entry of evaluated.rows) {
      if (!entry.code) continue;
      inSheet.add(entry.code);
      const blank = Object.values(entry.results).every((r) => r.status === 'blank');
      if (!inMcb.has(entry.code) && !(onlyFilledRows && blank)) {
        entry.errors.push(entry.code + ' is not in MCB\'s list for ' + evaluated.name + '.');
      }
    }
    const missing = roster.filter((s) => !inSheet.has(normCode(s.code)));
    if (missing.length) {
      evaluated.warnings.push(
        missing.length + ' student(s) in MCB are not in this tab and stay untouched: ' +
        missing.map((s) => s.name + ' (' + s.code + ')').join(', ') + '.'
      );
    }
    return evaluated;
  }

  /** Counts for the preview. A section with any error is blocked: nothing from it is uploaded. */
  function summarizeSection(evaluated, subjects) {
    let toWrite = 0;
    let absent = 0;
    let blank = 0;
    let rowErrors = 0;
    let warnings = evaluated.warnings.length;
    for (const entry of evaluated.rows) {
      if (entry.errors.length) rowErrors += 1;
      warnings += entry.warnings.length;
      for (const subject of subjects) {
        const res = entry.results[subject.id];
        if (!res) continue;
        if (res.status === 'ok') toWrite += 1;
        else if (res.status === 'absent') { toWrite += 1; absent += 1; }
        else if (res.status === 'blank') blank += 1;
      }
    }
    const errors = evaluated.errors.length + rowErrors;
    return { toWrite, absent, blank, errors, warnings, blocked: errors > 0 };
  }

  /** code -> mark text for one subject, only rows that have a mark. */
  function marksFor(evaluated, subjectId) {
    const marks = new Map();
    for (const entry of evaluated.rows) {
      const res = entry.results[subjectId];
      if (entry.code && res && res.mark != null) marks.set(entry.code, res.mark);
    }
    return marks;
  }

  /** Compares what will be written with what MCB already holds (Map code -> mark, may be empty). */
  function diffMarks(next, existing) {
    const out = { fresh: 0, same: 0, changed: [] };
    for (const [code, mark] of next) {
      const old = existing ? existing.get(code) : null;
      if (parseCell(old).kind === 'blank') out.fresh += 1;
      else if (sameMark(old, mark)) out.same += 1;
      else out.changed.push({ code, from: String(old), to: mark });
    }
    return out;
  }

  /** After an upload: which marks in MCB differ from what was sent. Empty list = all good. */
  function verifyMarks(sent, saved) {
    const wrong = [];
    for (const [code, mark] of sent) {
      const now = saved ? saved.get(code) : null;
      if (!sameMark(now, mark)) wrong.push({ code, sent: mark, found: now == null ? '' : String(now) });
    }
    return wrong;
  }

  /**
   * Scholastic Tests record an absent student as zero, so MCB may show 0 or another code where a code was sent.
   * That proves nothing either way. Splits verifyMarks()'s list into real differences and these unclear ones.
   */
  function splitAbsentDoubt(wrong, absentMayBeZero) {
    const isUnclear = (w) => {
      const found = parseCell(w.found, TEST_CODES);
      return absentMayBeZero && parseCell(w.sent, TEST_CODES).kind === 'absent' &&
        (found.kind === 'absent' || (found.kind === 'num' && found.value === 0));
    };
    return { wrong: wrong.filter((w) => !isUnclear(w)), unclear: wrong.filter(isUnclear) };
  }

  // ---------- MCB's wire formats: Other Exams ----------
  // Taken from a capture of MCB's own "Bulk Upload Marks/Grades" page. Field names (and their typos) are MCB's.

  /** "/Date(1794162600000)/" -> Date, or null. */
  function mcbDate(value) {
    const m = /\/Date\((-?\d+)\)\//.exec(String(value || ''));
    return m ? new Date(Number(m[1])) : null;
  }

  /** The ids MCB writes into its Other Exams dashboard page: organisation, home branch, academic year. */
  function parseDashboardIds(html) {
    const pick = (name) => {
      const m = String(html).match(new RegExp('var\\s+' + name + "\\s*=\\s*'(\\d+)'"));
      return m ? m[1] : null;
    };
    return { orgId: pick('OrgID'), branchId: pick('BranchID1'), academicYearId: pick('AID') };
  }

  function parseBranches(json) {
    const seen = new Set();
    return (json && json.totRes || []).filter((b) => !seen.has(b.BranchID) && seen.add(b.BranchID))
      .map((b) => ({ id: String(b.BranchID), name: String(b.BranchName).trim() }));
  }

  function parseClasses(json) {
    return (Array.isArray(json) ? json : []).map((c) => ({ id: String(c.ClassID), name: String(c.ClassName).trim() }));
  }

  /** MCB works with BranchSectionID everywhere on this page, so that is the section's id. */
  function parseSections(json) {
    return (Array.isArray(json) ? json : []).filter((s) => s.Active !== 0)
      .map((s) => ({ id: String(s.BranchSectionID), name: String(s.Section).trim() }));
  }

  /** Newest examination first. label carries the date because names repeat. */
  function parseExams(json) {
    const list = (json && Array.isArray(json.dt2) ? json.dt2 : []).map((e) => {
      const date = mcbDate(e.Date);
      const name = String(e.ExamName).trim();
      const day = date ? date.toLocaleDateString('en-GB', { day: 'numeric', month: 'short', year: 'numeric' }) : '';
      return { id: String(e.ExaminationID), name, label: day ? name + ' (' + day + ')' : name, time: date ? date.getTime() : 0 };
    });
    return list.sort((a, b) => b.time - a.time);
  }

  /** [{Text: "SCIENCE", Value: "36513,-1"}] -> [{id: "36513,-1", name: "SCIENCE"}]. The id is SubjectID,SubjectSkillID. */
  function parseSubjectList(json) {
    return (Array.isArray(json) ? json : []).map((s) => ({ id: String(s.Value), name: String(s.Text).trim() }));
  }

  /** The "chksub" value of GetStrudents: "36513,-1, SCIENCE$36514,-1, SOCIAL SCIENCE". */
  function studentsQuerySubjects(subjects) {
    return subjects.map((s) => s.id + ', ' + s.name).join('$');
  }

  /** True when MCB no longer takes marks for a subject ("11/24/2026 12:00:00 AM" has passed). */
  function entryClosed(lastDate, now) {
    if (!lastDate) return false;
    const end = new Date(lastDate);
    return !Number.isNaN(end.getTime()) && end < (now || new Date());
  }

  /**
   * The answer of /Examination/GetStrudents for one section:
   *   ds1 students, ds2 subjects (a JSON string), ds4 marks already saved, ds5 "grades only" flag.
   * Returns { students: [{code, name}], subjects: [{id, name, max, lastDate, raw}], saved: {subjectId: Map(code -> mark)}, gradeOnly }.
   */
  function parseSectionInfo(json) {
    const list = (value) => {
      if (Array.isArray(value)) return value;
      if (typeof value === 'string' && value.trim().startsWith('[')) {
        try { return JSON.parse(value); } catch (e) { return []; }
      }
      return [];
    };
    const ds1 = list(json && json.ds1);
    const codeOf = new Map(ds1.map((s) => [String(s.StudentEnrollmentID), normCode(s.StudentEnrollmentCode)]));
    const subjects = list(json && json.ds2).map((s) => ({
      id: s.SubjectID + ',' + s.SubjectSkillID,
      name: String(s.SubjectName).trim(),
      max: Number(s.MaxMarks),
      lastDate: s.MarksEntryLastDate || '',
      raw: s,
    }));
    const saved = {};
    subjects.forEach((s) => { saved[s.id] = new Map(); });
    for (const row of list(json && json.ds4)) {
      const marks = saved[row.SubjectID + ',' + row.SubjectSkillID];
      const code = codeOf.get(String(row.StudentEnrollmentID));
      if (!marks || !code) continue;
      const absent = Number(row.MarksAcquired) === -1; // MCB stores an absent student as -1.00
      marks.set(code, absent ? String(row.AbsentType || 'A').trim().toUpperCase() : String(row.MarksAcquired));
    }
    return {
      students: ds1.map((s) => ({
        code: normCode(s.StudentEnrollmentCode),
        name: String(s.StudentName || s.FullName || '').replace(/\s+/g, ' ').trim(),
      })),
      subjects, saved,
      gradeOnly: json != null && (json.ds5 === true || json.ds5 === 'true'),
    };
  }

  /**
   * The file MCB's "Upload marks" tab takes, for one subject, keyed by enrollment code only:
   *   Student EnrollmentCode, SCIENCE
   *   16XX010052,14.5
   * Only students with a mark are listed: MCB rejects a line with an empty mark.
   */
  function buildMcbCsv(subject, students, marks) {
    const lines = ['Student EnrollmentCode,' + subject.raw.SubjectName];
    students.forEach((s) => { if (marks.has(s.code)) lines.push(s.code + ',' + marks.get(s.code)); });
    return lines.join('\r\n') + '\r\n';
  }

  /** The form fields that go with that file to /Examination/SaveBulkExaminationMarksTosheet. */
  function uploadFields(ctx, subject) {
    const raw = subject.raw;
    return {
      slectsubjectCount: '2', // one identity column + one subject
      dlUploadingSubjects: [raw.SubjectID, raw.SubjectSkillID, raw.SubjectName, raw.MinMarks + ' ', raw.MaxMarks, raw.MarksEntryLastDate].join('#'),
      chktext: 'Student EnrollmentCode',
      CheckBoxList1values: 'StudentEnrollmentCode',
      ddlExamnameID: String(ctx.examId),
      subjects: subject.id + '#' + raw.SubjectName,
      ClassID: String(ctx.classId),
      BranchSectionID: String(ctx.sectionId),
      ddlExamname: ctx.examName || '',
      AcademicYearID: String(ctx.academicYearId),
      BranchID: String(ctx.branchId),
    };
  }

  /** MCB's answer to an upload: dt4 is 0 when nothing was saved; dt7 / dt2 carry its message as HTML. */
  function uploadOutcome(json) {
    const text = String((json && (json.dt7 || json.dt2)) || '')
      .replace(/<br\s*\/?>/gi, '\n').replace(/<[^>]+>/g, '')
      .replace(/&gt;/g, '>').replace(/&lt;/g, '<').replace(/&amp;/g, '&');
    const lines = text.split('\n').map((l) => l.replace(/\s+/g, ' ').trim()).filter(Boolean);
    const message = lines.slice(0, 4).join(' | ') + (lines.length > 4 ? ' | and ' + (lines.length - 4) + ' more' : '');
    return { ok: json != null && json.dt4 != null && Number(json.dt4) !== 0, message };
  }

  // ---------- MCB's wire formats: Scholastic Tests ----------
  // Taken from a capture of MCB's own "Scholastic Test Marks Entry" page (Grade Book). Every subject has its own
  // test and its own file, so Physics, Chemistry and Biology are three uploads for each section.

  const oneLine = (s) => String(s == null ? '' : s).replace(/\s+/g, ' ').trim();
  const unescapeHtml = (s) => String(s).replace(/&quot;/g, '"').replace(/&#0*39;|&apos;/g, "'")
    .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&');

  /** What the page's own script was told by the server, or null when this is not that page. */
  function parseTestsPage(html) {
    const text = String(html);
    if (!/Test Marks Entry/.test(text)) return null;
    const pick = (re) => { const m = re.exec(text); return m ? m[1] : null; };
    return {
      branchId: pick(/var\s+BID\s*=\s*'(\d+)'/), // the login's only branch, when it has just one
      assignedOnly: pick(/if\s*\(\s*'(\w*)'\s*==\s*1\s*\)\s*\{\s*strURL/) === '1',
      locked: /if\s*\(\s*'True'\s*==\s*'True'\s*\)/.test(text), // the academic year is locked
    };
  }

  /** [{Text: "TERM-II *(...)", Value: "2843-2"}] -> [{id, name}]. Used for terms and for evaluations. */
  function parseOptions(json) {
    return (Array.isArray(json) ? json : []).map((o) => ({ id: String(o.Value), name: oneLine(o.Text) }));
  }

  /** The subjects in the page's order. The id is SubjectID1, "37940-0-0-0-0-0"; see splitSubjectKey. */
  function parseTestSubjects(json) {
    const groups = json && Array.isArray(json.MasterSubjects) ? json.MasterSubjects : [];
    const rows = json && Array.isArray(json.subdata) ? json.subdata : [];
    const out = [];
    groups.forEach((g) => rows.filter((r) => r.MasterSubjectID === g.MasterSubjectID).forEach((r) => {
      const short = String(r.ShortCode || '');
      const bits = short.split('-');
      let name = short;
      if (bits.length > 1 && r.Optional === true) name = bits[1];
      else if (bits.length > 1 && r.IsLanguage === true) name = bits[1] + '(' + bits[0] + ')';
      out.push({ id: String(r.SubjectID1), name: oneLine(name) });
    }));
    return out;
  }

  function splitSubjectKey(key) {
    const p = String(key).split('-');
    return { subjectId: p[0], languageTypeSubjectId: p[2], languageTypeId: p[3], isLanguage: p[4], isOptional: p[5] };
  }

  /** The tests of one subject in one section. Tests that take grades instead of marks are left out. */
  function parseTests(json) {
    return (Array.isArray(json) ? json : []).filter((t) => !t.IsOnlyGrade).map((t) => ({
      id: String(t.CCEScholasticTestID),
      name: oneLine(t.TestSkillName || t.CCEScholasticTestName),
      max: Number(t.MaxMarks),
      lastDate: oneLine(t.MarksEntryLastDate),
    }));
  }

  /** The live test a sheet's column belongs to: the same id, else the only one with the same name. */
  function findTest(tests, subject) {
    const same = tests.find((t) => t.id === String(subject.testId));
    if (same) return same;
    const named = tests.filter((t) => norm(t.name) === norm(subject.testName));
    return named.length === 1 ? named[0] : null;
  }

  /**
   * MCB's "Upload Marks" screen, or null when the answer is not that screen.
   * title: the column title MCB expects in the file. blocked: why MCB would not take marks, or null.
   */
  function parseUploadScreen(html) {
    const text = String(html);
    const hidden = (id) => {
      const tag = new RegExp('<input[^>]*id="' + id + '"[^>]*>').exec(text);
      const value = tag && /value="([^"]*)"/.exec(tag[0]);
      return value ? unescapeHtml(value[1]) : null;
    };
    const title = hidden('hdnTestNamesChk');
    if (title == null) return null;
    const down = (hidden('hdnTestNamesDown') || '').split('~~~');
    let blocked = null;
    if (/var\s+IsEvaluatorAssigned\s*=\s*'True'/.test(text)) {
      blocked = 'MCB has evaluators assigned for this test, so marks go in through its Exam Cell.';
    } else if (down[0] === '1') blocked = 'MCB does not take marks before ' + oneLine(down[1]) + '.';
    return { title: title.trim(), blocked };
  }

  /**
   * MCB's own file for one test and section ("View the file format"):
   *   EnrollmentCode,ReferenceCode,RollNo,Name,PA III - Test - 1
   *   16XX000001,REF01,1,ARUN M,
   * Returns { title, header, rows: [{code, name, line}] }. Throws when the text is anything else.
   */
  function parseTestCsv(text) {
    const lines = String(text).replace(/^\uFEFF/, '').split(/\r?\n/).filter((l) => l.trim() !== '');
    const head = (lines[0] || '').split(',');
    if (!/^"?enrollment ?code"?$/i.test(head[0].trim()) || head.length < 5) {
      throw new Error('MCB did not send its marks file. Your login may have ended: reload the MCB page and log in again.');
    }
    const rows = lines.slice(1).map((line) => {
      const fields = line.split(',');
      if (fields.length < 5) throw new Error('MCB\'s marks file has a line this tool does not understand.');
      return { code: normCode(fields[0].replace(/"/g, '')), name: oneLine(fields.slice(3, -1).join(',').replace(/"/g, '')), line };
    });
    return { title: head.slice(4).join(',').replace(/"/g, '').trim(), header: lines[0], rows };
  }

  /**
   * The file to upload: MCB's own lines with the mark put in as the last field. Students without a mark are left
   * out, because MCB refuses a line with an empty mark. missing: codes MCB's file does not have.
   */
  function fillTestCsv(csv, marks) {
    const out = [csv.header];
    const used = new Set();
    csv.rows.forEach((r) => {
      if (!marks.has(r.code)) return;
      used.add(r.code);
      out.push(r.line.slice(0, r.line.lastIndexOf(',') + 1) + marks.get(r.code));
    });
    return { text: out.join('\r\n') + '\r\n', filled: used.size, missing: [...marks.keys()].filter((c) => !used.has(c)) };
  }

  // ctx = {branchId, classId, className, termId, examId, sectionId, sectionName}; subject = {id, name}
  const evaluationOf = (ctx) => String(ctx.examId).split('-')[0];
  const termOf = (ctx) => String(ctx.termId).split('-')[1];

  /** Form of GetClassCCEScholasticTestsData. Type 1 = tests that are open for upload. */
  function testListForm(ctx, subjectKey) {
    const k = splitSubjectKey(subjectKey);
    return {
      BranchSectionID: ctx.sectionId, CCEvaluationID: evaluationOf(ctx), SubjectID: k.subjectId, ClassID: ctx.classId,
      languageTypeSubjectID: k.languageTypeSubjectId, BranchID: ctx.branchId, isCoScholastic: 'false', IsGrade: 'false', Type: '1',
    };
  }

  /** Query of UploadStuListMarksEntryManually (the upload screen). */
  function testScreenQuery(ctx, subject, testId) {
    const k = splitSubjectKey(subject.id);
    return {
      CCEScholasticTestIDs: testId, SubjectName: subject.name, ClassName: ctx.className, Section: ctx.sectionName,
      BranchID: ctx.branchId, ClassID: ctx.classId, BranchSectionID: ctx.sectionId, LanguageTypeID: k.languageTypeId,
      SubjectID: k.subjectId, IsLanguage: k.isLanguage, IsOptional: k.isOptional, IsGrade: 'false', GridSortby: '1',
    };
  }

  /** Query of Download_StuTestNameResult (MCB writes the file and answers where it is). */
  function testFileQuery(ctx, subject, testId) {
    const k = splitSubjectKey(subject.id);
    return {
      ClassID: ctx.classId, BranchID: ctx.branchId, BranchSectionID: ctx.sectionId, SubjectID: k.subjectId,
      languageTypeSubjectID: k.languageTypeSubjectId, languageTypeID: k.languageTypeId, AcademicPlaningTermID: termOf(ctx),
      CCEValuationID: evaluationOf(ctx), IsLanguage: k.isLanguage, Isoptional: k.isOptional,
      CCEScholasticTestIDs: testId, GridSortby: '1',
    };
  }

  /** Query of StuListMarksViewManually (the "View Marks" screen). */
  function testViewQuery(ctx, subject, testId) {
    const k = splitSubjectKey(subject.id);
    return {
      BranchID: ctx.branchId, ClassID: ctx.classId, BranchSectionID: ctx.sectionId, LanguageTypeID: k.languageTypeId,
      SubjectID: k.subjectId, IsLanguage: k.isLanguage, IsOptional: k.isOptional, CCEScholasticTestIDs: testId,
      CCEvaluationID: evaluationOf(ctx), languageTypeSubjectID: k.languageTypeSubjectId, SubjectName: subject.name,
      ClassName: ctx.className, Section: ctx.sectionName, isCoScholastic: '0', GridSortby: '1',
    };
  }

  /** The form fields that go with the file to UploadBulkTestMarks. The odd constants are what MCB's page sends. */
  function testUploadFields(ctx, subject, testId) {
    const k = splitSubjectKey(subject.id);
    return {
      CCEScholasticTestIDs: String(testId), CCEValuationID: '0', ClassID: String(ctx.classId), BranchID: String(ctx.branchId),
      BranchSectionID: String(ctx.sectionId), SubjectID: k.subjectId, languageTypeSubjectID: k.languageTypeSubjectId,
      languageTypeID: k.languageTypeId, isCoScholastic: '1', AcademicPlaningTermID: termOf(ctx), AssessmentID: 'undefined',
    };
  }

  /** MCB answers with one text. Only its exact success text counts as saved. */
  function testUploadOutcome(json) {
    const text = typeof json === 'string' ? json : '';
    return {
      ok: text === 'Saved Successfully.',
      message: oneLine(unescapeHtml(text.replace(/<br\s*\/?>/gi, ' ').replace(/<[^>]+>/g, ''))),
    };
  }

  /**
   * Finds the saved marks on MCB's "View Marks" screen. Nobody has captured that screen, so this only accepts what
   * it can be sure of: one table that has every wanted student's enrollment code, and exactly one column titled with
   * the test, holding nothing but marks, codes and blanks.
   * tables: [[ [{text, span, head}] ]] = tables > rows > cells. Returns { marks: Map(code -> text) | null, titles }.
   */
  function readViewMarks(tables, codes, testName) {
    const wanted = new Set(codes);
    const titles = [];
    let marks = null;
    const isTest = new RegExp('(^|[^0-9A-Z])' + norm(testName).replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '($|[^0-9A-Z])');
    for (const table of tables) {
      const rows = table.map((cells) => cells.flatMap((c) => Array.from({ length: Math.max(1, c.span || 1) }, () => c)));
      const codeIn = (cells) => { const c = cells.find((x) => wanted.has(normCode(x.text))); return c ? normCode(c.text) : null; };
      const first = rows.findIndex((cells) => codeIn(cells));
      const heads = first < 0 ? rows.slice(0, 1) : rows.slice(0, first);
      heads.forEach((cells) => cells.filter((c) => c.head).forEach((c) => titles.push(oneLine(c.text))));
      if (first < 0 || marks) continue;
      const cols = new Set();
      let width = 0;
      heads.forEach((cells) => cells.forEach((c, i) => {
        if ((c.span || 1) === 1 && isTest.test(norm(c.text))) { cols.add(i); width = cells.length; }
      }));
      if (cols.size !== 1) continue;
      const col = [...cols][0];
      const found = new Map();
      let clear = true;
      rows.slice(first).forEach((cells) => {
        const code = codeIn(cells);
        if (!code) return;
        const text = cells.length === width ? oneLine(cells[col].text) : null;
        const value = text === '-' ? '' : text;
        if (value == null || found.has(code) || parseCell(value, TEST_CODES).kind === 'bad') clear = false;
        else found.set(code, value);
      });
      if (clear && found.size === wanted.size) marks = found;
    }
    return { marks, titles: [...new Set(titles)].filter(Boolean).slice(0, 40) };
  }

  // ---------- the .xlsx template ----------

  function uniqueTabName(name, used) {
    const base = String(name || 'Section').replace(/[\[\]:*?\/\\]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 31) || 'Section';
    let tab = base;
    for (let n = 2; used.has(tab.toUpperCase()); n += 1) {
      const suffix = ' (' + n + ')';
      tab = base.slice(0, 31 - suffix.length) + suffix;
    }
    used.add(tab.toUpperCase());
    return tab;
  }

  function validationFor(cellRef, max, absentCodes) {
    const codes = absentCodes.map((c) => cellRef + '="' + c + '"').join(',');
    return {
      type: 'custom',
      allowBlank: true,
      formulae: ['OR(AND(ISNUMBER(' + cellRef + '),' + cellRef + '>=0,' + cellRef + '<=' + max + '),' + codes + ')'],
      showErrorMessage: true,
      errorStyle: 'stop',
      errorTitle: 'Not a valid mark',
      error: 'Enter a number from 0 to ' + max + ', or ' + absentCodes.join(' / ') + '.',
    };
  }

  /**
   * spec: { module, absentCodes, host, branch:{id,name}, cls:{id,name}, term:{id,name}, exam:{id,name},
   *         subjects:[{id,name,max,parts:[{name,max}],testId,testName}],
   *         sections:[{id,name,students:[{code,name}]}] }
   * module is 'otherExams' (the default) or 'tests'; term, testId and testName are for 'tests' only, where exam is
   * the evaluation ("PA III").
   * Returns an ExcelJS workbook: one tab per section and a hidden _meta tab that says what the file is for.
   */
  async function buildWorkbook(ExcelJS, spec) {
    const wb = new ExcelJS.Workbook();
    wb.creator = META_TAG;
    wb.created = new Date();
    const many = spec.subjects.length > 1;
    const absentCodes = spec.absentCodes || ABSENT_CODES;
    const subjects = spec.subjects.map((s) => Object.assign(
      { id: s.id, name: s.name, max: s.max, parts: s.parts || [], testId: s.testId, testName: s.testName },
      subjectColumns(s, many)
    ));
    const usedTabs = new Set([META_SHEET.toUpperCase()]);
    const metaSections = [];
    const grey = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEFEFEF' } };
    const headFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD9E8FB' } };
    const thin = { style: 'thin', color: { argb: 'FFBBBBBB' } };
    const border = { top: thin, left: thin, bottom: thin, right: thin };

    for (const section of spec.sections) {
      const tab = uniqueTabName(section.name, usedTabs);
      metaSections.push({ id: section.id, name: section.name, tab });
      const ws = wb.addWorksheet(tab, { views: [{ state: 'frozen', xSplit: 3, ySplit: 1 }] });

      const headers = [HEAD_SNO, HEAD_CODE, HEAD_NAME];
      const layout = []; // per subject: the column numbers of its cells and of its total
      for (const subject of subjects) {
        const first = headers.length + 1;
        headers.push(...subject.columns);
        const cols = subject.columns.map((_, i) => first + i);
        let totalCol = null;
        if (subject.totalHeader) { headers.push(subject.totalHeader); totalCol = headers.length; }
        layout.push({ subject, cols, totalCol });
      }
      ws.addRow(headers);
      const headRow = ws.getRow(1);
      headRow.height = 32;
      headRow.eachCell((cell) => {
        cell.font = { bold: true };
        cell.fill = headFill;
        cell.border = border;
        cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
      });
      ws.getColumn(1).width = 6;
      ws.getColumn(2).width = 18;
      ws.getColumn(3).width = 30;
      for (let c = 4; c <= headers.length; c += 1) ws.getColumn(c).width = 16;

      const students = section.students.slice().sort((a, b) =>
        String(a.name).localeCompare(String(b.name), 'en', { sensitivity: 'base' }));
      students.forEach((student, i) => {
        const r = i + 2;
        const fixed = [i + 1, String(student.code), student.name];
        fixed.forEach((value, c) => {
          const cell = ws.getCell(r, c + 1);
          cell.value = value;
          cell.fill = grey;
          cell.border = border;
          if (c === 1) cell.numFmt = '@';
          if (c !== 2) cell.alignment = { horizontal: 'center' };
        });
        for (const { subject, cols, totalCol } of layout) {
          const maxes = subject.parts.length ? subject.parts.map((p) => p.max) : [subject.max];
          cols.forEach((c, k) => {
            const cell = ws.getCell(r, c);
            cell.border = border;
            cell.alignment = { horizontal: 'center' };
            cell.protection = { locked: false };
            cell.dataValidation = validationFor(cell.address, maxes[k], absentCodes);
          });
          if (totalCol) {
            const range = ws.getCell(r, cols[0]).address + ':' + ws.getCell(r, cols[cols.length - 1]).address;
            const cell = ws.getCell(r, totalCol);
            cell.value = { formula: 'IF(COUNT(' + range + ')=0,"",SUM(' + range + '))' };
            cell.font = { bold: true };
            cell.fill = grey;
            cell.border = border;
            cell.alignment = { horizontal: 'center' };
          }
        }
      });
      await ws.protect('', {
        selectLockedCells: true, selectUnlockedCells: true,
        formatCells: true, formatColumns: true, formatRows: true, sort: true, autoFilter: true,
      });
    }

    const meta = {
      tag: META_TAG, version: VERSION, createdAt: new Date().toISOString(),
      module: spec.module || 'otherExams', absentCodes,
      host: spec.host || '', branch: spec.branch, cls: spec.cls, term: spec.term, exam: spec.exam,
      subjects, sections: metaSections,
    };
    const metaWs = wb.addWorksheet(META_SHEET, { state: 'hidden' });
    metaWs.getCell('A1').value = 'mcb-updater needs this tab to upload the marks. Do not edit or delete it.';
    metaWs.getCell('A2').value = JSON.stringify(meta);
    return wb;
  }

  /** A cell's plain value: formulas give their result, rich text gives its text. */
  function plain(value) {
    if (value == null) return null;
    if (typeof value !== 'object') return value;
    if (value instanceof Date) return value.toISOString();
    if ('result' in value) return plain(value.result);
    if ('formula' in value || 'sharedFormula' in value) return null; // a formula nobody has calculated yet
    if (Array.isArray(value.richText)) return value.richText.map((t) => t.text).join('');
    if ('text' in value) return plain(value.text);
    if ('error' in value) return String(value.error);
    return String(value);
  }

  /**
   * Reads a filled template (ArrayBuffer / Buffer). Returns
   * { meta, sections: [{ id, name, tab, found, problems, rows: [{ row, code, name, cells: {subjectId: [raw]}, totals: {subjectId: raw} }] }] }
   * Columns are found by their header text, so moving or adding columns is fine.
   */
  async function readWorkbook(ExcelJS, data) {
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(data);
    const metaWs = wb.getWorksheet(META_SHEET);
    if (!metaWs) {
      throw new Error('This file was not made by "Make template": its hidden ' + META_SHEET + ' tab is missing.');
    }
    let meta;
    try { meta = JSON.parse(String(plain(metaWs.getCell('A2').value))); } catch (e) { meta = null; }
    if (!meta || meta.tag !== META_TAG || !Array.isArray(meta.sections) || !Array.isArray(meta.subjects)) {
      throw new Error('The hidden ' + META_SHEET + ' tab was changed, so the file cannot be matched to an exam. Make a fresh template.');
    }
    if (!meta.module) meta.module = 'otherExams'; // files made before Scholastic Tests were supported

    const sections = meta.sections.map((sec) => {
      const out = { id: sec.id, name: sec.name, tab: sec.tab, found: false, problems: [], rows: [] };
      const ws = wb.getWorksheet(sec.tab);
      if (!ws) return out;
      out.found = true;

      const colOf = new Map();
      ws.getRow(1).eachCell((cell, colNumber) => {
        const key = norm(plain(cell.value));
        if (key && !colOf.has(key)) colOf.set(key, colNumber);
      });
      const need = (header) => {
        const col = colOf.get(norm(header));
        if (!col) out.problems.push('The column "' + header + '" is missing from the tab "' + sec.tab + '".');
        return col;
      };
      const codeCol = need(HEAD_CODE);
      const nameCol = colOf.get(norm(HEAD_NAME));
      const layout = meta.subjects.map((subject) => ({
        id: subject.id,
        cols: subject.columns.map(need),
        totalCol: subject.totalHeader ? colOf.get(norm(subject.totalHeader)) : null,
      }));
      if (out.problems.length) return out;

      for (let r = 2; r <= ws.rowCount; r += 1) {
        const row = ws.getRow(r);
        const entry = {
          row: r,
          code: plain(row.getCell(codeCol).value),
          name: nameCol ? plain(row.getCell(nameCol).value) : '',
          cells: {},
          totals: {},
        };
        for (const item of layout) {
          entry.cells[item.id] = item.cols.map((c) => plain(row.getCell(c).value));
          entry.totals[item.id] = item.totalCol ? plain(row.getCell(item.totalCol).value) : null;
        }
        out.rows.push(entry);
      }
      return out;
    });
    return { meta, sections };
  }

  /** "https://docs.google.com/spreadsheets/d/<id>/edit..." -> the link that downloads it as .xlsx, or null. */
  function googleSheetExportUrl(link) {
    const m = String(link || '').match(/docs\.google\.com\/spreadsheets\/d\/([A-Za-z0-9_-]{20,})/);
    return m ? 'https://docs.google.com/spreadsheets/d/' + m[1] + '/export?format=xlsx' : null;
  }

  return {
    VERSION, ABSENT_CODES, TEST_CODES, META_SHEET,
    norm, normCode, parseCell, sameMark, formatMark,
    checkParts, subjectColumns, computeSubject,
    evaluateSection, reconcileSection, summarizeSection, marksFor, diffMarks, verifyMarks, splitAbsentDoubt,
    mcbDate, parseDashboardIds, parseBranches, parseClasses, parseSections, parseExams, parseSubjectList,
    studentsQuerySubjects, entryClosed, parseSectionInfo, buildMcbCsv, uploadFields, uploadOutcome,
    parseTestsPage, parseOptions, parseTestSubjects, parseTests, findTest, parseUploadScreen, parseTestCsv, fillTestCsv,
    testListForm, testScreenQuery, testFileQuery, testViewQuery, testUploadFields, testUploadOutcome, readViewMarks,
    buildWorkbook, readWorkbook, googleSheetExportUrl,
  };
});
