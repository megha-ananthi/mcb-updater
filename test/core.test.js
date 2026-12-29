'use strict';
// Run with: node --test test/
// Every student here is made up.
const test = require('node:test');
const assert = require('node:assert/strict');
const ExcelJS = require('../vendor/exceljs.min.js');
const core = require('../core.js');

const SCIENCE = { id: 's1', name: 'SCIENCE', max: 20, parts: [{ name: 'Physics', max: 7 }, { name: 'Chemistry', max: 6 }, { name: 'Biology', max: 7 }] };
const MATHS = { id: 's2', name: 'MATHEMATICS', max: 20, parts: [] };

const SPEC = {
  host: 'demo.myclassboard.com',
  branch: { id: '1', name: 'Demo School' },
  cls: { id: '99', name: 'Grade 8' },
  exam: { id: '1595', name: 'CHAPTER TEST 1' },
  subjects: [SCIENCE],
  sections: [
    { id: '11', name: 'Section A', students: [{ code: '16XX000003', name: 'CHITRA K' }, { code: '16XX000001', name: 'ARUN M' }, { code: '16XX000002', name: 'BALA S' }] },
    { id: '12', name: 'Section B', students: [{ code: '17XX000010', name: 'DEVI R' }, { code: '17XX000011', name: 'ESWAR P' }] },
  ],
};

test('parseCell tells numbers, absent codes, blanks and junk apart', () => {
  assert.deepEqual(core.parseCell(4.5), { kind: 'num', value: 4.5 });
  assert.deepEqual(core.parseCell(' 6 '), { kind: 'num', value: 6 });
  assert.deepEqual(core.parseCell('ab'), { kind: 'absent', code: 'AB' });
  assert.equal(core.parseCell('').kind, 'blank');
  assert.equal(core.parseCell(null).kind, 'blank');
  assert.equal(core.parseCell('six').kind, 'bad');
  assert.equal(core.parseCell('-2').kind, 'bad');
});

test('parts must be two or more, differently named, and add up to the subject maximum', () => {
  assert.equal(core.checkParts(SCIENCE.parts, 20), null);
  assert.equal(core.checkParts([], 20), null); // no split
  assert.match(core.checkParts(SCIENCE.parts, 25), /add up to 20, but MCB expects 25/);
  assert.match(core.checkParts([{ name: 'A', max: 5 }, { name: 'a', max: 5 }], 10), /twice/);
  assert.match(core.checkParts([{ name: 'Theory', max: 20 }], 20), /two or more/);
});

test('a student total is the sum of the parts', () => {
  assert.equal(core.computeSubject([5, 3.5, 5.5], SCIENCE).mark, '14');
  assert.equal(core.computeSubject([6.5, 4.5, 3.5], SCIENCE).mark, '14.5');
  assert.equal(core.computeSubject([0.1, 0.2, 0], SCIENCE).mark, '0.3'); // no 0.30000000000000004
  assert.equal(core.computeSubject(['7', '6', '7'], SCIENCE).mark, '20');
});

test('a blank part counts as 0 with a warning; a fully blank row is not entered', () => {
  const res = core.computeSubject([6, 3.5, null], SCIENCE);
  assert.equal(res.status, 'ok');
  assert.equal(res.mark, '9.5');
  assert.match(res.warnings[0], /Biology is blank/);
  assert.equal(core.computeSubject([null, '', undefined], SCIENCE).status, 'blank');
});

test('absent codes pass through; mixing them with marks is an error', () => {
  assert.deepEqual(core.computeSubject(['a', null, null], SCIENCE).mark, 'A');
  assert.equal(core.computeSubject(['AB', 'AB', 'AB'], SCIENCE).mark, 'AB');
  assert.equal(core.computeSubject(['A', 3, null], SCIENCE).status, 'error');
  assert.equal(core.computeSubject(['A', 'L', null], SCIENCE).status, 'error');
});

test('marks above a maximum and junk are errors', () => {
  assert.match(core.computeSubject([7.5, 3, 3], SCIENCE).errors[0], /Physics: 7.5 is more than the maximum 7/);
  assert.match(core.computeSubject([5, 'x', 3], SCIENCE).errors[0], /Chemistry: "x" is not a mark/);
  assert.match(core.computeSubject([21], MATHS).errors[0], /more than the maximum 20/);
  assert.equal(core.computeSubject([18.5], MATHS).mark, '18.5');
});

// The shapes below are MCB's (taken from a capture of its Bulk Upload Marks/Grades page); the data is made up.
const STUDENTS_ANSWER = {
  ds1: [
    { StudentEnrollmentID: 31218, StudentEnrollmentCode: '16XX000001', StudentName: 'ARUN  M  ', FullName: 'ARUN  M  ' },
    { StudentEnrollmentID: 31253, StudentEnrollmentCode: '16XX000002', StudentName: 'BALA.S  ', FullName: 'BALA.S  ' },
    { StudentEnrollmentID: 31289, StudentEnrollmentCode: '16XX000003', StudentName: 'CHITRA K', FullName: 'CHITRA K' },
  ],
  ds2: '[{"SubjectName":" SCIENCE","SubjectID":"36513","SubjectSkillID":"-1","MaxMarks":"20.00","MinMarks":"0.00","MarksEntryLastDate":"11/24/2026 12:00:00 AM","Priority":"1","Status":"1"}]',
  ds3: '[]',
  ds4: [
    { StudentEnrollmentID: 31218, SubjectID: '36513', SubjectSkillID: '-1', MarksAcquired: '14.50', AbsentType: '', ExaminationMarksID: 9001 },
    { StudentEnrollmentID: 31253, SubjectID: '36513', SubjectSkillID: '-1', MarksAcquired: '-1.00', AbsentType: 'AB', ExaminationMarksID: 9002 },
  ],
  ds5: false,
};

test("MCB's lists are read into id and name", () => {
  assert.deepEqual(core.parseDashboardIds("<script> var BranchID1 = '35'; var OrgID = '7'; ... var AID = '18'; </script>"),
    { orgId: '7', branchId: '35', academicYearId: '18' });
  assert.deepEqual(core.parseBranches({ totRes: [{ BranchID: 35, BranchName: 'Demo School ' }, { BranchID: 35, BranchName: 'Demo School ' }] }),
    [{ id: '35', name: 'Demo School' }]);
  assert.deepEqual(core.parseClasses([{ ClassID: 99, ClassName: 'Grade 8' }]), [{ id: '99', name: 'Grade 8' }]);
  assert.deepEqual(core.parseSections([{ SectionID: 424, Section: 'Section A', BranchSectionID: 1779, Active: 1 }, { SectionID: 9, Section: 'Old', BranchSectionID: 5, Active: 0 }]),
    [{ id: '1779', name: 'Section A' }]);
  assert.deepEqual(core.parseSubjectList([{ Selected: false, Text: 'SCIENCE', Value: '36513,-1' }]), [{ id: '36513,-1', name: 'SCIENCE' }]);
  const exams = core.parseExams({ dt1: 2, dt2: [
    { ExamName: 'APRIL TEST ', ExaminationID: 14232, Date: '/Date(1776191400000)/' },
    { ExamName: 'NOVEMBER TEST', ExaminationID: 15955, Date: '/Date(1794162600000)/' },
  ] });
  assert.deepEqual(exams.map((e) => e.id), ['15955', '14232']); // newest first
  assert.equal(exams[1].name, 'APRIL TEST');
  assert.match(exams[0].label, /^NOVEMBER TEST \(\d+ Nov 2026\)$/);
});

test("a section's students, subjects and saved marks are read from MCB's answer", () => {
  const info = core.parseSectionInfo(STUDENTS_ANSWER);
  assert.deepEqual(info.students, [{ code: '16XX000001', name: 'ARUN M' }, { code: '16XX000002', name: 'BALA.S' }, { code: '16XX000003', name: 'CHITRA K' }]);
  assert.equal(info.subjects.length, 1);
  assert.deepEqual([info.subjects[0].id, info.subjects[0].name, info.subjects[0].max, info.subjects[0].lastDate],
    ['36513,-1', 'SCIENCE', 20, '11/24/2026 12:00:00 AM']);
  assert.deepEqual([...info.saved['36513,-1']], [['16XX000001', '14.50'], ['16XX000002', 'AB']]); // -1.00 means absent
  assert.equal(info.gradeOnly, false);
  assert.equal(core.studentsQuerySubjects([{ id: '36513,-1', name: 'SCIENCE' }, { id: '36514,-1', name: 'SOCIAL SCIENCE' }]),
    '36513,-1, SCIENCE$36514,-1, SOCIAL SCIENCE');
  // MCB answers 0 or nothing when a section has no students
  assert.deepEqual(core.parseSectionInfo({ ds1: 0, ds2: '', ds4: 0 }).students, []);
});

test("the upload file and its form fields match what MCB's page sends", () => {
  const info = core.parseSectionInfo(STUDENTS_ANSWER);
  const marks = new Map([['16XX000003', 'A'], ['16XX000001', '14.5']]);
  // roster order, only students with a mark, CRLF line ends
  assert.equal(core.buildMcbCsv(info.subjects[0], info.students, marks),
    'Student EnrollmentCode, SCIENCE\r\n16XX000001,14.5\r\n16XX000003,A\r\n');
  const ctx = { examId: '15955', examName: 'NOVEMBER TEST', classId: '99', sectionId: '1779', academicYearId: '18', branchId: '35' };
  assert.deepEqual(core.uploadFields(ctx, info.subjects[0]), {
    slectsubjectCount: '2',
    dlUploadingSubjects: '36513#-1# SCIENCE#0.00 #20.00#11/24/2026 12:00:00 AM',
    chktext: 'Student EnrollmentCode',
    CheckBoxList1values: 'StudentEnrollmentCode',
    ddlExamnameID: '15955',
    subjects: '36513,-1# SCIENCE',
    ClassID: '99',
    BranchSectionID: '1779',
    ddlExamname: 'NOVEMBER TEST',
    AcademicYearID: '18',
    BranchID: '35',
  });
});

test("MCB's answer to an upload is read as accepted or refused", () => {
  const refused = core.uploadOutcome({ dt1: '', dt2: '<b>Line number: 2  Code: 16XX000001</b>  >>These students marks are not in correct format<br/>', dt4: 0, dt7: '' });
  assert.equal(refused.ok, false);
  assert.equal(refused.message, 'Line number: 2 Code: 16XX000001 >>These students marks are not in correct format');
  assert.equal(core.uploadOutcome({ dt1: '[]', dt2: '', dt4: 1, dt7: '' }).ok, true);
  assert.equal(core.uploadOutcome({}).ok, false);
});

test('a subject is closed once its marks entry last date has passed', () => {
  assert.equal(core.entryClosed('11/24/2026 12:00:00 AM', new Date(2026, 10, 22)), false);
  assert.equal(core.entryClosed('11/24/2026 12:00:00 AM', new Date(2026, 10, 25)), true);
  assert.equal(core.entryClosed('', new Date()), false);
});

// ---- Scholastic Tests. Shapes are MCB's (from a capture of its Scholastic Test Marks Entry page); the data is made up.

const TEST_CTX = { branchId: '35', classId: '99', className: 'Grade 8', termId: '2843-2', examId: '6299-0', sectionId: '5962', sectionName: 'Section F' };
const PHYSICS = { id: '37940-0-0-0-0-0', name: 'PHYSICS', max: 13, testId: '191200', testName: 'Test - 1' };
const TEST_CSV = 'EnrollmentCode,ReferenceCode,RollNo,Name,PA III - Test - 1\r\n16XX000001,REF1,1,ARUN M,\r\n16XX000002,17/2020,2,BALA, S,\r\n16XX000003,,3,CHITRA K,\r\n';

test('the Scholastic Tests page flags are read, and another page is not taken for it', () => {
  const page = (assigned, locked) => "<h3> Test Marks Entry </h3><script> var BID = '35'; if ('" + assigned + "' == 1) {\n strURL = '/x'; } if ('" + locked + "' == 'True') { swal() }</script>";
  assert.deepEqual(core.parseTestsPage(page('', '')), { branchId: '35', assignedOnly: false, locked: false });
  assert.deepEqual(core.parseTestsPage(page('1', 'True')), { branchId: '35', assignedOnly: true, locked: true });
  assert.equal(core.parseTestsPage('<form id="login"></form>'), null);
});

test('terms, evaluations, subjects and tests are read', () => {
  assert.deepEqual(core.parseOptions([{ Text: 'Note Book\t (Formative)', Value: '6296-0' }]), [{ id: '6296-0', name: 'Note Book (Formative)' }]);
  const subjects = core.parseTestSubjects({
    MasterSubjects: [{ MasterSubjectID: 2 }, { MasterSubjectID: 1 }],
    subdata: [
      { MasterSubjectID: 1, SubjectID1: '37940-0-0-0-0-0', ShortCode: 'PHYSICS' },
      { MasterSubjectID: 2, SubjectID1: '36510-0-12719-29-1-0', ShortCode: 'II LANGUAGE-TAMIL', IsLanguage: true },
      { MasterSubjectID: 9, SubjectID1: '1-0-0-0-0-0', ShortCode: 'NOT SHOWN BY MCB' },
    ],
  });
  assert.deepEqual(subjects, [{ id: '36510-0-12719-29-1-0', name: 'TAMIL(II LANGUAGE)' }, { id: '37940-0-0-0-0-0', name: 'PHYSICS' }]);
  const tests = core.parseTests([
    { CCEScholasticTestID: 191200, TestSkillName: 'Test - 1', MaxMarks: 13, MarksEntryLastDate: '02 Jan 2027', IsOnlyGrade: false },
    { CCEScholasticTestID: 191201, TestSkillName: 'Graded', MaxMarks: 5, IsOnlyGrade: true },
  ]);
  assert.deepEqual(tests, [{ id: '191200', name: 'Test - 1', max: 13, lastDate: '02 Jan 2027' }]);
});

test('a column finds its live test by id, else by a name only one test has', () => {
  const tests = [{ id: '1', name: 'Test - 1' }, { id: '2', name: 'Test - 2' }, { id: '3', name: 'test - 2' }];
  assert.equal(core.findTest(tests, { testId: '2', testName: 'Test - 1' }).id, '2');
  assert.equal(core.findTest(tests, { testId: '77', testName: 'TEST - 1' }).id, '1');
  assert.equal(core.findTest(tests, { testId: '77', testName: 'Test - 2' }), null); // two of that name
});

test("the Scholastic Tests requests carry what MCB's page sends", () => {
  assert.deepEqual(core.testListForm(TEST_CTX, PHYSICS.id), {
    BranchSectionID: '5962', CCEvaluationID: '6299', SubjectID: '37940', ClassID: '99', languageTypeSubjectID: '0', BranchID: '35',
    isCoScholastic: 'false', IsGrade: 'false', Type: '1',
  });
  assert.deepEqual(core.testFileQuery(TEST_CTX, PHYSICS, '191200'), {
    ClassID: '99', BranchID: '35', BranchSectionID: '5962', SubjectID: '37940', languageTypeSubjectID: '0', languageTypeID: '0',
    AcademicPlaningTermID: '2', CCEValuationID: '6299', IsLanguage: '0', Isoptional: '0', CCEScholasticTestIDs: '191200', GridSortby: '1',
  });
  assert.deepEqual(core.testScreenQuery(TEST_CTX, PHYSICS, '191200'), {
    CCEScholasticTestIDs: '191200', SubjectName: 'PHYSICS', ClassName: 'Grade 8', Section: 'Section F', BranchID: '35', ClassID: '99',
    BranchSectionID: '5962', LanguageTypeID: '0', SubjectID: '37940', IsLanguage: '0', IsOptional: '0', IsGrade: 'false', GridSortby: '1',
  });
  assert.deepEqual(core.testUploadFields(TEST_CTX, PHYSICS, '191200'), {
    CCEScholasticTestIDs: '191200', CCEValuationID: '0', ClassID: '99', BranchID: '35', BranchSectionID: '5962', SubjectID: '37940',
    languageTypeSubjectID: '0', languageTypeID: '0', isCoScholastic: '1', AcademicPlaningTermID: '2', AssessmentID: 'undefined',
  });
  const tamil = core.testViewQuery(TEST_CTX, { id: '36510-0-12719-29-1-0', name: 'TAMIL' }, '5');
  assert.deepEqual([tamil.languageTypeSubjectID, tamil.LanguageTypeID, tamil.IsLanguage, tamil.IsOptional], ['12719', '29', '1', '0']);
});

test("MCB's upload screen gives the column title and any reason it is closed", () => {
  const screen = (evaluator, down) => '<input type="hidden" id="hdnTestNamesChk" value="PA III &amp; IV - Test - 1" /><input type="hidden" id="hdnTestNamesDown" value="' + down + "\" /><script>var IsEvaluatorAssigned = '" + evaluator + "';</script>";
  assert.deepEqual(core.parseUploadScreen(screen('False', '0~~~01 Nov 2026 (Test - 1)')), { title: 'PA III & IV - Test - 1', blocked: null });
  assert.match(core.parseUploadScreen(screen('True', '0~~~x')).blocked, /evaluators assigned/);
  assert.match(core.parseUploadScreen(screen('False', '1~~~05 Jan 2027 (Test - 1)')).blocked, /before 05 Jan 2027/);
  assert.equal(core.parseUploadScreen('<html>login</html>'), null);
});

test("MCB's test file is filled in place; students without a mark are left out", () => {
  const csv = core.parseTestCsv(TEST_CSV);
  assert.equal(csv.title, 'PA III - Test - 1');
  assert.deepEqual(csv.rows.map((r) => [r.code, r.name]), [['16XX000001', 'ARUN M'], ['16XX000002', 'BALA, S'], ['16XX000003', 'CHITRA K']]);
  const out = core.fillTestCsv(csv, new Map([['16XX000002', '11.5'], ['16XX000003', 'AB(I)'], ['16XX000999', '3']]));
  assert.equal(out.text, 'EnrollmentCode,ReferenceCode,RollNo,Name,PA III - Test - 1\r\n16XX000002,17/2020,2,BALA, S,11.5\r\n16XX000003,,3,CHITRA K,AB(I)\r\n');
  assert.equal(out.filled, 2);
  assert.deepEqual(out.missing, ['16XX000999']);
  assert.throws(() => core.parseTestCsv('<!doctype html><title>Login</title>'), /did not send its marks file/);
});

test("only MCB's exact success text counts as saved", () => {
  assert.equal(core.testUploadOutcome('Saved Successfully.').ok, true);
  const refused = core.testUploadOutcome('<br/>These students marks are not in correct format,<br/> please check');
  assert.deepEqual(refused, { ok: false, message: 'These students marks are not in correct format, please check' });
  assert.equal(core.testUploadOutcome({ ok: 1 }).ok, false);
  assert.equal(core.testUploadOutcome(null).ok, false);
});

test('View Marks is read only when it is unmistakable', () => {
  const T = (...rows) => rows.map((cells, r) => cells.map((c) => (Array.isArray(c) ? { text: c[0], span: c[1], head: r === 0 } : { text: String(c), span: 1, head: r === 0 })));
  const codes = ['16XX000001', '16XX000002'];
  const good = T(['No', 'Code', 'Name', 'PA III - Test - 1 (13)'], [1, '16XX000001', 'ARUN M', '11.50'], [2, '16XX000002', 'BALA S', '-']);
  assert.deepEqual([...core.readViewMarks([T(['x']), good], codes, 'Test - 1').marks], [['16XX000001', '11.50'], ['16XX000002', '']]);
  const none = (table, name) => assert.equal(core.readViewMarks([table], codes, 'Test - 1').marks, null, name);
  none(T(['Code', 'Test - 10'], ['16XX000001', 5], ['16XX000002', 6]), 'another test');
  none(T(['Code', 'Test - 1 Max', 'Test - 1 Got'], ['16XX000001', 13, 5], ['16XX000002', 13, 6]), 'two columns');
  none(T(['Code', 'Test - 1'], ['16XX000001', 5]), 'a student is missing');
  none(T(['Code', 'Test - 1'], ['16XX000001', '5 / 13'], ['16XX000002', 6]), 'not a plain mark');
  none(T(['Code', 'Test - 1'], ['16XX000001', 'x', 5], ['16XX000002', 'y', 6]), 'columns do not line up');
  none(T([['PA III - Test - 1', 2]], ['16XX000001', 5], ['16XX000002', 6]), 'a banner is not a column title');
  const odd = core.readViewMarks([T(['Code', 'Score'], ['16XX000001', 5], ['16XX000002', 6])], codes, 'Test - 1');
  assert.deepEqual(odd, { marks: null, titles: ['Code', 'Score'] }); // titles only, no student data
});

test('an absent code that comes back as 0 is unclear, not wrong', () => {
  const sent = new Map([['1', 'AB'], ['2', 'AB'], ['3', '5'], ['4', 'EX'], ['5', 'AB']]);
  const wrong = core.verifyMarks(sent, new Map([['1', '0.00'], ['2', ''], ['3', '0'], ['4', 'AB'], ['5', 'AB']]));
  const split = core.splitAbsentDoubt(wrong, true);
  assert.deepEqual(split.wrong.map((w) => w.code), ['2', '3']);
  assert.deepEqual(split.unclear.map((w) => w.code), ['1', '4']);
  assert.equal(core.splitAbsentDoubt(wrong, false).unclear.length, 0);
});

test('a Scholastic Tests sheet has a column per subject and takes only that page\'s codes', async () => {
  const chemistry = { id: '37941-0-0-0-0-0', name: 'CHEMISTRY', max: 13, testId: '2', testName: 'Test - 1' };
  const biology = { id: '37942-0-0-0-0-0', name: 'BIOLOGY', max: 14, testId: '3', testName: 'Test - 1' };
  const spec = Object.assign({}, SPEC, {
    module: 'tests', absentCodes: core.TEST_CODES, term: { id: '2843-2', name: 'TERM-II' }, exam: { id: '6299-0', name: 'PA III' },
    subjects: [PHYSICS, chemistry, biology],
  });
  const read = await filledTemplate(spec, (wb) => {
    const a = wb.getWorksheet('Section A');
    assert.deepEqual(a.getRow(1).values.slice(4), ['PHYSICS (13)', 'CHEMISTRY (13)', 'BIOLOGY (14)']);
    const rule = a.getCell('D2').dataValidation;
    assert.ok(rule.formulae[0].length < 255 && rule.error.length < 255); // Excel's limits
    assert.match(rule.formulae[0], /"AB\(NI\)"/);
    a.getCell('D2').value = 11.5; a.getCell('E2').value = 'leave'; // ARUN: biology not entered yet
    a.getCell('D3').value = 'A'; // BALA: a code of the other page
  });
  assert.equal(read.meta.module, 'tests');
  assert.equal(read.meta.term.id, '2843-2');
  assert.deepEqual(read.meta.subjects.map((s) => [s.testId, s.testName]), [['191200', 'Test - 1'], ['2', 'Test - 1'], ['3', 'Test - 1']]);
  const a = core.evaluateSection(read.sections[0], read.meta);
  assert.deepEqual([...core.marksFor(a, PHYSICS.id)], [['16XX000001', '11.5']]);
  assert.deepEqual([...core.marksFor(a, chemistry.id)], [['16XX000001', 'Leave']]); // in MCB's spelling
  assert.equal(core.marksFor(a, biology.id).size, 0);
  assert.match(a.rows[1].errors[0], /PHYSICS: "A" is not a mark. Use a number, or AB \/ Leave/);
});

test('a blank row is no error when only some subjects were asked for', () => {
  const meta = { subjects: [{ id: 'T', name: 'TAMIL', max: 10 }, { id: 'H', name: 'HINDI', max: 10 }] };
  const row = (n, code, t, h) => ({ row: n, code, name: code, cells: { T: [t], H: [h] }, totals: {} });
  const judge = (rows, only) => core.reconcileSection(core.evaluateSection({ id: '1', name: 'Section A', tab: 'A', found: true, problems: [], rows }, meta), [{ code: 'X1', name: 'X1' }], only);
  const filled = judge([row(2, 'X1', 9, null), row(3, 'X2', null, null)], true); // X2 takes Hindi, not entered yet
  assert.equal(core.summarizeSection(filled, meta.subjects).blocked, false);
  assert.match(judge([row(2, 'X2', 9, null)], true).rows[0].errors[0], /not in MCB's list/); // a mark for a stranger
  assert.match(judge([row(2, 'X2', null, null)]).rows[0].errors[0], /not in MCB's list/); // Other Exams: as before
});

test('a template made before Scholastic Tests still reads as Other Exams', async () => {
  const wb = await core.buildWorkbook(ExcelJS, SPEC);
  wb.getWorksheet('Section A').getCell('D2').value = 'L';
  const cell = wb.getWorksheet('_meta').getCell('A2');
  const old = JSON.parse(cell.value);
  delete old.module; delete old.absentCodes; delete old.term; old.version = '0.1.0';
  cell.value = JSON.stringify(old);
  const read = await core.readWorkbook(ExcelJS, await wb.xlsx.writeBuffer());
  assert.equal(read.meta.module, 'otherExams');
  assert.deepEqual([...core.marksFor(core.evaluateSection(read.sections[0], read.meta), 's1')], [['16XX000001', 'L']]);
});

async function filledTemplate(spec, fill) {
  const wb = await core.buildWorkbook(ExcelJS, spec);
  if (fill) fill(wb);
  const bytes = await wb.xlsx.writeBuffer();
  return core.readWorkbook(ExcelJS, bytes);
}

test('the template has one tab per section, sorted by name, and reads back', async () => {
  const wb = await core.buildWorkbook(ExcelJS, SPEC);
  assert.deepEqual(wb.worksheets.map((w) => w.name), ['Section A', 'Section B', '_meta']);
  const a = wb.getWorksheet('Section A');
  assert.deepEqual(a.getRow(1).values.slice(1), ['S.No', 'Enrollment code', 'Name', 'Physics (7)', 'Chemistry (6)', 'Biology (7)', 'SCIENCE TOTAL (20)']);
  assert.deepEqual([2, 3, 4].map((r) => a.getCell(r, 3).value), ['ARUN M', 'BALA S', 'CHITRA K']);
  assert.equal(a.getCell('G2').value.formula, 'IF(COUNT(D2:F2)=0,"",SUM(D2:F2))');
  assert.equal(wb.getWorksheet('_meta').state, 'hidden');

  const read = await filledTemplate(SPEC);
  assert.equal(read.meta.exam.id, '1595');
  assert.equal(read.sections.length, 2);
  assert.equal(read.sections[0].rows.length, 3);
  const judged = core.evaluateSection(read.sections[0], read.meta);
  // nothing filled yet: every student is "not entered" and nothing would be uploaded
  assert.deepEqual(core.summarizeSection(judged, read.meta.subjects), { toWrite: 0, absent: 0, blank: 3, errors: 0, warnings: 0, blocked: false });
  assert.equal(core.marksFor(judged, 's1').size, 0);
});

test('a filled template gives the marks to upload and flags the bad rows', async () => {
  const read = await filledTemplate(SPEC, (wb) => {
    const a = wb.getWorksheet('Section A');
    a.getCell('D2').value = 5; a.getCell('E2').value = 3.5; a.getCell('F2').value = 5.5; // ARUN 14
    a.getCell('D3').value = 'A';                                                         // BALA absent
    a.getCell('D4').value = 6; a.getCell('E4').value = 3.5;                              // CHITRA 9.5, Biology blank
    const b = wb.getWorksheet('Section B');
    b.getCell('D2').value = 9; b.getCell('E2').value = 1; b.getCell('F2').value = 1;     // DEVI: Physics over 7
  });
  const [a, b] = read.sections.map((s) => core.evaluateSection(s, read.meta));

  core.reconcileSection(a, SPEC.sections[0].students);
  assert.deepEqual([...core.marksFor(a, 's1')], [['16XX000001', '14'], ['16XX000002', 'A'], ['16XX000003', '9.5']]);
  assert.deepEqual(core.summarizeSection(a, read.meta.subjects), { toWrite: 3, absent: 1, blank: 0, errors: 0, warnings: 1, blocked: false });

  // MCB now has a student who joined after the template was made
  core.reconcileSection(b, SPEC.sections[1].students.concat([{ code: '17XX000012', name: 'FATHIMA N' }]));
  const sum = core.summarizeSection(b, read.meta.subjects);
  assert.equal(sum.blocked, true);
  assert.equal(sum.errors, 1);
  assert.equal(sum.blank, 1); // ESWAR P has no marks yet
  assert.match(b.warnings[0], /1 student\(s\) in MCB are not in this tab.*FATHIMA N \(17XX000012\)/);
});

test('students unknown to MCB, duplicate codes and renamed tabs are caught', async () => {
  const read = await filledTemplate(SPEC, (wb) => {
    const a = wb.getWorksheet('Section A');
    a.getCell('D2').value = 5;
    a.getCell('B3').value = '16XX000001'; a.getCell('D3').value = 4; // same code twice
    a.getCell('B4').value = '99ZZ000000'; a.getCell('D4').value = 4; // not in MCB
    wb.getWorksheet('Section B').name = 'B renamed';
  });
  const [a, b] = read.sections.map((s) => core.evaluateSection(s, read.meta));
  core.reconcileSection(a, SPEC.sections[0].students);
  assert.match(a.rows[1].errors[0], /also in row 2/);
  assert.match(a.rows[2].errors[0], /not in MCB's list/);
  assert.match(b.errors[0], /tab "Section B" is missing/);
});

test('two subjects in one sheet keep their columns apart', async () => {
  const spec = Object.assign({}, SPEC, { subjects: [SCIENCE, MATHS] });
  const read = await filledTemplate(spec, (wb) => {
    const a = wb.getWorksheet('Section A');
    assert.deepEqual(a.getRow(1).values.slice(4), ['SCIENCE: Physics (7)', 'SCIENCE: Chemistry (6)', 'SCIENCE: Biology (7)', 'SCIENCE TOTAL (20)', 'MATHEMATICS (20)']);
    a.getCell('D2').value = 7; a.getCell('E2').value = 6; a.getCell('F2').value = 7;
    a.getCell('H2').value = 18.5;
  });
  const a = core.evaluateSection(read.sections[0], read.meta);
  assert.deepEqual([...core.marksFor(a, 's1')], [['16XX000001', '20']]);
  assert.deepEqual([...core.marksFor(a, 's2')], [['16XX000001', '18.5']]);
});

test('a file that is not a template is refused', async () => {
  const wb = new ExcelJS.Workbook();
  wb.addWorksheet('A').getCell('A1').value = 'hello';
  await assert.rejects(core.readWorkbook(ExcelJS, await wb.xlsx.writeBuffer()), /not made by "Make template"/);
});

test('diff and verify compare marks by value', () => {
  const next = new Map([['1', '14'], ['2', '9.5'], ['3', 'A'], ['4', '7']]);
  const old = new Map([['1', '14.0'], ['2', '8'], ['3', 'a'], ['4', '']]);
  assert.deepEqual(core.diffMarks(next, old), { fresh: 1, same: 2, changed: [{ code: '2', from: '8', to: '9.5' }] });
  assert.deepEqual(core.verifyMarks(next, new Map([['1', 14], ['2', '9.50'], ['3', 'A']])), [{ code: '4', sent: '7', found: '' }]);
});

test('a Google Sheets link becomes its .xlsx download link', () => {
  assert.equal(
    core.googleSheetExportUrl('https://docs.google.com/spreadsheets/d/1AbCdEfGhIjKlMnOpQrStUvWxYz012345/edit?gid=5#gid=5'),
    'https://docs.google.com/spreadsheets/d/1AbCdEfGhIjKlMnOpQrStUvWxYz012345/export?format=xlsx'
  );
  assert.equal(core.googleSheetExportUrl('https://example.com/x'), null);
});
