# MCB marks updater

A teacher fills the marks for a whole class in one sheet (one tab per section), and this tool writes them into
MyClassBoard (MCB) section by section. It fills two MCB pages:

| In the panel | MCB page | Science there |
|---|---|---|
| Scholastic Tests (Grade Book) | CBSE and State → Grade Book → Scholastic Test Marks Entry | PHYSICS, CHEMISTRY and BIOLOGY are separate subjects. The sheet has a column for each, and each goes to MCB as its own file |
| Other Exams | CBSE and State → Other Exams → Bulk Upload Marks/Grades | one SCIENCE mark. The sheet can split it into parts (Physics 7 + Chemistry 6 + Biology 7) and MCB gets the total |

**Status:** Other Exams is in use on the live MCB. Scholastic Tests is new; see
[First run of Scholastic Tests](#first-run-of-scholastic-tests).

## How it works

It is a bookmarklet. The teacher logs in to MCB as usual and clicks a bookmark. That loads `mcb-updater.js` from
this site into the MCB page, where it runs with her own session. No password is handled, and marks go from her
sheet to MCB and nowhere else. A normal website cannot do this: the browser does not let another site use her
MCB login.

1. **Make template.** Pick the MCB page, branch, class, sections, the evaluation (with its term) or examination, and
   the subject(s). The panel reads every ticked section's student list from MCB and downloads one `.xlsx`: a tab per
   section with `S.No | Enrollment code | Name | <a column per subject or part>`, a TOTAL where a subject is split,
   and a hidden `_meta` tab that records what the file is for. Templates made by version 0.1.0 still upload.
2. **Fill.** In Google Sheets or Excel. A fully blank student or subject is left "not entered". In a split subject a
   blank part counts as 0. Codes for an absent student: Scholastic Tests take `AB`, `Leave`, `AB(I)`, `AB(NI)`, `AM`,
   `EX`, `DP`, `NA`, `RS`, `UFM`, `LS`; Other Exams take `A`, `AB`, `L`, `AM`.
3. **Upload marks.** Give the panel the `.xlsx` file or a Google Sheets link (shared as "Anyone with the link").
   The file says which MCB page it belongs to. Every row is checked against MCB's current student list, and a
   preview per section is shown. A section with any error is skipped whole. On Upload it sends MCB one CSV per
   section and subject (only students who have a mark), then reads the section back and compares. It stops at the
   first section that is refused or does not match, and says which subjects MCB had already taken.

## Files

| File | What it is |
|---|---|
| `index.html` | The page with the bookmark to drag and the steps for the teacher |
| `mcb-updater.js` | The panel and the MCB calls (`createTestsApi`, `createOtherExamsApi`) |
| `core.js` | Marks arithmetic, sheet checks, MCB's request and response formats, the `.xlsx` template. No page, no network |
| `vendor/exceljs.min.js` | ExcelJS 4.4.0 (MIT), reads and writes `.xlsx`. sha256 `7e49da68…f742c9` |
| `test/core.test.js` | Tests for `core.js` |
| `test/harness.html` | A fake MCB page to try the panel without touching real marks |
| `discovery/` | Captures from the real portal. Git-ignored, never commit it |

No build step. Plain JavaScript.

## Try it

```bash
node --test test/core.test.js
```

```bash
python3 -m http.server 8765 --bind 127.0.0.1
```

Then open `http://localhost:8765/test/harness.html`, press "Open the panel", make a template, and press "Hand the
panel a filled sample sheet". The controls on that page choose the kind of sheet, add a mistake to it, and make the
fake MCB drop a mark, refuse a file, or show a View Marks screen the tool does not know.

## MCB endpoints

MCB has no public API docs. The panel makes the same requests as MCB's own pages. They are same-origin, use the
login cookie, and carry `X-Requested-With: XMLHttpRequest`. The calls are in `mcb-updater.js`; the formats are in the
two "MCB's wire formats" parts of `core.js`.

### Scholastic Tests

| Need | Request | Notes |
|---|---|---|
| The page's own settings | `GET /GradeBook/TestMarksEntryCreation/` | `BID` (the login's branch), which subject list to use, whether the academic year is locked |
| Branches, classes, sections | `POST /MasterData/GetBranchLocationsForSearchForstudent?OrganisationID=`, `POST /AzureClass/GetClassesbyAzure?BranchID=`, `POST /AzureClass/GetSectionsbyAzure?ClassID=&BranchID=` | |
| Terms | `POST /GradeBook/GetAcademicPlaningTerms?ClassID=&BranchID=` | `Value` is `2843-2`; later calls use the part after the dash |
| Evaluations | `POST /CCE/GetCCEEvaluations?ClassID=&BranchID=&AcademicPlaningTermID=` | `Value` is `6299-0`; later calls use the part before the dash |
| Subjects | `POST /Subject/GetAccessLevelWiseSubjects_Test_SubjectsGrouping_New` | `SubjectID1` is `SubjectID-type-languageTypeSubjectID-languageTypeID-IsLanguage-Optional` |
| Tests open for upload | `POST /GradeBook/GetClassCCEScholasticTestsData` with `Type=1` | id, name, `MaxMarks`, last date. Asked for each section and subject |
| Upload screen | `POST /GradeBook/UploadStuListMarksEntryManually` | the column title MCB expects, "evaluators assigned", "not before this date" |
| MCB's file | `POST /GradeBook/Download_StuTestNameResult`, then `GET /GradeBook/DownloadTestMarksCsv?path=&filename=&folder=` | students and their lines |
| Upload | `POST /GradeBook/UploadBulkTestMarks` | multipart: the CSV as `FileID` plus `core.testUploadFields()`. Saved only if the answer is exactly `"Saved Successfully."` |
| Saved marks | `POST /GradeBook/StuListMarksViewManually` | the View Marks screen, HTML |

The uploaded file is MCB's own file with the mark added at the end of a student's line:

```
EnrollmentCode,ReferenceCode,RollNo,Name,PA III - Test - 1
16XX010052,REF01,1,STUDENT NAME,11.5
```

### Other Exams

| Need | Request | Notes |
|---|---|---|
| Organisation and academic year ids | `GET /Examination/OtherExaminationsDashboard/` | read from `var OrgID`, `var AID` in the page |
| Branches | `POST /MasterData/GetBranchLocationsForSearchForstudent` | form: `OrganisationID` |
| Classes | `POST /AzureClass/GetClassesbyAzure` | form: `BranchID` |
| Sections | `POST /AzureClass/GetSectionsbyAzure?ClassID=&BranchID=&AcademicYearID=` | the section id used everywhere is `BranchSectionID` |
| Examinations | `POST /Examination/GetExamsByBranchSectionByAcademicYearID` | form: `classId`, `BranchSectionID`, `AcademicYearID`, `BranchID`; asked for the first section |
| Subjects | `POST /Examination/GetSubjectsByExaminationByBranchID?ExaminationId=&ClassID=&BranchID=` | `Value` is `SubjectID,SubjectSkillID` |
| Students, maximum marks, saved marks | `POST /Examination/GetStrudents` | form: `chksub`, `ExaminationId`, `BranchSectionID`, `AcademicYearID`, `BranchID`. `ds1` students, `ds2` subjects with `MaxMarks` and `MarksEntryLastDate`, `ds4` saved marks (`-1.00` = absent, with `AbsentType`), `ds5` grades-only flag |
| Upload | `POST /Examination/SaveBulkExaminationMarksTosheet` | multipart: the CSV as `FileUpload2` plus the fields in `core.uploadFields()`. Answer: `dt4` is 0 when nothing was saved, `dt2` / `dt7` hold the message |

The page is CBSE and State → Other Exams → Marks Entry Dashboard → Proceed to Enter Marks → Bulk Upload Marks/Grades.

The uploaded file is what MCB's "Upload marks" tab takes with only "Student EnrollmentCode" ticked:

```
Student EnrollmentCode, SCIENCE
16XX010052,14.5
16XX010087,A
```

MCB refuses a line with an empty mark, so students without a mark are left out of the file.

Examinations that take grades instead of marks use other MCB requests and are refused by the panel.

## How an upload is checked

The panel does not take MCB's "uploaded" answer on trust. After each section's file is sent, it asks MCB for
that section again and compares every mark with the sheet. If MCB did not save a mark, or kept an older value,
the panel names the student and stops there, so the sections after it are not sent.

Before uploading, the preview lists every mark that would replace one already saved in MCB.

"Tick only the first section" uploads one section on its own, which is a quick way to look at the result in MCB
before sending a whole class.

## First run of Scholastic Tests

The requests come from a capture of MCB's page, but that capture held only an upload MCB refused (a file without
marks), and not the View Marks screen. So upload one section first and compare Physics, Chemistry and Biology with
MCB's View Marks. That settles that MCB takes a file listing only some of the students, and that it replaces a mark
it already has.

The panel reads View Marks only when it is unmistakable: one table with every student's enrollment code and exactly
one column titled with the test. Otherwise it says "NOT CHECKED" and writes the screen's column titles (no names, no
marks) to the log. With those, `core.readViewMarks` can be taught the real screen. MCB records an absent student as
zero, so a code that comes back as 0 is also reported as not checked.
