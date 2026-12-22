# Apps Script setup

The public page reads the existing `NhiemVu` sheet and the `NhanSu` sheet.
The task sheet keeps its original six columns; the script adds a
`Thời điểm hoàn thành` column without removing existing data. The script creates or expands
`NhanSu` with `ID`, name, status, date of birth, qualification, position, and
assigned specialty columns. Date of birth is returned only to an authenticated
manager; public views receive the other profile fields.

1. Make a backup copy of the spreadsheet before changing its script.
2. Replace the existing Apps Script source with `Code.gs` from this folder.
   The existing `NhiemVu` sheet and its data are retained.
3. In Apps Script **Project Settings → Script properties**, add:
   - `ADMIN_EMAIL`: the single manager email
   - `ADMIN_PASSWORD`: a new strong password (do not reuse any password shown
     in earlier screenshots or code)
4. Deploy the project as a web app that executes as the spreadsheet owner and
   is accessible to anyone. Update the existing deployment to a new version.
5. Keep that deployment URL in `PUBLIC_API_URL`, `ADMIN_AUTH_URL`, and
   `ADMIN_MUTATION_URL` in the website configuration.

The script requires a spreadsheet-bound Apps Script project. Public reads
return active staff names, qualifications, positions, responsibilities, and
task fields. Every write operation requires a short-lived admin session token.
Deleted tasks are copied to `NhiemVu_Archive` first.

Only a signed-in manager can use the task-board check mark to complete a task.
The server records its completion time; the public board shows whether that
date is on or before the deadline. The due date is red when it is overdue or
within two days, black when farther away, and blue after completion.

The task-row **Nộp báo cáo** button opens the Form with the assigned staff
member, task title, and submission type prefilled. The related `entry.*` IDs
are set in `FORM_ENTRY_NAMES` in `index.html`; if the Form questions are
recreated, generate a new prefilled link and update those IDs.

The weekly calendar uses the `LichTuan` sheet, which the script creates when
needed. Calendar entries are public to view; create, update, and delete
actions require a manager session. Entries include date, optional times,
activity, participants, location, and notes.

To mark tasks complete when a report is submitted:

1. Set the Google Form response destination to this same spreadsheet.
2. Make its questions match `FORM_RESPONSE_HEADERS` near the top of `Code.gs`,
   or change those values to the exact response-sheet column headings. The
   expected fields are staff name, task title, submission type, work content,
   and uploaded report file. The Form must also include its normal timestamp.
   The defaults match the current Form headings: `Họ Tên`, `Nhiệm vụ`,
   `Loại nộp`, `Nội dung công việc`, and `File đính kèm`.
3. In Apps Script **Triggers**, add a trigger for `onFormSubmit`, event source
   **From spreadsheet**, event type **On form submit**, then authorize it.
4. Submit a test report. The backend marks a task complete only when the
   selected staff name matches the task assignee and exactly one task matches
   the submitted title and name. Each accepted submission is retained in the
   restricted `BaoCao` sheet; the public board exposes only the latest report
   and the resubmission count.

This name comparison checks the submitted name against the assignment; it does
not authenticate the sender's identity. Google Form responses and the task
spreadsheet must remain restricted to managers.
