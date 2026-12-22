# Apps Script setup

The public page reads the existing `NhiemVu` sheet and the `NhanSu` sheet.
The first sheet keeps the original six columns; the script creates `NhanSu`
with `ID`, `Họ và tên`, and `Trạng thái` headers when needed.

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

The script requires a spreadsheet-bound Apps Script project. Public reads only
return staff names and task fields. Every write operation requires a short-lived
admin session token. Deleted tasks are copied to `NhiemVu_Archive` first.
