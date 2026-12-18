# RollCall | Windows setup and staff guide

This is a mobile-friendly web app for one school. One Windows computer runs Python, FastAPI and a local SQLite database. Staff use their browsers. No separate database server or phone installation is needed. School dates use India time. Internet is needed to install packages. Daily use can stay on the local network.

## 1. Install on the host computer

Use an access-controlled Windows account. Keep the folder on a local disk outside shared or synced folders. Use a separate folder for practice with fictional data. Download RollCall.zip into Downloads. Open PowerShell. If you already have Python 3.12 with the py launcher, skip this installation command.

~~~powershell
winget install --exact --id Python.Python.3.12
~~~

Close and reopen PowerShell. If winget is unavailable, install Python 3.12 with the launcher from https://www.python.org/downloads/windows/ first.

~~~powershell
Expand-Archive -LiteralPath "$HOME\Downloads\RollCall.zip" -DestinationPath "$HOME\SchoolApps"
Set-Location "$HOME\SchoolApps\RollCall"
py -3.12 --version
py -3.12 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe app.py admin
~~~

Enter a unique admin password twice, 12 to 256 characters. The terminal hides it while you type. The username is admin. The command also resets an existing admin password and signs out that account.

## 2. Set up teachers and start

~~~powershell
.\.venv\Scripts\python.exe app.py teacher priya 8 A
.\.venv\Scripts\python.exe app.py teacher neha 8 B
.\.venv\Scripts\python.exe app.py
~~~

Replace the example usernames, classes and sections with your own. Choose a different password for each staff member. Each teacher login covers one class and section. The admin manages all sections. Open http://127.0.0.1:8000 on this computer. Leave the PowerShell window running. Press Ctrl+C to stop. On later days double-click Start.cmd for local use.

## 3. Add students

1. Sign in as admin. Open Students → Add student, or Students → Import Excel. Use Students.xlsx for a blank workbook. Example.xlsx contains two fictional students for testing in a separate practice installation.
2. Put headers in row 1 of the first sheet. Keep the column names. Required columns are Student Name, Admission Number, Roll Number, Class and Section. Optional columns are Father's Name, Mother's Name, Guardian Name and Parent Phone. You can also use Parent Name for Guardian Name. Extra columns are ignored.
3. Format identifiers and phone numbers as Text before entering them. Excel can otherwise remove leading zeros. Use consistent values such as 8 and A. Admission numbers are unique across the school, including archived records. Active roll numbers must be unique within each class and section. 01 and 1 are distinct. Identifiers, class and section are uppercased.
4. Import up to 5,000 students per .xlsx file, 5 MB maximum, 50 columns and 20 MB uncompressed. Use plain values. Remove formulas, hidden rows you do not want, title rows and merged cells. Save older .xls files as .xlsx first. Import only trusted school workbooks.
5. An invalid row cancels the batch. Fix the indicated row and retry. Import adds new students only. Use Edit for corrections and transfers. Archive removes a student from active lists and keeps saved registers. There is no undo button for archiving.

## 4. Daily attendance and reports

Choose Attendance, class, section and date. Mark exceptions first, then use Mark unmarked present. Review counts, tap Save attendance and wait for Saved. A teacher can correct previous entries in their assigned section. Reload if another user saved first. Only the latest status and last editor are kept. The app does not keep a full edit history.

The first save fixes the student list and roll numbers for that day. Complete the roster before saving. Unsaved dates, including past dates, use the current roster and exclude students already marked elsewhere that day. Student names and admission numbers in reports reflect current details. A student added later cannot be inserted into a saved register through the interface.

Reports → select section and dates → Export Excel. Counts represent entries over the date range. Days without a saved register are excluded. Sign out after use. Sessions expire after eight hours.

## 5. Access from school Wi-Fi

Local mode only accepts connections on the host. For multiple devices use the built-in HTTPS mode. Have school IT configure a stable LAN address, an internal DNS name such as attendance.school.example pointing to it, and a trusted TLS certificate for that exact name. The example name must be replaced. IT should supply a PEM certificate chain named school.crt and its matching PEM private key named school.key in the project folder. Restrict key access to the server operator. Never distribute the key to phones. Use a certificate trusted by the staff devices and check its renewal date.

On the host, inspect the network and files in PowerShell.

~~~powershell
Set-Location "$HOME\SchoolApps\RollCall"
Get-NetIPConfiguration
Get-NetConnectionProfile
Test-Path .\school.crt
Test-Path .\school.key
~~~

Both file checks must return True. HTTPS mode listens on all interfaces. IT should limit incoming TCP 8443 to the staff network. For a Windows Private network, an administrator can run this example in elevated PowerShell after replacing the sample subnet with the actual staff subnet. Review existing broad Python firewall exceptions as well.

~~~powershell
New-NetFirewallRule -DisplayName "RollCall staff HTTPS" -Direction Inbound -Action Allow -Protocol TCP -LocalPort 8443 -RemoteAddress "192.168.10.0/24" -Profile Private
~~~

Run the server in a regular PowerShell window.

~~~powershell
Set-Location "$HOME\SchoolApps\RollCall"
.\.venv\Scripts\python.exe app.py school
~~~

From another staff computer, substitute the actual host name.

~~~powershell
Test-NetConnection attendance.school.example -Port 8443
~~~

Open https://attendance.school.example:8443 using the real name on staff Wi-Fi. Check for a valid certificate. Bookmark the page or choose Add to Home Screen in the phone browser. If unreachable, check the server window, DNS, network profile, Wi-Fi client isolation and firewall with IT. Keep the host awake. Restart the school command after a reboot. Do not forward the port to the internet or bypass certificate warnings. Use fictional data for the initial pilot. Have IT review permissions, backups, retention and school privacy requirements before using student records.

## 6. Maintenance

Open a second PowerShell window on the host. Run only the commands you need.

~~~powershell
Set-Location "$HOME\SchoolApps\RollCall"
# Create a dated backup. Move a copy to protected, encrypted storage daily.
.\.venv\Scripts\python.exe app.py backup
# Reset a password or reassign a teacher. Existing sessions for that user end.
.\.venv\Scripts\python.exe app.py teacher priya 8 A
# Revoke a teacher login.
.\.venv\Scripts\python.exe app.py disable priya
~~~

The database school.db contains student details, accounts and attendance. It is not encrypted by the app. Restrict file access, use device encryption and protect Excel exports. Never send the live project folder to others. Keep the original source ZIP for distribution. Store backups separately from the computer and test recovery.

To restore, stop the server. Replace the example filename below with a verified backup. These commands preserve the old database.

~~~powershell
Set-Location "$HOME\SchoolApps\RollCall"
$backup = Get-Item ".\backup-20261217-160000.db" -ErrorAction Stop
Rename-Item .\school.db ("previous-" + (Get-Date -Format yyyyMMddHHmmss) + ".db") -ErrorAction Stop
Copy-Item $backup.FullName .\school.db -ErrorAction Stop
~~~

Restart, check recent registers and review staff access. Restoring also restores older passwords and accounts. Disable any revoked accounts again before enabling network access.

## 7. Optional developer checks

~~~powershell
.\.venv\Scripts\python.exe -m pip install "httpx>=0.27,<0.29"
.\.venv\Scripts\python.exe test_app.py
~~~

Tests use a temporary database. The server, SQL schema and account commands are in app.py. The interface is in static/index.html, static/style.css and static/app.js. No build step is needed.
