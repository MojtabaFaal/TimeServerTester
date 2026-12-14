# Time Server Tester

A Windows desktop application for testing public NTP time servers, comparing response times, and synchronizing the Windows clock.

**Current application version:** 1.0

## Features

- Test public NTP servers and sort results from fastest to slowest.
- Display Stratum, country flag, country name, connection speed, and diagnostic details.
- Import a server list from a local TXT file or retrieve a supported plain-text list from the internet.
- Check connectivity to the configured internet-list endpoints.
- Synchronize Windows Time with a selected server.
- Persian and English interface, Light/Dark/System themes, and system-tray support.
- Main-window RTL/LTR layout follows the selected language: file information, statistics, guidance, filters, status bar, table text columns, and progress direction are right-to-left in Persian and left-to-right in English. NTP hostnames and IP addresses remain LTR technical identifiers in both languages; numeric columns and flags are centered.
- Configurable concurrent server tests.

## Download

Download the Windows executable from [GitHub Releases](https://github.com/MojtabaFaal/TimeServerTester/releases).

Release assets are named by version, for example **`TimeServerTester_1.0.exe`**.

## Run from source

- Windows 10 or Windows 11
- Latest stable CPython 3.15 or newer (Python 3.15.2 is current on December 4, 2026)

Install the application/build dependencies (including XLSX/PDF and Persian PDF text shaping), then run:

```bat
python -m pip install -r requirements-build.txt
python TimeServerTester.py
```

## Build the Windows executable yourself

1. Install the latest stable Python 3.15 or newer on Windows (3.15.2 is current on December 4, 2026). Python 3.15 supports Windows 10 and newer.
2. Download this repository or clone it:

   ```bat
   git clone https://github.com/MojtabaFaal/TimeServerTester.git
   cd TimeServerTester
   ```

3. Double-click `build_windows.bat`.
4. The resulting executable will be at `dist\TimeServerTester.exe`.

The build script selects the newest installed stable CPython release (minimum 3.15), creates a dedicated virtual environment, upgrades pip, and installs the newest stable dependency releases compatible with that Python version. It deliberately does not fall back to older Python versions. GitHub Actions also tracks the newest stable Python 3.x release. The build performs dependency-consistency and import checks before invoking PyInstaller.

## Publish a version / create a Release

Releases are built automatically by GitHub Actions when a version tag is pushed.

For version 1.0:

1. Make sure `APP_VERSION` in `TimeServerTester.py` is `1.0`.
2. Commit and push the source files to the `master` branch.
3. Create and push the tag:

   ```bat
   git tag v1.0
   git push origin v1.0
   ```

4. Open the repository's **Actions** tab and wait for the workflow to finish.
5. The workflow creates a GitHub Release named `Time Server Tester v1.0` and attaches only `TimeServerTester_1.0.exe` (plus its SHA-256 checksum).

For a later release, update `APP_VERSION` (for example to `1.1`), push the changes, and push a new tag (`v1.1`). Tags should be unique and should match the application version.


## Export formats

The **Export** menu is grouped by output type: raster images (PNG/JPG), delimited and structured data (TXT, CSV, JSON, JSONL, XML, YAML, TOML), then documents and workbooks (HTML, PDF, DOCX, XLSX). All data exports include every row currently present in the filtered results table.

- JSON is UTF-8 without an unnecessary BOM, preserves Unicode Persian/English text, and includes application version, language, reading direction, localized column labels, and typed result records.
- JSONL is UTF-8 with one metadata record followed by one result object per line.
- XML is UTF-8 with an XML declaration and explicit `language` / `direction` attributes.
- YAML is UTF-8 and uses PyYAML's safe dumper with Unicode enabled.
- TOML is UTF-8/TOML 1.0; because TOML has no `null` value, unavailable latency/Stratum measurements are omitted from those result tables while availability remains explicit.
- DOCX uses Word's native bidirectional paragraph and table properties in Persian mode; table flags are embedded as local images.

### Build runtime and dependencies (verified 2026-12-04)

Before packaging, `generate_version_info.py` reads `APP_VERSION` and creates a Windows VERSIONINFO resource embedded in the EXE. Windows File Properties → Details therefore shows the product, company/developer, description, file/product version, original versioned filename, copyright, and the official GitHub repository URL in Comments. The Windows EXE is built with the newest stable CPython 3.x release available to the build (minimum 3.15; 3.15.2 on December 4, 2026). Python 3.15 supports Windows 10 and newer. The dependency file uses compatible minimum versions rather than freezing old package versions; the build script upgrades pip and installs the newest stable releases that support the selected Python runtime. The current verified baseline includes PyInstaller 6.22.3, Windows-Toasts 1.4.0, and PyWinRT 4.2.1 / Windows SDK projection 4!10.0.28000.2957. The standard-library JSON and XML modules do not add third-party dependencies. The build runs `pip check` and an import smoke test before packaging.

## Reset Settings

Reset Settings restores defaults. It also removes the TimeServerTester scheduled task and per-user Windows Run entry before writing a new settings file; UAC approval may be requested to remove an elevated task. The error-message catalogue and diagnostic logs are retained.

## Runtime files

The application stores its settings and error log next to the executable (or next to the Python source when run from source). These files are generated at runtime and should not be committed:

- `settings.json`
- `error_log.txt` — application, Tkinter callback, and background-thread exceptions.
- `crash_traceback.txt` — emergency traceback output from Python's fatal-error handler.

## Notes

- Administrator privileges may be required for Windows Time synchronization.
- The project is distributed under the custom TimeServerTester Non-Commercial and No-Redistribution-of-Modified-Versions License in `LICENSE`. This is not an OSI-approved Open Source License. Third-party components remain subject to their own licenses in `THIRD_PARTY_NOTICES.txt`.



### Country allow / block

Use Options → Country Allow / Block to review only countries represented by at least one host in the currently loaded server list. Each country is allowed by default; changing a switch is persisted in `settings.json`. A blocked country is identified before the NTP request, and its hosts are skipped without sending an NTP test packet. Newly discovered countries default to allowed. Offline flag PNG assets are bundled in the `flags` folder; displaying a flag performs no HTTP request.

## Menus and automatic updates

The application uses File, Options, Export, and Help menus. The Update window checks the latest stable release from `https://github.com/MojtabaFaal/TimeServerTester`. Update notifications are enabled by default and can be switched off in the Update window. When a newer release contains a `TimeServerTester_<version>.exe` asset, the packaged Windows application asks for confirmation, downloads the executable, and restarts to install it.

The **About me** window displays the application name, version, purpose, author, AI assistance disclosure, and repository link. It opens as the active focused dialog; Persian paragraphs are right-to-left while the application name and repository URL remain left-to-right.


## Internet connectivity diagnostics

The Internet status window is powered by `internet_connectivity.py` and the accompanying `internet_check_urls.json` endpoint catalogue. It checks all configured endpoints, distinguishing an HTTP response from a successful endpoint-specific content validation. The number of simultaneous Internet checks is configurable from 1 to 20 (default: 20; the endpoint configuration default is also 20) and is stored as `internet_concurrency` in `settings.json`. IPv6-only destinations are shown as unavailable rather than ordinary failures when the local network has no IPv6 route. The JSON catalogue is bundled with the Windows executable.

## Automatic time-server testing

Importing a server list from a local TXT file starts the NTP test automatically. Importing a list from a supported URL also starts testing automatically after the file is downloaded. The main window provides a single `Force Stop Test` control while NTP workers are active; there is no separate Start Test button.

## Internet table layout and first-run language

- The Internet status window opens large, centered, and resizable, with the standard Windows minimize and maximize controls.
- The first row is selected and focused. The row-number column is placed at the leading edge of the reading direction (right in Persian, left in English).
- Every column heading is clickable and sorts the table; clicking the active heading again reverses the sort direction.
- The Internet diagnostics table follows the same Show Table Gridlines option as the main table.
- On first launch, the UI language is detected from the Windows user locale (Region > Format) and system locale (the locale used by non-Unicode programs). Persian or an Iran region selects Persian; other configurations default to English.
- A language explicitly chosen in the application is stored in `settings.json` and takes precedence over Windows locale detection on later launches.

## Display-aware window sizing

On startup, the app queries the work area of the monitor containing the main window (Windows `GetMonitorInfo` work rectangle), which excludes the taskbar and other reserved desktop areas. The current work-area coordinates and dimensions are persisted in `settings.json` as `monitor_work_area_x`, `monitor_work_area_y`, `monitor_work_area_width`, and `monitor_work_area_height`. The default main-window size is 75% of the work-area width and height; the Internet status window defaults to 80%. Both percentages can be configured independently from 50% through 100% in Settings and are persisted as `main_window_percent` and `internet_window_percent`. Settings descriptions are shown as hover tooltips to keep the dialog compact.


## Exit handling and diagnostics

Pressing `Esc` in a dialog closes that dialog; pressing `Esc` in the main window minimizes the application to the System Tray. `Alt+F4`, the main-window close button, File → Exit, and Tray → Exit all use the same orderly shutdown path. Shutdown requests cancellation from NTP, synchronization, network diagnostics, remote-list, and update-download workers; terminates registered child processes; closes dialogs and Tray resources; and waits asynchronously for tracked background threads to finish before destroying the Tk root. Network operations have bounded timeouts. If a worker does not stop within the shutdown grace period, its name is written to the error log.

If `settings.json` is malformed or cannot be read, the reason is logged, the damaged settings file and temporary write file are removed, defaults are recreated, and a localized recovery message is shown after the main window is initialized. Unhandled main-thread, Tkinter callback, and background-thread exceptions are recorded in `error_log.txt`; fatal interpreter tracebacks are also directed to `crash_traceback.txt`.


## Automatic time synchronization

Use **Options → Automatic Sync** to configure Windows Task Scheduler triggers. The feature is off by default. The dialog follows the familiar Task Scheduler layout: the **Once**, **Daily**, **Weekly**, and **Monthly** radio choices are grouped in a side pane, while the selected trigger's fields appear in the adjacent settings area. Daily schedules can repeat every 1–365 days; weekly schedules can repeat every 1–52 weeks on selected weekdays; monthly schedules use a selected month and day. Each schedule has a start date and time, an optional expiration date, and a repeat-count limit. A repeat count of `0` means unlimited; otherwise it is the maximum total number of sync attempts (including failed attempts). The Windows event-trigger choices appear directly below the main Automatic Sync checkbox and above the schedule-frequency selector. The lower Advanced settings area contains the optional expiration date and repeat-count limit.

The task can be triggered **On schedule**, **When Windows starts** (boot trigger), **At Windows startup / user sign-in** (logon trigger), or **When the system is idle** (idle trigger). Start and expiration boundaries apply to all trigger modes; the frequency controls recurrence only in On schedule mode. A boot-trigger task runs under Local System before sign-in; its result is stored so the resident tray application can notify the user after sign-in. The other trigger modes run under the signed-in user's interactive token so notifications can appear in that desktop session. While automatic sync is enabled, a per-user Run entry starts the main app hidden in the System Tray. Each run reads the selected Internet Time server from Windows and verifies the active Windows Time source after resynchronization.

An expiration date, a completed repeat-count limit, or a one-time schedule disables the feature and removes the scheduled task and startup entry. Disabling the feature manually or resetting settings may request UAC approval to remove the elevated scheduled task. Reset Settings removes all preferences, the scheduled task, and the per-user startup entry before recreating default settings. The Task Scheduler XML uses the supported schema and trigger types for Windows 10 and Windows 11.

## Persian RTL / English LTR behavior

- In Persian mode, application pages, labels, messages, menus, forms, fields, and status text use right-to-left flow and right alignment.
- In English mode, the interface switches to left-to-right flow and left alignment.
- The top-level menu order and horizontal control groups follow the active reading direction.
- The only fixed LTR exceptions are the application name and repository URL in the **About me** dialog, plus the data cells of the **URL** and **Category** columns in the Internet Connectivity Status table. Their localized headers still follow the selected interface language.
- In-app messages use custom bilingual dialogs; tray notifications include Unicode direction marks.
- The file picker is the standard Windows dialog, whose visual direction is controlled by Windows itself.

## Single interactive instance

Before creating the GUI, the application acquires a Windows Global Mutex named `Global\TimeServerTester.Singleton`. The mutex name does not depend on the EXE or script location. Launching another copy from another folder or drive therefore cannot create a second interactive UI instance: the new launcher signals the existing app through a named Windows Event and exits immediately. The resident instance restores itself from the Tray. The OS releases the mutex handle when the process exits, including abnormal process termination. The scheduled `--auto-sync-helper` is a short-lived, non-UI worker invoked by Windows Task Scheduler; it intentionally bypasses the interactive GUI mutex so the configured clock synchronization can run independently.

### Automatic Sync calendar and dialog refinements

- The “Run task” trigger options are directly below the main Automatic Sync checkbox and above the schedule-frequency selector.
- Compact calendar buttons are provided beside the start-date and expiration-date fields.
- Persian mode uses the Jalali calendar and starts the week on Saturday.
- Monthly schedule names are shown as Jalali month names in Persian mode and English Gregorian month names in English mode.
- Persian start/expiration dates are converted to Gregorian ISO boundaries before Task Scheduler registration.
- For a Jalali monthly recurrence, the app computes all possible Gregorian month/day equivalents over the supported Jalali calendar range and registers them as a small set of Gregorian Monthly Task Scheduler triggers. The helper validates each candidate against the current Jalali date and synchronizes only on the exact selected month/day. This handles annual date shifts and Esfand 30 without waking a daily task.
- The settings file preserves the calendar system used by the monthly rule so changing the application language does not silently change its meaning.


### Military & Law Enforcement category
- The virtual `MIL` category is displayed as **Military & Law Enforcement** and uses a small locally bundled police-officer icon (not a national flag).
- Hosts under the official `.mil` namespace are classified locally. Hostnames also match when a complete DNS label or hyphen-delimited component is exactly `mod`, `defence`, `defense`, `army`, `navy`, `military`, `police`, `gendarmerie`, or `constabulary`.
- The matching is deliberately token-based: for example, `ntp.mod.gov.uk` and `time-army.example.org` match, while `modem.example.org` and `navyblue.example.org` do not.
- When this category is blocked, matching hosts are skipped before DNS, IP geolocation, and NTP testing. When it is allowed, they follow the normal test path.
- `.mil` is an official restricted namespace. The other words are hostname heuristics, not proof of organizational ownership; IP literals are never classified from the IP address alone. A host whose name does not contain one of the listed signals may still belong to a military or law-enforcement organization.

## Main-window close behavior

- Clicking the title-bar **X** or pressing **Alt+F4** sends the application to the System Tray; it does not exit the process.
- Pressing **Esc** in the main window also sends it to the Tray.
- To terminate the application, use **File → Exit** or **Tray → Exit**.
- If the tray backend is unavailable, the main window stays visible so the user is not left with an inaccessible hidden process.

## Offline flags and Persian country names

- The local flag set now includes Cyprus (`CY`).
- Persian labels are provided for Cyprus, Slovenia, and the other countries represented by the bundled flag assets.
- The virtual Military & Law Enforcement marker is a monochrome black-and-white police icon.
- Flags are read from the bundled `flags` folder; no external image requests are made.

## Microsoft Defender / SmartScreen false-positive guidance

A SmartScreen warning such as **Windows protected your PC** or **Unrecognized app** is a reputation warning and does not, by itself, prove that the file is malware. An actual Microsoft Defender Antivirus detection is different: note the exact detection name in **Windows Security → Virus & threat protection → Protection history**.

For a suspected false positive, submit the exact release EXE and the detection details to Microsoft's official [Submit a file for malware analysis](https://www.microsoft.com/wdsi/filesubmission) portal. Do not disable Defender or create a broad antivirus exclusion. Download releases only from this project's official GitHub Releases page and compare the SHA-256 checksum included with each release.

A trusted Authenticode signature and a consistent publisher identity can help build publisher reputation over time, but they do not guarantee that a first-time SmartScreen download will be warning-free. The current PyInstaller spec already disables UPX (`upx=False`). The final binary still needs to be evaluated by Microsoft if Defender reports an actual malware detection.


## Export results

The **Export** menu can save the complete currently displayed results table (all table rows, not only the rows visible in the viewport) as PNG, JPG, TXT, HTML, PDF, CSV, or XLSX. PNG/JPG export asks for a 1–100 quality value before Save As; PNG remains lossless and maps the value to compression effort, while JPG uses it as JPEG quality. TXT export asks for Tab, comma, semicolon, or vertical-bar delimiters. All text-based files are written as UTF-8 (with a BOM for TXT/CSV/HTML compatibility with Windows applications). The suggested filename is `TimeServerTester_YYYY-MM-DD_HH-MM-SS.ext` and remains editable in the Save As dialog. HTML uses the selected language and RTL/LTR page direction; XLSX sets worksheet direction for Persian. PDF uses installed Windows Tahoma/Arial fonts and the Arabic shaping dependencies.

## In-app update manager

- Checks the latest stable GitHub Release at startup and every 6 hours while the application process is running (including while minimized to the system tray).
- Shows an in-app release dialog while the main window is visible, or a Windows 10/11 toast notification (Windows-Toasts 1.4.0) while the app is in the tray. Activating the toast restores the app and opens the release dialog.
- Displays the current version, new version, release notes, and the official Releases page link.
- Downloads the versioned EXE and its `.sha256.txt` sidecar, verifies SHA-256 before install, then uses a small PowerShell replacement helper. If the application directory is protected, only the helper requests UAC elevation; the main application stays unelevated. The helper keeps a rollback copy until the new process starts.
- No update checker, scheduled task, service, or background process is left running after the user fully exits the application. The 6-hour timer belongs to the running GUI process and is cancelled on exit.
- Releases must be published as public GitHub Releases. Before tagging (for example `v1.1`), set `APP_VERSION = "1.1"`; the workflow rejects a tag/version mismatch and uploads `TimeServerTester_1.1.exe` plus `TimeServerTester_1.1.exe.sha256.txt`.


## License and redistribution

- Personal, non-commercial use of the original application is free.
- Free redistribution of the **unmodified original version** is permitted only with the license and copyright notices intact.
- Private modifications for personal, non-commercial use are permitted.
- Publishing or distributing a modified version, including a free modified build or fork, requires Mojtaba Faal's prior written permission.
- Commercial use, sale, paid access, and revenue-generating distribution are prohibited unless separately authorized in writing.
- This custom license is not an OSI-approved Open Source License. See `LICENSE` for the complete terms and `LICENSE_FA.txt` for a Persian translation. Third-party components retain their own licenses.
