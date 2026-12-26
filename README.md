# Resume Manager

**Edit in Word. Keep private and public versions in sync.**

A small Windows app that turns a saved resume into matching private/public DOCX and PDF files, with dated local history. No custom editor, account, server, database, uploads, or telemetry.

[![Windows](https://img.shields.io/badge/platform-Windows-0078D4)](#requirements) [![MIT license](https://img.shields.io/badge/license-MIT-0969DA)](LICENSE) [![Latest release](https://img.shields.io/github/v/release/GeoCeff/resume-manager)](https://github.com/GeoCeff/resume-manager/releases/latest)

[Download](https://github.com/GeoCeff/resume-manager/releases/latest) · [User guide](docs/USER_GUIDE.md) · [What's new](CHANGELOG.md) · [Report a bug](https://github.com/GeoCeff/resume-manager/issues/new?template=bug_report.md)

![Workflow illustration: Word saves are validated into a dated archive containing private and public DOCX/PDF pairs, then Current is updated.](docs/images/workflow.svg)

## Start here

1. Install the [requirements below](#requirements), download the release ZIP, and extract **all files** into a local folder.
2. Double-click **Resume Manager.cmd**. First run offers **Create new setup** or **Locate existing settings**.
3. Choose a Word resume. Read its contact details, check only what may be public, and review both contact previews before **Save and finish**.
4. Click **Edit Private Resume** or **Edit Public Resume**. The app opens Word for you; you do not need to open it separately.
5. Edit and press **Ctrl+S** in Word. Keep Resume Manager open and wait for **Both versions saved at [time]**.
6. Review the public PDF, then use **Export Resume** to save a Public/Private PDF or DOCX copy for an application.

Setup is not the editing window. After setup is saved successfully, the main window shows the two Edit buttons. If you already have settings, locate them rather than importing your resume again.

## Requirements

| Requirement | Supported setup |
| --- | --- |
| Operating system | Windows, with Windows PowerShell 5.1 |
| Editor and PDF export | Microsoft Word **desktop**, installed and activated |
| Python | Python 3.10 or newer, available to the app |
| Python libraries | `lxml` and `pypdf`, listed in [requirements.txt](requirements.txt) |

From a terminal in the extracted program folder:

```powershell
python -m pip install -r requirements.txt
```

The release is a **source ZIP**, not an installer or standalone EXE. Word, Python, and libraries are not bundled or installed automatically. Word for the web, macOS, and Linux are not supported. If Python is not found, select its executable under Advanced settings. Do not bypass Windows, Word, or organizational security policies to run it.

## Previews

These are **illustrations of the shipped controls**, not screenshots or a promised UI redesign. All contacts and filenames are synthetic; no real resumes, desktop screenshots, or local machine paths are included.

### Choose what stays public

![Illustrated setup checklist: public@example.com and Example City are selected; personal@example.com stays private; the private and public contact lines are shown before confirmation.](docs/images/setup.svg)

Simple setup comes first. Advanced settings expands only when you need to change folders, contact rules, Python, or optional website copying. Fresh imports require explicit public selection and review.

### Export the right copy

![Illustrated export controls: choose a saved version, Public or Private contacts, PDF or DOCX, and an application filename; confirm public review before exporting a copy.](docs/images/export.svg)

Public PDF is the default. Export copies a validated saved version; it does not change Current, history, settings, or a website asset. It never exports unsaved Word text.

## What it does

| Feature | What you get |
| --- | --- |
| Paired resumes | The saved content is shared; configured private/public contact lines remain separate. |
| Dated history | Four files per complete archive; timestamp collisions get unique folders. Old archives are never overwritten or deleted. |
| Formatting preservation | Package contents stay intact except the contact paragraph and its exclusively used relationships. Unsupported contact markup fails safely. |
| History tools | Local labels, read-only same-variant body-text comparison (with variant/date header and word-wrap toggle), saved PDF previews, and restore as a **new** version. |
| Recovery | Settings backups and retained changed working copies; failures report exact errors instead of discarding the source. |
| Optional profiles | Separate General, Developer, or other resumes, each with its own settings and history. |
| Desktop convenience | About / Help can create or update a shortcut and generate a synthetic example resume. |
| Optional website copy | Refresh an explicitly configured local public DOCX asset. No commit, push, or deployment. |

## What stays local

The program and this repository contain code, help, and synthetic illustrations only. Your data stays outside the program folder:

```text
Your chosen resume data folder/
  Current/                       Latest matching private/public DOCX files
  Updates/YYYY-MM-DD_HH-mm-ss/    Private/public DOCX + PDF archive
  Recovery/                      Pre-replacement document backups
  version-notes.local.json       Optional labels, outside archives
```

Default settings are under `%LOCALAPPDATA%\ResumeManager`; interrupted working copies can remain under `%TEMP%\ResumeManagerSessions`. Choose another data folder in Advanced settings. Profiles are optional and do not move your existing documents.

**Privacy checks are not an anonymity guarantee.** Configured never-public values are checked in document XML, relationships, metadata, and PDF text/metadata. The app does not OCR images, discover every unknown private detail, or silently scrub comments, tracked changes, and author metadata. Review the public DOCX and PDF before sharing. See [privacy limits and reporting](SECURITY.md).

## Updating and getting help

Close the manager after saving finishes, extract the new version into a **separate** folder, and launch with your existing settings. Use **About / Help > Create / Update Desktop Shortcut** to point at the new program. Keep the previous program folder until the new version works. Do not copy personal data into the checkout.

| If you see... | Start here |
| --- | --- |
| Setup instead of Edit buttons | [Locate saved settings or complete setup](docs/USER_GUIDE.md#start-and-setup). |
| Waiting for Word | Check Word for a dialog; do not terminate it while saving. |
| Save failed; working copy retained | Retry or [recover the saved working copy](docs/USER_GUIDE.md#errors-and-recovery). |
| An incomplete archive | Keep it for recovery; do not replace a complete older archive. |
| A bug or privacy concern | [Redacted bug-report guidance](CONTRIBUTING.md#reporting-a-bug) or [private security reporting](SECURITY.md#reporting-a-vulnerability). |

For full instructions: [setup and shortcuts](docs/USER_GUIDE.md#start-and-setup), [editing](docs/USER_GUIDE.md#editing-and-preview), [history](docs/USER_GUIDE.md#history-and-restoration), [profiles](docs/USER_GUIDE.md#optional-profiles), and [recovery](docs/USER_GUIDE.md#errors-and-recovery).

## Development

Built with PowerShell/Windows Forms, Microsoft Word COM, and the existing Python libraries. No custom DOCX editor or new application framework.

Read [CONTRIBUTING.md](CONTRIBUTING.md) before changing source, screenshots, or distribution files. Development, packaging, and release checks are in the [user guide](docs/USER_GUIDE.md#development-and-distribution). Native Word tests require Windows and Word; no hosted CI badge or cross-platform support is claimed.

Licensed under [MIT](LICENSE). See [CHANGELOG.md](CHANGELOG.md) for released features.
