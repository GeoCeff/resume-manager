# Security and privacy

## Supported release

Security fixes target the latest published release. Older releases are not separately maintained. The current release is linked on the [Releases page](https://github.com/GeoCeff/resume-manager/releases/latest).

## Reporting a vulnerability

Use [GitHub private vulnerability reporting](https://github.com/GeoCeff/resume-manager/security/advisories/new) for a suspected contact leak, unsafe file replacement, macro handling issue, or other security vulnerability. Do not disclose it in a public issue first. Include the version, impact, and a minimal **synthetic** reproduction. Do not include personal resumes, real contact values, credentials, or full local settings, even in a private report.

Private reporting is not a promise of a response deadline. For ordinary bugs, use the [public bug template](https://github.com/GeoCeff/resume-manager/issues/new?template=bug_report.md) with redacted details.

## Boundaries

- The program runs locally, without uploads or telemetry. Optional website copying only writes the explicitly configured local asset; it does not commit, push, or deploy it.
- Known-private values are checked in DOCX XML/relationships and PDF text/metadata before publication. Both variants are generated before Current is replaced.
- Macro-enabled packages are rejected, including when disguised as DOCX. Programmatic Word opening disables macro execution and link updates for that operation; existing security policies are not bypassed.
- Old archive folders are immutable. Save or publication failures retain the edited source and recovery information rather than silently dropping it.
- The source ZIP contains only explicitly allowlisted code, help, synthetic settings, and illustrations. No real resumes, archives, filled settings, recovery files, or local reports are distributed.

## Limits you should know

This is **not an anonymizer or a content-security scanner**. It cannot discover every unknown private value, OCR screenshots or images, or silently remove comments, tracked changes, author metadata, and embedded content. Public-review warnings need a human check. Review both public DOCX and PDF before sharing.

Your chosen resume/data/settings folders are ordinary local files, not encrypted storage. If you choose a cloud-synced folder, that provider may sync them independently of this app. Anyone with access to your Windows account/files may read private copies and backups. Word and other installed software have their own behavior and policies. Windows may clear temporary recovery files; save important copies somewhere permanent.

Repository hooks and allowlists are safeguards, not proof that arbitrary content is safe. Maintainers must review new prose, diagrams, metadata, history, and attachments before publishing. Never bypass the guards to publish personal data.
