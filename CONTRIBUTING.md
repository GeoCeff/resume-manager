# Contributing

Small, native changes are welcome. Reuse PowerShell, Windows Forms, Word COM, and the existing Python tools. Avoid new dependencies, a custom document editor, or a separate parallel workflow.

## Reporting a bug

Use the [bug-report template](https://github.com/GeoCeff/resume-manager/issues/new?template=bug_report.md). Include the app version from About / Help, Windows/Word/Python versions, reproduction steps, and expected versus actual behavior.

**GitHub issues are public.** Reproduce with the generated example resume or your own synthetic fixture. Never attach real resumes, filled settings, recovery copies, screenshots with personal data, or raw logs. Copy redacted diagnostics only after reviewing them yourself. Replace usernames and machine paths with placeholders. For vulnerabilities, use [private reporting](SECURITY.md#reporting-a-vulnerability), not a public issue.

## Working locally

- Keep personal documents, configuration, archives, caches, and test outputs outside the checkout.
- Close Resume Manager after saves finish before native feature tests or SelfTest; the application mutex also protects test launches.
- Preserve existing formatting and content. Only the configured contact line may intentionally differ between variants.
- Never delete or replace archived versions. Test failure paths and cancellation as well as success.
- Follow the [development and distribution checks](docs/USER_GUIDE.md#development-and-distribution), including enabling hooks on every clone.
- Use GitHub no-reply commit identities. Review commit/tag metadata as well as source and attachments before publishing.

## Documentation and previews

Documentation SVGs are source-based **illustrations**, not screenshots. Use only synthetic names and `example.com` contacts. Keep graphics self-contained: no scripts, external references, embedded images, hidden personal text, or machine-specific paths. Do not replace illustrations with real-data screenshots.

Repository files are deny-by-default. A new documentation or program file must be explicitly allowed in both `.gitignore` and `Scripts/check_repository.ps1`. Do not add wildcard document, image, or data exceptions. The ZIP packager uses the same allowlist, including help and illustrations, and audits every included text file.

Run the Python regressions, PowerShell syntax checks, source/staged/full-history privacy guards, SVG/link checks, and package validation relevant to the change. Native Word/PDF behavior must be verified on Windows; hosted or cross-platform success is not a substitute.

## Releases

Keep published assets immutable. Documentation changes can update the repository without replacing an existing ZIP. Before a new release, follow the [release checklist](docs/USER_GUIDE.md#development-and-distribution), inspect public metadata, and verify the anonymous download matches the audited package. Never upload local QA reports or personal screenshots.

Contributions are distributed under the existing [MIT license](LICENSE).
