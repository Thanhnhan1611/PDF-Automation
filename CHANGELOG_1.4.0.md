# Changelog — 1.4.0

## Added
- Web login/logout backed by SQLite user accounts.
- PBKDF2-HMAC-SHA256 password hashing with per-user random salt and minimum 12-character passwords.
- Roles Admin, HR, Accountant and Employee with route-level access checks.
- Employee self-service page and PDF/ZIP filtering by exact employee ID.
- CSRF token checks on every write form.
- Signed session cookie, 8-hour expiry, SameSite=Lax, configurable Secure cookie, persistent random local secret fallback.
- Five-failure account lockout for 15 minutes.
- Security audit page for login, logout, account and policy-management events.
- Admin account management, employee-ID mapping, account disable and admin password reset.
- Versioned payroll policies with effective month ranges, validated configuration, non-overlap checks and batch snapshots.
- CLI payroll jobs now retain the selected policy ID/version/snapshot too.
- Friendly CLI skip when current period already contains CLI PDFs; no new failed history row and no overwrite.
- Migration for existing SQLite `payroll_jobs` history database to add creator and policy metadata.

## Changed
- Web and CLI pass the selected `PayrollConfig` explicitly into the existing salary/report service.
- The legacy illustrative calculation remains unchanged; the selected policy metadata is stored with each job.
- Web app version and package version bumped to 1.4.0.
- README, file index and review report updated to document setup, permissions and limitations.

## Security and legal notes
- Illustrative policy remains fallback if no Active policy applies to a payroll month.
- Active policy selection requires an explicit Admin confirmation and a source note. This is a workflow control, not automated legal verification.
- Web authentication does not protect local CLI execution or files against a person with direct access to the host machine.
