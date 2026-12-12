# TE Maintenance development rules

## Keep code simple

- Do not overcomplicate or over-engineer the code. Prefer the smallest clear change that solves the actual problem.
- Write beginner-friendly, debug-friendly VB.NET and JavaScript using descriptive names, ordinary loops, straightforward control flow, and the project's existing conventions.
- Avoid unnecessary abstractions, helper layers, design patterns, dependencies, background jobs, caching, and parallelism unless a demonstrated need justifies them.
- Use short comments to explain non-obvious decisions and why they are needed. Make test and troubleshooting commands include comments explaining what they do.
- Keep fixes focused. Do not refactor unrelated working features or change the existing workflow, data, or output without a reason.
- Preserve existing error handling and make diagnostic messages useful without logging credentials or sensitive data.
- For performance work, identify the bottleneck, measure before and after using the same workload, and report actual results. Do not claim a speedup without evidence.

## Git workflow

- Treat GitHub main as the shared baseline. Check the current main before starting.
- Make changes on a separate branch and open a pull request for review; do not push directly to main.
- After merging a pull request, synchronize local main before beginning another change.
- Configure the repository-local sync alias once: `git config --local alias.sync "pull --ff-only --no-rebase origin main"`. Use `git sync` on local main after merging. Do not overwrite unrelated local changes.

## TE Maintenance workflow

- Read the latest relevant comments in [OFFICIAL CHAT (#1)](https://github.com/juanskieee/TEEmaintenance/issues/1) and consult [FINDINGS.md](FINDINGS.md) before changing the system. Use the [documentation index](Documentation/README.md) to locate original concerns, improvement requests and schema references.
- Keep lengthy SQL, diagnostic scripts, and testing instructions in the official chat as commented, copyable code; explain where to run them, expected results and any risks. Post PR links and meaningful testing results there.
- Keep ASP.NET Web Forms and .NET Framework 4.8 compatibility. Respect page, master-page, code-behind, designer, server control IDs, postback, and role-specific behavior. Check active files, not historical backup copies.
- Preserve existing BM request, receive, repair, monitoring, return, approval, evidence and reporting logic. Verify role access, status transitions, timestamps, and PDFs when relevant; do not silently change business rules.
- Preserve the established UI and styling unless a change is requested. Guard missing DOM elements and avoid duplicate timers or handlers.

## Database and testing

- Use `Documentation/Database/eMaintenanceSystemDB.sql` as the schema reference and verify the actual SQL object called by the active application. Do not assume that a suffix such as _Test, _Live, or _Ver2 determines whether it is used.
- Begin database investigations with read-only, narrowly scoped queries. Do not change production data, stored procedures, tables, views, indexes, or connection settings without explicit approval; isolate proposed changes, include a rollback and verification script, and prefer development testing first.
- Use parameterized SQL, preserve data types, null semantics, status IDs and existing historical records. Never include credentials, personal data, or production row dumps in comments, PRs, or new documentation.
- Build the active solution where possible and test the actual affected pages and roles. Report what was inspected, what was tested, what remains unverified, and whether a rebuild or database change is required.
- Update FINDINGS.md when an investigation establishes new facts or a reported concern is verified or resolved. Do not mark a documented request complete merely because it appears in a presentation or a similarly named code object.
