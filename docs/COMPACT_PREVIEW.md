# Compact runtime preview (3.5.2-compact.1)

Status: **experimental; NOT a release or a confirmed fix for the user's runtime error.**
Baseline: `3f54dc03d5ce050549adea4ae909fd4c826ee8d9`.

## Why
The previous single-module artifact contained 537 procedures and 14,765 lines. Its first-run mandatory acceptance gate ran synthetic property, locale, MSG, move and recovery scenarios before any actual backup. A failed synthetic prerequisite could stop the user, even though the actual archive had not been inspected. The precise new error number/stage is unknown.

## Changes
- Keep the full v3.5.2 source and importable BAS unchanged for diagnostics and rollback.
- New alternative importable `OutlookMailBackup.Compact.bas` (same VBA module name and same sole macro `MB_01_RunBackup`); **never import both**.
- Before first successful use in each VBA session: require idle resources, Gregorian calendar guard, an accessible default store/root, writable disposable workspace, and the existing native helper test (SHA-256, journal codec, file names, calendar month and real no-overwrite probe). Failure stops the run with stage, error number and description. No blanket PASS, no disabling safety errors, no deletion of original mail or existing archive.
- Full synthetic acceptance, including MAPI contract, MSG roundtrip, move/recovery and locale scenarios, remains in the full build, not in the compact startup. Compact cannot claim those tests passed. Actual archive checks, per-file verification, lock, stage ownership, no-overwrite publication, existing-message reconciliation, recovery, adaptive coverage and checkpoint logic are unchanged.
- Keep conditional compilation and declarations intact; only the entry procedure and one obsolete cancellation message in MB_Run change. Conservatively remove unreachable procedures using whole-procedure call-reference closure; no dynamic invocation is supported by this builder.
- Compact artifact: 13309 lines, 665471 bytes, 481 procedures. Removed 56 procedures. The remaining core is still substantial: this is a first conservative reduction, not a rewrite.

## Rebuild and validation
```powershell
python tools/build.py --check
python tools/build_compact.py --check
```
The compact builder pins the full BAS checksum. It rejects unexpected procedure changes, duplicate names, missing references to removed procedures, dynamic invocation, extra public macros, changed module identity and output mismatch. The original artifact is untouched. Static reference closure is not an Outlook compile or behavior test; run the commands in CI and perform native gates before release.

## Native gates (NOT_RUN)
1. Save/export the old VBA module. In **classic Windows Outlook**, remove only the old VBA module, then import the compact BAS. Never delete mailbox items, existing MSG, State, _Recovery or location settings.
2. In the VBA editor choose Debug > Compile. Capture the error and highlighted line if any.
3. Use a **new temporary backup root / non-production test mailbox** first. Run the single macro, check the startup result, and export a small plain/HTML/attachment sample. Verify reopen, attachment content, existing-file preservation, repeated run, cancellation, lock and failed SaveAs.
4. On a COPY of an existing archive, test legacy and modern layouts, missing settings, MSG-only, interrupted runs, missing/corrupt metadata and no-overwrite. Compare old and new evidence and output. Do not promote until verified.
5. Measure first and repeated 100k workloads on the target Outlook/Windows environment. Check both supported VBA bitnesses when applicable.
6. If a failure occurs, record the **exact** dialog (screenshot is sufficient), highlighted statement if compile-time, and the phase/summary if runtime. Do not reset archive state in response to an unspecified error.

## Next reduction after native evidence
Specialize the automatic workflow instead of retaining historical multi-mode branches. Separate diagnostic/maintenance tooling and simplify duplicate state structures only after identifying invariants and characterizing existing-format compatibility. Never trade evidence or recovery semantics for a line-count target.

The preview is not promoted to main. No formal GitHub release is created.
