# Repository instructions

This directory is the canonical working copy of the C# SolidWorks drawing generator.

- Write source code, identifiers, comments, diagnostics and documentation in English. Preserve Ukrainian drawing annotations and localized property aliases as readable Cyrillic literals in UTF-8 source files.
- Keep reusable C# code in `modules/`. The VBScript launcher compiles all modules into one x64 executable with the installed .NET Framework compiler. Do not reintroduce a VBA macro or a PowerShell dependency into the generation path.
- Keep executable module-level VBS code in `Main`, with a single `Main` call at the end. Use multiline conditionals and named constants for API values, units, layout settings and recovery limits.
- Keep only reusable source files, native templates, documentation and test source in Git. Compiled files belong in ignored `build/runtime`. Generated drawings, reports, logs and native model copies belong in ignored `build/` or an external output folder. Ephemeral test fixtures belong outside the repository, under the system temporary directory.
- Run Python with `-B`. Do not introduce bytecode caches or tracked model fixtures.
- Preserve launcher options, checkpoint semantics and the shared generation mutex `Local\SolidWorks.SemanticDrawings.Generation` unless the task explicitly changes their contract. Do not run generation and launcher regression checks simultaneously: both exercise that mutex.
- Resolve installed SolidWorks resources from the running CAD application's installation path, not the location of the copied interop DLL.
- Never save, discard or close a user's unsaved SolidWorks document. Native tests must operate on model copies and only on their own background SolidWorks process.
- Run `tests/run-tests.ps1` for non-CAD geometry, layout and argument checks. Run `tests/launcher-tests.ps1` for actual VBS/executable startup, cache invalidation and temporary-file cleanup.
- For native launcher changes, explicitly cover a part and an assembly through `tests/native-launcher.ps1`, then reopen their saved drawings with `tools/audit-drawings.ps1`. Direct C# calls hosted in PowerShell do not cover deployment-path differences in the packaged executable. Report exactly which native models were checked.
- Keep `README.md` current with launch, compilation, recovery and test behavior. Do not add generated validation logs or redundant source copies to the repository.
