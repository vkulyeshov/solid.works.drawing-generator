# SolidWorks drawing generator (C#)

The C# implementation of the SolidWorks drawing generator, based on the drawing families found in `model.05`.
It reads native model geometry and creates editable `.SLDDRW` drawings.
Human drawings are reference material for development; they are not runtime inputs.

## Requirements

- Windows with an installed, licensed SolidWorks desktop application and its API interop assemblies.
- Windows Script Host (`cscript.exe`).
- .NET Framework 4.x with its C# compiler (`csc.exe`). Visual Studio and the .NET SDK are not required.
- The supplied native drawing templates in `templates` for drawing generation.
- The GOST Type BU font for the intended appearance.

The VBScript entry points `launcher.vbs` and `export-pdf.vbs` share `tools\launcher-runtime.vbs` and run one x64 executable built from `modules`, using the typed SolidWorks API. Keep these scripts and the modules together. No PowerShell, VBA macro or Python is used in the generation or PDF export path. The compiled executable, API assembly copy and content signature are kept in ignored `build\runtime`. Unchanged sources reuse this executable. A change to a C# module, either entry script, the shared launcher runtime, the installed API assembly or the cached binary invalidates the signature and triggers compilation with the .NET Framework compiler. Timestamps alone are not used. A compilation failure stops the launch instead of running an older executable.

Compiler work files and each run's progress mirror live in a unique `%TEMP%\SemanticDrawings_*` folder, which the launcher removes after completion or a handled failure. If the cache is busy or not writable, the newly compiled temporary executable is used for that run. No separate build command is needed. `/compileonly` prepares or verifies the cached executable without opening SolidWorks. Removing `build\runtime` forces compilation on the next launch. If the launcher is forcibly terminated, its temporary folder may remain.

Progress output is best-effort and is written in bounded chunks. A locked progress file or a failed console write does not stop the launcher from waiting for its executable. The executable's exit code and durable generation log remain authoritative.

PowerShell 5.1 is used only by optional development tests, reference-inspection and audit tools.

## Run

From this folder:

```bat
cscript //nologo launcher.vbs /input:"..\model.05" /out:"build\examples"
```

A folder selects part and assembly files recursively. A part file selects that part only. An assembly file selects the assembly and available dependent models in its containing folder tree. Individual drawings are generated only for filenames matching the designation prefix filter. By default a filename must start with a digit; the numeric designation format is otherwise unrestricted.

```bat
cscript //nologo launcher.vbs /input:"PATH\MODEL.SLDPRT" /out:"build\part" /paper:auto /pdf
```

Options:

| Option | Meaning |
| --- | --- |
| `/input:PATH` | Required model file or folder. |
| `/out:PATH` | Output folder; default is `build\output_yyyyMMdd_HHmmss`. |
| `/paper:auto` | Try A4 portrait, A3 landscape, A2 landscape, then A1 landscape. |
| `/paper:A4` | Force A4; A3, A2 and A1 are also accepted. A capacity failure is reported instead of silently changing a fixed format. |
| `/templates:PATH` | Alternative folder with the same template filenames, first-angle projection and `DSTU_*` title-block fields. |
| `/filter:TEXT` | Select filenames containing the text, case-insensitively. |
| `/designationpattern:REGEX` | Filename prefix filter for individual drawings; default `^\d`. Matching is against the filename without extension and must start at its first character. For example, `^\d{2}\.\d{2}-` restricts drawing jobs to that designation format. |
| `/timeout:300` | Maximum time per model in seconds, including opening, layout, saving and cleanup; default 600. A machine sleep can delay the watchdog until execution resumes. |
| `/pdf` | Also export PDFs for review. Native drawings are always saved. |
| `/retryfailed` | Explicitly retry previously failed models in the same output folder. |
| `/reset` | Start a new checkpoint and refresh model copies in that output folder. Existing unrelated files are not removed. |
| `/compileonly` | Prepare or verify the compiled executable and report its source fingerprint without opening SolidWorks; `/input` is optional in this mode. |

Relative paths resolve against the working directory. Keep the entire output folder when moving results: drawing references point to its `Models` folder.

## Export existing drawings to PDF

Export saved `.SLDDRW` files from an input folder into one flat PDF collection:

```bat
cscript //nologo export-pdf.vbs /input:"build\ladder-a3\Drawings" /out:"build\pdf-collection"
```

Each drawing produces one PDF containing all its sheets, preserving its annotations, scales and layer colours. Drawings are opened read-only in a separate owned SolidWorks session; their hashes are checked after export. The exporter uses the same PDF export implementation as drawing generation.

Subfolders are always included and existing PDFs are always replaced after successful export. A destination nested inside the input is excluded from collection.

| Option | Meaning |
| --- | --- |
| `/input:FOLDER` | Required folder containing existing `.SLDDRW` files. Numeric designation filtering does not apply. |
| `/out:FOLDER` | Required destination for the collected PDFs, log and report. |
| `/timeout:SECONDS` | Per-drawing limit after SolidWorks startup; default 600, allowed 30–3600. A timed-out owned CAD process is replaced for the next drawing. |
| `/compileonly` | Prepare or verify the shared executable without opening SolidWorks. |

```bat
cscript //nologo export-pdf.vbs /input:"PATH\Drawings" /out:"PATH\PDF" /timeout:120
```

Ordinary output names match drawing basenames. Equal basenames from different subfolders receive deterministic `__<12-character hash>` suffixes so every drawing has its own PDF in the collection. The report records the exact mapping. SolidWorks `~$` lock files are ignored.

Progress is printed during the run and appended to `pdf-export.log`. `pdf-export-results.json` records the latest file statuses, output paths, warning flags and timings. Individual failures are logged and processing continues. Every run refreshes the complete collection. Exit code 0 means success, 1 means a launch/configuration failure, and 2 means one or more drawing exports failed. PDFs are published only after a successful temporary export, preserving an earlier PDF if its replacement fails. An empty input does not start SolidWorks. PDF export and drawing generation share the same single-run mutex.

## Output and recovery

- `Models`: writable model copies with references redirected to available copies.
- `Drawings`: native SolidWorks drawings.
- `PDF`: optional review exports.
- `Formats`: local sheet formats extracted from the selected templates, so drawings do not depend on obsolete format paths embedded in a template.
- `generation.log`: progress, missing references, selected formats, dimension checks and failures.
- `generation-state.json`: persistent job status and measurement provenance.
- `Diagnostics`: analytic face inventories for reviewing long-view omission plans without reopening SolidWorks.

Original files are hashed before and after a run. Source models are never saved. Missing geometry is logged and omitted; it is not fabricated. Different source files with the same filename are rejected because a flat snapshot cannot distinguish them safely. SolidWorks `~$` lock files are ignored.

Models without a matching numeric designation are recorded as `SKIPPED` jobs. Their available geometry is still copied and shown in parent assemblies. Parent BOMs place these components in a separate Ukrainian `Стандартні вироби` section. Suppressed components are not restored. Missing direct components also appear in that section with their original filenames and instance quantities, including missing components whose names have a numeric designation. No individual drawing is created for a missing component. Missing component inventory is captured before suppressing unavailable geometry, grouped by path and configuration, and saved in the drawing result's `StandardProducts` list. Children belong to the BOM of their immediate parent, rather than being flattened into every ancestor BOM. Components excluded from the BOM are respected.

A missing external file does not automatically mean missing geometry. Unsuppressed components with exact bodies already loaded by SolidWorks are retained. When possible, their cached native part document is saved into the output `Models` folder and the copied assembly keeps the recovered reference. The inventory records `CachedGeometry` and `RecoveredPath`; it does not generate a separate drawing for that standard product. Components without exact cached bodies remain omitted from views, and their item numbers are listed in a Ukrainian note above the parts table. The generator never constructs replacement hardware from a filename or approximates it from a tessellation.

Assembly drawings retain a native linked BOM on the hidden, nonprinting `SG_BOM_DATA` layer for component balloon item numbers. The visible grouped parts list is an editable native SolidWorks general table populated from that BOM and the missing-component inventory. This prevents BOM rebuilding from moving standard products back above their section heading. The visible table is a generated snapshot: regenerate the drawing after assembly quantities or membership change.

Visible parts-table rows follow ascending numeric item positions, independently of designation text. The generator preserves the native BOM's number-to-component links, including numbers used by item leaders and manufacturing summaries.

The native BOM template is resolved from the running SolidWorks installation (`lang\english\bom-standard.sldbomtbt`), independently of the launcher's copied API assembly. Assembly jobs check this resource before geometry planning. The generation log records its full path and the configuration used for table insertion.

This filename convention is a project classification rule, not geometric detection of a purchased or standardized part. `/designationpattern:".*"` accepts all filenames for individual drawing jobs. Use a fresh output folder when changing this filter: it is part of the checkpoint signature. The new checkpoint schema rejects old runs instead of silently keeping drawings generated under the earlier filtering rules.

Run the same command again to resume incomplete work. Completed drawings are skipped. Failed jobs remain failed until `/retryfailed` is supplied. A timeout terminates only the SolidWorks process started by this generator; the next job starts a replacement. There is no automatic rerun after the queue has finished.

Before starting a drawing job, the generator probes write access to its output `Models` copy. A locked or read-only copy is marked `FAILED` immediately, with its exact path, without starting SolidWorks for that job. An opened document's native read-only state is also checked before geometry analysis; write access is restored only when SolidWorks permits it. An output copy being edited in another session is never forcibly unlocked or replaced. Close that output copy and resume with `/retryfailed`; already completed drawings are preserved.

Job status is checkpointed before document cleanup. Closing owned documents has a separate five-second watchdog, including after generation errors. A blocked close terminates only the generator's dedicated SolidWorks process, and the next queued job gets a replacement process. The generation heartbeat stops when execution ends; cleanup has its own `STAGE` and `TIMING` entries. PDF-only export uses the same bounded cleanup.

The generator owns one SolidWorks process and handles one model at a time. A named mutex prevents concurrent runs of this generator. It does not attach to or close a user's existing SolidWorks session. SolidWorks still runs as a desktop application; its frame is moved offscreen during generation and its original position is restored on shutdown. This is not a Windows service or a truly headless CAD engine.

Use a fresh output folder after changing generator code. A checkpoint is a snapshot of a run, not a migration mechanism for drawings produced by earlier algorithms.

## Drawing algorithm

Automatic paper selection starts with A4. On a layout failure it tries the next smaller standard view scales on the same sheet before trying A3, A2 and A1. The standard scale list includes 1:2.5, 1:4, 1:5, 1:10 and 1:20; there is no universal 1:2 lower limit. Family preferences guide initial presentation and view breaks, while actual view and annotation clearance decides whether a layout fits. Text and arrow sizes are not reduced with model scale. The annotation search includes free lanes beyond the initial automatic text position. Hole-pattern pitch labels do not repeat hole counts; repeated tooth pockets use a compact count prefix. Section markers reserve separate measured arrow and text envelopes instead of one oversized rectangle.

### Welded and multibody parts

`WeldmentData.cs` reads nonempty native `CutListFolder` groups in the active configuration. Tables contain the profile or supplied description, stock length, visible-body quantity, both end angles and material. Resolved cut-list properties take priority over unresolved SolidWorks expressions. Sheet thickness comes from its sheet-metal property; a library `LENGTH=1` is not treated as a physical sheet length. Unspecified data remains absent. These fields can be supplied in the cut-list group's custom properties; document-level technical requirements continue to use the properties described below.

`DrawingEngine.Weldments.cs` places the stock table above the title block, retains a broken overview where supported and adds manufacturing continuation sheets to the same `.SLDDRW`. Each group uses one representative native body, preserving its actual geometry and quantity. Tube details contain a longitudinal view and end-cut angles. A rectangular GOST profile whose two opposed wall pairs match its full designation is specified by that designation in the stock table: its end view and repeated nominal width, height and wall dimensions are omitted. `TubeProfilePlanning.cs` makes this decision from the designation and analytic surfaces, independently of filenames. Custom or geometrically different profiles retain the explicit profile and wall dimension; repeated explicit profiles refer to their earlier detail. This does not remove stock lengths, machining dimensions or end-cut angles. Sheet elements receive profile and edge views, thickness and detected bend angles. Two groups share a detail sheet; reserved view cells, tables, headings and the title block participate in clearance checks. Different view scales are identified beside the views. Continuation sheets keep the parent designation and correct sheet numbers.

`BodyViewFrame.cs` derives body orientations from analytic edges and faces. Selected-body views are constrained to the owned `Models` snapshot. Stock lengths and rectangular tube cross sections/walls are checked against the cut-list specification before saving; a mismatched camera cannot silently turn a tube length into its profile width. Manufacturing views have their own scale limits, so reducing an overview does not also shrink the profile detail. Assemblies include stock summaries for multibody children; components that have their own individual drawing retain their manufacturing detail there.

Longitudinal manufacturing views use the complete selected body at a fitting standard scale. Native breaks remain available on parent overviews; they are not applied to selected-body stock views because SolidWorks can hide their cut-length dimensions on rebuild. Saved-file audits reject a planned dimension that becomes invisible.

Cut-list item leaders attach inside visible material instead of at body-box extremes. `BodyLeaderPlanner.cs` compares the parent orthographic views, accounts for occlusion by other bodies and removes omitted break intervals before choosing a central interior point. A thin cap can therefore use another view than its supporting rail. Graphics facets are used only for leader visibility and placement; manufacturing measurements still come from analytic geometry. Labels use lanes beside their own view and stay ordered by attachment height. Native audits check saved item numbers, body membership, surface attachments and dot leaders.

Long plate and solid-profile views can use the full sheet width with their linked projection below. Break planning first tries to retain the preferred main-view scale; normal scale and paper selection continues when that does not fit. Full assembly sections are fitted to their own lower panel and may be rotated by 90 degrees or use a separately identified scale; the material and geometry behind the cutting plane remain present.

Before enlarging the sheet because a linked projection exceeds its initial panel, the generator searches the remaining usable sheet area, including the area left of the title block. The projection keeps its parent's scale and break intervals. Exact linear references first use native entities, then sketch reference lines. If SolidWorks rejects a line dimension, the generator retries using its two native sketch endpoints. Native measurement values are still checked against analytic geometry. Frame and title-block clearance checks cover dimension strokes as well as text; saved-file audits repeat the stroke check independently.

The log separates model opening, activation, manufacturing-property reading and geometry reading. `TIMING manufacturing data` and `TIMING model geometry` identify analysis delays independently of drawing creation. During geometry reading, the owned SolidWorks session temporarily enables `CommandInProgress` to reduce updates between out-of-process API calls; its previous state is restored even if analysis fails.

When a long view does not fit at a readable scale, the generator searches for constant-section intervals or verified runs of translated, equally spaced faces. Native SolidWorks breaks can shorten multiple runs separately, preserving their first and last elements, unique joints, bends and ends. Repetition is identified from geometry rather than filenames; a Ukrainian callout records the count and pitch of omitted repeated elements. Unclassified surfaces are protected locally. If the retained geometry still does not fit, normal scale and sheet selection continues; a fixed `/paper:A3` reports a capacity failure instead of switching to A1. Overall dimensions retain their true model values, linked views use the same physical intervals, and annotation positions follow all breaks. The log records `BREAK` with omitted lengths; the checkpoint records each interval in `BrokenViews` for saved-file audits. The planner reuses the existing analytic face inventory. Unmodified component copies may share source-face identity; assembly-modified bodies retain instance-specific identities.

Gear section planes use actual repeated tooth geometry near the top or bottom of the main view. This keeps section markers clear of central across-flats dimension witness lines. Pocket-centre pitch and root circles are separate geometry-derived measurements. Circular bores with opposing flats receive both the circular diameter and the distance between flats. Confirmed plate symmetry and slot axes are drawn explicitly.

Assembly planning reads transformed component faces, cylinders and structural profiles. A broad horizontal support plate determines upright presentation when one is available. Axial mechanisms use an end view, a full longitudinal native section and a linked plan projection. Other assemblies retain orthographic views, a full section and an isometric view. Compact assemblies up to 180 mm prefer a 1:1 main-view scale; layout retries may use smaller standard scales.

Long non-axial assemblies use their broad longitudinal face as the main view. The checkpoint records the physical up axis and sign for isometric-camera checks, so choosing a plan view does not create a false orientation error.

Assembly dimensions include overall envelopes, structural clearances, support width, thickness and projection below the mounting plane, mounting-slot width, straight length and centre spacing, supplied thread designations, and identifiable coaxial mating diameters. Equal values on different features, such as slot width and support projection, remain separate dimensions. Repeating an overall size on another useful assembly projection is allowed; identical spans are still deduplicated within each view. Tooth-pocket centre circles require a regular pattern inside the component's physical outer envelope, so exterior flank construction circles cannot be mistaken for the pitch circle. These nominal geometric measurements do not establish a tolerance class or weld specification.

The lower-left area of landscape sheets remains usable beside the title block. Only geometry and annotations extending into the actual lower-right title-block area are kept above it. Assembly dimension rows use projected model extents, keeping witness lines out of neighbouring views instead of placing every dimension relative to padded native view outlines.

Nested linear dimension rows place smaller spans closer to the owning view and larger spans farther away. Coaxial diameter spans share one side; ordinary profile dimensions already assigned to opposite sides stay separate. Collision searches preserve this ordering. Larger dimensions reserve their fixed witness-line corridors before smaller captions are placed, so a slot-width caption cannot block a later centre-spacing dimension. When the rendered caption and arrow allowance fit inside the measured span, the caption remains centred between the arrows. Vertical captions search left and right lanes before moving above or below a view. Horizontal assembly section-end labels leave room for the vertical dimension lanes.

Assembly mounting slots receive native dashed centre axes and transverse marks at their actual semicircle centres. Slot lengths and centre spacing therefore reference visible geometric datums. The saved-file audit checks these sketch entities, nested row ordering and captions marked as fitting between their arrows.

Section ends reserve space for dimension rows. Native view captions and rendered scale labels are checked against fixed witness corridors before dimension placement; a conflicting caption can move within the free sheet area. A bounded 2 mm search along the dimension normal finds narrow free lanes without shifting centred text along the measured span. These rules use geometry and annotation types, without model-name overrides.

Technical requirements reserve the rendered text and leader envelopes of feature notes as well as views and dimension text. This prevents a general tolerance statement from covering an analytic bevel-boundary callout. Saved drawings carrying the requirement-layout marker are independently checked for annotation clearance.

Automatic structural spacing is restricted to opposed faces of comparable flat profiles; arbitrary gaps between turned components are not treated as installation dimensions. Assembly measurements use the analytic geometry directly, without enumerating visible edges in every projection. Isometric camera direction is checked against the intended up direction; existing generated named views are replaced when the camera is updated.

Assembly item positions use native BOM-linked underlined numbers with leaders ending in dots on component faces. Their upper rail leaves the gap between the main and plan views available for dimension rows. Additional views are checked with fresh native options, and duplicate item numbers are removed. The numbers remain linked to the hidden native BOM and the visible parts table. Reopening checks verify both the native underline leader style and dot arrowhead style.

### Manufacturing properties

The active configuration's custom properties take precedence over document properties. The generator accepts the following English property names, as well as the Ukrainian and Russian aliases listed in `modules/ManufacturingData.cs`:

| Property | Drawing content |
| --- | --- |
| `MaterialSpecification` | Specified material in the title block, preferred over the library material. |
| `TechnicalRequirements` | Technical requirements; actual newlines or literal `\n` separate paragraphs. |
| `GeneralTolerances` | General tolerance statement, replacing the default H14; h14; ±IT14/2 note. |
| `SurfaceFinish` or `Roughness` | Supplied finish requirement. |
| `HeatTreatment`, `Hardness`, `Coating`, `Stock` | Supplied manufacturing requirements. |
| `ThreadCallout_M12` | Explicit callout override for an existing M12 cosmetic thread, for example `M12-7H`. Use the actual nominal diameter in the property name. |

Thread captions and pitches are read from active native metric cosmetic-thread features; suppressed threads are excluded and library description text is removed. The generator imports native thread graphics and creates one grouped feature callout without duplicate automatic labels. A common pass covers threads outside the principal cylinder or profile, regardless of the part family. Thread binding checks the axis, centre and actual edge radius; a plain hole of the same diameter does not inherit another hole's thread. The generator does not infer a thread or its class from drill diameter.

Unless `GeneralTolerances` is supplied, every drawing includes the Ukrainian note `Невказані граничні відхилення лінійних розмірів: H14; h14; ±IT14/2.` This is a general note for otherwise unspecified linear sizes, not an H14 fit appended to every dimension or a thread tolerance class. Explicit thread classes and model specifications remain unchanged. No additional launcher option is required.

Completed checkpoint jobs are preserved. To update previously generated drawings after changing the generator or model properties, use a new output folder or regenerate the existing folder with `/reset`.

Requirements are wrapped into an available sheet region and participate in dimension layout. If no region fits, normal scale and paper fallback applies. Missing material grades, individual fits, finish and heat-treatment requirements cannot be recovered from nominal solid geometry; provide them in the model properties. Human reference drawings are not copied at runtime.

The native property regression uses a separate model copy and verifies saved thread/technical notes without changing the original:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File tests/native-properties.ps1 -InputModel "PATH/TO/M12-PART.SLDPRT" -OutputDirectory build/property-regression
```

The fixture input must contain an existing M12 cosmetic thread. The fixture deliberately supplies a thread class, material specification, Ukrainian requirements and a configuration-specific general tolerance statement. It verifies that the configuration overrides the document property and default note; these are test data, not production defaults.

1. Copy models, inspect references, remap available dependencies and log missing ones.
2. Read analytic planes, cylinders, circles and the principal face contours.
3. Recognize a part family: plate, ring, gear, bushing, shaft, general solid or assembly.
4. Plan a compact set of views for that family rather than generating six views for every part. Orthographic auxiliary views are native linked projections and retain their parent's scale.
5. Group repeated slots and holes, recognize symmetric support spans, and reconstruct virtual sharp corners before fillets and chamfers.
6. Create native views, dimensions, centre lines, sections and feature callouts. Verify native measured values against the geometry calculations; delete incorrect dimensions.
7. Arrange native dimension text and witness lines within the free area above the title block. If a bounded placement search fails, try the next larger format.
8. Save native drawings, optional PDFs and the checkpoint.

Dimension layout also protects generated straight centre lines. Diameter/radius leaders and linear dimension baselines cannot cover a parallel centre line for a sustained run; the bounded placement search moves the native annotation while retaining its measured value and geometric reference. Diameter and radius text must stay outside the owning view outline, even when its initial automatic position overlapped the model. Perpendicular crossings and linear witness extensions along an axis are allowed. Centre-line coordinates and radial text positions are checked again when saved drawings are reopened by the native audit.

Bushing drawings use longitudinal sections. Flat parts use a complete main profile and a thickness view. Circular parts use a face view, a thickness view, grouped hole diameters and measured pitch circles. Shafts use a longitudinal view and local cross-sections for detected flats. Assemblies use the family-appropriate orthographic and section views, a native parts list and BOM-linked item positions; non-axial assemblies also retain an isometric view.

Repeated tooth-pocket profiles use the general planner in `modules/GearPlanner.cs`. It derives the tooth-root circle from the unrounded pocket-centre radius minus the pocket radius, groups pocket diameters by count, and avoids printing the derivable pocket-centre diameter as another main-view size. Root and pocket diameters use three decimal places. The root diameter references a short visible 60-degree arc rather than a complete circle; conical bevel-boundary circles remain thin continuous reference geometry on the main profile. Repeated opposed conical tooth faces provide their cap-boundary diameters and included bevel angle. Their dimensions are placed on a native diametral section and a native enlarged detail with a circular parent marker. The section includes model contours behind the cutting plane; it does not use the surface-cut-only display mode. The rules use analytic geometry and repetition counts, not model filenames, feature names or values copied from human drawings.

Dimensions and feature leaders use the thin dark-grey `SG_DIMENSIONS` layer; visible model edges use a heavier black stroke. Theoretical profile circles use a separate visible, printable thin black layer. Review PDFs preserve the layer colours, while the owned SolidWorks instance's previous PDF colour setting is restored after export. This presentation is applied by the common dimension creation functions to every part family. Saved-drawing audits check the layer styles, visible profile circles and full-section display mode as well as measured values.

Section markers use the standard native style without a connecting line, with arrowheads at the cutting-line ends as in the human reference. The alternative style puts the arrowheads at the free ends and is not used. This override is applied after selecting the drafting standard, which otherwise resets it. The dimension layout reserves space around each section arrow and label, and the reopening audit checks that dimensions avoid these regions. Centre lines follow the projected model rotation axis; longitudinal sections do not receive an unrelated horizontal line along a cap face. Native cut-face hatches use a uniform single-line pattern, without the material library's sparse grouped pattern. Only material intersected by the cutting plane is hatched; holes and contours behind that plane remain unhatched. Saved hatch-region areas are checked again on reopening.

The printed nominal text in a human drawing can differ from its underlying measured dimension. For the development sprocket, `10.16*` is printed over a measured 10.287 mm pocket diameter. The generator dimensions the actual pocket profile; it does not reinterpret that value as the nominal chain roller diameter. Likewise, bevel-boundary diameters are measured from actual conical boundary circles rather than copying a text override on a projected section span.

There are no filename-specific dimension layouts. The designation prefix is used only for title-block text, reference matching and development comparison.

## Measurement provenance and limits

Dimensions are calculated from the model, not from pixel measurements or approximate body boxes. Body boxes are used only for view fitting and classification; overall dimensions use exact body extrema calculated by the CAD kernel. Every native dimension is checked numerically before it is kept. The generator does not set dimension system values or replace measured dimension text with a fabricated number.

Where direct B-rep selection is unreliable, native dimensions measure exact helper geometry in a hidden drawing-view sketch. `Measurements.reference` distinguishes `model-entity`, `geometry-derived-sketch` and `analytic-geometry-callout`. Helper-based dimensions and callouts require regeneration after the 3D geometry changes; they are not fully associative to the source model.

This is a geometry and layout generator, not an automatic manufacturing-approval system. Individual fits, surface finish, heat treatment, thread classes and gear manufacturing data cannot safely be inferred from shape alone. The default general linear tolerance policy is H14; h14; ±IT14/2, and an explicit model property can replace it. The script does not copy manufacturing requirements from human reference drawings. General freeform surfaces and unusual feature arrangements may need additional planning rules. Native drawings and warnings must be reviewed before release.

## Development checks

Long-view planning can be replayed from a saved analytic inventory without starting SolidWorks:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File tools\review-break-plan.ps1 -InventoryPath "build\example\Diagnostics\Example.break-geometry.json" -Axis 2 -RequiredReduction 0.5 -GapInModel 0.032
```

Axes are 0=X, 1=Y and 2=Z. Reduction and gap are in model metres; the model gap equals the 8 mm paper gap divided by the intended view ratio. This tool reviews geometry only; it does not create or alter a drawing.

Compile without starting SolidWorks:

```bat
cscript //nologo launcher.vbs /compileonly
```

Run geometry and layout checks without starting SolidWorks:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File tests\run-tests.ps1
```

Test the actual VBS launcher, including compilation, Unicode paths, argument forwarding, checkpoint reuse, compiler failures and temporary-file cleanup:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File tests\launcher-tests.ps1
```

Exercise PDF collection through `export-pdf.vbs` with existing part and assembly drawings. The native test creates a temporary multi-sheet copy and checks automatic recursion and replacement, duplicate basenames, continuation after a bad drawing and source hashes:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File tests\native-pdf-export.ps1 -PartDrawing "PATH\Part.SLDDRW" -AssemblyDrawing "PATH\Assembly.SLDDRW" -OutputDirectory build\pdf-export-tests
```

Its `native-test-summary.json` records expected PDF page counts for independent PDF inspection. Native fixtures live under the system temporary directory; collected PDFs remain under the selected output directory.

These launcher checks do not start SolidWorks. Their fixtures are created under `%TEMP%` and removed after the run.

They do not cover native drawing creation or assembly BOM insertion. To test parts and assemblies through the actual VBS launcher and compiled executable, run explicit native cases:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File tests\native-launcher.ps1 -InputDirectory "..\model.05" -OutputDirectory build\launcher-cases -Cases "14.01-00.000,14.01-01.002"
```

This starts SolidWorks and generates only the selected model in each case. Reopen each case with `tools\audit-drawings.ps1` to verify the saved drawing. Direct in-process tests alone do not cover resource-path differences in the compiled launcher.

Test native shortening on a generated 1200 mm constant-section bar, including its linked projection, saved breaks and true overall dimension:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File tests\native-breaks.ps1 -OutputDirectory build\break-case
```

The fixture model is created in the selected test output directory; no supplied model is edited.

Development tools in `tools` inspect copied human drawings, build large-format templates, compare dimension coverage and render review PDFs. Python is needed only for `compare_references.py` and `render_review.py`; rendering additionally uses `pypdfium2` and Pillow. Keep all reports, extracted model data, previews and proof exports outside this source folder or under ignored `build`.

`compare_references.py` matches nominal values by dimension kind and designation. Its output is a coverage report, not evidence of equivalent datum selection, tolerances or standards compliance. Visual comparison is also required.

```bat
python -B tools\compare_references.py PATH\references.json PATH\generation-state.json PATH\comparison.json
python -B tools\render_review.py PATH\PDF PATH\preview
```

Native regression cases can be run explicitly against a supplied model folder. This starts SolidWorks and writes all artifacts to the selected output directory:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File tests\native-cases.ps1 -InputDirectory PATH -OutputDirectory build\cases -Cases "DESIGNATION,ANOTHER_UNIQUE_FILENAME_FRAGMENT"
```

Reopen completed drawings read-only and compare saved native values, view references, first-angle projection, linked scales and hidden helper layers with the checkpoint. Manufacturing drawings are checked on every saved sheet, including the selected bodies, cut-list lengths, angles, quantities, material and total view count:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File tools\audit-drawings.ps1 -OutputDirectory build\examples
```

This writes `native-audit.json`. It does not certify manufacturing completeness or replace visual review. The checkpoint records a generator source fingerprint for each drawing. A briefly locked launcher progress mirror is nonfatal; the durable generation log is kept independently.

For a focused recheck, add `-Filter 'REGULAR_EXPRESSION'`. Matching is case-insensitive against model filenames. A filtered audit writes `native-audit-filtered.json` and preserves the full audit report.

To export review PDFs while reopening existing native drawings, add `-ReviewPdfDirectory PATH` to the audit command. This does not regenerate drawings or modify source models.

Create an offline side-by-side review after inspecting references and auditing generated files:

```powershell
python -B tools/create_comparison.py --references build/references/references.json --outputs build/examples --destination build/comparison
```

The review utility requires `pypdfium2` and Pillow; drawing generation does not. It writes `comparison.html`, `comparison.json` and rendered page images. Multiple output folders are accepted. Optional `--notes FILE` adds a JSON mapping from designation to review comments. Optional `--diagnostics DIRECTORY` shows separate fixed-format diagnostic results without changing automatic job statuses. Keep the complete review directory with its linked output folders.
