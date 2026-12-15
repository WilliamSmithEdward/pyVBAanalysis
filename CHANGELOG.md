# Changelog

All notable changes to pyVBAanalysis are recorded here. The format follows
[Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and the project aims to
follow [Semantic Versioning](https://semver.org/spec/v2.0.0.html): a minor version
per milestone.

## 3.1.0 - 2026-12-15

Sync the analyzer and evidence data to XLIDE 12.0.0 (commit 1352fd8). The
catalogue grows from 227 rules and 230 codes to 229 rules and 232 codes; the
oracle corpus stays at 20,931 cases.

* Add `unused-label` for line labels never targeted by `GoTo`, `GoSub`,
  `On Error GoTo`, or `Resume`.
* Add `empty-string-literal` recommending `vbNullString` over `""` (skipping
  `StrPtr("")`, directives, `Attribute` lines, and `Declare` calls).
* Honor Rubberduck `'@EntryPoint` and host annotations when judging unused
  private procedures, and keep Rubberduck member annotations transparent to
  doc-comment attachment.
* Add VBE7 runtime parameter types and enum type linting (`is_known_enum_type`
  and runtime table signatures).
* Catch bare expression calls missing required arguments, check MSForms
  library constants when MSForms is unreferenced, extend host library member
  checks across Excel, Word, PowerPoint, and Access, and port thirteen rounds
  of oracle-verified correctness fixes across parser, symbols, project index,
  dataflow, control flow, arrays, declarations, expressions, runtime values,
  Access SQL, and object/collection/file state rules (including deduplicating
  module Types/Enums in `For Each` loop checks, xlide_vscode#1842).

## 3.0.5 - 2026-12-07

Sync the analyzer and evidence data to XLIDE 11.2.19 (commit b3f91bd). The
oracle corpus grows from 17,975 to 20,931 cases; the catalogue stays at 227
rules and 230 codes.

* A name after a type where a type is named gets the VBE's error, and a type
  the project or a referenced library declares is no missing reference.
* Every constant a host's type library declares is a name, and an Access
  module binds every Application member bare.
* Access forms and reports: a control goes into a Control parameter, hidden
  record-source fields are members, a report's Line, Circle, PSet, Scale and
  Print take their own argument forms, and a host property that takes
  arguments has them checked.
* An expression with a part missing gets the VBE's error, in statements,
  block lines, a Const's value, an array's bound and an Optional's default.
* A call with a type-declaration character is a call: it is counted and
  checked through the character, and a character naming another type than
  the Function returns is `type-suffix-mismatch`.
* A procedure header restated across `#If` arms is declared with its live
  header's signature.
* A bang access beside an operator is a member access, and an index into an
  `Item` typed As Object is late bound.
* The parentheses rules read each statement a one-line If carries, a one-line
  If's Else ends a Print list, and a name declared in both `#If` arms and
  never used is `unused-variable`.
* `AnalyzeModuleOptions.project_name_mentions` is removed, as upstream removed
  it; `analyze_module_options_for` no longer fills it.

## 3.0.3 - 2026-11-18

Sync the analyzer and evidence data to XLIDE 11.2.11 (commit ec9c8a4). The
oracle corpus grows from 14,868 to 17,975 cases, and the catalogue to 227 rules
and 230 codes.

* Judge names reached through a referenced VBA project: its modules, classes,
  Enums and members, a class used with `New` or as a value, and the class a
  member returns. `analyze_project` and `analyze_module_options_for` take
  `referenced_projects` and `referenced_project_surfaces`, and Office files
  report the VBA projects they reference. The port does not read a referenced
  project's own file, so bare names in a module that could come from an
  unread referenced project are left unjudged, as upstream does.
* A referenced library's name stands only before a dot, and the project's own
  name comes from its dir stream.
* Report statements in shapes the VBE refuses: End, Stop, Error and On, file
  statements, block headers missing a part, a ReDim target without bounds, an
  Erase of one array element, DefDec, and a Declare without Lib. New code
  `statement-operand-type` for an operand a statement refuses.
* A call with too few arguments is "Argument not optional", and Beep,
  Randomize, Reset, Load and Unload have their arguments checked.
* Know stdole's LoadPicture, SavePicture and constants, the Date statement
  under Option Explicit, and a statement that calls a form control.
* Event handlers take parameters by DefType and may use LongLong for LongPtr;
  WithEvents reads `VBA.Collection`, standard modules and object modules
  without events as the VBE does.
* A project argument `Win64 = 0` leaves the 64-bit rules on.
* A Mid statement with an empty start argument no longer stops the runtime
  value checks for the rest of the module (found by the rules fuzzer,
  xlide_vscode#1564).

## 3.0.2 - 2026-10-28

Sync the analyzer and evidence data to XLIDE 11.2.1 (commit 4f728e9). The
oracle corpus grows from 9,273 to 14,868 cases measured in Excel, Word,
PowerPoint and Access, and the catalogue to 226 rules and 229 codes.

* Read compiler directives as the VBE does: a `Rem` or a colon on a directive
  line, a reserved `#Const` name, a directive that does not start its logical
  line, string conditions converted as VBA converts them, and a `#Const` that
  reads an unknown name. New codes `directive-type-mismatch` and
  `nothing-directive-condition`; Null conditions are reported in skipped arms.
* Report a module member that clashes with its document's base class
  (`member-exists-in-base-class`) and a type no referenced library holds, in
  every Office host.
* Add the Outlook object library as a project reference, with its Application
  members bound bare after the host's own, and report a type qualified by a
  library the project does not reference. Office files now pass their project
  name to the analysis.
* Keep a renamed workbook or document module's host type, and check a document
  module reached from another module against its host class.
* Judge expression shapes the same in every statement, including For bounds,
  ReDim bounds, subscripted Next counters and nested one-line Ifs. New codes
  `for-bound-array`, `redim-bound-array` and `array-bound-overflow`; ReDim
  element types are compared by identity.
* Let `Is` and `TypeOf` judge the results of VBA's own functions, and read
  designer controls and attributes for UserForms and document modules.
* Clear false positives Excel 16.0 compiles or runs: reserved words as Type
  member names, an Else after a colon in a one-line If, a procedure closer in
  each arm of an `#If`, module names a variable takes, a default member that
  returns an object, and a procedure's DefType taken from its own module.

## 3.0.1 - 2026-10-06

Sync the analyzer and evidence data to XLIDE 11.1.0 (commit 8f64c2c).

* Correct module-owned DefType defaults, indexed Property Let/Set contracts,
  array setter values, enum storage types and bracketed source member names.
* Check read-only Excel Range values and scalar host setter assignments.
* Stop inferring runtime bounds from saved sheets, UserForm designer contents,
  new Word documents or PowerPoint slide counts. Forget mutable state after
  calls, aliases and error handlers that make a failure uncertain.
* Add the upstream Scripting and VBScript RegExp reference models and preserve
  the library that owns an Office or DAO enum.
* Add the upstream `errors_only` analysis option and save differing replay
  inputs so a failed differential can be rerun directly.

## 3.0.0 - 2026-10-04

Sync to XLIDE 11.0.0 (commit 751fdb2). This major release includes the
previously unreleased analyzer sync and release security improvements below.

### Fixed

* Recognize VBA-qualified zero conversion divisors, such as
  `1 / VBA.CDbl(0)`, and bracketed class fields, Function results and
  Property Get results. Bracketed assignments and escaped instances no
  longer produce false uninitialized-object findings.
* Read documentation comments and their edits across LF, CRLF and CR lines.
* Evaluate deeply nested Null expressions and forward constant dependency
  chains with explicit stacks. Conditional expressions beyond 256 nested
  parentheses remain unknown, matching upstream's limit.
* Normalize host and referenced-library tokens before merging host models.

### Added

* Coverage-guided fuzzing with Atheris of the lexer, the parser and every
  diagnostic rule on arbitrary source (`fuzz/fuzz_analyzer.py`), daily and on
  every change to the analyzer. The seed corpus, drawn from the oracle cases,
  is replayed by the test suite. The first runs, over 300,000 inputs, found
  nothing.
* Releases carry signed build provenance: the Publish workflow signs each
  wheel and sdist with GitHub's artifact attestations before uploading to PyPI,
  and attaches the signed bundle to the GitHub release as
  `pyvbaanalysis-<version>.sigstore.json`. `SECURITY.md` has the steps to
  verify a download.
* OpenSSF Scorecard rates the repository's security practices on every change
  to main and weekly, and the README shows its badge.

### Changed

* Sync the analyzer and evidence data to XLIDE 11.0.0, including
  reference-library and saved-workbook-sheet context from Office readers.
* Expression folders use explicit stacks to match upstream's nesting limits,
  preserve fractional `Val` constants, and cache dataflow subtree touches
  within each walk to avoid repeatedly scanning nested blocks.

* CI installs its test tools and pyOpenVBA from a hash-locked lock
  (`.github/requirements/test.txt`), and the dependency audit reads the
  runtime set from `.github/requirements/runtime.txt`, which Dependabot moves
  daily, instead of resolving either at run time.

## 2.3.1 - 2026-09-28

Sync to XLIDE 10.14.1 (commit 67b844d), from 10.14.0, and a command-line flag
for projects that ship as one file.

### Added

* `--whole-project` on the command line runs the whole-project checks
  (`undeclared-variable`, `unknown-call`, `member-not-found`) on any input,
  a single file included, such as a single-module distribution. It cannot be
  combined with `--partial-project`, and the default is unchanged (#15).
* Security checks. CodeQL, Semgrep and pip-audit run on every push and pull
  request and weekly, and any finding fails the run. A release reaches PyPI
  only when all three pass, and it carries `security-report.md` and the raw
  results as assets. `SECURITY.md` describes private vulnerability reporting.

### Fixed

* `property-accessor-signature-mismatch` on a Property Set beside a Get of
  another type, such as a Variant Get with an Object Set. Excel compiles it:
  a Set's value is never compared with the Get. A Let must still match its Get
  (XLIDE issue #152).

### Verified

* The oracle corpus (2251 diagnostics in 1289 modules), 16 real workbooks, 195
  Office files, 693 further projects and 7 VB6 projects give identical findings
  from both analyzers at 10.14.1. The recorded replay of upstream's test suite
  did not run for this release.

## 2.3.0 - 2026-09-26

Sync to XLIDE 10.14.0 (commit 110c76e), from 10.7.1. Upstream measured the
analyzer against Excel, Word and PowerPoint 16.0 (build 20326) through
pyVBAharness and answered each finding (XLIDE issues #96 to #148): 34 new
diagnostics, 19 of them runtime errors in code the VBE compiles, and false
positives removed on code that compiles and runs. XLIDE 10.7.2, 10.8.0, 10.11.0
and 10.12.0 changed nothing the port reads.

The port now returns what XLIDE shows, not its raw rule list, and it analyzes
procedures nested past Python's recursion limit and long With blocks and member
chains in linear time.

### Added

* Nineteen runtime errors in code the VBE compiles, each reported as "This will
  raise Run-time error ...":
  * Overflow (#116): `arithmetic-overflow` for Integer arithmetic such as
    `60 * 60 * 24`, an assignment that rounds past its target, and conversions
    out of range; `for-counter-overflow` for `For i = 1 To 32767` on an Integer.
  * Control flow (#117): `handler-fall-through` into an error handler that
    re-raises, `resume-without-error`, `return-without-gosub`, and
    `recursive-property-accessor`.
  * Collections and Variants (#121): `collection-index-out-of-range`,
    `collection-key-not-found`, `collection-key-in-use`, `variant-value-misuse`
    and `runtime-member-not-found` (438 on a late-bound object).
  * Host arguments (#122): `host-argument-out-of-range` for index 0 into a
    1-based Office collection, `Cells(0, 1)` or an Offset off the sheet;
    `multi-cell-range-as-scalar`; `sheet-name-invalid`.
  * File statements (#123): `file-number-zero`, `file-used-after-close`,
    `file-mode-mismatch`, `file-already-open` and `file-record-zero`.
* Fifteen compile errors: `const-overflow` (#116); `array-parameter-form`,
  `bracketed-variable-name` and `duplicate-deftype` (#124);
  `collection-operand`, `sub-used-as-value`, `implements-member-missing`,
  `implements-member-signature` and `rem-after-then` (#125);
  `directive-trailing-statement` and `duplicate-const-directive` (#130);
  `stray-character` for characters VBA does not use and a no-break space
  (#132); `line-too-long`, `date-literal-invalid` and `float-literal-overflow`
  (#133).
* Existing rules report more of what the code states (#118 to #120, #124 to
  #126): `Asc("")`, `Sqr(-1)`, `Log(0)`, `CLng("abc")`, `"abc" + 1` into a
  Variant, a divisor local that holds 0, array bounds known from `Split`,
  `Array` or a Range literal's `Value`, `ReDim a(-1)`, `Next i, j` out of
  order, and the line continuations the VBE refuses.
* `AnalyzeModuleOptions.raw_rule_output`: the rules' own list, as upstream's
  `analyzeModule` returns it, without the two steps below.
* `resolve_host_member` in `pyvbaanalysis.host`, and `declaredType` on a host
  model member: the type its library declares, where the model's `returns`
  is repaired from the reference documentation.

### Changed

* `analyze_module`, and everything built on it, returns what XLIDE shows. A
  runtime-error finding under `On Error Resume Next`, from that statement to the
  next `On Error` or the end of the procedure, is dropped, since the error is
  raised and handled there (`n = UBound(a)` is the usual allocated-array
  test, XLIDE issue #106). Findings with one code and span are merged, the later
  one kept. `diagnostics/module_analysis.py` ports both from XLIDE's
  `analyzeVbaModuleSource`.
* `member-not-found` works in Word, PowerPoint and Access: their models carry
  the type libraries' hidden members and prove a member absent where the
  library marks the interface NONEXTENSIBLE (#127). Document, Form, Report and
  Control stay open. The data file `excel_closed_types.json` is replaced by
  `host_closed_types.json`, which covers all four hosts.
* A host member the type library declares `As Object`, such as `ActiveSheet`
  or a `Worksheets(1)` item, is late bound (#114).
* A hex or octal literal is the signed value of its bits: `&H8000` is -32768
  and `&H80000000` is -2147483648 (#141). `parse_vba_integer_literal` returns
  that value.
* The parser opens and closes a block written in a one-line If's tail (#128),
  reads `Else:` as the If's Else (#129), counts a block keyword restated in both
  arms of an `#If` once (#130), and reads a numbered one-line If with an `=`
  condition as an If (#131).
* An Enum value or Optional default keeps its leading number, so `= 300 - 100`
  is not the literal -100, and a module's Consts fold once with a procedure's
  own Consts layered on top (XLIDE 10.13.0).

### Fixed

* False positives on code the VBE compiles and runs (#96 to #115): `Choose` and
  `Switch` arity, `Open path` without `For`, `On Local Error`, a ReDim that
  declares its array, `total&+1`, a library qualifier such as `Excel.`, a
  `#Const` never defined, DAO constants in Access, `Left(Null, 1)`, a string
  into a Byte array, a division the code guards, the Let and Set pairings of a
  property, Nothing tracking past a GoSub or an early `Exit For`, two project
  types sharing an instance, a Public Enum in a class, a Const or parenthesized
  ByRef argument, `Len` in an Enum value, Option placement after a Deftype, and
  a Function's return assigned by For, ReDim, `Line Input #` or `Get #`.
* False positives found by this port's own hunt and fixed upstream in 10.14.0
  (#140 to #147): `If c Is Nothing Then Set c = New Collection`, `Set a(i) = c`
  and `AddressOf` a Sub reported as compile errors; Win32 flag Enums such as
  `GENERIC_READ = &H80000000` as Overflow; `Err.Raise vbObjectError + 513` as
  error 5; the `;` of `If x Then Debug.Print a; b`; a string default holding a
  comma in an Implements signature; `32000 \ 2 * 4` folded at the wrong
  precedence; a For counter in a loop that leaves through `Exit For`; a file
  reopened after `Reset` or a closing helper, an error handler's `Print #`,
  and hex file numbers; and an item added through `Set o = c`.
* Misses from the same issues: `1 Mod 200 * 200` (error 6), `Resume Next`
  after `On Error GoTo -1` (20), a `Print #` after `Reset` (52), a duplicate
  key added through an alias (457), and a read-write interface property
  implemented with its Get alone.
* `analyze_project` raised RecursionError on a procedure nested about 490 blocks
  deep, where the VBE compiles a thousand. Every walk over a procedure body now
  runs on an explicit stack, and `tests/test_deep_nesting.py` fails on one that
  recurses per block.

### Performance

* A long With block and a long member chain are analyzed in linear time: the
  pass keeps upstream's With-scan index (XLIDE issue #134) and receiver-chain
  results (#135). A 500-line With block took 14.2 seconds in 2.2.1 and takes
  0.19; a 3,000-member chain took 16 seconds and takes 0.56.
* Expression strings the parser carried on their own are lexed without
  evicting the module from the token cache, and a test fails if one pass lexes
  a module twice (#139). On two parts of the differential corpus's Office files
  (66 modules), 2.3.0 is 12% faster than 2.2.1, new rules included.

### Verified

* Upstream's own 10.14.0 test suite, recorded and replayed through the port:
  1419 standalone and 992 project calls, identical in code, span and message.
* The oracle corpus (2155 diagnostics in 1229 modules), 16 real workbooks, 195
  Office files of every host, 693 further projects (948 modules) and 7 VB6
  projects: identical findings from both analyzers, compared at what XLIDE
  shows.
* Every expectation in the new sync tests was also run through the pinned
  upstream analyzer.

## 2.2.1 - 2026-09-23

Sync to XLIDE 10.7.1 (commit 6ead73d), from 10.6.0. Upstream fixed how its
lexer and parser read a handful of lines the VBE compiles (XLIDE issues #82 to
#90), and the port takes each fix. XLIDE 10.7.0 changed nothing the port reads.

### Added

* `LoadedModule.designer_block`: the export header a reader stripped ahead of
  `source`, empty when there was none. `designer_block + source` is the module
  text as read, so a span in the analyzed body can be placed in the file.

### Changed

* A contextual keyword is a `KEYWORD` token only inside the statement that
  makes it one: `Text` after `Option Compare`, `Step` in a `For` header,
  `Output` in an `Open` statement. Elsewhere, as in `Dim text As String`, it is
  an `IDENTIFIER` (XLIDE issue #86). `PtrSafe` joins these words, as it did
  upstream with issue #41.
* A comment ending in ` _` runs on through the next line, so its token can span
  physical lines (#82). A line continuation may have whitespace after its `_`
  (#83).
* `1.` lexes as a float and `&17` as an octal literal. `=>`, `=<` and `><` are
  one operator token, whose `canonical_text` gives the standard spelling (#87).

### Fixed

False positives 2.2.0 reported on code that compiles, and two errors it missed:

* `unreachable-code` on the line after
  `If conn Is Nothing Then ACCT = CVErr(xlErrNA): Exit Function`. Every
  statement a one-line `If` runs after a colon belongs to the If (MS-VBAL
  5.4.2.9). After a `Set x = Nothing` or an `Erase` there, the next line no
  longer reports an unset object or an unallocated array. A `Set` inside a
  one-line `If` no longer leaves the object reported as Nothing after it.
* Findings on the line after a comment ending in ` _` (#82), and a missing
  `Then` or a call to a variable on the line after a continuation with spaces
  after its `_` (#83).
* `If x Then:` read as a block If (#84), and a one-word `EndIf` read as no
  closer, so the lines after it reported as unreachable (#88).
* `invalid-expression-syntax` on `1.`, `&17`, `a => b`, `a < > b` and the other
  spellings the VBE reads (#87). `s = "a" &1`, which the VBE refuses, is now
  reported, and `s = "a" &9` is still a concatenation.
* `argument-count` missed on `Needs, 2`: a comma touching the callee opens its
  argument list, as the VBE reads it (#85).
* `assignment-object-type-mismatch` on `Shape.Duplicate` assigned to a `Shape`,
  on `SparklineGroup.SeriesColor` assigned to a `FormatColor`, and on a
  `Charts` or `Worksheets` collection assigned to a `Sheets` variable (#90).
* `Err.LastDllError` is spelled the way the VBE writes it (#89).
* The command line counted lines in a `.cls` or `.frm` export from the end of
  its designer header (the `VERSION` line and `Begin ... End` block the reader
  strips before analysis), so a class module's findings printed four lines
  early and a UserForm's early by the height of its form block. Lines, and the
  JSON `start` and `end` offsets, now count the file as saved. Modules read
  from an Office container are numbered as before, since pyOpenVBA reads them
  without a designer header. The library's spans still index the code body.

### Verified

* Upstream's own 10.7.1 test suite, recorded and replayed through the port:
  1081 standalone and 936 project calls, every result identical in code, span
  and message. Before the port changes 24 of them differed, so the replay sees
  what this release changes.
* The oracle corpus (1820 diagnostics), 16 real workbooks, 195 Office files of
  every host, 693 further projects (948 modules) and 7 VB6 projects: identical
  diagnostics from both analyzers.
* Against 2.2.0, the largest module (26,721 lines) takes the same CPU time.

## 2.2.0 - 2026-09-22

Sync to XLIDE 10.6.0 (commit 5682c8f), from 6.2.0: twelve new diagnostics, early
binding checked against the libraries a project references, and member lookups
that follow the type library's own extensibility flags. The data is now vendored
from a pinned upstream commit, which the manifest records.

The sync also closes gaps earlier syncs left open. Replaying upstream's own test
suite through the port found checks that were never ported (member calls, typing
through the host model, constants from the host and the VBA library), fixes
older than 6.2.0 that were never taken, and false positives in 2.1.1 from that
drift. All of it is listed below.

### Added

* `invalid-option-statement` (error): a malformed Option statement, such as
  `Option Base 2`, `Option Explicit Foo` or a bare `Option Private`.
  `Option Compare Database` is reported only when a host other than Access is
  named: it is an Access directive, and a loose file names no host.
* `missing-library-reference` (error): a type or constant qualified with another
  Office application's library the project does not reference, such as
  `Dim doc As Word.Document` in a workbook with no reference to Word. The VBE
  refuses it with "User-defined type not defined". Late binding through
  `CreateObject` names nothing and stays silent. Reported once per library per
  module, and only against a known reference list (see Changed).
* Four dead-code checks, all `information`: `unused-variable` (a local, or a
  module-private variable or constant, that nothing uses), `variable-never-read`
  (one that is only ever assigned), `unused-procedure` (a private procedure
  nothing calls), and `unreachable-code` (statements after `Exit`, `End`, `GoTo`
  or `Resume` that no label or `Case` arm reaches). A name in any module's
  string literal counts as a use of a private procedure, because
  `Application.Run "Poll"` reaches a private Sub. `unused-variable` and
  `unreachable-code` findings carry the edit that removes the declaration or the
  dead run.
* Six doc-comment checks, all `warning`: `doc-param-missing`,
  `doc-param-unknown`, `doc-returns-missing`, `doc-returns-unexpected`,
  `doc-tag-unclosed` and `doc-tag-duplicate` compare the XML tags of a `'''`
  block with the declaration it documents, each with fixes that add, rename or
  remove a tag. A `'''` block of plain prose is left alone.
* `referenced_hosts` on `analyze_project` and `analyze_module_options_for`: the
  other Office libraries a project references, in declaration order. Their
  types, constants and globals resolve against their own models, and the
  project's own host wins a name two libraries share, as VBA resolves it.
  `None`, the default, means the list is unknown; `[]` means it is known to name
  nothing else.
* `read_office_project(path)` in `pyvbaanalysis.reader`, returning an
  `OfficeProject`: a container's modules, the host its extension implies, and
  the Office libraries its reference list names. `analyze_office_file` and the
  CLI pass all three to the analysis.
* Member calls are checked for arity and argument types against the signature
  the member resolves to, on host objects and project classes alike:
  `Application.Calculate(1)`, a bare `Err.Raise`, `Workbooks.Open()`, and
  `p.Save "bad"` on a class whose `Save` takes a Long. Earlier ports checked
  calls to procedures only. A keyword before `:=` is a parameter name, so
  `BreakLink Name:="x", Type:=xlLinkTypeExcelLinks` stays silent. A signature's
  parameters end at their own closing parenthesis, so a member returning an
  array, `Function Values() As Long()`, takes an empty argument list.
* Expressions are typed through the host model, the VBA runtime and the member
  a chain resolves to, so `Set wb = ActiveSheet.Range("A1")` reports
  `assignment-object-type-mismatch`, and a constant such as `vbFalse` or
  `xlAbove` passed or assigned where an object is expected is reported.
* Constant expressions fold VBA and host constants: `1 / vbFalse` reports
  `division-by-zero`, and `Left$(s, xlAbove - 1)` a negative length. A constant
  qualified with a host (`Word.wdMainTextStory`) answers only in that host.
* A `vb6` host token and the VB6 object model: App, Screen, Printer, Form and
  the intrinsic controls. It offers and describes, and never proves a member
  absent.
* A UserForm's surface carries the MSForms UserForm members and the ones VBA
  adds (Show, Hide, Name, ...). When the form's control list is authoritative,
  supplied as `implicit_members` or spelled out by a `.frm` designer header, it
  proves a member absent: `EntryForm.NoSuchControl` reports `member-not-found`
  (XLIDE issue #26). A form nobody read the designer of proves nothing.
* The public pieces behind these: `classify_reference_kinds` in the new
  `pyvbaanalysis.references`, the doc-comment grammar in `pyvbaanalysis.docs`,
  `host_object_model_for_tokens`, `get_vb6_object_model` and the libid helpers
  in `pyvbaanalysis.host`, the forms metadata in `pyvbaanalysis.host.msforms`,
  `implicit_members`, `predeclared_id` and `designer_class` on `ModuleInput`
  (with `ImplicitMember`), and the code-action payloads
  `VbaAddLibraryReferenceData`, `VbaRemoveDeclarationData`,
  `VbaRemoveUnreachableCodeData` and `VbaDocCommentFix`.
* `tools/vendor_data.py` vendors every data file from one pinned XLIDE commit,
  after `tools/pin_analyzer.py` copies that commit out of the sibling checkout
  (see CONTRIBUTING.md). The manifest gains `xlideCommit`.
* `tools/differential/harness.py` compares the port with the upstream analyzer
  of the same pin. It records every `analyzeModule` call of upstream's own test
  suite and replays each through the port, and it runs the oracle corpus, Office
  files and folders of exported modules through both analyzers (see
  CONTRIBUTING.md). It stays out of the published packages.

### Changed

* `member-not-found` reports an absent member only on a closed Excel interface.
  Upstream now reads each interface's TYPEFLAGS from the type library, and
  Application, Workbook and Range are extensible: VBA compiles a member they do
  not list and resolves it at run time. `Application.Match` and the other
  worksheet functions reached through Application were reported and are now
  silent. In a workbook, `ThisWorkbook` is the project's own document class,
  which the VBE closes, so a member it lacks is still reported. Analyzed with no
  ThisWorkbook module, as the oracle corpus runs its cases, it falls back to the
  library's open Workbook, and three cases the VBE rejects go unreported by both
  analyzers. `Worksheets` stays closed: the type library returns the closed
  `Sheets` from it, so `Worksheets.NoSuchMemberXyz` is still reported and
  `Worksheets(1)` is still a Worksheet (XLIDE issue #79, found by this sync).
* The host models carry the members each type library marks hidden, which the
  reference documentation leaves out: 405 more in Excel's model, 332 in Word's
  and 200 in PowerPoint's, each with `hidden` set. They resolve like any other
  member (see Fixed). Where a Global interface answers for bare names, as in
  Excel, Word and PowerPoint, Application's hidden members stay out of bare
  scope, so a bare `Save` in Excel is still `unknown-call`.
* The project's own types outrank the host library's, as they do in VBA: a class
  named `Font` or `Point` resolves to its own members rather than Excel's
  (XLIDE issue #11). A project Enum is a value type, never an object receiver.
* The rules that read a statement's structure also read the statements a
  single-line `If` carries: `If ok Then K = 2` reports `const-assignment`, and
  `If ok Then Helper 1, 2, 3` its arity (XLIDE issue #46).
* The arms of one `#If` chain are alternatives, and a repeat inside one arm is a
  repeat: two `Case Else`, two `Option Explicit`, or a duplicated Enum member or
  Type field in the same arm are reported, where every undecidable branch used
  to be skipped. A call that no arm's declaration accepts reports
  `argument-count`, where a name declared once per arm used to turn the check
  off (XLIDE issue #58).
* A module's own `Type` shadows another module's `Type` of the same name, as it
  does in the VBE. A class with a private `Type JsonTextBuilder` was resolved
  against a public one elsewhere, and its fields reported missing (oracle case
  `private_type_shadows_public_type_compile`).
* A procedure closer ends the open procedure even from inside a block left open
  in it, as the VBE does and upstream's parser now does too (XLIDE issue #81,
  found by this sync). After `If x Then` with no `End If`, an `End Function`
  reports the If as missing its `End If` and closes the procedure. It used to
  read as an unmatched closer and leave the procedure open.
* `analyze_workbook` returns exactly what `analyze_office_file` returns for the
  same file. It now reads the workbook's reference list and names Excel as the
  host, so it can report `missing-library-reference` and
  `Option Compare Database`, which it could not before.
* `missing-library-reference` is reported only against a known reference list:
  one read from a container, or passed as `referenced_hosts`. Upstream treats an
  absent list as "nothing referenced"; a loose `.bas` file has no list, and a
  missing reference cannot be proven there.
* The four dead-code checks report at `information`, and the CLI's default
  `--fail-level information` fails on any diagnostic, so a workbook with one
  unused variable now exits 1. Pass `--fail-level warning` to gate on warnings
  and errors only. Each of 16 real workbooks reports at least one of these.
* The vendored data moves to 10.6.0: 443 oracle cases (from 418), 134 audited
  codes (from 122) and 131 catalogue rules (from 119). Two data files join it,
  both extracted from the same commit: the VB6 object model and the Microsoft
  Forms members.

### Fixed

False positives 2.1.1 reported on code that compiles, each from a fix an earlier
sync did not carry over:

* `undeclared-variable` on a qualifier that names an enumeration or a VBA module
  of constants: `XlDirection.xlUp`, `VbMsgBoxResult.vbYes`, `Strings.Left`,
  `Constants.vbCrLf`.
* `undeclared-variable` on a UserForm's own controls in its code-behind, on a
  bracketed name Excel evaluates (`[A1]`), on the field after `!` (`rs!Field`),
  on `Line` in `Line Input #f, s`, and on a module name used as a qualifier
  (`Module1.Limit`).
* `object-variable-not-set` on a variable declared `As New`, which VBA creates
  on first use.
* `unallocated-dynamic-array-access` on an array read after a call that received
  it, and may have allocated it: `If Fill(a) Then Debug.Print a(0)` (XLIDE issue
  #70).
* `event-handler-module-scope` on each Document event handler in Word's
  `ThisDocument`, such as `Document_Open`. The module was taken for a worksheet,
  where upstream knows it as Word's document.

Three more, fixed upstream in 10.6.0:

* `readonly-member-assignment` on a comparison with a read-only property: in an
  `ElseIf` or `Case` header, a single-line `If`'s condition, or a call given the
  comparison, such as `Debug.Print w.Part = "a"`. The target of a member
  assignment must be one receiver chain, which a keyword or a call before the
  receiver breaks (XLIDE issue #78, found by this sync). An assignment that a
  single-line `If` carries is still reported, named `w.Part` rather than
  `If ok Then w.Part`.
* `member-not-found` on a member the type library hides, such as
  `ThisWorkbook.Title` or `ws.OnEntry` on a Worksheet. Both compile, but the
  models were built from the reference documentation, which leaves such members
  out.
* `undeclared-variable` on a hidden global called bare, such as `Assistant` in
  Word and PowerPoint, or PowerPoint's `Dialogs`.

### Verified

* Upstream's own test suite, recorded: every `analyzeModule` call its 10.6.0
  tests make, with the options they pass and the modules of any project index
  behind them, replayed through the port: 1055 standalone calls and 929 with
  project context, every result identical in code, span and message. With two
  of the 10.6.0 fixes undone in the port, 7 of them differ, so the replay sees
  what those fixes change.
* The oracle corpus, standalone and with project context: all 1818 diagnostics
  identical in code, span and message. That is with the reference list given as
  known and empty to both analyzers. Left unknown, the port stays silent on the
  one case the upstream analyzer reports, the reference-list gate above.
* The 116 modules of 16 real workbooks: identical diagnostics from both
  analyzers.
* 693 further projects, 627 of them the VBA blocks of upstream's syntax corpus
  and 66 folders of exported modules: identical diagnostics from both analyzers
  across 948 modules. The seven VB6 projects among them are identical under the
  `vb6` host too.
* 195 distinct Office files from the same repositories, from Excel, Word,
  PowerPoint and Access: identical diagnostics across 965 modules, once the
  `ThisDocument` fix above was in. That fix is what this comparison found.
* Each new rule compared case by case with upstream 10.5.0, fix payloads
  included: option statements 23, library references 11, reference kinds 18,
  dead code 33 plus 8 removal edits, doc comments 21 with 25 fixes.
* Against 2.1.1, in interleaved runs measuring CPU time: a real workbook's
  analysis takes about 3 percent longer, and the largest module (26,721 lines)
  about 15 percent. The 10.6.0 changes measure under 2 points of that.
* The differential harness behind the 2.1.0 and 2.1.1 figures read each module's
  kind from the wrong corpus field, so class and document modules were compared
  as standard modules. It is corrected, and the figures above come from the
  corrected harness, now `tools/differential/`.

## 2.1.1 - 2026-09-05

Follows XLIDE 6.2.0. The vendored data is byte-identical to 6.1.2, so only the
manifest's version moves; the analyzer change is the one fix below.

### Fixed

* A module's own procedures now shadow the host's globals when used as a
  receiver. A module VARIABLE named `rows` already resolved from its
  declaration, but `Public Property Get rows() As Widget` fell through to
  Excel's global `Rows`, so `rows.Where(p)` was measured against `Excel.Range`.
  The names that collide are the ones every workbook uses: rows, columns,
  cells, selection, names, sheets, application. A Function or Property Get now
  yields its return type; a Sub, or a Property with only Let/Set, yields nothing
  readable but still shadows the global rather than letting the host answer
  (XLIDE issue #68, which this port reported upstream and which 6.2.0 fixed).

  This port never emitted the false positive, because it resolved such a
  receiver to nothing at all rather than to the wrong type. The fix replaces
  that silence with a correct binding, so a receiver that used to go unchecked
  is now checked: with project context, a genuinely absent member on one of
  these names reports `member-not-found` where it previously passed. Analyzed
  standalone, without project context, behaviour is unchanged.

### Verified

* Differential against the upstream 6.2.0 analyzer: 418 of 418 oracle cases
  identical in both directions, and identical on a real workbook's modules.
  16 real workbooks stay silent.

## 2.1.0 - 2026-09-05

Sync to XLIDE 6.1.2, the analyzer's first re-pin since 3.1.4. Verified by a
differential against the upstream analyzer over the whole oracle corpus: 418 of
418 cases identical, in both directions.

### Added

* `ambiguousProjectProcedure`: VBA is content for two modules to export the same
  public procedure name, but it refuses to compile an UNQUALIFIED call to that
  name from a module declaring neither. The finding sits at the call site, not
  the declarations, because a project that exports a name twice and always
  qualifies its calls is legal VBA and common. Silent when the call is
  qualified, when the calling module declares the name itself, when a local or
  parameter shadows it, or when only one module exports it.
* `ConditionalActivityTracker.mutually_exclusive` and `in_same_branch`, the
  primitive the arm-aware rules below need, plus
  `ProjectIndex.implemented_interface_names()` and the
  `AnalyzeModuleOptions.implemented_interfaces` option it feeds.

### Fixed

* Rules no longer pair declarations from mutually exclusive `#If` arms. Only one
  arm of a chain is ever built, so two declarations in different arms are
  alternatives rather than duplicates. With a compiler constant the analyzer
  cannot evaluate, the ordinary `#If VBA7 / #Else` idiom reported
  `duplicate-procedure` and `duplicate-module-variable` on legal code. The same
  reasoning now covers duplicate declarations and labels, undefined labels,
  `For`/`Next` pairing, `Else` branch order, `Option` placement, and `Implements`
  placement (XLIDE issue #58).
* A `#Const` directive may precede `Option Explicit`. A conditional-compilation
  directive is not a declaration, and the live VBE compiles it there
  (oracle case `const_directive_before_option_explicit_compile`).
* Three gaps in return-assignment detection, each of which the widened rule below
  would otherwise have turned into a false positive:
  assigning a field of the returned value (`MsToSystemTime.wYear = ...`) is a
  return assignment; so is an assignment inside a single-line `If`, whose
  branches the statement walk never entered; and a name that SPELLS a keyword is
  still an assignment target, so `Function Read()` assigning `Read = True` was
  read as never assigning its return. Measured on one real workbook these three
  accounted for nine false findings.

### Changed

* `missingReturnAssignment` now covers every Function and Property Get, not only
  untyped ones, so a typed Function that never assigns its return reports. An
  empty member of a module some other module declares with `Implements` stays
  silent: that is a contract for an implementer to fill in, not unfinished code.
  A body whose work is to raise stays silent too. **This reports on code that was
  previously quiet**; the rule is warning severity and can be turned off through
  `severity_overrides`.
* The vendored host models grew with upstream's move to the whole documented
  object model: Excel 229 to 651 types, Word 364 to 627, PowerPoint 201 to 464,
  Access 188 to 451. The wheel grows from 0.94 MB to 1.84 MB; the models still
  load lazily, so import cost is unchanged.
* Data re-pinned to XLIDE 6.1.2: 418 oracle cases (was 415), 122 audited codes
  (was 121), 119 rules (was 118).

### Known limits

* Upstream's form-control member work is not ported, and the oracle corpus has no
  UserForm designer cases, so that area is untested here rather than verified.

## 2.0.0 - 2026-08-19

Multi-host analysis: VBA is now measured against the object model of the Office
host it actually belongs to. Ports the XLIDE host-model seam and the Word,
PowerPoint and Access models (xlide_vscode 790e6ea and e56098b, its issues #24
and #25).

### Added

* A host seam on the analysis entry points. `analyze_project` and
  `analyze_module_options_for` take a `host` token (`"excel"`, `"word"`,
  `"powerpoint"`, `"access"`, ...), and `AnalyzeModuleOptions` carries `host`
  alongside the existing `host_model`. The semantics are deliberately
  asymmetric: absent means Excel, so every existing caller is unchanged, while a
  NAMED host with no model asserts no host knowledge rather than falling back to
  Excel's. An explicit `host_model` still outranks the token.
* Word, PowerPoint and Access object models, vendored as
  `data/{word,powerpoint,access}_host_model.json` and extracted mechanically by
  `tools/extract_host_model.mjs` from the generated XLIDE host modules, the same
  pipeline that has always produced the Excel model. 364, 201 and 188
  member-bearing types; 3,742, 1,480 and 1,116 enum constants. Every type is
  non-exhaustive by construction, so absence never becomes a finding.
* `analyze_office_file(path)` and `read_office_modules(path)` read any container
  pyOpenVBA opens: Excel (`.xlsm`, `.xlsb`, `.xlam`, `.xls`), Word (`.docm`,
  `.dotm`, `.doc`), PowerPoint (`.pptm`, `.potm`) and Access (`.accdb`, `.mdb`,
  read-only). The extension selects the host, so a Word document is analyzed
  against Word's model without the caller saying anything. The CLI accepts them
  all on the same footing.
* `host_token_for_file_name` and `host_object_model_for_token` on the public API.

### Fixed

* Word VBA no longer false-positives against Excel's object model. Analyzing a
  Word module as a project previously reported four findings on legal code:
  `ActiveDocument` twice and `wdOrientPortrait` as undeclared variables, and
  `Selection.TypeText` as `member-not-found` against `Excel.Range`. Under the
  Word host it reports none.
* Host metadata is per-model throughout, closing the Excel defaults that
  remained under the seam. Application-member injection is keyed by model
  (`Volatile` is a known bare call under Excel and unknown under Word), and the
  four rules that consulted host metadata with a bare Excel default now take the
  caller's model: undeclared variables, unknown call, ambiguous enum references,
  and late-bound Friend members. `Me` types host-correctly in a document module:
  `ThisWorkbook` is `Excel.Workbook` under Excel, `ThisDocument` is
  `Word.Document` under Word, and nothing is asserted anywhere else.
* Word's `ThisDocument` classifies as a document module. It declares
  `VB_Base = "1Normal.ThisDocument"`, naming no CLSID, so GUID matching missed
  it; the host-generic signature is the `VB_PredeclaredId` + `VB_Exposed` pair
  that Office gives every document module. A `.bas` extension or the container's
  own standard-module flag still outranks that signature, since either states
  outright that the module is standard. Differentialled across 116 modules in 16
  real workbooks: nothing reclassified.
* A named host with no object model no longer reports what it cannot know. An
  empty model is not uniformly quieter than Excel's: member lookups go silent
  because no type resolves, but the rules that ask whether a bare name is legal
  would answer no for every global the host injects, turning an Outlook
  project's own surface into a wall of `undeclared-variable` findings. The four
  rules that need host knowledge now stay silent under an unmodelled host, for
  the same reason they already do on a partial project view.
* The host-model memos no longer key on a bare `id(model)`. Three caches
  (`_host_model_index`, `_host_constant_index`, and the host-member name set)
  used a plain `dict[int, ...]` that kept no reference to the model, so entries
  accumulated one per model object ever seen and a collected model's id could be
  recycled by a later one, serving one model's index for another. They now use
  the repo's `IdentityLru`, which holds its keys alive and stays bounded. Latent
  before this release, since only the permanently-live Excel singleton was ever
  passed; reachable now that callers choose models.

### Changed

* `analyze_workbook` and `read_workbook_modules` keep their Excel-only contract
  unchanged. Handed a container the generic reader could open, they now name
  `analyze_office_file` in the error rather than only rejecting the extension.
* README, the usage guide, the API reference and agent.md describe the four
  hosts; agent.md's pyOpenVBA floor was stale at 3.0.1 and now reads 3.4.0.

### Known limits

* Legacy `.ppt` is not readable. pyOpenVBA 3.4.0 lists it but reads it as a
  plain CFB, while the VBA project lives in a zlib-compressed CFB inside an
  `ExOleObjStg` record, so every open fails on the missing `dir` stream. The
  extension is rejected up front rather than failing later with a parse error
  that reads like file corruption. Reported as pyOpenVBA issue #17.
* Access is read-only, following pyOpenVBA: Access executes compiled p-code, so
  a source write would silently change nothing.

## 1.4.2 - 2026-08-03

### Fixed

* Identifier continuation now accepts every Unicode mark category, matching
  XLIDE. The 1.4.1 fix listed only `Mn` and `Mc`, while XLIDE's equivalent fix
  (its issue #8) widened its patterns to `\p{M}`, which also covers enclosing
  marks (`Me`). An identifier carrying one still split here. agent.md makes the
  XLIDE TypeScript the executable spec for this port, and widening what
  continues a name can only remove false positives, so the predicate now
  accepts any category beginning with `M`.

  Enclosing marks in VBA identifiers are vanishingly rare, which is why nothing
  caught it earlier: the oracle probe covered `Mn`, and the language matrix
  covers `Mn` and `Mc`. It surfaced from verifying XLIDE's fix against this
  one, side by side.

## 1.4.1 - 2026-08-03

### Fixed

* An identifier containing a Unicode combining mark is no longer split by the
  lexer. Scripts like Thai write one letter as a base plus a tone mark and/or
  vowel sign, and `str.isalpha()` is False for those marks (categories Mn and
  Mc), so `Dim <kho + mai ek + sara aa>` was lexed as three tokens and the tail
  reported as `undeclared-variable`: a false positive on valid VBA.

  This is now VBE-oracle verified rather than assumed. A cp874 project
  declaring that identifier compiles and runs clean in real Excel, with a
  mark-free Thai control alongside it, both reporting no compile dialog.
  `tools/oracle/build_combining_mark_probe.py` rebuilds the probes so the
  finding is reproducible; the corpus entry belongs upstream in XLIDE, which
  owns the evidence pipeline.

  The 1.4.0 language matrix recorded this as a strict xfail pending exactly
  this evidence. It is now an ordinary passing test, and the Thai row uses the
  combining-mark identifier again so the regression cannot return unnoticed.

## 1.4.0 - 2026-08-03

### Changed

* The pyOpenVBA floor is now 3.4.0 (was 3.0.1). That release fixes code-page
  resolution, so module text in a non-Latin project (Cyrillic, Greek, the
  double-byte CJK pages) no longer decodes as mojibake the analyzer would read
  as identifiers. Reads of Latin-1 projects are byte-identical either way, and
  the whole test suite passes unchanged on the new version.

### Performance

A second profiling pass on the same 26,721-line class module, again with
identical diagnostics. `analyze_module` drops from 3.4s to 2.5s and the
containing workbook through the CLI from 6.0s to 4.25s; cumulatively since
1.3.0 that module went from 27.2s to 2.5s. Full-module lexes per pass fell
from 38,526 to about 4,100, and the profile is now flat, with no entry above
roughly 5 percent.

* Three paths still re-lexed text the shared token stream already covers: the
  procedure-label scan (33k slice lexes per pass), the TypeOf-operand check
  (which re-lexed the entire module in one call), and the declaration
  assignment-offset helper. All three now ride the per-pass cache.
* Two lexer hot loops scan runs instead of calling a predicate per character:
  identifiers advance by an ASCII-run regex, with any non-ASCII continuation
  still checked by the exact predicate so the stopping point is unchanged, and
  whitespace trivia matches a run built from the same character set the
  predicate uses, with a fast path for the common no-trivia case.

### Added

* A CI language matrix, mirroring the one XLIDE added after its issue #6. One
  native-language sample per supported code page - Thai, Japanese, Simplified
  and Traditional Chinese, Korean, Central European, Cyrillic, Western
  European, Greek, Turkish, Hebrew, Arabic, Baltic, Vietnamese, KOI8-R/U,
  ISO-8859-2 and UTF-8 - drives the analyzer with native identifiers, string
  literals and comments, asserting the token stream round-trips exactly, the
  procedure parses under its native name, and both the module and whole-project
  passes stay silent. It runs on Linux and Windows, since the failure mode it
  guards is encoding-shaped. A cross-module case covers a natively-named Sub
  called from another module.

  The matrix also pins a known gap it uncovered: an identifier containing a
  combining mark (Thai, for instance) is split by the lexer, because character
  membership is decided with `str.isalpha()`, which is false for marks. That
  currently yields a false `undeclared-variable` on the fragment. Whether the
  VBE accepts such an identifier at all needs oracle evidence before the lexer
  changes, so the case is recorded as a strict xfail that will fail loudly if
  the behavior ever changes.

## 1.3.2 - 2026-08-03

### Internal

House style (agent.md UM-07) is plain ASCII, but em dashes had crept into four
test docstrings and into the prose of the AI-smells field guide - a document
whose own first rule is "Default to ASCII". Both are now consistent with the
rule they document.

The field guide keeps every character it is actually about: the rule that names
em dashes, en dashes, the ellipsis character and decorative emoji; the labeled
"Smells:" examples; the quoted bad patterns; and the quick-reference rows
listing them. Accented characters in cited researchers' names are also
preserved, since stripping them would misspell real people.

No analyzer behavior changes; the wheel is unaffected.

## 1.3.1 - 2026-08-02

### Performance

A profiling pass driven by a real-world 26,721-line class module. Identical
diagnostics before and after (the full suite, the oracle corpus sweeps, and a
new statement-token equivalence sweep all gate the change); the module's
analysis time drops from 27.2s to 3.4s (8x), and the whole containing
workbook through the CLI from 35s to 6s.

* Procedure-invariant derivations are no longer rebuilt per rule x procedure:
  the source-name shadow scope, the module non-callable index, the visible
  identifier-name base, the type and declaration-shape environments (module
  portion cached, cloned per procedure), and the procedure-symbol lookup
  (indexed by span start) are all memoized by object identity through a small
  bounded IdentityLru (mirroring upstream's WeakMap caches).
* One lex per module: every statement's token view is now derived from the
  module's shared memoized tokenization (binary search + offset rebase, with a
  fallback to slice-lexing when a span does not align), and the parser, the
  member-completion context, the inline-suppression scan, the call-shape
  helpers, and the unstructured-flow scan all ride the same cached stream
  instead of re-lexing per statement or per pass.
* Bare identifier references resolve through a per-module name index instead
  of scanning every module-level declaration per reference; bare type names
  resolve through a per-(project types, host model) candidate index; member
  receiver prefixes slice from the previous newline token instead of copying
  the whole module prefix; and the enclosing-procedure lookup binary-searches
  an indexed span table.

## 1.3.0 - 2026-08-01

### Added

A new oracle-backed rule, ported from XLIDE (issue #5): `late-bound-friend-member`.

Friend members are not on a class's IDispatch interface, so reaching one
through a receiver whose static type is Variant or Object raises runtime error
438 - and the compiler says nothing, because it cannot know the runtime type
either. The code compiles clean and dies on the first execution that reaches
the call. Three VBE oracle cases back the rule, including the non-obvious one:
a class reading its OWN Friend member through an `Object` local fails
identically.

Two receiver shapes are recognized: a bare identifier declared `As Variant` /
`As Object` / with no type at all, and a `Collection` element (`coll(i)` or
`coll.Item(i)`), since `Collection.Item` returns Variant and so loses the
element type however strongly typed the collection's contents are - the shape
that hides the bug in practice.

Scoped for no false positives: it fires only when the member name resolves
exclusively to Friend members of exhaustive project class modules, and stays
silent when the name is also Public anywhere, exists in the host object model
or a VBA runtime object, the receiver is strongly typed, or the name is
unknown everywhere (the VBE oracle records unknown members on late-bound
receivers as compile-valid).

The vendored data package is re-pinned to XLIDE v3.1.4: 415 oracle cases,
121 audited codes, a 118-rule catalogue. The evidence files are the only
analyzer-relevant upstream change since v2.5.12.

## 1.2.0 - 2026-07-08

Brings the port up to date with upstream XLIDE v2.5.12 (the previous release
mirrored v2.5.4). The vendored data package is re-pinned from XLIDE v2.5.0 to
v2.5.12: 412 oracle cases (was 397), 120 audited codes (was 117), and a
117-rule catalogue (was 115).

### Added

Three new diagnostic codes (XLIDE v2.5.5-v2.5.6):

* `mismatched-end-keyword` (warning): a procedure closed with the wrong `End`
  keyword (e.g. `Property Get ... End Function`) still compiles - the VBE
  accepts `End Sub`/`End Function`/`End Property` interchangeably - so the
  parser now treats the procedure as closed and reports a style warning
  anchored on the opener, instead of the previous missing-closer plus
  unmatched-closer error pair.
* `call-statement-multi-arg-parens` (error): a standalone (non-`Call`)
  statement that wraps two or more arguments in parentheses
  (`mySub2("a", "b")`) is the VBE "Expected: =" compile error. Scoped to
  callees that resolve to known procedures; single-argument ByVal grouping and
  object member calls stay silent.
* `if-reserved-keyword-in-condition` (error): a reserved If-control keyword
  (`If`/`Then`/`Else`/`ElseIf`) inside a block-If condition (`If If True Then`,
  `If True Then Then`) is a VBE Syntax error. Only keyword tokens match, so
  identifiers containing those words are never flagged.

New analysis behavior:

* Juxtaposed value expressions in an assignment RHS (`n = 1 n 1`) are reported
  as `invalid-expression-syntax` ("expected end of statement"), mirroring
  XLIDE v2.5.9.
* `#If` evaluation now handles the relational operators (`<`, `>`, `<=`, `>=`)
  and hex/octal literals (`&HFF`, `&O17`).
* Indexed collection accessors resolve to their element type regardless of the
  accessor's member kind (`ws.ChartObjects(1).Chart` now resolves); the
  explicit element accessors `Item`/`_Default`/`Add` are no longer re-indexed
  (a collection-of-collections such as `SparklineGroups.Item(1)` stops
  over-resolving); a mixed-element collection (`Sheets(...)`) resolves through
  its union surface; and empty parentheses count as a call, not indexing
  (XLIDE v2.5.10).

### Fixed

Mirrors the XLIDE v2.5.11 fixes for five false-positive families found in a
real-world library:

* The `Access` grammar word of an `Open ... For mode Access Read/Write` clause
  is no longer reported as `undeclared-variable`.
* A Byte array assigned to a String scalar (`s = bytes`, the documented VBA
  encoding conversion) is no longer reported as `array-assignment-to-scalar`.
* A `ReDim` inside a single-line `If cond Then ReDim a(...)` (and its `Else`
  arm) is recognized as an allocation instead of an unallocated access.
* The type name after `As` in `ReDim x(...) As TypeName` is no longer reported
  as `undeclared-variable`.
* A parenless call whose first argument is a parenthesized group
  (`AssertTrue (cond), "msg"`) now counts every argument instead of reporting
  a wrong `argument-count`.

And the XLIDE v2.5.8 adversarial-review analyzer fixes:

* One throwing rule can no longer blank a module's whole diagnostics pass; the
  engine isolates each rule and each shared walk.
* Word operators (`And`/`Or`/`Is`/`Mod`/...) are recognized in
  invalid-operator-sequence detection; the division-by-zero constant lookup no
  longer mis-matches a longer member chain (`a.Zero.Foo`); the
  runtime-argument-value rule rejects `obj.vba.Left(...)` receiver chains; a
  call with an out-of-range argument count reports one arity diagnostic
  instead of two; every `RaiseEvent` on a `:`-separated line is checked; and a
  bare `set-required` assignment target now recognizes project class types
  (`Dim a As SomeClass : a = Null`).
* Recursion-depth guards on the expression parser and the integer-constant
  evaluator keep pathological nesting within the "never throws" contract.
* Document/UserForm code names resolve as project globals in definition
  resolution, and host-global lookup is O(1).

Also mirrors the XLIDE v2.5.12 fix for a regression the v2.5.8 word-operator
widening introduced: a `Case Is > 5` comparison clause (MS-VBAL 5.4.2.10) is
grammar, not an operator run, so it is no longer reported as
`invalid-expression-syntax` (operator runs inside a Case body still are).

Also mirrors the XLIDE v2.5.12 juxtaposition fix: a `&`-suffixed integer
literal followed by a value (`s = 3000000000&"x"`) is not reported as
juxtaposed, because the VBE can read that `&` as concatenation (oracle case
`suffix_long_amp_glued_concat_accepted`).

### Development

A new drift gate (`tests/test_registry_parity.py`) statically proves every
catalogue rule has a Python emitter, so re-vendoring the data package after a
future upstream release turns CI red on exactly the rules still to be ported.

## 1.1.1 - 2026-06-20

### Fixed

Mirrors upstream XLIDE v2.5.x fixes that eliminate false positives on real-world
workbooks (validated against the fastjson and stdVBA workbooks):

* Recognize the hidden VBA intrinsics `VarPtr`/`StrPtr`/`ObjPtr` and the byte-string
  family (`LeftB`/`RightB`/`MidB`/`InStrB`/`AscB`/`ChrB` and the `$` variants), plus the
  `vbLongLong` constant, so they are no longer reported as `undeclared-variable`.
* A qualified `ReDim` target (`ReDim x.arr(...)`) resizes a member array and is no longer
  misreported as `scalar-redim` on the container variable.
* `Exit Function` / `Exit Sub` inside a `Property Get` are accepted (the VBE allows
  them), so they no longer raise `exit-wrong-proc`.
* The mandatory value parameter of a `Property Let`/`Set` may follow an `Optional` index
  parameter without a `required-param-after-optional` error.
* Default the `TWINBASIC` compiler constant to False so twinBASIC-only `#If` branches are
  inactive, and compare boolean `#Const` values by their VBA numeric form (`-1`/`0`).
* Harden token-name handling against an empty token, matching the upstream null-guard.

## 1.1.0 - 2026-06-20

### Added

* Inline suppression: `'@pyvba-ignore`, `'@pyvba-ignore-next-line`, and
  `'@pyvba-ignore-file` comment directives suppress diagnostics from within the source
  (optional comma-separated code list, case-insensitive, with a `-- reason` trailer). A
  malformed directive is reported as `analysis-suppression-directive`. A new
  `inline_suppression` option and a `--no-inline-suppression` CLI flag turn it off for
  an audit run.
* A `whole_project` flag on `analyze_project`, `analyze_loose_file` (default False for a
  single file), and `analyze_loose_files`, plus a `--partial-project` CLI flag and
  automatic partial treatment of a single targeted file.
* Usage-guide sections for inline suppression, "Whole project vs a single file", and
  "Use in CI".

### Fixed

* Workbook reader: class modules read out of a workbook were misclassified as document
  modules (they carry a `VB_Base` line like documents, but with the generic VBA class
  base GUID). Classification now keys on the GUID, so `New SomeClass` for a workbook
  class is no longer reported as `invalid-new-type-name`.
* Single-file analysis no longer emits the whole-project checks (`undeclared-variable`,
  `unknown-call`, `member-not-found`) as false positives: a rule that needs every module
  is skipped when the analyzed set is not the complete project, since a symbol declared
  in an unseen module is indistinguishable from an undefined one.

## 1.0.0 - 2026-06-20

The first public release: a pure-Python static analyzer for Excel VBA with a
no-false-positive discipline, where a diagnostic is reported only when it is
provably correct and anything unknown or ambiguous stays quiet.

### Analysis

* The complete analysis stack: lexer, parser, symbol and project index,
  conditional compilation, type inference, the Excel host object model, the
  member-completion surface, and the project-type registry.
* 85 diagnostic rules emitting a catalogue of 117 diagnostic codes, validated
  against a corpus of 397 real Excel/VBE behavior cases.

### Ingestion and entry points

* `analyze_module` for one module's source text, and `analyze_project` for a set
  of modules analyzed together with cross-module context.
* `analyze_loose_file` / `analyze_loose_files` for loose `.bas` / `.cls` / `.frm`
  export files, and `analyze_workbook` for VBA read directly out of Excel
  workbooks. `build_project_index` and `analyze_module_options_for` expose the
  per-module options for a custom pass.
* A `pyvbaanalysis.reader` package that strips the VBE export header, infers the
  module kind, and reads modules from Excel files.
* A command-line interface: `python -m pyvbaanalysis PATH ...` over loose files,
  folders, and Excel workbooks, with `--only`, `--severity`, `--select` /
  `--ignore`, `--fail-level`, `--format`, and CI-friendly exit codes.
* The headline entry points are re-exported from the package root, and the package
  ships a `py.typed` marker.

### Packaging

* MIT license and a Trusted Publishing release workflow (OIDC, no API tokens).
* One runtime dependency, pyOpenVBA, used to read VBA out of Excel workbooks and
  imported lazily.

### Documentation

* A usage guide, an API reference, a generated diagnostics catalogue, and a
  contributing guide.
