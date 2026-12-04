# Blocker Remediation Guide

An ALM conversion is fail-closed twice over: a pre-flight gate checks the whole
selection against the analysis in its own run folder before the first ALM
write, and any test whose conversion produces blockers is refused. At the
default Standard depth the gate proves that the converter reported no blockers,
not that each test builds in UFT — it says so itself, as a
`standard-depth-evidence` warning in `alm_preflight.json`; run a Deep analysis
for build-proven evidence. This guide covers the blockers the converter raises,
the pre-flight gate's refusal codes, the filesystem scan findings that hold a
verdict without stopping a conversion, and the warnings worth acting on. The
full coverage matrix is in [supported_versions.md](supported_versions.md); deep
diagnosis in [advanced_troubleshooting.md](advanced_troubleshooting.md).

## Blockers and their fixes

**1. `executefile` — script loads a library at run time**
`ExecuteFile` blocks **unconditionally**: the converter routes the statement to
its unsupported-construct handler, and the filesystem scan flags
`language-executefile` at error severity. The blocker is raised on the statement
itself, so linking the library to the test does not clear it. The fix is two
steps — link the library to the test (ALM: *Test Resources* tab; local: the
test's library list) **and delete the `ExecuteFile` statement**. A linked
library is converted once to a Python Function Library (`.pfl`, the Python
analog of `.qfl`) and linked to each converted test (not inlined into actions);
the converted test loads the linked `.pfl` into each action's namespace on
entry, so the loader call is redundant. ALM conversion uploads the `.pfl` as a
shared ALM "Function library" resource; local conversion writes it once to a
shared `FunctionLibraries/` directory under the output root.

**2. `Parameter()` read with no matching definition**
Reported as `<Action>: Parameter() referenced but no parameter definitions
(action or test-level) were found on the legacy test`, or `<Action>:
Parameter() references ['Name'] not found among the legacy test's action or
test-level parameter definitions`. A filesystem conversion words them
`<Action>: Parameter() referenced but no parameter definitions were found` and
`<Action>: Parameter() references ['Name'] not found among the local test's
action or test-level parameter definitions`.

Both **action-level** parameters (Action Properties → Parameters) and
**test-level** parameters (File → Settings → Parameters) are harvested from the
source test via UFT and re-authored on the converted Python test; test-level
definitions also satisfy `Parameter()` reads in any action that defines none of
its own, including the main flow (Action0).

Only a `Parameter()` call in the code is a read: the same words in a comment
(a commented-out line) or inside a string are not, and do not start the check.

The check is per action, not per name. An action that defines any parameters of
its own is not checked further, so a read of a name it does not define raises no
blocker and fails at run time — review those reads by hand. An action with no
definitions of its own blocks when a name it reads is also missing from the
test-level definitions.

Harvesting needs UFT, so this blocker appears only in a **Deep** ALM analysis or
in a real conversion. A Standard analysis (the default) never opens UFT; it
notes instead that the definitions will be harvested at conversion time, and a
filesystem scan never raises the blocker at all. An ALM asset can therefore pass
analysis and the pre-flight gate and then block during the conversion, which
aborts and rolls back the whole run. Run a Deep analysis (Analysis Depth = Deep)
before the conversion window on any project whose actions read `Parameter()`.

The fix is to add the missing definition in UFT, or replace the read with a
DataTable/Environment lookup. (Note: test-level default *values* carry, but
test-set runtime overrides do not propagate through the AOM main-flow
indirection.)

A third message, `Parameter() referenced by [...] but harvesting definitions
from the legacy test failed: <error>`, is not a missing definition: UFT could
not open the test to read them. Phoenix already retries transient UFT faults
three times, so read the error text and, if it names a UFT or license fault,
re-run. A filesystem conversion words it `... from the local test failed:
<error>` and refuses the test as a UFT tooling failure at every strictness
(*UFT One failed while reading this test: ...*), so it is never built without
its definitions; open the test in UFT to see why, then run Analysis again and
Run Conversion. The analysis reports it beforehand as `conversion-refused`, at
every strictness.

**3. `shared-assets` — the test owns no matching asset records** *(hard stop, no override)*
A test whose stored `Download.xml` names another test is usually an ALM
copy/paste, and that alone is not a stop. When ALM gave the copy its own asset
records (Phoenix checks this), it is a *pasted copy*: it converts like any other
test, from its own records, its notes name the test it was copied from, and the
scan report counts it in a *Pasted copies* row. Until a live run has measured
how UFT runs a converted copy, do not park a pasted copy while its original
converts, or the original while the copy converts.

`shared-assets` is what is left: the test owns no asset records of its own, or
its records do not match its manifest — for example a pasted copy converted
while its original was parked or converted differently, analyzed in a run
folder that does not hold Phoenix's first-sight record of it. The error names
the other test. Converting that test does not clear a test that owns no
records, or one whose records differ from its manifest in a way other than a
conversion's rename: that asset stays disqualified at the pre-flight gate. A
copy whose records its own conversion renamed is recognized again once its
original has been converted with the same actions — unless two action
records of either test share a description, which the error then names — or
once its first-sight record is in the run folder (copy
`alm_aom_work\alm_rollback\pasted_copy_owner_maps.json` there from the run
folder that first saw the copy). Do not park a `shared-assets` test on its
own: the other test converts in any run that proceeds. Both ways to give the
test records of its own change its identity — paste it again with *create
copies of related entities*, or save it as a new test from UFT, and it gets a
new test id and leaves its Test Lab history with the old one. If the copy is
redundant, point its callers at the other test and delete it instead. See
[advanced_troubleshooting.md](advanced_troubleshooting.md) §1a, which also
covers the renamed copy.

**4. Dynamic code (`Execute` / `Eval`)**
Replace the dynamic dispatch in the **VBScript source** with explicit calls or a
function map. A custom mapping rule cannot clear this blocker: mapping rules run
over the Python the converter has already emitted, after the blocker was
recorded, and the filesystem scan reads the unmodified VBScript source and never
consults mappings at all.

The **filesystem scan** raises this blocker for both the statement form and
`Eval` inside an expression (`x = Eval("…")`), and the **converter** refuses
both, on the line, as the construct `eval` — so the whole-ALM-project path,
which takes its blockers from the converter, names it too.

**5. `converted output is not valid Python`**
Four constructs reach the converter unrecognized: `GoTo`, `On Error GoTo
<label>`, `Class` blocks, and `#…#` date/time literals. It passes them through
and the result does not parse, so the syntax gate refuses the asset with
`converted output is not valid Python …` — on ALM analysis and on both
conversion paths. `--allow-blockers` cannot override it.

For an action converted from VBScript, the message ends by asking you to report
a converter defect. Before you do, open the named action at the reported source
line and look for those four constructs. Rewrite them in the source —
structured control flow instead of `GoTo`, `On Error Resume Next` with `Err`
checks instead of `On Error GoTo`, a function library instead of a class, and
`DateSerial(2000, 1, 1)`, `TimeSerial(10, 30, 0)` or `CDate("1/1/2000")` instead
of a `#…#` literal — then re-run the analysis. If none of them is present, the
message is right: report it with the run id and the action's VBScript. A message
that says instead that the Python source of an action does not parse refers to
an action that is already Python: fix it in ALM and re-run. A message that says
the Python source of an action is valid Python and its conversion is not is a
conversion defect: report it with the action script. When that action is
Phoenix's own earlier conversion of VBScript and the line was added to it
later (`import time`, say), the conversion reads the added line as Phoenix's
own text (docs/limitations.md, the section on actions that are already
Python): move the added code into a function library or a separate action, or
convert the action again from its VBScript source.

When the configuration has Custom Mapping Rules (`custom_rule_mappings`), the
message, and the filesystem analysis's remediation, start with *Custom Mapping
Rules are set, and they rewrite each converted line: check first whether a rule
produced this line*. The rules run on every converted line, so a rule whose
replacement is not valid Python refuses each test it rewrites. Correct or
remove that rule and re-run the analysis; only if no rule produced the line is
the rest of the message about the converter.

A filesystem scan names the date literal (`language-date-literal`, error
severity). Since 1.6.0 it also runs the conversion's syntax check on its own
dry conversion of each script, and reports a `converted-output-unparseable`
blocker that names the construct (`GoTo`, `On Error GoTo <label>`, or the class
and its lines) and the source line. Python reports one error at a time, so the
scan names the first refused line in each script: fix it and re-run the
analysis to see the next.

**5b. `converted-output-uncalled-method` (filesystem scan)**
After converting, a run validates the converted Python and fails when it finds a
UFT method that the code names without calling (`obj.Click` instead of
`obj.Click()`): the converted test would skip that step. Since 1.6.0 the scan
runs the same check on its own dry conversion, so a script that validation
would fail is a blocker here first, on the source line it comes from. Write the
call with its arguments in parentheses, or with `Call`, in the VBScript source,
or report the script; then re-run the analysis. Text inside strings and comments
is never a call: a `SectionStart "...", "WebEdit.Set on ..."` description is
not a finding, and neither is a property assignment such as
`oRS.Filter = "id = 1"`, even in a script that also has a
`converted-output-unparseable` blocker. In an action that is already Python
(`Script.pts`) the conversion itself calls every UFT method the code names
alone as a statement, and reads it through `_phoenix_arg` where it is used as a
value (passed as an argument, assigned, written inside an f-string;
docs/limitations.md), so what this finding reports there is
a statement that only names a method or a variable: call it if a call was
meant, delete it if not. Do not add parentheses to a property read such as
`oFile.Type`: its value is not callable.

**5b2. `converted-output-undefined-name` (filesystem scan)**
After converting, a run validates each converted action script and fails it
when the script reads a name nothing defines where VBScript would not have
stopped: a name the conversion writes itself (a helper of the runtime) that
the script does not define, or a name written in another spelling than the
one UFT or a linked function library defines it in (UFT's Python finds only
the exact spelling; VBScript ignores case). The analysis runs the same check
on its own dry conversion, in validation's words, on the source line the name
comes from. Write the name as UFT spells it in the VBScript source (for a
test object class, `Window`, not `window`), or report the script with its
VBScript source if the name is one the conversion writes; then re-run the
analysis. A variable the script reads and never assigns is not this finding:
the conversion gives it Empty, as VBScript does.

**5b3. `language-byref-out-argument` (filesystem scan)**
A call passes a variable to a parameter that the procedure assigns (or
re-dimensions with `ReDim`), for example `Sub Fill(a, b) : b = a & "!" : End Sub`
called as `Fill "v", res`.
VBScript passes arguments by reference unless a parameter is declared `ByVal`,
so the value `Fill` assigns to `b` reaches `res`. A converted Python procedure
cannot write a value back to the caller's variable, so `res` would keep its
old value. The conversion refuses the test at every strictness, and the
analysis names each such call, on its line, in the conversion's words: the
procedure, its parameter and the argument. It covers a procedure of the
action, of a function library the test links (the analysis reads which ones
from UFT; when UFT cannot be asked, every procedure of the function libraries
it assesses counts), a call inside a function library to one of its own
procedures, and a call inside a function library to a procedure of another
function library the same test links (the analysis names it on the calling
library). The value reaches the caller through a statement call
(`Fill "v", res`), `Call Fill("v", res)` and a call in any expression
(`If GetVal(res) Then`), for a variable and for an element of an array
(`arr(0)`). It does not reach the caller, and the call is converted, when the
argument is in its own parentheses (`Fill "v", (res)`), when a statement call
puts its one argument in parentheses (`One(res)`), when the parameter is
`ByVal`, and for a constant (the script's own or a linked library's `Const`),
an expression, an object's property (`obj.P`) or an element of an object
(`d("k")`). A parameter that a `For` or `For Each` loop uses as its counter is
a write like any other: the caller's variable holds the counter's last value
(`4` after `For n = 1 To 3`). Make the procedure a `Function` that
returns the value and assign it at the call (`res = Fill("v")`), or, when the
call does not need the value back, pass the argument in parentheses; then
re-run the analysis. A procedure that assigns a parameter and that no call
passes a variable to keeps its review warning,
`language-implicit-byref-out-parameter`.

**5c. `conversion-refused` (filesystem scan)**
The conversion would refuse this test before building it, for a reason in the
run's settings or the layout of the folders: with Overwrite Policy `fail`, a
destination that already holds files; an Output Root that is the reports
folder, a run folder or the source test itself; two tests that would be written
to the same folder, or one inside another; a destination that already holds a
different VBScript test. The scan makes the conversion's own checks with the
run's settings (the Migration Console passes its Overwrite Policy and Convert
Mode to the analysis) and gives the conversion's own words. Change what the
reason names, then re-run the analysis. With Overwrite Policy `fail`, a test
you have converted before is refused until you delete or move its converted
folder, or choose `backup` (the earlier output is kept as `<name>.bak`) or
`overwrite`.

Since 1.6.0 the scan also makes the conversion's checks on the test itself, in
the conversion's words: a `.usr` with no `[Actions]`; an action the `.usr`
declares whose `Script.mts` is missing (restore it or delete the action in
UFT); a test with no action of its own, only `Action0` and calls to other
tests' actions; and a call to another test's action (`Name [OtherTest]`) whose
test is not converted in the same run. The reason says why: no test of that
name under the source folders, the test parked or outside the include/exclude
filters, the test refused itself, no action of that name in it, or two tests
that call each other. Convert the whole call chain in one run. A
`LoadAndRunAction`, or a `RunAction` whose action name is built when the test
runs, that passes a variable (given a value before the call or not), an array
element or a `DataTable` cell after its first arguments is refused in the same
way: the called action may fill that argument and its parameters are not known
before the test runs. Call the action with `RunAction` and a literal action
name, or pass only values (literals and expressions), then run the analysis
again. An in-place
conversion over a `<name>.bak` folder whose `<name>` is missing (what a run
that stopped mid-publish leaves) is refused too: rename it back first.

The analysis also reads, on the same test UFT has open, what the build carries
from the source (see [limitations.md](limitations.md), *Test-level artifacts
not carried*): each action's shared object repositories, the six run settings
and the add-in set. A test whose build UFT would refuse is reported here, in the
build's words: UFT could not read one of them; UFT did not answer a run
setting; or UFT cannot open a shared repository the test associates (a file that
is not there, a relative path no folder holds, or an ALM path in a filesystem
conversion). Correct the association or setting in UFT (Resources > Associated
Repositories; File > Settings > Run), save the test and run the analysis again.
A UFT fault that a new attempt clears is reported as UFT's tooling failure
instead; run the analysis again.

The analysis asks UFT which function libraries each test links, read-only (see
[limitations.md](limitations.md), *Function libraries*), and resolves each one
as the conversion does, so it also reports, on the test that links it: a
linked library missing from disk (restore it, or remove the link in UFT: File >
Settings > Resources); a linked `.pfl` that would fail validation (correct
it); a linked library whose conversion the conversion's gates refuse (fix what
the library's own findings say); and, under Overwrite Policy `fail`, a shared
library an earlier wave wrote that would now convert to different text (see
5i). A test UFT cannot open, after a second try, is refused too, as a tooling
failure: open it in UFT to see why, then re-run the analysis. When a test the
run refuses is called by other tests, each caller up the chain is refused with
it, and the reason names the test at the end of the chain and why it is not
converted.

A test refused with *UFT One failed while reading or building this test, on
all 3 attempts* is not a finding about the test: UFT One failed on it three
times (its words follow *What UFT One said*), was closed and started again
between the attempts, and nothing was written for the test. Check that UFT One
is licensed on the machine and that no other program is using it (another
conversion, a test run, UFT open in another session), then run Analysis again
and click Run Conversion (from the command line, run `uft-migrate run` again).
A test the conversion converted on a later attempt says so in its notes. Only
a failure UFT's or COM's own words mark as such a fault is attempted again (UFT
dying in the middle of a call, a lost or busy connection, a license check, a
property UFT answers late); the name of a test, folder, repository or library
never makes it one, even where UFT's message repeats it, so a test UFT cannot
open, or a shared repository that is not there, is refused once in its own
words.


**5d. `converter-blocker` (filesystem scan)**
The converter itself records a blocker for this statement: an `Exit For` inside
a `Do` loop nested in the `For` (or `Exit Do` inside a `For` nested in the
`Do`), `Eqv`/`Imp` beside `&` in one expression, a variable named `None`,
`True` or `False`, a helper the converted code calls but the converter could
not emit, UFT steps the converted code would lose, or a call to a VBScript
function Python has no value for (`ChrB`, `LeftB`, `MidB`, `RightB`,
`LoadPicture`, `SetLocale`; the reason names it — see
[limitations.md](limitations.md#conversion-boundaries-fail-closed): remove a
`SetLocale` the test machines do not need, use `Chr`/`Left`/`Mid`/`Right`
for text). A test an earlier version converted and published, which calls one
of these by its bare name in a block head (`If ChrB(65) = "A" Then`) and
neither defines nor assigns that name, is refused the same way, on the line of
the call: the call would stop the test with a NameError. Since 1.6.0 the scan
reports it, on its source line where it has one, at every strictness: under
`strict` the conversion refuses the test, under `standard` it leaves the
statement out (a `# SKIPPED` comment) or builds it wrong and holds approval,
under `permissive` it writes `raise NotImplementedError` in its place (a test
published by an earlier version holds the call as the helper that stops the
test with VBScript's error 445, as the conversion of the VBScript does in a block
head). A name the action itself defines (also by `match`, by `exec` of a text
written in the action, by a write through `globals()` with a literal name, or
by `setattr` on the module with a literal name) or that a function library the
test links defines is not a refused call. A name set through a text or a key
the analysis cannot read (`exec(os.environ["X"])`, `globals()[key] = ...`) is
not counted: the call stays refused, and `locals()` and `vars()` inside a `def`
or a class bind nothing at module level. Rewrite the statement (for a loop exit, set a flag and leave each loop with its own
`Exit`), then re-run the analysis. A line that already carries a
`dynamic-code`, `language-date-literal` or `converted-output-unparseable`
blocker gets no second finding, and the conversion treats the test all the
same: under `strict` it refuses a test with `Execute`, `ExecuteGlobal`, `Eval`
or `ExecuteFile`, and at every strictness a test whose `#...#` date literal
converts to Python that does not parse; the run names it in the analysis's words
(`language-date-literal at source line N`, with the same reason and remedy).
The analysis's account of what the
conversion does with each test names those tests (`conversion_prediction` in
`scan_report.json`, *What the Conversion Does* in the scan report, and
*Proceed With Findings* in the Migration Console). An action that is already Python
(`Script.pts`) gets the same three findings (`converted-output-unparseable`,
`converted-output-uncalled-method`, `converter-blocker`) from the run's own
Python reading; fix the Python in the action, or convert the test from its
VBScript original.

**5e. `action-script-shadowed` (filesystem scan, warning)**
The action's folder holds a `Script.pts` beside the declared `Script.mts`. The
conversion reads the `Script.pts` (as Python) and not the VBScript, so the scan
assesses the `Script.pts` and names the `Script.mts` it does not convert.
Delete whichever of the two is stale, then re-run the analysis.

**5f. `path-filter-not-applied` (filesystem scan, warning)**
The path filters (`--include`/`--exclude`, Path Inclusions/Exclusions) left
this file out, but the conversion reads it anyway, so the scan assessed it:
the conversion keeps or drops whole tests and converts every action the
`.usr` declares, and it converts every function library a converted test
links whatever the filters say. Only UFT can tell which tests link a library,
so every function library the filters leave out is assessed and its findings
count, wherever it is stored: in a folder the filters exclude, or in the
folder of a test they leave out (only that test's own action scripts are
left out). Each blocker in such a library says that it matters only if a
converted test links the library. To leave a test out, exclude its whole
folder or add it to Out-of-scope tests; to leave an unlinked library out,
move it out of the source folders (excluding its folder is not enough).

**5g. `test-out-of-scope` (filesystem scan, warning)**
The test is in Out-of-scope tests (`--exclude-test-path`), so the conversion
leaves it untouched this wave. Since 1.6.0 the scan does not assess its
actions either: their findings no longer count toward the verdict, and the
test is not in `tests_discovered`. A function library (`.qfl`, `.vbs`) stored
in its folder is still assessed, and a second `test-out-of-scope` warning
names it: the conversion converts it for any converted test that links it,
and only UFT can tell whether one does, so its findings count. Keep shared
libraries outside test folders; move an unlinked one out of the source
folders. A test that calls one of its actions cannot be converted while it
is out of scope: the analysis reports that caller as `conversion-refused`
(5c).

**5h. `not-a-convertible-test` (warning) and `no-convertible-test` (filesystem scan)**
The conversion converts a folder only when it holds a `Test.tsp` and a `.usr`
file. `not-a-convertible-test` names a folder laid out like a test (a
`Test.tsp`, or `ActionN` folders) that lacks one of them: nothing in it is
converted. Restore the missing file (save the test again in UFT, or copy the
whole test folder), or move the folder out of the source folders.
`no-convertible-test` is a blocker: the source folders hold something but the
conversion has no test to convert (every test is out of scope, even when
nothing else is left to assess; or the source folders hold only function
libraries, or only such folders), so the run would write nothing and fail.
Add the folder that holds the UFT tests to the source folders, or bring a
test back into scope.

**5j. `library-not-linked` (filesystem scan, warning)**
UFT said which function libraries each test in scope links, and none links
this one, so the conversion does not convert it and writes no `.pfl` for it.
Its findings are reported as warnings (each says it does not hold the
verdict), and so are its unresolved references and any dependency cycle
through it: they are not counted in the dependency graph's unresolved edges
and cycles either. The warning counts every finding it holds back, and the
library has no planned-transformation row. Nothing to do if no converted test
needs it. If a test should use it, link it to that test in UFT (File >
Settings > Resources), save the test and re-run the analysis: the library is
then assessed and its findings count.

**5k. `python-library-invalid` (filesystem scan)**
A Python function library (`.pfl`) under the source folders is not valid
Python: it does not parse, so UFT could not load it either. The conversion
links a `.pfl` a test links as it is, after this same check, and refuses each
test that links one that does not parse, at every strictness. The analysis
reports the library itself only when it could not ask UFT which tests link it
(UFT already open, not installed, or not starting): if no test in scope links
it, the finding does not apply. When UFT said which tests link it, each of
those tests is `conversion-refused` instead. Correct the library (or link its
VBScript source instead, which the conversion converts), then re-run the
analysis; run it with UFT installed and closed to have it tell which tests
link the library.

**5l. `python-library-review` (filesystem scan, warning)**
A Python function library (`.pfl`) that a test links as it is names a UFT
method without calling it on the lines the warning lists (for example
`Browser("b").Exist` with no parentheses), or has a statement that is only a
name. It is your own Python: the conversion links it unchanged and UFT runs it
as written, so the warning never holds the verdict and the conversion refuses
nothing for it (the conversion notes the same lines on the test's row). In
your own code such a line is often intended: an attribute read such as
`field.type`, or a method passed as a value such as `fh.read`. Where a call was
meant, add the parentheses (`Exist` becomes `Exist(1)`) and re-run the
analysis; otherwise nothing to do.

**5l-2. `addin-not-installed` (filesystem scan, warning)**
A test is associated with an add-in that UFT One does not list as installed on
the machine that converts. UFT leaves an add-in it does not have out of a build
without a word, so the converted test is built without it, and the test's
conversion notes say so in the words of this warning. The source test itself
runs without the add-in on this machine, so the warning never holds the
verdict. Install the add-in in UFT One on the converting machine and run the
analysis again, or convert as it is and set the add-in on the converted test in
UFT.

**5m. `mixed-encoding` and `invalid-utf16` (filesystem scan)**
UFT One does not run the named file as it is written, so the source test does
not do what its text says. Each stops its test at every strictness: the
conversion refuses the test before UFT One is started, in the words of the
finding, and refuses each test that links such a function library. The ALM
analysis and the ALM conversion refuse the test in the same words. A library
no test in scope links holds nothing (see 5j).

- `mixed-encoding` — the file starts with a UTF-8 byte order mark, but the
  named lines hold bytes that are not valid UTF-8: usually ANSI text added to a
  UTF-8 file later (PowerShell 5.1's `Set-Content -Encoding UTF8` followed by
  `Add-Content`, for one). UFT One leaves out each such line when it opens the
  file, so the source test runs without it. A left-out line that holds only a
  comment changes nothing and is not reported. Open the file in a text editor,
  retype the characters on the named lines (or save the whole file as UTF-8
  from the code page the text was written in), and run the analysis again. If
  the test is right as UFT One runs it, delete those lines instead.
- `invalid-utf16` — the file starts with a UTF-16 byte order mark, but the
  named line holds a code unit that is not valid UTF-16 (half of a surrogate
  pair). UFT One cannot open a test whose action holds such a file, so the
  source test does not run, and the analysis does not ask UFT One about that
  test. In a linked function library (`.qfl`, `.vbs`) the finding says only
  that UFT One cannot read the library as it is written: what UFT One does
  with a test that links such a library was not measured, and the conversion
  refuses each test that links it. Correct the line in a text editor, save the
  file as UTF-16 or as UTF-8 with a byte order mark, and run the analysis
  again.

A finding in a script that no action of its test's `.usr` makes the
conversion read is a warning that says so: the conversion does not convert
that script, so it does not hold the verdict. Such a script sits in an action
folder the `.usr` does not declare (a leftover folder, or a folder link no
action names), or beside the script a declared action names (a `Script.mts`
beside the `Script.pts` the `.usr` declares). The analysis compares the file
each `.usr` entry names as the conversion opens it, so `.\Action1\Script.mts`
declares `Action1\Script.mts`.

A script that two tests read (an action folder that is a link to another
test's action folder, or two tests' action folders linked to one shared
folder) is converted once for each test, and when the conversion refuses it,
it refuses each of those tests. The analysis plans a converted script for each
test and names each refused test: the finding on the script names the test
whose folder holds it, and a `conversion-refused` blocker names every other
test.

See *Script encodings* in [limitations.md](limitations.md).

**5i. `shared-library-refused` (filesystem scan)**
With Overwrite Policy `fail`, the conversion refuses each test of the run that
links a shared function library an earlier wave wrote to `FunctionLibraries`,
when the library would now convert to different text: the `.qfl` was edited,
Script Preservation or a custom rule changed, or a newer Phoenix converts it
differently. Tests converted earlier link that `.pfl` by absolute path, so
rewriting it would change what they run. The scan converts each library the
earlier wave recorded the way the conversion will, and reports one blocker per
library when it could not ask UFT which tests link it (when UFT said so, the
refusal is a `conversion-refused` blocker on each test that links the library,
and a library no test links holds nothing). Without UFT it cannot name the
tests: which libraries a test links is stored in its `Test.tsp`, which only UFT
reads. Only a test that links the library is
refused; a test that does not is converted as usual, so if no test of the run
links it, the conversion converts normally and refuses nothing (under
Strictness `strict` its readiness then does not count this blocker). The
verdict stays no-go because the analysis cannot tell. To clear it, choose
`backup` (the earlier library is kept as `<name>.pfl.bak`) or `overwrite`, or
convert with the library and the settings it was converted with before, then
re-run the analysis. The same blocker names `PhoenixVBRuntime.pfl` when a
library needs VBScript helpers the runtime written by an earlier version lacks
(under `fail`: the library text is not the cause, so choose `backup`, which
keeps the earlier runtime as `PhoenixVBRuntime.pfl.bak`, or `overwrite`; the
rebuilt runtime keeps every helper the earlier one had, so tests converted
earlier still find theirs), or when a file of that name that Phoenix did not
write is in `FunctionLibraries` (under every policy: move that file away). When the
converter fails on a recorded library, the blocker names the library and the
error: the conversion fails each test that links it. That is a defect in
Phoenix; collect the diagnostics and send them to Merito.

**5a. `runtime-function-library` (filesystem scan)**
A script loads a function library at run time with `LoadFunctionLibrary`.
Conversion converts only the libraries associated with the test, so this one
would not be converted and the converted test would call functions that do
not exist. Associate the named library with the test (UFT: File > Settings >
Resources), remove the `LoadFunctionLibrary` call, and re-run the analysis.
ALM project analysis does not raise this finding; see
[limitations.md](limitations.md) for a sweep.

**6. Cross-test reusable-action references (RunAction/LoadAndRunAction)**
The test calls a reusable action that lives in another test. For **ALM
conversion** this is not a blocker: because ALM conversion is whole-project,
the callee is converted in the same run and the caller's external reference is
reconstructed natively (via `AddExistingAction`) so the shareable action stays
in its own test and is consumed by reference.

A reference that points at a test **outside the project being converted** is a
different matter: fix it so it points at a test inside this project. Converting
the other project in a separate run does not help — the pre-flight gate resolves
every reference against this run's own analysis records, so a caller whose
callee is elsewhere is refused as `unresolved-callee`, and every test that calls
that caller is refused as `callee-disqualified`.

For **local filesystem conversion**, a caller that references an action in
another local test must have that callee converted in the same batch (whole call
chain together); a reference whose local callee is not converted fails closed
rather than producing a test that can't resolve the call. Since 1.6.0 the
analysis reports that caller as `conversion-refused` (5c) and says why the
callee is not converted.

**7. Missing resource path references**
Fix broken absolute paths or convert them to relative. Per-action object
repositories and the test DataTable are carried into the converted test
automatically; external resources referenced by absolute path should be made
reachable (or relative) before conversion.

How the scan resolves a reference (filesystem scan):

- The path is the argument of a call that reads a file (`DataTable.Import`,
  `ImportSheet`, `ExecuteFile`, `RepositoriesCollection.Add`,
  `Environment.LoadFromFile`, `Workbooks.Open`, `OpenTextFile`, an XML
  `.Load`). A string that only looks like a file name, in a log message for
  example, is not a reference.
- A relative path resolves from the script's own folder first, then from each
  folder in `search_folders` in the configuration file. To make a file
  reachable, put it there or add its folder to `search_folders`.
- `Environment("TestDir") & "\<file>"` (or `Environment("TestDir")+"\<file>"`)
  in an action script resolves under the test folder. In a function library it
  stays unresolved, because the library can be loaded by several tests. A file
  the test uses from its own folder, in any call, is copied into the converted
  test at the same place (planned transformation `test-folder-file-carry-over`).
  One READ (`DataTable.Import`, `OpenTextFile`, `GetFile`, a copy's source,
  ...) through `Environment("TestDir")` or a relative path that leads out of
  the test folder (`"\..\Data\x.xls"`) is a `conversion-refused` blocker when
  the converted test goes to another folder and no test the same conversion
  converts writes that file beside it: convert in place, read the file by an
  absolute path, or move it into the test folder. When the file belongs to
  another test of the conversion that is not converted, the refusal names that
  test: resolve its own finding first. A path out of the folder that is only
  checked for (`FileExists`, `FolderExists`), logged, written or created does
  not refuse the test, nor does a `GetFile` whose file the script only
  deletes, moves or sets the attributes of, when an existence check of the
  same path lets that run only where the file is there (the check, not
  negated and not in an `Or`, in the condition of the `If` around it, an
  earlier `If` that leaves when the file is not there, or the check kept in a
  variable that `If` reads the same way). A variable, parameter or function
  is judged by every path the script may give it, in any branch, loop or
  call: one that leads out of the folder refuses the test, even where it is
  given on a condition that does not hold when the test runs (a value every
  branch of an `If` with an `Else`, or of a `Select Case` with a `Case Else`,
  gives anew before the read is not one of them). Give such a path a
  variable of its own, or convert in place. In Python, a `try` whose
  `except` goes on, `contextlib.suppress` or a context manager the script
  defines may skip the assignment in its body, and so does an error under
  `On Error Resume Next`: give the earlier path a variable of its own. A value
  that climbs out of a folder (`"\..\Shared"`,
  `fso.GetParentFolderName(Environment("TestDir"))`, a folder object's
  `ParentFolder`, `fso.BuildPath(..., "..")`, `Left`/`Mid`/`Replace`/`Split`/
  `Join` on such a path, `Chr(46) & Chr(46)`, Python's `os.path.dirname`,
  `.parent` or `chr(46) * 2`) that the script hands where the analysis cannot
  follow it (an array, an object, a `GetRef`, a Python tuple, container,
  attribute or lambda; a call out of the script, such as a procedure of a
  function library, when the path is built on `Environment("TestDir")`), or
  into a file call after a call that changes it, is the same blocker at the
  line of that value ("builds a path that climbs out of a folder ..."); so is
  such a value in a function library the test links that reaches a file call.
  Read the file by an absolute path (a parent step of a `Parameter`, a
  `DataTable` value, an `Environment` value other than `TestDir`, a special
  folder or an environment string climbs nowhere: the converted test reads
  the same file), or give the path to a variable the script reads the file
  through directly, or convert in place. `Left(Environment("TestDir"), 3)`
  (the drive) is refused only when the conversion writes to another drive.
- In place, a read of a file in another test's folder that the same
  conversion rebuilds in place keeps that file in the rebuilt test; a file
  that test's rebuild cannot keep (one UFT writes there) is a
  `conversion-refused` blocker for the reading test: keep a copy of the file
  outside the test folders and read that.
- A test-folder path built at run time that an action script reads
  (`Environment("TestDir") & "\Data\" & sName`) is the review item
  `test-folder-path-computed`, not a `missing-resource` blocker: see
  *Warnings worth acting on*.
- `RunAction` and `LoadAndRunAction` name their action (or test path) in the
  first argument; only that argument is a reference. The values passed to the
  action after it are data.
- The file `Environment.LoadFromFile` loads is an input like any other: missing,
  it is a blocker. When the scan can read it (a UFT environment XML file, or an
  INI file of `name=value` lines), the variables it loads resolve
  `Environment("Name") & "\<file>"` in the same script, and a file found that
  way is a resolved dependency.
- A path built from any other variable that is not a UFT built-in
  (`Environment("FrameworkRoot")`, `Environment("LibPath")`) is a review item,
  `environment-variable-path`, never a blocker: its value is set where the test
  runs. The same applies when the loaded value names a file that is not on this
  machine. Confirm that the variable is set and the file exists where the test
  runs. An environment file that exists but cannot be read is the review item
  `environment-file-unreadable`. Built-in run-time folders such as
  `Environment("ResultDir")` stay blockers when read.
- A variable is followed back to its last assignment in the same Sub or
  Function. A path still built at run time (another variable, a function
  call) cannot be checked, and the blocker names its expression.
- A file the test **writes** (`DataTable.Export`, `ExportSheet`, `SaveAs`,
  `SaveCopyAs`, `CreateTextFile`, `OpenTextFile` for writing or appending) is an
  output, not a dependency: it is listed among the resource references but
  raises no blocker.
- Each unresolved reference raises one `missing-resource` blocker at its line
  and one `unresolved-dependency-edge` blocker naming the target.

**8. Dependency cycles**
Refactor cyclical library/action references into a shared utility layer, then
re-run the analysis until the cycle clears: `scan` for filesystem tests,
where it is a `dependency-cycle` blocker, or `convert --alm --dry-run` (the
Migration Console's *Analysis* step) for an ALM project, where it shows as
*Dependency Cycles* above zero and keeps the verdict no-go. A conversion
attempted while a cycle remains is refused by the pre-flight gate with reason
`reference-cycle`, recorded in `alm_preflight.json`.

**9. `linked function libraries could not be resolved`**
The resource link exists but the download failed — check the resource still
exists in ALM and the account can read it.

**10. `Version control blocked` (status `vc-blocked`)**
A version-control operation failed for this asset. The usual cause is a
pre-existing checkout the connected ALM user is not allowed to undo — undoing
another user's checkout requires the "Manage checkouts"-equivalent ALM
permission — but a failed check-out or check-in carries the same status, so
read the asset's error text first. Grant that permission to the migration
account (or have the holder check in / undo their own checkout), then re-run
the whole-project conversion. There is no failed-asset-only re-run: ALM
conversion is whole-project and all-or-nothing, so `--failed-only` is refused
for it (it applies to ALM *analysis* — `--dry-run` without `--upload`). Do not
reach for `--resume`: it is never forwarded to the ALM pipeline, and because a
vc-blocked run ends in the `failed` state it is refused outright (exit 2) once
that run's rollback has completed. To
land the new run in the same folder, pass the same `--run-id` *without*
`--resume`.

That re-run converts everything the aborted run did not leave converted: the
vc-blocked asset, the assets recorded `not-attempted`, and the ones the abort
rolled back. An asset that an earlier conversion in the same run folder already
uploaded and verified, and that the server still holds as Python, is not rebuilt
— it is carried forward, reported `ok`, and counted under *Carried Forward* in
the executive summary. A carried-forward asset still serves as a callee: its
journal record holds the converted action layout its callers need, so a caller
converted later in the re-run is retargeted as usual. The one exception is a
journal written by an earlier version of Phoenix, before that layout was
recorded: a caller of a test carried forward from it blocks with *that callee
has no conversion record in this run* and stops the run. Convert in a new run
folder (a fresh run id, with the analysis run under it first) so caller and
callee convert together. If a pasted copy was converted while its original
was parked or converted differently, first copy
`alm_aom_work\alm_rollback\pasted_copy_owner_maps.json` from the earlier run
folder to the same place in the new one (blocker 3).

## Pre-flight gate refusals (`alm_preflight.json`)

A whole-project ALM conversion is judged against the analysis in its own run
folder before the first ALM write. If any asset is disqualified the run stops
with `status: preflight-failed`, nothing is written to ALM, and every
disqualified asset is named in `alm_preflight.json` with a reason code and a
`detail` line naming the asset, reference or blockers involved.

| Reason code | What it means | Fix |
| --- | --- | --- |
| `not-analyzed` | This run folder holds no analysis record for the asset. | Re-run the analysis into the same run id, or park the asset with `--alm-exclude-test-id` (park a test together with everything it calls and everything that calls it: see `parked-caller`). |
| `analyzed-but-not-selected` | The analysis covered it and it is in scope, but this run's discovery did not return it — not even the second time, which Phoenix runs before the gate when discovery comes back short (`alm-discovery-retried`). | If the test is still in ALM where it was, run the conversion again: a transient fault while ALM listed the Test Plan can cause this. Otherwise re-run the analysis so the scope matches, or park it explicitly. If the test was deleted from ALM, re-run the analysis rather than park it: a parked test that the analysis measured calling tests still in scope refuses them as `parked-caller`. |
| `blocked` — or any other non-`ok` analysis status (for example `shared-assets`, `no-actions`, `aom-build-failed`, `error`) | The analysis did not finish `ok` for this asset. The detail carries that analysis error, which for `blocked` quotes the first blockers. A pasted copy that owns its asset records is `ok` and is not listed here (blocker 3). | Fix the cause the detail names — see the blocker entries above. An `error` saying Phoenix could not read the test's asset records is a transient ALM fault, not a defect in the test: re-analyze the failed assets. |
| `converter-blockers` | Converter blockers on an asset the analysis nonetheless recorded `ok` — seen when the analysis ran with `--allow-blockers` and the conversion did not. The first three are quoted in the detail. | Fix them, or re-run the analysis without the override so it reports them too. |
| `unresolved-callee` | It calls a shareable action in a test that is not part of this analysis. | Re-point the reference at a test inside this project, or bring the callee back into scope if it was parked. |
| `ambiguous-callee` | Several tests in the project carry the callee's name and its path did not resolve. | Rename the duplicate tests in ALM. |
| `self-referencing-callee` | Its external reference resolves to the test itself. | Fix the reference in ALM. |
| `reference-cycle` | It belongs to a cross-test reference cycle, which the detail names in full. | Break the cycle. |
| `parked-caller` | A test parked out of this run — listed in *Out-of-scope test IDs* (`--alm-exclude-test-id`), or left out by a path filter: a *Path Exclusions* (`--exclude`) pattern it matches, or a CLI `--include` pattern it does not match — calls a shareable action in this test. The parked caller stays VBScript, and a shareable action runs in its caller's script engine, so converting this test to Python would break that call at run time. The detail names up to three callers, then *and N more*. A parked test may also call this test without naming it unambiguously: its call names no test of the analysis by full path (the test it called may have moved or been renamed since), and its name matches more than one test — several analyzed tests, or an analyzed test and a parked test, which can be the calling test itself. Phoenix cannot tell which one the call means, so it refuses each of them this run would convert rather than guess. That detail starts *May be called by a parked test, which stays VBScript, through a call that matches more than one test*, or, when a known parked caller also calls the test, continues after the known caller's detail with *It may also be called through a call that matches more than one test*. Either way it names each such call (after *Unmatched call(s):* in the first form) (the parked test, the path it calls, and the tests its name matches). A call whose full path names another parked test, or a test a path filter or its type leaves out of the analysis, means that test and refuses nothing this way. The analysis report lists each such test, with the tests that call it, under *Tests Step 6 Refuses Because Parked Tests Call Them*, before the conversion is tried. *Conversion Failed* quotes one example per reason code; `alm_preflight.json` holds every test's detail. | Fix and un-park the caller(s), or park this test too, with the rest of its call chain (every test that calls it or that it calls, directly or not). For an unmatched call: fix that call in ALM so it names its test by full path, then re-run the analysis; or park this test with its call chain, or un-park the caller with its chain. When that caller is left out by a path filter, the analysis never reads it, so re-running it hides the call without fixing it (the detail says so): fix the call in ALM first. For a caller in *Out-of-scope test IDs*, re-running the analysis with it still parked does not clear this refusal: the analysis reads which tests each parked test calls (read-only; see `parked-references-unread`), in the Migration Console as on the command line. A caller left out by a path filter is different: the analysis never reads it, so the gate sees its calls only when the analysis it judges measured it (a test moved since then into a folder a path exclusion removes, for example), and re-running the analysis with it still left out hides the call without fixing it. The detail says which case applies. If a calling test was deleted from ALM since the analysis, re-run the analysis. A test in a `.TrashCan` or `Recycle Bin` folder never counts as a caller. |
| `parked-references-unread` | A test parked out of this run in *Out-of-scope test IDs* (`--alm-exclude-test-id`) whose calls Phoenix could not read. It stays VBScript, and whether it calls a test this run converts is unknown, so it is refused under its own id. The detail starts with what to do and ends with *Not read:* and the reason: the analysis could not read the test from ALM (*could not read the test (ALM): …*, or a reading process that crashed, did not answer or could not log in); ALM did not find it (*not found in ALM*); its analysis record stopped before its calls were read (status `error`, `not-found`, `vc-blocked`, `process-crashed` or `shared-assets`), which is what *Refresh Report* leaves when you park such a test; the analysis this conversion is judged on never saw the test (a path exclusion left it out then, or it is newer); or the run folder's analysis was made by an earlier Phoenix build, which did not read which tests a parked test calls. The analysis report lists each such test under *Parked Tests That Need Manual Intervention*. | Re-run the analysis with the test still parked: *Run Analysis*, or `convert --alm --dry-run` (*Re-analyze Failed Assets* reads it as well, when the button offers that). The analysis reads the test's calls from ALM, read-only. *Refresh Report* does not read ALM and cannot clear this. If the read fails again, ALM cannot give this test's definition: delete the test in ALM if it is no longer used, or bring it back into scope and fix it there. If ALM did not find the test because it was deleted, a full analysis no longer lists it. The Migration Console has no override. On the command line `--allow-partial-conversion` overrides it, and the run still holds approval (below). A test in a `.TrashCan` or `Recycle Bin` folder never counts. |
| `callee-disqualified` | A test it calls cannot be converted in this run; the detail names the callee. When that callee is refused as `parked-caller`, the analysis report lists this test with it under *Tests Step 6 Refuses Because Parked Tests Call Them*. | Fix the named callee, or bring it back into scope if it was parked. If the callee is refused as `parked-caller`, follow that row: un-parking its caller, or parking the whole chain, clears both. |

`--allow-partial-conversion` overrides the gate: the run converts the eligible
assets and knowingly leaves the project part Python and part VBScript, with
every cross-test action chain through a skipped asset broken. The gate still
runs and still names every disqualified asset. A parked test refused as
`parked-references-unread` is not one of the skipped assets: you parked it, so
it was never part of the conversion and stays VBScript. The override over it
still holds approval. The executive summary lists *--allow-partial-conversion
was used over N parked test(s) whose calls could not be read* under its gate
failures, `uft-migrate summarize` over that run folder says the same, and the
command exits 2, even when every test in the conversion converted.

Failures during the conversion itself are a separate list. The analysis and
conversion reports carry a **Failure Breakdown by Category** table with a
*Recommended Action* for each per-asset status.

## Filesystem scan findings that still convert

A filesystem scan runs detectors the ALM path does not. Several are error
severity and hold the scan verdict at no-go, but the conversion does not refuse
a test for them: it converts the test whatever the verdict says, and the
Migration Console asks you to confirm *Proceed With Findings* first (that
question lists, separately, the tests the conversion does refuse, such as a
`conversion-refused` test). Strictness still decides whether a test carrying a
converter blocker is built — see *Strictness strategy*. Treat these as a
review list, not a stop.

- `uft-checkpoints-output` — `Checkpoint` / `OutputValue`.
- `uft-native-object` — `.Object` native access.
- `uft-descriptive-whitespace` — a descriptor whose value begins with the
  regex whitespace class (`"name:=\s+Foo"`); the report calls it a
  whitespace-sensitive descriptive string. Confirm the object still matches
  after conversion. Regular-expression descriptors in other shapes are not
  flagged.
- `language-dictionary` — `Scripting.Dictionary`.
- `language-byref-byval` — a literal `ByRef` or `ByVal` keyword in a signature.
- `enterprise-alm-reference` — an `[ALM]`, `td://`, `qc://` or `alm://`
  reference inside a script.
- `language-date-literal` — a `#…#` date/time literal. This one is more than a
  review item; see blocker 5.
- `unresolved-dependency-edge`, and `missing-resource` for the same reference —
  a resource reference the scan could not resolve to a file: missing,
  unreachable, or built at run time. Output files the test writes are not
  dependencies. See blocker 7; an unresolvable *linked
  function library* is more than a review item and stops its own test below.

`GetROProperty`, `GetTOProperty` and `SetTOProperty` are not on this list: they
are supported, convert with no converter blocker, and raise no scan finding.

Ordinary framework code raises several of these on nearly every test, so
"re-analyze until the report is clean" is not a reachable end state for a
typical project. Review each finding against
[supported_versions.md](supported_versions.md), accept it, and approve on that
evidence rather than chasing a green verdict.

Three findings do stop their own test at every strictness: an unresolvable
reference (a missing linked function library, or a cross-test callee that cannot
be resolved), converted output that Python cannot parse, and a script or linked
library UFT One does not run as it is written (`mixed-encoding`,
`invalid-utf16`, see 5m). Each is named in the conversion report.

The ALM path does not run these detectors — it checks cross-test references and
dependency cycles by its own rules (see blocker 6 and the pre-flight table) — so
an ALM project full of checkpoints can still report go. If you need those
constructs found across an ALM project, search your own source for them.

## Warnings worth acting on (not blockers)

- **`test-folder-path-computed`** — an action reads a path in its own test
  folder built at run time (`DataTable.ImportSheet Environment("TestDir") &
  "\Data\" & sName`), so the analysis cannot check which file it names. The
  conversion copies every file in the folder the literal part names (`Data`
  here; the whole test folder for `Environment("TestDir") & "\" & sName`, UFT's
  run-result folders `Res1`, `Res2`, ... excepted) into the converted test, so
  the converted test finds the same files the source finds. Nothing to do if
  the file is there when the test runs. To have the analysis check the file,
  write its name in the script (`Environment("TestDir") & "\Data\orders.csv"`)
  and run the analysis again. In an already-Python action the same item names
  `Environment("TestDir")`, held in a name, reaching a read through code the
  analysis cannot follow (`"{}\\orders.csv".format(base)`, a method, a lambda,
  a function called through another name); in VBScript, a procedure reached
  through a `GetRef` reference; in either, a read of a variable that may hold
  more than 64 paths. The whole test folder is copied. A path built at run time that is only logged or written is
  not an item. A path whose literal part leads out of the test folder
  (`"\..\Shared\"`), or a path such a call is handed that leads out of it, is
  refused in Convert Mode new instead.
- **`unrecognized-object-member`** — a name after a dot that the scan does
  not recognize, usually a method of your own framework. The scan already
  recognizes UFT test-object class names (`Page`, `WebEdit`, `SAPUIButton`
  and the rest of the shipped object model) and the members of VBScript
  built-ins and common COM objects (`Err`, `RegExp` and its matches,
  `FileSystemObject` and its files, folders and text streams, `Dictionary`,
  `XMLHTTP`, `DOMDocument`, `WScript.Shell`, UFT's `Setting`), so those raise
  no warning. Add only names that really are methods: `custom_uft_methods`
  (Migration Console: *Custom UFT Methods*) is a parentheses-enforcement list,
  so a property name added there gets `()` appended wherever it is read, and an
  assignment such as `x.Flag = True` becomes `x.Flag() = True`, which Python
  cannot parse. The warning's usage label, and its remediation text, follow
  this: `method-call` and `method-call-no-parentheses` are methods;
  `member-access` can be either a property read or a no-argument call, so check
  the snippet and leave a property as a review item.
- **`language-regexp-com`** — `New RegExp` or `CreateObject("VBScript.RegExp")`.
  Both convert through the `CreateObject("VBScript.RegExp")` COM wrapper, so
  the same VBScript regular-expression object runs in the converted test.
  Review the converted lines: confirm `Execute` match collections,
  `SubMatches` and the `Global`/`IgnoreCase`/`Multiline` flags behave as they
  did. Until 1.6.0 this was an error-severity finding, because `New RegExp`
  converted to invalid Python. A script that declares its own `Class RegExp`
  is not rewritten.
- **`duplicate-script-content`** — a `.vbs` or `.qfl` in a test folder has the
  same text as one of the test's action scripts, usually the action saved
  again under another name. Its findings are counted once, on the action, so
  fix the action. If no test links the copy, it is not converted; to leave it
  out of the analysis, move it out of the source folders (the path filters do
  not leave a function library out, see 5f).
- **Out-parameter writes** — a procedure that writes its own parameter, flagged
  whether or not `ByRef` is spelled: by the converter's own warning on both
  paths, and as `language-implicit-byref-out-parameter` in a filesystem scan.
  VBScript passes ByRef by default, so the write reaches the caller's variable;
  Python parameters are by value, so the caller keeps its old value. Return the
  value and update the call sites, or confirm the write is scratch-only. The
  literal `ByRef`/`ByVal` keyword is a separate, error-severity finding that
  only a filesystem scan raises.
- **Empty/Null/Nothing collapse** — review any logic distinguishing
  `IsEmpty` / `IsNull` / `IsObject` / `TypeName` / `VarType` results of a
  variable or of a value UFT returns: a variable holding Empty, Null or
  Nothing answers the same for all three (see the table in
  [limitations.md](limitations.md)). A comparison with the keyword `Null`
  converts exactly (it is `Null`, so its `If` takes the `Else` branch); where
  the intent was a test for Null, `IsNull(x)` says so in both languages.
- **Eqv/Imp on integers** — these convert with boolean semantics (`==`, `<=`)
  while VBScript is bitwise on integers, so review integer operands. The
  warning still opens "Eqv/Imp/Xor" for continuity with older reports; `Xor`
  converts exactly. An expression that mixes a top-level `Eqv`/`Imp` with a
  top-level `&` is a blocker, not a warning — add explicit parentheses.
- **Reserved word collisions** — a VBScript identifier that is a Python keyword
  (for example `pass`, `import`) or one of the Python builtins the generated
  helpers rely on (for example `str`, `len`) is renamed with a `_vbs` suffix,
  and `_vbs_2` onwards if that name is taken. No warning is raised and no
  mapping file is written, so search the converted scripts for `_vbs` wherever
  other code refers to those names as text.
- **On Error regions** — statements are guarded individually with a faithful
  `Err` object; validate intended skip/continue behavior on error paths.
- **ALM entity locks** — a lock never fails an asset. After a 10-second
  grace period and a release attempt, the asset is converted and
  **overwritten** either way (an ALM lock does not gate
  `ExtendedStorage.Save`, only entity metadata writes). The run records
  `entity-lock-force-revoked` or `entity-lock-not-cleared-proceeding`, and
  the asset's note names the lock holder — plus their machine, ALM session id
  and lock times when the migration account can read the project's LOCKS table
  through OTA, which is usually only the case where the lock was revoked.
  Nothing to re-run — but whoever was editing that asset has lost their
  work and may hold a stale copy in their ALM client. On a version-controlled
  project, use the analysis report's **Version Control & Locks** section as the
  chase list to get people out of the project *before* the window; that section
  is rendered only where the project uses version control. Without it, a lock
  shows only in the notes of the assets it affects.

## Strictness strategy

Strictness is a **filesystem-conversion** lever. The whole-project ALM path
runs at `strict` unconditionally — analysis as well as upload — because ALM
conversion overwrites live tests in place, and the analysis pass must judge each
asset with the same converter that would convert it. `convert --alm --dry-run`
(the Migration Console's *Analysis* step, at both Standard and Deep depth) goes
through the same per-test routine as the upload, so whatever Strictness you set
is coerced there too: silently for `standard`, with a per-asset note for
`permissive`.

- `strict` — refuse to build any test that carries a converter blocker (the
  rest of the wave still converts), and fail a filesystem run's status while
  any scan blocker or review-required finding remains. Use for release
  conversions (forced automatically on the entire ALM path, analysis and
  upload).
- `standard` — record the blocker, replace the blocked construct with a
  `# SKIPPED` comment, and still build the test.
- `permissive` — replace the construct with a `raise NotImplementedError` stub
  and record a warning rather than a blocker. The test still reports converted
  and fails only when that line runs. Filesystem exploration only; it never
  reaches an ALM run.

Strictness changes which tests are built and the run's pass/fail status, not
what is found: every strictness inventories every finding in one pass. Two
blockers ignore it entirely — an unresolvable reference, and converted output
that Python cannot parse, refuse their test at every strictness.

## The override, and when not to use it

`--allow-blockers` (CLI only; the Migration Console has no override — park
deferrals on Step 5) uploads a blocked test anyway and records the override in
the run notes. It is an **ALM** lever: on a filesystem run it is not consulted
at all, and Strictness is what decides whether a blocked test is built. The
only legitimate use is a blocker you have personally verified is unreachable
(dead debug branches).

Uploading under the override does not mean the test fails where the blocker is.
ALM conversion always runs at `strict`, so an unsupported construct — an
`Execute`, `Eval` or `ExecuteFile` statement, or an `Exit For`/`Exit Do` aimed
at the wrong loop kind — becomes a `# BLOCKED:` comment and silently does
nothing at run time. A dropped `Exit` can let a loop run on or never end. Some
blockers convert to logic Phoenix already knows is wrong, such as an `Eqv`/`Imp`
mixed with `&`. Others fail only when the line runs, such as a `Parameter()`
with no definition. The test can pass while skipping or miscomputing work, so
never use the override to make a status report green.

## Remediation loop

1. Run the analysis — `scan`/`analyze` for filesystem tests,
   `convert --alm --dry-run` (the Migration Console's *Analysis* step) for an
   ALM project — and read the Scan HTML blocker inventory.
2. Fix at the source where possible (link libraries and delete the
   `ExecuteFile` lines, add missing parameter definitions or replace the
   `Parameter()` reads, remove dead dynamic code).
3. Add custom mapping rules for mechanical, framework-specific patterns. Rules
   tidy lines that already convert; they cannot clear a blocker, because they
   run over the emitted Python after the blocker has been recorded.
4. `Re-analyze Failed Assets` (Migration Console) or `--failed-only` until only
   reviewed, accepted findings remain.
5. **ALM projects only:** for anything you are deferring rather than fixing,
   copy the report's **Park the Failed Assets** list into *Out-of-scope test
   IDs* (Step 5, Risk Analysis) and re-analyze — parked assets leave the scope
   and stop counting as failures. Park a shareable-action chain whole or not at
   all: parking a test that a surviving test calls turns that call into an
   unresolved reference, so the report stays no-go, and parking a caller whose
   callee still converts would leave a VBScript test calling Python actions,
   which the pre-flight gate refuses (`parked-caller`, above): the analysis
   reads which tests each parked test calls, and its report lists every test
   the conversion would refuse for that under *Tests Step 6 Refuses Because
   Parked Tests Call Them*. The copy block leaves out a
   failed asset whose calls tie it to tests the block does not park, whether
   it calls them or they call it, and names the tests to park with it (*park
   only together with …*). It counts a call the way the pre-flight gate will
   once the asset is parked: a call that names no test by full path and
   whose name matches more than one test ties the asset to every test of
   that name. Assets the report marks "do not park" are
   withheld from the copy block too and stay in scope. If you park a failed asset whose
   analysis stopped before it read the test's calls (status `error`,
   `not-found`, `vc-blocked`, `process-crashed` or `shared-assets`) and
   refresh with *Refresh
   Report*, which does not read ALM, the conversion refuses it as
   `parked-references-unread` until *Run Analysis* has read it. On the
   filesystem path, *Out-of-scope tests* removes tests from the conversion
   and, since 1.6.0, from the scan verdict: their actions' findings no
   longer count, but a function library stored in their folders is still
   assessed (5g), and a test that calls one of their actions is refused
   (5c).
6. **ALM project:** re-run the read-only analysis (`convert --alm --dry-run`,
   or the Migration Console's *Analysis* step) — no ALM writes, and no
   `--confirm-alm-backup` on the CLI (the Migration Console takes the backup
   confirmation earlier, on Step 3) — review the report, then convert for real
   with `--upload --confirm-alm-backup`. Convert into the same run id as the
   analysis you reviewed: pass the same `--run-id` to both, or give
   `--domain`/`--project` on the command line both times so the default
   `<Domain>-<Project>` run id matches. Domain and project read only from the
   config file produce a new timestamped id on every run, and the pre-flight
   gate then refuses every asset as `not-analyzed`. **Filesystem:** `convert`
   writes the converted tests every time; `--dry-run` is an ALM-only control and
   is silently ignored on a filesystem run, so there is no preview mode — review
   the previous `analyze`/`scan` report instead, and point `--output-root`
   somewhere disposable if you want a throwaway pass.
