# Known Limitations

The complete conversion coverage matrix — what converts automatically, what
is approximated with warnings, and what fails closed — lives in
[supported_versions.md](supported_versions.md). This page covers the
boundaries and caveats that apply to the current release.

Phoenix offers exactly two conversion paths: **local filesystem** conversion
of UFT test directories on disk, and **whole ALM project** conversion. Both are
**AOM-canonical** — each test is opened, converted, and re-saved through UFT's
own Automation Object Model, producing a structurally valid, runnable Python
test for UFT 26.1 or 26.3 (never hand-patched binary `Test.tsp`/`.usr`, never a source-only
transpile). Both therefore require UFT installed locally; the filesystem path
saves to a local directory, the ALM path saves back into ALM (preserving each
test's ID). ALM conversion is all-or-nothing for a given domain/project — you
cannot convert an arbitrary subset. This is a hard rule, not a limitation to
work around: a callee action runs inside the *caller's* script engine, so a
call chain must be uniformly one engine (all Python). Converting the whole
project keeps every chain uniform and lets Phoenix rebuild cross-test
shareable-action references natively (see below). The CLI-only
`--allow-partial-conversion` override exists, but it knowingly leaves the
project half Python and half VBScript and is not a safe way to convert a
subset; see [alm_safety.md](alm_safety.md).

## Conversion boundaries (fail-closed)

These constructs are refused rather than converted. ALM project conversion
always runs at `strict`, so each one blocks its test and stops the
whole-project run unless it is overridden with the CLI-only
`--allow-blockers` (the GUI has no override). Local filesystem conversion
follows its Strictness setting, which changes what "refused" means — see
*Strictness on the local path* below.

- **Dynamic code** — `Execute` / `Eval` used as a statement (`ExecuteGlobal` is
  refused the same way), and `Eval` inside an expression (`x = Eval(s)`,
  `If Eval(s) Then`), which evaluates VBScript text at run time that a
  converted test has no VBScript engine to evaluate. No deterministic
  translation exists; replace it in the source with explicit dispatch (a
  custom mapping rule cannot clear this blocker). A refused call in a block's
  head (`If`, `ElseIf`, `For`, `Do`, `Loop`, `While`, `Select Case`, `Case`,
  `With`) keeps its block: the head is refused on its line and the lines it
  governs stay inside it. Where the strictness builds the test anyway
  (`standard`, `permissive`), the head is kept with the refused call written
  as `_phoenix_refused(...)`, so the converted test stops on that line with
  error 445 and a message that names the call and why it was not converted.
  A later analysis or run of that converted test names the line again.
- **VBScript functions Python has no value for** — a statement that calls
  `ChrB`, `LeftB`, `MidB` or `RightB` (they build strings cut at a single
  byte, which a Python string cannot hold), `LoadPicture` (an OLE picture
  object) or `SetLocale` (it changes how VBScript writes and reads every later
  number and date, which the converted test cannot follow) is refused, and the
  analysis names it on its line (`converter-blocker`). A procedure the script
  declares under one of these names is the script's own and converts. Remove
  `SetLocale` when the machines that run the tests already use that regional
  format; replace the byte functions with their character forms (`Chr`,
  `Left`, `Mid`, `Right`) where the data is text.
- **`ExecuteFile`** — every `ExecuteFile` statement is refused, whether or not
  the library it loads is linked to the test. Link the `.qfl` to the test (as
  an ALM Test Resource for ALM conversion, or on the test's library list for
  local conversion) so it is converted once to a Python Function Library
  (`.pfl`) and linked automatically, then **delete the `ExecuteFile` line** —
  linking the library does not clear the blocker.
- **`Parameter()` names with nothing to resolve against.** Action-level and
  test-level parameter definitions are both harvested from the source test and
  re-authored on the converted one, and a main-flow `Parameter()` read
  resolves against the test-level set. What fails closed is a name that is in
  neither: in an action with no action-level definitions of its own — the main
  flow always — a `Parameter()` name absent from the test-level definitions
  blocks the test. On a filesystem conversion a name that only a comment
  mentions is not a read: it neither blocks the test nor is given a
  definition on the action. Only *default* values are carried; test-set run-time
  overrides do not propagate. The check is per action and needs UFT, so it runs
  during a conversion or a Deep ALM analysis, never in a standard ALM analysis.
  A filesystem analysis asks UFT for the definitions at every strictness,
  read-only, in the session in which it reads each test's linked libraries
  (only for a test whose actions read `Parameter()`), and under `strict`
  reports the refusal on that test and on each test that calls it
  (`conversion-refused`); when UFT cannot be asked, its `linked-library-scope`
  warning says it could not check them.
  On a local filesystem conversion this blocker is waived at the default
  `standard` strictness, and unlike the constructs above it leaves no trace in
  the script: the `Parameter()` call is published unchanged, with no
  `# SKIPPED` comment, and the test fails at run time with UFT's
  `Parameter <name> not found`. Use `strict` if you want the conversion to
  refuse it. A test whose definitions UFT does not give at all (the read
  itself fails: `Parameter() referenced by [...] but harvesting definitions
  from the local test failed: ...`) is different: a filesystem conversion
  refuses it at every strictness as a UFT tooling failure, after converting it
  again when UFT's words say a retry may clear it, and never builds it without
  its definitions; the analysis reports that refusal, and each caller's, at
  every strictness.
- **A RunAction argument that receives an output parameter.** VBScript's
  `RunAction "A", oneIteration, "x", outVar` passes the input values first and
  the variables the called action's OUTPUT parameters fill after them. UFT's
  Python RunAction takes only the input values, so the converted action calls
  `RunAction("A", oneIteration, "x")` and then reads each output into its
  variable, `outVar = Parameter("A", "outP")` (measured on UFT One 2026.3: the
  value the called action wrote, at script level, in a function and in a
  `try` block alike). Which arguments are outputs comes from the called
  action's parameter definitions, which the conversion asks UFT for (for an
  action of another test, `RunAction "A [OtherTest]"`, from that test). A
  call whose definitions are not known (`LoadAndRunAction`, an action name
  built when the test runs, or definitions UFT does not give) and that passes
  a variable, or another place a value can be stored (an array element, a
  `DataTable` cell, a `Parameter()` slot), after the first arguments is
  refused in the analysis and in the run alike, whether or not the variable
  was given a value before the call, because the called action may fill it
  (`...passes outVar for the called action to fill, and which of its
  parameters are outputs is not known...`). Literal and computed arguments
  (`"x"`, `1 + 2`, `"a" & b`) are input values and are converted. To convert
  such a call, call the action with `RunAction` and a literal action name.
  The definitions of each test are asked of UFT once per run, and the
  analysis that cannot ask UFT does not judge a call whose action name is
  known. The ALM conversion does the same: it reads the test's own
  definitions with the Parameter() definitions it already asks for, takes
  those of another test's action from that test's conversion earlier in the
  run (from that test's downloaded source, read once for the run, when its
  conversion read none), and its analysis (which opens no UFT) judges only the calls whose
  action is loaded or named when the test runs.
  The read of an output of another test's action,
  `Parameter("X [OtherTest]", "out")`, is the form a converted caller used,
  run from ALM's Test Lab on UFT One 26.1, to pass the value a called action
  of another test wrote (docs/SURFACE_MAP.md § 16 and § 20.1). Measured on
  UFT One 2026.3 for a test run from a folder on disk: the read returned the
  value the called action wrote, at script level (inside `try` or not), inside
  a function and in a loop. A Const, a named constant (`vbCrLf`, `micPass`,
  `dtLocalSheet`) or a call of a VBScript function (`Trim("x")`, `Date`, `Now`)
  passed to the call is not an output slot and does not make it refused,
  unless the action or a function library it links declares or assigns a
  variable of that name (`Dim time`, `Dim month(11)`): that name is then a
  variable, and the call is refused like any other variable. Every name of a
  `Const A = 1, B = 2` statement is a Const. In
  the ALM conversion, a call that passes a variable to an action of a test
  whose parameters were not read in the run (the test is not converted in it)
  is refused in the run's words, in the analysis (which opens no UFT) as well,
  unless that test is among the tests the analysis covers. A name that a function library declares counts as
  a variable in every test that can link that library; where the analysis
  cannot ask UFT which libraries a test links, it counts the names of every
  library in scope. A `Dim` inside one procedure makes its name a variable for
  every `RunAction` call in the action, not only for the calls in that
  procedure.
- **Cross-test reusable-action callers require whole-project conversion.**
  A test that calls another test's reusable actions (`RunAction "X
  [OtherTest]"`) executes the callee inside the *caller's* engine, so the
  whole chain must be uniformly Python — a mixed VBScript/Python chain
  fails at runtime (a VBScript caller executing a Python callee errors on
  line 1). This is why ALM conversion is whole-project: converting the
  entire project together keeps every chain uniform and lets Phoenix see
  inbound references from any test. When a caller is converted, its
  external "call to existing action" references are **reconstructed
  natively** (via UFT's `AddExistingAction`) so the shareable action stays
  in its own test and is consumed by reference — the action body is never
  copied or inlined into the caller. A filesystem conversion refuses a caller
  whose callee is not converted in the same run (not under the source
  folders, parked, outside the include/exclude filters, refused itself,
  lacking the named action, or in a call cycle), and the analysis reports it
  first (`conversion-refused`).
- **A test made only of calls to other tests' actions is not converted.** A
  filesystem conversion builds a test from its own actions; a test whose
  `.usr` declares only `Action0` and `Name [OtherTest]` calls has none, and is
  reported "No actions had a readable Script body" by the conversion and by the
  analysis. Converting such driver tests would need the main flow rebuilt with
  only `AddExistingAction` calls, which has not been verified against UFT.

**Strictness on the local path.** `strict` refuses the test: the construct
becomes a `# BLOCKED` comment and nothing is built. `standard` — the shipped
default — still builds and publishes the test, with the construct replaced by
a `# SKIPPED unsupported …` comment and the blocker recorded as waived
(`OVERRIDE: proceeding despite N blocker(s)` in the conversion notes).
`permissive` publishes a `raise NotImplementedError(...)` stub in its place and
records only a warning. At `standard` the construct is silently skipped rather
than failed; at `permissive` it stops the action the moment it is reached. In
both cases the verdict alone will not tell you, so read the conversion notes as
well.

**Checkpoint/OutputValue objects are flagged by the local filesystem scan
only.** There they are **scan-report errors**: they turn the run's verdict to
`no-go` and are listed per line. **ALM project analysis does not run those
detectors at either depth**, so an ALM project full of checkpoints can still
report `go`. On both paths the line itself is still converted, so review every
such line before you approve the run. Before an ALM conversion, find them in
your own source:

```powershell
Get-ChildItem -Recurse -Include Script.mts,*.qfl,*.vbs |
  Select-String -Pattern '\.(Check|Output)\s*\(?\s*CheckPoint\s*\('
```

**`GetROProperty`, `GetTOProperty` and `SetTOProperty` are supported.** They
convert to the UFT Python API with no converter blocker at any strictness, and
since 1.6.0 neither scan raises a finding for them: they do not affect the
verdict.

For an ALM project, run it over an export or over the downloaded folders named
in the next section.

**Constructs that convert to Python that does not parse are refused, and
since 1.6.0 the filesystem scan blocks them.** The converter has no
translation for these and emits them as written, so the action
does not compile:

- **`GoTo <label>`** (and its inline form `If … Then GoTo <label>`).
- **`On Error GoTo <label>`**. (`On Error Resume Next` and `On Error GoTo 0`
  *are* supported.)
- **VBScript classes — `Class` … `End Class`, `Property Get/Let/Set`, and
  `New <YourClass>`.** They are emitted as calls (`Class(Cart)`,
  `Public(Property Get T)`). `New RegExp` is the exception: it converts (see
  *Supported Windows COM and WMI patterns*).

Every conversion refuses such an action with *"converted output is not valid
Python"*, at every strictness, and `--allow-blockers` cannot override it.
That message calls itself a converter defect; for these constructs it is not
one, and the fix is in the VBScript. ALM project analysis applies the same
check to every converted action body. The **filesystem scan** runs the same
check on its own dry conversion of each script and reports a
`converted-output-unparseable` blocker that names the construct (for a class,
its name and lines) and the source line, so the verdict is `no-go`. Python
reports one error at a time, so the scan names the **first** line conversion
refuses in each script; fix it and run the analysis again to see the next. A
line that already carries a date/time-literal or other scan error is not
reported twice. Remediation is ordinary VBScript refactoring: replace `GoTo`
with structured flow (`If`, `Do … Loop`, `Exit Do/For/Sub`), replace
`On Error GoTo <label>` with `On Error Resume Next` and `Err.Number` checks,
and replace a class with Functions and Subs in a function library associated
with the test.

The filesystem scan also runs post-conversion validation's other check on that
dry conversion: a UFT method the converted Python names without calling is a
`converted-output-uncalled-method` blocker on its source line, because the run
would fail validation over it. And it runs the conversion's own pre-build
checks with the run's settings: a test the conversion would refuse (for
example an occupied destination under Overwrite Policy `fail`) is a
`conversion-refused` blocker in the conversion's words. What the scan cannot
foresee is a failure of UFT itself during the build (a crash, a license or COM
error) and a destination that appears between the analysis and the run.

**`LoadFunctionLibrary` is a filesystem-scan blocker.** Conversion converts
only the function libraries associated with the test (its Resources
settings); a library loaded at run time with `LoadFunctionLibrary` is never
converted, and the converted test would call functions that do not exist.
Since 1.6.0 the filesystem scan reports a `runtime-function-library` blocker
for each library a `LoadFunctionLibrary` call names, and records the library
as a dependency of the script (a file it cannot find is also a
`missing-resource` blocker). Associate the library with the test and remove
the `LoadFunctionLibrary` call, then run the analysis again. **ALM project
analysis does not raise this finding**, and the conversion does not refuse the
call, so on the ALM path find these yourself with the sweep below.

### Not detected before conversion — find these yourself (known gap)

One construct reaches a conversion without a finding on one path:

- **`LoadFunctionLibrary` on the ALM path** — see above; the filesystem scan
  blocks it, ALM project analysis does not. The converted test compiles, and
  a call to a function of the library that was never converted raises
  `NameError` when UFT runs the line.

A pre-migration sweep of the source, run from the root of your test folders,
finds it:

```powershell
Get-ChildItem -Recurse -Include Script.mts,*.qfl,*.vbs |
  Select-String -Pattern '(?<![\w.])LoadFunctionLibrary\b'
```

Treat every hit as a review item (a match inside a comment or a string
literal is a false positive). For an ALM project, run the same sweep over an
export, or over the folders a GUI Analysis or `convert --alm --dry-run`
downloads under `out\<run id>\alm_aom_work\` in the folder you launched
Phoenix from: `test_<id>_source` holds each test's scripts and
`test_<id>_libraries` its linked function libraries.

## Semantic approximations (converted, with per-file warnings)

- **A variable that holds `Empty`, `Null` or `Nothing` holds one value,
  Python's `None`**: an uninitialised variable, `x = Null` and
  `Set o = Nothing` alike. A value UFT or another COM object returns cannot be
  told apart either: Python's COM bridge hands back `None` for COM's Empty and
  Null. So `IsEmpty`, `IsNull`, `IsObject`, `TypeName` and `VarType` of such a
  variable answer the same for all three, measured against `cscript.exe`:

  | The variable | VBScript (`IsEmpty`, `IsNull`, `IsObject`, `TypeName`, `VarType`) | Converted test |
  |---|---|---|
  | `Dim x` (Empty) | True, False, False, `Empty`, 0 | True, **True**, False, **`Nothing`**, 0 |
  | `x = Null` | False, True, False, `Null`, 1 | **True**, True, False, **`Nothing`**, **0** |
  | `Set o = Nothing` | False, False, True, `Nothing`, 9 | **True**, **True**, **False**, `Nothing`, **0** |

  Arithmetic with such a variable reads it as Empty: after `x = Null`,
  `x + 1` is 1 where VBScript gives Null. Review a test that tells the three
  apart; the conversion warns on every file that calls one of these five
  functions.
- **A comparison with the keyword `Null` is exact**: its result is Null, as in
  VBScript, so `If x <> Null` takes the `Else` branch, `Not (x = Null)` is
  Null too, and `+`, `-`, `*`, `/`, `^`, `Mod` and `\` with it give Null. A
  variable assigned that result holds Null (`r = (x = Null)`: `IsNull(r)` is
  True and `TypeName(r)` is `Null`). Handed to an object's method, a procedure
  of the test or a property, it is passed as `None`, which COM receives as
  Null (`d.Add "k", (x = Null)` stores Null), also when it is an element of an
  array a `For Each` walks, in the test or in a procedure the array is handed
  to.
- `Eqv` / `Imp` convert with boolean semantics: exact when the operands are
  conditions (`If a = 1 Eqv b = 2`), approximate on integers, where VBScript
  is bitwise (`5 Eqv 3` is -7) — those sites are flagged per file and need
  review. `Xor` is **not** approximate: it converts exactly, integers
  included (`5 Xor 3` is 6 in both languages).
- **Out-parameters do not propagate.** VBScript passes ByRef *by default*, so a
  procedure that assigns one of its own parameters updates the caller's
  variable; Python parameters are always by value, so the caller keeps its old
  value. This applies whether or not `ByRef` was spelled — the keyword is
  almost never written in practice. Every procedure that WRITES a parameter
  (assigns it, or re-dimensions it with `ReDim`) is flagged per site — by the local filesystem scan, and by the converter's own
  per-file warnings on both paths — naming the parameters involved. Rewrite
  those helpers to return their value(s).
  A call that passes a variable, or an element of an array, to such a
  parameter (`Fill "v", res`, `Call Fill("v", res)`, `If GetVal(res) Then`,
  `Fill "v", arr(0)`) is where the value is lost: the filesystem conversion
  refuses the test at every strictness, and the filesystem analysis names
  each such call on its line in the same words
  (`language-byref-out-argument`, see [remediation.md](remediation.md)). That
  covers the action's own procedures, those of a function library the test
  links, a library's calls to its own procedures and its calls to a procedure
  of another library the same test links. A parameter a `For` or `For Each`
  loop uses as its counter is such a write too. A call whose argument
  VBScript passes as a copy converts: the argument in its own parentheses
  (`Fill "v", (res)`), the one argument of a statement call written in
  parentheses (`One(res)`), a constant, an expression, an object's property
  or an element of an object (`d("k")`), as cscript measures. The whole-ALM
  conversion names such a call of the action's own procedures as a converter
  blocker, refused at `strict`.
  Two cases are correctly *not* flagged because nothing is lost: an explicit
  `ByVal` parameter (VBScript does not propagate it either) and an element write
  into an array parameter (`arr(0) = x`, which propagates in both languages).
  That concerns the out-parameter warning only. The local filesystem analysis
  separately raises an error-severity finding on any literal `ByRef` or `ByVal`
  keyword, which turns the verdict to `no-go`; see
  [supported_versions.md](supported_versions.md).
- `MsgBox` / `InputBox` convert to non-blocking shims (print /
  default-return) so batch runs never hang on a dialog; tests designed
  around human acknowledgement change behavior by design.
- **Built-in functions follow the regional settings of the machine that runs
  the test**, as VBScript does: `CStr`, `CDbl`, `CLng`, `CInt`, `IsNumeric`,
  `Round`, `FormatNumber`, `FormatCurrency`, `FormatPercent`,
  `FormatDateTime`, `MonthName` and `WeekdayName` call the same Windows OLE
  functions VBScript calls. Date text (`CDate`, `DateValue`, `TimeValue`,
  `IsDate`, and `Year`, `Month`, `DateAdd`, `DateDiff`, `FormatDateTime` ...
  given text) is read by Windows' `VarDateFromStr`, as VBScript reads it:
  `12/01/2026 10:30 AM`, `Mar 5, 2024`, `5 March 2024`, `1 PM` are dates, a
  time alone lies on 30 December 1899, and text that is not a date is error
  13. `CDate` and the date functions read a number, Empty or a Boolean as its
  date serial, and numeric text that is not a date as the serial it reads as
  (`CDate("45356")` is 3/5/2024, `Year("2024")` is 1905). `DateValue` and
  `TimeValue` read their argument as text, as VBScript does
  (`DateValue(45356)` and `DateValue(Empty)` are error 13, `TimeValue(0.5)`
  reads "0.5"). `IsDate` is True for a date and for date text, an object by
  the text of its default value (a RegExp `Match`), and False for a number
  and for numeric text. `DatePart` and `DateDiff` follow `firstdayofweek` and
  `firstweekofyear` (0 reads the regional setting), and `DatePart("ww")`
  numbers the weeks of the year as VBScript does, the last days of December
  included. `Asc` and `Chr` use the Windows ANSI code
  page with Windows' best-fit mapping (`Asc(ChrW(256))` is 65).
- `CInt`, `CLng` and `CSng` give an Integer, a Long and a Single, as in
  VBScript: `Hex(CLng(-1))` is `FFFFFFFF` and `Hex(CInt(-32768))` is `8000`,
  `+`, `-` and `*` of two whole numbers have the wider subtype of the two and
  the next one up when the result does not fit it (a Byte sum past 255 is an
  Integer, an Integer sum past 32,767 a Long, a Long past 2,147,483,647 a
  Double: `Len("ab") + 2147483647` is a Double), `CByte` gives a Byte, `\` and
  `Mod` give the wider subtype of their operands (a Long where an operand is
  not a whole number), a Single keeps
  single precision and writes up to 7 significant digits
  (`CStr(CSng(1) / 3)` is `0.3333333`), compares with a Double at single
  precision (`CSng("19.99") = 19.99` is True, in `Select Case` too) and stays
  a Single through `Abs`, `Round`, `Fix` and `Int`, and `TypeName`/`VarType`
  read them. A Single combined with another Single, an Integer (`CInt`, a
  whole number from -32768 to 32767), a Byte or a Boolean is a Single; combined
  with a Long (`CLng`, or a whole number outside that range), a Double or
  numeric text it is a Double, as in VBScript (`CSng(1.1) + CLng(123456789)`
  is `123456790.1`). The whole numbers the intrinsics return have the
  subtype VBScript gives them: `Len`, `LenB`, `InStr`, `InStrRev`, `UBound`,
  `LBound` and `DateDiff` a Long; `Asc`, `AscW`, `Year`, `Month`, `Day`, `Hour`,
  `Minute`, `Second`, `Weekday`, `DatePart`, `StrComp` and `Sgn` an Integer;
  `Int`, `Fix` and `Round` of a Double or of text a Double that holds a whole
  number (`TypeName(Int(2.5))` is `Double`; `Abs`, `Int`, `Fix` and `Round` of
  a Currency are a Currency). So `CSng(1.5) + Len("ab")` and
  `CSng(1.1) + Int(2.5)` are Doubles, and `CSng(1.1) + Asc("a")` a Single. A
  whole number a COM object returns (a `Count`, a property) carries no
  subtype in Python: beside a Single, and to `TypeName`, it is an Integer when
  it fits one, and
  where VBScript has a Long a Single combined with it can differ in its last
  digits. `CCur` gives a Currency of four decimals (`TypeName`
  `Currency`, error 6 at 922,337,203,685,477.5807, which as a Double is already
  past the range, so `CCur(922337203685477.5)` is the largest): `+` and `-`
  with any number give a Currency, `*` with a whole number from -2,147,483,647
  to 2,147,483,647 or another Currency does, and `*` with a Single, a Double,
  text or a whole number past the Long range, `/` and `^` give a Double. A
  Currency is held as a whole number of ten-thousandths, so a sum, a
  difference and a product keep every decimal however many digits they have
  (`CCur(12345678901234.5) + CCur(0.1234)` is `12345678901234.6234`, and
  `CCur(922337203685477.5) + CCur(0.0807)` the largest Currency), a product
  is rounded half to even, and a Double added to a Currency is rounded to four
  decimals first; `Abs`, `Int`, `Fix` and `Round` of a Currency keep every
  decimal (`Round(CCur(12345678901234.5) + CCur(0.1234), 2)` is
  `12345678901234.62`, half to even).
  `CCur(5) * -2147483648` is a Double, as in VBScript, where the literal
  2147483648 is a Double; `CCur(5) * CLng(-2147483648)` is a Currency.
  `Rnd` and `Timer` return a Single, written with up to 7 significant digits
  (`TypeName(Rnd)` is `Single`), and a Single is an index and a count, rounded
  half to even (`Array(1, 2, 3)(Int(Rnd * 3))`).
  `^` always gives a Double, as in VBScript: past the Double range
  it is error 6 (Overflow).
  A whole number with no subtype of its own (a literal, or a number computed
  from literals alone) is read by `TypeName`, `VarType` and a Single beside it
  as VBScript reads a literal of that size: an Integer up to 32,767, a Long
  up to 2,147,483,647, a Double past that. It is held as Python holds it:
  between -32767 and -1 `Hex` and `Oct` write it in 16 bits, as
  for a VBScript Integer, where VBScript writes 32 when a literal beyond the
  Integer range made it a Long (`Hex(-40000 + 39999)` is `FFFFFFFF` in
  VBScript, `FFFF` in the converted test). Where the subtype still differs
  (cscript's result in brackets): `And`, `Or` and `Xor` of two Bytes are an
  Integer (`TypeName(CByte(5) And CByte(6))` is `Byte`), a Byte plus Empty is
  an Integer (`CByte(5) + Empty` is `Byte`), and the literal `-32768` is an
  Integer (`TypeName(-32768)` is `Long`, and `CSng(1.5) + -32768` is a
  Double).
- A function a linked library defines under a built-in's name (a logging
  `Log`, an `Escape`) is called in place of the built-in, as in VBScript, for
  these built-ins: `Log`, `Exp`, `Sin`, `Cos`, `Tan`, `Atn`,
  `RGB`, `Escape`, `Unescape`, `ChrW`, `AscW`, `AscB`, `LenB`, `InStrB`,
  `DateValue`, `TimeValue`, `GetRef`, `GetLocale`, `ScriptEngine*`. For the
  others (`Trim`, `Left`, `Replace`, …) the converted test calls the
  built-in; rename such a library function before converting.

### VBScript values in a converted test

UFT hands VBScript a string for a DataTable cell, a `GetROProperty` result, an
Environment value and a line read from a file. A converted test applies
VBScript's rules to such values, measured against `cscript.exe`:

- **Comparisons** (`=`, `<>`, `<`, `>`, `<=`, `>=` in `If`, `ElseIf`,
  `Do While`, `Loop Until`, `While`, `Select Case`, an assignment or an
  argument) go through `vb_rel`: `DataTable("Qty", dtGlobalSheet) = 7` is true
  for the cell "7", Empty equals `""` and `0`, and True equals -1. Where both
  operands have a type that is certain from the source (number literals, For
  counters, `*`, `/`, `\`, `Mod` and `^`, `Len`/`InStr`/`UBound`...; string
  literals, `&`, `LCase`/`Trim`/`Mid`...), the converted test keeps Python's
  operator, which gives the same answer. Text that is not a number compared
  with a number literal (a blank cell in `If DataTable("Qty") = 5`) is error
  13, "Type mismatch", under every operator, as in VBScript.
- **Numeric text** is read the way `IsNumeric` and `CDbl` read it, under the
  regional settings, by every operator that reads text as a number (`+`, `-`,
  `*`, `/`, a comparison with a number, `Not`/`And`/`Or`, `Mod`, `\`, `Int`):
  `"1,234"`, `"$5"`, `"(5)"` and `"&H10"` are numbers, so
  `If IsNumeric(s) Then total = total + s` adds what `IsNumeric` accepted.
- **`+` and `-`** go through `vb_add` / `vb_sub` on the same rule: `"5" + 1` is
  6, two strings joined by `+` concatenate, Empty counts as 0 (or `""` beside a
  string), True as -1, a date plus a number is a later date and a number minus
  a date is a date. A long chain of `+` and `-` (24 operands or more) is one
  `vb_add_chain` call that folds from the left the same way. A variable that
  adds to itself (`total = total + v`) starts as Empty, as in VBScript, so it
  sums numbers and joins text (over `"42"` and `"8"` it is `"428"`).
- **`Not`/`And`/`Or`/`Xor`** read the text `"True"` and `"False"` (any case) as
  Booleans and numeric text as its number; any other text, `" False "` with its
  spaces included, is error 13, "Type mismatch", as in VBScript.
- **Array subscripts** go through `vb_index`: `a("1")` is `a(1)`, `a(1.6)` is
  `a(2)`, and a negative subscript is error 9, "Subscript out of range". A For
  counter stays a plain subscript only while it can only be a whole number
  from 0 up (a literal start of 0 or more and no `Step`, or a positive whole
  `Step`); a counter counting down or by a fraction goes through `vb_index`
  too. A plain assignment of a variable or of one of its elements (`b = a`,
  `b = a(0)`) copies an array, nested arrays included; `Set` never copies.
- **A number in text** (joined with `&`, read by `Len`, `Left`, `Replace`,
  `Join`, `StrComp` or another string function, written by `Print` or `MsgBox`)
  is written as `CStr` writes it: a whole Double without a decimal point
  (`Len(2 ^ 3)` is 1, `"x=" & 10 / 2` is `x=5`), and `1E+16` and `0.00001` in
  VBScript's forms. `String` reads a number as a character code
  (`String(3, 64)` is `@@@`). A length, count or start that `Left`, `Right`,
  `Mid`, `Space`, `String` and `InStr` read is Empty as 0 and a fraction
  rounded half to even; a negative count, or a start before 1, is error 5.
  `String(2, Empty)` is two `Chr(0)` characters and `String(2, "")` is error 5.
  `InStr(4, "abc", "")` is 0: an empty search text from a start beyond the end
  of the text is not found.
- **COM objects** read as their default property in a string or a comparison:
  a RegExp `Match` as its value, an FSO `Folder` or `File` as its path.
- **Err.Number, Err.Source and Err.Description** are VBScript's: 11 "Division
  by zero", 13 "Type mismatch", 9 "Subscript out of range", 424 "Object
  required", 438 for a member the object does not have, and a FileSystemObject,
  Dictionary or RegExp error its own number (76 "Path not found", 457 for a
  duplicate key), each with the Source "Microsoft VBScript runtime error". The
  texts come from Windows' own VBScript library, so they read in the language
  VBScript reports in on the machine that runs the test. `Err.Raise` with a
  VBScript error number and no source or description fills them in the same
  way (`Err.Raise 11` reads "Division by zero").
- **Dates** from `Date`, `Time`, `Now`, `DateAdd`, `DateSerial`, `TimeSerial`,
  `CDate`, `DateValue` and `TimeValue` render with the regional settings of
  the Windows user who runs the test, as VBScript renders them (on an English
  (United States) machine `3/6/2024`, `2:05:00 PM`, `3/6/2024 2:05:00 PM`);
  `CStr` of a date gives the same text. They compare by date, and `+`/`-`
  with a number moves them by days. A date is its day number in `Mod`, `\`,
  `CDbl`, `CLng` and `CInt`, and `Int` and `Fix` of a date, a date from an
  object (Excel, a database) included, give the date at the start of its day,
  which compares with a number by its day number (`Int(d) > 45000`). Numeric
  text outside the dates VBScript holds (1 January 100 to 31 December 9999)
  is error 13 in `CDate` and the date functions, as in VBScript.

Approximate still: an error VBScript has no number for (a Python error other
than the ones above) reports 5, its own message, and the Python error type as
`Err.Source`. So does an error of UFT's own runtime or of a function library
whose type is its own kind of Python error: it keeps its message rather than
taking VBScript's text. An array passed `ByVal` would reach the procedure
without a copy, but the analysis refuses every literal `ByVal`
(`language-byref-byval`).

### Fixed in 1.3.4: text in an object description could change during conversion

**Versions 1.3.3 and earlier converted some steps wrongly and reported them as
clean.** Both conversion paths were affected. The converted step was valid
Python, raised no blocker and no warning, and left the go/no-go verdict
untouched, so nothing in the reports pointed at it. This release converts
these steps correctly.

**Which steps.** A step that calls a method *without* parentheses around its
arguments, where the object part of the step (everything before the method
name) holds a quoted string containing a backslash or a doubled quote (`""`),
or joins values with `&` outside the quotes:

```vbscript
Browser("Main").Page("Main").WebEdit("name:=\bUser\b").Set "admin"
Window("regexpwndtitle:=C:\\Reports\\.*").Activate 1
Browser("Main").Page("Main").WebEdit("name:=Say ""hi""").Set "x"
Browser("Main").Page("Main").WebEdit("name:=" & strField).Set "x"
```

The arguments (`"admin"`, `"x"`) were converted correctly. The object part was
copied into the Python as written, and Python reads quoted text by its own
rules:

- **A backslash started an escape.** `\b`, `\n`, `\t`, `\r`, `\f`, `\v`, `\a`,
  and `\0` to `\7` (an octal character code, so a folder name such as `\2024`
  changed too) turned into control characters. A doubled backslash (`\\`), the
  usual way to match a real backslash in a regular expression or to write a
  `\\server` share, became a single one. `\x`, `\u`, `\U` and `\N` followed by
  a valid code (`\x41`) became the character that code names. Each of these
  changed the description without any error. `\d`, `\s`, `\w` and `\.`
  happened to come through unchanged. `\x`, `\u`, `\U` or `\N` without a valid
  code produced Python that does not compile, and those tests were refused
  rather than converted.
- **A doubled quote was dropped:** `Say ""hi""` became `Say hi`.
- **`&` became a different operator.** Where either side was text, the step
  failed with an error when it ran. Where both sides were whole numbers
  (`oItems(i & j)`), the step silently used a different value.

An `&` *inside* a quoted string (`"text:=Terms & Conditions"`) was not
affected.

The same happened to the object part of a property assignment that holds no
`:=` (`Browser("Main").WebEdit("Path\new").Object.value = "x"`, with or
without `Set` in front; with `:=` the step was refused, see below), and to
such a step inside a `With` block
(`.WebEdit("name:=\bUser\b").Set "x"`), on an `OptionalStep` line, after
`Then` or `Else` on a one-line `If`, or after a `:` separator. These were
always converted correctly: calls with parentheses (`.Set("admin")`), steps
with no arguments (`.Click`), and the object in `Set x = …`, `x = …`, `If`,
`Do`, `Loop` and `While` conditions, `Select Case`, `For Each` and `With`
lines.

**What it did at run time.** The step looked for an object description you did
not write. Usually that fails the step with an object-not-found error. Under
`On Error Resume Next`, or where the changed regular expression still matches
an object, the step can instead be skipped, or act on another object, without
failing the test.

Three related shapes failed loudly in earlier versions, rather than converting
wrongly without notice, and now convert:

- an object part that indexes a VBScript array (`arrEdits(0).Set "x"`) was
  written as a call and failed at run time with a TypeError;
- a property assignment whose object part contains `:=`
  (`Browser("title:=Home").WebEdit("name:=q").Object.value = "x"`) was
  refused with *"converted output is not valid Python"*;
- an `OptionalStep` line with a doubled quote in its arguments was refused
  because the step *"would be LOST at run time"*.

**Find the tests an earlier version converted.** Search the VBScript the
conversion started from. On the ALM path that is the run folder's first-sight
copies, `out\<run id>\alm_aom_work\alm_rollback\test_<id>_source`, and the
`.qfl` libraries in `alm_aom_work\test_<id>_libraries`. On the filesystem
path it is the source tree after Convert Mode `new` (which leaves it
untouched); after an `in-place` conversion it is the `<name>.bak` folder
Phoenix set aside beside each converted test, or version control. Run this
from the folder that holds them:

```powershell
Get-ChildItem -Recurse -Include Script.mts,*.qfl,*.vbs |
  Select-String -Pattern '(^|:|\bThen\s|\bElse\s)\s*((Call|Set)\s+)?\.?\w[\w.]*\(.*(\\|""|&).*\)(\.\w+)+(\s+[^\s=]|\s*=)'
```

Every affected step written on one line matches. Review each hit: an empty
string (`""`) or an `&` inside quotes in the object part, or a backslash or
`&` in the arguments of a line that has further parentheses, also matches and
is harmless. The array shape above does not match; it failed loudly when the
test ran.

If you no longer have the VBScript, search the converted scripts instead (the
`Script.pts` of each action, and the converted `.pfl` libraries). Phoenix
writes a backslash as `\\`, a quote inside a string as `\"`, and joins text
with `VBConcat(…)`, so a damaged single backslash, doubled quote or `&` stands
out:

```powershell
Get-ChildItem -Recurse -Include Script.pts,*.pfl |
  Select-String -Pattern '^\s*[^#\s]' |
  Where-Object {
    $line = $_.Line -replace '"(\\[rnt])+"', '""' -replace 'pair\[0\] & pair\[1\]', ''
    $line -match '(?<!\\)\\[^\\"u]|"""|\w""|""\w|"\s*&|&\s*"' -or
      ($line -replace '"(\\.|[^"\\])*"', '""') -match '[\w)\]]\s+&\s+[\w(]'
  }
```

**This search cannot find every affected step.** A damaged doubled backslash
(`\\` in the VBScript, which Python read as one) and a damaged `\u` code look
exactly like a correct conversion. A doubled quote in the middle of the text
with a space or punctuation on both sides (`"text:=Click "" here"`), an `&`
written without spaces between two names (`a&b`) and the array shape above
are not matched either. If your object descriptions use `\\` (a regular
expression that matches a real backslash, such as `C:\\Reports\\.*`, or a
`\\server` share), a doubled quote or `&` that way, find those tests from
the VBScript or the rollback copies, or review every converted object
description that holds `\\` or a `""` that is not an empty string.

For an ALM project, a GUI Analysis or `convert --alm --dry-run` of the
converted project downloads each test's current scripts into
`out\<run id>\alm_aom_work\test_<id>_source`; run the search there. Run that
analysis under a new **Analysis Run ID** (on the command line, a new
`--run-id`), or first do the search in § *Shared object repositories on
caller tests (fixed in 1.3.4)* below: an analysis in the run folder you
converted in rewrites that folder's `alm_aom_results.json` and can delete its
`migration_log.txt`, the record that search reads. An action that was already
Python before you converted can match too: review it as your own code.

**What to do.** For each affected test, convert it again from its
pre-conversion copy with this release, or correct the object part by hand in
the converted script.

- **ALM path.** Restore the test (`uft-migrate restore`,
  [alm_safety.md](alm_safety.md) § *Rolling back*), then run the conversion
  under a **new** run id: an earlier run id skips every test that run already
  converted ([playbook.md](playbook.md) § *3. Rule hardening* describes the
  same sequence).
- **Filesystem path, Convert Mode `new`.** Convert again into a new Output
  Root, or into the same one with Overwrite Policy `backup` or `overwrite`.
  The default, `fail`, refuses every test whose output already exists.
- **Filesystem path, Convert Mode `in-place`.** Move the converted `<name>`
  aside and rename `<name>.bak` back to `<name>` (or restore the test from
  version control) before converting again. Converting the already-converted
  `<name>` keeps its Python as it stands, so the damage stays.
- **By hand.** Write the description as the VBScript meant it: double each
  backslash (`"name:=\\bUser\\b"`, `"regexpwndtitle:=C:\\\\Reports\\\\.*"`)
  and write a quote inside the string as `\"` (`"name:=Say \"hi\""`). For a
  damaged `&`, prefer converting again. If you edit it, use `VBConcat`
  (`WebEdit(VBConcat("name:=", strField))`) only in a script that already
  calls `VBConcat` elsewhere: Phoenix installs that helper only where the
  conversion needed it, and anywhere else the step stops with a NameError.
  Otherwise write `"name:=" + str(strField)`, which gives `None` instead of an
  empty string when the variable is Empty.

## Test-level artifacts not carried

A converted test is **rebuilt** through the AOM, not copied. Only what Phoenix
explicitly re-applies survives; **everything else in the source test comes out
at UFT's defaults.** That is the rule to plan against, and it is the safer way
round from a list of known gaps, because the gaps below are the cases we have
measured and can advise on — they are examples, not an exhaustive inventory.

What is re-applied in **both** conversion paths:

- the action map and action names, and cross-test shareable-action references
  (rebuilt natively via `AddExistingAction`)
- per-action object repositories (copied, and content-hash verified)
- the root `Default.xls` / `.xlsx` DataTable workbook
- action-level and test-level parameter definitions
- the linked function libraries
- the per-action shared-repository (`.tsr`) associations; 1.3.3 and earlier
  could drop them on an ALM test that calls another test's actions and,
  without a note, on any ALM test whose repositories UFT could not read (fixed
  in 1.3.4, see below)
- six `Settings.Run` fields: iteration mode, start and end iteration, on-error
  behavior, object sync timeout, disable smart identification
- the associated add-in set

Those last three are read from the source test through UFT before the
converted test is built, because a test built without them runs differently:
a single-iteration source test comes out running every DataTable row, a shared
object repository is not associated, and the test is saved with whatever
add-ins the UFT session has loaded, which changes which class claims a window
(see the add-in note below). When UFT cannot read them, the two paths differ:

- **Local filesystem conversion** refuses the test (`aom-build-failed`) when
  UFT cannot read its add-in set, its shared-repository associations or any
  one of the six run settings.
- **ALM project conversion** refuses the test (`aom-build-failed`) when UFT
  cannot open it or read its `Settings.Run`, when UFT cannot read its add-in
  set, and when UFT cannot read its shared-repository associations while the
  test's files name a shared repository, or cannot be read to rule one out (an
  action's `Resource.mtr` in the download that cannot be read). It also
  refuses the test when UFT does not answer one of the six run settings: a
  converted test that kept UFT's default for it would run, for the iteration
  mode, every DataTable row where the source ran one. The rule is the local
  filesystem conversion's. The test's conversion notes name the run settings
  that were carried (`carrying source run settings: ...`).

Both paths also refuse a test in the build when UFT cannot open a shared
repository the test associates. On a **local filesystem conversion** that is a
repository file that is not there (an absolute path to a file that does not
exist, or a relative path that neither the source test's folder nor a folder
of UFT's search list holds) and every ALM path (`[QC-RESOURCE]`,
`[QualityCenter]`), because a filesystem conversion has no ALM connection: UFT
answers "Unable to access the specified repository" and the test is refused
(`aom-build-failed`). The analysis reads the same associations from UFT in
the session it already uses for the function libraries, applies the
conversion's own resolution to each, and reports the test as
`conversion-refused` in the conversion's words, as it does for the run
settings and add-ins UFT cannot read. Correct the association in UFT (Resources
> Associated Repositories), save the test and run the analysis again; an ALM
repository is carried by converting from ALM. A repository that one action
associates twice (two spellings of the same file) is associated once.

On a local filesystem conversion, a relative repository path that leads, from
the source test's folder, to an existing file is replaced by that file's full
path, so the converted test, saved in another folder, still finds it; any
other path is kept as written.

**Fixed in 1.6.0:** a local filesystem conversion with 1.5.x and earlier
carried none of those three. A test converted from a folder with those
versions runs with the AOM's default run settings, without its shared
repositories and with the add-ins the UFT session had loaded. Set them on the
converted test in UFT as the source has them, or convert the source again with
this version.

What **only a local filesystem conversion** re-applies:

- the files a test uses from its own folder, through
  `Environment("TestDir") & "\<file>"` (or `+`), or a variable that holds
  `Environment("TestDir")`, in any call and with any extension
  (`DataTable.Import`, `fso.FileExists`, `GetFile`, `CopyFile`, `OpenTextFile`,
  `SystemUtil.Run`, ...), a relative path from the script's own folder in a
  call that reads a file, or an absolute path into the test folder. A
  variable given `Environment("TestDir")` at script level is followed into
  the Functions and Subs that use it (unless the procedure declares that name
  itself), through every value the script gives it, a Function or Sub that
  assigns it without declaring it included (and read after such a call where
  only that procedure gives it a value); so is a parameter of the test's own
  Function or Sub that every call passes `Environment("TestDir")` (or a path
  on it) for, what the test's own Function returns for it
  (`Pth(Environment("TestDir"))`, or a Function without parameters named
  alone), and a variable that builds on its own value (`p = p & "\Data"`).
  The analysis reads its references through the same variables. Already-Python
  actions are read too (`Environment("TestDir")`, or
  a name given it, joined to text with `+`, `os.path.join` or `join` as the
  script imports it, a `pathlib` path or an f-string, through `str()`,
  `os.path.normpath` and `os.path.abspath`; a module name a function uses,
  whichever line gives it its value, a function that declares it `global`
  included; a parameter every call of the function passes it for, by position
  or by keyword, or its default; what a function of the action returns for
  it). The analysis lists them as
  `test-folder-file-carry-over`; see [usage.md](usage.md), *Filesystem
  workflows*. A `TestDir` or absolute path keeps its place in the converted
  test; a path the script resolves from its own action folder goes to the
  folder the rebuild gives that action. A file every use of which writes it
  (`DataTable.Export`, `SaveAs`, `CreateTextFile`, a copy's target) is not
  copied; a file the test reads and writes back is. Neither is a file named
  `Script.mts`, at any depth.
- A test-folder path built at run time that the test **reads**
  (`DataTable.ImportSheet Environment("TestDir") & "\Data\" & sName`) names no
  file the analysis can check: the conversion copies every file in the folder
  its literal part names (`Data`, or the whole test folder; UFT's run-result
  folders `Res1`, `Res2`, ... and tests inside it excepted), and the analysis
  reports it as the review item `test-folder-path-computed`. The copy grows
  with that folder. A path built at run time that is only logged, written or
  created is neither a review item nor copied. A variable that may hold
  `Environment("TestDir")` and that the analysis cannot give one value where
  it is read (a script-level variable given two values and used in a
  Function, one a Sub gives another value, a parameter two calls pass two
  folders for, `"{}\\x.xls".format(base)` in an already-Python action) is the
  same review item, with the whole test folder copied; so is
  `Environment("TestDir")` handed to a procedure through a `GetRef` reference,
  or in an already-Python action to a method, a
  lambda, or a function called through another name or handed on as a value
  (to another function, in a list or a dictionary). Each value a path's
  variable, parameter or function may be given anywhere in the script is
  judged on its own, whichever branch or turn of a loop gives it: an
  assignment in a one-line `If` or its `Else`, in a branch, a `Select` or a
  loop (later in the loop than the read too), every argument a call passes,
  every value the test's own Function or `def` returns, every path a method
  or a lambda is handed. One that leads out of the test folder is a read out
  of it (below); one inside it is copied too. A read of a variable that may
  hold more than 64 paths copies the whole test folder instead (the same
  review item), and each of those paths that leads out of the folder is still
  a read out of it. Only a value the script gives the variable again before
  the read, whatever the conditions, is left out: an assignment, an `If` with
  an `Else` or a `Select Case` with a `Case Else` (a one-line `If ... Else`
  too) whose every branch assigns it, a procedure that does either, called
  first, an assignment earlier in the same turn of a loop, and in an
  already-Python action an `if` with an `else` whose every branch assigns it,
  or a `with` or `try` body that assigns it where no error can skip the
  assignment and go on after the statement: the assignment comes first and
  its value is a path of literals, names and `Environment("TestDir")` (any
  other Environment variable may not be defined, and reading it then raises:
  `try: p = Environment("SharedRoot")` over an `except` that goes on keeps the
  earlier value); or the `try`
  has no `except`, or every `except` assigns it too or ends in `raise` or
  `return`; or the `with` enters only `open(...)`. A `try` whose `except`
  goes on, `contextlib.suppress` and a context manager the script defines may
  skip it, and the earlier value still reaches the read. Under `On Error
  Resume Next` an assignment whose value may raise (an object's member, a
  call other than a string function) is skipped when it does, so a climbing
  value (below) given to a variable that such an assignment also gives a
  value is not judged through that variable. So a test that gives a variable
  a path out of its folder that it never reads through that variable (a
  branch that does
  not run, a value replaced in only some branches or on a later turn of a
  loop) is refused all the same: give that path to a variable of its own, or
  convert in place.
  `Environment("TestDir")` handed to a
  procedure of a function library, or to a function the action reaches by
  its name as text (`getattr`, `globals()`, `Execute`, `Eval`), is not
  followed: nothing is copied for it.
- A test that **reads** a file (`DataTable.Import`, `OpenTextFile`, `GetFile`,
  a copy's source, ...) through `Environment("TestDir")` or a relative path
  that **leads out of the test folder** is refused in Convert Mode new, unless
  another test the same conversion converts writes that file there (its
  DataTable workbook or a file it carries); when that test is not converted,
  the reading test is refused too, and the refusal names it. Convert in place,
  or read the file by an absolute path. A path out of the folder that is only
  checked for (`FileExists`, `FolderExists`), logged, written, created or a
  copy's target does not refuse the test: beside the converted test the check
  finds what is there. Nor does a file `GetFile` returns that the script only
  deletes, moves or sets the attributes of, when an existence check of the
  same path lets that run only where the file is there: the check in the
  condition of the `If` around it (`If fso.FileExists(p) Then
  fso.GetFile(p).Delete`, also with `And`), an earlier `If` that leaves the
  procedure, loop, action or test where the file is not there (`If Not
  fso.FileExists(p) Then Exit Sub`), or the check kept in a variable that the
  `If` around it reads the same way and that nothing gives another value in
  between. A check after it, in another branch, negated (`If Not
  fso.FileExists(p) Then`, `= False`), in an `Or`, or an `If` that leaves
  where the file IS there guards nothing: `GetFile` fails where the file is
  not, and the test is refused. A variable that may hold several paths
  refuses the test when any one of them leads out of the folder.
- A value that **climbs out of a folder** is followed to every place the
  script uses it: a literal with a parent step next to a separator
  (`"\..\Shared"`, `"..\Data"`, `".."` joined to a path, BuildPath's
  `".."`), a parent step the script builds (`Chr(46) & Chr(46)`,
  `String(2, ".")`; in Python `chr(46) * 2`, `'.' + '.'`, a bare `'..'` in a
  list, a tuple, a generator or a comprehension), or a parent-folder
  operation on a value built on `Environment("TestDir")`
  (`fso.GetParentFolderName`, `Left`, `Mid(x, 1, ...)`, `Replace`, `Split`,
  `Join`, `ReDim Preserve`, a folder or file object's `ParentFolder`; in an
  already-Python action `os.path.dirname`, `.parent`, `os.pardir`, a slice,
  `.replace`, `.rsplit`). A parent step applied to a value that is the same
  where the converted test runs does not climb: a `Parameter`, a `DataTable`
  value, an `Environment` value other than `TestDir`, a special folder
  (`GetSpecialFolder`), an environment string (`ExpandEnvironmentStrings`,
  `os.environ`, `tempfile.gettempdir()`), an absolute path, a variable only
  ever given one of these, and `__file__` of a Python function library the
  converted test links where it is. `Left(Environment("TestDir"), 3)` (the
  drive, or the first characters of the test folder's path) climbs only when
  the converted test is written where those characters differ (another
  drive). Where it is only shown, logged, compared or
  measured (`Reporter.ReportEvent`, `MsgBox`, `InStr`, `Len`), or where a
  call out of the script (a test object's method, `Navigate`, `RunAction`'s
  values) is handed a value that is not built on `Environment("TestDir")`
  (the same text in the converted test), nothing changes; where a file call
  is handed it, the path is judged as above. Anywhere the analysis cannot
  follow it (an array element or a collection, an object, a call through
  `GetRef` or a parameter, a member of the script's own class, a call out of
  the script handed a path built on the test folder, `Execute`; in Python a
  tuple, a list, a dictionary, an attribute, `+=`, a lambda,
  `functools.partial`, `map`, `nonlocal`), or into a file call after a call
  that returns the path changed (a parent-folder operation, `Replace`,
  `Trim`, `LCase`, `.format()`: the analysis does not work out its result),
  the test is refused in Convert Mode new at the line of that value, as a
  read the analysis cannot judge (`builds a path that climbs out of a folder
  ...`). A function library
  a test links is read the same way, and a climbing value of it that reaches
  a file call refuses each test that links it (the analysis says so where it
  could ask UFT One which tests link the library). An absolute path, a URL
  with a scheme, `"Loading..."` or `"1.2..3"` does not climb. Converted in
  place, none of this refuses the test.
- The conversion converts a test that reads a file in another test's folder
  after that test, unless one of the two calls the other's actions (directly
  or through other tests) or they read each other's files: then the order of
  the calls stands, and the reading test is judged once the other test has
  had its turn. If that test is not converted, the reading test is refused in
  the same words, although its converted test was already written, and so is
  every test that calls its actions (directly or through other tests), in the
  words a caller of a test that is not converted gets. A resumed run judges a
  test it carries forward again, so it refuses the same tests.
- In place, a file a test reads in ANOTHER test's folder that the same
  conversion rebuilds in place is copied into that test's rebuild at the same
  place (and listed as a planned carry-over of that test); a file the rebuild
  cannot keep there (one UFT writes, such as `default.usp`) refuses the reading
  test. ALM conversion copies a test's own files into the test it uploads; the
  ALM analysis does not list them.

The counts in brackets below are how often each gap was hit in the reference
validation (116 tests, 239 actions). They are evidence that the gap is real, not
a statement of how often it will affect you.

- **UFT Environment variables are not carried.** Neither internal user-defined
  variables nor the association to an external environment XML file. Nothing in
  the rebuild reads or writes them, so a converted test starts with an empty
  Environment and every `Environment("name")` read returns nothing. Local
  filesystem analysis flags `Environment(...)`, `Environment.Value` and
  `Environment.LoadFromFile` usage; ALM project analysis does not. Search for
  them before you convert — for scripts on disk, for example
  `Get-ChildItem -Recurse -Include Script.mts,*.qfl,*.vbs | Select-String
  -Pattern 'Environment\s*(\(|\.Value|\.LoadFromFile)'`; for ALM tests, search
  the test and library scripts in UFT or ALM — then re-create the variables on
  the converted test or move them into the DataTable.
- **An externally linked Data Table is not carried.** Only a `Default.xls` /
  `.xlsx` sitting at the test root is copied. A test pointed at a Data Table
  elsewhere (*Settings → Resources → Data Table*) comes out on the rebuilt
  test's own workbook, silently losing its data source.
- **Run-logic and configuration profiles (`default.usp`, `default.cfg`) are not
  carried.** They are generated by the AOM for the rebuilt flow. The run *order*
  survives because Action0's script is re-emitted with its `RunAction` calls,
  and the six `Settings.Run` fields above are re-applied (on ALM project
  conversion, those UFT answered; see above) — but anything else those
  profiles held (additional Vuser profiles, per-action
  run-logic customization) is not. Every test in the reference test set shared
  one identical `default.usp`, so that validation could not have detected this
  and did not.
- **Action descriptions are not carried.** Each rebuilt action is authored with
  an empty description.
- **Recovery scenarios are not carried.** *[6 of 116]* UFT 26.1 does **not**
  support recovery scenarios for Python tests at all, so there is nothing to
  carry them into. UFT 26.3 supports them, but only as Python recovery
  scenarios (`.prs`), a different file format from the VBScript `.qrs` the
  source references, and Phoenix does not convert `.qrs` to `.prs`. On 26.1 the
  gap cannot be closed; on 26.3, re-author the scenarios as `.prs` and
  associate them with the converted tests by hand (not tested by Phoenix).
  **Any test relying on a recovery scenario to survive an unexpected dialog,
  crash or session state will behave differently after conversion**: the
  recovery never fires. Identify these before you convert — neither analysis
  path is a reliable detector. ALM project analysis records a test's linked
  recovery scenarios only as a per-asset note (`Linked ALM Test Resources: …
  Recovery scenario`) in `alm_analysis_results.json`; it raises no finding, does
  not show in the HTML reports and does not affect the verdict. The local
  filesystem scan counts the `.qrs` files it finds under the source roots, but
  warns only when a single script line both names a `.qrs` file and contains
  the word *recovery*, and a scenario associated in Test Settings is never
  named in script text. Check *File → Settings → Recovery* in UFT, or the
  test's Test Resources in ALM, and either re-author the scenarios in 26.3 or
  handle the condition in the script.
- **Analog recording tracks (`AnalogTrackList.dat`) are not carried.**
  *[2 of 116, both inert]* Analog replay records literal mouse paths and
  keystroke timing; it has no Python equivalent. **A test that genuinely calls
  `RunAnalog` still converts, with no blocker and no finding that names it, but
  the analog track it replays is not carried, so those steps cannot replay.**
  Re-author them as ordinary object steps. In the reference test set both affected
  tests carried the file without ever invoking analog replay, so nothing was
  lost there — do not read that as the general case. Search your tests for
  `RunAnalog` before converting.
- **Debug watch expressions (`Watches.xml`) are not carried.** *[12 of 116]*
  IDE-only debugging aids saved with the test; they have no effect on
  execution. Re-add them in UFT if you want them. No action required.
- **Record-and-Run / launcher settings are not round-tripped.** *[all tests]*
  The test's Record and Run Settings — which browser or application UFT
  launches — are left at the converted test's defaults rather than copied.
  This is deliberate: the AOM exposes a writable `Browser` on the Web launcher
  but no consistent `Active` flag across launcher types, so copying the
  source's values can make UFT launch the *wrong* application. **A test that
  depends on Record and Run Settings to start its AUT will not start it after
  conversion.** Set Record and Run Settings on the converted test, or drive
  launch from the script with `SystemUtil.Run` — which is what the reference
  test set does throughout.

### Shared object repositories on caller tests (fixed in 1.3.4)

**Fixed in 1.3.4.** Versions 1.3.3 and earlier could drop the shared object
repository (`.tsr`) of a test that both calls another test's reusable actions
and associates a shared repository itself. This concerns ALM project
conversion; a local filesystem conversion with those versions carried no shared
repository association at all (fixed in 1.6.0, see the list above). The
converted test uploaded and verified clean, then failed at run time with
`Cannot find the "<object>" object's parent`, because no object that resolves
through the repository could be found. Those versions reported the loss only
as a note on the test: `[warning] shared object repository NOT carried into the
rebuilt test: <repository>`. A test that calls no other test, or associates no
shared repository, was not affected.

The cause: once the rebuild adds a call to another test's action, UFT's
automation interface no longer reports the test's own actions reliably, and the
step that associates the repositories looked each action up there and found
none. Phoenix now associates each repository on the action as it builds it.
It then checks the saved test against what UFT reports for each of the source
test's actions. A test that would still come out without one of those is
refused rather than uploaded: it ends `aom-build-failed` with *shared object
repository NOT carried into the rebuilt test: <repository>. The source
associates it, … refusing to upload the test without it*, and like any failed
test it stops the conversion before anything of that test is uploaded.

A repository named only in the test's files is reported as a warning on that
test, not refused: *[warning] the source test's files associate shared object
repository <repository>, which UFT reports for none of its actions …*. ALM
keeps the files of an action that was deleted from a test or replaced, and they
still name the repository that action used, so a name only the files carry may
belong to no action of the test. If one of the test's actions does use it,
associate it again in UFT. Only an action's repository associations count: a
repository an action's description mentions is not one.

A related case is refused too. To carry a test's shared
repositories, the conversion first asks UFT which ones each action uses. When
UFT fails that read with one of its known transient faults (a license or COM
hiccup), Phoenix tries it up to twice more, noting each retry as
`object-repository harvest hit a transient UFT/COM fault (attempt n/3),
retrying: …`. If the read still fails, Phoenix reads the downloaded source
test's action files itself. A test that names a `.tsr` there, or whose files
cannot be read, fails with `aom-build-failed` (*the source test shared object
repositories could not be harvested (…); refusing to rebuild without them
because the source associates <repository>…*). Earlier versions converted it
without its repository, and it failed only at run time. A test that names none
converts as before, with a note that its shared repositories could not be
harvested. An action whose repositories UFT cannot read now fails that read in
the same way; earlier versions left that action out of UFT's answer without a
word.

**If you converted with 1.3.3 or earlier,** check every test that both calls
another test's actions and uses a shared object repository. Search the run
folder for `shared object repository not carried`, ignoring case: each test it
names most likely lost its repository. Before you re-associate one, open it in
UFT (*Resources → Associate Repositories*) to confirm the repository is
missing: those versions also named a test that associates its repository by
file name alone, even when it kept it. Search `migration_log.txt` (for example
`Select-String -Path migration_log.txt -Pattern 'shared object repository not carried'`):
it is the complete record. `alm_aom_results.json` holds only the last
launch's results, and a test that launch carried forward from an earlier one
(after a crash, a planned restart of the conversion process, or a re-run with
the same run id) keeps only an *Already converted* note there, not this one.
If `migration_log.txt` is already gone, the note cannot be relied on: confirm
each test that uses a shared object repository as for the silent case below.

**Search before you run anything else in that run folder**, or copy the
folder somewhere safe first. Every analysis in the folder rewrites
`alm_aom_results.json`, and a Migration Console analysis with *Overwrite
previous analysis outputs* ticked (the default) deletes `migration_log.txt`
unless the last run in the folder was a `run` conversion (the Migration
Console's, or `uft-migrate run`); the first analysis after that conversion
counts as that last run, so the second deletes it. To analyze the converted project without touching that
record, for example for the search in § *Fixed in 1.3.4: text in an object
description could change during conversion* above, enter a new **Analysis
Run ID** first (on the command line, a new `--run-id`).

The `shared object repository not carried` note does not cover the silent
case above: an action whose repositories UFT could not read left no note at
all, on any test that uses a shared object repository, caller or not. Such a
test can be confirmed only by running it, or by comparing its converted
actions' `Resource.mtr`
files with the pre-conversion copy in the run folder's
`alm_aom_work\alm_rollback\test_<id>_source\`. Compare the associations
UFT shows (*Resources → Associate Repositories*), not text found in the files:
a `Resource.mtr` file can keep an old copy of its content, so a text search can
find a repository the action no longer associates. **Do not check in ALM — it will lie to you.** The ALM *asset relation* between the test and the `.tsr` resource
**survives** even when the action-level association is lost, so the repository
still shows as a linked resource on the test while no action uses it. UFT
resolves objects through the association stored in each action
(`Action<N>/Resource.mtr`), not through the ALM relation.

To repair an affected test, re-associate the repository on it in UFT
(*Resources → Associate Repositories*), or restore the test from its
pre-conversion copy and convert it again with this version. **Converting the
already-converted test again does not repair it**: the conversion carries what
the test it reads associates, and the converted test no longer associates the
repository. That conversion names the lost repository in a `[warning]` note on
the test, because ALM keeps the files of the action it replaced, but it does
not associate it again.

Two further differences are expected and benign rather than limitations, but
are called out because a byte-level comparison of source against build will
surface them: each converted action receives a **new GUID, author and
timestamp** (it is a newly authored asset), and action **folder numbers may
shift** (a source `Action1` can land as `Action2`, because UFT's action-folder
allocator never reuses a number). Action *names* — which are what scripts and
cross-test references resolve by — are preserved exactly, as are the object
repositories and the DataTable. The run configuration, the add-in set and the
shared-repository associations are preserved on both paths, per the re-apply
list above.

A third difference looks alarming and is not: the converted test's `.usr` file
lists **fewer add-ins** than the source's. That
section records which add-ins were *installed* when the test was saved, not
which the test is associated with, and it is typically identical across an
entire project. Phoenix carries the associated set reported by
`GetAssociatedAddinsForTest`, which is the **minimal set the test actually
needs** — a test driving `Browser`/`Page` objects gets Web; one driving
`WpfWindow` gets WPF and UI Automation. This is
deliberate and load-bearing: an over-broad add-in set changes which class
claims a window, and has been measured to break object identification outright
(`WpfWindow` stops matching and every object beneath it fails). Compare
add-ins with `GetAssociatedAddinsForTest`, not with the `.usr`. Both
conversion paths carry this set; a local filesystem conversion with 1.5.x and
earlier carried none, so a test converted from a folder with those versions
keeps whichever add-ins the UFT session had loaded — check and set them by
hand, or convert the source again. A source test associated with no add-in at
all is built with the add-ins the UFT session has loaded, on both paths, and the
test's conversion notes say so: check such a converted test's add-ins in UFT and
clear any it should not have.

Setting the add-ins changes the UFT you work in too: UFT keeps the active
add-in set in your own settings. A conversion puts the set it found back when
its UFT session ends, also when the build fails; if it cannot, the log says so
and the add-ins are as the last conversion left them (Tools > Add-in Manager).
UFT drops an add-in it does not have without saying so, so when the source
declares an add-in that is not installed on the machine the converted test is
built without it, and the test's conversion notes name it (`carried source
add-in(s) not installed on this machine`). The analysis names each such test
beforehand, in the same words, as an `addin-not-installed` warning; it does
not hold the verdict.

## What the reference validation did and did not exercise

A clean conversion only proves the paths the source tests actually walked. The
reference test set (116 VBScript tests, 239 actions) did not exercise the features
below, or exercised only the narrow slice each row names, so while Phoenix has
unit coverage and, in several cases, explicit handling for them, they have not
been proven end-to-end on a real conversion. Treat any of these in your own
tests as **needing a pilot conversion and a run comparison before a production
wave** — convert a representative handful first rather than the whole project
blind:

| Not exercised | Why it matters |
| --- | --- |
| **Environment variables** (`Environment(...)`) and external environment XML files | Not merely untested — **not carried at all**; see the entry above. No test in the reference test set used them, so the gap was never exercised end-to-end either. |
| **Active Screen data** | Not carried and never exercised; Active-Screen-dependent maintenance workflows do not survive. |
| **Virtual objects** | No conversion path has been demonstrated. |
| **`LoadFunctionLibrary`** and **`ExecuteFile`** at run time | The *linked*-library path is well covered (39 tests); loading a library dynamically from script is not. Every `ExecuteFile` statement is refused on the ALM path; on the filesystem path its treatment follows the Strictness setting (see *Strictness on the local path*). A `LoadFunctionLibrary` call is a filesystem-scan blocker (see *Conversion boundaries*). |
| **Runtime `Recovery.*` API calls** | Distinct from recovery scenarios above; the runtime object is untested. |
| **WMI beyond `Win32_Process`** (`winmgmts:`) | Only `Win32_Process` ran end to end — enumeration (`InstancesOf`), a filtered `ExecQuery`, property reads, collection `.count` and `Terminate()`, in the reference test set's process-closing helper (see the process-scan note below). Other namespaces and classes have unit coverage only. |

**Checkpoints are the exception to read carefully.** They were exercised: the
reference test set's converted tests ran them, and its approved regression set
reported the same checkpoint count as its VBScript baseline. What is missing is
detection — ALM project analysis does not flag a checkpoint or an `OutputValue`
at all, so find them yourself with the sweep above and review every such line
before you approve the run.

The constructs that convert to Python that does not parse — `GoTo`,
`On Error GoTo <label>`, VBScript `Class` and `Property Get/Let/Set` — did not
appear in the reference test set, and nor did `Eval` inside an expression or
`LoadFunctionLibrary`. The filesystem scan blocks each of them, `Eval` inside
an expression as a dynamic-code error, which the conversion refuses on both
paths; on the ALM path, the known-gap sweep above is the control for
`LoadFunctionLibrary`.

## Script encodings

The analysis and the conversion read every action script and library the same
way, and the way UFT One 26.1 reads it:

- A file that starts with a UTF-8 byte order mark is read as UTF-8. A line
  whose bytes are not valid UTF-8 (ANSI text added to a UTF-8 file later, as
  PowerShell 5.1's `Set-Content -Encoding UTF8` followed by `Add-Content`
  leaves it) is left out, as UFT One leaves it out when it opens the file;
  every other line is kept. A left-out line that holds only a comment changes
  nothing. A left-out line that holds code means the source test runs without
  that statement, which its author rarely knows: the analysis reports a
  `mixed-encoding` blocker that names the lines, and the conversion refuses
  the test at every strictness, and refuses each test that links such a
  function library (see [remediation.md](remediation.md)).
- A file that starts with a UTF-16 mark is read as UTF-16; when its byte count
  is odd, the stray last byte, which cannot be a character, is left out, as UFT
  One leaves it out. A code unit that is not valid UTF-16 (half of a surrogate
  pair) makes the file one UFT One cannot read: UFT One does not open a test
  whose action holds such a file. The analysis reports an `invalid-utf16`
  blocker and does not ask UFT One about that test, and the conversion refuses
  the test before UFT One is started. A linked function library with such a
  code unit is reported the same way and refuses each test that links it;
  what UFT One does with a test that links such a library was not measured.
- A file without a mark is read as UTF-16 when its bytes show UTF-16's pattern
  (most characters of a script are ASCII), and otherwise in the machine's
  Windows ANSI code page (Windows-1252, Western European, on most machines),
  even when its bytes are valid UTF-8: UFT One reads it so. A string saved as
  UTF-8 without a mark, such as `Grüße`, runs in UFT One as its ANSI reading,
  `GrÃ¼ÃŸe`, and the converted test keeps that reading. Windows-1252 is read
  byte for byte as Windows reads it: the five bytes the code page leaves
  undefined (0x81, 0x8D, 0x8F, 0x90 and 0x9D) become the control characters
  U+0081, U+008D, U+008F, U+0090 and U+009D, and every other byte of the file
  keeps its Windows-1252 character (0x85 is the ellipsis, never a line break).
- A Python file without a mark (a `.pts` action, a `.pfl` function library) is
  the exception: it is read as UTF-8 when its bytes are valid UTF-8, which is
  Python's own default and how Phoenix writes the `.pfl` libraries it
  converts and reads them back later, and in the ANSI code page otherwise.
  How UFT One reads such a file was not measured.

A byte order mark is dropped. The readings above were measured on UFT One
26.1, on a Windows-1252 machine, with the action script of a VBScript test;
function libraries and Python files are read by the same rules, which were
not measured for them. Where UFT One leaves lines out, the analysis still
names each finding by the line of the file, in its location and in its reason.

A script saved in an ANSI code page other than the machine's, such as a
Cyrillic (1251) script on a Western European machine, is read in the machine's
code page, as UFT One on that machine reads it: its non-ASCII characters, in
strings and comments, convert as the characters UFT One shows, and the
analysis cannot tell. To keep the characters the author meant, save such a
script as UTF-8 with a byte order mark, in an editor set to the code page it
was written in, and check it in UFT One before you convert it.

## UFT's Active Screen marker and keyword spacing

UFT appends its Active Screen bookkeeping to recorded lines, after the code:

```vbscript
Browser("B").Page("P").Link("Products").Click @@ script infofile_;_ZIP::ssf1.xml_;_
Loop @@ script infofile_;_ZIP::ssf17.xml_;_
```

UFT removes this marker before the line runs, and the analysis and the
conversion read the line the same way, in a VBScript action and in an action
UFT recorded in Python (`...Click() @@ script infofile_;_...`), whatever text
the marker holds after the `@@` (a negative highlight id, a quote). A line that
ends in a block keyword and a marker (`Loop`, `Next`, `Wend`, `Else`,
`End If`, `If … Then`, `Exit For` and the others) keeps its meaning, and a
marker after a line-continuation `_` belongs to the whole statement. The
converted line does not keep the marker (the converted test carries no Active
Screen data, see *What the reference validation did and did not exercise*); a
marker alone on a line becomes a comment. `@@` inside a string literal or a
comment is text and stays as written.

VBScript needs no space around a keyword, only the end of the token before
it, and the conversion reads every such spelling cscript runs, among them
`If (a = 1)Then`, `If a = "x"Then`, `If a = 1Then`, `ElseIf f(x)Then`,
`If f(x)Then y = 1 Else y = 2`, `If c Then y = "a"Else y = "b"`,
`Do While(x < 3)`, `Loop Until(x > 3)`, `For i = 1 To(n)`,
`For i = (1)To 5 Step(2)`, `For Each v In(list)`, `Select Case"a"`, `Case"a"`,
`Case-1` and `With(d)`, and an operator word straight after a number:
`If a = 1And b = 2 Then`, `x = 2Or y` and `7Mod 3`. `If c Then:y = 1` and
`If c Then : y = 1` are single-line Ifs, as in VBScript: `y = 1` runs only
when `c` holds. A single-line If inside another one converts as VBScript reads
it: in `If a Then If b Then x = 1 Else x = 2` and in
`If a Then s : If b Then x = 1 Else x = 2` the `Else` belongs to the inner If,
and `Else If c Then x = 1` on a block If's `Else` line is a single-line If in
the Else branch.

A name that only ends in a keyword is a name. `If x = aThen` has no `Then`
keyword and VBScript does not compile it, so the conversion does not convert
it: the analysis reports `converted-output-unparseable` on its line. A `For`
statement without its `To`, or a `For Each` without its `In`, is reported as a
`converter-blocker` on its line and handled as the Strictness setting says.

## Statement shapes the conversion reads as VBScript does

- **A space before an argument list.** `arr (1) = 5`,
  `objLinks ("class").Value = "x"`, `DataTable ("Col", dtGlobalSheet) = "w"`,
  `Environment ("X") = "y"` and `Parameter ("Out") = 5` are assignments, as
  they are without the space.
- **An assignment's left side with parentheses inside.** `arr(UBound(arr)) = 5`,
  `DataTable(Trim(k), dtGlobalSheet) = "w"`, `Environment(Trim(k)) = "y"` and
  `x(f(a), g(b)) = 1` store the value, and so does `rows(1)(2) = v`, which
  writes into the array that `rows(1)` holds. A call inside the argument list
  does not change that: `oDesc.Item(Key(1)).Value = "x"` and `arr(Idx(1)) = 5`
  are assignments too. A property set through a chain of calls converts its
  arguments like any expression:
  `objSheet.Cells(rowIdx(i) + 1, 1).Value = v` reads an element of `rowIdx`,
  and a Function named there without parentheses is called. In
  `rows(1)(2) = v` the subscript `2` follows VBScript's rules when `rows(1)`
  is an array; a Dictionary or another object receives its key as written,
  and an array that an object handed back is VBScript's temporary copy, so
  writing into it changes nothing.
- **Arrays are values.** Assigning an array copies it, as VBScript does:
  `b = a`, `b = a(0)` when `a(0)` holds an array, a Function's result read
  from an array, the arguments of `Array()`, a `ByVal` parameter and the
  element `For Each` hands out each get their own copy, so a later write
  through one name leaves the other alone. This includes an element that a
  procedure filled with an array through a `ByRef` parameter (`Fill data`,
  then `b = data(0)`).
- **`name(i)`: an element or a call.** VBScript writes an array element read
  and a call the same way. Where the converter knows what the name holds (an
  array from `Dim a(n)`, `ReDim`, `Array()` or `Split()`, a Sub or Function of
  the script, an object assigned with `Set`), it writes the subscript or the
  call. Where the value is only known when the test runs (a copy of an array,
  a procedure's parameter, a function's result, a For Each element,
  `d.Keys`), the converted line reads an element when the value is an array
  and calls it otherwise, as VBScript does; so does a second argument list
  (`rows(1)(0)`, `d("row")(0)`). A subscript follows VBScript's rules: it is
  rounded to a whole number, a `"&H"` or `"&O"` text is its hexadecimal or
  octal number, a Date is its day number, and one below 0 or past the end is
  error 9, "Subscript out of range". Phoenix holds Null and Empty as one value,
  so a subscript or a `For` bound that is Null counts as Empty (0) where
  VBScript raises an error (13 for a subscript, 92 for a `For`).
- **A Function named without parentheses** in an expression, a condition or
  an argument (`"Run_" & GetStamp & ".txt"`, `If IsReady Then`) is called.
  Inside the Function itself its name is its result, and inside a procedure
  that declares a parameter, `Dim` or `Const` of the same name, that variable,
  with or without parentheses (`name(1)` reads its element there). A Function
  of a function library the test links is called the same way in the test's
  actions. Inside a library, a name the library never assigns or declares may
  be a Function of another library linked beside it; the converted library
  reads such a name through a helper that calls it when it is a Function and
  reads it otherwise, when the test runs.
- **Block heads under `On Error Resume Next`.** An error in the expression of
  a block head continues where VBScript continues: in the branch for `If`,
  `ElseIf` and `Case`; in the loop body for `Do While`, `Do Until` and
  `While`; after the loop for `Loop While` and `Loop Until`. A `For` whose
  bounds fail, or a `For Each` whose collection fails or is not a collection,
  runs its body once with the loop variable unchanged, and `Next` then
  records error 92 or 451 and execution continues after the loop; so does a
  `For` whose body assigns its counter. An error in the `Select Case`
  expression skips the whole `Select Case`.
- **A statement that is only a name** (`CloseApp`) calls it, as VBScript
  does: a Sub or Function of the action or of a function library the test
  links, or an object through its default member. A statement naming a
  variable that holds a value is error 13, "Type mismatch", as in VBScript.
- **A name nothing defines, under `On Error Resume Next`.** A statement and a
  block head handle it alike, as VBScript does: calling a Function or Sub that
  nothing defines records error 13 and continues, and so does writing an
  element of it (`oItems("k") = 5`). Reading, setting or calling a member of a
  variable never assigned (`x = oSummary.Count`, `If oPage.Exist(5) Then`,
  `Set x = oObj.Child`, `With oObj`) records error 424, and `For Each` over
  one (`For Each el In oObj.Items`) runs its body once and records error 451.
  In a script with `Option Explicit` any undeclared name records error 500.
  Telling these uses apart needs the Python engine UFT runs (CPython 3.11 to
  3.14); on another version every such name stops the test.
- **A variable nothing assigns** (`If Not flag Then`, `"[" & m & "]"`,
  `Reporter.ReportEvent Fail, ...` with no `Fail` defined) is Empty, as in
  VBScript: the converted action binds it to `None` at the top of the script
  or of the Sub or Function that reads it, and a converted function library
  (`.pfl`) binds it at its top, keeping a value the action or another library
  gives the name; a library reads the globals every library and the action
  share, where Empty and Nothing are both `None`, so `x Is Nothing` in a
  library is True for a name nothing at all sets (VBScript stops with error
  424 there; the converted library reports no error, so `Err.Number` reads 0,
  and the branch taken is the same under `On Error Resume Next`; `Set y = x`
  in a library behaves alike). A name UFT itself defines, a helper of the conversion and a
  name a linked function library defines are never bound this way, and
  nothing is bound in a script with `Option Explicit`, where VBScript stops on
  such a name with error 500 and the converted test does too. A variable named
  like one of Python's builtins (`list`, `str`, `id`, `input`, `quit`) is
  written `list_vbs` and is Empty like any other, never Python's builtin; a
  function library reads a name nothing in that library assigns (such a
  name, or any ordinary one) from the globals every library and the action
  share, through `vb_shared_global`, in whatever case the script that assigned
  it wrote it (`Zed` reads what `zed` holds, `List` what `list_vbs` holds), and
  as Empty when nothing holds it. A test that has a variable of its own called
  `list_vbs` beside `list` has the builtin-named one written `list_vbs_2`; the
  library reads the later spelling when both are set, and a library that reads
  `list` while the only `list_vbs` any script holds is such a variable of its
  own reads that variable's value instead of Empty.
  UFT's own constants (`micPass`, `micTab`, `micLeftBtn`, `dtLocalSheet`,
  `rfEnableAll`, `oneIteration`: every one UFT One's type libraries define)
  are written as UFT spells them, in whatever spelling the script uses
  (`MICTAB`, `DtLocalSheet`), and never bound to Empty; a name that only looks
  like one (`micFailed`) is an ordinary variable. Empty is no object and no
  array, as cscript measures: `x Is Nothing`, `Set y = x`, `Set obj.P = x` and
  `Set d("k") = x` on such a variable (or on one only declared with `Dim`) are
  error 424 (the member keeps its value), and `UBound`, `LBound`, `Join` and
  `Filter` of Empty, Null or Nothing are error 13.
- **A function library's names in another spelling.** VBScript ignores case:
  an action that calls `closeapp` reaches a linked library's `Sub CloseApp`,
  and reads its `gUser` as `GUSER`. The converted action writes each such
  name as the library spells it (a library Sub named like a Python word, such
  as `Pass`, as the library's converted `Pass_vbs`). A name Python itself
  binds but VBScript does not know (`quit`, `exit`, `help`, `license`,
  `credits`, `copyright`, `input`), written alone as a statement, is error 13
  as in VBScript, never Python's own.
- **A `For` loop whose body assigns its counter** (`If i = 3 Then i = 10`,
  `i = i + 1` to skip a row) runs as in VBScript: the end and the step are
  read once, and each `Next` adds the step to the counter as the body left it.
- **Line ends.** VBScript ends a line only at a carriage return or a line
  feed. A vertical tab, a form feed, NEL (U+0085) or a Unicode line or
  paragraph separator (U+2028, U+2029) inside a comment or a string literal
  is text: the comment stays a comment and the string keeps the character.

## Function libraries (`.qfl` → `.pfl`, shared and linked)

A VBScript function library (`.qfl`) linked to a test is converted **once** to
a Python Function Library (`.pfl`, the Python analog of `.qfl`) and **linked**
to each converted test (UFT Settings → Resources → Libraries) — the same in
both conversion paths, differing only in where the shared `.pfl` lives:

- **ALM project conversion** — the `.pfl` is created as an ALM Test Resource of
  type "Function library" in the same Resources folder as the source `.qfl`
  (convert-in-place) and linked by its `[QC-RESOURCE]` path.
- **Local filesystem conversion** — the `.pfl` is written once to a shared
  `FunctionLibraries/` directory beside the converted tests and linked by its
  on-disk path. That path is stored **absolute**, and cross-test shareable
  action references are likewise rebuilt against the callee's **absolute**
  published action folder — so the converted tree is **not relocatable**: run it
  from the output root it was written to, or re-run the conversion with the
  final location as `--output-root`. Every such binding is listed in the
  "Portability Manifest" section of `convert_report.html`.
- **The filesystem analysis asks UFT which libraries each test links.**
  Design-time library linkage lives in the binary `Test.tsp` and is readable
  only through the AOM. The analysis asks UFT for it the way the conversion
  does, read-only, in one UFT session for the whole analysis: each test in
  scope is opened read-only and its linked libraries are read from its
  settings (a test UFT cannot open is tried once more in a fresh UFT, once the
  UFT it closed has exited). Each reference is then resolved exactly as the
  conversion resolves it, and as UFT resolves it: a library linked by a
  relative path is looked for in the test's folder first, then in each folder
  of UFT's folder search list (Tools > Options > GUI Testing > Folders), in
  order; `<CurrentTest>` there is the test's folder. The analysis reads that
  list once, in its UFT session, and the conversion reads it once, when a test
  first links a library by a relative path that is not in its folder. When the
  conversion cannot read the list, it refuses that test as a tooling failure
  ("UFT's folder search list could not be read"), never as a missing library;
  when UFT failed on a fault a retry may clear, it closes UFT and converts the
  test again. An
  entry that is not an absolute folder on disk (an ALM entry, a relative
  entry) is not searched: a library found only there is refused as missing.
  When the analysis cannot read the list, the `linked-library-scope` warning
  names the tests whose library was looked for in the test folder alone. So:
  - a linked library **missing** from disk is a `conversion-refused` blocker on
    the test that links it, in the conversion's words, at every strictness: the
    conversion refuses that test;
  - a library a test links from **outside the source roots** is inventoried,
    assessed like any other library (its findings count), gets a
    planned-transformation row and is listed in `file_manifest.txt`;
  - a library under the source roots that **no test in scope links** is never
    converted: its findings, its unresolved references and any dependency
    cycle through it are warnings that do not hold the verdict, and a
    `library-not-linked` warning says that no `.pfl` is written for it;
  - a test UFT **cannot open** (after the second try) is a
    `conversion-refused` blocker: the conversion asks UFT the same and refuses
    the test as a tooling failure.

  What UFT answered is kept under `%LOCALAPPDATA%\Merito\UFT Phoenix\analysis`,
  outside every run folder, so any later analysis, whatever its settings, asks
  UFT again only for a test whose `Test.tsp`, action resources,
  `Parameters.mtr` (its test parameters) or `.usr` changed, or whose reading
  failed. The analysis never uses or closes a UFT that is
  already open: when UFT One is already open on the machine, is not
  installed, or its automation server does not start, the analysis cannot ask
  it, and the `linked-library-scope` warning says that UFT could not be asked
  and why (see *Without UFT* below). What UFT answered earlier for a test whose
  files are unchanged is still used, and only the tests UFT could not be asked
  about are named in that warning; with no earlier answer, the analysis goes
  on without the linkage. At every strictness the analysis also asks UFT for
  the Parameter() definitions of each test that reads Parameter(); an answer
  kept from before the test's actions read Parameter() holds no definitions,
  so UFT is asked again, and when it cannot be, the libraries UFT said the
  unchanged test links
  are still used (a missing one is still refused in the conversion's words),
  and the `linked-library-scope` warning names the tests whose Parameter()
  definitions the analysis could not check. Close UFT before an analysis to
  have it asked. When
  UFT cannot be started again during the analysis, or the UFT it closed to try
  a test a second time does not exit in time, the tests it could not read are
  named in that warning (never refused for that), and the analysis goes on
  with what UFT answered for the others. A test UFT could not open, after a
  second try, is refused in the conversion's words; because what it links is
  unknown, every library under the source folders is then assessed as one it
  may link.
  The analysis starts its own UFT with its window hidden, and records that
  UFT.exe and the UFT automation agent (QtpAutomationAgent.exe) its start
  launched (process id and creation time) until UFT.exe exits; before it
  starts UFT it records that a start is in progress. If an analysis is
  cancelled or its process stops, the next analysis, and the GUI's Cancel,
  end only the processes Phoenix can prove that analysis started: the UFT.exe
  and agent it recorded, a UFT.exe that recorded agent started, and, when it
  stopped while UFT was starting, the first agent started within 30 seconds
  of that start and the UFT.exe that agent started (an analysis that runs
  more than 30 seconds later ends nothing on that account). Nothing is ended
  while another Phoenix process (a conversion, another analysis) is running
  with UFT, nor a process that shows a window (you may be working in it), nor
  an agent whose UFT shows one; the analysis then reports UFT One as already
  open. After ending anything, the next analysis waits 8 seconds before it
  starts UFT, as the conversion does after closing UFT. If an analysis still
  reports UFT One as already open and you see no UFT window, UFT is running
  hidden (a stopped conversion or analysis can leave it so): end UFT.exe and
  QtpAutomationAgent.exe on the Details tab of Task Manager, then run the
  analysis again.
  The conversion itself closes UFT before it builds each test.
- **A Python library (`.pfl`) a test already links is linked as it is, once it
  parses.** It is your own file: the conversion does not change it, and UFT
  runs it as written. Before linking it, the conversion checks that it parses;
  when it does not (UFT could not load it either), the conversion refuses the
  test at every strictness, and the analysis reports that refusal on each test
  that links it. Lines where it names a UFT method without calling it (the
  check validation makes of converted Python) are named for review only: a
  `python-library-review` warning in the analysis and a note on the test's row
  in the conversion. In your own Python such a line is often intended
  (`field.type`, a method passed as a value such as `fh.read`). Without UFT the
  analysis checks every `.pfl` under the source roots the same way
  (`python-library-invalid` for one that does not parse), since it cannot tell
  which tests link it. Validation itself checks what the run wrote: the
  converted tests, the `.pfl` libraries it converted, and
  `PhoenixVBRuntime.pfl` when it wrote it. Converting in place, a `.pfl` kept
  in a test folder (outside its action folders) is carried into the converted
  test at the same place, byte for byte, so every test that links it, this one
  or another, still finds it where its link names it; the analysis lists each
  as a planned `python-library-carry-over`. Validation leaves such a `.pfl` in
  a converted test folder to the conversion's own check. A `.pfl` kept inside an
  action folder is carried, byte for byte, into the folder the conversion
  gives that action (it may renumber action folders), and the test that keeps
  it links it there; the analysis lists it as a planned
  `python-library-carry-over` at that place. Two shapes cannot be kept where
  their links point, and the conversion refuses the linking test at every
  strictness (the analysis reports the same refusal when UFT said which
  libraries the test links): a `.pfl` in an action folder the test's `.usr`
  does not declare, and a `.pfl` in a renumbered action folder of another
  test, where the library ends up depends on whether that test converts. Keep
  a library a test links outside the action folders.
- **Neither the path filters nor Out-of-scope tests take a library out of
  the analysis.** Since 1.6.0 a `.qfl` or `.vbs` under a source root that
  Path Inclusions/Exclusions (`--include`/`--exclude`) leave out is still
  assessed, with a `path-filter-not-applied` warning, and so is one stored in
  the folder of a test the run leaves out (excluded by the filters, or parked
  in Out-of-scope tests, with a `test-out-of-scope` warning): the conversion
  converts every library a converted test links whatever the filters and the
  parking say. Only the action scripts of a test the run leaves out are left
  out of the analysis. When UFT said which tests link the library, its
  findings count only if a test in scope links it (the warning names those
  tests). Without UFT, a library no test links can still hold the verdict at
  no-go (a false no-go the analysis cannot avoid); each blocker in it says
  that it matters only if a converted test links it. Move such a library out
  of the source folders, and keep shared libraries outside test folders. The
  default folders (`.git`, `out`, `__pycache__`) are the exception: a library
  under one of them is not assessed unless a test in scope links it.
- **Without UFT, a go verdict does not cover linked libraries.** When UFT
  cannot be asked (it is already open, not installed, or its automation
  server does not start), the analysis cannot read which libraries a test
  links, so it cannot check that each one is on disk. When a library a test
  links is missing from disk (linked by an absolute or a relative path), the
  conversion refuses that test at every strictness, after an analysis that
  said go. A library a test links from a folder outside every source root then
  gets no inventory entry, no planned-transformation row and no assessment,
  while the conversion still converts and links it. The `linked-library-scope`
  warning says so, and why UFT could not be asked; it also says that UFT's
  folder search list, where UFT looks for a library linked by a relative path
  that is not in the test folder, could not be read. Close UFT and run the
  analysis again, or before converting check in UFT (File > Settings >
  Resources) that every linked library is on disk.
- **Shared libraries an earlier wave wrote.** Under Overwrite Policy `fail`, a
  later wave refuses each test that links a library an earlier wave wrote to
  `FunctionLibraries/` when its text would change. When UFT said which tests
  link which library, the analysis predicts that refusal on each test that
  links the library, and nothing for a library no test in scope links. Without
  UFT it is checked per library, not per test: the analysis converts each
  library the earlier wave recorded (in `_phoenix_libraries.json`) and reports
  a `shared-library-refused` blocker for it, but it cannot tell which tests of
  the wave link it. A test that does
  not link it is converted as usual, so when no test of the wave links it the
  conversion converts normally and refuses nothing, after an analysis that said
  no-go. The verdict stays no-go: the analysis cannot know. Under Strictness
  `strict`, the conversion's own readiness counts that blocker only when the
  conversion did refuse a test for it. The analysis also predicts the
  `PhoenixVBRuntime.pfl` refusal from each test's own actions and from the
  recorded libraries: under `fail`, a runtime written by an older version that
  lacks a helper the new scripts need; under every policy, a file of that name
  Phoenix did not write. Without UFT, a library no earlier wave converted that
  needs such a helper is not predicted. When the converter fails on a recorded
  library, the analysis reports that library: the conversion fails each test
  that links it.
- **A loose copy of an action script is reported once.** The analysis treats
  every `.vbs` and `.qfl` under the source roots as a function library (one no
  test links holds nothing when UFT said so). When a `.vbs` or `.qfl` in a test
  folder has the same text as one of that test's action scripts (line endings
  and the byte order mark aside), its findings are counted once, on the action,
  and the copy gets one `duplicate-script-content` warning that names the
  action. Findings that depend on the copy's own folder, such as a relative
  path that resolves next to the action but not next to the copy, stay on the
  copy. A copy with even one changed line is assessed in full, as is a `.vbs`
  that copies nothing.
- **Keep shared libraries out of test folders under Convert Mode = in-place.**
  In-place publishing replaces each test directory; what happens to the original
  is the Overwrite Policy's decision. Under `backup` — which is also what the
  default `fail` becomes in in-place mode, since it would otherwise refuse every
  test — the directory is renamed to `<name>.bak`; under `overwrite` it is
  replaced outright. Either way every non-test file inside it goes with it,
  including a `.qfl` stored under the test folder. Phoenix links the
  already-converted `.pfl` it produced from that library so the other tests
  still convert, and since 1.6.0 a library that the same run moved before any
  test converted it is converted from where the run moved it. The library is
  **not re-translated** on later runs (its source is gone), so a converter fix
  cannot reach it, and a library an EARLIER run moved without converting it
  still refuses the tests that link it. Store shared libraries in a folder no
  test publishes over, or convert with Convert Mode = new.

At run time UFT loads the linked `.pfl` into every action's namespace, so its
functions resolve **directly, with no `import`**, and can use the UFT runtime
objects (`Reporter`, `SystemUtil`, …). Libraries are **linked, not inlined**:
the library is converted once and every referencing test links the same shared
`.pfl`, exactly like native UFT `.qfl` behavior. Library procedures are never
copied into each action's `Script.pts`.

### VBScript compatibility helpers live in `PhoenixVBRuntime.pfl`

Converted scripts need Python versions of VBScript built-ins (`Right`, `InStr`,
`CDate`, `Err`, `MsgBox`, …). Phoenix writes those helpers **once**, to a shared
function library named `PhoenixVBRuntime.pfl`, instead of pasting a copy into
every action and every converted library. Each script that uses them carries a
short generated block marked `# _phoenix_vb_runtime` that lists the helpers it
needs. The block sits at the top of the script, or directly after the
`# _phoenix_library_binding` block when the test links a function library.

- **Where it lives.** ALM project conversion: an ALM "Function library" resource
  in the Resources child folder `UFT Phoenix`, created by the first conversion
  that needs it, linked to every converted test whose scripts use it — or that
  calls an action whose scripts use it — and related to that test so Test Lab
  delivers it. Local filesystem conversion:
  `FunctionLibraries/PhoenixVBRuntime.pfl` beside the converted libraries,
  linked by absolute path and listed in the Portability Manifest.
- **What runs is unchanged.** The block installs the same helper text into the
  script's own namespace, in the same order, at the point where the pasted copy
  ran — after any linked function library — so a function in a customer library
  that shares a helper's name behaves exactly as before. A helper the converter
  altered inside a particular script stays pasted in that script.
- **The file only grows.** Each helper entry is named with a digest of its text,
  and conversion only ever adds entries. A test converted by an earlier Phoenix
  version keeps running the exact helper text it was converted with.
- **On the filesystem path, Overwrite Policy can stop it growing.** With
  Convert Mode `new` and Overwrite Policy `fail` (the default), the file is
  never rewritten. So if a later conversion into the same output root needs
  helper entries the existing `FunctionLibraries\PhoenixVBRuntime.pfl` lacks —
  typically after upgrading Phoenix — or finds one of its entries edited, each
  such test is blocked with *"shared function library … already exists with
  different content and overwrite policy is 'fail'"*. Use `backup` or
  `overwrite` for that run (existing entries are kept, so tests converted
  earlier are unaffected), or convert into a new output root.
- **Do not edit it.** A converted script runs whatever text the file holds
  under the names it lists, so an edit takes effect on the next run. The next
  conversion that writes the file checks every entry against its digest: an
  edited entry for a helper the current version still has is put back to its
  original text, and an edited entry for an older helper is dropped, after which
  scripts that name it stop with the error described in
  [troubleshooting.md](troubleshooting.md). ALM conversion reports such a
  rewrite as replaced content and keeps the prior copy; a filesystem conversion
  needs Overwrite Policy `backup` or `overwrite` to rewrite the file at all.
- **Analysis writes nothing.** Standard and deep analysis leave the helpers
  pasted in what they build, and create no library.
- **Report line counts still include the helpers.** "Python lines produced" and
  "Changed Lines" measure the converter's output, which is produced before the
  helpers move into the library.
- **Mixed projects are fine.** A script converted by a Phoenix build that
  predates `PhoenixVBRuntime.pfl` — recognizable by pasted helper definitions
  and no `# _phoenix_vb_runtime` block — keeps its pasted helpers until it is
  converted again; both forms run side by side.
- **A procedure of your test that has a helper's name and signature is marked.** A
  `Function Trim(text)` of your own converts to `def Trim(text):  # procedure of
  this test`; the mark keeps a later conversion of the converted test from taking
  it for Phoenix's helper. A converted test that holds a `def` with a helper's
  exact signature and no mark, once, is taken for the helper an earlier Phoenix
  version wrote and is written with the current helper; when a file holds several
  defs of that name, the last, the one Python runs, is yours.
- **A converted library already on the server keeps its pasted helpers.** If
  the existing copy of a converted function library still carries pasted
  helpers, tests outside the current conversion may load it without being
  related to `PhoenixVBRuntime.pfl`, so conversion rewrites it with its helpers
  pasted. Only a library that is new, or already uses the runtime library, is
  written without them. To remove the pasted helpers from such a library,
  delete its converted `.pfl` resource and convert the whole project again.
- **If the runtime library is unavailable, nothing breaks.** ALM conversion
  relates `PhoenixVBRuntime.pfl` to a test before any of its scripts depend on
  it. If the library cannot be written, read or related, that test keeps its
  helpers pasted and converts exactly as before, and the conversion notes say
  "helpers stay pasted". A test fails only when something it links is already
  compacted on the server and cannot fall back.

Measured on the reference test set: a whole-project conversion moved the helpers
of 45 tests into the runtime library and related it to 6 more that call actions
using it; all 51 were then run in Test Lab. None failed on the library or a
missing helper. The approved regression set of 81 tests, 31 of which use the
runtime library, passed with the same status and the same checkpoint count as
its VBScript baseline.

### Library links are fixed when a test is converted

Every converted action other than the main flow that uses a linked function
library starts with a generated block marked `# _phoenix_library_binding`,
which loads the library itself on every iteration (the reason is in
[supported_versions.md](supported_versions.md)). In an ALM conversion the main
flow instead gets a `# _phoenix_library_scope` block, which tells the actions
it runs which library to load.

Both blocks record the library **the test was linked to when it was
converted**: its ALM resource ID (for example `_phx_want = '<resource id>'`) and
its file name, or, for a filesystem conversion, its absolute path. The values
come from each test's own links — they are not built into Phoenix — but they are
written into the script as literals. **Nothing updates them when a library link
changes afterwards.**

Changing the *content* of the linked library is safe: its resource ID and path
stay the same, so the block loads the new content. Changing *which* library is
linked is not. The block keeps loading the originally linked library for as long
as a copy of it can be found — in an ALM run, in UFT's extraction cache on the
execution host (`%LOCALAPPDATA%\Temp\TD_80`); for a filesystem conversion, at
its original path. It loads that library after UFT has bound the new one, so
the old library's functions replace any with the same name. No step fails and
nothing is reported.

| After conversion, you… | The converted test… |
| --- | --- |
| edit or replace the content of the linked library | runs the new content. Not affected. |
| link a different library with the **same file name** (for example, a copy from another folder) | runs the **old** library if a copy of it is in the cache — left by an earlier run, or extracted in the same run for another test that still links it. If none is, it uses the new library when that is the only one of that name in the cache, and otherwise leaves the choice to UFT. |
| link a library with a **different file name**, or add a second library | does not load the new library itself, so it has the problem the block exists to fix: in a multi-test Test Lab session the new library's functions can be missing from the second iteration onward. If a copy of the old library is still found, that is loaded too and its same-named functions win. |
| remove the link | still loads the old library while a copy can be found, which hides the removal. |

For a filesystem conversion the rule is simpler: the old library is loaded
whenever its file still exists at the original path.

Relinking a test that calls other tests' actions changes those actions too:
when run from that test, they load the library its main flow names.

Editing the generated lines by hand does not fix this. An action's own
`_phx_want` is overridden by the ID the main flow publishes, and the next
conversion rewrites both blocks.

**Workaround:**

1. **Change library content, not links, where you can.** To give converted
   tests different library code, update the library they already link: upload
   new content into the same ALM Function library resource, or overwrite the
   same `.pfl` on disk. Leave the `_phoenix_lib_marker__…` function at the end
   of the library in place; the block uses it to recognize the right library
   when it has to search by file name.
2. **If a link must change, convert again afterwards.** Conversion removes both
   generated blocks and writes them again from the test's links at that moment.
   - **ALM:** Phoenix reads a test's links from its ALM resource relations (the
     Test Resources the test uses). Before you convert, check in ALM that the
     relation names the new library.
   - **ALM:** conversion is whole-project and needs a current analysis in the
     same run folder, so choose a **new run ID** and run the analysis under it
     first, then convert. In the GUI, change **Analysis Run ID** on Step 5 — it
     defaults to `<Domain>-<Project>`, the same value on every run; on the CLI,
     pass `--run-id`. A conversion under an earlier run's ID resumes that run —
     it continues the run's conversion wave if that is unfinished — and skips
     every test it already converted that is still Python on the server,
     including the test you relinked, and re-running the analysis under that
     same ID does not clear the record. If a pasted copy was converted while
     its original was parked or converted differently, first copy
     `alm_aom_work\alm_rollback\pasted_copy_owner_maps.json` from the earlier
     run folder to the same place in the new one (*ALM environment
     boundaries*, below).
   - **ALM, if a resumed run stops on a cross-test reference:** a test carried
     forward from an interrupted run still serves as a callee, so its callers
     convert as usual. The exception is a run folder whose journal an earlier
     version of Phoenix wrote, before the converted action layout was recorded:
     a caller of a test carried forward from it is blocked with *"cross-test
     reference … that callee has no conversion record in this run"*, and the
     callee's entry in `alm_aom_results.json` shows `resumed: true` and a note
     that its journal record carries no conversion maps. Re-running the
     conversion in that run folder cannot get past it and re-running Analysis
     there does not help; start over under a new run ID as above. The same
     message also appears when a callee failed or was not converted in the run;
     see [troubleshooting.md](troubleshooting.md). Keep the old run folder — the
     snapshots in its `alm_aom_work\alm_rollback` directory are the only
     pre-conversion originals of the tests converted before the interruption.
     That directory also holds `pasted_copy_owner_maps.json`: copy it to the
     same place in the new run folder first if a pasted copy was converted
     while its original was parked or converted differently.
   - **Filesystem:** convert the test again; its links are read through UFT.
3. **Clear the cache on every execution host before the next run**, using the
   command in [advanced_troubleshooting.md](advanced_troubleshooting.md) §1c, so
   no old copy is left to find. On its own this is not enough if another test in
   the same run still links the old library, because UFT extracts it again for
   that test.

## ALM environment boundaries

- **How UFT runs a converted pasted copy has not been measured yet.** A test
  whose stored `Download.xml` names another test (an ALM copy/paste) converts
  like any other test when ALM gave the copy its own asset records (Phoenix
  checks this): it is converted from those records, its notes name the test it
  was copied from, and the scan report counts it under *Pasted copies*. On the
  one ALM server measured, all 230 pasted copies had records of their own.
  Phoenix leaves the copy's stored `Download.xml`, which still names the
  original, as the paste left it, and no live run has yet shown how UFT runs
  the converted copy. Until one has, convert a pasted copy together with its
  original: do not park one of them while the other converts.
- **A pasted copy converted without its original depends on its first-sight
  record.** The first analysis or conversion in a run folder that sees a
  pasted copy records, by record id, which of the copy's asset records stands
  for each entry in its manifest, in
  `alm_aom_work\alm_rollback\pasted_copy_owner_maps.json`. A conversion renames
  a copy's action record when the rebuild moves the action to another folder,
  and a restore does not rename it back. In a run folder that does not hold
  the file — a new run ID, or a folder the file was deleted from — Phoenix
  still recognizes a copy converted with its original: it pairs the copy's
  records with the original's, which that conversion renamed alike, unless
  two action records of either test share a description. A copy converted
  while its original was parked or converted differently, or one whose action
  records share a description, has only
  the file to tie it to its manifest: without it the copy is refused as
  `shared-assets`, which stops the whole conversion, and a restore that cannot
  place every one of its action records fails. Keep the file with the rollback
  snapshots, and before you analyze such a copy in another run folder, copy
  the file to the same place there.
- **Tests that do not own matching asset records are refused**
  (`shared-assets`, no override): a test that owns no asset records of its
  own, or whose records do not match its manifest. The error names the other
  test. Re-creating the test so it owns its records gives it a new test id,
  which leaves its Test Lab history with the old one. See
  [advanced_troubleshooting.md](advanced_troubleshooting.md) §1a.
- **A caller left out by a path filter is not checked.** An analysis reads
  which tests each test in *Out-of-scope test IDs* (`--alm-exclude-test-id`)
  calls, and the conversion refuses to turn a test one of them calls into
  Python (`parked-caller`). A test that *Path Exclusions* leaves out (or a CLI
  `--include` pattern it does not match) is never downloaded, so its calls are
  seen only when the analysis it is judged on measured it — a test moved into
  an excluded folder since, for example. Keep call chains whole when you write
  path filters.
- **A parked test's stale call refuses every test of its name.** When a
  parked test (in *Out-of-scope test IDs*, or path-excluded and measured by
  the analysis) calls a test by a path no test has any more — the test it
  called moved or was renamed — and the name matches more than one test, the
  conversion cannot tell which one the call means. It refuses each of them
  it would convert (`parked-caller`), with the tests that call them, rather
  than guess. In a project with several same-named tests one such call can
  hold back all of them until the call is fixed in ALM to name its test by
  full path and the analysis is re-run.
- **A parked test whose definition ALM cannot give blocks the conversion.**
  If the analysis cannot read which tests a parked test calls, the conversion
  refuses it (`parked-references-unread`) after every analysis, and the
  analysis report lists it as needing manual intervention. The Migration
  Console has no override: delete the test in ALM if it is no longer used, or
  bring it back into scope and fix it there ([remediation.md](remediation.md)).
- **Libraries attached only through Test Settings** (no ALM resource link)
  with bare function calls are **not detectable** — verify library linkage
  in ALM before migrating.
- OTA entity contracts vary by ALM deployment and patch level; site-specific
  behaviors encountered so far are cataloged in
  [advanced_troubleshooting.md](advanced_troubleshooting.md) §6.
- UFT **API/Service tests** (C#-based) are inventoried and skipped;
  conversion coverage is GUI/script assets.

## Free edition

The free edition converts an ALM project, or the tests under the source
folders of one filesystem run, of up to 100 test cases; the analysis has no
limit. [licensing.md](licensing.md) has the rules. What to know before you
plan:

- **The count is taken before any exclusion.** Parking, *Path Exclusions*
  and *Path Inclusions* narrow what a run converts, not the count, with one
  exception on disk: tests under folders named `out`, `.git` or
  `__pycache__`, which the default *Path Exclusions* leave out, count only
  when the run's *Path Inclusions* and *Path Exclusions* keep them. On the
  ALM path the count is always the whole project.
- **API tests stored as GUI tests count.** ALM can store a UFT API test with
  the GUI type `QUICKTEST_TEST`. Phoenix tells such a test apart only after
  it downloads it, so it counts toward the limit, although Phoenix never
  converts it.
- **The count can be higher than *Assets in Scope*,** which leaves out
  parked, excluded and API tests.
- **Deleted tests never count, and never convert.** Tests inside a
  `.TrashCan` or `Recycle Bin` folder, at any level within the ALM project or
  below a run's source folders, are left out of the count, the analysis and
  the conversion on both paths, and no option brings them back. On disk,
  publishing still protects them: a test whose folder, or whose destination,
  holds such a folder with a test in it is blocked until you move that
  folder out ([usage.md](usage.md) § *Taking tests out of scope, and where
  the drops are reported*).
- **Over the limit, a Deep analysis keeps no builds.** It deletes each test's
  converted build once it is checked and measured, so *Compare Converted
  Output…* and anything else that reads `alm_aom_work\test_<id>_build\` needs
  a license, or a project of up to 100 test cases.
- **A pilot of a larger conversion needs a license too.** Whatever your
  reason, test cases you copy or move out of a project or folder still count
  toward any conversion of it, and separate runs on folders that share a
  parent folder count as one conversion of that parent folder (license
  agreement, section 2.g). Phoenix counts one run at a time and cannot see
  that; the agreement still applies.
- **A license is installed from the command line or by the installer.** The
  Migration Console shows the edition but has no license field. A license
  installed for one Windows user does not apply to another; install it with
  `--all-users` to serve every user of the machine.
- **A license that names ALM projects** lifts the limit for those projects
  only, by the server names it lists; on disk Phoenix cannot tell where a
  folder of tests came from, so a filesystem run accepts any valid license.
- **Expiry is checked against this machine's clock.** There is no online
  check, so the license applies through the end of its expiry day as this
  machine counts it.

## Asset locks

A lock never fails a conversion — **locked assets are converted and
overwritten**, and there is no `locked` failure status on the conversion
path. This is safe because an ALM lock does not block
`ExtendedStorage.Save`, the write that carries a test's payload
(`Script.pts`, `Test.tsp`, the `.usr`); it blocks only entity *metadata*
writes (`SetField`/`Post`), which the upload path already treats as
optional. Per asset the pipeline allows a 10-second grace period for the
lock to clear on its own, attempts to release it, then converts either way.
It has to: a whole-project ALM conversion is all-or-nothing, and a run that
dies partway leaves the project half Python and half VBScript, breaking
cross-test action chains and poisoning every later conversion.

The limitation is in the *release*, not the conversion. `UnLockObject()`
releases only your own lock — against another session's it returns cleanly
and silently does nothing, so the pipeline never trusts it and always
re-probes. Revoking a foreign lock means deleting its row from the
project's `LOCKS` table through the OTA `Command` object, which ALM
**disables by default** — most customers will not have it. Where it is
unavailable the conversion still completes and overwrites. The run records
`entity-lock-force-revoked` (revoked) or `entity-lock-not-cleared-proceeding`
(overwrote anyway), and each affected asset carries a note naming the holder.
The machine, ALM session id, lock time and last-active time appear only where
the `LOCKS` table is readable through the OTA `Command` object — the same
surface the revoke needs; without it the note names the user alone.

Overwriting takes the work of anyone still editing a locked asset, and
their ALM client may hold a stale copy afterwards — run conversions in an
agreed window with the project empty. See [alm_safety.md](alm_safety.md)
§ *The safety model*, item 9 (locks), for the full policy.

## Scanner risk flags (review, not blockers)

**Local filesystem analysis only.** Its scan flags elevated-risk feature areas
for human review: Keyword View dependencies, Active Screen dependencies,
recovery scenarios, Business Process Testing indicators, and interactive input
methods. These are warnings; they do not change the verdict. ALM project
analysis raises none of them, and the recovery flag in particular fires only
when a script line names a `.qrs` file and contains the word *recovery* — see
the recovery entry above.

The filesystem scan's construct checks (the edge-case catalog) read code, not
prose. A keyword inside a string literal — a `SectionStart` or
`Reporter.ReportEvent` description that mentions `RegExp`, `Checkpoint`
or `td://` in passing — and any comment (`'`, `Rem`, whole-line or trailing)
raise no finding. Three checks still look inside strings, because that is
where the construct is written: COM class names (ProgIDs such as
`Scripting.Dictionary`, `Scripting.FileSystemObject`, `WScript.Shell`,
`VBScript.RegExp`, `winmgmts:`) when the string is the argument of
`CreateObject`/`GetObject` or holds nothing but the ProgID; ALM links
(`td://`, `qc://`, `alm://`, `[ALM]`) anywhere in a string; and descriptive
programming values. The implicit-call review warning appears only on call
statements (`Foo a, b`, `Call Foo(a)`), never on `Dim`, `Set`, `Const`, `If`,
`End`, `Exit`, `For` or `On Error`.

The filesystem scan's resource references follow the same rule: a path is the
argument of a call that reads or writes a file, never a string that only looks
like a file name. A file name handed to your own helper function
(`LoadData "in.xlsx"`) is therefore not checked; only the file calls listed in
[remediation.md](remediation.md) blocker 7 are. A variable is followed only
within its own Sub or Function, to its last assignment before the call; the
scan does not follow branches, so if a path variable is set differently in two
`If` branches, the later assignment in the file is the one checked.
`Environment("TestDir")` is bound to the test folder in action scripts only.
Other Environment variables are resolved only from an environment file that
the same script loads with `Environment.LoadFromFile` and the scan can read; a
file loaded by another action, or variables defined in the test's own settings,
are not read, so paths built from them are review items
(`environment-variable-path`), never blockers.

## Supported Windows COM and WMI patterns

`CreateObject`/`GetObject` convert through a case-insensitive COM dispatch
wrapper. Validated patterns:

- `GetObject("winmgmts:")`, `InstancesOf("Win32_Process")`,
  `ExecQuery(...)`, `For Each` over WMI collections, `Process.Name`,
  `Process.ProcessId`, collection `.count`, `objProcess.Terminate()`
- `StrComp(left, right, vbBinaryCompare|vbTextCompare)`
- `New RegExp`, which converts to `CreateObject("VBScript.RegExp")`, and
  `CreateObject("VBScript.RegExp")` itself: `Pattern`, `Global`, `IgnoreCase`,
  `Multiline`, `Test`, `Replace`, `Execute` and `For Each` over its match
  collection, and `SubMatches`. String literals and comments that mention
  `New RegExp` are left as written. `New` of any other class, including a
  script's own `Class RegExp`, is not converted and is refused as converted
  output that is not valid Python; the filesystem scan reports it as a
  `converted-output-unparseable` blocker. The filesystem scan lists each RegExp line
  as a `language-regexp-com` review warning.

More complex WMI namespaces or broader COM object models should be reviewed
during sign-off.

## FileSystemObject coverage and restrictions

`CreateObject("Scripting.FileSystemObject")` converts to a COM-backed
Python equivalent. The converter handles the FileSystemObject and TextStream
members explicitly, including `OpenTextFile`, `CreateTextFile`,
`OpenAsTextStream`, `Read`, `ReadAll`, `ReadLine`, `Skip`, `SkipLine`, `Write`,
`WriteLine`, `WriteBlankLines`, `Close`, `FileExists`, `FolderExists`,
`CreateFolder`, `DeleteFile`, `DeleteFolder`, `CopyFile`, `CopyFolder`,
`MoveFile`, `MoveFolder`, `GetFile`, `GetFolder`, `GetSpecialFolder`,
`BuildPath`, `GetTempName` and `GetAbsolutePathName`.

Restrictions:
- Local Windows filesystem semantics are assumed; UNC, locked-file, and
  permission-sensitive flows need runtime validation.
- Encoding, sharing, and line-ending behavior should be validated for
  scripts depending on non-default text handling.
- The property-heavy object graphs `GetFile`/`GetFolder` return, binary
  workflows, stream seeking, and ADODB-based file handling remain outside the
  qualified path: they convert, but no run has validated them.

## OptionalStep handling

`OptionalStep.<object>.<action>` converts to an existence guard around the
action — `if <object>.exist(): <action>` — with an `else` branch that reports
*"Optional step skipped"* as an informational (`micDone`) node, so a skipped
optional step still leaves evidence in the run report.

`exist()` is called **with no argument**, which waits the test's object
synchronization timeout — the same wait VBScript's `OptionalStep` performs.
This matters: an optional step is commonly used to dismiss a dialog or click a
control that takes a moment to render, and the step is meant to *run* if the
object turns up inside that window. An instantaneous `exist(0)` probe would
skip it and still pass, turning a wait-then-act step into a silent no-op.
Earlier Phoenix builds emitted `exist(0)`, and a test converted by one of them
keeps it: re-converting a test preserves an action that is already Python as it
stands. To find them, search converted action scripts for `.exist(0):` followed
by an `else` branch that reports *"Optional step skipped"*. To fix one, change
`.exist(0)` to `.exist()` in the script, or restore the test to VBScript
(`uft-migrate restore`, see [alm_safety.md](alm_safety.md)) and convert it
again; a filesystem conversion can simply be run again from the VBScript source.
In the reference test set the affected tests finished in 1–9 s against 22–26 s
under VBScript, the difference being exactly the wait that had been dropped.

## Runtime parity

- **Local UFT execution is not a Phoenix feature.** `--run-uft` was removed
  when the AOM conversion path became canonical. The flag is still accepted
  purely so it can be refused by name — it fails the command (exit 2) rather
  than silently running nothing. To check a converted test locally, open it
  in UFT One and run it by hand.
- ALM Test Lab execution (CLI-only support tooling, `--run-via-alm`; the GUI
  never runs Test Lab) requires an **active interactive desktop session** on the
  execution host (GUI identification fails on locked/disconnected sessions) and
  report artifacts can vary by ALM/UFT patch level.
- A "Passed" Test Lab run whose report is missing expected actions is
  flagged `incomplete-execution` rather than trusted.

### Conversion can surface object-identification failures your baseline hid

**This is the one result most likely to be mistaken for a regression, so read
it before you compare a converted run against its baseline.**

A test whose object descriptors no longer match the application can *pass*
under VBScript and *fail* after conversion, having changed in no other way.
The failure is not introduced by the conversion — it was already there, graded
as a warning.

Measured on the reference test set, three tests failed after conversion against an
84/84 VBScript baseline. Their baseline runs look like this next to their
passing near-duplicates:

| | Duration | Final step | Graded |
| --- | --- | --- | --- |
| the three affected tests | **24–27 s** | `Replay Warning` | Passed |
| their passing twins | **2–4 s** | `Verification` | Passed |

24–27 seconds is the **object sync timeout** (`ObjectSyncTimeOut`, 20,000 ms
by default) plus overhead. Those runs sat waiting for an object they could not
find, gave up, logged a **Replay Warning** — and UFT still graded the run
**Passed**. After conversion the same condition is booked as a **Replay
Error**, which fails the run. The underlying cause was stale identification
data: the tests carried vendor-era window titles that no longer match the
installed application.

**How to find these before you convert.** In your baseline results, look for
runs whose duration is at or just above your object sync timeout and whose
step list ends in a `Replay Warning` on a step that is **not** an
`OptionalStep`, with no checkpoint or verification step. A test that genuinely
exercises its application finishes far faster and books a real verification.
Fix the descriptors first and your baseline becomes a true baseline.

**Do not over-read this.** It is not a general rule that the Python engine is
stricter. Other tests in the same project logged a `Replay Warning` at a similar
duration under VBScript and still passed after conversion. Those warnings came
from `OptionalStep` lines: under VBScript a skipped optional step is recorded as
a `Replay Warning` after the sync timeout has been waited out, which is intended
behavior (see *OptionalStep handling* above). The tests that failed logged
their `Replay Warning` on a mandatory step. The grading difference itself is UFT
engine behavior that Phoenix does not control; what is actionable is the
detection method above.

### A source helper that scans every process runs slower after conversion

A VBScript helper that walks the **whole** process table — a "close process by
name" helper that calls
`GetObject("winmgmts:").InstancesOf("Win32_Process")` and reads `.Name` on every
returned object — adds seconds to every call once converted. Nothing fails and
no step result changes; the run is simply slower.

Measured on the reference test set, the same 84 tests on the same host, VBScript
baseline against the converted tests: the six tests that call such a helper
once or twice each ran **6–15 s slower per run** (+15 s, +12 s, +10 s, +8 s,
+7 s, +6 s), roughly 4–12 s per call, where their whole VBScript runs took
1–8 s. The added time sits between the run's `Start Action` node and its first
reported step, and the cost grows with the number of processes on the machine.

Two controls locate the cost in the loop rather than anywhere else: tests that
**link** the same function library but never call the helper showed no change
(so it is not library loading), and tests calling a sibling copy of the helper
that asks WMI for the process **by name** —
`ExecQuery("Select ... from Win32_Process where Name = '<exe>'")` — showed no
change either. The cost therefore sits in the enumeration: one property read
across a COM boundary for every process on the machine.

The conversion is faithful: it carries whichever form the source library has.
If the run time matters, change the **source** helper to the filtered query
before converting, and the cost disappears.

### Run time on UFT 26.1 and 26.3

The same 81 tests, the same host, final runs: the VBScript originals took
979 s, the converted tests 1,076 s on UFT 26.1 and 1,149 s on UFT 26.3. Most of
the difference from VBScript is the process-scanning helper above. On short
tests UFT 26.3 adds about 0.6 s per test over 26.1; the cause is not isolated.

### UFT's Debug run mode slows converted tests far more than VBScript ones

UFT's run mode (Tools > Options > GUI Testing > Test Runs) costs a Python test
for every line it executes, and Debug mode costs the most. Measured on UFT 26.1
with one framework-style SAP/Web test, on the same host and the same day: the
VBScript original ran in 108 s in Debug mode and 57 s in Fast
mode; the converted test ran in **876 s** in Debug mode and **80 s** in Fast
mode. Every step passed in all four runs. The converted helpers that only
build strings or ranges took up to 1.8 s a call in Debug mode. Run converted
tests in Fast mode, and keep Debug mode for debugging. UFT's Python engine on
that machine was CPython 3.14 (32-bit), and it gave the action its test objects
as pywin32 COM objects.

### Reading a member: a method is called, a property is read

In VBScript, `x = obj.Member` calls `Member` when it is a method and reads it
when it is a property; Python would hand back the method itself. Since 1.6.0
every such read in converted VBScript goes through Phoenix's
`_phoenix_prop(obj, "Member")` helper, which calls a method and returns a
property's value, including a value that is itself an object. This covers
`iRows = Browser(..).WebTable(..).RowCount`,
`r = DataTable.LocalSheet.GetCurrentRow`, `n = DataTable.GetSheetCount`,
`tmp = oFSO.GetTempName` and `c = oFolder.Files.Count`, whatever holds the
object (a UFT test object or global, a COM object, a variable, an object
another action or a library set up). A read of `Type` or `Filter` with no
arguments goes through `_phoenix_call` the same way, so `oFile.Type` and
`oRS.Filter` are read as properties and `Reporter.Filter` works whether UFT
exposes it as a property or a method. `WinEdit(..).Type "abc"` is still a call.

What is left as written: Phoenix's own names, VBScript's `Err` object, a
member that is called or followed by another member, and the UFT properties
documented to hold an object (`.Object`, `.LocalSheet`, `.GlobalSheet`,
`QCUtil.CurrentTest` and the like).

How the helper tells a method from a value was checked against pywin32's COM
objects, Windows' own FileSystemObject, RegExp and XML objects, and objects that
bind methods the way UFT's Python engine was measured to (as bound methods). It
was not run inside UFT. The helper treats a COM object as a value and calls
everything else that can be called. If a converted step fails reading a member
with an error such as "missing required argument" or "Invalid number of
parameters", report it with the line: UFT exposed that member in a form these
checks did not cover.

An action that is already Python (one an earlier Phoenix release converted,
re-converted from ALM, or a UFT Python test) is not changed this way, because in
Python a member read without parentheses is meant as a reference. To get the
1.6.0 conversion of such an action, convert it again from its VBScript source.
Two exceptions apply to members named like a UFT method (`Exist`, `Click`,
`Type`, `Filter` and the others Phoenix's method list holds, plus Custom UFT
Methods), because UFT's pre-execution check refuses an action that names a test
object method without calling it, and the run's validation fails it:

- written alone as a statement (`WpfWindow("W").Activate`), the member is
  called;
- used as a value: passed as an argument (`Reporter.ReportEvent(micPass, "x",
  Browser("B").Exist)`, `print(oFile.Type)`, `retry(Button.Exist)`), written
  inside an f-string's `{...}` (`f"type={oFile.Type}"`), assigned
  (`ok = Browser("B").Exist`, `cb = p.terminate`), put in a list or a dict,
  returned, tested by `if` or used as an operand, it is read through
  `_phoenix_arg`. The name alone cannot say whether it is a test object
  method, a COM property or a method of the action's own Python objects, so
  `_phoenix_arg` decides when the test runs: a method of a COM object is
  called, as VBScript calls it (UFT's Python engine gives test objects as COM
  objects, so a test object method is one); any other method is passed as the
  method itself, as Python passes it; and a property's value, including a value
  that is itself an object, is used as it is.

A consequence to know: a test object method passed **by reference**, for code
to call later (`retry(Browser("B").Page("P").WebButton("Login").Exist)` where
`retry` calls what it is given), passes the method's **result**, as VBScript
does, so `retry` receives `True` or `False` and fails when it tries to call it.
Pass a function instead: `retry(lambda: Button.Exist())` is kept as written. A
method of the action's own Python objects keeps its reference even when its
name is in the list: `iter(f.readline, '')`, `hooks.append(p.terminate)`,
`threading.Thread(target=w.run)`, `callable(btn.Close)`, `cb = p.terminate` and
a data attribute such as `x = r.output` do what they did before the
conversion.

A name Phoenix writes inside an f-string's `{...}` uses the quote the f-string
does not, so the action also compiles on Python versions before 3.12, with one
exception: inside an f-string nested in another f-string when the two already
use both quote characters (`f"{f'{obj.Type}'}"`), no quote is left, and that
line needs Python 3.12 or later. UFT's Python engine on the machine these
measurements come from is CPython 3.14 (see the Debug run mode section above),
where this does no harm (UFT 2026.3, Python 3.14.0, 32-bit: the nested form with
a validator-flagged member, `f"{f'{w.Close()}'}"`, is written through `getattr`
and runs). A debug field (`f"{oFile.Type=}"`) prints the text
Phoenix wrote, `_phoenix_arg(oFile, 'Type')=`, before the value.

A member inside a `match` statement's case pattern (`case oFile.Type:`) is a
value Python compares, not a call: it is left as written, and neither the
analysis nor the run's validation reports it.

A statement that only names a variable (`CleanUp` with no parentheses), or only
names a member that is not in the UFT method list across several lines, is not
changed: Python does nothing with it and the conversion cannot tell whether a
call was meant. The analysis reports it as `converted-output-uncalled-method`
on its line, and the run's validation fails the action the same way.

An action that UFT recorded in Python, or that a person wrote in Python, ran in
UFT as it stands, and the conversion keeps it as written. It changes only:

- UFT's Active Screen markers (` @@ script infofile_;_ZIP::ssf1.xml_;_` at the
  end of a recorded step), which UFT removes before it runs the line, whatever
  text a marker holds;
- the UFT method names described above, and a UFT utility statement written
  alone (`ExitTest`, `ExitAction`, `ExitRun`, `Randomize` and the other
  `Exit...` statements), which is called (`ExitTest()`) unless the action
  binds that name itself; inside a string such a name is text;
- the helper those calls need (`_phoenix_arg`, `_phoenix_call`,
  `_phoenix_setitem`), put at the top of the action but below its docstring
  and its `from __future__` imports, which Python accepts only at the start of
  a module, so the action's `__doc__` is its own. When the action binds at
  module level a name such a helper uses (`type = "Gold"`), the helper reads
  the builtin through Python's `builtins` module, and no name of the action is
  renamed. Converting the result again gives the same text. When a statement
  follows the last `from __future__` import on its line after a `;`
  (`from __future__ import annotations; x = r.output`), that line is split in
  two at the `;`, which Python reads the same way, so the statement runs after
  the helper it may call. A docstring followed on its own line by `;` and code
  (`"""Login."""; x = r.output`) is not one Python can keep with code put
  below it: the helpers go above it, and the action's `__doc__` is then not
  that docstring, as with earlier releases. The library-binding prelude and
  the main flow's library publication go below a docstring and a future
  import the same way;
- every member UFT 26.1's pre-execution check keys on, whatever the object it
  belongs to: a method of the Windows FileSystemObject or of the TextStream it
  opens (`OpenTextFile`, `ReadLine`, `Close` and the other names in the
  FileSystemObject section above), called or only named, is read through
  `getattr` (`fso.OpenTextFile(p).ReadLine()` becomes
  `getattr(getattr(fso, "OpenTextFile")(p), "ReadLine")()`, and `m =
  fso.OpenTextFile` becomes `m = getattr(fso, "OpenTextFile")`), and a
  `.Value` assigned with `=` (`oDesc("micclass").Value = "Link"`,
  `oDesc.Item("x").Value = v`) is assigned through `setattr`. That check reads
  the action's text and stops an action whose text names such a method after a
  dot, or assigns such a `.Value`, before its first step, whatever the object
  is, so `Browser("B").Close()` is written `getattr(Browser("B"), "Close")()`
  too; `getattr` and `setattr` do exactly what the written member access
  does. A test converted from VBScript is written the same way
  (`fso.OpenTextFile(p).ReadLine()`, `oDesc.Item("x").Value = v` and
  `WpfWindow("W").Close()` included), and so is the conversion's own earlier
  output when it is converted again, so both give the same text. The
  assignment `x.Value = value` computes `value` before it looks at `x`; when
  the value runs code (a call, a member or item read), `setattr` is written
  after the value is bound first (`[_value := (value), setattr(x, "Value",
  _value)]`, with a name the action does not use), so the order of the calls
  is the source's. The same holds when the receiver holds a call and the value
  reads a name (`o.Item(F()).Value = n` in a Python action: `F` may change
  `n`). In a test converted from VBScript, a bare variable or an element of one
  (`arr(0)`, `arr(i)`) is read after the receiver's call (measured with
  cscript), so it is written as it stands; a
  value with an operator, a call or parentheses is read first and bound.
  An element of a parameter or another value whose kind the conversion cannot
  see (`a(i)`, `rows(0)(i)`, written `vb_element(...)`) is either an array
  element or a call, and VBScript orders the two differently (measured with
  cscript): the index expressions are evaluated first, in source order; an
  array's element is then read after the receiver's call, and a function's or a
  Dictionary's default member is called before it. The converted line binds the
  indexes first and makes that choice when the test runs (`vb_element_is_array`).
  UFT 2026.3 passes the bound form to its validator and sets the value
  (measured: `micclass=[WinButton]`). The same order holds for an array
  element that is assigned when its index holds a call (`a(F()) = b(i)`,
  `grid(1, F()) = i`, a parameter array `p(F()) = q(i)`): the indexes of the
  value, then those of the target, are evaluated first, and a bare variable or
  an element is read after them (measured with cscript). The converted line
  writes those steps one after another (`_element_index1`, `_element_key1`),
  and a parenthesised value, an expression or a call keeps its form. An index
  that calls only VBScript functions (`a(UBound(a)) = x`, `a(CInt(n)) = b(i)`)
  runs no code of the test, so that line keeps its form too; an index that
  calls a Function or Sub of the test (also one named like a VBScript
  function), a method, or a VBScript function around such a call
  (`a(CInt(F())) = b(i)`) is written in steps. When the action binds the name `getattr` or `setattr`
  itself, in any function or at module level, the conversion reads Python's
  own through the `builtins` module.
  Kept as written: an augmented assignment (`oDesc("t").Value += "b"`, which
  `setattr` would make read the object twice) and an annotated one
  (`x.Value: str = v`), a member in a `match` case pattern, and Python's own
  lower-case methods (`f.close()`, `f.read()`), which are not these members.
  Measured on UFT 2026.3 (Python 3.14.0, 32-bit): `o.Value += "b"`,
  `o.Value: str = "c"` and `case o.Value:` on a plain object pass UFT's
  pre-execution validator and run correctly, so they are neither rewritten nor
  reported.
  Kept as written and reported by the analysis for that test, as the run
  refuses it (`converted output names the member '.ReadLine' at source
  line N`): a member inside a self-documenting field (`f"{f.ReadLine()=}"`,
  which prints the text written in the field, so the text is not changed), an
  assignment with several targets (`a.Value = b.Value = v`), a target in
  parentheses, a target list. Write these as a call of `getattr`/`setattr`
  in the test, or take the member out of the field;
- a form feed in the action's code (outside strings and comments), which
  Python reads as white space, is written as the white space it stands for.
  A form feed inside a string or a comment is kept. A form feed, vertical tab
  or file, group or record separator (`\x1c` to `\x1e`) typed into a bytes
  literal is written as its escape (`b"\x0c"`), which is the same value; in a
  raw bytes literal (`rb"..."`), where an escape would not be one, it is kept
  as written.

Nothing else is changed in it: names that are VBScript functions (`time`,
`date`, `now`, `int`, `join`, `split`, `rnd`), a `+` next to a string, names
spelled like UFT's objects (`page`, `browser`, `setting`), soft keywords used
as names (`match`, `case`), a `try` block around `import win32com.client`, the
pad-or-truncate idiom `(lst + [None] * (n))[:n]`, a function of the action's
own named like a Phoenix helper (`def Trim(text):`, `def set_parameter(name,
value):`), a `# VB:` comment, a call to `VBConcat` or another helper that a
linked library defines, and characters such as U+2028 inside a string all keep
the meaning Python gives them. A Python action is told apart from Phoenix's
own earlier conversion of VBScript by text only that conversion writes: a
helper block it put on top whose name only Phoenix uses (such as
`_phoenix_vb_str` or `_vb_int`), one of its helper classes, its COM `try`
block, one of its private imports (such as `import math as _phoenix_math`) or
bindings, or Script Preservation's `# --- Converted Python ---` banner. A
helper with a public name (`def VBConcat`, `def IsNull`, `def Array`) is not
told apart this way, even when its code is exactly Phoenix's: someone porting
VBScript by hand writes the same code. Neither are the helpers the conversion
also gives Python that was Python from the start (`_phoenix_arg`,
`_phoenix_call`, `_phoenix_prop`, `_phoenix_setitem`), whatever release wrote
them; an action that has only those gets them as this release writes them,
and its own lines are kept as written. Re-converting an earlier release's
conversion of VBScript whose only helpers have public names keeps those
helpers as that release wrote them, and the whole action as written, so it
runs as it ran before; to have this release's helpers, convert the action
again from its VBScript source. The paragraphs below describe what
re-converting Phoenix's own earlier conversion changes.

Such an action is refreshed as a whole: the conversion cannot tell a line
Phoenix wrote from a line someone added to it later, so an added line is
read as Phoenix's text too. In an earlier conversion that someone edited,
`import time` is refused as a line that does not parse, `int(-2.5)` becomes
`VBInt(-2.5)` (-3, as VBScript's `Int`), an imported `join` becomes VBScript's
`Join`, and a `+` next to a string becomes VBScript's `&`. Keep such edits in
a separate action or a function library, or convert the action again from
its VBScript source.

When re-converting Phoenix's own earlier conversion, a statement that spans
several lines (a triple-quoted string, brackets left open across lines, a
backslash continuation) keeps its text as written, and a line that ends inside
a triple-quoted string keeps its trailing spaces; only the identifier renames
every line gets, and the calls described above, are applied to it. The
backslashes in an already-Python action's strings are kept as written. A `+`
next to a string is read one element of an argument list, a tuple or a list at
a time (`log("row " + n, "x")` keeps two arguments), and a conditional, a
comparison, a lambda, a comprehension or a keyword argument is kept as written.

Python is case-sensitive, so in an action that is already Python no name is
changed to another case: `browser = Browser("B")`, `row = Row()` and
`login = Login("a")` keep both names. In Phoenix's own earlier conversion the
only identifier rename is for a name the action binds at module level and spells exactly like a Python keyword
or a builtin that Phoenix's helpers call (`str`, `type`, `len`, `format`,
`list` and the like), because Phoenix's helpers would find that binding instead
of the builtin: the action gets `str_vbs` wherever it wrote that name, inside an
f-string's `{...}` too (`f"card {type}"` reads the action's variable, not the
builtin). A debug field keeps the text it prints: `f"{type=}"` still prints
`type=` before the value. `Str` or `Type` is not renamed (it shadows nothing),
and neither is a name bound only inside a function, such as a parameter
`def f(str)`. Two uses of such a module-level name are renamed with it although
they are not the variable: a keyword argument of that name in a call
(`dict(type=type)` builds the key `type_vbs`) and a class attribute or method of
that name (`class Card: type = "x"` then has no `type`). The analysis does not
report these; rename the module-level variable in the source if the action does
either.

Members that are spelled like Python keywords (`xmlDoc.async = False`,
`oRe.global = True`, `DataTable.import "x.xls"`) are written with a capital
first letter (`xmlDoc.Async`, `oRe.Global`, `DataTable.Import`): Python does not
allow the keyword after a dot, and COM finds members whatever their case.

### A failing step ends the action

When a step fails in a converted test — its object cannot be found, say —
UFT's Python engine raises an error and the action stops at that line. The run
report shows one `Replay Error` and a `Run Error` traceback naming the line.
The VBScript original, run the same way from Test Lab, reported the failure
and carried on, so every later step that depended on the missing object failed
and was reported too. The verdict is the same, Failed; the converted report is shorter
and the failed run faster. Measured on the reference test set: a login test whose
window was missing failed in 22 s after conversion, with one failed step
reported, and in 106 s before, with four.

Steps that pass are unaffected. But the steps after a failure, in that action,
no longer run: if the source relied on them — closing an application at the end
of the action, for example — the next test can find that application still open.

## Version-controlled ALM projects

Version-control support is **implemented** and needs no configuration:
versioning is detected automatically per asset; a pre-existing
checkout — another user's, or a stale one of ours — is undone first,
reverting the server working copy to the latest checked-in version (which is
what gets converted); check-in happens **only after post-upload verification
passes**; any failure after check-out abandons the checkout so the server
keeps its last checked-in version; and Python function-library resources
(`.pfl`) are checked out and checked in too, though each is checked in as
soon as its content lands — before the test's own verification — so a
failed test or an abort rollback does not revert a replaced library (its
previous version stays in ALM version history). Undoing another user's
checkout requires the connected ALM user to hold the "Manage
checkouts"-equivalent permission — without it the asset fails as "Version
control blocked" (`vc-blocked`).

The basic path — check out, convert, verify, check in as a new version — has
been run against a live version-enabled project, for tests without linked
function libraries. Undoing another user's checkout, the missing-permission
`vc-blocked` failure, abandon-on-failure, and check-out/check-in of function
library (`.pfl`) resources including `PhoenixVBRuntime.pfl` have unit coverage
only. Validate them on a **copy** of a version-enabled project before a
production wave.

## Crash recovery (ALM upload conversions)

A whole-project ALM upload conversion recovers from a native crash of its own
process: a crash supervisor records it, keeps the evidence and starts the
conversion again, and the new attempt restores any test the crash left changed
from the copy the conversion wave froze before changing it
([advanced_troubleshooting.md](advanced_troubleshooting.md) §9). Its limits:

- **Only upload conversions are supervised.** An analysis (Standard or Deep), a
  gate rehearsal (`--upload --dry-run`), a filesystem conversion and the
  Migration Console itself are not: a native crash ends them with no result,
  and you run them again.
- **A filesystem conversion retries a test UFT One failed on, not a crash of
  its own.** When UFT fails while the conversion reads or builds a test (a
  license check, a COM or WCF fault, a property UFT answers late), the
  conversion closes UFT and converts that test again, up to twice, if nothing
  was written for it; a test UFT fails on every attempt is refused as a UFT
  tooling failure. A fault is told apart from a refusal of the test by what
  UFT and COM said (UFT dying in the middle of a call, a lost or busy
  connection, a license check, a property UFT answers late), never by the
  names of the test, its folder, actions, repositories or libraries, even
  where UFT's message repeats one of them. A
  failure in which UFT's words name nothing of that kind (a test UFT cannot
  open, a shared repository that is not there) is refused once. A hang of UFT
  is not cut short: stop the conversion, close UFT and run it again.
- **Recovery has a budget.** The third crash while the same test is in flight,
  the wave's crashes reaching its crash budget, or the second crash in a row
  outside any test ends automatic recovery: the wave is aborted and what it
  wrote is rolled back (a wave with nothing to roll back is just closed), and
  the test in flight, if any, is reported `process-crashed`. It is not retried
  further. The wave's crash budget is 6 plus 2 % of the tests it has begun
  converting, rounded down (7 at 50 tests, 8 at 100, 12 at 348, 106 at
  5,000). A wave an earlier version of Phoenix opened keeps a fixed budget of
  6.
- **Planned restarts have a limit too.** When its memory runs high, the
  conversion process restarts itself between two tests. That is no crash and
  uses no crash budget ([troubleshooting.md](troubleshooting.md), *The
  conversion process restarted itself to free memory*). One launch of the
  conversion makes at most 100 such restarts, at least 25 finished tests
  apart, so the limit cannot be reached below 2,500 tests in one launch. A
  restart needed after the 100th is not made: the conversion stops with
  `planned-restart-limit` and the wave open, and running it again with the
  same inputs continues it.
- **Finish an open wave with the version that opened it, or a newer one.** An
  earlier version (1.3.0, for example) applies a fixed budget of 6 to every
  wave. Continued with it, a wave a newer version said it would carry on can
  be aborted and rolled back at its next launch. During a validation, keep
  each run folder on one version.
- **An interrupted rollback is not finished automatically.** If the conversion
  process crashes or is stopped while it rolls a wave back, the wave stays open
  and every later conversion in that run folder stops, naming each test still
  to restore and its `uft-migrate restore … --wave` command. Run them by hand,
  callers first.
- **A rollback, automatic or by `restore`, still puts back only the test's
  files and action rows.** A rolled-back test keeps its relation to the
  converted `.pfl` and to `PhoenixVBRuntime.pfl` instead of its original
  `.qfl`; replaced `.pfl` content, `PhoenixVBRuntime.pfl` entries and action
  owners the conversion created stay as they are
  ([alm_safety.md](alm_safety.md) § *What a restore does not undo*).
- **Crash recovery checks test payloads only.** It does not check or repair a
  function-library (`.pfl`) or `PhoenixVBRuntime.pfl` write that a crashed
  attempt was making. The bytes each write replaced are kept per conversion
  wave under `alm_aom_work\alm_rollback\resources\<wave>\<test id>\`. Library
  writes leave no journal record, so an unfinished wave that replaced a
  library but has not written any test yet counts as one that wrote no test
  when a launch with other inputs closes it (its messages say *wrote no test
  to ALM* for that reason).
- **Older copies are pruned.** When a new wave starts, the test and library
  copies of older waves that are finished and settled are deleted, except the
  newest one's that wrote a test; `restore --wave` cannot use a deleted copy.
  The first-sight copies (`alm_rollback\test_<id>_source`) are kept. Crash
  evidence under `crash_recovery\` is kept for the newest two finished waves
  that wrote a test. A wave that wrote no test, such as a launch the pre-flight
  gate refused, counts toward neither, even if it replaced a function library:
  library writes are not journaled.
- **Stopping the conversion is not a crash.** Cancel in the console, Ctrl+C,
  or a process ended from outside is never relaunched and rolls nothing back.
  The wave stays open: run the conversion again with the same inputs to
  continue it. A launch with other inputs closes it if it has not written any
  test, and is refused otherwise until the wave is closed with
  `restore --abandon-wave`.
- **After the console is closed and reopened**, Convert Project needs a fresh
  Analysis before it continues an unfinished wave, as before any conversion.
- **The Windows evidence depends on the machine.** Event Viewer entries and
  `Report.wer` appear where Windows Error Reporting is enabled; a crash dump
  only where WER *LocalDumps* is configured; and none of them where a
  just-in-time debugger is set to attach automatically.
