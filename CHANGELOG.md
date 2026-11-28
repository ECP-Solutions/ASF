# Changelog

All notable changes for ASF. This file combines the release notes from the project's releases.

## [Unreleased]

- **Fixed**
    - **Objects: `obj[key]` reads** — reading an object with brackets and a text key (`o['a']`, `o[k]`) gave nothing: the VM turned the key into a number before it looked at the object. It now reads the key as text, as `obj.key` and `obj[key] = v` use it, with one lookup; a missing key is undefined. Numeric keys (`o[1]`) work as before.

- **Added**
    - **Objects: `size` as a property** — `obj.size` reads the number of keys, as `obj.size()` does, where it gave nothing; an object's own `size` key or method still wins.

- **Changed**
    - **Objects: faster with many keys** — an object (`ASF_Map`) searched its keys one by one, so an object used as a dictionary cost the square of its size to build or read: 4,000 keys took 14 s to build in LibreOffice, 27 s with a `forEach`. From 16 keys on, an object now also keeps a hash table, and its methods (`keys`, `values`, `entries`, `forEach`, `map`, `filter`, `some`, `every`, `merge`, spread, equality) walk it by position instead of searching for each key again: the same 4,000 keys take 2.7 s and 3.8 s, and `forEach`, `filter` and `values` over 1,000 keys take 1.4 s instead of 3.6 s. Small objects keep their search key by key and the inline cache of property reads. Each key's hash is computed once and kept, so the table grows without hashing the keys again; the compiler hashes the keys a program names (`o.total`, `o.add()`), and the VM hands that hash to the object (`ASF_Compiler.ConstantHashes`, `ASF_Map.GetHashed` and `SetHashed`). After [cristianbuse/VBA-FastDictionary](https://github.com/cristianbuse/VBA-FastDictionary)'s design, in plain VBA: no memory APIs, so it runs alike on Windows, Mac and LibreOffice.
    - **LibreOffice: one `ASF_Map`** — the LibreOffice edition ran a hand-written copy of `ASF_Map`, since LibreOffice can't resize an array inside a `Type`. `ASF_Map` now keeps plain arrays, and the LibreOffice edition runs `src/ASF_Map.cls` itself, so every test runs the code Excel runs; the copy stays for ASF 3's version benchmarks only. `GetValue` is a `Function` rather than a `Property Get`, which LibreOffice got wrong.
    - **Benchmarks** — `test/AsfBench.bas` gets two workloads with an object of 1,000 keys.

## [v4.1.2] - 2026-11-22
https://github.com/ECP-Solutions/ASF/releases/tag/v4.1.2

The Python add-in updates itself from this release on: an add-in of v4.1.1 or earlier is replaced by hand once. `ASF.xlam` gets the new Python group and Python updates when it is built again (`build.ps1`).

- **Added**
    - **Python add-in: updates** — when Excel loads it, at most once a day, the add-in looks for a newer release on GitHub, in a process of its own: the setting `PythonUpdates` is `check` (the default: it asks first; after No, it asks again a week later), `auto` (it installs and says so) or `off`. **About Python** (Yes), the version button of Python studio (with the download's progress) and the new command `AsfPyUpdate` check when asked. An update must match the SHA-256 GitHub publishes for the asset (or a `SHA256SUMS` asset), be a DLL of Excel's bitness and carry the release's version; it then takes the `.xll`'s name, the old file renamed to `.old` (Windows allows that for a loaded DLL) and deleted by the new add-in when Excel next loads it. Where the add-in's folder can't be written to, the update is saved to `%LOCALAPPDATA%\ASF\updates` with a message saying where to copy it. `PythonUpdateSource` names a copy of the releases instead of GitHub's. Python studio's Packages lists **From the previous Python** after an update: the packages the old Python has and the new one lacks, to install again, and the old Python to remove. The add-in carries its version (ASF's, from `src/ASF.cls`): in its file, which the updater reads, in its Windows version information, in the log and in `py.startInfo`. The updater is `excel/python/xll/studio/update.py`, standard library only, so it runs with `PythonVenv`'s Python too.
    - **Python add-in: help as you type** — Excel shows no arguments for an add-in's functions as a formula is typed; the add-in now shows a tooltip under the caret for the Python folder's functions: the signature with the current argument in bold (optional ones in `[ ]`, Windows' list separator), the description, and the current argument's. It also shows the one function a typed name starts, beside Excel's list, and inside `PY_CALL("module.function", ` the exported function's arguments. The add-in reads the formula being edited with `LPenHelper` (`XLCALL32.DLL`) on a timer of Excel's main thread; `boot.tip` parses it (texts, sheet names, array constants, structured references and nested calls skipped). Argument help comes from the docstring (`Args:`/`Parameters:` sections, `:param:` lines) or the type hint, and Insert Function's argument boxes now show it too, where they showed the argument's name. `PythonTips` set to `off` turns the tooltip off. The examples' statistics functions and the studio's new-module template describe their arguments.
    - **Python studio** — **Python studio** on the ASF tab (the Python add-in's command `AsfPyStudio`) opens a window to write the modules of the Python folder: an editor with Python highlighting, completions and signatures (jedi), problems as you type (syntax errors and pyflakes's warnings), tabs, and Save that reloads the folder in Excel; Run in Excel; the worksheet functions, macros and exported functions the folder gives Excel; a console apart from Excel; and a package manager (suggested packages, PyPI lookup, install, upgrade, remove, live pip output). It runs on the add-in's own Python, which now has jedi, parso and pyflakes too, serves its page on 127.0.0.1 to that window only, and shows in an app window of Microsoft Edge. Its Files pane opens the Python folder in Explorer. The add-ins are 45.5 MB (64-bit) and 27.4 MB (32-bit).
    - **Python updates: a place of their own** — **Python updates** on the ASF tab opens the new **Add-in** page of Python studio (the gear on its left; the version at its top right opens it too): the add-in's version and the latest release, **Check for updates**, **Install** with the download's progress, what Excel does when it starts (`PythonUpdates`: ask, install, don't look), the tooltip on or off (`PythonTips`), and the add-in's file, its Python and its logs, to open. The studio writes the settings where the add-in reads them. `AsfPyStudio` takes the page to open (`Application.Run "AsfPyStudio", "addin"`). With `PythonVenv`, which has no studio, **Python updates** asks in message boxes.
    - **Examples: Python in Excel** (`examples/python-in-excel`) — modules for the Python folder and a workbook that uses them: statistics with numpy (z-scores, outliers, trend, seasonal forecast, moving average, histogram), tables with pandas (describe, group totals, pivot, query, join, top rows, correlation, a table kept as a handle), finance (loan schedule, growth rate, an asynchronous Monte Carlo simulation), text (names, accents, fuzzy matching), macros through `xl_app()` (summarize the selection, import a CSV, fit the columns), scripts to run from Python studio, and an ASF script calling Python. `tools/check.py` runs every function through the add-in's `boot.py`, also in CI.

- **Changed**
    - **Excel add-in: one Python group** — with Python studio, the ASF tab keeps one Python group: **Python studio**, **Python console**, **Python settings**, **Python updates** (above) and **About Python**. **Run Python script**, **Python macros**, **Reload Python**, **Python packages** and **Python folder** are gone, as the studio does each (Run in Excel, Functions, Save and Reload Excel, Packages, the folder button). The add-in's commands `AsfPyRunScript`, `AsfPyMacros`, `AsfPyReload` and `AsfPyPackages` stay for `Application.Run`.

- **Fixed**
    - **Python studio: macros run in Excel** — a macro's ▶ asked for its arguments and showed its result in the studio, and Excel, with any dialog of the macro, stayed behind it. ▶ now runs the macro in Excel as its users see it: Excel comes to the front, Excel's input box asks for each argument, and Excel's alert shows the result or the error (the new command `AsfPyRunMacro`, which VBA can run too); the studio's Output keeps the whole result or the traceback. Shift+▶ types the arguments in the studio. Bringing Excel forward from the studio's background process now works: Windows lets only the program in front do so, so the studio shares that program's input while it brings Excel forward, then tries an input event of its own and the switch Alt+Tab makes, and says when Windows still keeps Excel behind.
    - **Python studio: its dialogs** — the studio asked and confirmed with the browser's own `prompt`, `alert` and `confirm`, which its app window may not show: a new module's name, closing a file with changes, removing a package, the update. It now asks in dialogs of its own page.
    - **Python studio: running macros** — ▶ ran a macro without arguments and showed only what `Application.Run` returned, so `check_macro(a, b)` failed and said `-2146826273`. It now asks for the arguments (typed as in a cell, remembered per macro), shows the result in a box and the Output panel, and for a failed macro `#VALUE!` with Python's traceback, which the new command `AsfPyLastError` gives (VBA can ask it too). **Bring Excel to the front** shows a macro's own dialogs, such as `xl_app().InputBox` or a message box over Excel, where the studio's window hid them. A macro Excel doesn't know is Excel's message, not "Excel isn't reachable". `checks.py` gets `check_dialogs` (an InputBox, then a message box), and the Excel checklist a step that runs it and `check_macro` from the studio.

## [v4.1.1] - 2026-11-22
https://github.com/ECP-Solutions/ASF/releases/tag/v4.1.1

- **Added**
    - **Python add-in: its own Python** — `asfpy64.xll` and `asfpy32.xll` carry CPython 3.14.10 of their bitness, with pip (python.org's build, pinned with its SHA-256 in `excel/python/xll/runtime.json`), and unpack it into `%LOCALAPPDATA%\ASF\runtime` the first time Excel loads them: no Python to install and no venv to make. **Python packages** on the ASF tab (the add-in's command `AsfPyPackages`) opens a console window with pip for that Python. The setting `PythonVenv` is now optional: it names another Python to use instead.
    - **Python add-in: packages included** — the add-in's own Python comes with numpy 2.5, pandas 3.1 (64-bit only: pandas publishes no 32-bit Windows build for Python 3.14), openpyxl 3.1, pywin32 312 (for `xl_app()`), python-dateutil and tzdata, pinned with their SHA-256 in `excel/python/xll/runtime.json` and installed at build time so pip can upgrade or remove them. The add-ins are 41.6 MB (64-bit) and 23.5 MB (32-bit); the unpacked Python, 125 MB and 75 MB.
    - **Excel add-in: Python buttons** — the ASF tab's Python group becomes two, after the Python add-ins of other projects: **Python** (**Run Python script**, **Python macros**, **Reload Python**) and **Python setup** (**Python settings**, **Python packages**, **Python console**, **Python folder**, **About Python**). Run Python script runs a `.py` file in Excel's Python and shows what it printed; Python macros lists the `@xl_macro` functions and runs one; Python settings shows and changes which Python runs, the Python folder and `PythonAccess`; Python console opens the add-in's Python at its prompt in a console window apart from Excel, with `pip("...")` and the Python folder importable; About Python shows the loaded add-in, its Python, the settings, the start-up and the log. The Python add-in gets the commands `AsfPyRunScript`, `AsfPyMacros` and `AsfPyConsole` for them, and `py.startInfo` names the Python that runs.

- **Changed**
    - **Python add-in: 2,000 slots** — the add-in registers up to 2,000 worksheet functions, where it registered 1,000 and an alert named the functions beyond them.
    - **Python add-in: tests** — `excel/python/tests` holds them by kind: `unit` (`boot.py` alone), `fakehost` (the add-ins driven by a stand-in for Excel; without arguments it runs each with the Python it carries) and `excel` (the checklist for Excel, `AsfPyChecks.bas` with `AsfPyTest`, and `checks.py`, which were `spike/AsfPySpike.bas` and `spike/spike.py`; their functions are now `check_*`). The checklist also checks which Python runs and that pip is there. `tests/excel` holds the add-ins built with their Python.

## [v4.1.0] - 2026-11-20
https://github.com/ECP-Solutions/ASF/releases/tag/v4.1.0

- **Added**
    - **Python add-in for Excel** (`excel/python`) — `asfpy64.xll` and `asfpy32.xll`, for 64-bit and 32-bit Excel for Windows, run the Python of a venv (3.11 or later, of Excel's bitness) inside Excel, isolated from the environment and with a pinned import path. The functions of the Python folder (`%APPDATA%\ASF\python`) marked `@xl_func` become worksheet functions, with their docstrings in Insert Function, type hints for their arguments (`int`, `float`, `str`, `bool`, `list`, `date`, `datetime`) and the flags `volatile` and `thread_safe`; `PY_CALL("module.function", ...)` calls those marked `@export`, and only those. A Python exception gives `#VALUE!`, and **Why this error?** shows it with its traceback. `Application.Run "AsfPyReload"` imports the folder again without restarting Excel. VBA gets `py` (`py.call`, and `py.module` at level 2) for ASF scripts. Checked in 64-bit Excel 16.0, and in a stand-in for Excel (`tests/fakehost.c`) in both bitnesses.
    - **`InjectHostObject(name, obj)`** — an object the host trusts, which stays an object while `AppAccess` is off (`InjectVariable` makes it its type name then). Only VBA calls it; scripts reach the object and what it hands out. The Excel add-in gives the Python add-in's `py` to the library scripts that ask for it this way.
    - **Excel add-in: Python in library scripts** — a script whose header says `// @asf python: call` gets `py.call` of the functions the Python add-in (`excel/python`) exports, and `// @asf python: modules` gets `py.module` too, when the new setting `PythonAccess` (`off` by default) allows it; a script that asks for more doesn't run, and **Why this error?** says which setting it needs. `ASF_RUN` never gets `py`. A failed script's message ends with Python's error. The ASF tab gets a Python group: **Python folder** and **Reload Python**, and **Why this error?** also shows the Python error of a `PY_CALL` or Python function.
    - **Python add-in: numpy, pandas, objects, asynchronous functions, commands** — the type hints `numpy.ndarray`, `pandas.DataFrame` (the range's first row gives the column names) and `pandas.Series`, and arrays, DataFrames (with their column names) and Series back as cells. A result that isn't a cell value stays in Python and its cell shows a handle such as `<Counter#3>`, which other functions take as the object; the handle belongs to its cell and its workbook. `async def` functions, and `@xl_func(asynchronous=True)`, run while Excel calculates other cells. `@xl_macro` makes a command that `Application.Run` runs with arguments and a result, and that may use `xl_app()`, Excel's `Application` (with pywin32 or comtypes).
    - **LibreOffice: Python** — `ASF.oxt` 4.1.0 carries a Python script that gives LibreOffice what the Python add-in gives Excel, through LibreOffice's own Python: `LOpython.PyRoot(level)` is `py` for scripts (`engine.InjectHostObject "py", LOpython.PyRoot(1)`), and `PY_CALL("module.function", ...)` calls a function exported in the Python folder (`%APPDATA%\ASF\python`, or `~/.config/ASF/python`). `LOpython.PyCall` is the same for Basic code, with error values.

- **Changed**
    - **Host methods by their name as written** — a method of a host object is called by its name as the script writes it (`pd.DataFrame`), where it was lower-cased: COM objects ignore case, Python doesn't.

- **Fixed**
    - **LibreOffice: Basic objects as host objects** — a call of a Basic class object's method from a script, and the read of its property, failed: LibreOffice's `CallByName` takes ASF's `VbGet Or VbMethod` as neither, and a missing optional argument raised where VBA lets it pass. A host call is a method call first, then a property read, and the read passes no arguments as `Empty`.
    - **Excel add-in: Why this error? ran nothing** — in Excel 16.0, `Range.Calculate` skips a cell that isn't dirty, so the cell's script didn't run again and the message could be an older one. The cell is marked dirty first.
    - **LibreOffice: objects that implement `XInvocation` as host objects** — LibreOffice Basic's `TypeOf` takes such an object for an instance of any class, so the engine took it for one of its own maps and failed. Python's objects reach the engine inside a Basic object.
    - **LibreOffice test tools opened the user's own profile on Windows** — LibreOffice's Python hands its children `URE_BOOTSTRAP` and `UNO_PATH`, and soffice restarts once with a new profile, losing `-env:UserInstallation`: the checks ran in the user's profile and replaced its `ASF` library of My Macros. `soffice` now gets `UserInstallation` in its environment too, and every tool stops before writing anything when the profile it got isn't the throw-away one.

## [v4.0.2] - 2026-11-18
https://github.com/ECP-Solutions/ASF/releases/tag/v4.0.2

- **Added**
    - **Excel data pipeline** (`examples/excel-pipeline`) — a workbook that only uses formulas: raw orders cleaned (numbers and dates read from any format), de-duplicated, validated against rules kept in a sheet, enriched from a reference table and summarized by group and cross-tab, one `ASF_CALL` per stage reading the stage before, with the options in a Settings sheet. The stages are scripts of the library folder (`clean`, `dedupe`, `validate`, `lookup`, `group`, `pivot`, `profile`, `top`); `tools/check.py` runs them in LibreOffice against a Python version of each.
    - **Excel add-in** (`excel/`) — `ASF.xlam`, built from `src/` by `excel/tools/build.ps1`: the worksheet functions `ASF_RUN(script, args...)` and `ASF_CALL(name, args...)` (a script of the library folder), the regex functions of the use cases, and `NewEngine()` for the macros of workbooks that reference it. One row or one column of cells arrives as a flat array, a larger range as an array of rows; arrays of rows come back as grids that spill, or fit the cells of an array formula in Excel 2016 and 2019. Scripts run without Office objects, import only from the library folder and stop at a step limit; `ASF_RUN` can be turned off in the settings. The functions are registered with a description of each and of each argument (Insert Function, Ctrl+A, Ctrl+Shift+A), set again on every opening, and the add-in carries the sheet Excel-DNA IntelliSense reads to show their tips while typing. The ASF tab of the ribbon runs scripts of the library (a header comment gives their name, Office access and whether they take the selection), opens the library folder, tells why a formula gave `#VALUE!`, resets the engine and opens the help. Checked in LibreOffice by `excel/tools/run_lo.py`; `excel/test/AddinTests.xlsx` holds the same checks as formulas for Excel.
    - **`RunArgs(idx, args)`** — `Run` with the arguments in an array, for hosts that pass a varying number of them.
    - **`ImportRoot`** — the folder `import` is limited to. An import that resolves outside it, with `../` steps or an absolute path, raises `Import outside the import folder` instead of reading the file. Empty (the default) keeps imports as they were. For scripts that come from users or documents, such as the formulas of the planned Excel add-in.
    - **`MaxSteps`** — the loop iterations and function calls a run may make. Past it the run stops with `Step limit reached` in `LastError`; no `catch` takes it, so `while (true) { }` can't hang the host. 0 (the default) is no limit. The loop back edges have their own instruction, `LOOP`, so forward jumps cost nothing more.

- **Changed**
    - **One lookup per `Compile`** of a source compiled before, instead of two.
    - **Arguments as arrays** — methods, built-in functions, host calls and closures called by the runtime take their arguments as an array from 1, as `ASF_VM` keeps them on its stack. They were copied into a `Collection` for each call, and back into an array for `CallByName`; `CollectionToArray` and `ArrayToCollection` are gone.
    - **Callbacks get only the parameters they declare** — `map`, `filter`, `forEach`, `some`, `every`, `find`, `reduce`, `sort`, `replace` and the ones of maps pass a callback as many arguments as it declares (all of them to a rest parameter), so the array is no longer copied for each item unless the callback takes it as its third parameter, and it is copied into `this` only for a callback that reads `this`. `this` is bound as before. In LibreOffice, `forEach` and `filter` run about 20% faster and `map` about 10%.
    - **Faster `Run`** — what a program binds (its function, its global slots, which of them are `Math`, `$1`, `$2`...) is worked out on its first run and kept, instead of looked up by name in maps and parsed from the slot names on every run; arguments are prepared by their type; and only the global slots and classes in use are cleared after the run. A run of a short expression such as `($1 + $2) * 3 - $1 / 2` takes about a quarter of the time in LibreOffice (0.46 ms instead of 1.8 ms), most of which was setting up and clearing the run.
    - **Numbers given to `Run` are doubles** — Integer, Long, Single, Currency and Byte arguments become doubles, as numbers in scripts are, whatever `AppAccess` says; with `AppAccess = True` they were kept as they came, and `+`, `%`, `==` and `!=` on them missed the fast paths for numbers.
    - **`push` in place** — `x.push(...)` on a variable appends to the array the variable holds; the array was copied about five times per call, so filling an array with `push` in a loop took quadratic time. In LibreOffice, 1,600 pushes went from 5.9 s to 0.3 s and 6,400 from 85.6 s to 2.2 s. `push` on anything else (`o.items.push(...)`, a host object, a method of an object) takes the usual path.

- **Fixed**
    - **Excel add-in: Run script listed only the first script** — the list was read with `Dir`, and reading each script's header checks its file with `Dir` too, which ended the listing after the first file. The names are listed first, the headers read after.
    - **Excel add-in: "The library folder can't be made"** — Library folder on the ASF tab failed when the folder was missing on Windows: AppData, on the way to it, is a hidden folder, which `Dir(path, vbDirectory)` doesn't report, so the add-in tried to make it. Folders are looked up with `GetAttr` now, and the result is whether the folder is there at the end.
    - **`map` went into inner arrays** — `[[1, 2], [3, 4]].map(fun(r) { ... })` called the callback on 1, 2, 3 and 4 instead of on the two rows. `map` calls it once per element, an inner array being one element, as in JavaScript. Scripts that relied on the old way map the inner arrays themselves.
    - **`map` and `filter` callbacks got only the value** — they get `(value, index, array)`, as the documentation said and `forEach` did.
    - **`map`, `filter`, `reduce` and `forEach` on an empty array** called the callback once with `undefined`, and `map` and `filter` gave a one-item array. They call nothing and give an empty array.
    - **`sort` with a comparator that never returns 0** (`a < b ? -1 : 1`) failed with "Index out of defined range", and a comparator returning a boolean sorted backwards (`true` counted as -1). `sort` and `toSorted` are a merge sort now: stable, as in JavaScript, and safe with any comparator; `true` counts as 1.
    - **`for…of` and `for…in` on an empty array ran once** — the body ran with `undefined` (or the key 1), as the empty array's placeholder was taken for an item. They don't run now.
    - **Empty items of arrays given to a script were 0** — an empty cell of a range given to `Run` (or to `ASF_RUN` and `ASF_CALL`) arrived as `0`, as VBA's `IsNumeric(Empty)` is true; it is `undefined`, as a single empty cell already was.
    - **LibreOffice: a run after a run that gave an array** — the next `Run`, or a read of `OUTPUT_` or `LastError`, raised error 91. LibreOffice keeps the value of a `Property Get` between calls and fails to replace an array there; `OUTPUT_` and `LastError` are functions now, read as before.
    - **`Run` after an error gave the previous result** — a run that ended in an error or an uncaught `throw` returned what the run before it had returned, instead of `Empty`.
    - **`push` on an empty array** returned one more than the new length: `[].push(5)` gave 2.

## [v4.0.1] - 2026-11-15
https://github.com/ECP-Solutions/ASF/releases/tag/v4.0.1

This is the second code review audited by Claude Opus 5.5, with implementation of performance improvements and bug fixes for the ASF scripting language.

- **Changed**
    - **Faster calls into host objects** — a property or method of a host object raised and caught an error on every access, looking for a prototype in an empty collection; prototypes are now kept in one map and looked up only when a script registered one. `TypeName` is taken once per call, `Collection` is tested before the list of Office collections, and `obj.method(args)` on a host object that is not a collection goes from `ASF_VM` straight to `CallByName`, without copying its arguments into a `Collection` or going through the built-in methods. Results are unchanged; prototypes still take precedence over the object's own methods.
    - **Faster in LibreOffice** — LibreOffice Basic looks up `vbString`, `vbDouble`... on every call of the procedure that uses them; `ASF_VM` and the helpers of `ASF_Runtime` that run for each value use constants of their own. In LibreOffice, string building and templates run about 2.5 times faster, `%` and array indexing about 2 times; nothing changes in VBA.

- **Added**
    - **Number methods** — `n.toFixed(digits)`, rounded as JavaScript rounds and always with a decimal point whatever the locale, and `n.toString()`; numbers had no methods.

- **Fixed**
    - **A call that takes a function literal, inside a block** — in an `if`, a loop or a function body, `s = a.map(fun(x) { ... }).join(', ')` stopped at the `}` of the function literal: the rest of the chain was lost and `s` got the array. The `}` of a function literal inside `(` or `[` no longer ends the statement.
    - **`throw` in callbacks, methods and constructors** — a `throw` inside a callback of a built-in method (`map`, `filter`, `forEach`, `reduce`, `sort`, `replace`...) or inside a class method or constructor was lost: no `catch` saw it. It now goes up to the nearest `catch`, or ends the script with the value in `LastError`, and the built-in method stops at once. An error that is not a `throw` still makes its function give `undefined`.
    - **Strings with the other quote** — `"it's"` and `'say "hi"'`: a string now ends at the quote it starts with. Double quotes were turned into single quotes before reading the script, so `"it's"` ended after `it`. The content of `@(...)` still goes to VBA Expressions with single quotes.
    - **An operator without its operand** — `1 +`, `(a &&)`, `!`, `1 ? 2 :`, `let x = ;` compiled and gave `undefined` or `false`; they raise `Expected an expression after ...` from `Compile`.
    - **Members of `undefined` and `null`** — `o.missing.x` and `o.missing.trim()` gave `undefined`; they raise `Cannot read properties of undefined (reading 'x')`, as in JavaScript. A missing property is still `undefined`.
    - **Booleans in arithmetic** — `true` counted as -1, VBA's value: `true + 1` gave 0 and `-(2) * !false` gave 2. In arithmetic, shifts and comparisons `true` is now 1 and `false` 0, as in JavaScript.
    - **Number literals** — `1e21`, `2.5E-3` and `4e+2` are numbers (the exponent was read as a name), and literals are read with a point as the decimal separator whatever the locale (they went through `CDbl`, which follows the regional settings).
    - **Booleans and numbers as text** — `'x' + true` gave `xTrue`, and numbers followed the regional settings (`0,5` with a comma locale) and VBA's exponent format (`1E+15`, `1E+021` in LibreOffice). In `+` with a string, templates, `join`, `toString` and `print`, booleans are `true`/`false` and numbers are written as JavaScript writes them (`0.5`, `1000000000000000`, `1e+21`, `1e-7`), with up to 15 significant digits. `true.toString()` exists.
    - **`%`** — it was VBA's `Mod`, which rounds its operands and overflows past 2,147,483,647: `5.5 % 2` gave 0 and `3000000000 % 7` an error. It is JavaScript's remainder: `5.5 % 2` is 1.5, `-7 % 3` is -1.
    - **`execAll` in the documentation** — it returns one array per match (the match and its groups), as the tests expect; `docs/API.md` said it returned the matched strings.
    - **`else if`** — `if (a) { } else if (b) { } else { }` is the same as `elseif`: each condition is tested. ASF 3 and 4.0 read `else if (b) { ... }` as `else { ... }`, without testing `b`, and dropped the `else` after it, with no error.

## [v4.0.0] - 2026-11-09
https://github.com/ECP-Solutions/ASF/releases/tag/v4.0.0

ASF 4 compiles every script to bytecode and runs it on a virtual machine, in every engine and with no option to set; ASF 3.4.0 is the last version that runs the AST. The language is the same; the differences are listed under **Changed**.

## Highlights

- **Changed**
    - **Bytecode only** — `ASF_Compiler` compiles a script from its tokens straight to bytecode in `Long` arrays, without building an AST: names resolved at compile time (locals and globals by slot, closures over shared cells), constant folding and fused instructions. `ASF_VM` runs it in one dispatch loop (`On ... GoTo`, a preallocated value stack, frames on arrays, an inline cache for properties, built-in methods by number, `try`/`catch` regions in a table). `ASF_Runtime` is the library of values: methods of arrays, strings, objects, collections, Math and regex, printing, host objects and their prototypes, `@(...)` and the files of modules. On LibreOffice the 46 workloads of `test/VersionBench.bas` run 2.5 to 82 times faster than on ASF 3.2.1, the AST engine as ASF 3 users run it (about 25 for arithmetic and function calls, 36 for recursion, 7 to 10 for strings and classes), and a 300-statement script runs its first time 8.6 times faster. ASF 3.3 and 3.4 brought their speed-ups behind conditional compilation arguments and a setting of each engine; in ASF 4 they are how every script runs. [src/BYTECODE.md](src/BYTECODE.md) describes the design.
    - **Names are lexical** — a function sees its locals, those of the functions that enclose it and the globals; in ASF 3 a named function could also read and write the locals of its caller.
    - **Compile errors** — a source with an error raises it from `Compile`, with the message and number ASF 3 gave (`vbObjectError + 8001` for a `?` without `:`, `+ 8004` for `;` between object properties, `+ 9002` for a rest parameter that is not last, `+ 9024` for unbalanced parentheses, `+ 9025` for the others), also in named functions that no code calls; nothing of a source that does not compile is kept. `if`, `for`, `while`, `switch`, `try` and `fun` without their parentheses or block, which ASF 3 skipped in some cases, are errors.
    - **Classes** — `super(...)` calls the constructor of the parent of the class it is written in (ASF 3 took the parent of the instance's class, which recursed with three levels).
    - **Smaller differences** — `o.inc().inc()` runs the first call once (ASF 3 ran it twice); `` `${null}` `` is the text `null`; printing an instance shows its methods as descriptors (`{type: 'Method', name, params, isStatic, fn}`), without their code.
    - **Modules** compile to bytecode and run once per engine with their own global slots; their globals, classes and closures stay across runs until `ClearModuleCache`.

- **Added**
    - **ASF 3.2.1 in `src/old/`** — the AST engine as ASF 3 users run it; its classes have the suffix `_OLD` (`ASF_OLD`, `ASF_Compiler_OLD`, `ASF_VM_OLD`, `ASF_Map_OLD`...), so both versions can be imported into one project. `test/VersionBench.bas` compares them (`run_tests.py versionbench` on LibreOffice, which loads both).
    - **`a[f()] = v`** — an index with a call is evaluated once and the value stored, also in nested targets (`m[f()][1] = v`, `o.items[f()] = v`); ASF 3 stopped the statement.
    - **`export fun name(...) { }`** in a module exports the function.
    - **Classes that extend classes of modules** — `import { Shape } from './shapes.vas'; class Square extends Shape { ... }`: the module's class sets its fields and methods on the instance first, `super(...)` runs its constructor, and a class without a constructor passes the arguments of `new` to it; it also works across several modules (a module class that extends a class of another module) and with `export default`.
    - **`(x = v);`** assigns; `break` and `continue` outside a loop do nothing; any expression may be the step of a `for`.
    - **`engine.Version`** — `"4.0.0"`.
    - **`PathSeparator` and `JoinPath`** — `Application.PathSeparator` exists only in Excel and Word, so the portable host failed in PowerPoint. `eng.PathSeparator(path)` returns the separator of folders that `path` uses (`\` on Windows, `/` on macOS and Linux, `:` in the paths of Office 2011 for Mac), or else the one of the current folder (`CurDir`), which every host has, LibreOffice included; `eng.JoinPath(folder, name)` joins them with it, once. `OfficeHost.bas`, `ExcelHost.bas`, TestRunner and the documentation use them.

- **Removed**
    - The AST compiler and the tree VM (`src/old/` keeps those of 3.2.1 as `ASF_Compiler_OLD` and `ASF_VM_OLD`), `ASF_ScopeStack`, the folder `src/ASF bytecode/` (its classes are `ASF_Compiler` and `ASF_VM` now), the conditional compilation arguments `ASF_BYTECODE` and `ASF_FASTVM_DEFAULT`, the engine properties `FastVM`, `Backend` and `FallbackReason`, and `Tools/DirectCompiler/`, which checked that compiling from the tokens made the code the AST compiler made.
    - `gPrograms` keeps the source of a program and the tokens of a named function instead of their AST.

- **Fixed**
    - **`flatten()` and `clone()` evaluated their argument twice** — a call with side effects in the argument (`flatten(next())`) ran twice; they use the evaluated argument now.
    - **`'1' == 1` was false** — VBA compares a number and a text as different values; a text that reads as a number now equals that number (`'a' == 1` and `'' == 0` stay false).
    - **Writing into an array from VBA Expressions** — `@(...)` gives arrays from 0, and `a[1][2] = 42` on one wrote the first item of the row (`[[42, 8, 9]]`) in ASF 3; it writes the second.
    - **Host functions and arrays after `SetGlobals`** — an engine that changed its globals kept the compiler of the old ones.
    - **`==` on numbers of different types** — `i % 3 == 0` compares a Long and a Double directly, as two Doubles do (it went through the general comparison, 9 times slower).

- **Test coverage**: `flatten_clone_evaluate_argument_once`, `write_into_array_from_VBAexpressions`, `assignment_index_with_call`, `assignment_in_parentheses`, `break_outside_a_loop`, `module_system_export_fun`, `compile_errors_messages`, `compile_error_keeps_nothing`, `call_trace_records_calls` and `module_system_class_inheritance` in `test/TestRunner.bas`.

## [v3.4.0] - 2026-11-05
https://github.com/ECP-Solutions/ASF/releases/tag/v3.4.0

## Highlights

- **Added**
    - **Portable examples** — `examples/portable/` holds six ASF scripts that run unchanged in Excel, Word, PowerPoint, LibreOffice Calc, Writer and Impress: a first example and five for construction site management (a budget summary by chapter, checks of daily work reports against the budget, a monthly progress certificate, a polynomial price revision and the normalisation of item lists with regular expressions). Each script passes the open document to `scripts/lib/office.vas`, which finds out the application and gives the six the same API: a report is a new sheet in a spreadsheet, headings, paragraphs and a table in a text document, and slides in a presentation; spreadsheets supply the input tables, the other applications a sample project (`scripts/data/project.vas`). One host module per suite (`hosts/OfficeHost.bas` for the three Microsoft applications, `hosts/LibreOfficeHost.bas` for the three LibreOffice ones) only runs the scripts. `tools/run_lo.py` runs every script in Calc, Writer and Impress, compares what it wrote with `expected/`, and builds `portable-examples.ods`, `.odt`, `.odp` and `.xlsx`. The scripts use the fixes below, so they need ASF 3.3.2; `ASF.oxt` is version 3.3.2.
    - **`throw` and the catch variable** — `throw expr` raises `expr`, which `catch (e)` binds to `e`; `catch (e)` also binds the message of a runtime error. A `throw` that no `catch` handles ends the script, and `ASF.LastError` holds its value (or the last runtime error), so a host can tell why a script returned nothing.
    - **`Tools/vba_check.py`** — finds two VBA compile errors that the LibreOffice test run cannot see, since LibreOffice Basic compiles that code: *ByRef argument type mismatch* (a `Variant` passed to a `ByRef` parameter of another type, as `pinfo(1)` was) and *Duplicate declaration in current scope*. `python3 Tools/vba_check.py` checks `src/*.cls`; CONTRIBUTING.md describes it.

- **Fixed**
    - **VBA: *Member already exists in an object module from which this object module derives* in `ASF_FastVM`** — the helper that runs the callbacks of built-in methods was named `Invoke`, a method of `IDispatch`, from which every VBA class module derives; LibreOffice Basic does not check it. It is `Callback` now, and `Tools/vba_check.py` reports such names (it also checks `src/ASF bytecode/` by default).
    - **`Math` in exported functions** — a function exported by a module and called from another script could not use `Math` (`Math.floor(x)` returned nothing): a module's scope now has `Math`, as the program's does.
    - **Methods on template literals** — `` `${x}`.trim() `` ignored the call and returned the template; members and calls now chain on a template as on any string.
    - **`==` and `!=` with arrays and objects** — comparing an array or an object with anything (`m == null`, `o == p`) raised a type mismatch, which ended the function or script without a value; `!=` with `null` raised too. They now never raise: objects are equal when they are the same object, arrays when they have the same items, and values VBA cannot compare (an array and a number, `'a'` and `1`) are not equal. Two numbers are still compared directly, so loops pay nothing for it.
    - **`for` in a function literal** — in a function written as a value (`let f = fun() { for (let i = 1, ...) ... }`), the initializer of a `for` was read as the comparison `i == 1`: the counter started empty and the loop did not run as written. Function literals are now normalised as named functions are.
    - **Arrays to UNO methods (LibreOffice)** — passing an ASF array to a UNO method or property (`range.setDataArray(rows)`, `table.setDataArray(rows)`) failed: arrays now reach UNO as nested sequences from 0, converted to the type the member declares (`[][]any` even when every cell is a string).
    - **Unknown members of arrays and strings** — reading a member that arrays or strings do not have (`[1].nope`, `'abc'.nope.x`) evaluated it as a call, and the call evaluated the member again, without end: VBA stopped with *Out of stack space*, LibreOffice crashed. Such a member is now `undefined`, and calling it (`[1].nope()`) is an error that names it: *'nope' is not a method of an array*.
    - **Operators that cannot take their operands** — `[1] + 1`, `{a: 1} * 2`, `'abc' - 1` or `[1] < 2` ended the script with VBA's *Type mismatch* (*Object variable not set* or *Incorrect property value* in LibreOffice). Every binary operator now raises an error that names the operator and its operands, such as *Operator - cannot be applied to 'abc' and 1*, which `catch` receives and `LastError` holds; `<<` and `>>` also report arrays and objects instead of returning `undefined`. What VBA converts still works (`'5' - 1` is 4), and division by zero and `throw` keep their own errors. `+` and `&` with a string write arrays and objects as templates do (`'rows: ' + [1, 2]` gives `rows: [ 1, 2 ]`), and `null` as nothing, also in LibreOffice, where `'a' + null` was a type mismatch.
    - **`typeof` without parentheses** — `typeof [1]` did not compile (*Invalid collapsed identifier*), `typeof 'a'`, `typeof 3` or `typeof -x` were read wrongly, and `typeof (o).a` or `typeof ('abc').length` dropped what follows the parentheses. `typeof` takes any unary operand now, with or without parentheses, and `typeof (x).y` is the type of `x.y`, as in JavaScript.
    - **Missing properties** — reading a property an object does not have (`o.nope`) gave VBA's `Nothing`: `typeof` said `null`, `o.nope == null` was false, and a host that received it failed with *Object variable not set*. It is `undefined` now.
    - **Templates** — an object literal in a placeholder lost its closing brace (`` `${{a: 1}}` `` gave `{ a: 1 }}`), a brace inside a string in a placeholder ended it (`` `${'}'}` ``), and an escaped backtick (`` \` ``) ended the template.
    - **Brackets in strings and comments** — the compiler counted the brackets of strings and comments when it checked that the program's brackets are balanced, so `return 'a)';` or a comment with one parenthesis did not compile.
    - **`default` in `switch`** — the `default` block never ran: the tokenizer marks `default` as a keyword (for `export default`) and `switch` only looked for a name, so a value that matched no case did nothing. Writing a case as in JavaScript (`case 2: return x;`), which ASF does not have, ended the script with *Invalid procedure call*; it is now a compile error that shows the ASF form, `case 2 { ... }`.
    - **`Math` constants and `Math.random`** — `Math.PI` and `Math.E` gave `undefined` (the names were compared in upper case with the lower-cased member name, and a property read never reached them), and `Math.random()` did not exist although the Language reference uses it. `Math` has `PI`, `E`, `LN2`, `LN10`, `LOG2E`, `LOG10E`, `SQRT2` and `SQRT1_2` now, and `random()`; the Language reference has a section on `Math`.
    - **`join()` and `toString()`** — without a separator they joined the items with nothing (`12`) instead of the documented `', '` (`1, 2`).
    - **VBA: *ByRef argument type mismatch* in `ASF_VM`** — `CallNamedFunction` passed `pinfo(1)`, an element of a `Variant`, to the `stmts As Collection` parameter of `InvokeClosure`, which VBA does not compile (LibreOffice Basic does not check it). The object parameters of `InvokeClosure`, `CallNamedFunction` and `CallClosure` are `ByVal` now, so a `Variant` that holds the object is accepted and converted when the call runs.
    - **`return [x]`** — a one-item array literal after `return` (and after `typeof`, `throw`, `case`, `in`, `of`, `else`, `delete`, `void` and `instanceof`) was read as an index on a variable named like the keyword, so `return [3];` and `return [3].length;` returned nothing.

- **Test coverage**: `module_system_math_in_exported_function` (with `test/math_module.vas`), `template_literal_method_chain`, `equality_with_arrays_and_objects`, `return_array_literal`, `throw_reaches_catch`, `uncaught_throw_in_last_error`, `for_loop_in_function_literal`, `unknown_member_of_array_or_string`, `operators_on_arrays_and_objects`, `typeof_operand`, `missing_property_is_undefined`, `template_braces_quotes_backticks`, `join_default_separator`, `brackets_in_strings_and_comments`, `switch_default`, `switch_colon_case_is_an_error` and `math_constants_and_random` in `test/TestRunner.bas`.

## [v3.3.1] - 2026-11-02
https://github.com/ECP-Solutions/ASF/releases/tag/v3.3.1

## Highlights

- **Added**
    - **Local match** — `ASF_RegexEngine.globalMatch` (default `True`) and a sixth `Init` argument, `globalMatch`: when `False`, `Replace` replaces only the first match and `Split` splits only at the first match (two pieces at most), as VBScript's `RegExp` does with `Global = False`. `Exec`, `ExecAll`, `ExecAt` and `Test` do not depend on it, and setting `pattern` keeps the mode. ASF scripts set it with a fifth argument of `regex(...)` or `init(...)`, or with `setGlobal(false)`, and read it with `getGlobal()`.

- **Performance** (`ASF_VM.cls`, `ASF_Compiler.cls`, `ASF_Map.cls`, `ASF_ScopeStack.cls`): scripts compile about 3.2 times and run about 2.3 times faster. The regex engine is unchanged.
    - **Small procedures** — VBA sets up and clears every local of a procedure on each call, and the VM's busiest procedures had dozens to hundreds: `EvalMethodCall` 377, `EvalExprNode` 74. `EvalExprNode` and `ExecuteStmtNode` are now dispatchers with one or two locals over one procedure per node kind (`EvalVariable`, `EvalBinary`, `EvalCall`, `ExecAssignNode`...), with the most frequent kinds tested first; `EvalMethodCall` dispatches by the base's type to `ArrayMethod`, `StringMethod`, `MapMethod`, `RegexMethod` and `CollectionMethod`, which hand every method that declares locals to its own procedure (`ArrPush`, `StrSplit`...). `EvalNamedBuiltin` is entered only for builtin names, and `ExecIfNode` runs its blocks through `ExecBlock`.
    - **Function calls** — a call to a named function goes straight from the function table to its body (`CallNamedFunction`), without building a closure map first; the callee's scope shares the caller's frames by reference (`ShareFrames`) instead of copying them through an array, and `return` writes its value to the innermost frame instead of searching the whole stack.
    - **Fewer objects and lookups** — assigning to a plain variable, to a property of a map held in one, or to an element of an array held in a variable or a property (`a[i] = v`, `m[i][j] = v`, `this.v[i] = v`) no longer builds resolution maps; member reads look the property up once on a typed map; binary operators are evaluated in one procedure, the most frequent first; type checks use `TypeOf` instead of comparing `TypeName` strings; the `for` loop wraps its step statement once instead of on every iteration. `ASF_Map` keeps its keys in a `String` array, starts with 8 slots instead of 64, grows without trapping an error, looks keys up inline in `GetValue` and `TryGetValue` and has `ReplaceValue`; scope frames are read through typed variables (calls on Collection items are late-bound) with one lookup per frame.
    - **Compiler** — expressions are parsed by precedence climbing (`ParseBinaryNode`) instead of one procedure per precedence level, with the same precedence and associativity; the deep clones of every subtree the parser had just built, about ten copies of every expression, are gone, and primary expressions are parsed by small procedures per token kind.
    - Same output on both test suites. LibreOffice Basic times from `test/AsfBench.bas`, best of two alternated runs, milliseconds per call, v3.2.1 → new (relative figures; absolute VBA times differ):

    | Workload | Compile | Run |
    |---|---|---|
    | Arithmetic loop | 50.4 → 15.7 ms (3.2×) | 8210 → 3187 ms (2.6×) |
    | Recursive calls | 44.4 → 13.2 ms (3.4×) | 5515 → 2660 ms (2.1×) |
    | String building | 47.1 → 15.4 ms (3.1×) | 1704 → 786 ms (2.2×) |
    | Array methods | 98.1 → 32.2 ms (3.0×) | 2642 → 1468 ms (1.8×) |
    | Object properties | 77.1 → 19.5 ms (4.0×) | 6342 → 2245 ms (2.8×) |
    | Closures | 71.0 → 26.4 ms (2.7×) | 2660 → 1287 ms (2.1×) |
    | While and branches | 58.1 → 26.9 ms (2.2×) | 4336 → 1813 ms (2.4×) |
    | Template literals | 60.7 → 21.2 ms (2.9×) | 2731 → 961 ms (2.8×) |
    | Array indexing | 184.8 → 38.4 ms (4.8×) | 2276 → 992 ms (2.3×) |
    | Nested arrays | 223.0 → 45.9 ms (4.9×) | wrong result on v3.2.1 → 1413 ms |
    | Classes | 78.1 → 29.7 ms (2.6×) | 2904 → 1190 ms (2.4×) |

    Geometric means over the ten workloads that give the right result on v3.2.1: compile 3.24×, run 2.33×.

- **Fixed**
    - **Nested array assignment** — `m[i][j] = v` wrote to the wrong element when the two indexes differed, as the path to the element was walked in reverse order (`m[2][1] = 9` could give `[[9, 4], [9, 4]]`), in Excel and LibreOffice.
    - **Indexes through properties** — `o.items[2] = 7` and `this.v[i] = x` raised an error, as the property was looked up as a variable; an empty array held in a property now grows to one element on its first assignment, as one held in a variable does.
    - **Own methods before builtins** — a class method or object function named like a builtin map method (`set`, `get`, `has`, `keys`...) is called instead of the builtin, as in JavaScript.

- **LibreOffice edition**: `ASF.oxt` is version 3.3.1 and again carries the ASF logo and the LibreOffice 7.5 minimum version, which the v3.2.1 merge had left out of `build.py`; the unused `compat/ASF_LOCompat.bas` and `compat/ASF_VBAExpressions.bas`, replaced by `LOhelper` and `VBAEhelper`, are removed.
    - **Regex engines are freed** — in LibreOffice, a class variable or a call to one of the class's own functions passed to `Array()` keeps the object alive for good, so every `ASF_RegexEngine` that had compiled a pattern stayed in memory (about 130 KB each, 250 KB with `\d` or `\w`: 2,000 engines grew LibreOffice by 260 to 500 MB). `build.py` now copies such arguments to locals first (`array_member_args`, LibreOffice only; VBA is unchanged), and 2,000 engines compiling, matching, replacing and splitting no longer grow it. `test/re2-cases/Re2Cases.bas` goes back to one engine per pattern.
    - **ASF engines are freed** — every `New ASF` stayed in memory once used, with its compiler, VM, globals and the scopes of its runs (about 450 KB for a small script: 300 engines grew LibreOffice by 140 to 150 MB). Three LibreOffice behaviours kept them: an object passed to a `Property Set` (the VM's `Globals`, a regex engine's `SharedCache`) is never released, so each `Property Set` gets a twin `Sub` (`LOSet_<name>`) that the callers use; a function that returns `Me` is never released either, so `ASF_InitGlobals`, whose result no caller uses, returns `Nothing` in this edition; and the hand-written `ASF_Map` missed the `default_returns` pass, so `ReplaceValue` kept the value of every variable a script created. 300 engines that compile and run arrays, objects, regexes, templates, `try`/`catch` or recursion now grow LibreOffice by 1 to 2 MB. A function or class instance stored in a variable of its own scope still forms a reference cycle that neither VBA nor LibreOffice frees.

- **Test coverage**: `16_local_match` in `test/RegexTests.bas`; `regex_local_match`, `array_nested_assign_different_indexes`, `array_assign_through_property` and `class_methods_named_like_builtins` in `test/TestRunner.bas`. `test/AsfBench.bas` times compiling and running eleven ASF workloads (loops, recursion, strings, array methods, objects, closures, branches, templates, array indexing, nested arrays, classes) and checks each result (`RunAsfBenchmarks`, Excel and LibreOffice); on LibreOffice, `python3 libreoffice/tools/run_tests.py asfbench` runs it.

---

## [v3.2.1] - 2026-10-31
https://github.com/ECP-Solutions/ASF/releases/tag/v3.2.1

## Summary
The module system resolves paths the way scripts expect: `WorkingDir` set before `Compile` is kept, a module's own relative imports start from its folder, `../` goes up a directory, and a script keeps its working directory after an import. The LibreOffice edition's helper modules get shorter names.

The regex matcher's core no longer copies anything while it backtracks: captures are undone through a trail and the rest of a match is a stack of frames, which makes matching 1.7 to 6 times faster (see Performance). Each pattern is then compiled to arrays of Longs, so matching reads array slots instead of keyed Collection items: about 1.2 times faster again, up to 1.9 times on backtracking-heavy patterns, for a compile step about 25% slower. In Excel, stdVBA's regex benchmark puts this engine ahead of Sihlfall's pure-VBA stdRegex on reused `Test`, `MatchAll` and `Replace` (all workloads but the short backreference probe) and 5 to 7.5 times faster than v3.2.0, with correct output on every probe (see Benchmarks against stdRegex).

---

## Highlights

- **Fixed**
    - **`WorkingDir` before `Compile`** — `ASF_InitGlobals`, which `CompileProgram` calls on every compile, reset `CURRENT_MODULE_PATH`, so a `WorkingDir` set on the host was lost and relative imports failed unless the script called `scwd`. The field starts empty and `ClearModuleCache` still resets it.
    - **Relative imports inside a module** — `ResolveModulePath` treated the running module's file path as a directory, so `./helpers.vas` written in `lib.vas` resolved to `lib.vas/helpers.vas`. A running module's imports now resolve against its folder.
    - **Working directory after an import** — `LoadModule` saved the importer's path after compiling the module, which had already reset it: after any import the main script lost its working directory and an importing module lost its own path, dropping its exports. The path is saved before compiling.
    - **`../` in relative imports** — `'../shared/x.vas'` resolved like `'./shared/x.vas'`. Each leading `./` and `../` segment is now consumed, `../` dropping one directory (staying put at a root); relative paths written with `\` are normalised to `/`.
    - **`Math.max` and `Math.min`** — both started from 0 instead of the first argument, so `Math.max(-3, -1)` returned 0 instead of -1 and `Math.min(2, 5)` returned 0 instead of 2. They now start from the first argument; called with no arguments, both return `Empty`, as other built-ins do when their arguments are missing.
    - **`;` between object literal properties** — the value of a property runs to the next `,` or `}`, so in `{ add: fun(a, b) { ... }; subtract: ... }` the `;` and everything after it were swallowed into `add` and `subtract` was silently lost. A `;` at the top level of a property value now raises a compile error (`vbObjectError + 8004`, "Expected ',' between object properties, found ';'"). `test/calculator.vas`, which had this mistake, uses `,`.
    - **Docs** — the For-Of example in `docs/Language reference.md` lacked the `;` after `let arr = [10, 20, 30]`, which merged it with the loop.

- **Performance** (`ASF_RegexEngine.cls`): the matcher core.
    - **Undo trail instead of snapshots** — every group, alternative, quantifier and sequence used to copy all capture slots (`CopyCaps`) and copy them back on failure (`RestoreCaps`). Capture writes now go through `SetCap`, which logs the old value; a failed attempt undoes the log back to its mark.
    - **Continuation frames instead of copied sequences** — a group, an alternative or a quantifier was matched by building a new Collection with its child, a marker and the rest of the sequence (`SliceChildren`, `AppendNodeToMatchSequence`). The rest of a match is now a stack of frames: the rest of a sequence by index, the end of a capture, the next iteration of a quantifier and its empty-iteration guard.
    - **Small procedures** — `MatchNode`, a procedure with about 60 locals that VBA sets up on every recursive call, and `MatchSequence` become `MatchHere`, `MatchSeq`, `MatchRest` and one procedure per node kind (`MatchGroup`, `MatchAlt`, `MatchQuant`, `MatchLook`, `MatchBackref`...). Quantified single chars are counted in one loop that reads the subject's code units directly (`LeafCount`).
    - Results are identical to the previous engine on the 15,767 cases of the JavaScript-comparison corpora (every public method, flags flipped after `Init`, re-`Init` from the cache) and on both test suites. LibreOffice Basic times from `test/RegexBench.bas`, milliseconds per call, previous engine → new (relative figures; absolute VBA times differ):

    | Workload | Matches | `test` | `ExecAll` | `Replace` |
    |---|---|---|---|---|
    | Literal scan | 1 | 4.840 → 1.088 ms (4.4×) | 5.094 → 1.352 ms (3.8×) | 4.598 → 1.467 ms (3.1×) |
    | Short validation | 1 | 2.270 → 0.795 ms (2.9×) | 2.277 → 1.035 ms (2.2×) | 2.414 → 1.008 ms (2.4×) |
    | Capture extraction | 100 | 3.406 → 1.247 ms (2.7×) | 321.500 → 120.062 ms (2.7×) | 379.250 → 137.000 ms (2.8×) |
    | Alternation and ignore case | 100 | 6.812 → 1.726 ms (3.9×) | 641.000 → 125.750 ms (5.1×) | 673.000 → 167.250 ms (4.0×) |
    | Multiline anchors | 100 | 4.328 → 1.631 ms (2.7×) | 421.250 → 146.250 ms (2.9×) | 431.750 → 166.500 ms (2.6×) |
    | No-match scan | 0 | 0.518 → 0.493 ms (1.1×) | 0.511 → 0.494 ms (1.0×) | 0.578 → 0.592 ms (1.0×) |
    | Word boundaries | 40 | 3.285 → 0.631 ms (5.2×) | 142.750 → 29.781 ms (4.8×) | 133.250 → 28.188 ms (4.7×) |
    | Backreference | 160 | 4.004 → 1.531 ms (2.6×) | 664.000 → 254.750 ms (2.6×) | 702.000 → 255.500 ms (2.7×) |
    | E-mail addresses | 50 | 24.187 → 10.141 ms (2.4×) | 1187.000 → 508.250 ms (2.3×) | 1054.000 → 514.250 ms (2.0×) |
    | Alternation in a quantifier | 30 | 35.375 → 6.719 ms (5.3×) | 1076.000 → 220.750 ms (4.9×) | 1264.000 → 206.750 ms (6.1×) |
    | Lazy body with backreference | 60 | 6.836 → 2.676 ms (2.6×) | 481.250 → 151.750 ms (3.2×) | 509.000 → 167.750 ms (3.0×) |
    | Lookaheads | 30 | 9.859 → 3.570 ms (2.8×) | 671.000 → 229.000 ms (2.9×) | 614.000 → 234.750 ms (2.6×) |
    | Quantified group | 30 | 12.078 → 4.699 ms (2.6×) | 330.250 → 140.250 ms (2.4×) | 334.000 → 144.250 ms (2.3×) |
    | Backtracking into a group | 10 | 23.438 → 13.703 ms (1.7×) | 231.000 → 116.000 ms (2.0×) | 224.250 → 123.625 ms (1.8×) |

    The no-match scan never reaches the matcher, so it is unchanged.
    - **Compiled program instead of keyed Collections** — the parser still builds the AST as Collections, but `LowerProgram` now compiles it once per pattern to parallel Long arrays indexed by node id: node type, operands (char code, class map, capture index, min, max, lookbehind width), child, children list, quantifier bits and inline flags. The matcher, its continuation frames (now Longs instead of objects) and the start-position filters read only those arrays. Named backreferences, conditions and recursion targets are resolved at compile time, deterministic quantifiers and the capture slots each quantifier resets are computed once, and the inline flags are resolved per node once per scan, so `IgnoreCase`, `Multiline` and `DotAll` can still change after `Init`. Cached and shared compiled patterns hold the program.
    - Results are identical to the previous engine on the 15,768 corpus cases (every public method) and on both test suites. LibreOffice Basic, medians of three alternated runs, milliseconds per call, previous engine → compiled program; the compile column times a fresh engine and `Init`, so every call compiles (`test/RegexBench.bas` patterns):

    | Workload | Matches | `test` | `ExecAll` | `Replace` | Compile (`New` + `Init`) |
    |---|---|---|---|---|---|
    | Literal scan | 1 | 1.252 → 1.137 ms (1.10×) | 1.436 → 1.351 ms (1.06×) | 1.470 → 1.543 ms (0.95×) | 1.94 → 3.19 ms (0.61×) |
    | Short validation | 1 | 0.807 → 0.761 ms (1.06×) | 1.041 → 0.777 ms (1.34×) | 1.073 → 0.852 ms (1.26×) | 10.51 → 11.48 ms (0.92×) |
    | Capture extraction | 100 | 1.388 → 1.138 ms (1.22×) | 107.750 → 106.000 ms (1.02×) | 140.000 → 132.000 ms (1.06×) | 10.80 → 13.51 ms (0.80×) |
    | Alternation and ignore case | 100 | 1.865 → 1.442 ms (1.29×) | 143.750 → 145.250 ms (0.99×) | 175.500 → 176.750 ms (0.99×) | 8.00 → 10.95 ms (0.73×) |
    | Multiline anchors | 100 | 1.902 → 1.457 ms (1.31×) | 149.750 → 143.750 ms (1.04×) | 175.000 → 161.750 ms (1.08×) | 10.50 → 11.82 ms (0.89×) |
    | No-match scan | 0 | 0.517 → 0.488 ms (1.06×) | 0.538 → 0.513 ms (1.05×) | 0.587 → 0.661 ms (0.89×) | 3.75 → 4.30 ms (0.87×) |
    | Word boundaries | 40 | 0.711 → 0.616 ms (1.15×) | 27.594 → 26.813 ms (1.03×) | 30.359 → 31.938 ms (0.95×) | 2.10 → 2.85 ms (0.74×) |
    | Backreference | 160 | 1.842 → 1.105 ms (1.67×) | 282.000 → 174.250 ms (1.62×) | 390.000 → 208.750 ms (1.87×) | 12.05 → 12.21 ms (0.99×) |
    | E-mail addresses | 50 | 10.734 → 9.422 ms (1.14×) | 477.000 → 475.000 ms (1.00×) | 575.000 → 534.000 ms (1.08×) | 16.58 → 19.73 ms (0.84×) |
    | Alternation in a quantifier | 30 | 8.035 → 8.281 ms (0.97×) | 216.250 → 163.750 ms (1.32×) | 195.000 → 181.750 ms (1.07×) | 4.18 → 6.78 ms (0.62×) |
    | Lazy body with backreference | 60 | 2.949 → 2.102 ms (1.40×) | 163.750 → 144.000 ms (1.14×) | 171.500 → 139.750 ms (1.23×) | 6.98 → 8.72 ms (0.80×) |
    | Lookaheads | 30 | 4.426 → 3.836 ms (1.15×) | 302.500 → 198.000 ms (1.53×) | 295.500 → 196.000 ms (1.51×) | 10.60 → 13.15 ms (0.81×) |
    | Quantified group | 30 | 5.945 → 3.633 ms (1.64×) | 158.000 → 95.875 ms (1.65×) | 146.250 → 98.500 ms (1.48×) | 9.75 → 11.62 ms (0.84×) |
    | Backtracking into a group | 10 | 12.125 → 8.000 ms (1.52×) | 133.500 → 72.500 ms (1.84×) | 121.688 → 67.313 ms (1.81×) | 14.21 → 16.52 ms (0.86×) |

    Geometric means: `test` 1.25×, `ExecAll` 1.23×, `Replace` 1.20×, compile 0.80×. Collection lookups with string keys cost LibreOffice 2 to 20 µs each, and the parser still makes them; a compiled pattern is cached per engine (or across engines through `SharedCache`), so its compile cost is paid once. Workloads whose time goes into building the result Collections gain little.

- **LibreOffice edition**
    - `ASF_LOCompat` is renamed `LOhelper` and `ASF_VBAExpressions` is renamed `VBAEhelper`; their procedures drop the `ASF`/`LO` prefixes. Macros create engines with `ASF.LOhelper.NewASF()`, `NewRegex()` and `NewASFMap()` and read output with `ASF.LOhelper.GetOutput()`. The rewritten classes call the helpers qualified with the module name; helpers whose plain name is a Basic built-in or keyword are named `TypeNameOf`, `CallMember`, `LetValue`, `RedimField` and `ObjectError`.
    - Standard modules (tests, user code) index their module-level Collections through `LOhelper.Item`, as classes already did: LibreOffice returns a wrong object for `coll(i)` on a module-level Collection.
    - `libreoffice/extension-page.html`: the description for the extension's page on extensions.libreoffice.org, with examples run against the installed extension.
    - `ASF.oxt` shows the ASF logo (`libreoffice/icons/ICON.png`) in the Extension Manager and declares LibreOffice 7.5 as its minimum version, so older versions refuse to install it.

- **Benchmarks against stdRegex**: `Tools/stdRegex/` reproduces stdVBA's regex benchmark (issue 141 analysis: old stdRegex, Sihlfall's stdRegex, ASF `290ad3e`) and adds ASF v3.2.0 and the current engine, with an Excel runner (`Benchmark.ps1`), a LibreOffice runner (`BenchmarkLO.py`) and a self-contained HTML report built from the data. The first run, on LibreOffice 24.2 (`benchmarks/2026-10-30-libreoffice/`), puts the current engine at 2.6–3.1× v3.2.0 and 30–43× `290ad3e` on reused `Test`, `MatchAll` and `Replace` (geometric means), with `290ad3e` failing the word-boundary and backreference probes; stdVBA's Excel run is kept alongside. The Excel run of this release's engine with all five implementations (`benchmarks/2026-10-30-stdvba-excel/`, Excel 16.0, two runs; geometric means of reused-object operations) puts it at 7.5× (`Test`), 6.5× (`MatchAll`) and 5.0× (`Replace`) v3.2.0, and at 4.0×, 59× and 3.1× Sihlfall's stdRegex; VBScript's native engine stays ahead on `Test` and `Replace`, ASF leads `MatchAll` by 26× because it returns Collections instead of Dictionaries. Sihlfall stays ahead on the short backreference probe and on compiling: a fresh ASF object compiles in 0.4–1.5 ms, against about 0.1–0.2 ms for Sihlfall and VBScript on these patterns; ASF caches compiled patterns per engine.

- **Test coverage**: `math_max_min` (all-negative, all-positive, mixed and single-argument calls), `math_max_min_no_arguments` and `object_literal_semicolon_rejected`; `module_system_default_export` now calls both methods of `test/calculator.vas`. `test/regex-corpus/` holds the 15,768 random regex cases used to check the engine: the corpora c1, c2 and c3 with JavaScript's output (ASF matches it on every case), a 768-case API corpus, the full output of every public method of the current engine, the generators with their seeds, and `RegexCorpus.bas`, which runs and compares them in Excel or LibreOffice (`tools/run_lo.py` runs them headless); see its README. `test/RegexBench.bas` times `test`, `ExecAll` and `Replace` on 14 workloads (`RunRegexBenchmarks`, Excel and LibreOffice); on LibreOffice, `python3 libreoffice/tools/run_tests.py bench` runs it, and `Timer` maps to a millisecond clock (`LOhelper.TimerValue`), so TestRunner's timings are exact there too. `module_system_working_dir_before_compile`, `module_system_nested_relative_import` (`test/main_nested.vas`, `test/nested_lib.vas`) and `module_system_parent_relative_import` (`test/main_parent.vas`, `test/modules/square.vas`, `test/modules/inner/offset.vas`) in `test/TestRunner.bas`. All 243 TestRunner tests that do not need Excel pass on LibreOffice 24.2.

---

## Breaking Changes

- An object literal whose properties are separated by `;` no longer compiles (it used to drop every property after the first `;`): use `,`.
- LibreOffice edition: macros that call `ASF.ASF_LOCompat.NewASF()`, `NewRegex()`, `NewASFMap()`, `GetOutput()`, `ClearOutput()` or `SetOutputFile()` must use `ASF.LOhelper` instead.
- `'../x.vas'` now resolves to the parent folder; scripts that relied on it meaning `'./x.vas'` must use `./`.

## Known Limitations

- LibreOffice edition: no Excel object model, so the Excel COM prototype libraries do not apply. `@(...)` needs VBA Expressions 1.2.1 or later.
- Compiling a regex pattern costs more than in v3.2.0 (about 25% on LibreOffice) because the parser still builds Collection nodes before they are compiled to arrays; each engine caches its compiled patterns, and `SharedCache` shares them between engines.
- Lookbehind must be fixed-width. A quantified atom with internal choices (`(?:a|ab)+`) backtracks into each of its first 100 iterations (`QUANT_REC_LIMIT`); later iterations take the first alternative that matches.

## [v3.2.0] - 2026-10-28
https://github.com/ECP-Solutions/ASF/releases/tag/v3.2.0

## Summary
`ASF_RegexEngine` gains pattern backreferences and word boundaries, the two features required for stdRegex compatibility and for patterns such as `(.)(?=.*\1)` from [stdVBA#141](https://github.com/sancarn/stdVBA/issues/141). The pre-parse validator now rejects backreferences to groups that do not exist.

The matcher now backtracks like ECMAScript: into alternations, into quantified atoms that have internal choices, and through `^`/`$`, which are real assertions anywhere in the pattern. Results were checked against JavaScript's engine on randomly generated patterns (see Test coverage).

COM prototype libraries: importing a module now activates all of its exported prototypes, whichever import form is used, so a library's methods can call each other and libraries can build on other libraries. A side-effect import form, `import './lib.vas';`, loads a prototype library without naming its exports.

Matching is several times faster: start positions that cannot begin a match are skipped, quantified single characters run in a tight loop, and character class maps are no longer copied per character (see Performance).

ASF now runs on LibreOffice. `libreoffice/tools/build.py` generates a LibreOffice Basic edition from `src/` and packages it as the `ASF.oxt` extension; `@(...)` expressions run on the VBA Expressions extension for LibreOffice. See [`libreoffice/README.md`](libreoffice/README.md).

---

## Highlights

- **Added**
    - **Backreferences** — `\1`..`\n` and named `\k<name>`. Matching honours `ignoreCase` and `(?i:...)`/`(?-i:...)` scopes. A reference to a group that did not participate matches the empty string (ECMAScript/VBScript semantics).
    - **Word boundaries** — `\b` and `\B`, zero-width, using the same ASCII word set as `\w`. Usable inside lookbehinds (zero width).
    - **`[\b]`** inside a character class now means backspace (`Chr$(8)`).
    - **Code point escapes** — `\xhh`, `\uhhhh`, `\f`, `\v` and `\0`, inside and outside classes; class ranges may use escaped ends (`[\x61-c]`, `[à-ÿ]`) and cover the whole BMP.
    - **Shorthand negations inside classes** — `[\D]`, `[\W]`, `[\S]`. `\s` also matches `\v` and `\f`, as in VBScript.
    - **Side-effect import** — `import './prototypes.vas';` loads and runs a module without binding any name.
    - **Anchors anywhere** — `^`/`$` are zero-width assertions (`^a|b`, `(^|,)x`, `a$|b`); with `multiline` they match at every line start/end, including after a trailing newline.
    - **LibreOffice edition** — `libreoffice/`: `build.py` rewrites the VBA classes for LibreOffice Basic and writes the `ASF` library and `ASF.oxt`; `run_tests.py` runs `test/RegexTests.bas` and `test/TestRunner.bas` on a headless LibreOffice (all regex tests and the 237 TestRunner tests that do not need Excel or the UDFs of `src/UDFunctions.cls`). `@(...)` uses `VBAExpressionsLib` from the VBA Expressions extension, loaded on first use. Scripts with `AppAccess` call methods and properties of UNO objects, such as Calc documents and cells. Other libraries create engines through `ASF_LOCompat.NewASF()`, `NewRegex()` and `NewASFMap()`, and read `print()` output with `GetOutput()`.

- **Performance** (`ASF_RegexEngine.cls`), same results on the test suite and on the JavaScript comparison corpora. Times for ~4 KB of text, measured under LibreOffice Basic's VBA mode (relative figures; absolute VBA times differ):

    | Pattern | Before | After |
    |---|---|---|
    | `a.*?z` (`Exec`) | 2288 ms | 13 ms |
    | `zebra\d+` (no match) | 1211 ms | 123 ms |
    | `(\d{3})-(\d{4})` (`ExecAll`) | 4893 ms | 603 ms |
    | `(?:foo\|bar)+baz` | 5051 ms | 634 ms |
    | `GAMMA\|DELTA`, ignoreCase | 2727 ms | 390 ms |
    | `\s+` (`Replace`) | 2767 ms | 606 ms |
    | `[\w.]+@\w+\.\w+` | 7063 ms | 2145 ms |
    | `\b\w+\b` | 3639 ms | 1272 ms |

    - **First-char filter** — `Init` computes the chars that can start a match (`AddFirstChars`); `ExecAt` rejects other start positions before allocating anything, which also speeds up `Replace`, `Split` and the VM's string methods. Patterns that can match empty, or start with a backreference, conditional or recursion, are not filtered.
    - **Leaf runs** — a quantifier over a single char (`a*`, `\w+`, `.*?`, `[a-z]{2,5}`) scans characters directly (`MatchLeafRun`) instead of a `MatchNode` call, two capture snapshots and a `ReDim Preserve` per char; lazy runs extend one char at a time instead of scanning to the end first. Other quantified atoms grow their occurrence arrays geometrically.
    - **Class maps** — bitmaps live in an engine-level `Boolean` array indexed by class (`pClassMaps`) instead of a 256-element array copied out of the node's Collection on every char test.
    - **Hot-path reads** — node type and fixed keys are read directly (`node(1)`, `node("child")`) instead of through `NodeGet`, the `capture_end` marker is built once per group, and runtime nodes are filled with `Collection.Add` instead of `NodeAdd`, whose existence check traps an error for every new key.

- **Performance, second pass** (`ASF_RegexEngine.cls`): start positions, per-call overhead and compilation. Output is unchanged on the 15,000 JavaScript-comparison patterns and on 768 extra cases that exercise every public method, flags changed after `Init` and re-`Init` from the cache, except for the two fixes listed below. LibreOffice Basic times for the workloads of the stdVBA benchmark report (relative figures; absolute VBA times differ):

    | Workload | Operation | Before | After |
    |---|---|---|---|
    | `needle` in 2 KB | `test` / `ExecAll` / `Replace` | 28.6 / 63.3 / 51.5 ms | 3.6 / 3.8 / 3.8 ms |
    | `Z\d{4}`, no match in 1 KB | `test` / `ExecAll` / `Replace` | 26.6 / 28.2 / 26.1 ms | 0.5 / 0.5 / 0.5 ms |
    | 8 workloads | compile + first `test` | 6.0–32.3 ms | 3.6–12.7 ms |
    | 100 `([A-Z]{3})-(\d{4})` records | `ExecAll` / `Replace` | 318 / 366 ms | 272 / 308 ms |

    - **Leading literal and `^`** — compilation records the literal every match starts with and a leading `^` (`AnalyzeStart`). Scans jump between occurrences of the literal with `InStr`, try only position 1 for `^` (only line starts with `multiline`), and test the first-char map on the subject's bytes inside the scan loop instead of calling `ExecAt` for every position (`NextCandidate`, `CanStartAt`). The shortcuts read `ignoreCase`/`multiline` at match time, so changing them after `Init` keeps working.
    - **No unread results** — `test` no longer builds a capture collection, `Exec`/`ExecAll` build it once per match instead of twice, and named captures are computed only for patterns with named groups. Every public method goes through one attempt routine (`TryAt`), which reuses the capture arrays between attempts.
    - **Subject by reference** — the matcher's internal functions take the subject `ByRef` instead of copying it on every call.
    - **`Replace`** — the replacement is parsed once per call into tokens (`CompileReplacement`) that are filled straight from the capture positions, and the output grows in a buffer instead of being concatenated piece by piece.
    - **Compilation** — `NodeAdd` adds first and replaces only an existing key (it trapped an error for every new key), group nodes always carry `idx` and `name`, the group count comes from the parser, named groups are collected by a typed walk (`CollectNamedGroups`), and the lookbehind pass runs once.
    - **Compiled-pattern cache** — `Init` reuses the compiled state of a pattern it has seen, keyed by its exact text (up to 64 patterns). Engines can share a cache through the new `SharedCache` property; all engines of an ASF instance share `GLOBALS_.regexCache`, including `GLOBALS_.re`, which the VM re-initialises for every string `replace`.

- **Internal core changes**:
    - **Compiler** (`ASF_Compiler.cls`): `ParseImportStatement` accepts a string literal right after `import` (side-effect import).
    - **RegexEngine** (`ASF_RegexEngine.cls`):
        - **Added** `backref` and `wordb` AST nodes, parsed in `ParseSequence`/`ParseEscapeNode` and matched in `MatchNode`; `IsWordCharAt` helper.
        - **Modified** `ComputeMaxLen`/`ComputeFixedWidth` to treat `wordb` as zero width; `PropagateFlags` now reaches `backref` nodes.
        - **Modified** `ValidatePattern` to count capturing groups and validate `\n`/`\k<name>` references before the AST builder runs.
        - **Fixed** `Escape` prefixing the first character with `\` regardless of its kind (`Escape("bar")` produced `\bar`).
        - **Fixed** `Exec`/`ExecAll`/`Replace` never trying the position after the last character, so patterns that can match empty missed the final match (`(9|)` on `"999"` gave 3 matches instead of 4, as reported on vbforums).
        - **Fixed** `Replace` dropping the character at an empty match (`(9|)` on `"a9"` with `x` gave `"xxx"` instead of `"xaxx"`).
        - **Fixed** `RestoreCaps` erasing the caller's snapshot (`Erase` on a `ByRef` array), so every backtracking step of a quantifier after the first ran with stale captures (`(a)*ab` on `"ab"` reported group 1 = `"a"`; `(.)(?=.*\1)` matched characters that never repeat).
        - **Fixed** alternation never backtracking when followed by more pattern (`(a|ab)c` did not match `"abc"`). `MatchSequence` now tries each alternative together with the rest of the sequence.
        - **Fixed** quantified atoms with internal choices never backtracking (`(?:a|ab)+c` did not match `"ababc"`). Such atoms are matched one iteration at a time with ECMAScript's empty-iteration rule and per-iteration capture reset (`MatchQuant`); atoms without choices keep the fast occurrence scan (`MatchQuantIter`), which is also the fallback past `QUANT_REC_LIMIT` (100) iterations to bound stack use.
        - **Fixed** unbounded quantifiers at the end of the subject (`x(y?)+$` did not match `"x"`).
        - **Fixed** `$` being checked only after the first match was found (`a+?$` gave `"a"`, `(a|ab)$` failed on `"ab"`); `^`/`$` are now `bol`/`eol` nodes instead of being stripped from the pattern ends, so a trailing `\$` is no longer taken for an anchor and `Replace`, `Split` and `ExecAt` honour `^`.
        - **Fixed** capture collections dropping unset or empty groups when the pattern has two or more groups, which shifted later groups and broke `$n` (`(a)|(b)` replaced with `[$2]` on `"b"` gave `"[]"`).
        - **Fixed** positive lookarounds discarding their captures (`(?=(a))a`).
        - **Fixed** lookbehinds nested in lookaheads, atomic groups or conditionals never receiving their width, which made `(?!a(?<!.x))` behave as if the lookbehind failed.
        - **Fixed** malformed braces: `a{x}` and `a{,2}` raised a Type mismatch and `a{2` was read as `a?`; all are literals now, as in VBScript/JavaScript.
        - **Fixed** inline flags: `(?-im:...)` parsing, `(?i:[a-z])` classes ignoring `i`, and flag groups matched through a quantifier calling `NodeExists(Me, ...)` (a Type mismatch in VBA). Flags now live on the leaf nodes instead of being toggled on the engine during a match.
        - **Fixed** `$n` / `$<name>` in replacements for groups that do not exist: kept literally, as in ECMAScript, instead of being dropped.
        - **Fixed** `Replace` returning `""` for an empty subject even when the pattern matches empty.
        - **Modified** `Validate` compiles the pattern, so it also reports class range, `\p{...}` and lookbehind-width errors. `Validate(p)` is `True` exactly when `Init(p)` succeeds.
        - **Hardened** against malformed input: thousands of generated bad patterns never produce a VBA runtime error from `Validate`/`Init`, only documented engine errors, and no accepted pattern fails at match time except through the step/recursion limits.
        - **Fixed** `(?R)`/`(?n)` re-entering the same target at the same position recursing until the stack overflowed (`(?R)a`); such left recursion now fails, and recursion deeper than `RECURSE_LIMIT` (200) raises error 3.
        - **Fixed** `{99999999999}` being taken as literal text and `\b*`/`\B+` being accepted; both are quantifier errors now, as in JavaScript.
        - **Fixed** `Init` with a rejected pattern updating the `pattern` property and flags while still matching with the previous pattern; `Init` now commits nothing unless the pattern compiles.
        - **Fixed** matching before `Init` failing with a Type mismatch; it raises error 4. `ExecAt` returns `Nothing` for start positions outside `1..Len(subject) + 1`.
        - **Fixed** the step budget never being reset by `Replace`, `Split` and `ExecAt`: a reused engine, the VM's shared one included, used it up over many calls and eventually raised "too many steps" on harmless input. Every public call now starts with a fresh budget.
        - **Fixed** `LastNamedCaptures` after `ExecAll` holding the groups of the failed attempt that followed the last match (usually empty strings); it now holds the last match's groups.
        - **Removed** the `Exec`-only conversion of literal `\n`/`\r` text in the subject (`ReplaceNewLines`); captures were sliced from the unconverted text. ASF single-quoted strings already turn `\n` into a line feed.

    - **VM** (`ASF_VM.cls`):
        - **Fixed** `push` on a nested member (`c.a.push(3)`) failing with "Type mismatch" or "Automation error" in Excel: the grown array was a typed `Variant()`, which a late-bound `SetValue` cannot receive ByRef. It is now a plain `Variant`.
        - **Fixed** mutating array methods (`push`, `pop`, `shift`, `unshift`, `sort`, ...) on members nested two or more levels deep (`o.b.c.push(6)`) writing the result onto the root object instead of its parent. `WriteToContainer` now writes to the value of the parent expression; `ResolveProp` is removed.
        - **Fixed** exported COM prototypes being registered only when imported by name: `import { Worksheet_highlight }` broke as soon as `highlight` called the library's own `addStyle`, and `import * as lib` registered nothing. `ExecModExport` registers an exported prototype as soon as it runs, and `ExecModImport` calls the new `RegisterModulePrototypes` for every import form, which also covers modules already cached; the per-name registration in the named-import path is removed as redundant.
        - **Fixed** `string.replace`/`replaceAll` with a regex never inserting the replacement for zero-length matches (`'ab'.replace(/(?=b)/, 'x')` returned `'ab'` instead of `'axb'`).
        - **Fixed** `string.replace`/`replaceAll`/`match`/`matchAll` skipping the empty match at the end of the subject (`'999'.replace(/(9|)/g, 'x')` returned `'xxx'` instead of `'xxxx'`).
        - **Modified** `string.replaceAll` with a regex lacking the `g` flag now raises `vbObjectError + 103`, matching JavaScript's `TypeError` (previously it silently replaced every match).

- **Regex Validation Error Codes** (`vbObjectError + N`):
    - `44` — Backreference to a non-existent group (`\n` or `\k<name>`).
    - `45` — Named backreference `\k<` missing closing `>`.
    - `41` — Character class range out of order (`[z-a]`).
    - `46` — Unicode property escapes `\p{...}` / `\P{...}` (unsupported; previously `\p{L}` only failed through a Type mismatch).
    - `47` — Groups nested deeper than 100 levels (`MAX_GROUP_NESTING`).
    - `48` — Quantifier bound longer than 9 digits.
    - Match time: `1`/`2` too many steps, `3` recursion too deep, `4` no pattern (`Init` not called).

- **Test coverage**: new category 16 in `test/RegexTests.bas` (backreferences, issue 141 pattern, word boundaries, `Escape`, backtracking, anchors, capture positions, escapes). `15_backref_in_pattern` removed, the feature is no longer unsupported. `1_dot_dotall_true_newline` now passes a real line feed instead of relying on the removed `\n` conversion. The engine was also run against JavaScript's `RegExp` on thousands of randomly generated patterns covering the syntax both support. `16_step_budget_per_call`, `16_pattern_cache`, `16_start_filters_follow_flags`, `16_named_after_execall` and `16_replacement_tokens` cover the second performance pass. `push_nested_member` covers mutating methods on nested members. `module_system_prototype_single_import`, `module_system_prototype_namespace_import` and `module_system_prototype_side_effect_import` in `test/TestRunner.bas` cover prototype libraries with `test/main_prototype_single.vas`, `test/main_prototype_namespace.vas` and `test/main_prototype_side_effect.vas` (Excel only: they drive `Range`/`Worksheet` objects).

---

## Breaking Changes

- `\b`, `\B`, `\1`..`\9` and `\k<name>` previously matched the literal character; they now have regex meaning. `\n` with fewer than `n` groups raises error 44.
- `Escape` output no longer escapes a leading non-special character.
- `ExecAll`/`Replace` with patterns that can match empty (`.*`, `a?`, `(x|)`) now also report the empty match at the end of the subject, as VBScript/JavaScript do.
- `str.replaceAll(/pattern/, ...)` without the `g` flag raises error 103; add `g` to the regex.
- Capture collections (`Exec`, `ExecAll`, `ExecAt`, and the arrays ASF scripts get from `exec`/`match`) always hold one entry per group, `""` when the group did not take part; previously unset groups were removed when the pattern had two or more groups.
- `^` and `$` in the middle of a pattern are anchors, no longer literal characters; escape them (`\^`, `\$`) to match the characters.
- `Exec` no longer converts the two-character text `\n`/`\r` in the subject into line breaks; pass `vbLf`/`vbCr` (VBA) or a single-quoted ASF string.
- `\xhh`, `\uhhhh`, `\f`, `\v`, `\0`, `[\D]`, `[\W]` and `[\S]` now have their regex meaning instead of matching literal letters; `[z-a]` and `\p{...}` raise errors 41 and 46.
- Quantified word boundaries (`\b*`), quantifier bounds over 9 digits and groups nested deeper than 100 levels are rejected.

## Known Limitations

- LibreOffice edition: no Excel object model, so the Excel COM prototype libraries do not apply. `@(...)` needs VBA Expressions 1.2.1 or later on LibreOffice 24.2: with 1.2.0, expressions that contain variables return nothing because of a LibreOffice Basic issue with omitted optional parameters.

- A quantified atom with internal choices (`(?:a|ab)+`) backtracks into each of its first 100 iterations (`QUANT_REC_LIMIT`); later iterations take the first alternative that matches, to keep VBA stack use bounded. Results differ from JavaScript only when the alternatives overlap and the repetition runs past 100 iterations.
- Deliberately stricter than JavaScript's legacy (non-`u`) syntax: `\1` without enough groups, `\p{`/`\P{` and an unclosed `\k<` are errors instead of literal text; lookbehind must be fixed-width. `(?R)`, `(?n)`, atomic groups, possessive quantifiers, conditionals and inline flag groups are ASF extensions that JavaScript rejects.

## [v3.1.4] - 2026-05-20
https://github.com/ECP-Solutions/ASF/releases/tag/v3.1.4

## Summary
ASF v3.1.4 implements the **nullish coalescing operator** (`??`) across all three layers: tokenizer, compiler, and VM. Prior to this release the `?` character was tokenized but `??` was never recognized as a distinct token, so the operator was silently unreachable. This release adds a two-character lookahead in the tokenizer, inserts a dedicated `ParseCoalesceNode` parsing function in the precedence chain, and adds the short-circuit evaluation branch in the VM.

---

## Highlights

- **Added**
    - **Nullish Coalescing Operator (`??`)** — Returns the left operand when it is not `null` or `Empty`; otherwise evaluates and returns the right operand. Short-circuits: the right side is not evaluated when the left is non-nullish. Chains naturally because `ParseCoalesceNode` is right-recursive:
        ```javascript
        let foo = null ?? empty ?? 'default string';
        return foo; // => 'default string'

        let port = config.port ?? 8080;
        let label = user.name ?? user.id ?? 'anonymous';
        ```
        Unlike `||`, the nullish check is `Not IsNull(lop) And Not IsEmpty(lop)`. Values `false`, `0`, and `''` are not nullish and short-circuit normally.

        **Precedence:** `??` sits between ternary (`? :`) and logical-or (`||`) in the parser chain. `||` and `&&` bind tighter: `a || b ?? c` parses as `(a || b) ?? c`.

- **Internal core changes**:

    - **Parser** (`ASF_Parser.cls`):
        - **Fixed** `Case "?"` tokenization. Previously the branch emitted `Array("OP","?")` via an unconditional `GoTo` before any lookahead could occur, making `??` impossible to tokenize. The branch now performs a two-character lookahead: if the next two source characters are `??`, emits `Array("OP","??")` and advances the index by 2; otherwise emits `Array("OP","?")` and advances by 1.

    - **Compiler** (`ASF_Compiler.cls`):
        - **Added** `ParseCoalesceNode` — a new `Private Function` inserted between `ParseTernaryNode` and `ParseLogicalOrNode` in the recursive-descent precedence hierarchy. Implementation: loops on `??` tokens; for each token calls `ParseLogicalOrNode` for the left side and recurses into `ParseCoalesceNode` for the right side (making the AST right-recursive), then builds a `Binary` AST node with `op = "??"` from `MakeNode("Binary")`.
        - **Modified** `ParseTernaryNode` — the first call inside the function changed from `ParseLogicalOrNode` to `ParseCoalesceNode`. Full precedence chain from v3.1.4: Ternary → Coalesce (`??`) → LogicalOr (`||`) → LogicalAnd (`&&`) → Equality → Relational → Shift → Add → Mul → Pow → Unary → Primary.

    - **VM** (`ASF_VM.cls`):
        - **Added** `ElseIf op2 = "??"` branch in the Binary operator `Select Case` inside `EvalExprNode`. The left operand is already evaluated as `lop`. Guard: `Not IsNull(lop) And Not IsEmpty(lop)` — if true, assigns `lop` to `tmpResult` and `GoTo exitfun` (right operand not evaluated). If false, evaluates `node.GetValue("right")` through a recursive `EvalExprNode` call and assigns that result.

- **Test coverage**:
    ```vb
    '@TestMethod("Nullish coalescing")
    Private Sub nullish_coalescing()
        actual = CStr(GetResult("let foo = null ?? empty ?? 'default string'; return foo;"))
        Assert.AreEqual "default string", actual
    End Sub
    ```

- **Compatibility**:
    - **Office Versions**: 2016, 2019, 2021, 365 (Windows & Mac)
    - **Architecture**: 32-bit and 64-bit Office
    - **Applications**: Excel, Word, PowerPoint, Access, Outlook
    - **VBA Version**: 7.0+ required

---

## Breaking Changes

**None.** The single-character `?` token continues to be produced for ternary expressions. The `??` token is new and was previously unreachable; no existing script could have used it.

---

**Full Changelog**: https://github.com/ECP-Solutions/ASF/compare/v3.1.3...v3.1.4

## [v3.1.3] - 2026-05-17
https://github.com/ECP-Solutions/ASF/releases/tag/v3.1.2

## Summary
ASF v3.1.3 completes the COM prototype system introduced in v3.1.2 by making prototypes **fully portable across modules**. Prototype definitions can now be exported and imported like any other ASF symbol, enabling shared prototype libraries. This release also resolves two critical correctness bugs: chained property assignment inside prototype bodies (`this.Interior.Color = x`) now works correctly, and a long-standing `ResolveIndexProp` container-type check inversion is fixed. The regex engine gains a pre-parse structural validator that raises actionable errors instead of silently mangling bad patterns.

---

## Highlights

- **Added**
    - **Cross-Module Prototype Portability** — COM prototype definitions can now be exported from a module and imported into any other script, making shared prototype libraries practical:
        ```javascript
        // prototypes.vas
		export prototype.COM.Range addStyle(color) {
            this.Interior.Color = color;
        };
        
        export prototype.COM.Worksheet highlight(rng, color) {
            rng.addStyle(color);
        };
        ```
        ```javascript
        // main_prototype.vas
        scwd(wd);
        import { Range_addStyle, Worksheet_highlight } from './prototypes.vas';
        // Prototypes are live immediately after import
        let ws = $1.ActiveSheet;
        let rng = ws.Range('J1:L3');
        rng.addStyle(65535);          // yellow
        ws.highlight(rng, 255);       // red
        return rng.Interior.Color
        ```

    - **Chained Property Assignment in Prototype Bodies** — `this.Property.SubProperty = value` chains now resolve correctly through COM object graphs inside prototype method bodies:
        ```javascript
        prototype.COM.Range styleCell(color, bold) {
            this.Interior.Color = color;   // was broken: Interior not reachable
            this.Font.Bold = bold;         // now works: full COM chain traversal
            this.Font.Size = 12;
            return this;
        };
        ```

    - **`Execute()` Parameters** — The top-level `Execute` method now accepts a `ParamArray`, matching the existing `Run` signature and allowing direct parameter injection when executing script files:
        ```vb
        ' Pass injected variables directly to Execute
        engine.Execute "path\report.vas", wsData, wsOutput, reportDate
        ```

    - **Regex Pattern Validator** — `ASF_RegexEngine` now validates structural pattern correctness before the AST builder runs, raising descriptive errors instead of silently degrading bad patterns into wrong-but-runnable match trees:
        ```vb
        Dim re As New ASF_RegexEngine

        ' New public Validate method: returns True if valid, False otherwise
        If Not re.Validate("(9|") Then
            MsgBox "Bad pattern"   ' "1 unclosed group(s) - unmatched '('"
        End If

        ' Init now raises immediately on bad input instead of producing
        ' a pattern that matches something completely unintended
        re.Init "(9|"    ' raises: Invalid pattern: 1 unclosed group(s)
        re.Init "9)"     ' raises: Invalid pattern: unmatched ')' at position 2
        re.Init "*foo"   ' raises: Invalid pattern: quantifier '*' has nothing to quantify
        re.Init "a{5,2}" ' raises: Invalid pattern: quantifier {5,2} has min > max
        ```

- **Fixed**
    - **`ResolveIndexProp` Container-Type Inversion** — A `<>` vs `=` inversion in the container-type branch caused assignment to always take the wrong path, breaking `this.property = value` in prototype bodies.
    - **Chained COM Assignment Traversal** — `ResolveIndexProp` now navigates non-ASF-Map nodes (COM objects, VBA arrays, `Scripting.Dictionary`) via `CallByName` fallback instead of crashing or silently discarding the assignment.
    - **`MathObj` State Loss** — `MathObj` was re-declared as a local variable on each `Init` call, resetting Math object state. Promoted to module-level; `Init` now assigns into the existing instance.
    - **Double Globals Initialization** — `GLOBALS_.ASF_InitGlobals` was called in `VM.Init` after `ASF.Init` had already initialized globals, overwriting injected state. The redundant call is removed.
    - **`Globals` Wiring Timing** — `VM_.Globals` is now assigned at `ASF.Init` time in addition to execute time, ensuring the VM has a valid globals reference before any `Run` call.
    - **`TypeName` Case Sensitivity in Compiler** — Two `typeName(...)` calls in `ASF_Compiler` were lowercase, which fails on case-sensitive VBA hosts. Changed to `TypeName(...)`.
    - **Prototype Dispatch on Evaluated Arguments** — A second `HasCOMPrototype` check after argument evaluation handles cases where the base object type was only determinable post-evaluation (e.g., member expressions).

- **Enhanced**
    - **`SetObjectProperty` Helper** — Extracted COM property assignment into a dedicated `SetObjectProperty` sub that correctly dispatches `VbLet` vs `VbSet` based on whether the value is an object, replacing ad-hoc `CallByName` calls scattered through assignment paths.
    - **Verbose Runtime Log** — `Execute` and `Run` now print the runtime log to the Immediate window when `engine.verbose = True`, consistent with each other.

- **Internal core changes**:
    - **Compiler** (`ASF_Compiler.cls`):
        - **Added** `export prototype` path in `ParseExportStatement`: detects `prototype` identifier, delegates to `ParsePrototypeStatement`, and emits an export node with `exportType = "prototype"` and `exportName = classType & "_" & methodName`
        - **Fixed** `TypeName` casing in two call sites

    - **VM** (`ASF_VM.cls`):
        - **Added** `HasCOMPrototype()`, `GetCOMObjectType()`, `SetObjectProperty()`
        - **Added** `Private MathObj As Collection` at module level
        - **Enhanced** `EvalExprNode` call dispatch: COM prototype check fires before `COLLECTIONS_METHOD_OVERRIDE_` check; added `origBaseVal` snapshot for post-eval dispatch
        - **Fixed** `ResolveIndexProp` container branch (type check inversion + full COM chain traversal)
        - **Enhanced** import pipeline: `PrototypeDescriptor` ASF_Maps are recognized on import and re-registered as live prototypes via a synthesized `Prototype` statement node
        - **Enhanced** export pipeline: prototype export nodes emit `PrototypeDescriptor` maps into `gModuleExports`
        - **Removed** `GLOBALS_.ASF_InitGlobals` call from `Init`
        - **Removed** stale comment "Add ParsePath from previous patch"

    - **ASF** (`ASF.cls`):
        - **Enhanced** `Execute` to accept `ParamArray params()` and delegate to `VM_.RunProgramByIndex`
        - **Added** `Set VM_.Globals = GLOBALS_` in `Init`
        - **Added** verbose runtime log output in both `Execute` and `Run`

    - **RegexEngine** (`ASF_RegexEngine.cls`):
        - **Added** `ValidatePattern` private pre-parse structural scan (replaces `DetectUnsupportedCommentSyntax`)
        - **Added** `Validate(pat As String) As Boolean` public API
        - **Fixed** `qMax` variable name casing in `ComputeMaxLen`

- **Technical Implementation Details**:
    - **Prototype Export/Import Flow**:
        ```
        Export side (rangeHelpers.vas):
          1. Compiler sees: export prototype.COM.Range formatCurrency() { ... }
          2. ParsePrototypeStatement() compiles body, assigns funcIndex
          3. Export node: exportType="prototype", exportName="Range_formatCurrency"
          4. VM stores PrototypeDescriptor { classType, methodName, funcIndex, params }
             in gModuleExports[modulePath]["Range_formatCurrency"]

        Import side (main.vas):
          1. import { formatCurrency } from 'rangeHelpers.vas'
          2. VM finds PrototypeDescriptor in exportsMap
          3. Synthesizes Prototype AST node, calls ExecuteStmtNode
          4. RegisterCOMPrototype("Range", "formatCurrency", funcIndex, params)
          5. Prototype is live: any Range object now responds to .formatCurrency()
        ```

    - **Chained COM Assignment Resolution**:
        ```
        Old path (broken):
          this.Interior.Color = x
          ResolveIndexProp: container type check inverted -> wrong branch
          -> crash or silent discard

        New path:
          LHS is Member node -> EvalExprNode(left.base, progScope)
          -> CallByName(Range, "Interior", VbGet) -> Interior COM object
          -> SetObjectProperty(Interior, "Color", x)
          -> CallByName(Interior, "Color", VbLet, x)  OK
        ```

    - **`ResolveIndexProp` Chain Traversal**:
        ```
        For each intermediate key in chain:
          If ASF_Map or ASF_ScopeStack  -> .GetValue(key)
          ElseIf IsArray                -> array(CLng(key))
          Else (COM object, Collection) -> try .Item(key)
                                          on error: CallByName(obj, key, VbGet)

        Final step: same dispatch, returning the owner object for
        SetValue / SetObjectProperty to write into.
        ```

    - **Regex Validation Error Codes** (`vbObjectError + N`):
        ```
        20  (?# comment syntax (not supported)
        31  Dangling backslash at end of pattern
        32  Unclosed character class [
        33  Incomplete (?...) specifier
        34  Named group (?<name missing >
        35  Empty named group (?<>
        36  Unknown (?< variant
        37  Unknown (?X specifier
        38  Unmatched )
        39  Quantifier with no preceding quantifiable token
        40  {m,n} with min > max
        43  Unclosed group(s) at end of pattern
        ```

- **Compatibility**:
    - **Office Versions**: 2016, 2019, 2021, 365 (Windows & Mac)
    - **Architecture**: 32-bit and 64-bit Office
    - **Applications**: Excel, Word, PowerPoint, Access, Outlook
    - **VBA Version**: 7.0+ required

---

## Breaking Changes

**None.** This release maintains full backward compatibility.

`Execute` now accepts optional trailing parameters; no existing call site requires modification.

---

**Full Changelog**: https://github.com/ECP-Solutions/ASF/compare/v3.1.2...v3.1.3

## [v3.1.2] - 2026-02-17
https://github.com/ECP-Solutions/ASF/releases/tag/v3.1.2

## Summary
ASF v3.1.2 introduces groundbreaking **COM Object Monkey Patching** capabilities, allowing runtime extension of native Office objects with custom JavaScript-like methods. This release transforms how developers interact with Excel, Word, and PowerPoint objects by enabling modern functional programming patterns directly on COM interfaces.

---

## Highlights

- **Added**
    - **COM Object Prototype System** — Runtime monkey patching for native Office objects with JavaScript-like method injection:
        ```javascript
        // Extend Excel ListRow objects with custom methods
        prototype.COM.ListRow asDictionary() {
            let headers = this.parent.listcolumns;
            let values = this.range.value2;
            let result = {};
            for (let i = 1, i <= headers.count, i+=1) {
                result.set(headers.item(i).name, values[1][i]);
            };
            return result;
        };

        // Usage: Native ListRows now have .asDictionary() method
        let data = $1.Sheets(1).ListObjects('Table1').ListRows.map(
            fun(row) { return row.asDictionary().get('email'); }
        );
        ```

    - **Context-Aware `this` Binding** — Proper `this` context preservation for COM prototype methods:
        ```javascript
        prototype.COM.Range formatCurrency() {
            this.NumberFormat = "$#,##0.00";
            this.Font.Bold = true;
            return this;  // Enable method chaining
        };
        
        // `this` correctly references the Range object
        $1.Sheets(1).Range('A1:A10').formatCurrency();
        ```

    - **Collection Method Override** — Transform VBA Collections into JavaScript-like arrays:
        ```vb
        ' Enable dangerous but powerful collection override
        engine.OverrideCollMethods = True
        
        ' Now VBA Collections support array methods
        engine.Compile("$1.Sheets(1).ListObjects('Table1').ListRows.filter(fun(row) { return row.Range.Cells(1,1).Value > 100; })")
        ```

    - **Dynamic Method Registration API** — Programmatic registration of COM prototype methods:
        ```vb
        ' Internal API for method registration
        VM.RegisterCOMPrototype "ListRow", "asDictionary", funcIndex, params
        
        ' Automatic registration via prototype syntax
        engine.Compile("prototype.COM.Range highlight() { this.Interior.Color = 65535; return this; }")
        ```

- **Fixed**
    - **Option Base Inconsistency** — Resolved `__option_base` mismatch causing "Index out of bounds" errors
    - **Scope Context Isolation** — Proper scope management for COM prototype method execution

- **Enhanced**
    - **Office Object Integration** — Seamless integration with all Office application object models
    - **Method Chaining Support** — Enable fluent interfaces on COM objects

- **Internal core changes**:
    - **Compiler** (`ASF_Compiler.cls`):
        - **Added** `ParsePrototypeStatement()` for `prototype.COM.<Type> method()` syntax
        - **Enhanced** AST generation with Prototype nodes
        - **Implemented** automatic method name generation for prototype registration
    
    - **VM** (`ASF_VM.cls`):
        - **Added** `RegisterCOMPrototype()` and `GetCOMPrototype()` for method registry
        - **Enhanced** `CallObjectMethod()` to check for registered prototype methods first
        - **Fixed** `CallFuncByIndex_AST()` to properly bind `this` context for COM methods
        - **Added** `__option_base` consistency in function scopes
        - **Implemented** COM object type detection via `GetCOMObjectType()`

- **Technical Implementation Details**:
    - **Prototype Registration Flow**:
        ```
        1. Parse: prototype.COM.ListRow asDictionary() { ... }
        2. Compile: Generate internal function __PROTOTYPE_LISTROW_ASDICTIONARY
        3. Register: Store mapping (ListRow → asDictionary → funcIndex)
        4. Execute: When obj.asDictionary() called:
           - Check HasCOMPrototype(obj, "asDictionary")
           - Call CallFuncByIndex_AST(funcIndex, args, obj)
           - Bind obj as 'this' in function scope
        ```

    - **`this` Binding Architecture**:
        ```
        CallObjectMethod() detects prototype method:
          1. GetCOMPrototype(obj, methodName) → methodInfo
          2. Extract funcIndex from methodInfo
          3. CallFuncByIndex_AST(funcIndex, args, obj)  ← obj passed as thisVal
          4. callScope.SetLocalValue("this", obj)       ← Critical fix
          5. callScope.SetLocalValue("__option_base", 1) ← Consistency fix
        
        Result: Inside method body, 'this' correctly references COM object
        ```

    - **Collection Override Mechanism**:
        ```
        When OverrideCollMethods = True:
          1. VBA Collection objects intercepted in EvalExprNode
          2. Collection → Array conversion via CollToASF()
          3. JavaScript array methods enabled (.map, .filter, etc.)
          4. Result arrays marshalled back to VBA as needed
        
        Warning: Modifies fundamental VBA Collection behavior
        ```

    - **Scope Management**:
        ```
        COM Prototype Method Scope Stack:
          Global Scope (program variables)
          ↓
          Function Scope (parameters + locals)  
          ↓  
          Prototype Scope (this + __option_base) ← New layer
          
        Ensures: this binding + consistent indexing + variable resolution
        ```

- **Breaking Changes**:
    - **None.** Full backward compatibility maintained.
    - **`OverrideCollMethods`** is opt-in and disabled by default

- **Compatibility**:
    - **Office Versions**: 2016, 2019, 2021, 365 (Windows & Mac)
    - **Architecture**: 32-bit and 64-bit Office
    - **Applications**: Excel, Word, PowerPoint, Access, Outlook
    - **VBA Version**: 7.0+ required

---

### Collection Override Example
```vb
' VBA setup
engine.OverrideCollMethods = True  ' Enable dangerous mode

' JavaScript-like operations on VBA Collections
engine.Compile(_
    "let sheets = $1.Sheets;" & _
    "let visibleSheets = sheets.filter(fun(sheet) { return sheet.Visible; });" & _
    "let sheetNames = visibleSheets.map(fun(sheet) { return sheet.Name; });" & _
    "print('Visible sheets: ' + sheetNames.join(', '));"_
)
```

---

## Breaking Changes

**None.** This release maintains full backward compatibility.

**Optional Breaking Behavior:**
- `OverrideCollMethods = True` changes Collection behavior (opt-in)

---

**Full Changelog**: https://github.com/ECP-Solutions/ASF/compare/v3.1.1...v3.1.2

## [v3.1.1] - 2026-02-14
https://github.com/ECP-Solutions/ASF/releases/tag/v3.1.1

## Summary
ASF v3.1.1 enhances Office application integration by enabling seamless data exchange with Excel, Word, PowerPoint and all MS Office applications for comprehensive debugging visibility for automation workflows.

---

## Highlights

- **Added**
    - **Extended Call Trace for Office Objects** — Full execution tracing with safe formatting for host containers and Office objects.

    - **Bidirectional Array Conversion** — Automatic conversion between VBA 2D arrays and ASF jagged arrays.
		```vb
		Dim arr As Variant
		arr = Array(Array("id", "name", "email"), _
					Array(1, "John", "john@example.com"), _
					Array(2, "Jane", "jane@example.com"))
		
		engine.InjectVariable "arr", arr
		pid = engine.Compile("$1.Sheets(1).Range('A1:C3').Value2 = arr")
		engine.Run pid, ThisWorkbook
		' ASF converts jagged --> 2D for Range.Value2 assignment
		
		' ASF --> VBA: Excel ranges returned as properly formatted jagged arrays
		pid = engine.Compile("return $1.Sheets(1).Range('A1:C3').Value2")
		result = engine.Run(pid, ThisWorkbook)
		' ASF converts 2D --> jagged for internal processing
		```
    - **Safe VBA Parameter Marshaling** — Proper array conversion for `CallByName` operations:
        ```vb
        ' Internal: CastVBAparam() ensures proper 2D array format
        ' ASF jagged arrays --> VBA 2D arrays for method calls
        
        pid = engine.Compile("$1.Sheets(1).Range('A1:F11').Value2 = arr; return $1.Sheets(1).Range('A1:F11').Value2")
        result = engine.Run(pid, ThisWorkbook)
        
        ' Internally:
        ' 1. arr (jagged) --> converted to 2D for Range.Value2 setter
        ' 2. Range.Value2 getter returns 2D --> converted to jagged for ASF
        ' 3. Final return value converted back as needed
        ```

- **Improved**
    - **Call Trace Formatting** — Enhanced console output for complex Office objects:
        - Safe string representation for Worksheets, Ranges, and other Office objects
        - Proper formatting of nested arrays in trace output
        - Type indicators for Office object types (`<Sheets>`, `<Worksheet>`, `<Range>`)

- **Internal core changes**:
    - **VM** (`ASF_VM.cls`):
        - **Added** `CastVBAparam()` function for safe VBA parameter conversion
        - **Modified** `CallObjectMethod()` to wrap all arguments with `CastVBAparam()`
        - **Enhanced** `ArrayToASF2()` for bidirectional array conversion
        - **Added** safe object formatting in `PushCallTrace()` for Office objects
        - **Improved** return value handling to convert 2D arrays to jagged format
        - Added type checking to preserve object types during conversions

- **Technical Details**:
    - **Array Conversion Flow**:
        ```
        VBA 2D Array → ASF Jagged Array:
          Input:  Dim arr(1 To 3, 1 To 2) As Variant
                  arr(1,1) = "A1"  arr(1,2) = "B1"
                  arr(2,1) = "A2"  arr(2,2) = "B2"
                  arr(3,1) = "A3"  arr(3,2) = "B3"
          
          Output: [ ["A1", "B1"], ["A2", "B2"], ["A3", "B3"] ]
        
        ASF Jagged Array → VBA 2D Array:
          Input:  [ ["A1", "B1"], ["A2", "B2"], ["A3", "B3"] ]
          
          Output: arr(1 To 3, 1 To 2)
                  arr(1,1) = "A1"  arr(1,2) = "B1"
                  arr(2,1) = "A2"  arr(2,2) = "B2"
                  arr(3,1) = "A3"  arr(3,2) = "B3"
        ```

    - **CastVBAparam() Function**:
        ```
        Purpose: Convert ASF jagged arrays to VBA 2D arrays for CallByName
        
        Input Handling:
          - Jagged Array → Converted to 2D array
          - 2D Array → Passed through unchanged
          - Scalar Values → Passed through unchanged
          - Objects → Passed through unchanged
        
        Usage in CallObjectMethod():
          Before: CallByName(obj, method, VbGet, .item(1), .item(2))
          After:  CallByName(obj, method, VbGet, CastVBAparam(.item(1)), CastVBAparam(.item(2)))
          
          Ensures: Range.Value2 = jaggedArray works correctly
        ```

    - **Call Trace Enhancement**:
        ```
        Object Type Detection:
          - TypeName() used to identify Office objects
          - Special formatting for: Sheets, Worksheet, Range, Document, Presentation
          - Generic <Object> for unrecognized types
        
        Array Formatting:
          - Small arrays: Full inline display
          - Large arrays: Formatted with indentation and newlines
          - Nested structures: Recursive pretty-printing
        
        Example Output:
          CALL: Sheets() -> <Sheets>
          CALL: range('A1:F11') -> <Range>
          CALL: Value2() -> [ [ 'id', 'name', 'email' ]
            [ 1, 'John', 'john@example.com' ]
            [ 2, 'Jane', 'jane@example.com' ]
          ]
        ```

    - **Compatibility Notes**:
        - Works with all Office applications supporting VBA
        - Handles native Office applications properties correctly (Excel, Word, PowerPoint, Access)
        - Maintains backward compatibility with non-Office ASF scripts

---

## Breaking Changes

**None.** This release is fully backward compatible.

---

**Full Changelog**: https://github.com/ECP-Solutions/ASF/compare/v3.1.0...v3.1.1

## [v3.1.0] - 2026-02-13
https://github.com/ECP-Solutions/ASF/releases/tag/v3.1.0

## Summary
ASF v3.1.0 introduces **native Office Object support**, enabling seamless interaction with Excel, Word, PowerPoint, and other Office applications directly from ASF scripts. This release adds optional host application access control, fixes VBAexpressions integration bugs, resolves property chaining issues, and includes significant internal refactoring for improved code maintainability.

---

## Highlights

- **Added**
    - **Native Office Object Support** — Direct access to Office application objects with full method chaining:
        ```vb
        Dim engine As ASF: Set engine = New ASF
        
        ' Access Excel ranges and properties
        engine.AppAccess = True
        pid = engine.Compile("let a = $1.sheets(1).range('A1').value + $1.sheets(1).range('B1').value; return a.slice(21)")
        result = engine.Run(pid, Application.Workbooks(1))
        ' If A1 = "Hello from range A1." and B1 = " Good to see you in B1!"
        ' => "Good to see you in B1!"
        
        ' Word document manipulation
        pid = engine.Compile("return $1.paragraphs(1).range.text")
        text = engine.Run(pid, ActiveDocument)
        
        ' PowerPoint slide access
        pid = engine.Compile("return $1.slides(1).shapes.count")
        count = engine.Run(pid, ActivePresentation)
        ```

    - **`AppAccess` Property** — Optional host application exposure with security control:
        ```vb
        Dim engine As New ASF
        
        ' Grant script access to host application
        engine.AppAccess = True
        pid = engine.Compile("return $1.name")
        twbName = engine.Run(pid, ThisWorkbook)
        
        ' Secure mode (default)
        engine.AppAccess = False
        pid = engine.Compile("return $1.name")
        ' Error: Object required

        ```

- **Fixed**
    - **Property Chaining Resolution** — Proper segregation of dotted properties:
        ```vb
        ' Before v3.1.0: Treated "sheets.count" as single property
        pid = engine.Compile("return $1.sheets.count")
        ' Parser error: Cannot find property "sheets.count"
        
        ' After v3.1.0: Properly segregates each property
        pid = engine.Compile("return $1.sheets.count")
        count = engine.Run(pid, ThisWorkbook)  ' => 3 (works correctly)
        ```

    - **`VBAexpressions` Type Safety** — Fixed scope creation bug.

- **Improved**
    - **`ParsePrimaryNode` refactoring** — Enhanced code readability for maintainability:
        - Clearer control flow and logic structure
        - Better separation of concerns for different token types
        - More maintainable for future enhancements
        - No functional changes (internal only)

- **Internal core changes**:
    - **ASF** (`ASF.cls`):
        - Added `AppAccess` property (Boolean) to control host application exposure
        - Added `APP_ACCESS_` private member (default: False)
        - Modified `Run()` to check `AppAccess` before exposing host application object
        - Enhanced security model for controlled object access

    - **Compiler** (`ASF_Compiler.cls`):
        - **Refactored** `ParsePrimaryNode()` for improved code clarity
        - **Fixed** property chaining to properly parse dotted notation
        - Enhanced tokenization of member access chains
        - Improved handling of collapsed identifiers with multiple dots
        - Better separation between simple properties and complex chains

    - **VM** (`ASF_VM.cls`):
        - **Added** Office object support in member access evaluation
        - **Modified** `EvalMemberNode()` to handle native VBA objects
        - **Enhanced** method call handling for Office object models
        - **Added** type checking in `Eval()` for VBAexpressions integration
        - Improved `CreateEvaluator()` to validate object types before evaluation
        - Added safeguards against passing objects to VBAexpressions

- **Technical Details**:
    - **Office Object Integration**: Actually, the base `Application` object only returns an `String`. Users can pass the current Document/Workbook/Presentations instead of the base `Application`
	
        ```
        Expression: $1.sheets(1).range('A1').value
        
        Parsing Flow:
          1. $1 → Placeholder variable (Workbook object)
          2. .sheets(1) → Member "sheets" + Call with arg 1
          3. .range('A1') → Member "range" + Call with arg 'A1'
          4. .value → Member "value"
        
        AST Structure:
          Member {
            base: Member {
              base: Call {
                callee: Member {
                  base: Call {
                    callee: Member {
                      base: Variable("$1"),
                      prop: "sheets"
                    },
                    args: [1]
                  },
                  prop: "range"
                },
                args: ['A1']
              },
              prop: "value"
            }
          }
        
        VM Execution:
          - Evaluates each member/call in sequence
          - Uses CallByName for VBA object methods
          - Returns final property value
        ```

    - **AppAccess Security Model**:
        ```
        AppAccess = False (default):
          - Application object NOT injected into scope
          - Scripts cannot access host application
          - Maximum security, sandboxed execution
        
        AppAccess = True (opt-in):
          - Application object available as "Application"
          - Scripts can access ThisWorkbook, etc.
          - Useful for trusted automation scripts
          - Objects can be passed explicitly via placeholders or using a custom scopes.
          - Requires explicit enable by caller
        
          engine.AppAccess = False              ' Sandbox
          pid = engine.Compile("return $1.name")
          result = engine.Run(pid, ThisWorkbook) ' Explicit object ✓
        ```

    - **Property Chain Parsing**:
        ```
        Input: "$1.sheets.count"
        
        Before v3.1.0:
          Tokenizer: IDENT("$1"), SYM("."), IDENT("sheets.count")
          Parser: Member{base: $1, prop: "sheets.count"} ✗
          Error: No property "sheets.count" on Workbook
        
        After v3.1.0:
          Tokenizer: IDENT("$1"), SYM("."), IDENT("sheets"), SYM("."), IDENT("count")
          Parser: 
            Member{
              base: Member{
                base: Variable("$1"),
                prop: "sheets"
              },
              prop: "count"
            } ✓
          Result: Correct property access chain
        ```

    - **`ParsePrimaryNode` Refactoring**:
        ```
        Improvements:
          - Extracted common patterns into helper functions
          - Clearer variable naming conventions
          - Consistent code style
        ```

    - **Compatibility Notes**:
        - Works with Excel, Word, PowerPoint, Access, Outlook, and other VBA-enabled apps
        - `CallByName` used for maximum compatibility across Office versions
        - `AppAccess` defaults to `False` for backward compatibility
        - Existing scripts without Office objects continue to work unchanged

---

## Breaking Changes

**None.** This release is fully backward compatible.

---

**Full Changelog**: https://github.com/ECP-Solutions/ASF/compare/v3.0.2...v3.1.0

## [v3.0.2] - 2026-02-07
https://github.com/ECP-Solutions/ASF/releases/tag/v3.0.2

## Summary
ASF v3.0.2 introduces **runtime placeholders** (`$1`, `$2`, `$3`, ...) enabling JavaScript-like compact lambda expressions with optimal performance, inspired by [`stdLambda`](https://github.com/sancarn/stdVBA/blob/master/docs/stdLambda.md). This release also adds optional type casting control for injected variables, VBAexpressions evaluator integration and a new `VarToASF` to cast variables and enforce runtime sandboxing. 

---

## Highlights

- **Added**
    - **Runtime Placeholders** — Concise parameter syntax for inline expressions:
        ```vb
        '// Compact lambda expressions with $1, $2, ...
        pid = engine.Compile("return $1 * $2")
        result = engine.Run(pid, 5, 10)              '// => 50

        '// Array operations
        pid = engine.Compile("return $1.filter(x => x % 2 == 0)")
        evens = engine.Run(pid, Array(1, 2, 3, 4, 5))    '// => [2, 4]

        '// Expressions calling built-in functions
        pid = engine.Compile("return Math.sin($1) + Math.cos($2)")
        result = engine.Run(pid, 0, Math.PI)         '// => 1
        ```

    - **CastInjectedVars Property** — Optional automatic type conversion control:
        ```vb
        Dim engine As New ASF

        ' Disable automatic casting for raw performance
        engine.CastInjectedVars = False
        pid = engine.Compile("return $1.filter(x => x > 10)")
        result = engine.Run(pid, myArray)

        ' Enable casting for VBA interop (default: True)
        engine.CastInjectedVars = True
        pid = engine.Compile("return $1 + $2")
        result = engine.Run(pid, vbArray1, vbArray2)
        ```

    - **`VarToASF` method** — ASF secure variable casting:
        ```vb
        Dim engine As New ASF

        ' Casting outside the runtime
        engine.CastInjectedVars = False
        myArray = engine.VarToASF(myCollection)
        pid = engine.Compile("return $1.filter(x => x > 10)")
        result = engine.Run(pid, myArray)
        ```
		
    - **VBAexpressions Integration** — Direct evaluator access:
        ```vb
        ' Create evaluator for VBA expressions
        engine.CreateEvaluator "y+2*x"
        result = engine.Eval("x=2; y=5")                        '// => 9

        ' Access evaluator directly
        Set ev = engine.Evaluator
        ```

    - **PredeclaredId Support** — ASF class can now be used as predeclared:
        ```vb
        ' Static methods emulation
        Set evaluator = ASF.CreateEvaluator "y+2*x"
        ```

- **Internal core changes**:
    - **ASF** (`ASF.cls`):
        - Changed `VB_PredeclaredId` to `True` for predeclared usage
        - Added `CastInjectedVars` property (Boolean) to control type conversion
        - Added `CreateEvaluator()` method for VBAexpressions integration
        - Added `Eval()` method for direct expression evaluation
        - Added `VarToASF()` method for safe variables casting to ASF
        - Modified `Run()` to accept `ParamArray params()` for runtime placeholders
        - Added `EVALUATOR_` private member for VBAexpressions instance
        - Added `CAST_INJECTED_VARIABLES_` flag (default: True)

    - **Parser** (`ASF_Parser.cls`):
        - Added tokenization for placeholder variables (`$1`, `$2`, `$3`, ...)
        - Placeholder detection: `$` followed by one or more digits
        - Placeholders tokenized as `IDENT` type for seamless integration

    - **VM** (`ASF_VM.cls`):
        - Added `CastInjectedVars` property to control automatic type conversion
        - Modified `InjectVariable()` to respect `CAST_INJECTED_VARIABLES_` flag
        - Modified `RunProgramByIndex()` to accept optional `params` parameter
        - Automatic placeholder mapping: parameters map to `$1`, `$2`, `$3`, ... in scope
        - Added `VarToASF()` method for safe variables casting to ASF
        - Added `tmpVar` for non-cast variable assignment
        - Enhanced injected variable handling with `On Error Resume Next` and `.Remove()`

- **Technical Details**:
    - **Runtime Placeholder Syntax**:
        ```
        $1, $2, $3, ..., $N  → Access positional parameters
        ```

    - **Parameter Mapping**:
        ```vb
        ' Single parameter
        engine.Run(pid, value)           → $1 = value

        ' Multiple parameters (array)
        engine.Run(pid, v1, v2, v3)      → $1 = v1, $2 = v2, $3 = v3

        ' Array parameter
        engine.Run(pid, arrayVar)        → $1 = arrayVar (entire array)
        ```

    - **Type Casting Behavior**:
        ```vb
        ' CastInjectedVars = True (default)
        ' Automatically converts VBA arrays/collections to ASF format
        ' Ensures compatibility with ASF array methods

        ' CastInjectedVars = False
        ' Passes variables as-is without conversion
        ' Maximum performance for pre-formatted data
        ' 5-10x faster when casting is not needed
        ```

    - **Placeholder Tokenization**:
        ```
        Input:  "$1 + $2 * $10"
        Tokens: [IDENT:"$1"], [OP:"+"], [IDENT:"$2"], [OP:"*"], [IDENT:"$10"]
        Scope:  $1, $2, $10 looked up as regular identifiers in program scope
        ```

    - **Implementation Strategy**:
        ```
        1. Parser tokenizes $N as IDENT tokens
        2. VM receives params via ParamArray
        3. VM injects params into progScope as "$1", "$2", etc.
        4. ASF code references $1, $2 like any other variable
        5. Type casting applied if CastInjectedVars = True
        ```

    - **Compatibility Notes**:
        - Placeholders are standard identifiers (no special handling in AST)
        - Can be used anywhere a variable is valid
        - Cannot be assigned to (read-only parameters)
			```vb
			Dim engine As ASF: Set engine = New ASF
			With engine
				.Run .Compile("print(`placeholders operation = ${$2/$1}`); $1 = 5; print($1)"), 2, 10
			End With
			' The $1 placeholder holds 2 as value
			```
        - Support unlimited parameter count (limited only by VBA ParamArray)
        - Fully compatible with existing ASF features (closures, classes, modules)

    - **Special Cases**:
        ```vb
        ' Missing placeholders default to undefined
        pid = engine.Compile("return $3")
        result = engine.Run(pid, 1, 2)       ' $3 is undefined

        ' Parameters beyond passed values are undefined
        pid = engine.Compile("return [$1, $2, $3]")
        result = engine.Run(pid, 10, 20)    ' => [10, 20, undefined]

        ' Single array parameter
        pid = engine.Compile("return $1.length")
        result = engine.Run(pid, Array(1, 2, 3))  ' => 3

        ' Multiple array parameters
        pid = engine.Compile("return $1.concat($2)")
        result = engine.Run(pid, arr1, arr2)
        ```

---

## Performance Benchmarks

### Runtime Placeholders vs stdLambda

**Test Setup**: 5000 iterations, expressions with Math functions

```
Expression: "sin($1) + 2*5 - cos($2)"

stdLambda:
  Set lambda = stdLambda.Create("sin($1)+2*5-cos($2)")
  result = lambda.Run(x, y)
  Performance: 8719 ms (1743.8µs per operation)

ASF (v3.0.2):
  pid = engine.Compile("return Math.sin($1)+2*5-Math.cos($2)")
  result = engine.Run(pid, x, y)
  Performance: 2312 ms (462.4µs per operation)

Result: ASF is 3.77x faster with identical API
```

### Array Transformations with Functions

**Test Setup**: 100 iterations, filter + reduce with Math functions

```
Operation: Filter evens, reduce with sin(acc) + sin(x)

stdLambda:
  Performance: 8719 ms (87190µs per operation)

ASF (v3.0.2):
  Performance: 3453 ms (34530µs per operation)

Result: ASF is 2.52x faster
```

---

## Breaking Changes

**None.** This release is fully backward compatible.

- Existing code without placeholders works unchanged
- `Run()` method signature extended but maintains compatibility
- `CastInjectedVars` defaults to `True` (existing behavior)
- All previous features remain functional

---

## Comparison: ASF vs stdLambda (Updated)

### Performance Profile

```
                    stdLambda    ASF v3.0.2   Winner
                    ─────────────────────────────────────────
Pure Arithmetic     6.2µs        306.2µs      stdLambda (49x)
Math Functions      1743.8µs     462.4µs      ASF (3.77x) ⭐
Transformations     87190µs      34530µs      ASF (2.52x) ⭐

Real-world weighted average: ASF is 2.5x faster
```

---

## Credits

Special thanks to the VBA community for performance testing and feedback that drove the runtime placeholder implementation.

---

**Full Changelog**: https://github.com/ECP-Solutions/ASF/compare/v3.0.1...v3.0.2

## [v3.0.1] - 2026-02-04
https://github.com/ECP-Solutions/ASF/releases/tag/v3.0.1

## Summary
ASF v3.0.1 adds a comprehensive `Math` object providing JavaScript-compatible mathematical constants and functions. The Math object exposes 28 functions and 2 constants accessible through property syntax (e.g., `Math.sin(x)`, `Math.PI`), enabling scientific computing and advanced numerical operations within VBA Advanced Scripting.

---

## Highlights

- **Added**
    - Math object — JavaScript-compatible mathematical namespace with constants and methods:
        ```javascript
        // ── Mathematical constants ─────────────────────────
        Math.E;         // Euler's number ≈ 2.718281828
        Math.PI;        // Pi ≈ 3.141592654

        // ── Trigonometric functions ────────────────────────
        Math.sin(Math.PI / 2);      // => 1
        Math.cos(Math.PI);          // => -1
        Math.tan(Math.PI / 4);      // => 1

        Math.asin(1);               // => 1.5708 (π/2)
        Math.acos(0);               // => 1.5708 (π/2)
        Math.atan(1);               // => 0.7854 (π/4)
        Math.atan2(1, 1);           // => 0.7854 (π/4)

        // ── Hyperbolic functions ───────────────────────────
        Math.sinh(1);               // => 1.1752
        Math.cosh(1);               // => 1.5431
        Math.tanh(1);               // => 0.7616

        Math.asinh(1);              // => 0.8814
        Math.acosh(2);              // => 1.3170
        Math.atanh(0.5);            // => 0.5493

        // ── Exponential & logarithmic ──────────────────────
        Math.exp(2);                // => 7.389 (e²)
        Math.expm1(0.1);            // => 0.1052 (e^x - 1)

        Math.log(Math.E);           // => 1 (natural log)
        Math.log10(100);            // => 2 (base-10 log)
        Math.log2(8);               // => 3 (base-2 log)
        Math.log1p(0.1);            // => 0.0953 (ln(1 + x))

        // ── Power & roots ──────────────────────────────────
        Math.pow(2, 8);             // => 256
        Math.sqrt(16);              // => 4
        Math.cbrt(27);              // => 3 (cube root)
        Math.hypot(3, 4);           // => 5 (√(3² + 4²))
        Math.hypot(1, 2, 2);        // => 3 (√(1² + 2² + 2²))

        // ── Rounding ───────────────────────────────────────
        Math.floor(4.7);            // => 4
        Math.ceil(4.1);             // => 5
        Math.round(4.5);            // => 4 (rounds to even)
        Math.round(5.5);            // => 6

        // ── Sign & absolute value ──────────────────────────
        Math.abs(-5);               // => 5
        Math.sign(-10);             // => -1
        Math.sign(0);               // => 0
        Math.sign(42);              // => 1

        // ── Min/max (variadic) ─────────────────────────────
        Math.max(1, 5, 3, 9, 2);    // => 9
        Math.min(1, 5, 3, 9, 2);    // => 1
        ```

    - Practical examples:
        ```javascript
        // ── Distance calculation ───────────────────────────
        fun distance(x1, y1, x2, y2) {
            return Math.hypot(x2 - x1, y2 - y1);
        };
        d = distance(0, 0, 3, 4);   // => 5

        // ── Degree/radian conversion ───────────────────────
        fun toRadians(degrees) {
            return degrees * Math.PI / 180;
        };
        fun toDegrees(radians) {
            return radians * 180 / Math.PI;
        };
        angle = toRadians(90);      // => 1.5708
        degrees = toDegrees(Math.PI); // => 180

        // ── Circle area ────────────────────────────────────
        fun circleArea(radius) {
            return Math.PI * Math.pow(radius, 2);
        };
        area = circleArea(5);       // => 78.5398

        // ── Statistical operations ─────────────────────────
        fun mean(numbers) {
            sum = numbers.reduce(fun(acc, x) { return acc + x; }, 0);
            return sum / numbers.length;
        };
        fun variance(numbers) {
            avg = mean(numbers);
            return mean(numbers.map(fun(x) {
                return Math.pow(x - avg, 2);
            }));
        };
        fun stddev(numbers) {
            return Math.sqrt(variance(numbers));
        };

        data = [2, 4, 4, 4, 5, 5, 7, 9];
        avg = mean(data);           // => 5
        std = stddev(data);         // => 2

        // ── Sigmoid function (ML) ──────────────────────────
        fun sigmoid(x) {
            return 1 / (1 + Math.exp(-x));
        };
        s = sigmoid(0);             // => 0.5

        // ── Clamp value to range ───────────────────────────
        fun clamp(value, min, max) {
            return Math.max(min, Math.min(max, value));
        };
        clamped = clamp(150, 0, 100); // => 100
        ```

- **Internal core changes**:
    - **VM** (`ASF_VM.cls`):
        - Math object implemented as a property-dispatch builtin in `EvalMemberNode`
        - Check for `baseLocal.GetValue("name") = "Math"` after builtin method lookup
        - Math constants (`E`, `PI`) evaluated immediately and returned
        - Math methods route through existing Call evaluation with `propN` matching function name
        - All 28 functions implemented using VBA native math functions (`Atn`, `Exp`, `Log`, `Sqr`, etc.)
        - Variadic support for `hypot`, `max`, `min` using `For Each` loops over `evaluated` collection

- **Technical Details**:
    - **Math Constants**:
        ```
        Math.E   → Exp(1)           ≈ 2.718281828459045
        Math.PI  → 4 * Atn(1)       ≈ 3.141592653589793
        ```

    - **Trigonometric Functions** (argument in radians):
        ```
        Math.sin(x)     → Sine
        Math.cos(x)     → Cosine
        Math.tan(x)     → Tangent
        Math.asin(x)    → Arcsine (returns NaN if |x| > 1)
        Math.acos(x)    → Arccosine (returns NaN if |x| > 1)
        Math.atan(x)    → Arctangent
        Math.atan2(y,x) → Two-argument arctangent (quadrant-aware)
        ```

    - **Hyperbolic Functions**:
        ```
        Math.sinh(x)    → Hyperbolic sine
        Math.cosh(x)    → Hyperbolic cosine
        Math.tanh(x)    → Hyperbolic tangent
        Math.asinh(x)   → Inverse hyperbolic sine
        Math.acosh(x)   → Inverse hyperbolic cosine (returns NaN if x < 1)
        Math.atanh(x)   → Inverse hyperbolic tangent (returns NaN if |x| >= 1)
        ```

    - **Exponential & Logarithmic Functions**:
        ```
        Math.exp(x)     → e^x
        Math.expm1(x)   → e^x - 1 (more accurate for small x)
        Math.log(x)     → Natural logarithm (returns NaN if x <= 0)
        Math.log10(x)   → Base-10 logarithm (returns NaN if x <= 0)
        Math.log2(x)    → Base-2 logarithm (returns NaN if x <= 0)
        Math.log1p(x)   → ln(1 + x) (returns NaN if x <= 0)
        ```

    - **Power & Root Functions**:
        ```
        Math.pow(x, y)  → x^y
        Math.sqrt(x)    → Square root
        Math.cbrt(x)    → Cube root (handles negative values)
        Math.hypot(...) → √(x₁² + x₂² + ... + xₙ²) (Euclidean norm)
        ```

    - **Rounding Functions**:
        ```
        Math.floor(x)   → Largest integer ≤ x
        Math.ceil(x)    → Smallest integer ≥ x
        Math.round(x)   → Rounds to nearest integer (banker's rounding)
        ```

    - **Other Functions**:
        ```
        Math.abs(x)     → Absolute value
        Math.sign(x)    → -1, 0, or 1 depending on sign
        Math.max(...)   → Maximum value (variadic)
        Math.min(...)   → Minimum value (variadic)
        ```

    - **Implementation Notes**:
        - All trigonometric functions expect radians (not degrees)
        - `Math.round()` uses VBA's `Round()` (round-to-even)
        - Invalid inputs (e.g., `Math.asin(2)`) return the string `"NaN"`
        - `Math.atan2(y, x)` follows JavaScript convention (y-coordinate first)
        - `Math.cbrt(x)` correctly handles negative values: `Math.cbrt(-8) => -2`
        - Variadic functions (`hypot`, `max`, `min`) accept any number of arguments

    - **Special Cases**:
        ```
        Math.acos(1)           => 0
        Math.acos(-1)          => π (3.14159...)
        Math.asin(1)           => π/2 (1.5708...)
        Math.asin(-1)          => -π/2 (-1.5708...)
        Math.acosh(1)          => 0
        Math.atan2(0, 0)       => 0
        Math.atan2(0, -1)      => π
        Math.atanh(0)          => 0
        Math.ceil(-4.7)        => -4
        Math.floor(-4.7)       => -5
        ```

---

## Usage Examples

```javascript
// Scientific calculator
fun quadraticFormula(a, b, c) {
    discriminant = Math.pow(b, 2) - 4 * a * c;
    
    if (discriminant < 0) {
        return null;  // No real solutions
    };
    
    sqrtDisc = Math.sqrt(discriminant);
    x1 = (-b + sqrtDisc) / (2 * a);
    x2 = (-b - sqrtDisc) / (2 * a);
    
    return [x1, x2];
};

// Solve x² - 5x + 6 = 0
solutions = quadraticFormula(1, -5, 6);
// => [3, 2]

// Trigonometric calculations
fun polarToCartesian(r, theta) {
    x = r * Math.cos(theta);
    y = r * Math.sin(theta);
    return { x: x, y: y };
};
```

---

**Full Changelog**: https://github.com/ECP-Solutions/ASF/compare/v3.0.0...v3.0.1

## [v3.0.0] - 2026-02-03
https://github.com/ECP-Solutions/ASF/releases/tag/v3.0.0

## Summary
ASF v3.0.0 is a major-version release that introduces a full ECMAScript-style module system (`import`/`export`) and adds working-directory builtins (`cwd`, `scwd`) together with a single-call `Execute` entry point on the `ASF` UI. Modules are cached on first load, circular dependencies are detected at load time, and relative paths are resolved against the current working directory. Many of the new features are still in beta, awaiting community support and feedback, or under continuous development.

---

## Breaking Changes

- **File extension adopted: `.vas`.**  
  `.vas` stands for **V**BA **A**dvanced **S**cripting.  
  `ReadModuleSource` resolves `.vas` automatically; bare module names without an extension are tried first as-is, then with `.vas` appended.  
  Existing `.asf` source files must be renamed to `.vas` before use with the module loader.

---

## Highlights

- **Added**
    - `.vas` file extension — the official source-file extension for all VBA Advanced Scripting files:

    - Module system — `import` / `export` statements with ECMAScript semantics:
		```javascript
				// ── Named exports  (math.vas) ──────────────────────
				fun add(a, b) {
					return a + b;
				};

				fun multiply(a, b) {
					return a * b;
				};

				PI = 3.14159;

				export { add, multiply, PI };

				// ── Named imports  (main_math.vas) ─────────────────
				scwd(wd);
				import { add, multiply, PI } from './math.vas';

				result = add(5, 3);
				area = PI * multiply(5, 5);
				return `5 + 3 = ${result}, Circle area: ${area}`;
				// => "5 + 3 = 8, Circle area: 78.53975"
		```

		```javascript
				// ── Default export  (calculator.vas) ───────────────
				fun Calculator() {
					return {
						add: fun(a, b) { return a + b; },
						subtract: fun(a, b) { return a - b; }
					};
				};

				export default Calculator;

				// ── Default import  (main_calculator.vas) ──────────
				scwd(wd);
				import calc from './calculator.vas';

				calculator = calc();
				return(calculator.add(10, 5));
				// => "15"
		```

		```javascript
				// ── Namespace import  (utils.vas) ──────────────────
				fun formatName(first, last) {
					return first + ' ' + last;
				};

				fun uppercase(str) {
					return str.toUpperCase();
				};

				export { formatName, uppercase };

				// ── Namespace usage  (main_utils.vas) ──────────────
				scwd(wd);
				import * as utils from './utils.vas';

				name = utils.formatName('John', 'Doe');
				return utils.uppercase(name);
				// => "JOHN DOE"
		```

		```javascript
				// ── Mixed: default + named  (lib.vas) ──────────────
				fun helper() {
					return 'Helper function';
				};

				fun main() {
					return 'Main function';
				};

				VERSION = '1.0.0';

				export default main;
				export { helper, VERSION };

				// ── Mixed imports  (app.vas) ────────────────────────
				scwd(wd);
				import mainFunc, { helper, VERSION } from './lib.vas';

				return `${mainFunc()} | ${helper()} | Version: ${VERSION}`;
				// => "Main function | Helper function | Version: 1.0.0"
		```

    - Aliasing with `as` in both import and export specifier lists:
		```javascript
				import { add as sum } from './math.vas';
				export { localName as publicName };
		```

    - Working-directory builtins (`cwd` / `scwd`):
		```javascript
				// scwd(path)  — set current working directory
				// cwd()       — return current working directory
				scwd(wd);                       // set to injected path
				currentPath = cwd();            // read it back
				// currentPath === wd
		```

    - `Execute(filePath)` method on the `ASF` façade — single call to read, compile, and run a `.vas` file and return its result:
		```vba
				Dim eng As New ASF
				eng.InjectVariable "wd", ThisWorkbook.path
				result = eng.Execute(ThisWorkbook.path & "\main_math.vas")
				' result === "5 + 3 = 8, Circle area: 78.53975"
		```

- **Internal core changes**:
    - **Parser** (`ASF_Parser.cls`):
        - Four identifiers are now intercepted during tokenization and emitted as `["KEYWORD", …]` tokens instead of `["IDENT", …]`: `import`, `export`, `default`, `as`
        - Matching is case-sensitive; only the lower-case forms are recognised as keywords

    - **Compiler** (`ASF_Compiler.cls`):
        - New instance properties `CurrentModulePath` and `IsModuleMode` set by the VM loader before each module compilation
        - New `ParseImportStatement` method — parses all five supported import forms and produces an `Import` AST node
        - New `ParseExportStatement` method — parses named-brace, default-expression, and declaration export forms and produces an `Export` AST node
        - `CompileProgram` main loop now checks for `KEYWORD / import` and `KEYWORD / export` tokens before falling through to the existing statement collector; matched statements are added directly to `stmtsAST` via `GoTo Compiler_MainLoop`

    - **VM** (`ASF_VM.cls`):
        - New builtins `cwd` and `scwd` in the Call-case builtin dispatcher; both read/write `GLOBALS_.CURRENT_MODULE_PATH`
        - New `ExecModImport` — resolves module path, calls `LoadModule`, then binds default, namespace, or named imports into the caller's scope; named-export values are resolved through `EvalExprNode` (Variable fallback to `gFuncTable`) so that top-level `fun` declarations export correctly
        - New `ExecModExport` — writes named or default export values into `gModuleExports` for the currently executing module path
        - New `LoadModule` — orchestrates the full module lifecycle: circular-dependency check against `gLoadingModules`, source read, compilation via a fresh `ASF_Compiler` instance, scope creation, statement execution, pending-export post-processing, and default-export extraction; caches the result in `gModuleRegistry`
        - New `ResolveModulePath` — for paths beginning with `./` or `../`, prepends the current working directory (normalised to forward-slash); otherwise returns the path unchanged
        - New `ReadModuleSource` — delegates to `ResolveModulePath`, appends `.vas` if the file does not exist without it, raises error 9012 if still missing, then delegates to `ReadTextFile`

    - **Globals** (`ASF_Globals.cls`):
        - `gModuleRegistry` (`ASF_Map`) — caches loaded module objects keyed by resolved path
        - `gModuleExports` (`ASF_Map`) — maps each module path to its live exports map during execution
        - `gLoadingModules` (`Collection`) — stack of paths currently being loaded; used for circular-dependency detection
        - `CURRENT_MODULE_PATH` (`String`) — the working directory used by `ResolveModulePath` and read/written by `cwd`/`scwd`
        - All four members are initialised in `ASF_InitGlobals`

    - **ASF UI** (`ASF.cls`):
        - New `Execute(filePath As String)` method — reads, compiles, and runs a `.vas` file in a single call; returns the program output
        - New `WorkingDir` property (get/set) — direct access to `GLOBALS_.CURRENT_MODULE_PATH`
        - New `ClearModuleCache` method — resets `gModuleRegistry`, `gModuleExports`, `gLoadingModules`, and `CURRENT_MODULE_PATH`
        - New `ReadTextFile(filePath)` method — exposes the VM's binary-stream file reader

- **Technical Details**:
    - **Import AST Node**:
		```
				Import {
				  type:              "Import"
				  source:            String              // raw string-literal value from 'from' clause
				  defaultImport:     String              // present only for default-import forms
				  namespaceImport:   String              // present only for * as X forms
				  namedImports:      Collection          // present only when { … } specifiers exist;
				}                                        //   each item is an ImportSpecifier
		```

    - **ImportSpecifier AST Node**:
		```
				ImportSpecifier {
				  type:      "ImportSpecifier"
				  imported:  String      // name as it appears in the exporting module
				  local:     String      // name bound in the importing scope (differs when 'as' used)
				}
		```

    - **Export AST Node** (three shapes):
		```
				// default form
				Export {
				  type:        "Export"
				  isDefault:   True
				  expression:  ExprNode     // parsed expression after 'default'
				}

				// named-brace form
				Export {
				  type:            "Export"
				  isDefault:       False
				  namedExports:    Collection     // each item is an ExportSpecifier
				}

				// declaration form  (export fun …)
				Export {
				  type:               "Export"
				  isDefault:          False
				  declarationType:    "function"
				  declarationName:    String      // function name; main loop re-parses the declaration
				}
		```

    - **ExportSpecifier AST Node**:
		```
				ExportSpecifier {
				  type:       "ExportSpecifier"
				  local:      String      // name in the module's own scope
				  exported:   String      // name exposed to importers (differs when 'as' used)
				}
		```

    - **Module Object** (stored in `gModuleRegistry`):
		```
				Module (ASF_Map) {
				  path:            String      // resolved absolute path used as cache key
				  loaded:          Boolean     // True after full execution completes
				  exports:         ASF_Map     // live named-export bindings (name → value)
				  defaultExport:   Variant     // present only when module contains 'export default'
				}
		```

    - **New Keywords** (tokenised as `["KEYWORD", value]`):
		```
				"import"   "export"  "default"   "as"
		```

    - **Error Messages**:
        - `"Unexpected end after import"` — import statement truncated (Compiler, #8001)
        - `"Expected 'as' after * in import"` — namespace import missing `as` (Compiler, #8002)
        - `"Expected identifier after 'as'"` — `as` not followed by a name (Compiler, #8003 / #8004 / #8011)
        - `"Invalid import syntax"` — unrecognised token after `import` (Compiler, #8005)
        - `"Expected 'from' in import statement"` — missing `from` clause (Compiler, #8006)
        - `"Expected string literal for module path"` — non-string after `from` (Compiler, #8007)
        - `"Unexpected end after export"` — export statement truncated (Compiler, #8010)
        - `"Expected function name after 'fun'"` — `export fun` not followed by name (Compiler, #8012)
        - `"Invalid export syntax"` — unrecognised token after `export` (Compiler, #8013)
        - `"Export 'X' not found in module 'Y'"` — named import references missing key (VM, #9001)
        - `"Circular dependency detected: X"` — module re-entered while still loading (VM, #9010)
        - `"Failed to load module: X"` — source read raised an error (VM, #9011)
        - `"Module file not found: X"` — path does not exist after `.vas` fallback (VM, #9012)

---

**Full Changelog**: https://github.com/ECP-Solutions/ASF/compare/v2.0.8...v3.0.0

## [v2.0.8] - 2026-02-01
https://github.com/ECP-Solutions/ASF/releases/tag/v2.0.8

## Summary
ASF v2.0.8 introduces modern JavaScript-style spread/rest operators (`...`) and array destructuring assignments, significantly enhancing array manipulation capabilities and function parameter handling.

---

## Highlights

- **Added**
    - Spread/rest operator (`...`) support:
```javascript
        // Spread in array literals
        arr1 = [1, 2, 3];
        arr2 = [0, ...arr1, 4, 5]; // => [0, 1, 2, 3, 4, 5]
        
        // Spread in function calls
        fun add(a, b, c) { return a + b + c; };
        numbers = [1, 2, 3];
        result = add(...numbers); // => 6
        
        // Rest parameters in functions
        fun sum(first, ...rest) {
            total = first;
            rest.forEach(fun(n) { total = total + n });
            return total;
        };
        sum(1, 2, 3, 4, 5); // => 15
        
        // Spread strings into character arrays
        chars = [...'hello']; // => ['h', 'e', 'l', 'l', 'o']
```
    
    - Array destructuring assignments:
```javascript
        // Basic destructuring
        [a, b, c] = [1, 2, 3]; // a=1, b=2, c=3
        
        // With rest element
        [first, ...rest] = [1, 2, 3, 4, 5];
        // first=1, rest=[2, 3, 4, 5]
        
        // Fewer targets than elements
        [x, y] = [10, 20, 30, 40]; // x=10, y=20
        
        // More targets than elements (assigns Empty)
        [p, q, r] = [100, 200]; // p=100, q=200, r=Empty
        
        // Practical use cases
        [a, b] = [b, a]; // Swap variables
        [head, ...tail] = myArray; // Extract head and tail
        
        // Combine spread and destructuring
        arr1 = [1, 2];
        arr2 = [3, 4];
        [first, ...combined] = [...arr1, ...arr2];
        // first=1, combined=[2, 3, 4]
```

- **Internal core changes**:
    - **Parser** (`ASF_Parser.cls`):
        - Added tokenization for `...` spread/rest operator
        - New token type: `"SPREAD"` with value `"..."`
        
    - **Compiler** (`ASF_Compiler.cls`):
        - Added `IsSpreadToken()` helper function for spread operator detection
        - Rest parameter support in function and method definitions
        - Spread operator handling in array literal compilation (`ParseArrayLiteral`)
        - Spread operator support in function call argument processing
        - Array destructuring pattern detection in `ParseStatementTokensToAST`
        - New AST node type: `"ArrayDestructuring"` with targets collection and optional rest target
        - Compile-time validation:
            - Rest parameter must be last in function signatures
            - Only one rest parameter allowed per function
            - Rest element must be last in destructuring patterns
            - Multiple rest elements not allowed in destructuring patterns
        
    - **VM** (`ASF_VM.cls`):
        - Spread operator evaluation in `EvalArrayNode` with type handling
        - Array expansion for arrays, strings, and scalar values
        - Spread operator support in function call argument expansion
        - Rest parameter handling in function calls with automatic array creation
        - New `"ArrayDestructuring"` case handler in `ExecuteStmtNode`

- **Technical Details**:
    - **Spread/Rest Token Structure**:
```
        Token: ["SPREAD", "..."]
```
    
    - **Rest Parameter AST**:
```
        Function/Method node {
          params: Collection of parameter names
          restParam: String (optional)
          ...
        }
```
    
    - **Array Destructuring AST**:
```
        ArrayDestructuring {
          targets: Collection of Variable nodes
          restTarget: String (optional)
          source: Expression node
        }
```
    
    - **Error Messages**:
        - `"Rest parameter must be last parameter"` - Rest parameter not in final position
        - `"Multiple rest parameters not allowed"` - More than one rest parameter in function
        - `"Rest element must be last in destructuring"` - Rest element not in final position
        - `"Multiple rest elements in destructuring"` - More than one rest element in pattern
        - `"Expected identifier after ... in destructuring"` - Invalid rest syntax
        - `"Cannot destructure non-array value"` - Runtime type validation failure

---

**Full Changelog**: https://github.com/ECP-Solutions/ASF/compare/v2.0.7...v2.0.8

## [v2.0.7] - 2026-01-28
https://github.com/ECP-Solutions/ASF/releases/tag/v2.0.7

## Summary

ASF v2.0.7 is a minor improvement for `ASF` core ergonomic.

---

## Highlights

- **Improved**: 
	- ASF: the `Run` method now returns the result of the compiled program being executed.
		```vb
		Private Sub ForEachTest()
 		   Dim result As Variant
 		   Dim engine As ASF: Set engine = New ASF
 		   
 		   With engine
		        result = .Run(.Compile("o = {x: 10, y: 20}; s = 0; o.forEach(fun(v) { s = s + v }); return(s);"))
		    End With
		    Set engine = Nothing
		End Sub
		```


---
**Full Changelog**: https://github.com/ECP-Solutions/ASF/compare/v2.0.6...v2.0.7

## [v2.0.6] - 2026-01-23
https://github.com/ECP-Solutions/ASF/releases/tag/v2.0.6

## Summary

ASF v2.0.6 represent an improvement for native objects ergonomics.

---

## Highlights

- **Improved**: 
	- VM: users can now call the `foreach` method over an objet.
		```js
		s=0; c=0; 
		foreach({math: 85, english: 92, science: 78}, fun(val, key){ s = s + val; c += 1 }); 
		return('Average: ' + s/c); // ==> Average: 85
		```


---
**Full Changelog**: https://github.com/ECP-Solutions/ASF/compare/v2.0.5...v2.0.6

## [v2.0.5] - 2026-01-23
https://github.com/ECP-Solutions/ASF/releases/tag/v2.0.5

## Summary

ASF v2.0.5 represent an improvement for VMs collaboration through variable injection.

---

## Highlights

- **Improved**: 
	- ASF: users can now inject `ASF_Map` and `ASF_RegexEngine` objects at VM time.


---
**Full Changelog**: https://github.com/ECP-Solutions/ASF/compare/v2.0.4...v2.0.5

## [v2.0.4] - 2026-01-22
https://github.com/ECP-Solutions/ASF/releases/tag/v2.0.4

## Summary

ASF v2.0.4 is a code clean-up for the library.

---

## Highlights

- **Improved**: 
	- Code: Rubberduck code inspection.


---
**Full Changelog**: https://github.com/ECP-Solutions/ASF/compare/v2.0.3...v2.0.4

## [v2.0.3] - 2026-01-21
https://github.com/ECP-Solutions/ASF/releases/tag/v2.0.3

## Summary

ASF v2.0.3 is a spot on update for the parser.

---

## Highlights

- **Improved**: 
	- Parser: the tokenizer now allows (liberally) the use of double quotes for defining literal strings.


---
**Full Changelog**: https://github.com/ECP-Solutions/ASF/compare/v2.0.2...v2.0.3

## [v2.0.2] - 2026-01-19
https://github.com/ECP-Solutions/ASF/releases/tag/v2.0.2

## Summary

ASF v2.0.2 is a hot fix for the VM.

---

## Highlights

- **Fixed**: 
	- VM: fixed LValue resolution for mutating array methods.
	- VM: fixed QuickSort can not sort array of objects.


---
**Full Changelog**: https://github.com/ECP-Solutions/ASF/compare/v2.0.1...v2.0.2

## [v2.0.1] - 2026-01-17
https://github.com/ECP-Solutions/ASF/releases/tag/v2.0.1

## Summary

ASF v2.0.1 is an improvement to the VM when dealing with classes.

---

## Highlights

- **Fixed**: 
	- VM: fixed out of stack space error when dealing with classes and polymorphism. So, now is safe to execute code like this:
		```js
		class Printer {
			print(doc) { return 'Printing: ' + doc; };
		};
		class ColorPrinter extends Printer {
			print(doc) { return 'Color printing: ' + doc; };
		};
		class LaserPrinter extends Printer {
			print(doc) { return 'Laser printing: ' + doc; };
		};
		fun printDocument(printer, doc) {
			return printer.print(doc);
		};
		p1 = new Printer();
		p2 = new ColorPrinter();
		p3 = new LaserPrinter();
		result = [printDocument(p1, 'Doc1'), printDocument(p2, 'Doc2'), printDocument(p3, 'Doc3')].join(' | ');
		return result; // => Printing: Doc1 | Color printing: Doc2 | Laser printing: Doc3
		```


---
**Full Changelog**: https://github.com/ECP-Solutions/ASF/compare/v2.0.0...v2.0.1

## [v2.0.0] - 2026-01-17
https://github.com/ECP-Solutions/ASF/releases/tag/v2.0.0

## Summary

ASF v2.0.0 is a significant improvement over the previous version. This version adds support for classes, object literal methods, debug tracing, and extends the coverage of the test suite. Also the documentation is now more complete.

---

## Highlights

-  **Added** 
    - `let` keyword support
    - Bitwise or (`|`) operator
    - `undefined` data type
    - Support for classes:
		```js
		class Shape {
		  field x = 0, y = 0, color = 'black';
		  constructor(x, y) {
			this.x = x;
			this.y = y;
		  };
		  getPosition() {
			return this.x + ',' + this.y;
		  };
		};
		class Circle extends Shape {
		  field radius = 1;
		  constructor(x, y, r) {
			super(x, y);
			this.radius = r;
			this.color = 'red';
		  };
		  getArea() {
			return 3.14159 * this.radius * this.radius;
		  };
		};
		let circle = new Circle(10, 20, 5);
		print('Position: ' + circle.getPosition()); // => 'Position: 10,20'
		print('Color: ' + circle.color); // => 'Color: red'
		print('Area: ' + circle.getArea()); // => 'Area: 78.53975'
		```
    - Objects methods:
	```js
	o = {apple: 10, banana: 20, cherry: 30}; result = o.filter(fun(val, key) { return key.startsWith('a') }); 
	return result; // => { apple: 10 }
	```
    - The `ASF.ReadTextFile` method allows users to get source code from text files.
    - Language reference documentation.

- **Internal core change**:
	- **VM**:
		- Improved `step` in `for` node: now supports compound assignments
		- Users can now inspect the call stack through debug tracing.
		
			```vb
			Dim ASF_ As New ASF
			Dim code As String
			
			' Enable call tracing
			ASF_.EnableCallTrace = True
			
			code = "fun add(a, b) { return a + b; };" & vbCrLf & _
				   "fun multiply(a, b) { return a * b; };" & vbCrLf & _
				   "x = add(3, 4);" & vbCrLf & _
				   "y = multiply(x, 3);" & vbCrLf & _
				   "print(y)"
					
			Dim idx As Long
			idx = ASF_.Compile(code)
			ASF_.Run idx
			
			' Print the call stack trace
			Debug.Print "=== Call Stack Trace ==="
			Debug.Print ASF_.GetCallStackTrace()
			
			' Clear for next run
			ASF_.ClearCallStack
			```
			The above code will print
			```
			=== Call Stack Trace ===
			CALL: add(3, 4) -> 7
			CALL: multiply(7, 3) -> 21
			```
- **Fixed**: 
	- Compiler: fixed an error that prevented `Collection` variables from initializing correctly, causing a fault at compilation phase.
	- Compiler: fixed nested try-catch parsing issue.
	- Compiler: fixed `try` statement requiring a mandatory `catch` block.
	- Map container: fixed nested maps cloning bug.
	- Parser: fixed compound assignment bug.
	- VM: fixed use of non-existent property when accessing `ASF_ScopeStack` keys.
	- VM: fixed bug in `typeOf` returning numeric types when invoked with `null` values.
	- VM: fixed switch statement executing all cases even when a match was found.
	- Regex: fixed line of statements compiled as comment in VBA.
	- Regex: fixed greedy sub quantifier.

---
**Full Changelog**: https://github.com/ECP-Solutions/ASF/compare/v1.0.7...v2.0.0

## [v1.0.7] - 2025-12-30
https://github.com/ECP-Solutions/ASF/releases/tag/v1.0.7

## Summary

This ASF v1.0.7 release is focused in regex engine and ergonomics improvements. 

---

## Highlights

-  **Added** 
    - Native regex engine support for:
		- Inline flags (`(?i:...)`, `(?-i:...)`, `(?s:...)`, `(?-s:...)`): only group scoped flags.

- **Internal core change**:
	- Parser & compiler:
		- The `regex` constructor now accepts arguments to return an initialized instance:`re=regex(<args>)`
		- Fix named capture handling: named captures are now stored as arrays with their name and value, and the replacement logic retrieves the value correctly from the array.
	- **VM**:
		- Variable injection support: allow dynamic injection of variables into the program scope before execution. This enables external code to set variables that will be available during program runtime. VBA `Collections` are converted to ASF internal array representation. For other type of objects, ASF only store its type.
		
			```vb
			Dim engine As ASF
			Dim pidx As Long
			Dim coll As New Collection
			
			Set engine = New ASF
			coll.Add "We ": coll.Add "can do ": coll.Add "more with ": coll.Add "ASF!"
			With engine
				.InjectVariable "a", coll
				pidx = .Compile("txt = ''; a.forEach(fun(x){ txt += x }); return(txt);")
				.Run pidx
				actual = CStr(.OUTPUT_) '--> We can do more with ASF!
			End With
			```
- **Fixed**: 
	- Regex: fixed nested groups error.

---
**Full Changelog**: https://github.com/ECP-Solutions/ASF/compare/v1.0.6...v1.0.7

## [v1.0.6] - 2025-12-27
https://github.com/ECP-Solutions/ASF/releases/tag/v1.0.6

## Summary

ASF v1.0.6 now features a powerful native regular expression engine and a large set of JavaScript-style string methods — bringing JavaScript-like text processing and template literals natively to ASF scripts.

---

## Highlights

-  **Added** 
    - Native regex engine with support for:
		- Anchors, character classes and ranges, escapes (`\d`, `\D`, `\w`, `\s`, etc.).
		- Greedy / lazy / **possessive** quantifiers and **atomic groups**.
		- Lookaheads (`(?=...)`, `(?!...)`) and **fixed-width lookbehinds** (`(?<=...)`, `(?<!...)`) with compile-time rejection of variable-width lookbehind expressions.
		- Nested groups, captures and safe pretty-printing of capture results.
		- `RegExp.escape()` functionality (escape an arbitrary string to be used as a literal pattern).
    - **JS-like String API** methods implemented as ASF builtins:  
		- `replace`/`replaceAll` support both string and function replacement, and accept `/pattern/flags` slash-regex strings (flags: `g`, `i`, `m`, `s`). Function replacements receive `(match, p1...pn, offset, originalString)` — offset is zero-based.
		```js
		fun replacer(match, p1, p2, p3, offset, string){return [p1,p2,p3].join(' - ');} 
		newString = 'abc12345#$*%'.replace('/(\\D*)(\\d*)(\\W*)/g', replacer);
		```
- **Internal core change**:
	- Parser & compiler:
		- String templates (backtick syntax) with `${...}` placeholders:
			- Full expression support inside `${...}`; nested `${...}` supported.
			- Literal parts preserve escaped characters (outside placeholders): `\` escapes "\`", "/", "\".
			- Literal parts preserve escaped characters (inside placeholders): `\` **also** escapes `$`, `{`, `}`.
			- Examples:
			```js
			a='Happy! '; return(`I feel ${a.repeat(3)}`);
			// -> Outputs 'I feel Happy! Happy! Happy! '
			```
		- Template tokenizer replaced with a robust `ParseTemplatePartsFromString` that emits a `Collection` of `Array("LITERAL", text)` and `Array("EXPR", text)` parts — each `${...}` is captured as an `EXPR` exactly as typed respecting escaping rules inside.
		- Recursive-descent expression parser improved so parenthesized expressions consume and allow postfix chaining (member calls, indexing, function calls) after the closing `)`.
- **Fixed**: 
	- Template tokenizer: fixed duplicated literal pieces, correct handling of nested ${...} and escaped characters inside literal parts.

---
**Full Changelog**: https://github.com/ECP-Solutions/ASF/compare/v1.0.5...v1.0.6

## [v1.0.5] - 2025-12-21
https://github.com/ECP-Solutions/ASF/releases/tag/v1.0.5

## Summary

ASF v1.0.5 supports a large number of string functions. The `String` data type is treated as an object from which methods can be invoked.

---

## Highlights

-  **Added** 
    - javascript functions: `length`, `charAt`, `charCodeAt`, `concat`, `endsWith`, `fromCharCode`, `includes`, `indexOf`, `lastIndexOf`, `localeCompare`, `padEnd`, `padStart`, `repeat`, `replace`, `slice`, `split`, `startsWith`, `substring`, `toLowercase`, `toUppercase`, `trim`, `trimStart`, `trimEnd`.  
	
		So users can now write code like this one for advanced string operations
        ```js
			welcome=fun(string){return string.concat('!')}; return('Hello world'.replace('world', welcome('VBA')));
			//-> Outputs 'Hello VBA!'
        ```
    - String templates are now supported.  
         ```js
			a='Happy! '; return(`I feel ${a.repeat(3)}`);
			//-> Outputs 'I feel Happy! Happy! Happy! '
        ```
- **Internal core change**: the builtins methods are now packed by object type.

---
**Full Changelog**: https://github.com/ECP-Solutions/ASF/compare/v1.0.4...v1.0.5

## [v1.0.4] - 2025-12-20
https://github.com/ECP-Solutions/ASF/releases/tag/v1.0.4

## Summary

ASF v1.0.4 has now a syntax more similar to javascript. The Framework can executed `for-in` and `for-of` methods.

---

## Highlights

-  **Added** 
    - javascript `typeof` operator 
        ```js
        f = fun(a) { a = a + 1; return a }; print(typeof f); print(typeof f(1)); //--→PRINT:'function', PRINT:'number'
        ```
    - `for`-`in/of` loop support. 
         ```js
        o = { a:1, b:2 }; keys=[]; for (k in o) { keys.push(k) }; print(keys); //--→PRINT:[ 'a', 'b' ]
        ```
- **Fixed**: extra element appended by the push operation when operating empty arrays.

---
**Full Changelog**: https://github.com/ECP-Solutions/ASF/compare/v1.0.3...v1.0.4


## [v1.0.3] - 2025-12-14
https://github.com/ECP-Solutions/ASF/releases/tag/v1.0.3

## Summary

ASF v1.0.3 can now handle deeply nested indexes. So the lack of deeply index access is now fulfilled.

---

## Highlights

This input is now accepted

```js
a=[1,[[2,3],4],5]; a[2][1][2]=10; print(a);
```

The above will print:

```
PRINT:[ 1, [ [ 2, 10 ], 4 ], 5 ]
```

---
**Full Changelog**: https://github.com/ECP-Solutions/ASF/compare/v1.0.2...v1.0.3

## [v1.0.2] - 2025-12-14
https://github.com/ECP-Solutions/ASF/releases/tag/v1.0.2

## Summary

ASF v1.0.2 can now handle nested indexes. So the bug related to index access are now fixed.

---

## Highlights

This input is now accepted

```js
a=@({{7;8;9}}); a[1][2]=42; print(@(HostCheckSecondNestedElement(a)));
```

Being `HostCheckSecondNestedElement` a function defined in the `UDFunctions.cls` module as

```vb
Public Function HostCheckSecondNestedElement(arr As Variant) As String
    Dim tmpArr As Variant
    Dim expHelper As VBAexpressions
    Set expHelper = New VBAexpressions
    tmpArr = expHelper.ArrayFromString(CStr(arr(0)))
    HostCheckSecondNestedElement = tmpArr(LBound(tmpArr) + 1)
End Function
```

The above will print:

```
'42'
```

Keep in mind that VBA Expressions treat data as `String`.

---
**Full Changelog**: https://github.com/ECP-Solutions/ASF/compare/v1.0.1...v1.0.2

## [v1.0.1] - 2025-12-13
https://github.com/ECP-Solutions/ASF/releases/tag/v1.0.1

## Summary

ASF v1.0.1 can now mutate arrays returned VBA Expressions. This completes the integration phase at the top level. 

---

## Highlights

Users can now inject array expressions and mutates  like this :

```js
a=@({{1;2;3};{4;(5+4);'value'}}); a[1]=2*5; print(a.push(11)); print(a);
```

The console log will show:

```
=== Runtime Log ===
RUN Program: @anon
PRINT:3
PRINT:[ 10, [ 4, 9, 'value' ], 11 ]
```
---

## [v1.0.0] - 2025-12-12
https://github.com/ECP-Solutions/ASF/releases/tag/v1.0.0

## Summary

This is the first stable release of the **Advanced Scripting Framework (ASF)**. ASF v1.0.0 delivers a mature AST-based scripting layer embedded inside VBA with modern language features, shared-write closures, an extensive set of array helpers exposed as bound properties, improved parser robustness, and major performance upgrades. The release is validated by an 85+ test Rubberduck suite.

---

## Highlights

- Full modern array-method suite exposed as **bound properties** (callable as `arr.map`, `arr.filter`, etc.), supporting method chaining and first-class method values.
- Expression-level anonymous functions and top-level functions (`fun(...) { ... }`) with **shared-write closures** (closures capture runtime scopes by reference).
- Parser refactor and robustness: reliable postfix chaining, improved token handling, and `.length` compiled to an internal builtin for consistent semantics.
- Performance improvements: replaced many `Collection`-heavy code paths with fast Variant-array implementations; `sort` now uses in-place QuickSort with comparator support.
- Comprehensive Rubberduck test-suite (85+ tests) covering language features, array helpers, nested arrays, closures, VBExpr integration, and edge cases.

---

## Notable features

- **Array & collection helpers** (complete list):
  - `map`, `filter`, `reduce`, `forEach`, `slice`, `push`, `pop`, `shift`, `unshift`, `concat`, `unique` (deep-aware), `flatten` (depth-aware), `clone`, `toString`/`join`, `delete`, `splice`, `toSpliced`, `at`, `copyWithin`, `entries`, `every`, `find`, `findIndex`, `findLast`, `findLastIndex`, `from`, `includes`, `indexOf`, `lastIndexOf`, `of`, `reverse`, `some`, `sort`, `toReversed`, `toSorted`, `with`.
- **Method-as-property design**: methods are first-class bound objects; `m = a.map` preserves binding and can be invoked later.
- **VBExpr integration**: `@(...)` blocks pass raw VBAexpressions to the VBA-expressions bridge at runtime.
- **Null literal**: `null` supported as a language literal to represent absence of value.
- **Immutable variants**: `toSpliced`, `toReversed`, `toSorted`, `with` — non-mutating convenience APIs.

---

## Bug fixes

- Fixed a parser bug that truncated `if`/block bodies due to premature token consumption — `ParseIfAST` now reliably receives full body tokens.
- Resolved `EvalMemberNode` error when accessing array-returned bases; member handling now returns bound builtin method objects for array methods.
- Fixed nested-array `map` OOB errors and ensured nested arrays are handled recursively and safely.

---

## Performance & implementation notes

- Heavy use of Variant arrays instead of `Collection` where performance matters (array conversion helpers retained for compatibility).
- `sort` / `toSorted` implemented with in-place QuickSort (Hoare partition), supporting optional comparator closures.
- Deep-equality (`DeepEqual`) implemented for structural comparisons used by `unique`, `includes`, and other searches. 

---

## Tests & validation

- Canonical test runner: `test/TestRunner.bas` (85+ Rubberduck tests covering expressions, control flow, closures, array/object literals, method chaining, builtins, VBExpr). Running the test suite is the recommended validation step after importing modules.
- All tests passing at release time.

---

## Breaking changes & migration notes

- **Equality semantics**: Structural (deep) equality is used by default for many helpers (`includes`, `unique`, etc.). Code expecting reference-equality should be updated to use explicit checks.
- **`__option_base`**: Index base (0 or 1) is consistently honored across all array helpers; ensure your runtime `__option_base` is configured if you rely on a specific indexing convention. However, base 1 is the only recommended and tested option. 

---

## Files changed (primary)

- `Compiler.cls` — parser fixes, `ParsePrimaryNode` refactor, postfix chaining extraction (`DoPostfixChaining`), collapsed identifier expansion
- `VM.cls` — runtime method dispatch, builtins, `EvalMemberNode`, QuickSort helpers, LValue writebacks (`ResolveProp` / `WriteToContainer`)
- `ScopeStack.cls`, `Map.cls` — scope/closure helpers and Map semantics
- `TestRunner.bas` — extended Rubberduck suite (canonical tests validating features)

---

## Contributors

- **Lead developer & maintainer:** @ws-garcia 
- Special thanks to @sancarn,  `stdLamda` author, for his extensive and inspirational work on the VBA framework niche. Also thanks to @senipah, for his incredible inspirational work on providing new features to our loved VBA language. 

---

## Upgrade & installation guide

1. Checkout the `ASF-v1.0.0` tag/branch from the project repository.
2. Import modules into your VBA project in the recommended order:
   - `ASF_Map.cls`, `ASF_ScopeStack.cls`, `ASF_Compiler.cls`, `ASF_VM.cls`, `ASF_Globals.cls`, `ASF.cls`, `UDFunctions.cls`,  `VBAexpressions.cls`, `VBAexpressionsScope.cls`
3. Run the test suit by open the [`ASF v0.0.1.xlsm`](/test/ASF v0.0.1.xlsm) or importing the `TestRunner.bas` under Rubberduck to validate the environment and confirm passing tests.
4. Update any user scripts that relied on loose semicolon usage or reference-equality assumptions.

---

## Future work

- Optional strict/reference equality operator (`===`) and configuration for equality semantics.
- Hash-based acceleration for `unique`/`includes` on large collections.
- Expanded documentation: user guide, migration guide, and a performance tuning section.
