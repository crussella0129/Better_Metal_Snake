# Better Metal Snake (`BMS`) — Complete Beginner's Architecture & Line-by-Line Guide

> **Welcome!** *"War has been declared... we are forced to code!"* — and you are going to **win** it.
>
> Your original `README.md` had a great real-world idea at the top mixed with a brainstorm of pseudocode hints and constraints from your teacher (`jm`). This reorganized guide turns all of that into:
> 1. **A Clean, Unified Specification** based on *your* actual goal (turning Excel/Google Sheets CSVs with checkmarks into clean `JSON`, `YAML`, and `TOML` config files that your other Python projects can import or generate via CLI).
> 2. **A Reference Solution** ([bms_solution.py](./bms_solution.py)), **a Guided Starter Skeleton** ([bms_template.py](./bms_template.py)), and **Sample Spreadsheet Data** ([sample_config.csv](./sample_config.csv))—while leaving your work-in-progress [BMS.py](./BMS.py) untouched.
> 3. **A Research-Backed, 11-Stage Step-by-Step Guide** with plain-English pseudocode, fill-in-the-blank implementation sketches, **click-to-reveal solution drawers**, and an **ultra-verbose, literal line-by-line explanation of every single line (Lines 1–680)**.

---

## 1. The Re-Organized Project Specification

### 1.1 Your Core Goal (What We Are Actually Building)

When you manage configuration data in **Excel** or **Google Sheets** (for example: services, feature flags, mods, or environment settings), you often add a **Checkbox column** (`☑` / `☐`). When you export that sheet to `.csv` or `.tsv`:
- Every checked box exports as the text `"TRUE"` (or `"✓"` / `"☑"`), and every unchecked box exports as `"FALSE"`.
- Every number (`8080`, `1.5`) exports as raw text (`"8080"`, `"1.5"`).

**Better Metal Snake (`BMS`)** bridges your spreadsheets and your code:
1. **Ingests** spreadsheet files (`CSV`, `TSV`)—and can also read existing `JSON`, `YAML`, and `TOML` files back into the same table structure so data structure is preserved across formats.
2. **Infers real types** automatically (`"TRUE"` → Python `True`, `"FALSE"` → `False`, `"8080"` → `8080`, `"1.5"` → `1.5`), while keeping tricky strings like `"007"` or `"127.0.0.1"` intact.
3. **Filters & `JOIN`s on Checkmarks (`True` booleans)** in three practical ways:
   - **Row Filtering (`filter_checked` / `--checked-only`)**: Keep only rows that have a checkmark (`True`), either in a specific column (like `enabled`) or anywhere in the row.
   - **Spreadsheet `JOIN` (`join_checked_values` / `--join-values`)**: Just like Google Sheets `=JOIN(", ", FILTER(...))`, combine values from a chosen column across all checked rows into one string (e.g., `"auth_api, web_dashboard, metrics_exporter"`).
   - **Relational Table `JOIN` (`join_with` / `--join-file` + `--join-on`)**: Merge columns from two separate CSV/config files on a shared column (optionally restricted to checked rows!).
4. **Exports clean configs** to **`JSON`**, **`YAML`**, **`TOML`** (or all three at once with `-f all`!), plus `CSV`/`TSV`—either as a list of records (`[{"service": "auth_api", ...}]`) or keyed into named config sections (`--key-by service` → `[auth_api]` in TOML!).
5. **Works two ways**:
   - **As a CLI tool** you run in a terminal (`python bms_solution.py sample_config.csv -f all --checked-only --key-by service`).
   - **As an importable Python module** (`import bms_solution as bms`) that your other projects can import directly without triggering `sys.exit()`.

### 1.2 How Your Goal & Your Teacher's (`jm`) Notes Fit Together

```mermaid
flowchart LR
    A["Input File<br/>(.csv, .tsv, .json, .yaml, .toml)"] --> B["TabularFile.load()<br/>Safe Read + parse_cell()"]
    B --> C{"table.is_valid()?"}
    C -- "No (Ragged / Missing)" --> D["emit_json_status()<br/>ok: false, errors: [...]"]
    C -- "Yes" --> E["Inspect / Search / Edit<br/>Filter & JOIN Checked Rows"]
    E --> F["table.serialize()<br/>In-Memory Safety Check"]
    F --> G["Output Configs<br/>(.json, .yaml, .toml, .csv, .tsv)"]
    G --> H["emit_json_status()<br/>ok: true, exit_code: 0"]
```

| Teacher (`jm`) Hint / Constraint | What It Means in Plain English | Where We Implement It |
| :--- | :--- | :--- |
| `file.isValid()` without blowing up | Broken or missing files should record errors instead of crashing Python on load. | `TabularFile.load()` + `TabularFile.is_valid()` (Stages 4–5) |
| `file.index(10)`, `file.last()`, `row.column(10)`, `row.column.last()` | Clean object methods to grab any row or cell by number *or* column name. | `TableRow` (Stage 3) & `TabularFile.get_row()` / `last_row()` (Stage 6) |
| `file.rowSearch(pattern)`, `file.cellSearch(pattern)` | Search rows or exact `(row, column, value)` cell coordinates using text/regex patterns. | `search_rows()` & `search_cells()` (Stage 6) |
| `updateCell`, `addRowAfter`, `addColumn` *(tricky!)* | Edit tables in memory while guaranteeing every row keeps the exact same column count. | `update_cell()`, `add_row_after()`, `add_column()` (Stage 7) |
| `writeNew(filename)`, `commit()` | Save to a new file/format or overwrite the original file safely. | `serialize()`, `write_new()`, `commit()` (Stage 9) |
| Use external libraries, no shell calls, PEP-8, handle exceptions | Pure Python (`csv`, `json`, `tomllib`) + external `PyYAML` & `tomlkit`; `snake_case` names; 79-char lines; `try/except`. | Stages 1–11 (verified with `ruff --line-length 79`) |
| `jm`: *"emit what happened, with exit codes, in json on stdout"* | Print a clean JSON summary (`ok`, `exit_code`, `message`, `outputs`) instead of raw `sys.exit("...")` text. | `emit_json_status()` & `main()` (Stages 10–11) |
| `jm`: *"json.dump is notoriously buggy... check for errors"* | Never stream `json.dump()` straight into an open file (which leaves a half-written broken file on crash); reject `NaN`/`Infinity`. | `json.dumps(..., allow_nan=False)` in memory before writing (Stage 9) |

---

## 2. Friendly Code Review of Your Current `BMS.py`

Before building the full solution, let's celebrate what you **already got right** in [BMS.py](./BMS.py)—and spotlight **5 classic beginner traps** in Draft 1 so they never bite you again:

### What You Already Nailed
- **`encoding="utf-8"` and `newline=""` inside `with open(...)`**: Most beginners forget `newline=""` when using `csv.reader`, which causes mysterious blank lines on Windows. Your teacher wrote `# --> jm, perfect` for a reason!
- **Slicing `sys.argv[1:]`**: You correctly skipped `sys.argv[0]` (the script's own filename).

### 5 Hidden Traps We Fix in `bms_solution.py`
1. **Trap 1 — Global Variables Inside a Class (`rows` vs. `self.rows`)**:
   In `BMS.py`, `class file():` stores `self.input_path = input_path`, but `getCellByXY` reads `rows[row_index][col_index]`. That `rows` variable only exists at the bottom of your script! If another file imports your class, `rows` does not exist and Python crashes with `NameError: name 'rows' is not defined`. Every piece of data belonging to an object must live on `self.` (like `self.headers` and `self.rows`).
2. **Trap 2 — Top-Level Script Code Blocks Importing**:
   Because `cli_args = sys.argv[1:]` and `with open(...)` sit at the left margin (outside a `main()` function and `if __name__ == "__main__":`), any other Python project that runs `import BMS` immediately executes your CLI code and exits!
3. **Trap 3 — `bool("FALSE")` Is `True` in Python!**:
   `csv.reader` returns **every** cell as a text string (`str`). In Python, *any non-empty string* counts as truthy—meaning `bool("FALSE")` evaluates to `True`! You must explicitly parse `"TRUE"` / `"FALSE"` strings into real booleans (`True` / `False`).
4. **Trap 4 — `input_path.replace(".csv", ".json")` Is Fragile**:
   If your file is named `C:\my.csv.backups\DATA.CSV`, `.replace(".csv", ".json")` corrupts the folder name into `C:\my.json.backups\DATA.CSV` and misses `.CSV`! Using `pathlib.Path(path).with_suffix(".json")` safely changes *only* the final file extension.
5. **Trap 5 — Streaming `json.dump(rows, out_f)` Directly to Disk**:
   When `open(..., mode="w")` runs, it immediately wipes the target file to 0 bytes. If `json.dump()` hits an invalid value halfway through writing, it crashes and leaves a **corrupted, half-written `.json` file** on disk. Building the string in memory first with `json.dumps(..., allow_nan=False)` guarantees disk files are only written when 100% valid.

---

## 3. How to Use This Guide (Research-Backed Learning Playbook)

Learning to program as an absolute beginner often feels overwhelming because tutorials show you finished code without showing *how an expert's brain breaks the problem apart*. Every stage below uses **six evidence-based Computer Science Education methods**:

1. **Subgoal Labeling** *(Morrison, Margulieux & Guzdial, 2015)*: Instead of dumping 680 lines on you, the file is divided into **11 small functional subgoals** (32–106 lines each).
2. **PRIMM — Predict, Run, Investigate, Modify, Make** *(Sentance et al., 2019)*: Each stage starts with a quick **Predict** question. Guessing *before* running wakes up your brain and makes corrections stick.
3. **Notional Machine Tracing Tables** *(Sorva, 2013)*: You will see concrete "before → after" snapshots of variables in Python's memory so nothing feels like magic.
4. **Faded Scaffolding & Implementation Sketches** *(Sweller, 1988; Parsons & Haden, 2006)*: Each stage gives you **Plain-English Pseudocode** first, then a **Fill-in-the-Blank Sketch** (`___`) so you can try writing the code yourself in [bms_template.py](./bms_template.py) or [BMS.py](./BMS.py) *before* clicking the reveal drawers.
5. **Progressive Click-to-Reveal Drawers**:
   - **💡 Hint Drawer**: A gentle nudge if you get stuck on a blank.
   - **🔑 Solution Code Drawer**: The exact Python lines from [bms_solution.py](./bms_solution.py) (concatenating Stages 1–11 reproduces `bms_solution.py` line-for-line!).
   - **🔬 Literal Line-by-Line Walkthrough Drawer**: Explains **every single line number, keyword, symbol, and indentation choice** assuming zero prior jargon.
6. **Active Recall Checkpoints** *(Roediger & Karpicke, 2006)*: Short *"Why did we do X instead of Y?"* questions at the end of each stage with click-to-reveal answers.

### Workspace File Map & Quickstart

| File | Purpose |
| :--- | :--- |
| [BMS.py](./BMS.py) | Your original work-in-progress script (with `jm`'s comments preserved). |
| [bms_template.py](./bms_template.py) | A clean 11-stage starter skeleton with `TODO` placeholders to practice coding along. |
| [bms_solution.py](./bms_solution.py) | The complete, PEP-8 verified, 680-line reference solution. |
| [sample_config.csv](./sample_config.csv) | A 5-service spreadsheet export with `TRUE`/`FALSE` checkboxes, ports, floats, and blanks. |

Try running the finished reference solution right now in PowerShell to see what you are building toward:

```powershell
# 1. Convert checked rows of sample_config.csv into JSON, YAML, and TOML config sections at once:
python bms_solution.py sample_config.csv -f all --checked-only --key-by service --join-values service

# 2. Validate a file without writing anything:
python bms_solution.py sample_config.csv --validate-only
```

---

## 4. The 11-Stage Step-by-Step Build & Literal Line-by-Line Guide

---

### Stage 1 (Lines 1–36): Setting Up the Workshop — Docstrings, Imports, External Libraries & Constants

#### Subgoal & Mental Model
Before a chef starts cooking, they lay out their tools on the counter (`import`) and post key house rules on the wall (`CONSTANTS`). In Python, every `.py` file starts at the top with:
1. A **module docstring** (`"""..."""`) summarizing what the file does.
2. **Standard library imports** (tools built into every Python installation).
3. **External library imports** (`tomlkit` and `yaml` from `PyYAML`), wrapped in a protective `try / except ImportError` cushion so your program doesn't crash on startup if someone hasn't installed `PyYAML` yet.
4. **Type aliases and constants** (`ALL_CAPS` names that never change while the program runs).

> [!WARNING]
> **Beginner Misconception — Why `{"true", "✓"}` Uses Curly Braces `{}` Instead of Brackets `[]`:**
> Both `["true", "✓"]` (a `list`) and `{"true", "✓"}` (a `set`) hold multiple items. We use a **`set`** here because asking `"true" in TRUE_TOKENS` on a `set` uses an instant hash-table lookup (`O(1)`), and signals to readers that order and duplicates do not matter.

#### PRIMM Warm-Up: Predict Before You Code
Suppose a friend runs `import bms_solution` on a brand-new laptop where `PyYAML` is **not** installed yet, and converts a `.csv` file to `.json`. Because we wrap `import yaml` inside `try: ... except ImportError: yaml = None`, will their CSV-to-JSON conversion crash or succeed? *(Predict first: it **succeeds**, because `yaml` is only required if they actually ask for YAML!)*

#### Plain-English Pseudocode
```text
1. Write a multi-line summary at the top of the file explaining what BMS does.
2. Import built-in Python modules: argparse, csv, io, json, math, re, sys, tomllib, Path, and Any.
3. Try importing external library `tomlkit`; if missing, set `tomlkit` to None instead of crashing.
4. Try importing external library `yaml` (PyYAML); if missing, set `yaml` to None instead of crashing.
5. Define `CellValue` as shorthand for: text (str), whole number (int), decimal (float), or boolean (bool).
6. Define constant sets of strings that represent TRUE checkmarks, FALSE checkmarks, and supported formats.
```

#### Implementation Sketch (Try Filling in the `___` Blanks!)
```python
"""Better Metal Snake (BMS): Spreadsheet & Config Format Converter."""

import argparse
import csv
# ... import io, json, math, re, sys, tomllib ...
from pathlib import ___
from typing import Any

try:
    import tomlkit
except ___:
    tomlkit = None

try:
    import yaml
except ___:
    yaml = None

CellValue = str | int | float | ___

TRUE_TOKENS = {"true", "✓", "✔", "☑"}
FALSE_TOKENS = {"___", "✗", "✘", "☐"}
SUPPORTED_FORMATS = ("json", "yaml", "toml", "csv", "tsv")
```

<details>
<summary><strong>💡 Stage 1 Hint (Click if You Want a Nudge)</strong></summary>

- `Path` lives inside Python's `pathlib` module (`from pathlib import Path`).
- When Python cannot find an installed package during `import`, it raises `ImportError`.
- Python's boolean type is spelled `bool`, and the lowercase false word from Excel/Sheets is `"false"`.

</details>

<details>
<summary><strong>🔑 Stage 1 Solution Code (Lines 1–36 of bms_solution.py)</strong></summary>

```python
"""Better Metal Snake (BMS): Spreadsheet & Config Format Converter.

Reads character-delimited files (CSV, TSV) and structured config files
(JSON, YAML, TOML), parses spreadsheet checkmarks into Python booleans,
supports filtering and JOIN operations on checked rows, and exports to
JSON, YAML, TOML, CSV, or TSV as both an importable module and a CLI.
"""

import argparse
import csv
import io
import json
import math
import re
import sys
import tomllib
from pathlib import Path
from typing import Any

try:
    import tomlkit
except ImportError:
    tomlkit = None  # type: ignore[assignment]

try:
    import yaml
except ImportError:
    yaml = None  # type: ignore[assignment]

CellValue = str | int | float | bool

TRUE_TOKENS = {"true", "✓", "✔", "☑"}
FALSE_TOKENS = {"false", "✗", "✘", "☐"}
SUPPORTED_FORMATS = ("json", "yaml", "toml", "csv", "tsv")
```

</details>

<details>
<summary><strong>🔬 Stage 1 Literal Line-by-Line Walkthrough (Every Single Line: Lines 1–36)</strong></summary>

- **Line 1 (`"""Better Metal Snake (BMS): Spreadsheet & Config Format Converter.`)**: Opens a **module docstring** using triple double-quotes (`"""`). Because this string is the very first statement in the file, Python automatically attaches it to the module as `__doc__` (so running `help(bms_solution)` displays it!). PEP-8 asks for a concise one-line summary on the first line ending with a period.
- **Line 2 (blank line)**: PEP-8 convention inside multi-line docstrings: separate the one-line headline from the detailed paragraph below with one blank line.
- **Lines 3–6 (`Reads character-delimited files ... module and a CLI.`)**: Four wrapped prose lines (each kept under 79 characters for strict PEP-8 compliance) explaining supported input formats, checkmark parsing, `JOIN` operations, export formats, and dual library/CLI usage.
- **Line 7 (`"""`)**: Closes the triple-quoted module docstring on its own line (PEP-8 style for multi-line docstrings).
- **Line 8 (blank line)**: Visually separates the module docstring from the import block.
- **Line 9 (`import argparse`)**: Loads Python's built-in **argument parser** module so we can define clean command-line flags like `-f toml` and `--checked-only` (and automatically generate `--help`) instead of manually slicing `sys.argv`.
- **Line 10 (`import csv`)**: Loads Python's built-in **CSV/TSV reader and writer**, which properly handles tricky edge cases like commas *inside* quoted cells (`"hello, world"`).
- **Line 11 (`import io`)**: Loads Python's **input/output stream** tools. Later we use `io.StringIO()`—an "in-memory fake text file"—so `csv.writer` can build CSV text safely in RAM before touching your hard drive.
- **Line 12 (`import json`)**: Loads Python's built-in **JSON** encoder/decoder (`json.loads` to parse text into Python objects; `json.dumps` to turn Python objects into JSON strings).
- **Line 13 (`import math`)**: Loads standard math utilities; we specifically need `math.isfinite()` in Stage 2 so the text `"Nan"` or `"inf"` doesn't turn into illegal JSON numbers.
- **Line 14 (`import re`)**: Loads Python's **Regular Expressions** engine so users can search cells and rows using flexible patterns (`search_rows`, `search_cells`).
- **Line 15 (`import sys`)**: Gives access to `sys.argv` (command-line arguments) and `sys.exit()` (returning an integer exit status code to Windows PowerShell or Linux bash).
- **Line 16 (`import tomllib`)**: Built into Python 3.11+! Reads `.toml` files into Python dictionaries (`tomllib.loads`). Note that `tomllib` is *read-only*—which is why we also import `tomlkit` below for *writing* TOML.
- **Line 17 (`from pathlib import Path`)**: Pulls the `Path` class out of `pathlib`. `Path` represents file paths as smart objects (giving us `.exists()`, `.suffix`, `.with_suffix()`, `.read_text()`) instead of fragile raw strings. Notice PEP-8 puts `from ... import ...` lines alphabetically *after* plain `import ...` lines!
- **Line 18 (`from typing import Any`)**: Pulls in `Any` for **type hints**—used when a variable (such as freshly loaded JSON data) could legitimately be any Python type before we inspect it.
- **Line 19 (blank line)**: PEP-8 separates standard-library imports (Lines 9–18) from third-party external-library imports (Lines 20–28) with a blank line.
- **Line 20 (`try:`)**: Starts an exception-handling block. Python attempts to run the indented code right below `try:`.
- **Line 21 (`    import tomlkit`)**: Indented 4 spaces (PEP-8 standard). Imports the external `tomlkit` package (installed via `pip install tomlkit`), which lets Python *write* valid `.toml` files.
- **Line 22 (`except ImportError:`)**: Tells Python: *"If Line 21 failed specifically because `tomlkit` is not installed (`ImportError`), jump here instead of crashing."*
- **Line 23 (`    tomlkit = None  # type: ignore[assignment]`)**: Sets `tomlkit` to `None` so later code can check `if tomlkit is None:` and give a polite instructions message. The trailing comment `# type: ignore[assignment]` simply tells static type checkers like Mypy/Pyright *"Yes, I intentionally assigned `None` to a module variable."*
- **Line 24 (blank line)**: Separates the `tomlkit` import guard from the `yaml` import guard.
- **Line 25 (`try:`)**: Starts a second protective `try` block for YAML support.
- **Line 26 (`    import yaml`)**: Imports external library `PyYAML` (note that you install it as `pip install pyyaml`, while its Python import name is `yaml`).
- **Line 27 (`except ImportError:`)**: Catches a missing `PyYAML` installation cleanly.
- **Line 28 (`    yaml = None  # type: ignore[assignment]`)**: Stores `None` in `yaml` as a safe fallback marker.
- **Line 29 (blank line)**: Separates imports from module-level type definitions.
- **Line 30 (`CellValue = str | int | float | bool`)**: Creates a **type alias** named `CellValue`. The vertical bar `|` means **"OR"** (added in Python 3.10). Reading it aloud: *"A `CellValue` in our table is either a `str`, an `int`, a `float`, or a `bool`."* Type hints do not slow Python down at runtime; they document your intent for humans and editor autocomplete!
- **Line 31 (blank line)**: Separates the type alias from our constants.
- **Line 32 (`TRUE_TOKENS = {"true", "✓", "✔", "☑"}`)**: `ALL_CAPS` signals a **constant**. This `set` lists every lowercase/symbol cell text that should become boolean `True` (covering Excel/Google Sheets `"TRUE"` once lowercased, plus common Unicode checkmarks).
- **Line 33 (`FALSE_TOKENS = {"false", "✗", "✘", "☐"}`)**: Constant `set` of lowercase/symbol strings that should become boolean `False`.
- **Line 34 (`SUPPORTED_FORMATS = ("json", "yaml", "toml", "csv", "tsv")`)**: A **tuple** (parentheses `( ... )` create an immutable, read-only sequence that cannot be accidentally modified later) listing all five file formats BMS reads and writes.
- **Lines 35–36 (two blank lines)**: **Strict PEP-8 rule**: always place **two blank lines** before every top-level `def` function or `class` definition!

</details>

#### Stage 1 Self-Check
<details>
<summary><strong>❓ Why is `SUPPORTED_FORMATS` a tuple `(...)` while `TRUE_TOKENS` is a set `{...}`? (Click to check your answer)</strong></summary>

- `TRUE_TOKENS` is only ever used for membership checks (`if lowered in TRUE_TOKENS:`), where a `set` is fastest and order doesn't matter.
- `SUPPORTED_FORMATS` is displayed in `--help` menus and error messages where we want a **predictable, fixed display order** (`json`, `yaml`, `toml`, `csv`, `tsv`) that cannot be accidentally `.append()`ed to—which is exactly what a `tuple` provides!

</details>

---

### Stage 2 (Lines 37–76): Teaching Python to Read Spreadsheet Types — `parse_cell` & `format_cell_for_csv`

#### Subgoal & Mental Model
When `csv.reader` reads `auth_api,TRUE,8001,1.5,` from a CSV file, it hands you five raw text strings: `["auth_api", "TRUE", "8001", "1.5", ""]`. If you dump those straight to JSON, your config file has `"enabled": "TRUE"` (a string!) and `"port": "8001"` (a string!), which breaks strongly-typed TOML/JSON config consumers.

`parse_cell(raw_text)` acts like a **mail-sorting funnel** testing each cell from most specific to most general, and `format_cell_for_csv(value)` reverses that process when exporting back to CSV/TSV:

| Raw CSV Text (`raw_text`) | Step in `parse_cell` That Catches It | Resulting Python Value & Type |
| :--- | :--- | :--- |
| `"   "` or `""` | Empty after `.strip()` | `""` (`str` — safe in TOML, unlike `None`!) |
| `"TRUE"` or `" ☑ "` | `.lower() in TRUE_TOKENS` | `True` (`bool`) |
| `"FALSE"` or `"☐"` | `.lower() in FALSE_TOKENS` | `False` (`bool`) |
| `"8001"` or `"-42"` | `int(cleaned)` | `8001` / `-42` (`int`) |
| `"007"` or `"02138"` | Blocked by `has_leading_zero` guard! | `"007"` / `"02138"` (`str` — preserves IDs & ZIP codes!) |
| `"0.75"` | `float(cleaned)` + `math.isfinite()` | `0.75` (`float`) |
| `"Nan"` (a person's name!) | Rejected by `math.isfinite()`! | `"Nan"` (`str` — avoids illegal JSON `NaN`!) |
| `"127.0.0.1"` | Both `int()` and `float()` raise `ValueError` | `"127.0.0.1"` (`str`) |

> [!IMPORTANT]
> **Two Real-World Bugs Most Tutorials Miss (And Why Your Teacher Warned About JSON!):**
> 1. **The `"Nan"` Bug**: In Python, `float("Nan")` and `float("inf")` *succeed* and return special floating-point values `nan` and `inf`! Worse, `json.dumps` outputs bare `NaN`, which is **illegal JSON** and crashes parsers! Checking `math.isfinite(number)` stops `"Nan"` and `"inf"` cold.
> 2. **The Leading-Zero ZIP Code Bug**: In Python, `int("02138")` turns a Boston ZIP code or employee ID `"007"` into `2138` or `7`, permanently destroying the leading zero! Our `has_leading_zero` check protects strings like `"007"` while still allowing `"0"` and `"0.75"`.

#### Plain-English Pseudocode
```text
FUNCTION parse_cell(raw_text):
    1. Trim spaces/tabs off both ends of raw_text -> store in `cleaned`.
    2. If `cleaned` is empty "", return "".
    3. Convert `cleaned` to lowercase:
       - If it matches a TRUE token, return boolean True.
       - If it matches a FALSE token, return boolean False.
    4. Strip any leading '+' or '-' sign into `unsigned`.
    5. Check if `unsigned` is longer than 1 character, starts with "0", and has no decimal point ".".
    6. If it does NOT have a leading zero:
       - Try converting `cleaned` to an integer `int(cleaned)` and return it. (Ignore ValueError.)
       - Try converting `cleaned` to a `float(cleaned)`; if `math.isfinite(number)`, return it. (Ignore ValueError.)
    7. Otherwise, return `cleaned` as plain text.

FUNCTION format_cell_for_csv(value):
    1. If `value` is a boolean (`True` or `False`), return "TRUE" or "FALSE".
    2. Otherwise, convert `value` to text with `str(value)` and return it.
```

#### Implementation Sketch (Try Filling in the `___` Blanks!)
```python
def parse_cell(raw_text: str) -> CellValue:
    cleaned = raw_text.___()
    if cleaned == "":
        return ""

    lowered = cleaned.lower()
    if lowered in TRUE_TOKENS:
        return ___
    if lowered in FALSE_TOKENS:
        return ___

    unsigned = cleaned.lstrip("+-")
    has_leading_zero = (
        len(unsigned) > 1
        and unsigned.startswith("0")
        and "." not in unsigned
    )
    if not has_leading_zero:
        try:
            return ___(cleaned)
        except ValueError:
            pass
        try:
            number = ___(cleaned)
            if math.isfinite(number):
                return number
        except ValueError:
            pass

    return cleaned


def format_cell_for_csv(value: CellValue) -> str:
    if isinstance(value, ___):
        return "TRUE" if value else "FALSE"
    return str(value)
```

<details>
<summary><strong>💡 Stage 2 Hint (Click if You Want a Nudge)</strong></summary>

- `.strip()` removes spaces and whitespace from both ends of a string.
- First try `int(cleaned)` (whole numbers) *before* `float(cleaned)` (decimals)—because `float("8001")` would turn whole port numbers into `8001.0` if you tried `float` first!
- In `format_cell_for_csv`, check `isinstance(value, bool)` so booleans format as spreadsheet `"TRUE"` / `"FALSE"`.

</details>

<details>
<summary><strong>🔑 Stage 2 Solution Code (Lines 37–76 of bms_solution.py)</strong></summary>

```python
def parse_cell(raw_text: str) -> CellValue:
    """Convert a raw CSV text cell into a bool, int, float, or str."""
    cleaned = raw_text.strip()
    if cleaned == "":
        return ""

    lowered = cleaned.lower()
    if lowered in TRUE_TOKENS:
        return True
    if lowered in FALSE_TOKENS:
        return False

    unsigned = cleaned.lstrip("+-")
    has_leading_zero = (
        len(unsigned) > 1
        and unsigned.startswith("0")
        and "." not in unsigned
    )
    if not has_leading_zero:
        try:
            return int(cleaned)
        except ValueError:
            pass
        try:
            number = float(cleaned)
            if math.isfinite(number):
                return number
        except ValueError:
            pass

    return cleaned


def format_cell_for_csv(value: CellValue) -> str:
    """Convert a typed Python cell value back into spreadsheet CSV text."""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    return str(value)
```

</details>

<details>
<summary><strong>🔬 Stage 2 Literal Line-by-Line Walkthrough (Every Single Line: Lines 37–76)</strong></summary>

- **Line 37 (`def parse_cell(raw_text: str) -> CellValue:`)**:
  - `def` defines a new function named `parse_cell`.
  - `raw_text: str` declares one input parameter named `raw_text`, annotated as a string (`str`).
  - `-> CellValue` documents that this function returns one `CellValue` (`str | int | float | bool`).
  - `:` starts the indented function body.
- **Line 38 (`    """Convert a raw CSV text cell into a bool, int, float, or str."""`)**: One-line function docstring explaining inputs and outputs.
- **Line 39 (`    cleaned = raw_text.strip()`)**: Calls `.strip()` on `raw_text` to trim accidental leading/trailing spaces (like `" TRUE "` in messy CSVs) and stores the result in `cleaned`. Strings in Python are immutable, so `raw_text` itself isn't mutated—a brand-new trimmed string is assigned to `cleaned`.
- **Line 40 (`    if cleaned == "":`)**: Uses `==` (equality comparison, *not* single `=` assignment!) to test whether the cell is completely blank.
- **Line 41 (`        return ""`)**: Immediately exits `parse_cell` and hands back an empty string `""`. (We return `""` rather than `None` because TOML has no `null` type, so `""` works cleanly across CSV, JSON, YAML, *and* TOML!)
- **Line 42 (blank line)**: Separates the empty-string guard from the boolean check.
- **Line 43 (`    lowered = cleaned.lower()`)**: Creates an all-lowercase copy (so `"TRUE"`, `"True"`, and `"true"` all become `"true"`). Checkmark symbols like `"✓"` are unchanged by `.lower()`.
- **Line 44 (`    if lowered in TRUE_TOKENS:`)**: Checks whether `lowered` is a member of our `TRUE_TOKENS` set from Line 32.
- **Line 45 (`        return True`)**: Hands back Python's genuine boolean `True` (notice the capital `T` and no quotes!).
- **Line 46 (`    if lowered in FALSE_TOKENS:`)**: Checks whether `lowered` is in `FALSE_TOKENS`.
- **Line 47 (`        return False`)**: Hands back Python's genuine boolean `False`.
- **Line 48 (blank line)**: Separates boolean detection from numeric detection.
- **Line 49 (`    unsigned = cleaned.lstrip("+-")`)**: `.lstrip("+-")` strips any `+` or `-` signs from the **left** side only (e.g., `"-007"` → `"007"`, `"-42"` → `"42"`), making it easy to inspect the first digit.
- **Line 50 (`    has_leading_zero = (`)**: Opens parentheses `(` so we can split a 3-part boolean expression cleanly across Lines 51–53 without exceeding 79 characters or needing ugly backslashes `\`.
- **Line 51 (`        len(unsigned) > 1`)**: Condition 1: There is more than one character (so plain `"0"` is *not* blocked—`"0"` should still become the integer `0`!).
- **Line 52 (`        and unsigned.startswith("0")`)**: Condition 2: The digits begin with `"0"` (like `"007"` or `"0.75"`).
- **Line 53 (`        and "." not in unsigned`)**: Condition 3: There is **no** decimal point (so `"0.75"` is *not* blocked—`"0.75"` should still become the float `0.75`, whereas `"007"` has `has_leading_zero == True`!).
- **Line 54 (`    )`)**: Closes the parenthesized boolean expression assigned to `has_leading_zero`.
- **Line 55 (`    if not has_leading_zero:`)**: Only attempts number conversion when `has_leading_zero` is `False`.
- **Line 56 (`        try:`)**: Starts a `try` block to test integer conversion. In Python, trying an operation and catching `ValueError` ("Easier to Ask Forgiveness than Permission", or **EAFP**) is cleaner and more reliable than `.isdigit()`, which fails on negative numbers like `"-42"`!
- **Line 57 (`            return int(cleaned)`)**: Attempts to parse `cleaned` into a whole `int` (like `"8001"` → `8001`). If it succeeds, the function immediately returns that `int`.
- **Line 58 (`        except ValueError:`)**: If `cleaned` isn't a whole integer (e.g., `"1.5"` or `"hello"`), `int()` raises `ValueError` and Python lands here.
- **Line 59 (`            pass`)**: `pass` is Python's explicit "do nothing and keep going" keyword—we simply move on to test whether it's a decimal `float`!
- **Line 60 (`        try:`)**: Starts a second `try` block to test floating-point decimal conversion.
- **Line 61 (`            number = float(cleaned)`)**: Attempts to parse `cleaned` as a `float` (e.g., `"1.5"` → `1.5`, `"1e-3"` → `0.001`).
- **Line 62 (`            if math.isfinite(number):`)**: Verifies `number` is a real finite number—rejecting `nan`, `inf`, and `-inf` (which `float("Nan")` or `float("Infinity")` would otherwise produce!).
- **Line 63 (`                return number`)**: Returns the valid `float`.
- **Line 64 (`        except ValueError:`)**: Catches non-numeric text like `"auth_api"` or `"127.0.0.1"`.
- **Line 65 (`            pass`)**: Does nothing and falls through to Line 67.
- **Line 66 (blank line)**: Visual breathing room before the final fallback return.
- **Line 67 (`    return cleaned`)**: If the cell wasn't blank, boolean, int, or finite float, returns the trimmed `str` as-is!
- **Lines 68–69 (two blank lines)**: PEP-8 two-blank-line separator between top-level functions.
- **Line 70 (`def format_cell_for_csv(value: CellValue) -> str:`)**: Defines the reverse helper that turns a Python `CellValue` back into text when writing `.csv` or `.tsv` files.
- **Line 71 (`    """Convert a typed Python cell value back into spreadsheet CSV text."""`)**: One-line docstring.
- **Line 72 (`    if isinstance(value, bool):`)**: Checks if `value` is a `bool` (`True` or `False`). **Crucial Python detail**: in Python, `bool` is a subclass of `int` (`isinstance(True, int)` is actually `True`!), so you must always check `bool` *before* `int`!
- **Line 73 (`        return "TRUE" if value else "FALSE"`)**: A **conditional expression** (ternary operator): returns uppercase `"TRUE"` (Excel/Google Sheets checkbox standard) when `value` is `True`, and `"FALSE"` when `value` is `False`.
- **Line 74 (`    return str(value)`)**: For numbers (`8001`, `1.5`) or strings (`"auth_api"`), converts cleanly to `str`.
- **Lines 75–76 (two blank lines)**: PEP-8 two-blank-line separator before `class TableRow`.

</details>

#### Stage 2 Self-Check
<details>
<summary><strong>❓ What would happen if we swapped the `int(cleaned)` block and the `float(cleaned)` block in `parse_cell`? (Click to check)</strong></summary>

Every whole integer like `"8001"` is *also* valid input to `float("8001")`, which returns `8001.0`! Every port number and ID in your exported JSON/YAML/TOML config would turn into a decimal (`port = 8001.0`) because `int(cleaned)` would never be reached. Always test `int` before `float`!

</details>

---

### Stage 3 (Lines 77–108): Building a Smart Row Object — `class TableRow`

#### Subgoal & Mental Model
Look back at your teacher's pseudocode in the original README:
```python
row = file.index(10)
row.column(10)
row.column.last()
```
Why create a small `TableRow` class instead of just handing back a raw list like `["auth_api", True, "127.0.0.1", 8001]`?
Because with a raw list, you have to memorize that column `3` is `"port"`. With `TableRow`, each row remembers **both** the table's `headers` (`["service", "enabled", "host", "port", ...]`) **and** its own `values`—so you can ask for `row.column(3)` **OR** `row.column("port")`, check `row.has_checkmark()`, or convert the row into a dictionary with `row.to_dict()`!

> [!CAUTION]
> **Mind-Blowing Python Trap — Why `1 == True` Can Corrupt Checkmark Detection!**
> Open Python and run `1 == True` and `0 == False`. Python prints **`True` for both**, because `bool` inherits from `int` (`True` has numeric value `1`, and `False` has numeric value `0`)!
> If a row has `retries = 1` and `enabled = False` (`[1, False]`), writing `if True in self.values:` evaluates `1 == True` and **falsely claims the row has a checkmark!**
> Instead, we write **`cell is True`** (`is` tests exact object identity with the boolean singleton `True`, so `1 is True` is **`False`**!).

#### Plain-English Pseudocode
```text
CLASS TableRow:
    METHOD __init__(headers, values):
        Save `headers` on `self.headers` and `values` on `self.values`.

    METHOD column(col):
        If `col` is a column name (a string):
            If `col` is not in `self.headers`, raise a clear KeyError.
            Look up the integer position of `col` in `self.headers`.
        Return `self.values[col]`.

    METHOD last_column():
        If `self.values` is empty, raise an IndexError.
        Return the last item `self.values[-1]`.

    METHOD has_checkmark(check_column = None):
        If `check_column` was specified, return whether `self.column(check_column) is True`.
        Otherwise, return True if ANY cell in `self.values` `is True`.

    METHOD to_dict():
        Pair each header with its matching value using `zip(..., strict=True)` and return as a dict.
```

#### Implementation Sketch (Try Filling in the `___` Blanks!)
```python
class TableRow:
    def __init__(self, headers: list[str], values: list[CellValue]) -> None:
        self.___ = headers
        self.___ = values

    def column(self, col: int | str) -> CellValue:
        if isinstance(col, str):
            if col not in self.headers:
                raise KeyError(f"Column {col!r} does not exist.")
            col = self.headers.___(col)
        return self.values[col]

    def last_column(self) -> CellValue:
        if not self.values:
            raise IndexError("This row contains no columns.")
        return self.values[___]

    def has_checkmark(self, check_column: str | None = None) -> bool:
        if check_column is not None:
            return self.column(check_column) ___ True
        return any(cell ___ True for cell in self.values)

    def to_dict(self) -> dict[str, CellValue]:
        return dict(___(self.headers, self.values, strict=True))
```

<details>
<summary><strong>💡 Stage 3 Hint (Click if You Want a Nudge)</strong></summary>

- Lists have an `.index(item)` method that returns the 0-based position of `item`.
- In Python, index `-1` always refers to the **last** item of a non-empty list (`self.values[-1]`).
- Use `is` (not `==`) to test exact boolean `True` identity, and `zip(...)` to pair `headers` with `values`.

</details>

<details>
<summary><strong>🔑 Stage 3 Solution Code (Lines 77–108 of bms_solution.py)</strong></summary>

```python
class TableRow:
    """Represents one row in a TabularFile with header-aware cell access."""

    def __init__(self, headers: list[str], values: list[CellValue]) -> None:
        self.headers = headers
        self.values = values

    def column(self, col: int | str) -> CellValue:
        """Return a cell value by 0-based index or column header name."""
        if isinstance(col, str):
            if col not in self.headers:
                raise KeyError(f"Column {col!r} does not exist.")
            col = self.headers.index(col)
        return self.values[col]

    def last_column(self) -> CellValue:
        """Return the value in the rightmost column of this row."""
        if not self.values:
            raise IndexError("This row contains no columns.")
        return self.values[-1]

    def has_checkmark(self, check_column: str | None = None) -> bool:
        """Return True if check_column (or any cell) is boolean True."""
        if check_column is not None:
            return self.column(check_column) is True
        return any(cell is True for cell in self.values)

    def to_dict(self) -> dict[str, CellValue]:
        """Convert this row into a {header: value} dictionary."""
        return dict(zip(self.headers, self.values, strict=True))
```

</details>

<details>
<summary><strong>🔬 Stage 3 Literal Line-by-Line Walkthrough (Every Single Line: Lines 77–108)</strong></summary>

- **Line 77 (`class TableRow:`)**: Declares a new class named `TableRow`. Notice PEP-8 `PascalCase` (capital `T`, capital `R`, no underscores)—unlike your Draft 1 `class file():`, which used lowercase and empty parentheses `()` (only needed when inheriting from another class).
- **Line 78 (`    """Represents one row in a TabularFile with header-aware cell access."""`)**: Class docstring explaining what one `TableRow` object represents.
- **Line 79 (blank line)**: PEP-8 blank line before the first method of a class.
- **Line 80 (`    def __init__(self, headers: list[str], values: list[CellValue]) -> None:`)**:
  - `__init__` (pronounced *"dunder init"*, short for *double-underscore initializer*) runs automatically whenever you create `TableRow(headers, values)`.
  - `self` is always the first parameter of an instance method: it refers to **this specific `TableRow` object being born**.
  - `-> None` indicates initializers configure `self` in place and don't return a value.
- **Line 81 (`        self.headers = headers`)**: Attaches the list of column names (`headers`) onto `self` so every other method on this row can access `self.headers`.
- **Line 82 (`        self.values = values`)**: Attaches this row's list of typed cell values onto `self.values`.
- **Line 83 (blank line)**: PEP-8 **one blank line** between methods inside a class.
- **Line 84 (`    def column(self, col: int | str) -> CellValue:`)**: Defines `column`, accepting *either* an integer position (`0`, `1`, `-1`) *or* a string header name (`"port"`), indicated by `int | str`.
- **Line 85 (`        """Return a cell value by 0-based index or column header name."""`)**: Method docstring.
- **Line 86 (`        if isinstance(col, str):`)**: Checks if the caller gave us a column name string like `"port"` rather than an integer.
- **Line 87 (`            if col not in self.headers:`)**: Checks if they misspelled the column name before looking it up.
- **Line 88 (`                raise KeyError(f"Column {col!r} does not exist.")`)**: `raise` stops and throws a `KeyError` (Python's standard exception for missing dictionary/header keys). Inside the f-string `f"..."`, `{col!r}` prints the `repr()` with quotes (e.g., `Column 'prot' does not exist.`), making typos obvious!
- **Line 89 (`            col = self.headers.index(col)`)**: Translates the string column name into its 0-based integer index (e.g., `"port"` → `3`).
- **Line 90 (`        return self.values[col]`)**: Uses square-bracket indexing `[col]` to fetch and return the cell value at that position (if an integer index is out of bounds, Python naturally raises `IndexError`).
- **Line 91 (blank line)**: Blank line between methods.
- **Line 92 (`    def last_column(self) -> CellValue:`)**: Implements your teacher's `row.column.last()` pseudocode cleanly in PEP-8 `snake_case`.
- **Line 93 (`        """Return the value in the rightmost column of this row."""`)**: Method docstring.
- **Line 94 (`        if not self.values:`)**: In Python, an empty list `[]` is "falsy", so `if not self.values:` means *"if `self.values` has zero items."*
- **Line 95 (`            raise IndexError("This row contains no columns.")`)**: Raises a clear, descriptive `IndexError` rather than Python's cryptic `"list index out of range"`.
- **Line 96 (`        return self.values[-1]`)**: Negative index `-1` counts 1 step backward from the end, returning the rightmost cell!
- **Line 97 (blank line)**: Blank line between methods.
- **Line 98 (`    def has_checkmark(self, check_column: str | None = None) -> bool:`)**: Checks whether this row has a `True` checkmark. `= None` makes `check_column` **optional**: you can call `row.has_checkmark("enabled")` for one column, or `row.has_checkmark()` to scan all columns!
- **Line 99 (`        """Return True if check_column (or any cell) is boolean True."""`)**: Method docstring.
- **Line 100 (`        if check_column is not None:`)**: Checks if the caller named a specific checkbox column. (Always test `is not None` rather than `if check_column:`, so even an empty string `""` isn't silently ignored!)
- **Line 101 (`            return self.column(check_column) is True`)**: Fetches that cell via `self.column(...)` and returns `True` **only** if it is literally the boolean `True` (not the integer `1` or a non-empty string!).
- **Line 102 (`        return any(cell is True for cell in self.values)`)**: Built-in `any(...)` loops across every `cell` in `self.values` and immediately short-circuits with `True` as soon as it finds one where `cell is True` (or returns `False` if none match).
- **Line 103 (blank line)**: Blank line between methods.
- **Line 104 (`    def to_dict(self) -> dict[str, CellValue]:`)**: Converts the row into a Python dictionary like `{"service": "auth_api", "enabled": True, ...}`.
- **Line 105 (`        """Convert this row into a {header: value} dictionary."""`)**: Method docstring.
- **Line 106 (`        return dict(zip(self.headers, self.values, strict=True))`)**:
  - `zip(list_a, list_b, strict=True)` pairs up items like teeth on a zipper: `(headers[0], values[0])`, `(headers[1], values[1])`, etc.
  - `strict=True` ensures Python raises `ValueError` immediately if `headers` and `values` ever had mismatched lengths, instead of silently dropping extra cells!
  - `dict(...)` turns those `(key, value)` pairs into a dictionary.
- **Lines 107–108 (two blank lines)**: PEP-8 two-blank-line separator before `class TabularFile`.

</details>

#### Stage 3 Self-Check
<details>
<summary><strong>❓ Why did we write `strict=True` inside `zip(self.headers, self.values, strict=True)`? (Click to check)</strong></summary>

Without `strict=True`, `zip(["a", "b"], [1, 2, 3])` **silently throws away `3`**! Adding `strict=True` (a best practice enforced by modern linters like Ruff rule `B905`) guarantees mismatched row lengths are never swept under the rug.

</details>

---

### Stage 4 (Lines 109–203): Opening CSV/TSV Files Without Crashing — `TabularFile.__init__`, `load`, & `_load_delimited`

#### Subgoal & Mental Model
Look at your teacher's crucial design rule:
> *"file validation should be possible without blowing up the parser, e.g., `file.isValid()`"*

Think about what happens if someone writes:
```python
table = TabularFile("missing_or_corrupted.csv")
if table.is_valid():
    ...
```
If `TabularFile.__init__` allowed `open()` to throw an uncaught `FileNotFoundError` or `UnicodeDecodeError`, Python would **crash on line 1** and never even reach `if table.is_valid():`!
Instead, `TabularFile` keeps an internal clipboard called **`self.errors: list[str]`**. When `self.load()` encounters a missing file, an empty file, bad UTF-8 bytes, or a ragged row (e.g., 6 headers on line 1, but only 4 cells on line 5), it **writes a clear human-readable note onto `self.errors`** and returns `False` calmly without blowing up!

Here is a Notional Machine snapshot of what `TabularFile("sample_config.csv")` builds in memory:

```text
TabularFile instance (`self`)
 ├── self.path      = WindowsPath('sample_config.csv')
 ├── self.delimiter = ','
 ├── self.headers   = ['service', 'enabled', 'host', 'port', 'timeout_sec', 'notes']
 ├── self.rows      = [
 │     ['auth_api',         True,  '127.0.0.1', 8001, 1.5,  'Core login and token service'],
 │     ['legacy_ftp',       False, '127.0.0.1', 21,   5.0,  'Deprecated file server'],
 │     ...
 │   ]
 └── self.errors    = []   <-- Empty list means ZERO problems found!
```

#### Plain-English Pseudocode
```text
CLASS TabularFile:
    METHOD __init__(path=None, headers=None, rows=None, delimiter=None):
        1. Convert `path` into a `Path` object (if provided).
        2. Copy `headers` and `rows` into fresh lists (or empty lists `[]`), pick default delimiter (tab for .tsv, comma otherwise), and set `self.errors = []`.
        3. If a file `path` was given (and in-memory headers/rows were not already passed in), call `self.load()`.

    METHOD load():
        1. Reset `self.headers`, `self.rows`, and `self.errors` to empty lists.
        2. Check that `self.path` is not None, exists on disk, and is a regular file (not a folder!); if not, append a message to `self.errors` and return False.
        3. Check the lowercase file extension (`.csv`, `.tsv`, `.json`, `.yaml`/`.yml`, `.toml`) inside a `try / except` block and dispatch to `_load_delimited` or `_load_structured`.
        4. If any I/O or parser error occurs, record it in `self.errors` and return False.
        5. Return `self.is_valid()`.

    METHOD _load_delimited(path, delimiter):
        1. Open `path` in UTF-8 read mode with `newline=""` and read all rows with `csv.reader`.
        2. If file has 0 rows, record "File is empty." in `self.errors` and return.
        3. Strip spaces from row 0 to create `self.headers`. If all headers are blank, record an error and return.
        4. Loop over remaining rows (starting at line_num = 2):
           - If a row's length doesn't equal `len(self.headers)`, append a line-numbered message to `self.errors`.
           - Convert every cell with `parse_cell(cell)` and append to `self.rows`.
```

#### Implementation Sketch (Try Filling in the `___` Blanks!)
```python
class TabularFile:
    def __init__(
        self,
        path: str | Path | None = None,
        headers: list[str] | None = None,
        rows: list[list[CellValue]] | None = None,
        delimiter: str | None = None,
    ) -> None:
        self.path: Path | None = Path(path) if path is not None else None
        self.headers: list[str] = list(headers) if headers is not None else []
        self.rows: list[list[CellValue]] = (
            [list(row) for row in rows] if rows is not None else []
        )
        self.delimiter: str = delimiter or self._default_delimiter()
        self.___: list[str] = []

        if self.path is not None and headers is None and rows is None:
            self.___()

    # ... _default_delimiter() returns "\t" for .tsv else "," ...
    # ... load() checks self.path.exists() and self.path.is_file(), then calls _load_delimited ...

    def _load_delimited(self, path: Path, delimiter: str) -> None:
        with path.open(mode="r", encoding="utf-8", newline="") as in_f:
            raw_rows = list(csv.___(in_f, delimiter=delimiter))
        # Check empty, store stripped raw_rows[0] in self.headers,
        # and parse raw_rows[1:] with parse_cell(...)!
```

<details>
<summary><strong>💡 Stage 4 Hint (Click if You Want a Nudge)</strong></summary>

- Store validation messages in `self.errors: list[str] = []`, and call `self.load()` when `self.path` is given without pre-built `headers`/`rows`.
- Inside `_load_delimited`, use `enumerate(raw_rows[1:], start=2)`—why `start=2`? Because row `0` in `raw_rows` is **Line 1** (the header row) in Excel/VS Code, so the first data row is **Line 2**! Reporting the real line number makes fixing broken CSVs effortless.

</details>

<details>
<summary><strong>🔑 Stage 4 Solution Code (Lines 109–203 of bms_solution.py)</strong></summary>

```python
class TabularFile:
    """In-memory table supporting validation, search, edits, JOINs, export."""

    def __init__(
        self,
        path: str | Path | None = None,
        headers: list[str] | None = None,
        rows: list[list[CellValue]] | None = None,
        delimiter: str | None = None,
    ) -> None:
        self.path: Path | None = Path(path) if path is not None else None
        self.headers: list[str] = list(headers) if headers is not None else []
        self.rows: list[list[CellValue]] = (
            [list(row) for row in rows] if rows is not None else []
        )
        self.delimiter: str = delimiter or self._default_delimiter()
        self.errors: list[str] = []

        if self.path is not None and headers is None and rows is None:
            self.load()

    def _default_delimiter(self) -> str:
        """Choose tab for .tsv files and comma for everything else."""
        if self.path is not None and self.path.suffix.lower() == ".tsv":
            return "\t"
        return ","

    def load(self) -> bool:
        """Load data from self.path into headers and rows without crashing."""
        self.headers = []
        self.rows = []
        self.errors = []

        if self.path is None:
            self.errors.append("No input file path was provided.")
            return False
        if not self.path.exists():
            self.errors.append(f"File not found: {self.path}")
            return False
        if not self.path.is_file():
            self.errors.append(f"Path is not a regular file: {self.path}")
            return False

        suffix = self.path.suffix.lower()
        try:
            if suffix in {".csv", ".tsv"}:
                delim = "\t" if suffix == ".tsv" else self.delimiter
                self._load_delimited(self.path, delim)
            elif suffix == ".json":
                text = self.path.read_text(encoding="utf-8")
                self._load_structured(json.loads(text))
            elif suffix in {".yaml", ".yml"}:
                if yaml is None:
                    self.errors.append("PyYAML is required for YAML files.")
                    return False
                text = self.path.read_text(encoding="utf-8")
                self._load_structured(yaml.safe_load(text))
            elif suffix == ".toml":
                text = self.path.read_text(encoding="utf-8")
                self._load_structured(tomllib.loads(text))
            else:
                self._load_delimited(self.path, self.delimiter)
        except (OSError, UnicodeDecodeError, ValueError, csv.Error) as exc:
            self.errors.append(f"Failed to read {self.path.name}: {exc}")
            return False
        except Exception as exc:
            self.errors.append(f"Failed to parse {self.path.name}: {exc}")
            return False

        return self.is_valid()

    def _load_delimited(self, path: Path, delimiter: str) -> None:
        """Read CSV or TSV rows from path and infer cell data types."""
        with path.open(mode="r", encoding="utf-8", newline="") as in_f:
            raw_rows = list(csv.reader(in_f, delimiter=delimiter))

        if not raw_rows:
            self.errors.append("File is empty.")
            return

        self.headers = [col.strip() for col in raw_rows[0]]
        if not any(self.headers):
            self.errors.append("Header row is blank.")
            return

        expected = len(self.headers)
        for line_num, raw_row in enumerate(raw_rows[1:], start=2):
            if len(raw_row) != expected:
                msg = (
                    f"Line {line_num} has {len(raw_row)} columns; "
                    f"expected {expected}."
                )
                self.errors.append(msg)
            self.rows.append([parse_cell(cell) for cell in raw_row])
```

</details>

<details>
<summary><strong>🔬 Stage 4 Literal Line-by-Line Walkthrough (Every Single Line: Lines 109–203)</strong></summary>

- **Line 109 (`class TabularFile:`)**: Declares our main table class using PEP-8 `PascalCase` (replacing Draft 1's `class file():`).
- **Line 110 (`    """In-memory table supporting validation, search, edits, JOINs, export."""`)**: Concise class docstring.
- **Line 111 (blank line)**: Blank line before `__init__`.
- **Lines 112–118 (`    def __init__( ... ) -> None:`)**: Multi-line constructor signature. Every parameter defaults to `None` so `TabularFile` can be created **either** from a file on disk (`TabularFile("sample_config.csv")`) **or** directly from Python lists in memory (`TabularFile(headers=[...], rows=[...])`).
- **Line 119 (`        self.path: Path | None = Path(path) if path is not None else None`)**: Converts a string path like `"sample_config.csv"` into a smart `Path` object, or keeps `None` for purely in-memory tables.
- **Line 120 (`        self.headers: list[str] = list(headers) if headers is not None else []`)**: Makes a **shallow copy** (`list(headers)`) so editing `self.headers` later won't accidentally mutate a caller's external list! Defaults to `[]`.
- **Lines 121–123 (`        self.rows: list[list[CellValue]] = ( [list(row) for row in rows] if rows is not None else [] )`)**: Copies each inner row list (`[list(row) for row in rows]`) so our table owns its own independent 2D grid in memory.
- **Line 124 (`        self.delimiter: str = delimiter or self._default_delimiter()`)**: Uses the caller's custom `delimiter` if provided (e.g., `";"`), or falls back to `self._default_delimiter()`.
- **Line 125 (`        self.errors: list[str] = []`)**: Initializes the validation error log as an empty list.
- **Line 126 (blank line)**: Visual separation before auto-loading.
- **Line 127 (`        if self.path is not None and headers is None and rows is None:`)**: Checks if the user gave us a file path to open (rather than passing pre-filtered in-memory `headers` and `rows`, as `filter_checked` does in Stage 8).
- **Line 128 (`            self.load()`)**: Automatically loads and validates the file from disk.
- **Line 129 (blank line)**: Blank line between methods.
- **Line 130 (`    def _default_delimiter(self) -> str:`)**: A single leading underscore `_` in Python is a polite convention meaning *"internal helper method used by `TabularFile` itself."*
- **Line 131 (`        """Choose tab for .tsv files and comma for everything else."""`)**: Helper docstring.
- **Line 132 (`        if self.path is not None and self.path.suffix.lower() == ".tsv":`)**: `.suffix` returns the file extension including the dot (e.g., `".tsv"` or `".TSV"`). `.lower()` makes it case-insensitive.
- **Line 133 (`            return "\t"`)**: `"\t"` is the **escape sequence** for a Tab character (`TSV` = Tab-Separated Values).
- **Line 134 (`        return ","`)**: Default delimiter is a comma (`,` for `CSV`).
- **Line 135 (blank line)**: Blank line between methods.
- **Line 136 (`    def load(self) -> bool:`)**: Public method that reads `self.path` and returns `True` if valid or `False` if any problem occurred.
- **Lines 137 (`        """Load data from self.path into headers and rows without crashing."""`)**: Method docstring.
- **Lines 138–140 (`        self.headers = []` / `self.rows = []` / `self.errors = []`)**: Resets state cleanly in case `.load()` is called a second time to reload an updated file.
- **Line 141 (blank line)**: Separates state reset from pre-flight file checks.
- **Lines 142–144 (`        if self.path is None:` ... `return False`)**: Guard 1: if no path was set, logs an error message and returns `False` instead of crashing.
- **Lines 145–147 (`        if not self.path.exists():` ... `return False`)**: Guard 2: checks whether the path actually exists on your hard drive.
- **Lines 148–150 (`        if not self.path.is_file():` ... `return False`)**: Guard 3: ensures someone didn't accidentally pass a *folder* name like `C:\Users` instead of a file!
- **Line 151 (blank line)**: Separates guards from format dispatch.
- **Line 152 (`        suffix = self.path.suffix.lower()`)**: Grabs the lowercase extension once (e.g., `".csv"`, `".json"`, `".toml"`).
- **Line 153 (`        try:`)**: Wraps all file reading and parsing inside an exception handler so corrupt files cannot crash Python.
- **Line 154 (`            if suffix in {".csv", ".tsv"}:`)**: Checks for comma- or tab-delimited spreadsheet files.
- **Line 155 (`                delim = "\t" if suffix == ".tsv" else self.delimiter`)**: Forces tab for `.tsv`, otherwise uses `self.delimiter`.
- **Line 156 (`                self._load_delimited(self.path, delim)`)**: Delegates to `_load_delimited` below.
- **Lines 157–159 (`            elif suffix == ".json":` ... `self._load_structured(json.loads(text))`)**: Reads UTF-8 text from disk, parses JSON into Python lists/dicts with `json.loads(text)`, and hands it to `_load_structured` (Stage 5).
- **Lines 160–163 (`            elif suffix in {".yaml", ".yml"}:` ... `if yaml is None:` ...)**: Supports both `.yaml` and `.yml`. Checks if external `PyYAML` is installed first; if missing, logs a helpful error and returns `False`.
- **Lines 164–165 (`                text = self.path.read_text(encoding="utf-8")` / `self._load_structured(yaml.safe_load(text))`)**: Uses `yaml.safe_load` (**never** plain `yaml.load`, which can execute arbitrary code from untrusted files!).
- **Lines 166–168 (`            elif suffix == ".toml":` ... `self._load_structured(tomllib.loads(text))`)**: Reads UTF-8 text and parses TOML using built-in `tomllib.loads`.
- **Lines 169–170 (`            else:` / `self._load_delimited(self.path, self.delimiter)`)**: For custom extensions like `.txt` or `.dat`, attempts delimited parsing using `self.delimiter`.
- **Lines 171–173 (`        except (OSError, UnicodeDecodeError, ValueError, csv.Error) as exc:` ...)**: Catches standard file permission errors (`OSError`), non-UTF-8 binary files (`UnicodeDecodeError`), malformed JSON/TOML (`ValueError`— note `json.JSONDecodeError` and `tomllib.TOMLDecodeError` both inherit from `ValueError`!), and broken CSV quoting (`csv.Error`), recording the exact reason in `self.errors`.
- **Lines 174–176 (`        except Exception as exc:` ...)**: Safety net for third-party `yaml.YAMLError` exceptions (which don't inherit from `ValueError`), logging them cleanly into `self.errors` without catching system interrupts like `KeyboardInterrupt`.
- **Line 177 (blank line)**: Separates `try/except` from final validation return.
- **Line 178 (`        return self.is_valid()`)**: Returns `True` only if zero errors occurred and the loaded table is rectangular.
- **Line 179 (blank line)**: Blank line between methods.
- **Line 180 (`    def _load_delimited(self, path: Path, delimiter: str) -> None:`)**: Helper method dedicated to reading CSV and TSV files.
- **Line 181 (`        """Read CSV or TSV rows from path and infer cell data types."""`)**: Method docstring.
- **Line 182 (`        with path.open(mode="r", encoding="utf-8", newline="") as in_f:`)**: Context manager (`with`) guarantees `in_f` closes automatically the moment Python leaves the indented block—even if an exception happens!
- **Line 183 (`            raw_rows = list(csv.reader(in_f, delimiter=delimiter))`)**: Reads every row into a list of string lists (`list[list[str]]`).
- **Line 184 (blank line)**: Separates file reading from header checks.
- **Lines 185–187 (`        if not raw_rows:` / `self.errors.append("File is empty.")` / `return`)**: Stops gracefully if the file had 0 bytes.
- **Line 188 (blank line)**: Visual separation.
- **Line 189 (`        self.headers = [col.strip() for col in raw_rows[0]]`)**: A **list comprehension**! Loops over every `col` in the first row (`raw_rows[0]`), trims spaces (`" port "` → `"port"`), and builds `self.headers`.
- **Lines 190–192 (`        if not any(self.headers):` / `self.errors.append("Header row is blank.")` / `return`)**: Catches a file whose first line is just `,,,` with no column names.
- **Line 193 (blank line)**: Separates header setup from data-row parsing.
- **Line 194 (`        expected = len(self.headers)`)**: Caches the expected column count once before the loop.
- **Line 195 (`        for line_num, raw_row in enumerate(raw_rows[1:], start=2):`)**:
  - `raw_rows[1:]` slices all rows *after* the header row.
  - `enumerate(..., start=2)` pairs each row with its real 1-based text-editor line number (`2`, `3`, `4`, ...).
- **Lines 196–201 (`            if len(raw_row) != expected:` ... `self.errors.append(msg)`)**: Detects ragged rows (too few or too many commas on a line!). Notice how Python automatically joins adjacent f-strings inside parentheses (`f"..." f"..."`), keeping lines under 79 characters cleanly.
- **Line 202 (`            self.rows.append([parse_cell(cell) for cell in raw_row])`)**: Runs our Stage 2 `parse_cell()` funnel on every cell in `raw_row` (turning `"TRUE"` → `True`, `"8001"` → `8001`, etc.) and appends the typed row to `self.rows`.
- **Line 203 (blank line)**: Blank line before Stage 5's `_load_structured`.

</details>

#### Stage 4 Self-Check
<details>
<summary><strong>❓ Why did we use `yaml.safe_load(text)` on Line 165 instead of `yaml.load(text)`? (Click to check)</strong></summary>

In PyYAML, unrestricted `yaml.load()` allows special YAML tags that construct arbitrary Python objects and can **execute malicious system commands** if you ever open an untrusted `.yaml` file! `yaml.safe_load()` restricts parsing strictly to safe basic data types (dicts, lists, strings, numbers, booleans, None). Always use `safe_load`!

</details>

---

### Stage 5 (Lines 204–261): Multi-Format Ingestion & Validation — `_load_structured`, `_coerce_value`, & `is_valid`

#### Subgoal & Mental Model
Remember what you wrote at the top of `BMS.py`:
> *"The final state of the project will be a CLI application that handles multiple input and output formats (CSV, JSON, TOML, YAML...) and preserve the data structure when converting between formats."*

When you read a `.json`, `.yaml`, or `.toml` file back in, it might be shaped in any of **four real-world layouts**:
1. **A `{"rows": [...]}` wrapper** (which TOML requires for top-level lists of tables `[[rows]]`).
2. **A direct list of row dictionaries**: `[{"service": "auth_api", "port": 8001}, ...]`.
3. **A keyed config dictionary** (like `[auth_api]` sections in TOML!): `{"auth_api": {"port": 8001}, "web": {"port": 3000}}`.
4. **A 2D list of lists** (like Draft 1 of your `BMS.py`!): `[["service", "port"], ["auth_api", 8001]]`.

`_load_structured()` recognizes all four shapes and normalizes them into the exact same `self.headers` + `self.rows` grid—so once loaded, **every single feature** (searching, editing, `JOIN`ing, or exporting to another format) works identically! And `is_valid()` verifies that zero errors occurred and every row has the exact right number of columns.

#### Plain-English Pseudocode
```text
METHOD _load_structured(data):
    1. Unwrap `data` into a list called `records`:
       - If `data` is a dict containing a `"rows"` list -> `records = data["rows"]`.
       - Else if `data` is already a list -> `records = data`.
       - Else if `data` is a non-empty dict of dicts -> turn each section `{k: {...}}` into `{"key": k, ...}`.
       - Else record an error and return.
    2. If `records` is empty, record an error and return.
    3. If `records[0]` is a list (2D grid format), use `records[0]` as `self.headers` and coerce `records[1:]` into `self.rows`.
    4. Verify every item in `records` is a dictionary; take `self.headers` from `records[0].keys()`, check that every subsequent dictionary has matching keys, and build `self.rows`.

STATIC METHOD _coerce_value(value):
    Turn `None` into `""`, keep `bool`/`int`/`float`/`str` as-is, and stringify anything exotic.

METHOD is_valid():
    Return False if `self.errors` is non-empty or `self.headers` is empty; otherwise return True only if every row's length equals `len(self.headers)`.
```

#### Implementation Sketch (Try Filling in the `___` Blanks!)
```python
    def _load_structured(self, data: Any) -> None:
        if isinstance(data, dict) and isinstance(data.get("rows"), list):
            records = data["___"]
        elif isinstance(data, list):
            records = data
        elif (
            isinstance(data, dict)
            and data
            and all(isinstance(v, dict) for v in data.values())
        ):
            records = [{"key": k, **v} for k, v in data.items()]
        else:
            self.errors.append("File does not contain tabular records.")
            return
        # ... extract self.headers and self.rows from records ...

    @staticmethod
    def _coerce_value(value: Any) -> CellValue:
        if value is None:
            return ___
        if isinstance(value, (bool, int, float, str)):
            return value
        return str(value)

    def is_valid(self) -> bool:
        if self.errors or not self.headers:
            return ___
        expected = len(self.headers)
        return ___(len(row) == expected for row in self.rows)
```

<details>
<summary><strong>💡 Stage 5 Hint (Click if You Want a Nudge)</strong></summary>

- TOML wraps top-level arrays of rows under the `"rows"` key.
- `_coerce_value` converts `None` (`null` in JSON/YAML) into `""` so converting JSON → TOML never crashes on `None`!
- In `is_valid()`, Python's built-in `all(...)` returns `True` only when *every single row* satisfies `len(row) == expected` (and returns `False` earlier if `self.errors` exists).

</details>

<details>
<summary><strong>🔑 Stage 5 Solution Code (Lines 204–261 of bms_solution.py)</strong></summary>

```python
    def _load_structured(self, data: Any) -> None:
        """Convert parsed JSON, YAML, or TOML data into headers and rows."""
        if isinstance(data, dict) and isinstance(data.get("rows"), list):
            records = data["rows"]
        elif isinstance(data, list):
            records = data
        elif (
            isinstance(data, dict)
            and data
            and all(isinstance(v, dict) for v in data.values())
        ):
            records = [{"key": k, **v} for k, v in data.items()]
        else:
            self.errors.append("File does not contain tabular records.")
            return

        if not records:
            self.errors.append("Structured file contains zero records.")
            return

        if isinstance(records[0], list):
            self.headers = [str(col) for col in records[0]]
            self.rows = [
                [self._coerce_value(cell) for cell in row]
                for row in records[1:]
            ]
            return

        if not all(isinstance(rec, dict) for rec in records):
            self.errors.append("Records must all be dicts or all be lists.")
            return

        self.headers = list(records[0].keys())
        for index, rec in enumerate(records, start=1):
            if list(rec.keys()) != self.headers:
                self.errors.append(
                    f"Record {index} keys do not match header keys."
                )
            self.rows.append(
                [self._coerce_value(rec.get(h, "")) for h in self.headers]
            )

    @staticmethod
    def _coerce_value(value: Any) -> CellValue:
        """Normalize a loaded JSON/YAML/TOML value into a valid CellValue."""
        if value is None:
            return ""
        if isinstance(value, (bool, int, float, str)):
            return value
        return str(value)

    def is_valid(self) -> bool:
        """Return True if the file parsed cleanly into a rectangular table."""
        if self.errors or not self.headers:
            return False
        expected = len(self.headers)
        return all(len(row) == expected for row in self.rows)
```

</details>

<details>
<summary><strong>🔬 Stage 5 Literal Line-by-Line Walkthrough (Every Single Line: Lines 204–261)</strong></summary>

- **Line 204 (`    def _load_structured(self, data: Any) -> None:`)**: Internal helper accepting `data` (whatever Python object `json.loads`, `yaml.safe_load`, or `tomllib.loads` returned).
- **Line 205 (`        """Convert parsed JSON, YAML, or TOML data into headers and rows."""`)**: Method docstring.
- **Line 206 (`        if isinstance(data, dict) and isinstance(data.get("rows"), list):`)**: Checks Layout 1: is `data` a dictionary with a `"rows"` key holding a list (like `[[rows]]` from TOML)? `.get("rows")` safely returns `None` instead of crashing with `KeyError` if `"rows"` isn't there.
- **Line 207 (`            records = data["rows"]`)**: Unwraps that inner list of row records.
- **Lines 208–209 (`        elif isinstance(data, list):` / `records = data`)**: Checks Layout 2 (or 4): top-level JSON/YAML list `[...]`.
- **Lines 210–214 (`        elif ( isinstance(data, dict) and data and all(isinstance(v, dict) for v in data.values()) ):`)**: Checks Layout 3: a non-empty dictionary whose values are *all* inner dictionaries (like `{"auth_api": {"port": 8001}}`).
- **Line 215 (`            records = [{"key": k, **v} for k, v in data.items()]`)**: Flattens each outer key `k` into a `"key"` column! The `**v` syntax (**dictionary unpacking**) pours all key-value pairs of `v` right into the new dictionary after `"key": k`.
- **Lines 216–218 (`        else:` / `self.errors.append(...)` / `return`)**: If `data` was just a bare number or string (like `"hello"`), logs an error and returns cleanly.
- **Line 219 (blank line)**: Separates unwrapping from empty-list check.
- **Lines 220–222 (`        if not records:` ... `return`)**: Rejects empty record lists (`[]`) with a clear error message.
- **Line 223 (blank line)**: Separates 2D list handling from dict-record handling.
- **Line 224 (`        if isinstance(records[0], list):`)**: Detects Layout 4 (a 2D list-of-lists JSON file like Draft 1 of your `BMS.py` created!).
- **Line 225 (`            self.headers = [str(col) for col in records[0]]`)**: Converts the first sub-list into string column headers.
- **Lines 226–229 (`            self.rows = [ [self._coerce_value(cell) for cell in row] for row in records[1:] ]`)**: Nested list comprehension converting every cell of every remaining sub-list into a clean `CellValue`.
- **Line 230 (`            return`)**: Done loading 2D list format; exits `_load_structured`.
- **Line 231 (blank line)**: Separates 2D list branch from dictionary branch.
- **Lines 232–234 (`        if not all(isinstance(rec, dict) for rec in records):` ... `return`)**: Guards against mixed garbage like `[{"a": 1}, 42]`.
- **Line 235 (blank line)**: Visual separation.
- **Line 236 (`        self.headers = list(records[0].keys())`)**: Extracts column names in exact order from the first dictionary's keys.
- **Line 237 (`        for index, rec in enumerate(records, start=1):`)**: Loops over every record dictionary, numbering them starting at `1` for friendly error messages.
- **Lines 238–241 (`            if list(rec.keys()) != self.headers:` ... `self.errors.append(...)`)**: Ensures every record has the exact same schema/keys as the first record.
- **Lines 242–244 (`            self.rows.append( [self._coerce_value(rec.get(h, "")) for h in self.headers] )`)**: Pulls values in `self.headers` order and normalizes each cell via `_coerce_value`.
- **Line 245 (blank line)**: Blank line between methods.
- **Line 246 (`    @staticmethod`)**: A **decorator**! Normally methods take `self` as their first argument. `@staticmethod` tells Python: *"This small helper lives inside `TabularFile` for tidy organization, and doesn't need `self` because it only inspects its input `value`."*
- **Line 247 (`    def _coerce_value(value: Any) -> CellValue:`)**: Notice there is no `self` parameter because of `@staticmethod`.
- **Line 248 (`        """Normalize a loaded JSON/YAML/TOML value into a valid CellValue."""`)**: Docstring.
- **Lines 249–250 (`        if value is None:` / `return ""`)**: Converts JSON `null` / YAML `~` into `""` so every format (including TOML!) stays compatible.
- **Lines 251–252 (`        if isinstance(value, (bool, int, float, str)):` / `return value`)**: Passes native `CellValue` types straight through untouched.
- **Line 253 (`        return str(value)`)**: Converts anything unexpected (like a nested list or `datetime` from TOML) into a string so serialization never blows up.
- **Line 254 (blank line)**: Blank line between methods.
- **Line 255 (`    def is_valid(self) -> bool:`)**: Implements your teacher's `file.isValid()` requirement in PEP-8 `snake_case`!
- **Line 256 (`        """Return True if the file parsed cleanly into a rectangular table."""`)**: Docstring.
- **Lines 257–258 (`        if self.errors or not self.headers:` / `return False`)**: Immediately returns `False` if any error was logged during `load()` OR if the table has no headers.
- **Line 259 (`        expected = len(self.headers)`)**: Reads the required width of the table.
- **Line 260 (`        return all(len(row) == expected for row in self.rows)`)**: Returns `True` if and only if **every single row** has the exact width `expected` (a rectangular grid!).
- **Line 261 (blank line)**: Blank line before Stage 6.

</details>

#### Stage 5 Self-Check
<details>
<summary><strong>❓ If a CSV file has a valid header row (`a,b,c`) and zero data rows underneath it, what does `is_valid()` return? (Click to check)</strong></summary>

It returns **`True`**! `self.errors` is empty, `self.headers` is `['a', 'b', 'c']` (non-empty), and `all(...)` over an empty `self.rows` list `[]` evaluates to `True` in Python ("vacuous truth"—zero rows violated the column count!). An empty template spreadsheet with headers is a valid 0-row table.

</details>

---

### Stage 6 (Lines 262–313): Navigating & Searching Cells — Counts, `get_row`, `last_row`, & Regex Search

#### Subgoal & Mental Model
In your Draft 1 `BMS.py`, you started writing `getRowNumber(self, row_index)`, `getColNumber(self, col_index)`, and `getCellByXY(self, row_index, col_index)`, and your teacher's notes listed:
- `file.index(10)` & `file.last()`
- `file.rowSearch(pattern)` & `file.cellSearch(pattern)`

Notice two big improvements we make over Draft 1:
1. `row_count(self)` and `column_count(self)` **do not take unused dummy arguments** like `row_index`, and `column_count(self)` measures `len(self.headers)` (which never crashes on a 0-row table, unlike `len(rows[0])`!).
2. A tiny 9-line helper `_resolve_col(self, col)` lets **every** method in the entire class accept *either* a column number (`3`) *or* a column name (`"port"`) without duplicating `if isinstance(col, str):` ten times (**DRY — Don't Repeat Yourself**)!

#### Plain-English Pseudocode
```text
METHOD row_count():    return number of items in `self.rows`.
METHOD column_count(): return number of items in `self.headers`.

METHOD _resolve_col(col):
    If `col` is a string: raise KeyError if missing from `self.headers`, else return `self.headers.index(col)`.
    If integer `col` is outside valid bounds `[-len(headers), len(headers))`, raise IndexError.
    Return `col`.

METHOD get_row(row_index): return `TableRow(self.headers, self.rows[row_index])`.
METHOD last_row():         raise IndexError if `self.rows` is empty, else return `TableRow(self.headers, self.rows[-1])`.
METHOD get_cell(r, col):   return `self.rows[r][self._resolve_col(col)]`.

METHOD search_rows(pattern):
    Compile `pattern` as a case-insensitive regular expression.
    Return a list of `TableRow` objects for every row where ANY cell's text matches `regex`.

METHOD search_cells(pattern):
    Compile `pattern` as a case-insensitive regular expression.
    Loop over every (row_idx, col_idx, cell); collect `(row_idx, header_name, cell)` wherever `regex` matches.
```

#### Implementation Sketch (Try Filling in the `___` Blanks!)
```python
    def row_count(self) -> int:
        return len(self.___)

    def column_count(self) -> int:
        return len(self.___)

    def _resolve_col(self, col: int | str) -> int:
        if isinstance(col, str):
            if col not in self.headers:
                raise KeyError(f"Unknown column header: {col!r}")
            return self.headers.index(col)
        if col < -len(self.headers) or col >= len(self.headers):
            raise IndexError(f"Column index {col} is out of range.")
        return col

    def get_row(self, row_index: int) -> TableRow:
        return ___(self.headers, self.rows[row_index])

    # ... last_row(), get_cell() ...

    def search_rows(self, pattern: str) -> list[TableRow]:
        regex = re.compile(pattern, re.___)
        matches: list[TableRow] = []
        for row in self.rows:
            if any(regex.search(str(cell)) for cell in row):
                matches.append(TableRow(self.headers, row))
        return matches
```

<details>
<summary><strong>💡 Stage 6 Hint (Click if You Want a Nudge)</strong></summary>

- `self.rows` holds the data rows (`row_count`), while `self.headers` defines the columns (`column_count`).
- `get_row` wraps the row in our Stage 3 `TableRow` class!
- `re.IGNORECASE` makes searching for `" core "` match `"Core login"` regardless of capitalization.

</details>

<details>
<summary><strong>🔑 Stage 6 Solution Code (Lines 262–313 of bms_solution.py)</strong></summary>

```python
    def row_count(self) -> int:
        """Return the number of data rows (excluding the header row)."""
        return len(self.rows)

    def column_count(self) -> int:
        """Return the number of columns defined by the header row."""
        return len(self.headers)

    def _resolve_col(self, col: int | str) -> int:
        """Convert a column index or header name into a valid int index."""
        if isinstance(col, str):
            if col not in self.headers:
                raise KeyError(f"Unknown column header: {col!r}")
            return self.headers.index(col)
        if col < -len(self.headers) or col >= len(self.headers):
            raise IndexError(f"Column index {col} is out of range.")
        return col

    def get_row(self, row_index: int) -> TableRow:
        """Return a TableRow wrapper for the given 0-based data row index."""
        return TableRow(self.headers, self.rows[row_index])

    def last_row(self) -> TableRow:
        """Return a TableRow wrapper for the final data row in the table."""
        if not self.rows:
            raise IndexError("Table has no data rows.")
        return TableRow(self.headers, self.rows[-1])

    def get_cell(self, row_index: int, col: int | str) -> CellValue:
        """Return the value at (row_index, col)."""
        col_idx = self._resolve_col(col)
        return self.rows[row_index][col_idx]

    def search_rows(self, pattern: str) -> list[TableRow]:
        """Return every row where at least one cell matches regex pattern."""
        regex = re.compile(pattern, re.IGNORECASE)
        matches: list[TableRow] = []
        for row in self.rows:
            if any(regex.search(str(cell)) for cell in row):
                matches.append(TableRow(self.headers, row))
        return matches

    def search_cells(self, pattern: str) -> list[tuple[int, str, CellValue]]:
        """Return (row_index, header_name, value) for every matching cell."""
        regex = re.compile(pattern, re.IGNORECASE)
        hits: list[tuple[int, str, CellValue]] = []
        for row_idx, row in enumerate(self.rows):
            for col_idx, cell in enumerate(row):
                if regex.search(str(cell)):
                    hits.append((row_idx, self.headers[col_idx], cell))
        return hits
```

</details>

<details>
<summary><strong>🔬 Stage 6 Literal Line-by-Line Walkthrough (Every Single Line: Lines 262–313)</strong></summary>

- **Lines 262–264 (`    def row_count(self) -> int:` ... `return len(self.rows)`)**: Returns how many data rows are currently stored in `self.rows`.
- **Line 265 (blank line)**: Blank line between methods.
- **Lines 266–268 (`    def column_count(self) -> int:` ... `return len(self.headers)`)**: Returns how many columns exist by measuring `self.headers` (safe even when `self.rows` is empty!).
- **Line 269 (blank line)**: Blank line between methods.
- **Line 270 (`    def _resolve_col(self, col: int | str) -> int:`)**: Shared translator turning `"port"` or `3` into a verified integer index.
- **Line 271 (`        """Convert a column index or header name into a valid int index."""`)**: Docstring.
- **Lines 272–275 (`        if isinstance(col, str):` ... `return self.headers.index(col)`)**: If `col` is text, checks membership in `self.headers`, raises a helpful `KeyError` if absent, or returns its 0-based index.
- **Lines 276–277 (`        if col < -len(self.headers) or col >= len(self.headers):` / `raise IndexError(...)`)**: Validates integer bounds (supporting Python's negative indices like `-1` down to `-len(self.headers)`, while rejecting out-of-bounds numbers like `99`).
- **Line 278 (`        return col`)**: Returns the verified integer index.
- **Line 279 (blank line)**: Blank line between methods.
- **Lines 280–282 (`    def get_row(self, row_index: int) -> TableRow:` ... `return TableRow(self.headers, self.rows[row_index])`)**: Implements `file.index(10)` from the lesson notes! Wraps `self.rows[row_index]` in a `TableRow` so you can immediately chain `table.get_row(0).column("port")`.
- **Line 283 (blank line)**: Blank line between methods.
- **Lines 284–288 (`    def last_row(self) -> TableRow:` ... `return TableRow(self.headers, self.rows[-1])`)**: Implements `file.last()`! Checks `if not self.rows:` first for a friendly `IndexError`, then wraps `self.rows[-1]`.
- **Line 289 (blank line)**: Blank line between methods.
- **Lines 290–293 (`    def get_cell(self, row_index: int, col: int | str) -> CellValue:` ... `return self.rows[row_index][col_idx]`)**: Upgraded version of your Draft 1 `getCellByXY`: reads from `self.rows` and accepts either `get_cell(0, 3)` or `get_cell(0, "port")`.
- **Line 294 (blank line)**: Blank line between methods.
- **Line 295 (`    def search_rows(self, pattern: str) -> list[TableRow]:`)**: Implements `file.rowSearch(pattern)`.
- **Line 296 (`        """Return every row where at least one cell matches regex pattern."""`)**: Docstring.
- **Line 297 (`        regex = re.compile(pattern, re.IGNORECASE)`)**: Pre-compiles `pattern` once *outside* the loop (much faster than compiling it on every single cell!) with case-insensitive matching. Plain words like `"dashboard"` work automatically as substring searches, and power users can also pass regexes like `"^800[0-9]$"`!
- **Line 298 (`        matches: list[TableRow] = []`)**: Starts an empty accumulator list for matching rows.
- **Line 299 (`        for row in self.rows:`)**: Visits each row in top-to-bottom order.
- **Line 300 (`            if any(regex.search(str(cell)) for cell in row):`)**: Converts each cell to `str(cell)` (so numbers like `9090` are searchable too!) and checks if `regex.search(...)` finds a match anywhere in the row.
- **Line 301 (`                matches.append(TableRow(self.headers, row))`)**: Wraps matching rows as `TableRow` objects.
- **Line 302 (`        return matches`)**: Returns all matching rows (or `[]` if nothing matched).
- **Line 303 (blank line)**: Blank line between methods.
- **Line 304 (`    def search_cells(self, pattern: str) -> list[tuple[int, str, CellValue]]:`)**: Implements `file.cellSearch(pattern)`, returning exact 3-item coordinate tuples `(row_index, column_name, cell_value)`.
- **Line 305 (`        """Return (row_index, header_name, value) for every matching cell."""`)**: Docstring.
- **Line 306 (`        regex = re.compile(pattern, re.IGNORECASE)`)**: Pre-compiles the pattern once.
- **Line 307 (`        hits: list[tuple[int, str, CellValue]] = []`)**: Initializes the list of cell hits.
- **Line 308 (`        for row_idx, row in enumerate(self.rows):`)**: Outer loop tracking both `row_idx` (`0, 1, 2...`) and `row`.
- **Line 309 (`            for col_idx, cell in enumerate(row):`)**: Inner loop tracking both `col_idx` (`0, 1, 2...`) and `cell` across the row.
- **Line 310 (`                if regex.search(str(cell)):`)**: Tests whether this specific cell matches `pattern`.
- **Line 311 (`                    hits.append((row_idx, self.headers[col_idx], cell))`)**: Appends a 3-tuple pairing the row number, human-readable column header name, and actual typed cell value!
- **Line 312 (`        return hits`)**: Returns all matching cell coordinates.
- **Line 313 (blank line)**: Blank line before Stage 7.

</details>

#### Stage 6 Self-Check
<details>
<summary><strong>❓ Why did we write `str(cell)` inside `regex.search(str(cell))` on Lines 300 and 310? (Click to check)</strong></summary>

Because Stage 2 converted cells into real `int`, `float`, and `bool` objects (like `8001` and `True`)! Python's `re.search()` only operates on strings and throws `TypeError: expected string or bytes-like object, got 'int'` if handed a number directly. Wrapping `str(cell)` makes numbers and booleans searchable seamlessly.

</details>

---

### Stage 7 (Lines 314–355): Safely Editing Rows & Columns — `update_cell`, `add_row_after`, & The Tricky `add_column`

#### Subgoal & Mental Model
Look back at that intriguing comment your teacher wrote in the original README:
```python
file.updateCell(row, column)
file.addRowAfter(row)
file.addColumn(column) # this is much trickier than you think!
```
**Why IS `add_column` much trickier than beginners think?!**
Because beginners almost always write:
```python
self.headers.append("region")  # ❌ BUG! You now have 7 headers, while every row still has 6 cells!
```
The moment you append to `self.headers` without *also* appending a cell to **every single row in `self.rows`**, your table stops being a rectangle (`is_valid()` instantly becomes `False`, and `zip(..., strict=True)` blows up!).
Even trickier: what if the caller passes custom column values `values=["us-east", "eu-west"]` for a 5-row table, and you appended to `self.headers` *before* checking `len(values) == len(self.rows)`? Then when an error is raised halfway through, `self.headers` is **already corrupted**!
**Golden Rule of Safe Mutation**: Validate **everything** at the top of the method *before* changing a single list!

Also notice how `update_cell` differs from your Draft 1 `writeCellByXY`: in Draft 1, changing *one cell* immediately overwrote a `.json` file on disk! Separating **in-memory edits** (`update_cell`, `add_row_after`, `add_column`) from **saving to disk** (`write_new`, `commit` in Stage 9) lets you make 500 cell edits in microseconds without thrashing your hard drive 500 times.

#### Plain-English Pseudocode
```text
METHOD update_cell(row_index, col, value):
    Resolve `col` to an integer `col_idx` and set `self.rows[row_index][col_idx] = value`.

METHOD add_row_after(row_index, new_row):
    1. If `len(new_row)` doesn't match `len(self.headers)`, raise ValueError BEFORE changing anything.
    2. If `row_index` is less than -1 or >= `len(self.rows)`, raise IndexError.
    3. Insert a copy of `new_row` at position `row_index + 1` (so `-1` inserts at index `0`, the very top!).

METHOD add_column(header, values=None, default=""):
    1. Trim `header`; raise ValueError if blank or if `clean_header` already exists in `self.headers`.
    2. If `values` list was provided and `len(values) != len(self.rows)`, raise ValueError BEFORE mutating!
    3. Append `clean_header` to `self.headers`.
    4. Loop over every `(idx, row)` in `self.rows` and append `values[idx]` (or `default` if `values` is None).
```

#### Implementation Sketch (Try Filling in the `___` Blanks!)
```python
    def update_cell(self, row_index: int, col: int | str, value: CellValue) -> None:
        col_idx = self._resolve_col(col)
        self.rows[___][___] = value

    def add_row_after(self, row_index: int, new_row: list[CellValue]) -> None:
        if len(new_row) != len(self.headers):
            raise ValueError(f"Row has {len(new_row)} values; expected {len(self.headers)}.")
        if row_index < -1 or row_index >= len(self.rows):
            raise IndexError(f"Row index {row_index} is out of range.")
        self.rows.___(row_index + 1, list(new_row))

    def add_column(
        self,
        header: str,
        values: list[CellValue] | None = None,
        default: CellValue = "",
    ) -> None:
        clean_header = header.strip()
        # Validate non-blank, non-duplicate, and len(values) == len(self.rows) FIRST!
        self.headers.append(clean_header)
        for idx, row in enumerate(self.rows):
            cell_value = values[idx] if values is not None else ___
            row.append(cell_value)
```

<details>
<summary><strong>💡 Stage 7 Hint (Click if You Want a Nudge)</strong></summary>

- Python lists have `.insert(position, item)` to slide a new element into the middle of a list! Using `row_index + 1` places the new row *right after* `row_index`.
- In `add_column`, when `values` is `None`, every existing row gets `default` (which defaults to `""`) appended to its right end.

</details>

<details>
<summary><strong>🔑 Stage 7 Solution Code (Lines 314–355 of bms_solution.py)</strong></summary>

```python
    def update_cell(
        self,
        row_index: int,
        col: int | str,
        value: CellValue,
    ) -> None:
        """Overwrite a single cell in memory at (row_index, col)."""
        col_idx = self._resolve_col(col)
        self.rows[row_index][col_idx] = value

    def add_row_after(self, row_index: int, new_row: list[CellValue]) -> None:
        """Insert new_row after row_index (use -1 to insert at the top)."""
        if len(new_row) != len(self.headers):
            raise ValueError(
                f"Row has {len(new_row)} values; expected {len(self.headers)}."
            )
        if row_index < -1 or row_index >= len(self.rows):
            raise IndexError(f"Row index {row_index} is out of range.")
        self.rows.insert(row_index + 1, list(new_row))

    def add_column(
        self,
        header: str,
        values: list[CellValue] | None = None,
        default: CellValue = "",
    ) -> None:
        """Append a new column to headers and every existing row safely."""
        clean_header = header.strip()
        if not clean_header:
            raise ValueError("Column header cannot be blank.")
        if clean_header in self.headers:
            raise ValueError(f"Column {clean_header!r} already exists.")
        if values is not None and len(values) != len(self.rows):
            raise ValueError(
                f"Got {len(values)} column values for {len(self.rows)} rows."
            )

        self.headers.append(clean_header)
        for idx, row in enumerate(self.rows):
            cell_value = values[idx] if values is not None else default
            row.append(cell_value)
```

</details>

<details>
<summary><strong>🔬 Stage 7 Literal Line-by-Line Walkthrough (Every Single Line: Lines 314–355)</strong></summary>

- **Lines 314–319 (`    def update_cell( self, row_index: int, col: int | str, value: CellValue, ) -> None:`)**: Multi-line method signature wrapped cleanly under 79 characters. Notice the trailing comma after `value: CellValue,`—Python allows trailing commas in multi-line parameter lists so git diffs stay clean!
- **Line 320 (`        """Overwrite a single cell in memory at (row_index, col)."""`)**: Docstring.
- **Line 321 (`        col_idx = self._resolve_col(col)`)**: Translates `"port"` or `3` into a validated integer column index.
- **Line 322 (`        self.rows[row_index][col_idx] = value`)**: Indexes into row `row_index`, then cell `col_idx`, and assigns `value` in memory.
- **Line 323 (blank line)**: Blank line between methods.
- **Line 324 (`    def add_row_after(self, row_index: int, new_row: list[CellValue]) -> None:`)**: Implements `file.addRowAfter(row)`.
- **Line 325 (`        """Insert new_row after row_index (use -1 to insert at the top)."""`)**: Docstring noting the handy `-1` convention (`-1 + 1 == 0`, inserting before row `0`!).
- **Lines 326–329 (`        if len(new_row) != len(self.headers):` ... `raise ValueError(...)`)**: Refuses to insert a row with too few or too many columns, protecting rectangular table integrity.
- **Lines 330–331 (`        if row_index < -1 or row_index >= len(self.rows):` / `raise IndexError(...)`)**: Validates `row_index` explicitly (since Python's `list.insert(999, x)` silently clamps out-of-range indices instead of warning you about bugs!).
- **Line 332 (`        self.rows.insert(row_index + 1, list(new_row))`)**: Inserts a defensive copy `list(new_row)` immediately after `row_index`.
- **Line 333 (blank line)**: Blank line between methods.
- **Lines 334–339 (`    def add_column( self, header: str, values: list[CellValue] | None = None, default: CellValue = "", ) -> None:`)**: Implements `file.addColumn(column)` with two convenient modes: pass explicit `values=[...]` for each row, OR omit `values` to fill every row with `default` (defaulting to `""`).
- **Line 340 (`        """Append a new column to headers and every existing row safely."""`)**: Docstring.
- **Line 341 (`        clean_header = header.strip()`)**: Trims accidental spaces around the new column name.
- **Lines 342–343 (`        if not clean_header:` / `raise ValueError("Column header cannot be blank.")`)**: Validation Check 1: prevents nameless columns (which would break dictionary keys in JSON/YAML/TOML!).
- **Lines 344–345 (`        if clean_header in self.headers:` / `raise ValueError(f"Column {clean_header!r} already exists.")`)**: Validation Check 2: prevents duplicate column names (which would silently overwrite each other when converted to `{header: value}` dictionaries!).
- **Lines 346–349 (`        if values is not None and len(values) != len(self.rows):` ... `raise ValueError(...)`)**: Validation Check 3: verifies `values` has one entry per existing row *before* touching `self.headers`!
- **Line 350 (blank line)**: Separates the "validation zone" from the "mutation zone"—if execution reaches Line 351, the operation is **guaranteed** to succeed completely!
- **Line 351 (`        self.headers.append(clean_header)`)**: Adds the new column header at the right edge of `self.headers`.
- **Line 352 (`        for idx, row in enumerate(self.rows):`)**: Visits every existing data row along with its 0-based index `idx`.
- **Line 353 (`            cell_value = values[idx] if values is not None else default`)**: Picks either the `idx`-th value from `values` or `default`.
- **Line 354 (`            row.append(cell_value)`)**: Appends the new cell onto the right end of `row`, keeping `len(row) == len(self.headers)` for every single row!
- **Line 355 (blank line)**: Blank line before Stage 8.

</details>

#### Stage 7 Self-Check
<details>
<summary><strong>❓ Why would duplicate column names in a CSV (like two columns both named `port`) cause data loss when exporting to JSON/TOML? (Click to check)</strong></summary>

Because JSON objects, YAML mappings, and TOML tables are **dictionaries** where every key must be unique! If two columns were both named `"port"`, `dict(zip(["port", "port"], [8001, 9090]))` would silently overwrite `8001` and keep only `{"port": 9090}`. Blocking duplicate headers in `add_column` prevents silent data loss!

</details>

---

### Stage 8 (Lines 356–421): Checkmarks & `JOIN` Operations — `filter_checked`, `join_checked_values`, & `join_with`

#### Subgoal & Mental Model
**This stage brings your exact vision at the top of `README.md` to life!**
> *"Spec: essentially an operation that takes csv, uses a 'JOIN' function on anything with a check mark (which is represented as a 'true' boolean value in csv i believe) and then make it parse to like TOML, YAML, or JSON format"*

Notice how we design all three checkmark / `JOIN` methods to return **new objects without destroying your original table** (a clean design principle called **immutability / non-destructive transformations**):

1. **`filter_checked(check_column=None)`**: Scans rows using `TableRow.has_checkmark()` and returns a brand-new `TabularFile` containing **only the checked (`True`) rows**.
2. **`join_checked_values(target_column, separator=", ", check_column=None)`**: Works just like Google Sheets `=JOIN(", ", FILTER(A2:A, B2:B=TRUE))`! On [sample_config.csv](./sample_config.csv), `table.join_checked_values("service")` returns:
   `"auth_api, web_dashboard, metrics_exporter"`.
3. **`join_with(other, on_column, only_checked=False, check_column=None)`**: Performs a fast **relational Hash-JOIN** across two tables! Suppose Table A has `service, enabled, port` and Table B has `service, owner_team, ready`. Joining on `"service"` with `only_checked=True` merges matching checked rows from both spreadsheets into one combined `TabularFile`!

Here is a Tracing Table showing how `join_with` uses a dictionary (`right_lookup`) instead of slow nested loops:

```text
Left Table (checked rows):                Right Table (checked rows):
  ['auth_api', True, 8001]                  ['auth_api', 'security', True]
  ['web_dashboard', True, 3000]             ['metrics_exporter', 'sre', True]
  ['metrics_exporter', True, 9090]

Step 1: Build `right_lookup` dict keyed by 'service':
  {
    'auth_api':         [['auth_api', 'security', True]],
    'metrics_exporter': [['metrics_exporter', 'sre', True]],
  }

Step 2: Look up each Left row's key in O(1) instant time & glue extra columns on:
  Merged Headers: ['service', 'enabled', 'port', 'team', 'ready']
  Merged Row 0:   ['auth_api', True, 8001, 'security', True]
  Merged Row 1:   ['metrics_exporter', True, 9090, 'sre', True]
  ('web_dashboard' wasn't checked in Right Table, so Inner-JOIN omits it!)
```

#### Plain-English Pseudocode
```text
METHOD filter_checked(check_column=None):
    1. If `check_column` is given, verify it exists via `_resolve_col`.
    2. Collect copies of every `row` where `TableRow(self.headers, row).has_checkmark(check_column)` is True.
    3. Return a new `TabularFile` holding `self.headers` and `kept_rows`.

METHOD join_checked_values(target_column, separator=", ", check_column=None):
    1. Call `checked = self.filter_checked(check_column)`.
    2. Find `col_idx` for `target_column` and join `[str(row[col_idx]) for row in checked.rows]` with `separator`.

METHOD join_with(other, on_column, only_checked=False, check_column=None):
    1. If `only_checked` is True, filter both `self` (`left`) and `other` (`right`) to checked rows first.
    2. Find the column index of `on_column` in both `left` and `right`.
    3. Build a `right_lookup` dictionary mapping each key value -> list of matching right rows.
    4. Build `merged_headers` = all `left.headers` + non-key `right.headers` (prefixing `"joined_"` if a column name collides!).
    5. Loop over `left.rows`: for every matching row in `right_lookup.get(key, [])`, concatenate `left_row + extra_right_cells`.
    6. Return a new `TabularFile(headers=merged_headers, rows=merged_rows)`.
```

#### Implementation Sketch (Try Filling in the `___` Blanks!)
```python
    def filter_checked(self, check_column: str | None = None) -> "TabularFile":
        if check_column is not None:
            self._resolve_col(check_column)

        kept_rows: list[list[CellValue]] = []
        for row in self.rows:
            if TableRow(self.headers, row).___(check_column):
                kept_rows.append(list(row))

        return TabularFile(
            path=self.path,
            headers=self.headers,
            rows=kept_rows,
            delimiter=self.delimiter,
        )

    def join_checked_values(
        self,
        target_column: int | str,
        separator: str = ", ",
        check_column: str | None = None,
    ) -> str:
        checked = self.___(check_column)
        col_idx = checked._resolve_col(target_column)
        return separator.___(str(row[col_idx]) for row in checked.rows)
```

<details>
<summary><strong>💡 Stage 8 Hint (Click if You Want a Nudge)</strong></summary>

- Reuse the building blocks you already built! `filter_checked` calls `TableRow(...).has_checkmark(check_column)`, and `join_checked_values` calls `self.filter_checked(check_column)` followed by Python's `separator.join(...)` string method!
- Notice `"TabularFile"` is in quotes in the return type hint `-> "TabularFile"` because Python hasn't finished reading the `class TabularFile:` block yet (a **forward reference**).

</details>

<details>
<summary><strong>🔑 Stage 8 Solution Code (Lines 356–421 of bms_solution.py)</strong></summary>

```python
    def filter_checked(self, check_column: str | None = None) -> "TabularFile":
        """Return a new TabularFile keeping only rows with a True checkmark."""
        if check_column is not None:
            self._resolve_col(check_column)

        kept_rows: list[list[CellValue]] = []
        for row in self.rows:
            if TableRow(self.headers, row).has_checkmark(check_column):
                kept_rows.append(list(row))

        return TabularFile(
            path=self.path,
            headers=self.headers,
            rows=kept_rows,
            delimiter=self.delimiter,
        )

    def join_checked_values(
        self,
        target_column: int | str,
        separator: str = ", ",
        check_column: str | None = None,
    ) -> str:
        """Join target_column values across all checked rows into a string."""
        checked = self.filter_checked(check_column)
        col_idx = checked._resolve_col(target_column)
        return separator.join(str(row[col_idx]) for row in checked.rows)

    def join_with(
        self,
        other: "TabularFile",
        on_column: str,
        only_checked: bool = False,
        check_column: str | None = None,
    ) -> "TabularFile":
        """Inner-JOIN this table with another TabularFile on on_column."""
        left = self.filter_checked(check_column) if only_checked else self
        right = other.filter_checked(check_column) if only_checked else other

        left_key_idx = left._resolve_col(on_column)
        right_key_idx = right._resolve_col(on_column)

        right_lookup: dict[CellValue, list[list[CellValue]]] = {}
        for r_row in right.rows:
            key = r_row[right_key_idx]
            right_lookup.setdefault(key, []).append(r_row)

        extra_indices = [
            idx for idx in range(len(right.headers)) if idx != right_key_idx
        ]
        merged_headers = list(left.headers)
        for idx in extra_indices:
            candidate = right.headers[idx]
            if candidate in merged_headers:
                candidate = f"joined_{candidate}"
            merged_headers.append(candidate)

        merged_rows: list[list[CellValue]] = []
        for l_row in left.rows:
            key = l_row[left_key_idx]
            for r_row in right_lookup.get(key, []):
                extra_cells = [r_row[idx] for idx in extra_indices]
                merged_rows.append(list(l_row) + extra_cells)

        return TabularFile(headers=merged_headers, rows=merged_rows)
```

</details>

<details>
<summary><strong>🔬 Stage 8 Literal Line-by-Line Walkthrough (Every Single Line: Lines 356–421)</strong></summary>

- **Line 356 (`    def filter_checked(self, check_column: str | None = None) -> "TabularFile":`)**: Returns a filtered `TabularFile`. Quotes around `"TabularFile"` tell Python this return type refers to the class currently being defined.
- **Line 357 (`        """Return a new TabularFile keeping only rows with a True checkmark."""`)**: Docstring.
- **Lines 358–359 (`        if check_column is not None:` / `self._resolve_col(check_column)`)**: Pre-validates `check_column` right away—even if `self.rows` happens to be empty, passing a bogus column name like `"nonexistent"` immediately raises `KeyError` instead of silently returning an empty table!
- **Line 360 (blank line)**: Visual separation.
- **Line 361 (`        kept_rows: list[list[CellValue]] = []`)**: Accumulator list for checked rows.
- **Lines 362–364 (`        for row in self.rows:` / `if TableRow(self.headers, row).has_checkmark(check_column):` / `kept_rows.append(list(row))`)**: Delegates checkmark detection to our Stage 3 `TableRow.has_checkmark()` (which safely uses `is True`!) and copies matching rows.
- **Line 365 (blank line)**: Visual separation.
- **Lines 366–371 (`        return TabularFile( path=self.path, headers=self.headers, rows=kept_rows, delimiter=self.delimiter, )`)**: Constructs and returns a new in-memory `TabularFile` (remember Line 127: because `headers` and `rows` are passed in, `__init__` does *not* reload `self.path` from disk!).
- **Line 372 (blank line)**: Blank line between methods.
- **Lines 373–378 (`    def join_checked_values( self, target_column: int | str, separator: str = ", ", check_column: str | None = None, ) -> str:`)**: Spreadsheet-style `JOIN` across checked rows, defaulting to `", "` between items.
- **Line 379 (`        """Join target_column values across all checked rows into a string."""`)**: Docstring.
- **Line 380 (`        checked = self.filter_checked(check_column)`)**: Reuses `filter_checked` so checkmark rules live in one single place!
- **Line 381 (`        col_idx = checked._resolve_col(target_column)`)**: Resolves `target_column` (e.g., `"service"` → `0`).
- **Line 382 (`        return separator.join(str(row[col_idx]) for row in checked.rows)`)**: Extracts `str(row[col_idx])` from every checked row and glues them together with `separator` in between.
- **Line 383 (blank line)**: Blank line between methods.
- **Lines 384–390 (`    def join_with( self, other: "TabularFile", on_column: str, only_checked: bool = False, check_column: str | None = None, ) -> "TabularFile":`)**: Relational inner-JOIN combining two `TabularFile` tables on a shared column name (`on_column`).
- **Line 391 (`        """Inner-JOIN this table with another TabularFile on on_column."""`)**: Docstring.
- **Lines 392–393 (`        left = self.filter_checked(check_column) if only_checked else self` / `right = ...`)**: If `only_checked=True`, filters **both** tables to checked rows before joining!
- **Line 394 (blank line)**: Visual separation.
- **Lines 395–396 (`        left_key_idx = left._resolve_col(on_column)` / `right_key_idx = right._resolve_col(on_column)`)**: Finds the integer column index of `on_column` in each table (raising `KeyError` immediately if either table lacks `on_column`).
- **Line 397 (blank line)**: Visual separation.
- **Line 398 (`        right_lookup: dict[CellValue, list[list[CellValue]]] = {}`)**: Creates a hash-table index mapping each join key (like `"auth_api"`) to a list of matching rows from `right`. Why a *list* of rows? Because in a one-to-many join, two rows in `right` might share the same key!
- **Lines 399–401 (`        for r_row in right.rows:` / `key = r_row[right_key_idx]` / `right_lookup.setdefault(key, []).append(r_row)`)**: `dict.setdefault(key, [])` is a clean Python idiom meaning: *"If `key` isn't in `right_lookup` yet, insert `key: []` first; either way, hand back the list at `right_lookup[key]` so we can `.append(r_row)`."*
- **Line 402 (blank line)**: Visual separation.
- **Lines 403–405 (`        extra_indices = [ idx for idx in range(len(right.headers)) if idx != right_key_idx ]`)**: Lists every column index in `right` *except* `right_key_idx` (so we don't duplicate the join column `on_column` twice in the merged result!).
- **Line 406 (`        merged_headers = list(left.headers)`)**: Starts merged headers with a copy of `left`'s headers.
- **Lines 407–411 (`        for idx in extra_indices:` ... `if candidate in merged_headers: candidate = f"joined_{candidate}"` ... `merged_headers.append(candidate)`)**: Appends each extra header from `right`. If both tables have a non-key column with the same name (like `"enabled"` or `"notes"`!), renames the right table's column to `"joined_enabled"` / `"joined_notes"` so headers stay 100% unique!
- **Line 412 (blank line)**: Visual separation.
- **Line 413 (`        merged_rows: list[list[CellValue]] = []`)**: Accumulator for joined rows.
- **Lines 414–418 (`        for l_row in left.rows:` / `key = l_row[left_key_idx]` / `for r_row in right_lookup.get(key, []):` / `extra_cells = ...` / `merged_rows.append(list(l_row) + extra_cells)`)**: Looks up `key` in `right_lookup` in instant `O(1)` time (`.get(key, [])` returns an empty list if there's no match, skipping unmatched rows cleanly) and glues `list(l_row) + extra_cells` together with `+`!
- **Line 419 (blank line)**: Visual separation.
- **Line 420 (`        return TabularFile(headers=merged_headers, rows=merged_rows)`)**: Returns the newly joined table ready to be searched, edited, or exported to JSON/YAML/TOML!
- **Line 421 (blank line)**: Blank line before Stage 9.

</details>

#### Stage 8 Self-Check
<details>
<summary><strong>❓ Why did we build `right_lookup` (a dictionary) in `join_with` instead of looping over all `right.rows` inside `for l_row in left.rows:`? (Click to check)</strong></summary>

With a nested loop over two 10,000-row CSVs, Python would perform `10,000 × 10,000 = 100,000,000` comparisons (`O(N × M)` quadratic time—several seconds of lag!). Building `right_lookup` once takes `10,000` steps and looking up `10,000` left rows takes `10,000` steps (`20,000` total operations—`O(N + M)` linear time, **5,000× faster**!).

</details>

---

### Stage 9 (Lines 422–503): Exporting to JSON, YAML, TOML, CSV & TSV Safely — `to_records`, `to_keyed_dict`, `serialize`, `write_new`, & `commit`

#### Subgoal & Mental Model
Now we turn your cleaned, typed, checkmark-filtered `TabularFile` into real configuration files that your other projects can ingest! Notice we support **two config layouts**:

- **List of Records (`to_records()`)** — great for tabular datasets:
  ```json
  [
      {"service": "auth_api", "enabled": true, "port": 8001}
  ]
  ```
- **Keyed Config Sections (`to_keyed_dict("service")`)** — great for application config files (especially `.toml`, `.yaml`, and `.json`!):
  ```toml
  [auth_api]
  enabled = true
  port = 8001
  ```

> [!IMPORTANT]
> **Why `jm` Said *"json.dump is notoriously buggy"* — And How `serialize()` + `write_new()` Solves It:**
> 1. **Never stream `json.dump(obj, out_f)` directly into an open `"w"` file**: Opening a file with `mode="w"` immediately erases the file on disk. If an error happens halfway through `json.dump()`, you are left with a broken, half-written JSON file! Instead, `serialize()` builds the **entire** string in RAM first (`json.dumps(...)`), and `write_new()` writes to disk **only after serialization succeeded 100%**.
> 2. **`allow_nan=False`**: By default, Python's `json.dumps` allows `float('nan')` and outputs `NaN`, which is **illegal under the official JSON specification (RFC 8259)**! Passing `allow_nan=False` forces Python to reject invalid numbers immediately.
> 3. **TOML's Top-Level Table Rule**: Unlike JSON and YAML, a TOML file **cannot** start with a bare list `[...]` at the top level—it *must* be a dictionary/table! So when `payload` is a `list`, Line 481 wraps it as `{"rows": payload}`, which `tomlkit` writes cleanly as `[[rows]]`!

#### Plain-English Pseudocode
```text
METHOD to_records():
    Convert every row into a `{header: value}` dictionary and return the list.

METHOD to_keyed_dict(key_column):
    Use each row's `key_column` value as an outer section name mapping to `{other_header: value, ...}`.

METHOD serialize(fmt="json", key_by=None):
    1. Normalize `fmt` (lowercase, strip leading dot, map "yml" -> "yaml") and verify it is in SUPPORTED_FORMATS.
    2. If `fmt` is "csv" or "tsv": write headers and `format_cell_for_csv` rows into an in-memory `io.StringIO()` buffer and return the text.
    3. Build `payload`: call `to_keyed_dict(key_by)` if `key_by` was provided, else `to_records()`.
    4. If "json": return `json.dumps(payload, indent=4, allow_nan=False) + "\n"`.
    5. If "yaml": ensure `yaml` is installed, then return `yaml.safe_dump(payload, sort_keys=False, allow_unicode=True)`.
    6. If "toml": ensure `tomlkit` is installed, wrap lists in `{"rows": payload}`, and return `tomlkit.dumps(...)`.

METHOD write_new(output_path, fmt=None, key_by=None):
    Infer `fmt` from `output_path` extension if omitted, run `self.serialize(...)` in memory FIRST, then write UTF-8 text to disk.

METHOD commit():
    Raise ValueError if `self.path` is None, else call `self.write_new(self.path)`.
```

#### Implementation Sketch (Try Filling in the `___` Blanks!)
```python
    def to_records(self) -> list[dict[str, CellValue]]:
        return [
            dict(zip(self.headers, row, strict=True)) for row in self.rows
        ]

    # ... to_keyed_dict(key_column) builds {section_name: section_body} ...

    def serialize(self, fmt: str = "json", key_by: str | None = None) -> str:
        target_fmt = fmt.lower().lstrip(".")
        # ... validate target_fmt, handle csv/tsv via io.StringIO() ...
        payload = self.to_keyed_dict(key_by) if key_by is not None else self.to_records()

        if target_fmt == "json":
            return json.___(payload, indent=4, allow_nan=False) + "\n"
        # ... handle yaml with yaml.safe_dump and toml with tomlkit.dumps ...

    def write_new(
        self,
        output_path: str | Path,
        fmt: str | None = None,
        key_by: str | None = None,
    ) -> Path:
        target = Path(output_path)
        resolved_fmt = fmt or target.suffix.lstrip(".") or "json"
        serialized_text = self.___(fmt=resolved_fmt, key_by=key_by)
        target.write_text(serialized_text, encoding="utf-8")
        return target
```

<details>
<summary><strong>💡 Stage 9 Hint (Click if You Want a Nudge)</strong></summary>

- Notice the `"s"` at the end of `json.dumps(...)`! In Python's `json` module, `json.dump` writes to a file stream, whereas `json.dumps` (**dump s**tring) builds and returns a `str` in memory!
- `write_new` calls `self.serialize(...)` *before* calling `target.write_text(...)`.

</details>

<details>
<summary><strong>🔑 Stage 9 Solution Code (Lines 422–503 of bms_solution.py)</strong></summary>

```python
    def to_records(self) -> list[dict[str, CellValue]]:
        """Convert all rows into a list of {header: value} dictionaries."""
        return [
            dict(zip(self.headers, row, strict=True)) for row in self.rows
        ]

    def to_keyed_dict(
        self,
        key_column: str,
    ) -> dict[str, dict[str, CellValue]]:
        """Convert rows into a nested config dict keyed by key_column."""
        key_idx = self._resolve_col(key_column)
        config: dict[str, dict[str, CellValue]] = {}
        for row in self.rows:
            section_name = str(row[key_idx])
            section_body: dict[str, CellValue] = {}
            for idx, header in enumerate(self.headers):
                if idx != key_idx:
                    section_body[header] = row[idx]
            config[section_name] = section_body
        return config

    def serialize(self, fmt: str = "json", key_by: str | None = None) -> str:
        """Serialize the table into a JSON, YAML, TOML, CSV, or TSV string."""
        target_fmt = fmt.lower().lstrip(".")
        if target_fmt == "yml":
            target_fmt = "yaml"
        if target_fmt not in SUPPORTED_FORMATS:
            raise ValueError(
                f"Unsupported format {fmt!r}. Choose from {SUPPORTED_FORMATS}."
            )

        if target_fmt in {"csv", "tsv"}:
            delim = "\t" if target_fmt == "tsv" else ","
            buffer = io.StringIO()
            writer = csv.writer(buffer, delimiter=delim, lineterminator="\n")
            writer.writerow(self.headers)
            for row in self.rows:
                writer.writerow([format_cell_for_csv(cell) for cell in row])
            return buffer.getvalue()

        if key_by is not None:
            payload: Any = self.to_keyed_dict(key_by)
        else:
            payload = self.to_records()

        if target_fmt == "json":
            return json.dumps(payload, indent=4, allow_nan=False) + "\n"

        if target_fmt == "yaml":
            if yaml is None:
                raise RuntimeError("PyYAML missing. Run: pip install pyyaml")
            return yaml.safe_dump(payload, sort_keys=False, allow_unicode=True)

        if tomlkit is None:
            raise RuntimeError("tomlkit missing. Run: pip install tomlkit")
        if isinstance(payload, dict):
            toml_payload = payload
        else:
            toml_payload = {"rows": payload}
        return tomlkit.dumps(toml_payload)

    def write_new(
        self,
        output_path: str | Path,
        fmt: str | None = None,
        key_by: str | None = None,
    ) -> Path:
        """Serialize in memory first, then write UTF-8 text to output_path."""
        target = Path(output_path)
        resolved_fmt = fmt or target.suffix.lstrip(".") or "json"
        serialized_text = self.serialize(fmt=resolved_fmt, key_by=key_by)
        target.write_text(serialized_text, encoding="utf-8")
        return target

    def commit(self) -> Path:
        """Overwrite the original source file with current table state."""
        if self.path is None:
            raise ValueError("Cannot commit a table without a source path.")
        return self.write_new(self.path)
```

</details>

<details>
<summary><strong>🔬 Stage 9 Literal Line-by-Line Walkthrough (Every Single Line: Lines 422–503)</strong></summary>

- **Lines 422–426 (`    def to_records(self) -> list[dict[str, CellValue]]:` ... `return [ dict(zip(self.headers, row, strict=True)) for row in self.rows ]`)**: Pairs `self.headers` with each `row` to build a clean list of Python dictionaries—ideal for importing directly into your other Python apps!
- **Line 427 (blank line)**: Blank line between methods.
- **Lines 428–432 (`    def to_keyed_dict( self, key_column: str, ) -> dict[str, dict[str, CellValue]]:` ...)**: Builds a 2-level nested dictionary keyed by `key_column` (e.g., `"service"`).
- **Line 433 (`        key_idx = self._resolve_col(key_column)`)**: Finds the integer column index of `key_column` (raising `KeyError` if invalid).
- **Line 434 (`        config: dict[str, dict[str, CellValue]] = {}`)**: Starts an empty outer config dictionary.
- **Line 435 (`        for row in self.rows:`)**: Loops over every data row.
- **Line 436 (`            section_name = str(row[key_idx])`)**: Turns the key cell into a string section title (JSON/TOML dictionary keys must always be strings!).
- **Line 437 (`            section_body: dict[str, CellValue] = {}`)**: Starts an empty inner dictionary for this row's remaining fields.
- **Lines 438–440 (`            for idx, header in enumerate(self.headers):` / `if idx != key_idx:` / `section_body[header] = row[idx]`)**: Copies every column *except* `key_idx` into `section_body` (no need to repeat `service = "auth_api"` inside `[auth_api]`!).
- **Line 441 (`            config[section_name] = section_body`)**: Stores the completed section inside `config`.
- **Line 442 (`        return config`)**: Returns the nested config dictionary.
- **Line 443 (blank line)**: Blank line between methods.
- **Line 444 (`    def serialize(self, fmt: str = "json", key_by: str | None = None) -> str:`)**: Pure in-memory serializer returning formatted text for any of the 5 formats.
- **Line 445 (`        """Serialize the table into a JSON, YAML, TOML, CSV, or TSV string."""`)**: Docstring.
- **Line 446 (`        target_fmt = fmt.lower().lstrip(".")`)**: Cleans inputs like `".JSON"` or `"TOML"` into `"json"` / `"toml"`.
- **Lines 447–448 (`        if target_fmt == "yml":` / `target_fmt = "yaml"`)**: Treats `.yml` as an alias for `"yaml"`.
- **Lines 449–452 (`        if target_fmt not in SUPPORTED_FORMATS:` / `raise ValueError(...)`)**: Rejects unknown formats immediately with a list of valid choices.
- **Line 453 (blank line)**: Visual separation.
- **Line 454 (`        if target_fmt in {"csv", "tsv"}:`)**: Handles spreadsheet text export.
- **Line 455 (`            delim = "\t" if target_fmt == "tsv" else ","`)**: Chooses tab or comma.
- **Line 456 (`            buffer = io.StringIO()`)**: Creates a fast in-memory text stream (`buffer`).
- **Line 457 (`            writer = csv.writer(buffer, delimiter=delim, lineterminator="\n")`)**: Attaches `csv.writer` to `buffer`. Setting `lineterminator="\n"` prevents Python on Windows from writing double `\r\r\n` carriage returns!
- **Line 458 (`            writer.writerow(self.headers)`)**: Writes the header row first.
- **Lines 459–460 (`            for row in self.rows:` / `writer.writerow([format_cell_for_csv(cell) for cell in row])`)**: Formats booleans back to `"TRUE"` / `"FALSE"` via our Stage 2 helper and writes each row (automatically quoting any cell that contains commas!).
- **Line 461 (`            return buffer.getvalue()`)**: Pulls the finished CSV/TSV string out of `buffer` and returns it.
- **Line 462 (blank line)**: Visual separation.
- **Lines 463–466 (`        if key_by is not None:` / `payload: Any = self.to_keyed_dict(key_by)` / `else:` / `payload = self.to_records()`)**: Builds the structured Python object (`dict` or `list[dict]`) shared by JSON, YAML, and TOML.
- **Line 467 (blank line)**: Visual separation.
- **Lines 468–469 (`        if target_fmt == "json":` / `return json.dumps(payload, indent=4, allow_nan=False) + "\n"`)**: Serializes pretty 4-space indented JSON, forbids illegal `NaN`/`Infinity`, and appends a standard trailing newline `"\n"`.
- **Line 470 (blank line)**: Visual separation.
- **Lines 471–474 (`        if target_fmt == "yaml":` ... `return yaml.safe_dump(payload, sort_keys=False, allow_unicode=True)`)**: Checks that `PyYAML` is installed, then dumps clean YAML. `sort_keys=False` preserves your exact spreadsheet column order instead of scrambling keys alphabetically! `allow_unicode=True` keeps symbols readable instead of `\uXXXX` escapes.
- **Line 475 (blank line)**: Visual separation.
- **Lines 476–477 (`        if tomlkit is None:` / `raise RuntimeError("tomlkit missing. Run: pip install tomlkit")`)**: Since we already checked `csv`, `tsv`, `json`, and `yaml` against `SUPPORTED_FORMATS`, the remaining format is guaranteed to be `"toml"`. Verifies `tomlkit` is available.
- **Lines 478–481 (`        if isinstance(payload, dict):` / `toml_payload = payload` / `else:` / `toml_payload = {"rows": payload}`)**: Satisfies TOML's specification rule requiring a top-level dictionary (`[section]` when keyed, or `[[rows]]` when unkeyed!).
- **Line 482 (`        return tomlkit.dumps(toml_payload)`)**: Produces clean, human-friendly TOML text.
- **Line 483 (blank line)**: Blank line between methods.
- **Lines 484–490 (`    def write_new( self, output_path: str | Path, fmt: str | None = None, key_by: str | None = None, ) -> Path:` ...)**: Implements `file.writeNew(filename)`!
- **Line 491 (`        target = Path(output_path)`)**: Wraps `output_path` as a `Path` object.
- **Line 492 (`        resolved_fmt = fmt or target.suffix.lstrip(".") or "json"`)**: Uses explicit `fmt` if given; otherwise infers the format from `target`'s file extension (e.g., `"config.toml"` → `"toml"`), defaulting to `"json"`.
- **Line 493 (`        serialized_text = self.serialize(fmt=resolved_fmt, key_by=key_by)`)**: **Critical safety step**: runs `serialize()` completely in RAM *before* opening or touching `target` on disk!
- **Line 494 (`        target.write_text(serialized_text, encoding="utf-8")`)**: Opens, writes UTF-8 text, and closes `target` cleanly in one call.
- **Line 495 (`        return target`)**: Returns the `Path` written so callers can report or inspect it.
- **Line 496 (blank line)**: Blank line between methods.
- **Lines 497–501 (`    def commit(self) -> Path:` ... `return self.write_new(self.path)`)**: Implements `file.commit()`! Verifies `self.path` exists (an in-memory joined table has `self.path is None` until given a filename via `write_new`), then saves right back to `self.path`.
- **Lines 502–503 (two blank lines)**: End of `class TabularFile`! Two PEP-8 blank lines separate the class from top-level CLI functions below.

</details>

#### Stage 9 Self-Check
<details>
<summary><strong>❓ Why did we pass `sort_keys=False` to `yaml.safe_dump(...)` on Line 474? (Click to check)</strong></summary>

By default, PyYAML sets `sort_keys=True`, which alphabetizes every dictionary's keys (`enabled`, `host`, `notes`, `port`, `service`, `timeout_sec`)—putting `service` near the bottom instead of first! Setting `sort_keys=False` preserves the exact column order you designed in your spreadsheet.

</details>

---

### Stage 10 (Lines 504–574): Structured JSON Exit Reports & CLI Flag Parser — `emit_json_status` & `build_parser`

#### Subgoal & Mental Model
Look at the insightful code-review comment your teacher `jm` left on Line 66 of your `BMS.py`:
> `# --> jm, in the future you will probably want to have more robust processing of commandline flags and error handling. sys.exit is pretty rude. When you exit, probably the very nicest thing you can do is emit what happened, with exit codes, in json on stdout`

Why do experienced systems programmers love tools that print **JSON status reports on `stdout`** and use **standard integer exit codes** (`0` = success, `1` = runtime/data error, `2` = command usage error)?
Because other scripts, CI pipelines, and automation tools can run your CLI and instantly parse its output with `json.loads()` without fragile text scraping!

In Stage 10 we build two clean helper functions:
1. **`emit_json_status(ok, exit_code, message, **details)`**: Prints a tidy JSON summary to `stdout` and returns `exit_code`.
2. **`build_parser()`**: Uses Python's `argparse` to define professional CLI flags (`-f/--format`, `-o/--output`, `--checked-only`, `--check-column`, `--key-by`, `--join-values`, `--join-file`, `--join-on`, `--validate-only`) plus an automatic `-h/--help` manual!

#### Plain-English Pseudocode
```text
FUNCTION emit_json_status(ok, exit_code, message, **details):
    1. Build a dictionary with `"ok"`, `"exit_code"`, `"message"`, plus any extra keyword `details`.
    2. Print `json.dumps(report, indent=2)` to stdout.
    3. Return `exit_code` (an integer!).

FUNCTION build_parser():
    1. Create an `argparse.ArgumentParser` with program name `"bms"` and a clear description.
    2. Register positional argument `"input_file"`.
    3. Register optional flags: `-f/--format` (json, yaml, toml, csv, tsv, or all), `-o/--output`,
       `--checked-only`, `--check-column`, `--key-by`, `--join-values`, `--join-file`, `--join-on`, `--validate-only`.
    4. Return the configured `parser`.
```

#### Implementation Sketch (Try Filling in the `___` Blanks!)
```python
def emit_json_status(
    ok: bool,
    exit_code: int,
    message: str,
    **details: Any,
) -> int:
    report: dict[str, Any] = {
        "ok": ok,
        "exit_code": exit_code,
        "message": message,
        **___,
    }
    print(json.dumps(report, indent=2))
    return ___


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.___(
        prog="bms",
        description="Convert CSV/TSV data with checkmarks into JSON, YAML, or TOML.",
    )
    parser.add_argument("input_file", help="Path to input file.")
    # ... add -f/--format, -o/--output, --checked-only, etc. ...
    return parser
```

<details>
<summary><strong>💡 Stage 10 Hint (Click if You Want a Nudge)</strong></summary>

- `**details` collects any extra keyword arguments (like `rows=5` or `errors=[...]`) into a dictionary, and `**details` inside `{ ..., **details }` unpacks them straight into `report`!
- `emit_json_status` returns `exit_code` rather than calling `sys.exit()` itself—that makes `main()` super easy to call and test from Python without killing your test runner!

</details>

<details>
<summary><strong>🔑 Stage 10 Solution Code (Lines 504–574 of bms_solution.py)</strong></summary>

```python
def emit_json_status(
    ok: bool,
    exit_code: int,
    message: str,
    **details: Any,
) -> int:
    """Print a structured JSON report to stdout and return exit_code."""
    report: dict[str, Any] = {
        "ok": ok,
        "exit_code": exit_code,
        "message": message,
        **details,
    }
    print(json.dumps(report, indent=2))
    return exit_code


def build_parser() -> argparse.ArgumentParser:
    """Configure command-line arguments for the BMS converter CLI."""
    parser = argparse.ArgumentParser(
        prog="bms",
        description=(
            "Convert CSV/TSV data with checkmarks into JSON, YAML, or TOML."
        ),
    )
    parser.add_argument(
        "input_file",
        help="Path to input file (.csv, .tsv, .json, .yaml, .toml).",
    )
    parser.add_argument(
        "-f",
        "--format",
        default="json",
        choices=[*SUPPORTED_FORMATS, "all"],
        help="Output format (default: json, or 'all' for json+yaml+toml).",
    )
    parser.add_argument("-o", "--output", help="Custom output file path.")
    parser.add_argument(
        "--checked-only",
        action="store_true",
        help="Keep only rows that contain a True boolean checkmark.",
    )
    parser.add_argument(
        "--check-column",
        help="Specific checkbox column name (default: inspect any column).",
    )
    parser.add_argument(
        "--key-by",
        help="Turn output into a config dict keyed by this column name.",
    )
    parser.add_argument(
        "--join-values",
        metavar="COLUMN",
        help="Include a joined string of checked values from COLUMN.",
    )
    parser.add_argument(
        "--join-file",
        help="Optional second tabular file to inner-JOIN with input_file.",
    )
    parser.add_argument(
        "--join-on",
        help="Shared column header required when --join-file is used.",
    )
    parser.add_argument(
        "--validate-only",
        action="store_true",
        help="Check whether input_file is valid without writing files.",
    )
    return parser
```

</details>

<details>
<summary><strong>🔬 Stage 10 Literal Line-by-Line Walkthrough (Every Single Line: Lines 504–574)</strong></summary>

- **Lines 504–509 (`def emit_json_status( ok: bool, exit_code: int, message: str, **details: Any, ) -> int:`)**:
  - `ok`, `exit_code`, and `message` are required core fields present on *every* CLI response.
  - `**details: Any` (**keyword varargs**) gathers any additional named arguments (such as `outputs=[...]` or `errors=[...]`) into a dictionary named `details`.
- **Line 510 (`    """Print a structured JSON report to stdout and return exit_code."""`)**: Docstring.
- **Lines 511–516 (`    report: dict[str, Any] = { "ok": ok, "exit_code": exit_code, "message": message, **details, }`)**: Assembles one combined dictionary with core fields first, followed by unpacked `**details`.
- **Line 517 (`    print(json.dumps(report, indent=2))`)**: Prints formatted JSON to `stdout`.
- **Line 518 (`    return exit_code`)**: Hands back the integer exit code (`0`, `1`, or `2`) so `main()` can return it cleanly.
- **Lines 519–520 (two blank lines)**: PEP-8 two-blank-line separator between top-level functions.
- **Line 521 (`def build_parser() -> argparse.ArgumentParser:`)**: Factory function creating our CLI flag parser.
- **Line 522 (`    """Configure command-line arguments for the BMS converter CLI."""`)**: Docstring.
- **Lines 523–528 (`    parser = argparse.ArgumentParser( prog="bms", description=(...), )`)**: Creates the parser object; `description` appears at the top whenever someone runs `python bms_solution.py --help`.
- **Lines 529–532 (`    parser.add_argument( "input_file", help=..., )`)**: Because `"input_file"` does *not* start with a dash `-`, `argparse` treats it as a required **positional argument** (`args.input_file`).
- **Lines 533–539 (`    parser.add_argument( "-f", "--format", default="json", choices=[*SUPPORTED_FORMATS, "all"], help=..., )`)**:
  - Supports both short `-f` and long `--format`.
  - `default="json"` fulfills your README note (*"ill start with the easy one which is probably json"*).
  - `choices=[*SUPPORTED_FORMATS, "all"]` unpacks our tuple with `*` and adds `"all"`, automatically rejecting typos like `-f banana`!
- **Line 540 (`    parser.add_argument("-o", "--output", help="Custom output file path.")`)**: Optional custom destination path (`args.output`, defaults to `None` when omitted).
- **Lines 541–545 (`    parser.add_argument( "--checked-only", action="store_true", help=..., )`)**: `action="store_true"` makes this a boolean switch: `args.checked_only` is `True` when `--checked-only` is passed, and `False` otherwise! Notice `argparse` automatically converts hyphens `--checked-only` into underscores `args.checked_only`.
- **Lines 546–549 (`    parser.add_argument( "--check-column", help=..., )`)**: Optional column name (like `--check-column enabled`) if your sheet has multiple boolean columns and you only want to inspect one.
- **Lines 550–553 (`    parser.add_argument( "--key-by", help=..., )`)**: Optional column name (like `--key-by service`) to export keyed config sections (`[auth_api]`) instead of a list of rows.
- **Lines 554–558 (`    parser.add_argument( "--join-values", metavar="COLUMN", help=..., )`)**: `metavar="COLUMN"` makes `--help` read `--join-values COLUMN` cleanly; triggers `join_checked_values(COLUMN)`.
- **Lines 559–566 (`    parser.add_argument( "--join-file", ... )` & `parser.add_argument( "--join-on", ... )`)**: Optional flags to inner-JOIN a second CSV/TSV/JSON/YAML/TOML file on a shared column!
- **Lines 567–571 (`    parser.add_argument( "--validate-only", action="store_true", help=..., )`)**: Boolean flag to run `table.is_valid()` and exit without writing any output files.
- **Line 572 (`    return parser`)**: Returns the ready-to-use `ArgumentParser`.
- **Lines 573–574 (two blank lines)**: PEP-8 two-blank-line separator before `main()`.

</details>

#### Stage 10 Self-Check
<details>
<summary><strong>❓ What does `*SUPPORTED_FORMATS` do inside `choices=[*SUPPORTED_FORMATS, "all"]` on Line 537? (Click to check)</strong></summary>

The asterisk `*` inside a list literal is **sequence unpacking**: it pours every element of `SUPPORTED_FORMATS` into the new list, producing `["json", "yaml", "toml", "csv", "tsv", "all"]` without duplicating the format names in two places!

</details>

---

### Stage 11 (Lines 575–680): The `main()` Orchestrator & The `if __name__ == "__main__":` Import Guard

#### Subgoal & Mental Model
We have reached the final stage! `main()` connects every piece you built in Stages 1–10 like a conductor leading an orchestra, and the final two lines (`if __name__ == "__main__": sys.exit(main())`) solve one of Python's most important concepts:

> [!IMPORTANT]
> **How `if __name__ == "__main__":` Lets BMS Be BOTH a CLI Tool AND an Importable Library:**
> Every time Python loads a `.py` file, it sets a secret built-in variable called `__name__`:
> - When you run **`python bms_solution.py sample_config.csv`** directly in PowerShell, Python sets `__name__ = "__main__"`, so Line 679 is **True** and `sys.exit(main())` runs your CLI!
> - When another project runs **`import bms_solution`**, Python sets `__name__ = "bms_solution"`, so Line 679 is **False**! Your other project gets `TabularFile`, `TableRow`, and `parse_cell` cleanly without running the CLI or calling `sys.exit()`!

Also look at Line 652: `out_path = base_path.with_suffix(f".{fmt}")`. Unlike Draft 1's `input_path.replace(".csv", ".json")`, `Path.with_suffix(".toml")` safely swaps *only* the final file extension—whether the input was `.CSV`, `.tsv`, `.yaml`, or inside a folder named `my.csv.files/`!

#### Plain-English Pseudocode
```text
FUNCTION main(argv=None):
    1. Read `raw_args` from `sys.argv[1:]` if `argv` is None. If empty, emit JSON usage message (exit_code=2).
    2. Parse flags with `build_parser().parse_args(raw_args)`.
    3. Load `table = TabularFile(args.input_file)`. If not `table.is_valid()`, emit JSON error report with `table.errors` (exit_code=1).
    4. If `args.validate_only` is True, emit JSON valid report with row & column counts (exit_code=0).
    5. Inside a protective `try / except` block:
       - If `args.join_file` was given: require `args.join_on`, load & validate second file, and `join_with(...)`.
       - Else if `args.checked_only`: filter `table = table.filter_checked(args.check_column)`.
       - If `args.join_values`: compute `joined_summary = table.join_checked_values(...)`.
       - Choose `target_formats`: `["json", "yaml", "toml"]` when `-f all`, else `[args.format]`.
       - Loop over `target_formats`, compute `out_path` via `.with_suffix()`, call `table.write_new(...)`, and record each written file path.
    6. Emit final JSON success report (`ok=True`, `exit_code=0`, `outputs`, `rows_exported`, optional `joined_checked_values`).

IF `__name__ == "__main__"`:
    Call `sys.exit(main())`.
```

#### Implementation Sketch (Try Filling in the `___` Blanks!)
```python
def main(argv: list[str] | None = None) -> int:
    raw_args = sys.argv[1:] if argv is None else argv
    if not raw_args:
        return emit_json_status(
            ok=False,
            exit_code=2,
            message="Usage: python bms_solution.py <input_file> [options]",
        )

    parser = build_parser()
    args = parser.parse_args(raw_args)

    table = TabularFile(args.input_file)
    if not table.___():
        return emit_json_status(
            ok=False,
            exit_code=1,
            message="Input file failed validation.",
            input=str(args.input_file),
            errors=table.errors,
        )
    # ... handle --validate-only, --join-file / --checked-only, --join-values, and write_new ...


if __name__ == "___":
    sys.exit(main())
```

<details>
<summary><strong>💡 Stage 11 Hint (Click if You Want a Nudge)</strong></summary>

- Check `if not table.is_valid():` immediately after constructing `TabularFile(args.input_file)`.
- The special string Python assigns to `__name__` when a script is executed directly is `"__main__"` (two underscores on each side!).

</details>

<details>
<summary><strong>🔑 Stage 11 Solution Code (Lines 575–680 of bms_solution.py)</strong></summary>

```python
def main(argv: list[str] | None = None) -> int:
    """Run the BMS CLI workflow and return a standard process exit code."""
    raw_args = sys.argv[1:] if argv is None else argv
    if not raw_args:
        return emit_json_status(
            ok=False,
            exit_code=2,
            message="Usage: python bms_solution.py <input_file> [options]",
        )

    parser = build_parser()
    args = parser.parse_args(raw_args)

    table = TabularFile(args.input_file)
    if not table.is_valid():
        return emit_json_status(
            ok=False,
            exit_code=1,
            message="Input file failed validation.",
            input=str(args.input_file),
            errors=table.errors,
        )

    if args.validate_only:
        return emit_json_status(
            ok=True,
            exit_code=0,
            message="Input file is valid.",
            input=str(args.input_file),
            rows=table.row_count(),
            columns=table.column_count(),
        )

    try:
        if args.join_file:
            if not args.join_on:
                return emit_json_status(
                    ok=False,
                    exit_code=2,
                    message="--join-on <column> is required with --join-file.",
                )
            second_table = TabularFile(args.join_file)
            if not second_table.is_valid():
                return emit_json_status(
                    ok=False,
                    exit_code=1,
                    message="Joined file failed validation.",
                    join_file=str(args.join_file),
                    errors=second_table.errors,
                )
            table = table.join_with(
                second_table,
                on_column=args.join_on,
                only_checked=args.checked_only,
                check_column=args.check_column,
            )
        elif args.checked_only:
            table = table.filter_checked(args.check_column)

        joined_summary: str | None = None
        if args.join_values:
            joined_summary = table.join_checked_values(
                args.join_values,
                check_column=args.check_column,
            )

        base_path = Path(args.output) if args.output else Path(args.input_file)
        if args.format == "all":
            target_formats = ["json", "yaml", "toml"]
        else:
            target_formats = [args.format]

        written_files: list[str] = []
        for fmt in target_formats:
            if args.output and args.format != "all":
                out_path = Path(args.output)
            else:
                out_path = base_path.with_suffix(f".{fmt}")
            table.write_new(out_path, fmt=fmt, key_by=args.key_by)
            written_files.append(str(out_path))
    except (KeyError, IndexError, ValueError, RuntimeError, OSError) as exc:
        return emit_json_status(
            ok=False,
            exit_code=1,
            message=str(exc),
            input=str(args.input_file),
        )

    extra: dict[str, Any] = {
        "input": str(args.input_file),
        "outputs": written_files,
        "rows_exported": table.row_count(),
    }
    if joined_summary is not None:
        extra["joined_checked_values"] = joined_summary

    return emit_json_status(
        ok=True,
        exit_code=0,
        message="Conversion completed successfully.",
        **extra,
    )


if __name__ == "__main__":
    sys.exit(main())
```

</details>

<details>
<summary><strong>🔬 Stage 11 Literal Line-by-Line Walkthrough (Every Single Line: Lines 575–680)</strong></summary>

- **Line 575 (`def main(argv: list[str] | None = None) -> int:`)**: Accepts an optional `argv` list! When run from the terminal, `argv` is `None` (so it reads `sys.argv[1:]`). In automated tests, you can call `main(["sample_config.csv", "-f", "toml"])` directly in Python!
- **Line 576 (`    """Run the BMS CLI workflow and return a standard process exit code."""`)**: Docstring.
- **Line 577 (`    raw_args = sys.argv[1:] if argv is None else argv`)**: Grabs CLI arguments excluding `sys.argv[0]` (notice this combines your Draft 1 slicing cleanly, just as `jm` suggested!).
- **Lines 578–583 (`    if not raw_args:` / `return emit_json_status(ok=False, exit_code=2, message="Usage: ...")`)**: When run with zero arguments, emits a structured JSON usage error and returns exit code `2` (standard UNIX/Windows convention for CLI usage errors) instead of a rude raw `sys.exit("...")`!
- **Line 584 (blank line)**: Visual separation.
- **Lines 585–586 (`    parser = build_parser()` / `args = parser.parse_args(raw_args)`)**: Builds the flag parser and parses `raw_args` into the `args` namespace object.
- **Line 587 (blank line)**: Visual separation.
- **Line 588 (`    table = TabularFile(args.input_file)`)**: Loads `args.input_file` safely into memory without crashing even if the file is missing or malformed.
- **Lines 589–596 (`    if not table.is_valid():` / `return emit_json_status(ok=False, exit_code=1, ..., errors=table.errors)`)**: Checks validity and, on failure, prints all collected line-numbered `table.errors` inside a clean JSON report (`exit_code=1`).
- **Line 597 (blank line)**: Visual separation.
- **Lines 598–606 (`    if args.validate_only:` / `return emit_json_status(ok=True, exit_code=0, ..., rows=..., columns=...)`)**: If `--validate-only` was requested, reports success along with row and column counts and exits immediately without writing files.
- **Line 607 (blank line)**: Visual separation.
- **Line 608 (`    try:`)**: Protects all transformation and file-writing operations so bad column names (`KeyError`), missing external libraries (`RuntimeError`), or locked files (`OSError`) produce clean JSON error output instead of raw Python tracebacks.
- **Lines 609–615 (`        if args.join_file:` / `if not args.join_on:` / `return emit_json_status(ok=False, exit_code=2, ...)` )**: Ensures `--join-on` was supplied whenever `--join-file` is requested.
- **Lines 616–624 (`            second_table = TabularFile(args.join_file)` / `if not second_table.is_valid():` ...)**: Loads and validates the second table before attempting to join.
- **Lines 625–630 (`            table = table.join_with( second_table, on_column=args.join_on, only_checked=args.checked_only, check_column=args.check_column, )`)**: Performs the inner-JOIN (respecting `--checked-only` and `--check-column` across both tables!).
- **Lines 631–632 (`        elif args.checked_only:` / `table = table.filter_checked(args.check_column)`)**: When not joining two files, filters `table` down to checked (`True`) rows if `--checked-only` was passed.
- **Line 633 (blank line)**: Visual separation.
- **Lines 634–639 (`        joined_summary: str | None = None` / `if args.join_values:` / `joined_summary = table.join_checked_values(...)`)**: Computes the Google-Sheets-style joined string of checked values when `--join-values COLUMN` is passed.
- **Line 640 (blank line)**: Visual separation.
- **Line 641 (`        base_path = Path(args.output) if args.output else Path(args.input_file)`)**: Picks the base filename stem for output file(s).
- **Lines 642–645 (`        if args.format == "all":` / `target_formats = ["json", "yaml", "toml"]` / `else:` / `target_formats = [args.format]`)**: Expands `-f all` into all three config formats (`json`, `yaml`, `toml`)!
- **Line 646 (blank line)**: Visual separation.
- **Line 647 (`        written_files: list[str] = []`)**: Tracks every output file path created.
- **Line 648 (`        for fmt in target_formats:`)**: Loops over each requested format.
- **Lines 649–652 (`            if args.output and args.format != "all":` / `out_path = Path(args.output)` / `else:` / `out_path = base_path.with_suffix(f".{fmt}")`)**: Respects an exact custom `-o my_custom_name.cfg` for single-format runs, or uses `.with_suffix(f".{fmt}")` to derive `.json` / `.yaml` / `.toml` cleanly!
- **Line 653 (`            table.write_new(out_path, fmt=fmt, key_by=args.key_by)`)**: Safely serializes in memory and writes each output file.
- **Line 654 (`            written_files.append(str(out_path))`)**: Records the written path string for our JSON report.
- **Lines 655–661 (`    except (KeyError, IndexError, ValueError, RuntimeError, OSError) as exc:` / `return emit_json_status(ok=False, exit_code=1, message=str(exc), ...)` )**: Converts any expected operational exception into a clean JSON report with `exit_code=1`.
- **Line 662 (blank line)**: Visual separation.
- **Lines 663–667 (`    extra: dict[str, Any] = { "input": ..., "outputs": written_files, "rows_exported": table.row_count(), }`)**: Prepares the summary metadata dictionary.
- **Lines 668–669 (`    if joined_summary is not None:` / `extra["joined_checked_values"] = joined_summary`)**: Includes `"joined_checked_values"` in the JSON stdout report whenever `--join-values` was used.
- **Line 670 (blank line)**: Visual separation.
- **Lines 671–676 (`    return emit_json_status( ok=True, exit_code=0, message="Conversion completed successfully.", **extra, )`)**: Emits the final JSON report and returns `0` (success!).
- **Lines 677–678 (two blank lines)**: PEP-8 two-blank-line separator before the top-level import guard.
- **Line 679 (`if __name__ == "__main__":`)**: True **only** when this file is executed directly as a script (not when imported by your other Python projects!).
- **Line 680 (`    sys.exit(main())`)**: Runs `main()` and hands its integer return value (`0`, `1`, or `2`) to the operating system as the process exit code!

</details>

#### Stage 11 Self-Check
<details>
<summary><strong>❓ Why did we make `main(argv=None)` accept an optional `argv` list instead of hardcoding `sys.argv[1:]` everywhere? (Click to check)</strong></summary>

Because now you can write automated unit tests right in Python (`assert main(["sample_config.csv", "--validate-only"]) == 0`) without spawning slow external shell processes! Remember your constraint: *"program should not call out to the shell."*

</details>

---

## 5. Using BMS in Your Other Projects + PRIMM Practice Challenges

### 5.1 Importing BMS Directly into Another Python Project

Because of Stage 11's `if __name__ == "__main__":` guard, any other project you build can ingest spreadsheet configs in 4 lines of Python:

```python
from bms_solution import TabularFile

# Load an Excel/Google Sheets CSV export and keep only checked (TRUE) services:
table = TabularFile("sample_config.csv")
if table.is_valid():
    active_configs = table.filter_checked("enabled").to_keyed_dict("service")
    print(active_configs["auth_api"]["port"])  # Prints: 8001 (real int!)
```

### 5.2 CLI Quick Reference

```powershell
# Convert all rows of a CSV to JSON (default):
python bms_solution.py sample_config.csv

# Export ONLY checked rows into TOML, YAML, and JSON config sections keyed by 'service':
python bms_solution.py sample_config.csv -f all --checked-only --key-by service

# Also print a Google-Sheets-style JOIN string of all checked service names:
python bms_solution.py sample_config.csv -f toml --checked-only --key-by service --join-values service

# Convert a TOML or YAML file BACK into a CSV or TSV spreadsheet:
python bms_solution.py sample_config.toml -f csv -o roundtrip.csv
```

### 5.3 Three PRIMM "Modify & Make" Challenges (Level Up Your Skills!)

Once you finish building your code in [bms_template.py](./bms_template.py) or [BMS.py](./BMS.py), try these three small extensions on your own to cement everything you learned:
1. **Challenge 1 (Modify — Easy)**: Add `"on"` to `TRUE_TOKENS` and `"off"` to `FALSE_TOKENS` in Stage 1, then test `parse_cell("ON")` in Python!
2. **Challenge 2 (Modify — Medium)**: Add a `--separator` CLI flag to `build_parser()` (defaulting to `", "`) and pass `separator=args.separator` into `table.join_checked_values(...)` in `main()` so you can join checked names with `" | "` or `";"`.
3. **Challenge 3 (Make — Stretch Goal)**: Add a `delete_row(self, row_index: int) -> TableRow` method to `TabularFile` using Python's `self.rows.pop(row_index)` and return the deleted row wrapped in `TableRow`!

---

## 6. Archive: Original Raw Lesson Notes & Initial Spec

<details>
<summary><strong>📂 Click to View Original Unedited README Notes (Preserved for Reference)</strong></summary>

```markdown
# Better_Metal_Snake

War has been declared... we are forced to code!

Spec: essentially an operation that takes csv, uses a 'JOIN' function on anything with a check mark (which is represented as a 'true' boolean value in csv i believe) and 
then make it parse to like TOML, YAML, or JSON format (or maybe all 3 but ill start with the easy one which is probably json) 
and that way I can make stuff that can allow my other projects to ingest parsed excel data (such as configs and such).

## csv / tsv parser project
date 15 dec 2026
python
goals
robust parsing of input character-delimited files ('\t', ',') into data structures in a package which can be imported by other tools.

file validation should be possible without blowing up the parser, e.g., file.isValid()

### all of this is pseudocode
object methods for rows in the file

file.index(10)
file.last()
row = file.index(10)
row.column(10)
row.column.last()
search method for file

file.rowSearch(pattern)
file.cellSearch(pattern)
modifying a file

file.updateCell(row, column)
file.addRowAfter(row)
file.addColumn(column) # this is much trickier than you think!
writing a file

file.writeNew(filename)
file.commit()

## constraints
program should use external libraries.

program should handle exceptions.

program should not call out to the shell.

program should follow PEP-8.

import csv
import sys

if not sys.argv[1:]:
    sys.exit("Usage: script.py <filename>")

with open(sys.argv[1], mode="r", encoding="utf-8", newline="") as f:
    rows = list(csv.reader(f, delimiter=","))
```

</details>
