# VBA-to-Python Qt Migration Guide

## Prerequisites

Run the parser to generate the 8 child documents:

```
python manifest_parser.py manifest.json migration
```

Verify `migration/` contains all 8 files before proceeding.


## Evaluation: Existing .py files

**Recommendation: Mine, don't build on.**

Your existing `qt-frontend.py` and `vba-backend.py` were created before you had
the call graph, cross-cutting concern analysis, or translation order. They were
built from a single module's context, so they likely:

- Miss the cross-cutting pattern (logging/version history calls baked inline
  instead of factored into a decorator)
- Have a flat architecture that won't scale to the full module set
- Contain some correctly translated logic worth preserving

**Action:** Rename them to `_reference/qt-frontend-v0.py` and
`_reference/vba-backend-v0.py`. Use them as style reference during Copilot
sessions (upload as one of the 3 files when the module being translated overlaps
with what they already cover). Do not extend them directly.


## Phase 0: Review and Plan

**Goal:** Understand the architecture revealed by the 8 files before writing code.

### Human steps

1. Open `migration/hub_analysis.json` — identify the top 5 most-called modules.
   These are load-bearing walls; they need careful translation.
2. Open `migration/cross_cutting_concerns.json` — confirm which modules are
   cross-cutting (likely `c_Version_history` and possibly 1-2 others). Note
   their suggested Python patterns.
3. Open `migration/translation_order.json` — review the tiers. Tier 0 modules
   are your starting point. Count how many modules per tier to estimate the
   total number of Copilot sessions needed.
4. Open `migration/data_model.json` — review worksheets and named ranges. Flag
   any that serve as configuration stores vs. data stores vs. UI-only sheets.
5. Skim `migration/ui_event_map.json` — notice how many handlers map to each
   business logic function. Handlers that share the same business logic target
   can share a single Python method.

### No Copilot session needed. This is reading and note-taking.


## Phase 1: Project Scaffolding

**Goal:** Set up the Python project structure locally. No LLM needed.

### Human steps

Create this directory structure:

```
project/
  app.py              # Qt application entry point
  cross_cutting/
    __init__.py
    logger.py          # replaces c_Version_history pattern
  data/
    __init__.py
    workbook.py        # openpyxl bridge to Excel data
  logic/
    __init__.py        # one .py per Tier 0-N business logic module
  ui/
    __init__.py
    main_window.py     # Qt main window
    handlers.py        # UI event handler wiring
  migration/           # the 8 generated JSON files (reference)
  _reference/          # your old qt-frontend-v0.py, vba-backend-v0.py
  name_map.json        # copy from migration/, edit as you go
```

Create `app.py` with a minimal Qt application shell:

```python
import sys
from PyQt5.QtWidgets import QApplication
from ui.main_window import MainWindow

def main():
    app = QApplication(sys.argv)
    window = MainWindow()
    window.show()
    sys.exit(app.exec_())

if __name__ == "__main__":
    main()
```

### No Copilot session needed. This is file creation.


## Phase 2: Cross-Cutting Concerns

**Goal:** Translate the modules identified in `cross_cutting_concerns.json` into
Python utilities that every subsequent module can import.

### Why first

Every event handler calls these modules. If you translate them first, every
future Copilot session can import them instead of re-translating the same
pattern. One session now saves a line in every session later.

### Copilot session

**Upload 3 files:**
1. `cross_cutting_concerns.json` — shows which modules and why
2. The VBA source file for the cross-cutting module (e.g. `c_Version_history.cls`)
3. An empty `logger.py` (or your `_reference/vba-backend-v0.py` if it contains
   relevant translated code)

**Prompt:**

---

The uploaded `cross_cutting_concerns.json` shows that the VBA module in
file 2 is called by [N]% of all event handlers for logging/history purposes.
Translate it to Python as `logger.py`. Design it as a decorator
`@log_action(action_name)` that other modules can import. Use a list to
store history entries (we will later connect this to a Qt table widget).
Do not use Excel/openpyxl — this must be pure Python. Keep the same
function behavior but use Pythonic naming.

---

### Human steps after

- Test that `from cross_cutting.logger import log_action` works
- Repeat for each cross-cutting module (likely 1-3 sessions total)


## Phase 3: Data Model Layer

**Goal:** Replace Excel worksheets-as-database with Python data structures.

### Copilot session

**Upload 3 files:**
1. `data_model.json` — all worksheets and named ranges
2. The actual `.xlsx` workbook (if under upload size limit) OR a screenshot/
   description of the key data sheets
3. Empty `workbook.py`

**Prompt:**

---

The uploaded `data_model.json` lists all worksheets and named ranges from
an Excel VBA application. I am migrating this to Python Qt. Create
`workbook.py` with:
1. A `DataModel` class with one attribute per worksheet that holds data
   (use pandas DataFrames for tabular data, dicts for config sheets).
2. A `load_from_excel(path)` classmethod that uses openpyxl to read the
   workbook and populate the DataFrames.
3. A `save_to_excel(path)` method to write back.
4. Document each attribute with the original worksheet name and purpose
   (infer from named ranges where possible).

---

### Human steps after

- Review which worksheets are data vs. UI-only. Remove UI-only sheets from
  the DataModel (they become Qt widgets instead).
- Test `load_from_excel` against your actual workbook.


## Phase 4: Business Logic — Tier 0 (Leaf Modules)

**Goal:** Translate modules that depend on nothing else. These are standalone
utilities: helper functions, calculation routines, formatters.

### Human steps before

1. Open `migration/translation_order.json`. List all Tier 0 modules.
2. Open `migration/module_signatures.json`. For each Tier 0 module, note how
   many public procedures it has. Group small modules (< 5 procedures) to
   translate 2-3 per Copilot session.

### Copilot session (repeat per module or small group)

**Upload 3 files:**
1. `module_signatures.json` (or a trimmed version containing only the modules
   in the current tier — keeps token count low)
2. The VBA source file (`.bas` or `.cls`) for the module to translate
3. Empty target `.py` file (or `_reference/vba-backend-v0.py` if it contains
   relevant code for this module)

**Prompt:**

---

Translate the uploaded VBA module to Python. This is a Tier 0 (leaf) module
with no dependencies on other VBA modules. File 1 shows its public interface.
Rules:
- Convert Subs to methods, Functions to methods with return values.
- Replace `MsgBox` with return values or exceptions.
- Replace `Range`/`Cells` references with parameters (the data layer
  will pass data in — do not import openpyxl here).
- Replace `ActiveSheet`/`ThisWorkbook` references with parameters.
- Use snake_case naming. Add a comment with the original VBA name on
  each method for traceability.
- Type-hint all parameters and return values.

---

### Human steps after

- For each translated module, update `name_map.json` with meaningful names
  you discovered during review.
- Verify that the module imports nothing from other untranslated modules.
- Repeat for all Tier 0 modules.


## Phase 5: Business Logic — Tier 1+ (Dependent Modules)

**Goal:** Translate modules that depend on already-translated Tier 0 modules.
Work upward through tiers.

### Copilot session (repeat per module)

**Upload 3 files:**
1. The translated Python dependency from the previous tier (pick the most
   relevant one if the module depends on multiple — prioritize the one with
   the most calls from this module per `call_graph.json`)
2. The VBA source file for the module to translate
3. Empty target `.py` file

**Prompt:**

---

Translate the uploaded VBA module to Python. File 1 is an already-translated
dependency that this module calls — import from it directly. The VBA source
references these procedures from file 1: [list the specific procedure names
from call_graph.json for this module->dependency pair]. Translate all
remaining logic following the same conventions as file 1. Replace
Range/Cells/ActiveSheet references with parameters. Use snake_case. Add
original VBA name as comment on each method.

---

### When a module depends on multiple translated files

You can only upload 3 files. If the module depends on 3+ already-translated
modules, create a slim `_signatures.py` file that contains only the import
statements and function signatures (no bodies) of all dependencies. Upload
that as file 1 instead.

### Human steps after

- Verify imports resolve correctly.
- Update `name_map.json`.
- Repeat, advancing through tiers. Each tier unlocks the next.


## Phase 6: UI Layer

**Goal:** Build the Qt frontend using `ui_event_map.json` as the wiring diagram.

### Human steps before

1. Review `migration/ui_event_map.json`. Group handlers by source module
   (each source module is typically one Excel sheet with controls).
2. Decide on Qt layout: one main window with tabs (one tab per sheet), or
   a multi-window approach. Tabs are simpler for migration.

### Copilot session — widget generation (repeat per sheet/tab)

**Upload 3 files:**
1. `ui_event_map.json` (or trimmed to only the handlers for this sheet)
2. `module_signatures.json` (or trimmed to the business logic modules that
   this sheet's handlers call)
3. Empty `main_window.py` or the in-progress version

**Prompt:**

---

I am building a PyQt5 application. The uploaded `ui_event_map.json` shows
event handlers for the VBA worksheet `[sheet name]`. Each handler has
`business_logic` calls (the real work) and `cross_cutting` modules
(already handled by a decorator, ignore these).

Create a Qt tab widget class for this sheet with:
- One QPushButton/QCheckBox/QComboBox per control (infer widget type from
  the handler suffix: `_Click` = button, `_Change` = combo/text,
  `_MouseDown` = button with context menu).
- Connect each widget's signal to a handler method.
- Each handler method should call the corresponding business logic function
  from file 2's signatures. Leave the call as
  `self.logic.<module>.<method>()` — I will wire the imports later.
- Use a QVBoxLayout or QGridLayout. Group related controls logically.

---

### Human steps after

- Wire the actual imports from translated business logic modules.
- Apply `@log_action` decorator to handlers that had cross-cutting calls.
- Test that the UI renders and buttons are clickable (even if logic isn't
  fully connected yet).


## Phase 7: Integration and Wiring

**Goal:** Connect all layers: UI -> business logic -> data model.

### Human steps (mostly manual, minimal Copilot)

1. In `app.py`, instantiate `DataModel.load_from_excel("path/to/workbook.xlsx")`.
2. Pass the `DataModel` instance to `MainWindow` and through to handler methods.
3. Replace any remaining `Range`/`Cells` parameter placeholders with actual
   DataFrame column/row access on the `DataModel`.
4. Add `@log_action` decorators to all handlers listed in
   `cross_cutting_concerns.json`.

### Copilot session (if needed for complex wiring)

**Upload 3 files:**
1. `call_graph.json` (or trimmed to the module being wired)
2. The translated business logic `.py` file
3. The UI handler `.py` file that needs to call it

**Prompt:**

---

File 2 contains translated Python business logic. File 3 contains a Qt UI
handler class. The uploaded `call_graph.json` shows which handler methods
call which business logic methods. Wire the handler methods in file 3 to
call the correct methods in file 2. Pass data via a `data_model` parameter
that holds pandas DataFrames for each worksheet.

---


## Phase 8: Testing and Validation

**Goal:** Verify the Python app produces the same results as the VBA app.

### Human steps

1. Pick 3-5 representative workflows (button click sequences) from the
   original Excel app.
2. Record the expected inputs and outputs (cell values before/after).
3. Run the same workflows in the Python app.
4. Compare outputs. Discrepancies point to translation errors — use
   `call_graph.json` to trace which module in the call chain is wrong.

### Copilot session (optional — generate test scaffolding)

**Upload 3 files:**
1. `module_signatures.json`
2. The translated `.py` module to test
3. Empty `test_<module>.py`

**Prompt:**

---

Generate pytest tests for the uploaded Python module. File 1 shows its
public interface (parameters and return types). Create one test per public
method with:
- A test using typical input values.
- A test using edge case values (empty strings, zero, None where applicable).
- Use `@pytest.mark.parametrize` where methods take varied inputs.
Do not mock — call methods directly with sample data.

---


## Quick Reference: Copilot Upload Patterns

| Phase | File 1 | File 2 | File 3 |
|-------|--------|--------|--------|
| 2. Cross-cutting | cross_cutting_concerns.json | VBA source (.cls) | empty .py |
| 3. Data model | data_model.json | .xlsx or description | empty workbook.py |
| 4. Tier 0 | module_signatures.json | VBA source (.bas) | empty .py |
| 5. Tier 1+ | translated dependency .py | VBA source (.bas) | empty .py |
| 6. UI | ui_event_map.json | module_signatures.json | in-progress .py |
| 7. Wiring | call_graph.json | logic .py | UI handler .py |
| 8. Tests | module_signatures.json | translated .py | empty test .py |


## Tips for Copilot Sessions

- **Convert JSON to arrow/indent notation** before uploading to reduce token
  consumption. Copilot parses both formats.
- **Trim JSON files** to only the modules relevant to the current session.
  A 500-line signatures file wastes context on modules you are not translating.
- **One module per session** is safer than batching. Copilot's accuracy drops
  when translating multiple interconnected modules at once.
- **Paste errors back** when Copilot's output has bugs. Prompt:
  `"Running this produces [error]. The fix should only change [function]. Fix it."`
- **Update name_map.json after every session.** As you decode what each module
  does, record the meaningful name. This compounds — later sessions benefit
  from your earlier understanding.


## Estimated Session Count

Rough formula:

```
sessions = cross_cutting_modules
         + 1 (data model)
         + ceil(tier_0_modules / 2)   (small modules can batch)
         + tier_1_plus_modules        (one each)
         + ceil(ui_sheets / 1)        (one per sheet tab)
         + wiring_sessions            (varies, ~3-5)
         + test_sessions              (optional, ~1 per critical module)
```

Run the parser, count the modules per tier, and plug in the numbers.
