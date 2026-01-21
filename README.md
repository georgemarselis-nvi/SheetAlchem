SheetAlchemworks is an Excel calculation engine and migration tool. It ingests .xlsx files, extracts formulas, 
builds the exact dependency graph, evaluates cells in correct order, and emits a deterministic result workbook.
Optionally, it generates the Python code that performs the same calculations, enabling reproducibility without Excel.

The project targets "VBA exit" scenarios. Formula logic is treated as dataflow, while VBA is handled as a restricted,
explicitly-scoped input translated into Python where possible. The focus is mechanical correctness, auditability and
long-term maintainability of the resulting Python code, should you use it, to help users get out of the VBA hell. 

SheetAlchemworks supports extensions for proprietary logic without Excel or VBA. Extensions are pure, sandboxed functions
with explicit inputs and outputs, implemented in Python or WASM. They execute in a deterministic runtime with frozen locale,
time, and floating-point behavior, ensuring reproducible results without UI automation, COM or external side effects.
