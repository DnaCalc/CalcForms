# W012 editor and workbook integration

Status open. See the [version 1 protocol](../specs/FORMS_DESIGNER_HOSTS.md).

**DNA Kode** should run serve with --host in a web view, route open_code to
its live module editor and send the current procedure list. Preserve
pending code edits on design saves. Update component metadata on renamed
and refresh the project after a successful saved response.

**CalcVBA** should track the .frx alongside .frm in the language service.
The binary file is currently outside its text change tracking. Project
folder import accepts new forms. Adding a new form module to an existing
workbook still needs support. The exported resource rectangle currently
uses client dimensions. Excel exports normally use window dimensions.
The designer keeps the original rectangle and applies resize deltas.

**DNA Calc** should extract each pair with Project::form_files, hold the
open workbook revision and pass bytes to the page. Merge the latest code
with the saved design. Commit the updated module and its storage as one
workbook operation. Signal changes to calculation, invalidate loaded
instances and refresh the language service. Route a new component through
CalcVBA's future module-creation API. The designer never writes .xlsm.
