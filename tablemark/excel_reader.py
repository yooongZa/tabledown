"""Build the reviewable personal Excel document for the macOS Save panel.

The document is independent of the current selection. Share the same read
operations as the direct client, with data supplied as typed Apple event
arguments instead of embedding workbook names, references or other inputs.
"""
import hashlib
from pathlib import Path
import sys
from textwrap import indent

from . import excel_flow as flow, excel_formula as formula, excel_index_reader, excel_table as table


def compile_document(source):
    """Create an editable Script Editor document in memory. Never execute it."""
    from OSAKit import OSAScript, OSAStorageScriptType

    script = OSAScript.alloc().initWithSource_(source)
    success, error = script.compileAndReturnError_(None)
    if not success or error is not None:
        raise formula.ExcelFormulaError(formula.CONNECTION_FAILED)
    # No run-only flag. Script Editor must be able to display the source.
    data, error = script.compiledDataForType_usingStorageOptions_error_(
        OSAStorageScriptType, 0, None,
    )
    if data is None or error is not None:
        raise formula.ExcelFormulaError(formula.CONNECTION_FAILED)
    return bytes(data)


def bundled_reader():
    """Load only the signed app's fixed resource. This never runs an Excel request."""
    if not getattr(sys, "frozen", False):
        return None
    from Foundation import NSBundle, NSData
    from OSAKit import OSAScript

    bundle = NSBundle.mainBundle()
    digest = bundle.infoDictionary().get("TabledownExcelReaderSHA256")
    if digest is None:
        return None
    path = Path(bundle.resourcePath()) / "TabledownExcelReader.scpt"
    data = path.read_bytes()
    if hashlib.sha256(data).hexdigest() != digest:
        raise formula.ExcelFormulaError(formula.EXECUTION_FAILED)
    # Decode the verified bytes, never reopen the file by name. If the
    # local OS cannot decode this build's bytecode, compile the same source.
    script, error = OSAScript.alloc().initWithCompiledData_fromURL_usingStorageOptions_error_(
        NSData.dataWithBytes_length_(data, len(data)), None, 0, None,
    )
    return script if script is not None and error is None and script.isCompiled() else None


_HEADER = """-- Tabledown • Excel reader
-- 연결 확인과 직접 요청한 복사에만 사용합니다. 다른 시트의 참조값과 제목도 읽을 수 있습니다.
-- Reads the current Excel selection and, on request, referenced cells in this workbook.
-- No clipboard access, workbook edits, external files or network requests.
"""

_ENTRY = r'''using terms from application "Microsoft Excel"
on tabledownreadv1(argList)
    try
        if application id "com.microsoft.Excel" is not running then return {"error", "excel_not_running"}
        set opCode to item 1 of argList as text
        if opCode is "check" then
            tell application id "com.microsoft.Excel"
                with timeout of 15 seconds
                    set bookCount to count of workbooks
                end timeout
            end tell
            return {"tabledown_excel_v1", "ready"}
        else if opCode is "table" then
            return my readDisplay(argList)
        else if opCode is "points" then
            return my readIndexedValues(argList, false)
        else if opCode is "root" and (count argList) ≥ 2 then
            if (item 2 of argList) is "indexed" then return my readIndexedSelection(argList)
        else if opCode is "mask" or opCode is "root" then
            return my readSelection(argList)
        else if opCode is "areas" then
            return my readSelectedAreas(argList)
        else if opCode is "references" then
            return my readDirectInputs(argList)
        else if opCode is "inputs" or opCode is "formats" or opCode is "labels" then
            return my readFlowData(argList)
        end if
    on error number errNo
        if errNo is -600 then return {"error", "excel_unreachable"}
        if errNo is -1743 then return {"error", "automation_denied"}
        if errNo is -1712 then return {"error", "automation_timeout"}
        return {"error", "execution_failed"}
    end try
    return {"error", "connection_failed"}
end tabledownreadv1

on checkA1(addrIn, allowUnion)
    if length of addrIn < 4 or length of addrIn > 255 or addrIn does not start with "$" then error number -2700
    set permittedChars to "ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789$:"
    if allowUnion then set permittedChars to permittedChars & ","
    repeat with ch in characters of addrIn
        if permittedChars does not contain (contents of ch) then error number -2700
    end repeat
    return addrIn
end checkA1

on safeSheet(sh)
    if length of sh < 1 or length of sh > 31 then error number -2700
    repeat with ch in {"[", "]", ":", "/", "\\", "*", "?", return, linefeed}
        if sh contains (contents of ch) then error number -2700
    end repeat
    return sh
end safeSheet

on expectedNames(bookName, sh, addrIn)
    set fullName to "[" & bookName & "]" & sh
    set quotedName to my replaceText(fullName, "'", "''")
    return {"'" & quotedName & "'!" & addrIn, fullName & "!" & addrIn}
end expectedNames

on validateBoxes(boxes)
    if (count boxes) > 16 then error number -2700
    set n to 0
    repeat with boxRef in boxes
        my checkA1(item 1 of boxRef, false)
        set nr to item 2 of boxRef as integer
        set nc to item 3 of boxRef as integer
        if nr < 1 or nc < 1 or nr > 2048 or nc > 2048 then error number -2700
        set n to n + nr * nc
    end repeat
    if n > 2048 then error number -2700
end validateBoxes'''

_IDENTITY = '''set expectedWorkbookName to item 2 of argList as text
set expectedSheetName to item 3 of argList as text
set expectedSelectionAddress to item 4 of argList as text
my safeSheet(expectedSheetName)
my checkA1(expectedSelectionAddress, false)'''

_AREAS = '''set reqRows to item 5 of argList as integer
set reqCols to item 6 of argList as integer
set expectedMaskText to item 7 of argList as text
set valueBoxes to item 8 of argList
set formulaBoxes to item 9 of argList
set valueCharacterCount to item 10 of argList as integer
set formulaCharacterCount to item 11 of argList as integer
set wantsCounts to item 12 of argList as integer
if reqRows < 1 or reqCols < 1 or reqRows > 10000 or reqCols > 10000 then error number -2700
if reqRows * reqCols > 10000 then error number -2700
if length of expectedMaskText is not reqRows * reqCols then error number -2700
my validateBoxes(valueBoxes)
my validateBoxes(formulaBoxes)
if valueCharacterCount < 0 or formulaCharacterCount < 0 then error number -2700'''

_REFERENCES = '''set referenceSpecs to item 5 of argList
set referenceValueCharacters to item 6 of argList as integer
set wantsCounts to item 7 of argList as integer
if (count of referenceSpecs) > 16 then error number -2700
if referenceValueCharacters < 0 then error number -2700
set n to 0
repeat with pairRef in referenceSpecs
    my safeSheet(item 2 of pairRef)
    my checkA1(item 3 of pairRef, false)
    set nr to item 4 of pairRef as integer
    set nc to item 5 of pairRef as integer
    if nr < 1 or nc < 1 or nr > 2048 or nc > 2048 then error number -2700
    set n to n + nr * nc
end repeat
if n > 2048 then error number -2700'''

_FLOW = '''set expectedAddresses to my expectedNames(expectedWorkbookName, expectedSheetName, expectedSelectionAddress)
set opCode to item 1 of argList as text
set flowSpecs to item 5 of argList
set calendarType to date
if (count flowSpecs) > 16 then error number -2700
set n to 0
repeat with rowRef in flowSpecs
    set sh to my safeSheet(item 1 of rowRef)
    set addrIn to my checkA1(item 2 of rowRef, opCode is "formats")
    set cellCount to item 3 of rowRef as integer
    if cellCount < 1 or cellCount > 2048 then error number -2700
    set n to n + cellCount
    if opCode is "inputs" and item 3 of rowRef is 1 then
        set escapedName to my replaceText(sh, "'", "''")
        set possibleNames to {addrIn}
        if sh is not expectedSheetName then set possibleNames to my expectedNames(expectedWorkbookName, sh, addrIn)
        set contents of rowRef to (contents of rowRef) & {"'" & escapedName & "'!" & addrIn, possibleNames}
    end if
end repeat
if n > 2048 then error number -2700'''


def _handler(name, arguments, body):
    return f'''on {name}(argList)
{indent(arguments, '    ')}
    {formula._TELL}
{indent(body.strip(), '        ')}
    end tell
end {name}'''


def _read_areas():
    value_read, formula_read = formula._area_commands()
    return f'''{formula._verify_selection(before=True, request=True)}
{formula._area_loop("value", None, value_read)}
{formula._area_loop("formula", None, formula_read)}
{formula._verify_selection(request=True)}
set answerData to {{"{formula.AREA_RESULT_STATUS}", expectedWorkbookName, expectedSheetName, expectedSelectionAddress, reqRows as text, reqCols as text, valueAreaPayloads, formulaAreaPayloads}}
if wantsCounts is 1 then return answerData & {{valueCharacterCount as text, formulaCharacterCount as text}}
return answerData'''


def _read_references():
    return f'''{formula._verify_selection(before=True, request=True, reference=True)}
{formula._REFERENCE_LOOP}
{formula._verify_selection(request=True, reference=True)}
set answerData to {{"{formula.REFERENCE_RESULT_STATUS}", expectedWorkbookName, expectedSheetName, expectedSelectionAddress, referencePayloads}}
if wantsCounts is 1 then return answerData & {{referenceValueCharacters as text}}
return answerData'''


def _read_flow():
    labels = flow._LABELS.replace("flatItems", "flatTitleItems")
    mode = f'''if opCode is "labels" then
    set testAddress to get address formulaArea {formula._A1} external true
    if testAddress does not end with ("!" & referenceAddress) then error number -2700
{indent(labels, '    ')}
else if opCode is "formats" then
    set actualAddress to get address formulaArea {formula._A1}
    if actualAddress is not referenceAddress then error number -2700
{indent(flow._FORMATS, '    ')}
else
{indent(flow._SCALAR, '    ')}
end if'''
    return flow._flow_body("", indent(mode, "        ").lstrip())


def reader_source() -> str:
    """Make one inspectable document. No file access or Excel events here."""
    # The direct reader normally compiles each command separately. For a
    # single document give their local helpers distinct names and include
    # shared handlers (flatItems, joinTexts, valueSize) once.
    reference = formula._tagged_value_handlers(reference=True).partition("on valueSize(")[0]
    reference = reference.replace("errorFlagsForBlanks", "refErrorFlags").replace("isConstantError", "refConstantError")
    return "\n\n".join((
        _HEADER.rstrip(), _ENTRY, excel_index_reader.selection_handler(), excel_index_reader.POINTS,
        _handler("readDisplay", "", table._TABLE_BODY.replace("taggedRangeValues", "displayValues")),
        _handler("readSelection", 'set wantsRoot to ((item 1 of argList) is "root")', formula._root_body(request=True)),
        _handler("readSelectedAreas", _IDENTITY + "\n" + _AREAS, _read_areas()),
        _handler("readDirectInputs", _IDENTITY + "\n" + _REFERENCES, _read_references()),
        _handler("readFlowData", _IDENTITY + "\n" + _FLOW, _read_flow()),
        table._TABLE_HANDLERS.replace("taggedRangeValues", "displayValues"),
        table._MERGE_HANDLERS,
        formula._FORMULA_MASK_HELPERS.removeprefix(formula._FLATTEN_ITEMS_HANDLER),
        formula._tagged_value_handlers(reference=False), reference,
        flow._TITLE_ROWS.replace("flatItems", "flatTitleItems"), "end using terms from\n",
    ))
