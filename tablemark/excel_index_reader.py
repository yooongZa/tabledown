"""Bounded numeric reads shared by the built-in and user-approved Excel reader."""
from . import excel_formula as excel


def selection_handler():
    # Only probe small numeric rectangles. A dirty workbook can provide a
    # live single-cell root but may never use a saved graph or a plan.
    return f'''on readIndexedSelection(argList)
    set plans to {{}}
    if (count argList) is 3 then set plans to item 3 of argList
    if (count plans) > 12 then error number -2700
    tell application id "com.microsoft.Excel"
        with timeout of 15 seconds
            set canIndex to (get saved of active workbook) is true
            set bookPath to get full name of active workbook
            if bookPath does not start with "/" then return my readSelection(argList)
            set selectedAreas to get areas of selection
            if (count of selectedAreas) is not 1 then return {{"error", "multiple_areas"}}
            set formulaArea to contents of item 1 of selectedAreas
            set rangeName to get address formulaArea {excel._A1} external true
            if rangeName contains ":" then
                if not canIndex then return my readSelection(argList)
                if (count rows of formulaArea) * (count columns of formulaArea) > 200 then return my readSelection(argList)
            end if
            set amounts to my flatItems(get value2 of formulaArea)
            set tagged to {{}}
            repeat with v in amounts
                set raw to contents of v
                if (class of raw) is not real and (class of raw) is not integer then return my readSelection(argList)
                set end of tagged to {{"number", raw}}
            end repeat
            {excel._formula_property("a1Values", "2122", "formula", "return my readSelection(argList)")}
            {excel._formula_property("rcValues", "F2rc", "formula r1c1", "return my readSelection(argList)")}
            {excel._CALCULATION_MODE}
            set rootData to {{"indexed_root_v1", bookPath, rangeName, tagged, my flatItems(a1Values), my flatItems(rcValues), calculationMode}}
            if not canIndex then
                if (get has formula of formulaArea) is not true then return {{"error", "{excel.NO_FORMULAS}"}}
                considering case
                    if (get address selection {excel._A1} external true) is not rangeName then return {{"error", "selection_changed"}}
                end considering
                return {{"live_root_v1", rootData}}
            end if
            -- A combined request begins with this saved path and ends with
            -- another path, saved state and selection check after all reads.
            repeat with planNumber from 1 to (count plans)
                set planData to contents of item planNumber of plans
                considering case
                    if (item 6 of planData as text) is bookPath then
                        set planNames to my expectedNames(item 2 of planData, item 3 of planData, item 4 of planData)
                        if rangeName is in planNames then
                            set freshData to my readIndexedValues(planData, true)
                            if item 1 of freshData is "error" then return freshData
                            return {{"indexed_root_v3", rootData, planNumber as text, freshData}}
                        end if
                    end if
                end considering
            end repeat
            considering case
                if (get address selection {excel._A1} external true) is not rangeName then return {{"error", "selection_changed"}}
            end considering
            return {{"indexed_root_v3", rootData, "0", {{}}}}
        end timeout
    end tell
end readIndexedSelection'''


# No formula text from the workbook or client is ever evaluated here.
# Construct expressions using only single A1 coordinates and quoted local sheets.
POINTS = r'''on readIndexedValues(argList, joined)
    set wb to item 2 of argList as text
    set sh to my safeSheet(item 3 of argList as text)
    set sel to my checkA1(item 4 of argList as text, false)
    set chunks to item 5 of argList
    set wantedPath to item 6 of argList as text
    set titleBoxes to item 7 of argList
    if (count titleBoxes) > 16 then error number -2700
    if (count chunks) < 1 or (count chunks) > 16 then error number -2700
    set namesList to my expectedNames(wb, sh, sel)
    set prepared to {}
    set locations to {}
    set checkedSheet to sh
    set sheetPrefix to ""
    set nTotal to 0
    repeat with v in chunks
        set n to count of v
        set nTotal to nTotal + n
        if n < 1 or n > 16 or nTotal > 200 then error number -2700
        set terms to ""
        set locationRow to {}
        set indices to ""
        set i to 0
        repeat with spec in v
            set i to i + 1
            set ws to item 1 of spec as text
            considering case
                if ws is not checkedSheet then
                    set checkedSheet to my safeSheet(ws)
                    set sheetPrefix to ""
                    if ws is not sh then set sheetPrefix to "'" & my replaceText(ws, "'", "''") & "'!"
                end if
            end considering
            set a to item 2 of spec as text
            if (length of a) < 2 or (length of a) > 10 then error number -2700
            set sawDigit to false
            set letters to 0
            repeat with ch in characters of a
                if "0123456789" contains (contents of ch) then
                    if letters is 0 then error number -2700
                    set sawDigit to true
                else if (not sawDigit) and ("ABCDEFGHIJKLMNOPQRSTUVWXYZ" contains (contents of ch)) then
                    set letters to letters + 1
                else
                    error number -2700
                end if
            end repeat
            if letters < 1 or letters > 3 or not sawDigit then error number -2700
            set a to sheetPrefix & a
            set termText to "ISBLANK(" & a & ")"
            set end of locationRow to a
            if (item 3 of spec as text) is in {"formula", "scalar"} then
                set termText to a
            else if (item 3 of spec as text) is "number" then
                set termText to "IF(" & termText & "," & quote & quote & "," & a & ")"
            else if (item 3 of spec as text) is not "blank" then
                error number -2700
            end if
            if i > 1 then
                set indices to indices & ","
                set terms to terms & ","
            end if
            set indices to indices & (i as text)
            set terms to terms & termText
        end repeat
        -- Even a lone value must be returned as an array to preserve its type.
        if n is 1 then
            set indices to "1,2"
            set terms to terms & ",1"
        end if
        set terms to "CHOOSE({" & indices & "}," & terms & ")"
        if (length of terms) > 255 then error number -2700
        set end of prepared to terms
        set end of locations to locationRow
    end repeat
    set resultRows to {}
    set titleRows to {}
    set titleCount to 0
    tell application id "com.microsoft.Excel"
        with timeout of 12 seconds
            repeat with passIndex from 1 to 2
                considering case
                    if (not joined) or passIndex is 2 then
                        if (get full name of active workbook) is not wantedPath then return {"error", "selection_changed"}
                        if (get saved of active workbook) is not true then return {"error", "selection_changed"}
                    end if
                    if (get address selection external true) is not in namesList then return {"error", "selection_changed"}
                end considering
                if passIndex is 1 then
                    set zeroQueries to {}
                    set zeroTerms to ""
                    set zeroCount to 0
                    repeat with j from 1 to count of prepared
                        set expected to contents of item j of chunks
                        set queryText to contents of item j of prepared
                        set vals to my flatTitleItems(evaluate name queryText)
                        if (count expected) is 1 and (count vals) is 2 then set vals to {contents of item 1 of vals}
                        if (count vals) is not (count expected) then error number -2700
                        set tagged to {}
                        repeat with k from 1 to count of expected
                            set raw to contents of item k of vals
                            if (item 3 of item k of expected as text) is "blank" then
                                if (class of raw) is not boolean or raw is not true then error number -2700
                                set end of tagged to {"blank", ""}
                            else
                                if (class of raw) is not real and (class of raw) is not integer then error number -2700
                                if raw is 0 and (item 3 of item k of expected as text) is "scalar" then
                                    set zeroRef to item k of item j of locations as text
                                    if (length of zeroTerms) + (length of zeroRef) + 8 > 255 then
                                        set end of zeroQueries to {zeroTerms, zeroCount}
                                        set zeroTerms to ""
                                        set zeroCount to 0
                                    end if
                                    if zeroCount > 0 then set zeroTerms to zeroTerms & ","
                                    set zeroTerms to zeroTerms & zeroRef
                                    set zeroCount to zeroCount + 1
                                end if
                                set end of tagged to {"number", raw}
                            end if
                        end repeat
                        set end of resultRows to tagged
                    end repeat
                    -- CHOOSE coerces empty references to zero. Verify only
                    -- the ambiguous literals, across all the numeric groups.
                    if zeroCount > 0 then set end of zeroQueries to {zeroTerms, zeroCount}
                    repeat with zeroBatch in zeroQueries
                        set zeroQuery to "COUNT(" & (item 1 of zeroBatch as text) & ")"
                        if (length of zeroQuery) > 255 then error number -2700
                        set actualCount to evaluate name zeroQuery
                        if (class of actualCount) is not real and (class of actualCount) is not integer then error number -2700
                        if actualCount is not (item 2 of zeroBatch as integer) then return {"error", "selection_changed"}
                    end repeat
                    -- A formula can change from "" to a heading or back.
                    -- Return only short text. Do not transfer unrelated amounts.
                    repeat with titleBox in titleBoxes
                        set titleSheet to my safeSheet(item 1 of titleBox as text)
                        set titleAddress to my checkA1(item 2 of titleBox as text, false)
                        set n to item 3 of titleBox as integer
                        set titleCount to titleCount + n
                        if n < 1 or titleCount > 2048 then error number -2700
                        set vals to my flatTitleItems(get value2 of range titleAddress of worksheet titleSheet of active workbook)
                        if (count vals) is not n then error number -2700
                        set tokens to {}
                        repeat with valRef in vals
                            set raw to contents of valRef
                            set tokenText to "X"
                            if (class of raw) is text then
                                if raw is not "" and (length of raw) ≤ 64 then set tokenText to "T" & raw
                            end if
                            set end of tokens to tokenText
                        end repeat
                        set end of titleRows to tokens
                    end repeat
                end if
            end repeat
        end timeout
    end tell
    return {"indexed_values_v1", wb, sh, sel, resultRows, titleRows}
end readIndexedValues'''
