on run argv
    set outputPath to item 1 of argv
    set spillRows to (item 2 of argv) as integer
    tell application "Microsoft Excel"
        set oracle to make new workbook
        set originalName to name of oracle
        set inputs to worksheet 1 of oracle
        set name of inputs to "Spill Source"
        set value of range "D1" of inputs to spillRows
        set value of range "F2" of inputs to 9
        set value of range "B1" of inputs to 42
        set formula2 of range "A1" of inputs to "=SEQUENCE(D1)"
        set formula2 of range "F1" of inputs to "=SEQUENCE(3)"
        set formula2 of range "H1" of inputs to "=SEQUENCE(1)"
        set formula2 of range "K1" of inputs to "=SUM(A1#)"
        set formula2 of range "K2" of inputs to "=ROWS(A1#)"
        set formula2 of range "K3" of inputs to "=INDEX(A1#,2)"
        set formula2 of range "K4" of inputs to "=SUM(A2#)"
        set formula2 of range "K5" of inputs to "=SUM(B1#)"
        set formula2 of range "K6" of inputs to "=SUM(F1#)"
        set formula2 of range "K7" of inputs to "=SUM(H1#)"
        set formula2 of range "K8" of inputs to "=ISREF(A1#)"
        set formula2 of range "K9" of inputs to "=A1#"
        set other to make new worksheet at before inputs
        set name of other to "Spill Dependents"
        set formula2 of range "A1" of other to "=SUM('Spill Source'!$A$1#)"
        set formula2 of range "A2" of other to "=ROWS('Spill Source'!$A$1#)"
        set formula2 of range "A3" of other to "=IFERROR(SUM('Spill Source'!F1#),-1)"
        set formula2 of range "C1" of other to "='Spill Source'!A1#"
        set formula2 of range "E1" of other to "=SUM(C1#)"
        set inputs to worksheet "Spill Source" of workbook originalName
        set formula2 of range "D6" of inputs to "=SEQUENCE('Spill Dependents'!A1)"
        set formula2 of range "K13" of inputs to "=IFERROR(F1#,-1)"
        set formula2 of range "M1" of inputs to "=SEQUENCE(D1,1,0,1)"
        set formula2 of range "N1" of inputs to "=FILTER(A1#,A1#>M1#)"
        calculate worksheet "Spill Source" of workbook originalName
        calculate worksheet "Spill Dependents" of workbook originalName
        if (count of argv) is 3 then
            delete range (row 1 of worksheet "Spill Source" of workbook originalName)
            calculate worksheet "Spill Source" of workbook originalName
            calculate worksheet "Spill Dependents" of workbook originalName
        end if
        save workbook as workbook originalName filename outputPath file format Excel XML file format
        set savedName to do shell script ("/usr/bin/basename " & quoted form of outputPath)
        close workbook savedName saving no
        return version
    end tell
end run
