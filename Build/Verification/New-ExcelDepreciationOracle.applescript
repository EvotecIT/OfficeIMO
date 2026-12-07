-- Run with osascript, then use Excel Save As to save the returned workbook locally as XLSX.
on run
    tell application "Microsoft Excel"
        set oracle to make new workbook
        set originalName to name of oracle
        set samples to worksheet 1 of oracle
        set name of samples to "Depreciation"
        set value of range "A1" of samples to 2400
        set value of range "A2" of samples to 300
        set value of range "A3" of samples to 10
        set formula2 of range "A5" of samples to "=NA()"
        set cases to {¬
            "SLN(A1,A2,A3)", "SLN(A1,A4,A3)", "SLN(A1,A2,2.5)", "SLN(100,50,-2)", "SLN(100,50,0)", ¬
            "SLN(100,200,5)", "SLN(-100,-50,5)", "SLN(\"100\",50,TRUE)", "SLN(A5,0,1)", "SLN(\"bad\",0,1)", "SLN(100,0,A4)", ¬
            "SYD(A1,A2,A3,1)", "SYD(A1,A2,A3,10)", "SYD(100,20,5.5,2.5)", "SYD(100,20,5,0)", "SYD(100,20,5,0.5)", ¬
            "SYD(100,20,5,6)", "SYD(100,20,-5,1)", "SYD(100,20,0,1)", "SYD(20,100,5,2)", "SYD(100,-20,5,2)", "SYD(-100,-20,5,2)", ¬
            "SYD(100,A4,5,2)", "SYD(100,A5,5,2)", "SYD(\"100\",20,5,\"2\")", "SYD(100,20,5,TRUE)", ¬
            "DDB(A1,A2,A3,1)", "DDB(A1,A2,A3,2,1.5)", "DDB(A1,A2,A3,10)", "DDB(100,75,5,2)", "DDB(100,20,5,0.5)", ¬
            "DDB(100,20,5,1.5)", "DDB(100,20,5,0)", "DDB(100,20,5,6)", "DDB(100,20,0,1)", "DDB(100,20,1,1)", ¬
            "DDB(100,20,0.5,0.5)", "DDB(20,100,5,1)", "DDB(-100,20,5,1)", "DDB(100,-20,5,1)", "DDB(100,20,5,1,0)", ¬
            "DDB(100,20,5,1,-1)", "DDB(100,20,5,1,)", "DDB(100,A4,5,5)", "DDB(100,A5,5,1)", "DDB(\"100\",20,5,TRUE)", ¬
            "DDB(100,0,5,3,200)", "DDB(0,0,5,2)", "DDB(100,0,5.5,5.5)", "DDB(100,20,5,0.3)", "DDB(100,75,5,1.5)", ¬
            "SYD(-100,0,5,2)", "SYD(0,20,5,2)", "DDB(100,20,5,1.5,10)", "DDB(100,20,5,1.5,5)"}
        repeat with index from 1 to count of cases
            set formula2 of range ("C" & index) of samples to ("=" & item index of cases)
        end repeat
        calculate samples
        return {version, originalName}
    end tell
end run
