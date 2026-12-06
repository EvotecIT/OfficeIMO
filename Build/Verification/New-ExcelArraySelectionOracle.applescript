-- Run with osascript, then use Excel Save As to save the returned workbook locally as XLSX.
on run
    tell application "Microsoft Excel"
        set oracle to make new workbook
        set oracleName to name of oracle
        set stage to "input"
        try
            set samples to worksheet 1 of oracle
            set name of samples to "Selection"
            set value of range "A1" of samples to 0.123456789012345
            set value of range "B1" of samples to "x"
            set formula2 of range "C1" of samples to "=TRUE()"
            set value of range "A2" of samples to 4
            set formula2 of range "C2" of samples to "=NA()"
            set value of range "A3:C3" of samples to {{7, 8, 9}}
            set cases to {¬
                {"E1", "=TAKE(A1:C3,2,-2)"}, ¬
                {"E5", "=TAKE(A1:C3,,2)"}, ¬
                {"E9", "=TAKE(A1:C3,-2.8,\"2\")"}, ¬
                {"E13", "=TAKE(A1:C3,99,1)"}, ¬
                {"E17", "=TAKE(A1:C3,0)"}, ¬
                {"E21", "=TAKE(A1:C3,1,1/0)"}, ¬
                {"H1", "=DROP(A1:C3,1,-1)"}, ¬
                {"H5", "=DROP(A1:C3,,2)"}, ¬
                {"H9", "=DROP(A1:C3,0,-1)"}, ¬
                {"H13", "=DROP(A1:C3,-1,0)"}, ¬
                {"H17", "=DROP(A1:C3,3)"}, ¬
                {"H21", "=DROP(A1:C3,\"bad\")"}, ¬
                {"K1", "=CHOOSECOLS(A1:C3,3,-3,3)"}, ¬
                {"K5", "=CHOOSECOLS(A1:C3,{3,1})"}, ¬
                {"K9", "=CHOOSECOLS(A1:C3,{1;3})"}, ¬
                {"K13", "=CHOOSECOLS(A1:C3,\"2\",TRUE,1.9)"}, ¬
                {"K17", "=CHOOSECOLS(A1:C3,0)"}, ¬
                {"K21", "=CHOOSECOLS(A1:C3,NA())"}, ¬
                {"O1", "=CHOOSEROWS(A1:C3,-1,1,2)"}, ¬
                {"O5", "=CHOOSEROWS(A1:C3,{2;1})"}, ¬
                {"O9", "=CHOOSEROWS(A1:C3,{2,1;3,1})"}, ¬
                {"O15", "=CHOOSEROWS(A1:C3,-4)"}, ¬
                {"O19", "=CHOOSEROWS(TAKE(A1:C3,2),-1)"}, ¬
                {"O23", "=CHOOSEROWS(A1:C3,2,)"}, ¬
                {"O27", "=CHOOSEROWS(NA(),1)"}, ¬
                {"O31", "=CHOOSEROWS(A1:C3,B2)"}, ¬
                {"E25", "=TAKE(NA(),0)"}, ¬
                {"E29", "=TAKE(A1:C3,1E30,1)"}, ¬
                {"H25", "=DROP(NA(),1)"}, ¬
                {"H29", "=DROP(A1:C3,0)"}, ¬
                {"K25", "=CHOOSECOLS(A1:C3,{\"2\"})"}, ¬
                {"K29", "=CHOOSECOLS(NA(),0)"}, ¬
                {"O35", "=CHOOSEROWS(A1:C3,{1,TRUE})"}, ¬
                {"O39", "=CHOOSEROWS(A1:C3,{1,1.9})"}}
            repeat with caseItem in cases
                set stage to item 1 of caseItem
                set formula2 of range (item 1 of caseItem) of samples to item 2 of caseItem
            end repeat
            set stage to "calculate"
            calculate samples
            return {version, oracleName}
        on error messageText number errorNumber
            error (stage & ": " & messageText) number errorNumber
        end try
    end tell
end run
