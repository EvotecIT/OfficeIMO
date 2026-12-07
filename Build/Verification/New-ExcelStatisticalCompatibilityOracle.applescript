on run argv
    set outputPath to item 1 of argv
    tell application "Microsoft Excel"
        set oracle to make new workbook
        set originalName to name of oracle
        set samples to worksheet 1 of oracle
        set name of samples to "Statistics"
        set value of range "A1:B4" of samples to {{1, 10}, {2, 20}, {2, 30}, {9, 40}}
        set value of range "A6" of samples to "skip"
        set formula2 of range "A7" of samples to "=TRUE()"
        set formula2 of range "A8" of samples to "=NA()"
        set value of range "C1" of samples to 10
        set formula2 of range "C2" of samples to "=1/0"
        set value of range "C3" of samples to 30
        set cases to {¬
            "STDEV(A1:A7)", "STDEV(1,2,\"3\",TRUE)", "STDEV(1)", "STDEV(A1:A8)", ¬
            "STDEVP(A1:A7)", "STDEVP(1,2,\"3\",TRUE)", "STDEVP(1)", "STDEVP(A1:A8)", ¬
            "VAR(A1:A7)", "VAR(1,2,\"3\",TRUE)", "VAR(1)", "VAR(A1:A8)", ¬
            "VARP(A1:A7)", "VARP(1,2,\"3\",TRUE)", "VARP(1)", "VARP(A1:A8)", ¬
            "PERCENTILE(A1:A7,0.9)", "PERCENTILE(A1:A7,1)", "PERCENTILE(A1:A7,-0.01)", "PERCENTILE(A1:A8,0.5)", ¬
            "QUARTILE(A1:A7,1)", "QUARTILE(A1:A7,2.9)", "QUARTILE(A1:A7,5)", "QUARTILE(A1:A8,2)", ¬
            "PERCENTRANK(A1:A7,2)", "PERCENTRANK(A1:A7,5,5)", "PERCENTRANK(A1:A7,10)", "PERCENTRANK(A1:A8,2)", ¬
            "RANK(2,A1:A7)", "RANK(2,A1:A7,1)", "RANK(5,A1:A7,1)", "RANK(2,A1:A8)", ¬
            "FORECAST(5,B1:B4,A1:A4)", "FORECAST(5,B2:B3,A2:A3)", "FORECAST(5,B1:B3,A1:A4)", "FORECAST(5,A6:A8,B1:B3)", ¬
            "PERCENTRANK(A1:A7,7)", "FORECAST(5,{2,2,2},{1,2,3})", "FORECAST(3,{10,20,30},{1,\"x\",3})", ¬
            "PERCENTILE({2,4,TRUE},0)", "VARP({2,4,TRUE})", "VARP(2,4,TRUE)", "FORECAST(3,{10,TRUE,30},{1,2,3})", "PERCENTRANK({0,100},29,2)", "FORECAST(3,{1E-170,2E-170},{1,2})", "RANK(9,A1:A7,1)", "RANK(9,A1:A7,0)", "FORECAST(3,C1:C3,{1,2,3})", "FORECAST(3,A1:A3,B1:B3)", "PERCENTILE(NA(),0.5)", ¬
            "PERCENTRANK(A9:A10,0)", "PERCENTRANK(A6:A7,0)", "PERCENTRANK({2},2)", "PERCENTRANK({2},3)", "PERCENTRANK({2,2},2)", "IFNA(PERCENTRANK(A9:A10,0),99)"}
        repeat with index from 1 to count of cases
            set formula2 of range ("E" & index) of samples to ("=" & item index of cases)
        end repeat
        calculate samples
        save workbook as workbook originalName filename outputPath file format Excel XML file format
        set savedName to do shell script ("/usr/bin/basename " & quoted form of outputPath)
        close workbook savedName saving no
        return version
    end tell
end run
