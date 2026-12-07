on run argv
    set outputPath to item 1 of argv
    tell application "Microsoft Excel"
        set oracle to make new workbook
        set originalName to name of oracle
        set samples to worksheet 1 of oracle
        set name of samples to "TextConversion"
        set value of range "A1" of samples to "seed"
        set formula2 of range "A2" of samples to "=TRUE()"
        set formula2 of range "A3" of samples to "=NA()"
        set cases to {¬
            "CLEAN(\"a\"&UNICHAR(9)&UNICHAR(10)&UNICHAR(13)&UNICHAR(31)&\"b\")", "CLEAN(\"a\"&UNICHAR(127)&UNICHAR(160)&\"b\")", "CLEAN(123)", "CLEAN(A3)", "CLEAN(A4)", ¬
            "T(A1)", "T(A2)", "T(A3)", "T(A4)", "T(12.5)", "T(\"\" )", "T(\"#N/A\")", ¬
            "UNICHAR(65)", "UNICHAR(128512)", "UNICHAR(65.9)", "UNICHAR(\"66\")", "UNICHAR(TRUE())", "UNICHAR(0)", "UNICHAR(-1)", "UNICHAR(55296)", "UNICHAR(1114112)", "UNICHAR(A3)", ¬
            "UNICODE(\"😀abc\")", "UNICODE(\"\" )", "UNICODE(A4)", "UNICODE(34)", "UNICODE(A3)", ¬
            "NUMBERVALUE(\"2.500,27\",\",\",\".\")", "NUMBERVALUE(\" 3 0 0 0 \")", "NUMBERVALUE(\"9%%\")", "NUMBERVALUE(\"12..3\",\".\",\",\")", "NUMBERVALUE(\"1.2,3\",\".\",\",\")", "NUMBERVALUE(\"4|0d2\",\"d!\",\"|!\")", ¬
            "NUMBERVALUE(\"\" )", "NUMBERVALUE(A4)", "NUMBERVALUE(A2)", "NUMBERVALUE(A3)", "NUMBERVALUE(\"1e3\",\".\",\",\")", "NUMBERVALUE(\"123.45\",\"\",\",\")", "NUMBERVALUE(\"123.45\",\".\",\"\")", "NUMBERVALUE(\"1.02\",\".\",\".\")", "NUMBERVALUE(\"123\",\".\",\".\")", ¬
            "NUMBERVALUE(\"1,2,3\",\".\",\",\")", "NUMBERVALUE(\"-12.5%\",\".\",\",\")", "NUMBERVALUE(\"50% \")", "NUMBERVALUE(\"%\")", "NUMBERVALUE(\"1.234567890123456789\",\".\",\",\")", "NUMBERVALUE(\"1.1e-2%\",\".\",\",\")", ¬
            "NUMBERVALUE(\"12345678901234567.89\",\".\",\",\")", "NUMBERVALUE(\"1e309\",\".\",\",\")", "NUMBERVALUE(\"+\",\".\",\",\")", "NUMBERVALUE(\".\",\".\",\",\")", "NUMBERVALUE(\"1e2,3\",\".\",\",\")", "NUMBERVALUE(\"1e2\",\".\",\"e\")", "NUMBERVALUE(3.75,\",\",\".\")", "NUMBERVALUE(\"3.75\",,\",\")", ¬
            "\"_x0041\"&UNICHAR(1)", "UNICODE(\"_x0041\"&UNICHAR(1))", "UNICHAR(\"NaN\")", "UNICHAR(\"Infinity\")", "UNICHAR(\"1e309\")", "NUMBERVALUE(NA(),1/0,\",\")", "NUMBERVALUE(\"1.2\",NA(),\",\")"}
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
