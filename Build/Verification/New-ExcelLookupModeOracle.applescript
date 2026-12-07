on run argv
    set outputPath to item 1 of argv
    tell application "Microsoft Excel"
        set oracle to make new workbook
        set originalName to name of oracle
        set samples to worksheet 1 of oracle
        set name of samples to "LookupModes"
        set value of range "A1:B5" of samples to {{1, 10}, {2, 20}, {2, 30}, {4, 40}, {4, 50}}
        set cases to {¬
            "XMATCH(3,A1:A5,-1.1,1)", "XMATCH(3,A1:A5,-0.1)", "XMATCH(3,A1:A5,0.9)", "XMATCH(3,A1:A5,1.1)", ¬
            "XMATCH(2,A1:A5,0,1.9)", "XMATCH(2,{4;3;2;2;1},0,-1.1)", "XMATCH(2,{4;3;2;2;1},0,-2.1)", "XMATCH(2,A1:A5,\"0\",\"1\")", ¬
            "XMATCH(2,A1:A5,0,TRUE())", "XMATCH(2,A1:A5,0,FALSE())", "XMATCH(2,A1:A5,0,0)", "XMATCH(2,A1:A5,0,3)", ¬
            "XMATCH(2,A1:A5,0,NA())", "XMATCH(2,A1:A5,0,F1)", "XMATCH(2,A1:A5,-3)", "XMATCH(2,A1:A5,4)", ¬
            "XMATCH(2,A1:A5,\"bad\")", "XMATCH(2,A1:A5,0,\"bad\")", "XMATCH(2,A1:A5,0,)", "XLOOKUP(3,A1:A5,B1:B5,99,-1.1)", ¬
            "XLOOKUP(3,A1:A5,B1:B5,99,-0.1)", "XLOOKUP(3,A1:A5,B1:B5,99,0.9)", "XLOOKUP(3,A1:A5,B1:B5,99,1.1)", "XLOOKUP(2,A1:A5,B1:B5,99,0,1.9)", ¬
            "XLOOKUP(2,{4;3;2;2;1},B1:B5,99,0,-1.1)", "XLOOKUP(2,{4;3;2;2;1},B1:B5,99,0,-2.1)", "XLOOKUP(2,A1:A5,B1:B5,99,\"0\",\"1\")", "XLOOKUP(2,A1:A5,B1:B5,99,0,TRUE())", ¬
            "XLOOKUP(2,A1:A5,B1:B5,99,0,FALSE())", "XLOOKUP(2,A1:A5,B1:B5,99,0,0)", "XLOOKUP(2,A1:A5,B1:B5,99,0,3)", "XLOOKUP(2,A1:A5,B1:B5,99,0,NA())", ¬
            "XLOOKUP(2,A1:A5,B1:B5,99,0,F1)", "XLOOKUP(2,A1:A5,B1:B5,99,-3)", "XLOOKUP(2,A1:A5,B1:B5,99,4)", "XLOOKUP(2,A1:A5,B1:B5,99,\"bad\")", ¬
            "XLOOKUP(2,A1:A5,B1:B5,99,0,\"bad\")", "XLOOKUP(2,A1:A5,B1:B5,99,0,)"}
        repeat with index from 1 to count of cases
            set formula2 of range ("E" & index) of samples to ("=" & item index of cases)
        end repeat
        calculate samples
        save workbook as workbook originalName filename outputPath file format Excel XML file format
        return version
    end tell
end run
