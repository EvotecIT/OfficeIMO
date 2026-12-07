on run argv
    set outputPath to item 1 of argv
    tell application "Microsoft Excel"
        set oracle to make new workbook
        set originalName to name of oracle
        set samples to worksheet 1 of oracle
        set name of samples to "Lexical Values"
        set value of range "A1" of samples to 7
        set value of range "A3" of samples to 3
        set cases to {¬
            "LET(price,A1,price*2)", "LET(v,1/0,3)", "LET(v,1/0,IFERROR(v,5))", "LET(v,NA(),7)", ¬
            "LET(v,1,v,2,v)", "LET(v,1,LET(v,v+1,v)*v)", "LET(v,unused,unused,9,v)", "LET(v,\"2\",v+1)", ¬
            "LET(v,\"2\",SUM(v,1))", "LET(v,A2,ISBLANK(v))", "LET(v,A2,ISTEXT(v))", "LET(v,A2,v)", ¬
            "IFERROR(LET(v,1/0,v),5)", "LET(v,TRUE(),v)", "LET(v,\"#N/A\",v)", "LET(v,2,V+1)", ¬
            "LET(data,A1:A3,SUM(data))", "LET(data,SEQUENCE(1,2),data)", "LAMBDA(v,v+1)(2)", "LET(fn,LAMBDA(v,v+1),fn(2))", ¬
            "MAP({1,2,3},LAMBDA(v,v*2))", "REDUCE(0,{1,2,3},LAMBDA(acc,v,acc+v))", "SCAN(0,{1,2,3},LAMBDA(acc,v,acc+v))", ¬
            "BYCOL({1,2;3,4},LAMBDA(data,SUM(data)))", "LAMBDA(v,v+1)", "LAMBDA(v,v+1)(2,3)"}
        repeat with index from 1 to count of cases
            set formula2 of range ("E" & index) of samples to ("=" & item index of cases)
        end repeat
        set formula2 of range "J1" of samples to "=BYROW({1,2;3,4},LAMBDA(data,SUM(data)))"
        set formula2 of range "J4" of samples to "=MAKEARRAY(2,2,LAMBDA(rowNum,colNum,rowNum*10+colNum))"
        calculate samples
        save workbook as workbook originalName filename outputPath file format Excel XML file format
        set savedName to do shell script ("/usr/bin/basename " & quoted form of outputPath)
        close workbook savedName saving no
        return version
    end tell
end run
