on run argv
    if (count of argv) is not 1 then error "需要指定一个 DOCX 文件路径"
    set inputFile to POSIX file (item 1 of argv) as alias
    tell application "Microsoft Word"
        set openCount to count of documents
        repeat with documentIndex from 1 to openCount
            set openDocument to document documentIndex
            if ((full name of openDocument) as alias) is inputFile then error ("文件已在 Word 打开，请先保存并关闭：" & (item 1 of argv))
        end repeat
        open inputFile
        set reportDocument to active document
        try
            set changedCount to 0
            set fieldCount to count of fields of reportDocument
            repeat with passNumber from 1 to 2
                repeat with fieldIndex from 1 to fieldCount
                    set currentField to field fieldIndex of reportDocument
                    set fieldText to content of field code of currentField
                    if fieldText contains "SEQ ReportChapter" or fieldText contains "SEQ 图" or fieldText contains "SEQ 表" or fieldText contains "REF _Report" then
                        set success to update field currentField
                        if success is false then error ("Word 未能更新域：" & fieldText)
                        set changedCount to changedCount + 1
                    end if
                end repeat
            end repeat
            if changedCount is 0 then error "未找到本工具生成的章节、图表或引用域"
            save reportDocument
            close reportDocument saving yes
        on error errorMessage number errorNumber
            close reportDocument saving no
            error errorMessage number errorNumber
        end try
    end tell
    return "已更新 " & changedCount & " 个域；目录需在 Word 中手动更新。"
end run
