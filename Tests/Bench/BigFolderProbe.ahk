; Temporary: how long reading one folder with many files holds ALTRun (the built-in index)
class BigFolderProbe {
    static Run() {
        for count in [2000, 10000, 30000] {
            root := A_Temp "\big folder " count
            DirCreate(root)
            Loop count
                FileAppend("", root "\" (Mod(A_Index, 3) ? "Report " A_Index ".docx" : "图纸 第" A_Index "版.dwg"))
            options := AppSettings.Feature("FileSearch"), options["ScopeFolders"] := [root], options["UseEverything"] := 0
            Loop 3 {
                gap := {Last: A_TickCount, Max: 0}, tick := ((g) => (g.Max := Max(g.Max, A_TickCount - g.Last), g.Last := A_TickCount)).Bind(gap)
                SetTimer(tick, 10), FileIndex._savePending := false, FileIndex.Rebuild(), start := A_TickCount
                while (FileIndex.Scanning && A_TickCount - start < 30000)
                    Sleep(10)
                SetTimer(tick, 0)
                FileAppend(Format("BIG {} files, run {}: scan {} ms, longest single run {} ms, ALTRun held {} ms, entries {}`n", count, A_Index, A_TickCount - start, Round(FileIndex._longest), gap.Max, FileIndex.Data.Count), "*", "UTF-8")
            }
            start := A_TickCount, n := 0
            Loop Files root "\*", "FD"
                n++
            FileAppend("BIG " count " files: only listing the names " A_TickCount - start " ms`n", "*")
        }
        return 0
    }
}
