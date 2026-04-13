let
    Source = Excel.CurrentWorkbook(){[Name="CurrentFilePath"]}[Content],
    FullPath = Source{0}[Column1],
    FileName = Text.AfterDelimiter(FullPath, "\", {0, RelativePosition.FromEnd}),
    FileNameNoExt = Text.BeforeDelimiter(FileName, ".", {0, RelativePosition.FromEnd}),
    TrimmedName = Text.Trim(FileNameNoExt),
    JobID = 
        if Text.Contains(TrimmedName, " - ") then Text.BeforeDelimiter(TrimmedName, " - ")
        else if Text.Contains(TrimmedName, " ") then Text.BeforeDelimiter(TrimmedName, " ")
        else TrimmedName,
    Output = #table({"Job ID"}, {{JobID}})
in
    Output
