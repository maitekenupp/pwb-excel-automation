let
    Source = Excel.CurrentWorkbook(){[Name="CurrentFilePath"]}[Content],
    FullPath = Source{0}[Column1],

    FileName = Text.BetweenDelimiters(FullPath, "[", "]"),
    FileNameNoExt = Text.BeforeDelimiter(FileName, ".", {0, RelativePosition.FromEnd}),
    TrimmedName = Text.Trim(FileNameNoExt),

    CharList = Text.ToList(TrimmedName),

    LeadingChars = List.FirstN(
        CharList,
        each List.Contains({"0","1","2","3","4","5","6","7","8","9","."}, _)
    ),

    JobID = Text.Combine(LeadingChars, ""),

    Output = #table({"Job ID"}, {{JobID}})
in
    Output
