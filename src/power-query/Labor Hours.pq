let
    QBFolder = pSourceFolder,
    QBFileName = pLaborFile,

    // Get file metadata
    FolderSource = Folder.Files(QBFolder),
    QBFileRow = Table.SelectRows(FolderSource, each [Name] = QBFileName),
    QBModifiedDate = if Table.RowCount(QBFileRow) > 0 then QBFileRow{0}[Date modified] else null,

    // Read workbook content
    Source = Excel.Workbook(
        File.Contents(QBFolder & QBFileName),
        null,
        true
    ),
    Sheet1_Sheet = Source{[Item="Sheet1", Kind="Sheet"]}[Data],
    #"Promoted Headers" = Table.PromoteHeaders(Sheet1_Sheet, [PromoteAllScalars=true]),

    KeepCols = Table.SelectColumns(#"Promoted Headers", {"Column2", "Column3", "Duration"}),

    RenameCols = Table.RenameColumns(
        KeepCols,
        {
            {"Column2", "JobText"},
            {"Column3", "Description"},
            {"Duration", "HoursRaw"}
        }
    ),

    TrimText = Table.TransformColumns(
        RenameCols,
        {
            {"JobText", each if _ is text then Text.Trim(_) else _, type text},
            {"Description", each if _ is text then Text.Trim(_) else _, type text}
        }
    ),

    FilterRelevantRows = Table.SelectRows(
        TrimText,
        each
            ([Description] <> null and Text.StartsWith(Text.Upper([Description]), "TOTAL LABOR:")) or
            ([JobText] <> null and Text.StartsWith(Text.Upper([JobText]), "TOTAL "))
    ),

    AddJobHeader = Table.AddColumn(
        FilterRelevantRows,
        "JobHeader",
        each
            if [JobText] <> null
                and Text.StartsWith(Text.Upper([JobText]), "TOTAL ")
                and not Text.StartsWith(Text.Upper([JobText]), "TOTAL LABOR:")
            then Text.AfterDelimiter([JobText], "Total ")
            else null,
        type text
    ),

    FillUpJob = Table.FillUp(AddJobHeader, {"JobHeader"}),

    KeepLaborTotals = Table.SelectRows(
        FillUpJob,
        each [Description] <> null and Text.StartsWith(Text.Upper([Description]), "TOTAL LABOR:")
    ),

    AddLaborClassRaw = Table.AddColumn(
        KeepLaborTotals,
        "LaborClassRaw",
        each Text.Upper(Text.Trim(Text.AfterDelimiter([Description], "Total LABOR:"))),
        type text
    ),

    AddHoursDecimal = Table.AddColumn(
        AddLaborClassRaw,
        "HoursDecimal",
        each
            try Duration.TotalHours([HoursRaw])
            otherwise
                try Number.From([HoursRaw]) * 24
                otherwise
                    try
                        let t = Time.From([HoursRaw])
                        in Time.Hour(t) + Time.Minute(t) / 60 + Time.Second(t) / 3600
                    otherwise null,
        type number
    ),

    AddJobID = Table.AddColumn(
        AddHoursDecimal,
        "JobID",
        each
            try
                let
                    afterColon = Text.AfterDelimiter([JobHeader], ":"),
                    trimmed = Text.Trim(afterColon),
                    firstPart = Text.BeforeDelimiter(trimmed, " "),
                    jobID = Text.Select(firstPart, {"0".."9", "."})
                in
                    jobID
            otherwise null,
        type text
    ),

    AddJobName = Table.AddColumn(
        AddJobID,
        "ClientName",
        each try Text.BeforeDelimiter([JobHeader], ":") otherwise [JobHeader],
        type text
    ),

    FixJobID = Table.TransformColumns(
        AddJobName,
        {{"JobID", each Text.Trim(Text.From(_)), type text}}
    ),

    KeepFinalBase = Table.SelectColumns(
        FixJobID,
        {"JobID", "ClientName", "JobHeader", "LaborClassRaw", "HoursDecimal"}
    ),

    Grouped = Table.Group(
        KeepFinalBase,
        {"JobID", "ClientName", "JobHeader", "LaborClassRaw"},
        {
            {"HoursDecimal", each List.Sum(List.RemoveNulls([HoursDecimal])), type number}
        }
    ),

    Pivoted = Table.Pivot(
        Grouped,
        List.Distinct(Grouped[LaborClassRaw]),
        "LaborClassRaw",
        "HoursDecimal",
        List.Sum
    ),

    // Add the same modified date to all rows
    AddModifiedDate = Table.AddColumn(
        Pivoted,
        "QB Modified Date",
        each QBModifiedDate,
        type datetime
    ),

    FixedColumns = {"JobID", "ClientName", "JobHeader", "QB Modified Date"},

    OtherColumns = List.Sort(
        List.RemoveItems(Table.ColumnNames(AddModifiedDate), FixedColumns)
    ),

    Final = Table.ReorderColumns(
        AddModifiedDate,
        List.Combine({FixedColumns, OtherColumns})
    )
in
    Final
