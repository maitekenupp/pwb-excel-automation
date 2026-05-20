let
    Source = Folder.Contents(pJobsFolder),
    KeepFoldersOnly = Table.SelectRows(Source, each [Attributes]?[Directory]? = true),
    KeepNameOnly = Table.SelectColumns(KeepFoldersOnly, {"Name"}),
    AddJobID = Table.AddColumn(
        KeepNameOnly,
        "Job ID",
        each
            let
                folderName = Text.Trim([Name])
            in
                if folderName = "" then null
                else if Text.Contains(folderName, " - ") then Text.BeforeDelimiter(folderName, " - ")
                else folderName,
        type text
    ),
    KeepValidIDs = Table.SelectRows(AddJobID, each [Job ID] <> null and [Job ID] <> ""),
    DistinctIDs = Table.Distinct(Table.SelectColumns(KeepValidIDs, {"Job ID"})),
    SortedRows = Table.Sort(DistinctIDs, {{"Job ID", Order.Ascending}})
in
    SortedRows
