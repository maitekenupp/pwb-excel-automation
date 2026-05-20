let
    Source = #"raw import",

    FixedItems = {
        "01-ALUM",
        "02-ALDOOR",
        "03-GLASS",
        "04-HW-SF",
        "05-STEEL",
        "06-CAULK",
        "07-FST",
        "08-FLASH",
        "09-MANUF",
        "10-HM",
        "11-TIME",
        "12-WOOD",
        "13-HW-SS",
        "14-BATH",
        "15-MISC",
        "16-EXWAR",
        "17-FRT",
        "18-PROF (SHOPS, ENGINEERING, & RELATED)",
        "19-SUBC (SUBCONTRACTED SERVICE / LABOR)",
        "20-RENT (EQUIPMENT RENTAL & RELATED)",
        "21-TRVL (FUEL, PER DIEM, HOTEL & RELATED (NO LABOR!))",
        "OTHER"
    },

    KeepColumns = Table.SelectColumns(Source, {"Name", "Item", "Qty", "Amount", "Date modified"}),

    CleanColumns = Table.TransformColumns(
        KeepColumns,
        {
            {
                "Name",
                each
                    let
                        t = if _ = null then null else Text.Trim(Text.From(_))
                    in
                        if t = null or t = "" then null
                        else if Text.Contains(t, ":") then Text.Trim(Text.AfterDelimiter(t, ":"))
                        else t,
                type text
            },
            {
                "Item",
                each
                    let
                        t = if _ = null then null else Text.Trim(Text.From(_))
                    in
                        if t = null or t = "" then null
                        else if Text.Contains(t, ":") then Text.Trim(Text.AfterDelimiter(t, ":"))
                        else t,
                type text
            }
        }
    ),

    RenameProject = Table.RenameColumns(CleanColumns, {{"Name", "Project"}}),

    AddJobID = Table.AddColumn(
        RenameProject,
        "Job ID",
        each
            let
                p = [Project],
                trimmed = if p = null then null else Text.Trim(p)
            in
                if trimmed = null or trimmed = "" then null
                else if Text.Contains(trimmed, " ") then Text.BeforeDelimiter(trimmed, " ")
                else trimmed,
        type text
    ),

    FilterExistingJobs = Table.NestedJoin(
        AddJobID,
        {"Job ID"},
        #"existing job ids",
        {"Job ID"},
        "JobMatch",
        JoinKind.Inner
    ),

    RemoveJobMatch = Table.RemoveColumns(FilterExistingJobs, {"JobMatch"}),

    FilteredRows = Table.SelectRows(
        RemoveJobMatch,
        each [Project] <> null and [Project] <> "" and [Job ID] <> null and [Job ID] <> ""
    ),

    NormalizeItem = Table.TransformColumns(
        FilteredRows,
        {
            {
                "Item",
                each
                    if _ = null or Text.Trim(Text.From(_)) = "" then "OTHER"
                    else if List.Contains(FixedItems, Text.Trim(Text.From(_))) then Text.Trim(Text.From(_))
                    else "OTHER",
                type text
            }
        }
    ),

    Grouped = Table.Group(
        NormalizeItem,
        {"Job ID", "Project", "Item"},
        {
            {"QtyTotal", each List.Sum(List.RemoveNulls([Qty])), type number},
            {"AmountTotal", each List.Sum(List.RemoveNulls([Amount])), type number},
            {"Last Modified", each List.Max(List.RemoveNulls([Date modified])), type nullable datetime}
        }
    ),

    QtyRows = Table.AddColumn(Grouped, "Attribute", each [Item] & " Qty", type text),
    QtySlim = Table.SelectColumns(QtyRows, {"Job ID", "Project", "Attribute", "QtyTotal"}),
    PivotQty = Table.Pivot(
        QtySlim,
        List.Transform(FixedItems, each _ & " Qty"),
        "Attribute",
        "QtyTotal",
        List.Sum
    ),

    AmountRows = Table.AddColumn(Grouped, "Attribute", each [Item] & " Amount", type text),
    AmountSlim = Table.SelectColumns(AmountRows, {"Job ID", "Project", "Attribute", "AmountTotal"}),
    PivotAmount = Table.Pivot(
        AmountSlim,
        List.Transform(FixedItems, each _ & " Amount"),
        "Attribute",
        "AmountTotal",
        List.Sum
    ),

    LastModifiedTable = Table.Group(
        Grouped,
        {"Job ID", "Project"},
        {
            {"Last Modified", each List.Max(List.RemoveNulls([Last Modified])), type nullable datetime}
        }
    ),

    MergeTables = Table.NestedJoin(
        PivotQty,
        {"Job ID", "Project"},
        PivotAmount,
        {"Job ID", "Project"},
        "AmountTable",
        JoinKind.FullOuter
    ),

    ExpandAmount = Table.ExpandTableColumn(
        MergeTables,
        "AmountTable",
        List.Transform(FixedItems, each _ & " Amount"),
        List.Transform(FixedItems, each _ & " Amount")
    ),

    MergeLastModified = Table.NestedJoin(
        ExpandAmount,
        {"Job ID", "Project"},
        LastModifiedTable,
        {"Job ID", "Project"},
        "ModifiedTable",
        JoinKind.LeftOuter
    ),

    ExpandLastModified = Table.ExpandTableColumn(
        MergeLastModified,
        "ModifiedTable",
        {"Last Modified"},
        {"Last Modified"}
    ),

    AllColumns =
        {"Job ID", "Project"} &
        List.Combine(
            List.Transform(
                FixedItems,
                each { _ & " Qty", _ & " Amount" }
            )
        ) &
        {"Last Modified"},

    EnsureAllColumns = List.Accumulate(
        List.RemoveItems(AllColumns, Table.ColumnNames(ExpandLastModified)),
        ExpandLastModified,
        (state, colName) =>
            if colName = "Job ID" or colName = "Project"
            then Table.AddColumn(state, colName, each null, type text)
            else if colName = "Last Modified"
            then Table.AddColumn(state, colName, each null, type nullable datetime)
            else Table.AddColumn(state, colName, each 0, type number)
    ),

    ReorderedColumns = Table.ReorderColumns(EnsureAllColumns, AllColumns),

    ReplaceNulls = Table.ReplaceValue(
        ReorderedColumns,
        null,
        0,
        Replacer.ReplaceValue,
        List.RemoveItems(AllColumns, {"Job ID", "Project", "Last Modified"})
    )

in
    ReplaceNulls
