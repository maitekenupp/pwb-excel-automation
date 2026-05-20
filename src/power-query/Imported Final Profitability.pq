let
    Source = #"Final Profitability",
    CurrentJobID = Text.Trim(Text.From(#"Current Job ID"{0}[Job ID])),

    Filtered = Table.SelectRows(
        Source,
        each Text.Trim(Text.From([Job ID])) = CurrentJobID
    ),

    LastModified =
        if Table.RowCount(Filtered) = 0
        then null
        else Filtered{0}[Last Modified],

    ActualData =
        if Table.RowCount(Filtered) = 0 then
            null
        else
            let
                RemoveIDColumns = Table.RemoveColumns(
                    Filtered,
                    {"Job ID", "Project"}
                ),

                Unpivoted = Table.UnpivotOtherColumns(
                    RemoveIDColumns,
                    {"Last Modified"},
                    "Attribute",
                    "Value"
                ),

                AddItem = Table.AddColumn(
                    Unpivoted,
                    "Item",
                    each
                        if Text.EndsWith([Attribute], " Qty") then Text.BeforeDelimiter([Attribute], " Qty")
                        else if Text.EndsWith([Attribute], " Amount") then Text.BeforeDelimiter([Attribute], " Amount")
                        else [Attribute],
                    type text
                ),

                AddType = Table.AddColumn(
                    AddItem,
                    "Type",
                    each
                        if Text.EndsWith([Attribute], " Qty") then "Qty"
                        else if Text.EndsWith([Attribute], " Amount") then "Amount"
                        else null,
                    type text
                ),

                RemoveAttribute = Table.RemoveColumns(AddType, {"Attribute"})
            in
                RemoveAttribute,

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

    QtyRows = Table.FromColumns(
        {
            FixedItems,
            List.Repeat({"Qty"}, List.Count(FixedItems)),
            List.Repeat({0}, List.Count(FixedItems)),
            List.Repeat({null}, List.Count(FixedItems))
        },
        {"Item", "Type", "Value", "Last Modified"}
    ),

    AmountRows = Table.FromColumns(
        {
            FixedItems,
            List.Repeat({"Amount"}, List.Count(FixedItems)),
            List.Repeat({0}, List.Count(FixedItems)),
            List.Repeat({null}, List.Count(FixedItems))
        },
        {"Item", "Type", "Value", "Last Modified"}
    ),

    FallbackData = Table.Combine({QtyRows, AmountRows}),

    FinalTable =
        if Table.RowCount(Filtered) = 0
        then FallbackData
        else ActualData,

    #"Sorted Rows" = Table.Sort(FinalTable, {{"Item", Order.Ascending}, {"Type", Order.Descending}}),
    #"Reordered Columns" = Table.ReorderColumns(#"Sorted Rows",{"Item", "Type", "Value", "Last Modified"})

in
    #"Reordered Columns"
