let
    Source = #"Final_Profitability",
    CurrentJobID = Text.Trim(Text.From(#"Current Job ID"{0}[Job ID])),
    Filtered = Table.SelectRows(
        Source,
        each Text.Trim(Text.From([Job ID])) = CurrentJobID
    ),

    // Remove identifiers before unpivot
    RemoveIDColumns = Table.RemoveColumns(Filtered, {"Job ID", "Project"}),

    // Unpivot all remaining columns
    Unpivoted = Table.UnpivotOtherColumns(
        RemoveIDColumns,
        {},
        "Attribute",
        "Value"
    ),

    // Split Attribute into Item + Type
    SplitColumn = Table.SplitColumn(
        Unpivoted,
        "Attribute",
        Splitter.SplitTextByDelimiter(" ", QuoteStyle.Csv),
        {"Item", "Type"}
    )

in
    SplitColumn
