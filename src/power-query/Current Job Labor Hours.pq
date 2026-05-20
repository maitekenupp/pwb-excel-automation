let
    Source = #"Labor Hours",
    CurrentJobID = Text.Trim(Text.From(#"Current Job ID"{0}[Job ID])),

    FixedLaborClasses = {
        "AAADM - CONSTRUCTION",
        "AAADM - SERVICE",
        "FAB",
        "FAB - CURTAINWALL",
        "FAB - DFH_HDW",
        "FAB - DFH_HMF",
        "FAB - FLASHING",
        "FAB - HEAVY GLASS",
        "FAB - MANUF_ITEMS",
        "FAB - SERVICE JOB",
        "FAB - SF DOORS",
        "FAB - STOREFRONT",
        "INSTALL - CAULK",
        "INSTALL - CURTAINWALL",
        "INSTALL - FLASHING",
        "INSTALL - HEAVY GLASS",
        "INSTALL - MANUF_ITEMS",
        "INSTALL - SERVICE JOB",
        "INSTALL - SF DOORS",
        "INSTALL - STOREFRONT",
        "INSTALL DFH_HDW",
        "INSTALL DFH_HMF",
        "INSTALL/FIELD",
        "MEAS_LOAD_TRVL",
        "MEAS_LOAD_TRVL_DFH",
        "MEAS_LOAD_TRVL_SERVICE",
        "MEASURE",
        "SALARY",
        "SHOP",
        "SHOP - CURTAINWALL",
        "SHOP - DFH_HDW",
        "SHOP - DFH_HMF",
        "SHOP - FLASHING",
        "SHOP - HEAVY GLASS",
        "SHOP - MANUF_ITEMS",
        "SHOP - SERVICE JOB",
        "SHOP - SF DOORS",
        "SHOP - STOREFRONT",
        "SHOP_SHOP_DFH",
        "SHOP_SHOP_SERVICE",
        "SHOP_SHOP_SHOP",
        "TRAVEL/LOAD",
        "TRAVEL/LOAD:TZ=CONSULT/WATER TEST"
    },

    Filtered =
        if CurrentJobID = null or CurrentJobID = "" then
            #table(Table.ColumnNames(Source), {})
        else
            Table.SelectRows(
                Source,
                each Text.Trim(Text.From([JobID])) = CurrentJobID
            ),

    QBModifiedDate =
        if Table.RowCount(Filtered) = 0
        then null
        else Filtered{0}[QB Modified Date],

    Unpivoted =
        if Table.RowCount(Filtered) = 0 then
            #table({"Labor Class", "Hours"}, {})
        else
            let
                UnpivotBase = Table.UnpivotOtherColumns(
                    Filtered,
                    {"JobID", "ClientName", "JobHeader", "QB Modified Date"},
                    "Labor Class",
                    "Hours"
                ),
                KeepColumns = Table.SelectColumns(UnpivotBase, {"Labor Class", "Hours"}),
                Grouped = Table.Group(
                    KeepColumns,
                    {"Labor Class"},
                    {
                        {"Hours", each List.Sum(List.RemoveNulls([Hours])), type number}
                    }
                )
            in
                Grouped,

    FixedBase = Table.FromColumns(
        {FixedLaborClasses},
        {"Labor Class"}
    ),

    MergeFixed = Table.NestedJoin(
        FixedBase,
        {"Labor Class"},
        Unpivoted,
        {"Labor Class"},
        "Matched",
        JoinKind.LeftOuter
    ),

    ExpandMatched = Table.ExpandTableColumn(
        MergeFixed,
        "Matched",
        {"Hours"},
        {"Hours"}
    ),

    ReplaceNullHours = Table.ReplaceValue(
        ExpandMatched,
        null,
        0,
        Replacer.ReplaceValue,
        {"Hours"}
    ),

    AddModifiedDate = Table.AddColumn(
        ReplaceNullHours,
        "QB Modified Date",
        each QBModifiedDate,
        type datetime
    )

in
    AddModifiedDate
