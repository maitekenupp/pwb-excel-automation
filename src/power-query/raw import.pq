let
    FilePath = pSourceFolder,
    FileName = pProfitabilityFile,

    SourceFiles = Folder.Files(FilePath),
    FilterFile = Table.SelectRows(SourceFiles, each [Name] = FileName),

    FileBinary = FilterFile{0}[Content],
    FileModified = FilterFile{0}[Date modified],

    Source = Excel.Workbook(FileBinary, null, true),
    Sheet1_Sheet = Source{[Item="Sheet1", Kind="Sheet"]}[Data],
    #"Promoted Headers" = Table.PromoteHeaders(Sheet1_Sheet, [PromoteAllScalars=true]),

    #"Changed Type" = Table.TransformColumnTypes(
        #"Promoted Headers",
        {
            {"Column1", type any},
            {"Column2", type text},
            {"Column3", type text},
            {"Column4", type any},
            {"Column5", type any},
            {"Name", type text},
            {"Column7", type any},
            {"Item", type text},
            {"Column9", type any},
            {"Qty", Int64.Type},
            {"Column11", type any},
            {"Amount", type number}
        }
    ),

    #"Added Date Modified" = Table.AddColumn(
        #"Changed Type",
        "Date modified",
        each FileModified,
        type datetime
    )

in
    #"Added Date Modified"
