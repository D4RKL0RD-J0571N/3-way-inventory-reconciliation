using Acr.Core.Models;
using Acr.Infrastructure.Receiving;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace Acr.Tests.Infrastructure;

public sealed class SupplierPackingListTests : IDisposable
{
    private readonly string _tempRoot;

    public SupplierPackingListTests()
    {
        _tempRoot = Path.Combine(Path.GetTempPath(), $"AcrPlTests_{Guid.NewGuid():N}");
        Directory.CreateDirectory(_tempRoot);
    }

    public void Dispose()
    {
        try
        {
            if (Directory.Exists(_tempRoot))
                Directory.Delete(_tempRoot, recursive: true);
        }
        catch (IOException) { }
        catch (UnauthorizedAccessException) { }
    }

    [Fact]
    public void Read_ExcelWithQtyPerCartonAndTotalQty_SelectsTotalQtyAndColor()
    {
        string path = Path.Combine(_tempRoot, "pl_total_qty.xlsx");
        using (SpreadsheetDocument doc = SpreadsheetDocument.Create(path, SpreadsheetDocumentType.Workbook))
        {
            WorkbookPart wbPart = doc.AddWorkbookPart();
            wbPart.Workbook = new Workbook();
            WorksheetPart wsPart = wbPart.AddNewPart<WorksheetPart>();
            var sd = new SheetData();
            wsPart.Worksheet = new Worksheet(sd);
            Sheets sheets = wbPart.Workbook.AppendChild(new Sheets());
            sheets.AppendChild(new Sheet { Id = wbPart.GetIdOfPart(wsPart), SheetId = 1, Name = "Packing List" });

            sd.AppendChild(MakeRow(1, ["CENTRE ZONE LTD."]));
            sd.AppendChild(MakeRow(11, ["CTN NO.", "STYLE NO", "DESCRIPTION OF GOODS", "COLOR", "TOTAL CTNS", "QTY/CTN (PCS)", "TOTAL QTY ( PCS )", "QTY ( doz)"]));
            sd.AppendChild(MakeRow(14, ["18-35", "24C02-02-600", "MENS SHIRT", "BEIGE", "18", "48", "864", "72"]));
            sd.AppendChild(MakeRow(19, ["49-62", "24C03-12-05", "MENS PLUS SHIRT", "NAVY", "14", "48", "672", "56"]));
            sd.AppendChild(MakeRow(20, ["63", "24C03-12-05", "MENS PLUS SHIRT", "NAVY", "1", "24", "24", "2"]));
            sd.AppendChild(MakeRow(21, ["1-14", "24C03-12-05", "MENS PLUS SHIRT", "BLANCO", "14", "48", "672", "56"]));
            wbPart.Workbook.Save();
        }

        IReadOnlyList<SupplierPackingListRow> rows = SupplierPackingListReader.Read(path);

        Assert.Equal(4, rows.Count);
        Assert.Equal("24C02-02-600", rows[0].MaterialCode);
        Assert.Equal("BEIGE", rows[0].Color);
        Assert.Equal(864, rows[0].Units);
        Assert.Equal(18, rows[0].Cartons);
        Assert.Equal(672, rows[1].Units);
        Assert.Equal(24, rows[2].Units);
    }

    [Fact]
    public void Read_CsvPackingList_ExtractsTotalUnitsCartonsAndColor()
    {
        string path = Path.Combine(_tempRoot, "pl_export.csv");
        File.WriteAllText(path,
            "CENTRE ZONE LTD.,,,,,,,\n" +
            "CTN NO.,STYLE NO,DESCRIPTION OF GOODS,COLOR,TOTAL CTNS,QTY/CTN (PCS),TOTAL QTY ( PCS )\n" +
            "18-35,24C02-02-600,MENS SHIRT,BEIGE,18,48,864\n" +
            "SUB,,,,18,,864\n");

        IReadOnlyList<SupplierPackingListRow> rows = SupplierPackingListReader.Read(path);

        Assert.Single(rows);
        Assert.Equal("24C02-02-600", rows[0].MaterialCode);
        Assert.Equal("BEIGE", rows[0].Color);
        Assert.Equal(864, rows[0].Units);
        Assert.Equal(18, rows[0].Cartons);
    }

    [Fact]
    public void MatchRows_SharedVendorMaterial_SeparatesColorsAggregatesSplitCartonsAndResolvesDisambiguatedVariants()
    {
        var supplierRows = new List<SupplierPackingListRow>
        {
            new("24C03-12-05", "MENS PLUS SHIRT", 672, 14, "PL!19", "raw", 1.0, "NAVY"),
            new("24C03-12-05", "MENS PLUS SHIRT", 24, 1, "PL!20", "raw", 1.0, "NAVY"),
            new("24C03-12-05", "MENS PLUS SHIRT", 672, 14, "PL!21", "raw", 1.0, "BLANCO"),
            new("26C02-02-98", "MENS SHIRT", 576, 12, "PL!66", "raw", 1.0, "BROWN"),
            new("26C02-02-98", "MENS SHIRT", 576, 12, "PL!67", "raw", 1.0, "WINE"),
            // Genuine tie: two blue variants with identical units on same style
            new("C02-03-72", "MENS POLO SHIRT", 2016, 42, "PL!35", "raw", 1.0, "NAVY BLAZER"),
            new("C02-03-72", "MENS POLO SHIRT", 2016, 42, "PL!38", "raw", 1.0, "INFINTIY")
        };

        var declaredItems = new List<DeclaredItem>
        {
            new() { MaterialCode = "1427075", VendorMaterial = "24C03-12-05", Description = "PP 1427063 CAB CAMISA MC AZUL NAVY", DeclaredUnits = 696 },
            new() { MaterialCode = "1427076", VendorMaterial = "24C03-12-05", Description = "PP 1427063 CAB CAMISA MC BLANCO", DeclaredUnits = 672 },
            new() { MaterialCode = "1454001", VendorMaterial = "26C02-02-98", Description = "CAB 1453161 CAMISA ML CAFE", DeclaredUnits = 576 },
            new() { MaterialCode = "1454002", VendorMaterial = "26C02-02-98", Description = "CAB 1453161 CAMISA ML VINO", DeclaredUnits = 576 },
            new() { MaterialCode = "1423633", VendorMaterial = "C02-03-72", Description = "PP 1281855 CAB CAMISA POLO PIQUE MC AZUL", DeclaredUnits = 2016 },
            new() { MaterialCode = "1446894", VendorMaterial = "C02-03-72", Description = "CAB 1281855 CAMISA POLO PIQUE MC AZUL", DeclaredUnits = 2016 }
        };

        IReadOnlyList<MatchedSupplierPackingListGroup> matched =
            SupplierPackingListMatcher.MatchRows(supplierRows, declaredItems);

        Assert.Equal(6, matched.Count);

        MatchedSupplierPackingListGroup navy = matched.Single(m => m.SupplierCode == "24C03-12-05" && m.Color == "NAVY");
        Assert.Equal(696, navy.Units);
        Assert.Equal(15, navy.Cartons);
        Assert.Equal("1427075", navy.TargetMaterialCode);
        Assert.True(navy.AutoAcceptUnits);

        MatchedSupplierPackingListGroup blanco = matched.Single(m => m.SupplierCode == "24C03-12-05" && m.Color == "BLANCO");
        Assert.Equal("1427076", blanco.TargetMaterialCode);

        MatchedSupplierPackingListGroup brown = matched.Single(m => m.SupplierCode == "26C02-02-98" && m.Color == "BROWN");
        Assert.Equal("1454001", brown.TargetMaterialCode);

        MatchedSupplierPackingListGroup wine = matched.Single(m => m.SupplierCode == "26C02-02-98" && m.Color == "WINE");
        Assert.Equal("1454002", wine.TargetMaterialCode);

        MatchedSupplierPackingListGroup navyBlazer = matched.Single(m => m.SupplierCode == "C02-03-72" && m.Color == "NAVY BLAZER");
        Assert.Equal("", navyBlazer.TargetMaterialCode);
        Assert.Equal("MAT. PROVEEDOR ambiguo", navyBlazer.MatchType);
        Assert.False(navyBlazer.AutoAcceptUnits);
        Assert.Contains("1423633", navyBlazer.SuggestedMaterialCode);
        Assert.Contains("1446894", navyBlazer.SuggestedMaterialCode);
    }

    [Fact]
    public void Pipeline_DuplicatePoAndQcRowsWithOverride_DoesNotThrowOrDoubleCount()
    {
        string qcPath = Path.Combine(_tempRoot, "dup_qc.xlsx");
        using (SpreadsheetDocument doc = SpreadsheetDocument.Create(qcPath, SpreadsheetDocumentType.Workbook))
        {
            WorkbookPart wbPart = doc.AddWorkbookPart();
            wbPart.Workbook = new Workbook();
            WorksheetPart wsPart = wbPart.AddNewPart<WorksheetPart>();
            var sd = new SheetData();
            wsPart.Worksheet = new Worksheet(sd);
            wbPart.Workbook.AppendChild(new Sheets()).AppendChild(new Sheet { Id = wbPart.GetIdOfPart(wsPart), SheetId = 1, Name = "CONTROL DATA" });
            sd.AppendChild(MakeRow(3, ["CONTENEDOR", "IMP-910"]));
            sd.AppendChild(MakeRow(5, ["TARIMA", "MAT. PROVEEDOR", "MATERIAL", "UM", "BULTOS ENTEROS", "UNIDADES POR BULTO", "TOTAL DE BULTOS", "TOTAL DE UNIDADES"]));
            sd.AppendChild(MakeRow(6, ["1", "V910", "1423606", "PRK", "10", "48", "10", "480"]));
            sd.AppendChild(MakeRow(7, ["2", "V910", "1423606", "PRK", "5", "48", "5", "240"]));
            wbPart.Workbook.Save();
        }

        string clPath = Path.Combine(_tempRoot, "dup_cierre.xlsx");
        using (SpreadsheetDocument doc = SpreadsheetDocument.Create(clPath, SpreadsheetDocumentType.Workbook))
        {
            WorkbookPart wbPart = doc.AddWorkbookPart();
            wbPart.Workbook = new Workbook();
            WorksheetPart wsPart = wbPart.AddNewPart<WorksheetPart>();
            var sd = new SheetData();
            wsPart.Worksheet = new Worksheet(sd);
            wbPart.Workbook.AppendChild(new Sheets()).AppendChild(new Sheet { Id = wbPart.GetIdOfPart(wsPart), SheetId = 1, Name = "CIERRE RECEP" });
            sd.AppendChild(MakeRow(1, ["CONTENEDOR", "IMP-910"]));
            var h = new Row { RowIndex = 12 };
            h.AppendChild(new Cell { CellReference = "D12", DataType = CellValues.InlineString, InlineString = new InlineString(new Text("MAT. PROVEEDOR")) });
            h.AppendChild(new Cell { CellReference = "E12", DataType = CellValues.InlineString, InlineString = new InlineString(new Text("MATERIAL")) });
            h.AppendChild(new Cell { CellReference = "G12", DataType = CellValues.InlineString, InlineString = new InlineString(new Text("CANTIDAD PEDIDO 41")) });
            sd.AppendChild(h);
            foreach (uint rIdx in new uint[] { 13, 14 })
            {
                var r = new Row { RowIndex = rIdx };
                r.AppendChild(new Cell { CellReference = $"D{rIdx}", DataType = CellValues.InlineString, InlineString = new InlineString(new Text("V910")) });
                r.AppendChild(new Cell { CellReference = $"E{rIdx}", DataType = CellValues.InlineString, InlineString = new InlineString(new Text("1423606")) });
                r.AppendChild(new Cell { CellReference = $"G{rIdx}", DataType = CellValues.Number, CellValue = new CellValue("360") });
                sd.AppendChild(r);
            }
            wbPart.Workbook.Save();
        }

        var result = ReceivingPipeline.Execute(new ReceivingPipelineOptions
        {
            QcFilePath = qcPath,
            ClosureTemplatePath = clPath,
            SupplierPackingListOverrides = new Dictionary<string, SupplierPackingListOverride>(StringComparer.OrdinalIgnoreCase)
            {
                ["1423606"] = new(720, 15, "pl.xlsx", "PL!1", "PL!1")
            }
        });

        DiscrepancyItem item = Assert.Single(result.Comparison.Items);
        Assert.Equal(720, item.DeclaredUnits);
        Assert.Equal(720, item.PhysicalUnits);
        Assert.Equal(720, item.PackingListUnits);
        Assert.Equal(15, item.DeclaredCartons);
        Assert.Equal(15, item.PhysicalCartons);
    }

    [Fact]
    public void MatchRowsAndAllocate_MultiTargetRow_ResolvesCombinedSubsetAndAllocatesLooseVariantCartons()
    {
        var supplierRows = new List<SupplierPackingListRow>
        {
            new("26C03-02-32", "MENS PLUS SHIRT", 414, 9, "PL!69", "raw", 1.0, "BROWN"),
            new("26C03-02-32", "MENS PLUS SHIRT", 432, 9, "PL!71", "raw", 1.0, "WINE")
        };

        var declaredItems = new List<DeclaredItem>
        {
            new() { MaterialCode = "1453179", VendorMaterial = "26C03-02-32", Description = "CAB 1453139 CAMISA ML CAFE", DeclaredUnits = 408, Uom = "PRK" },
            new() { MaterialCode = "1453139001", VendorMaterial = "26C03-02-32", Description = "CAMISA ML, Cafe, 2XL", DeclaredUnits = 6, Uom = "UN" },
            new() { MaterialCode = "1453180", VendorMaterial = "26C03-02-32", Description = "CAB 1453139 CAMISA ML VINO", DeclaredUnits = 432, Uom = "PRK" }
        };

        IReadOnlyList<MatchedSupplierPackingListGroup> matched =
            SupplierPackingListMatcher.MatchRows(supplierRows, declaredItems);

        MatchedSupplierPackingListGroup brown = matched.Single(m => m.Color == "BROWN");
        Assert.Equal("MAT. PROVEEDOR (Multi)", brown.MatchType);
        Assert.True(brown.AutoAcceptUnits);

        IReadOnlyList<string> parsed = SupplierPackingListMatcher.ParseTargetMaterialCodes(brown.TargetMaterialCode);
        Assert.Equal(["1453179", "1453139001"], parsed);

        IReadOnlyDictionary<string, DeclaredItem> declMap = SupplierPackingListMatcher.BuildAggregatedDeclaredMap(declaredItems);
        IReadOnlyDictionary<string, (int? Units, int? Cartons)> allocated =
            SupplierPackingListMatcher.AllocateAcrossTargets(parsed, brown.Units, brown.Cartons, declMap);

        Assert.Equal((408, 9), allocated["1453179"]);
        Assert.Equal((6, 0), allocated["1453139001"]);
    }

    [Fact]
    public void MatchRows_EqualUnitSharedVendor_DisambiguatesIronGrisAndForestDragonflyTealTurq()
    {
        var supplierRows = new List<SupplierPackingListRow>
        {
            new("C02-03-72", "MENS POLO SHIRT", 1008, 21, "PL!39", "raw", 1.0, "IRON"),
            new("C02-03-72", "MENS POLO SHIRT", 1008, 21, "PL!41", "raw", 1.0, "CASLEROCK"),
            new("C02-03-72", "MENS POLO SHIRT", 1200, 25, "PL!43", "raw", 1.0, "FOREST BIOME"),
            new("C02-03-72", "MENS POLO SHIRT", 1200, 25, "PL!45", "raw", 1.0, "DRAGONFLY"),
            new("C03-03-72", "MENS PLUS POLO SHIRT", 1392, 29, "PL!55", "raw", 1.0, "DRAGONFLY")
        };

        var declaredItems = new List<DeclaredItem>
        {
            new() { MaterialCode = "1434036", VendorMaterial = "C02-03-72", Description = "PP 1281855 CAB CAMISA POLO PIQUE MC GRIS", DeclaredUnits = 1008 },
            new() { MaterialCode = "1453754", VendorMaterial = "C02-03-72", Description = "CAB 1281855 CAMISA POLO PIQUE MC CAFE", DeclaredUnits = 1008 },
            new() { MaterialCode = "1423636", VendorMaterial = "C02-03-72", Description = "PP 1281855 CAB CAMISA POLO PIQUE MC TEAL", DeclaredUnits = 1200 },
            new() { MaterialCode = "1434038", VendorMaterial = "C02-03-72", Description = "PP 1281855 CAB CAMISA POLO PIQUE MC TURQ", DeclaredUnits = 1200 },
            new() { MaterialCode = "1423614", VendorMaterial = "C03-03-72", Description = "PP 1281856 CAB CAMISA POLO PIQUE MC TEAL", DeclaredUnits = 1392 },
            new() { MaterialCode = "1423610", VendorMaterial = "C03-03-72", Description = "PP 1281856 CAB CAMISA POLO PIQUE MC BEIG", DeclaredUnits = 1392 }
        };

        IReadOnlyList<MatchedSupplierPackingListGroup> matched =
            SupplierPackingListMatcher.MatchRows(supplierRows, declaredItems);

        Assert.Equal("1434036", matched.Single(m => m.SupplierCode == "C02-03-72" && m.Color == "CASLEROCK").TargetMaterialCode);
        Assert.Equal("1453754", matched.Single(m => m.SupplierCode == "C02-03-72" && m.Color == "IRON").TargetMaterialCode);
        Assert.Equal("1423636", matched.Single(m => m.SupplierCode == "C02-03-72" && m.Color == "FOREST BIOME").TargetMaterialCode);
        Assert.Equal("1434038", matched.Single(m => m.SupplierCode == "C02-03-72" && m.Color == "DRAGONFLY").TargetMaterialCode);
        Assert.Equal("1423614", matched.Single(m => m.SupplierCode == "C03-03-72" && m.Color == "DRAGONFLY").TargetMaterialCode);
    }

    [Fact]
    public void Execute_PreservesCierreRecepRowOrderInComparisonAndStripsWhenTenDigitSkuAtBottom()
    {
        string qcPath = Path.Combine(_tempRoot, "order_qc.xlsx");
        using (SpreadsheetDocument doc = SpreadsheetDocument.Create(qcPath, SpreadsheetDocumentType.Workbook))
        {
            WorkbookPart wbPart = doc.AddWorkbookPart();
            wbPart.Workbook = new Workbook();
            WorksheetPart wsPart = wbPart.AddNewPart<WorksheetPart>();
            var sd = new SheetData();
            wsPart.Worksheet = new Worksheet(sd);
            wbPart.Workbook.AppendChild(new Sheets()).AppendChild(new Sheet { Id = wbPart.GetIdOfPart(wsPart), SheetId = 1, Name = "CONTROL DATA" });
            sd.AppendChild(MakeRow(5, ["Pallet", "MAT. PROV", "MATERIAL", "UOM", "BULTOS", "U/B", "TOTAL BULTOS", "TOTAL UNIDADES"]));
            sd.AppendChild(MakeRow(6, ["1", "26C03-02-32", "1453179", "PRK", "9", "48", "9", "432"]));
            sd.AppendChild(MakeRow(7, ["2", "24C03-02-279", "1462680", "PRK", "9", "48", "9", "432"]));
            sd.AppendChild(MakeRow(8, ["3", "26C03-02-32", "1453139001", "UN", "0", "1", "0", "6"]));
            wbPart.Workbook.Save();
        }

        string clPath = Path.Combine(_tempRoot, "order_cierre.xlsx");
        using (SpreadsheetDocument doc = SpreadsheetDocument.Create(clPath, SpreadsheetDocumentType.Workbook))
        {
            WorkbookPart wbPart = doc.AddWorkbookPart();
            wbPart.Workbook = new Workbook();
            WorksheetPart wsPart = wbPart.AddNewPart<WorksheetPart>();
            var sd = new SheetData();
            wsPart.Worksheet = new Worksheet(sd);
            wbPart.Workbook.AppendChild(new Sheets()).AppendChild(new Sheet { Id = wbPart.GetIdOfPart(wsPart), SheetId = 1, Name = "CIERRE RECEP" });
            sd.AppendChild(MakeRow(1, ["CONTENEDOR", "IMP-290"]));
            var h = new Row { RowIndex = 12 };
            h.AppendChild(new Cell { CellReference = "D12", DataType = CellValues.InlineString, InlineString = new InlineString(new Text("MAT. PROVEEDOR")) });
            h.AppendChild(new Cell { CellReference = "E12", DataType = CellValues.InlineString, InlineString = new InlineString(new Text("MATERIAL")) });
            h.AppendChild(new Cell { CellReference = "G12", DataType = CellValues.InlineString, InlineString = new InlineString(new Text("CANTIDAD PEDIDO 41")) });
            sd.AppendChild(h);

            (uint Row, string Vendor, string Sap, string Qty)[] rows =
            [
                (13, "26C03-02-32", "1453179", "408"),
                (14, "24C03-02-279", "1462680", "432"),
                (15, "26C03-02-32", "1453139001", "6")
            ];
            foreach ((uint rIdx, string vendor, string sap, string qty) in rows)
            {
                var r = new Row { RowIndex = rIdx };
                r.AppendChild(new Cell { CellReference = $"D{rIdx}", DataType = CellValues.InlineString, InlineString = new InlineString(new Text(vendor)) });
                r.AppendChild(new Cell { CellReference = $"E{rIdx}", DataType = CellValues.InlineString, InlineString = new InlineString(new Text(sap)) });
                r.AppendChild(new Cell { CellReference = $"G{rIdx}", DataType = CellValues.Number, CellValue = new CellValue(qty) });
                sd.AppendChild(r);
            }
            wbPart.Workbook.Save();
        }

        ReceivingPipelineResult result = ReceivingPipeline.Execute(new ReceivingPipelineOptions
        {
            QcFilePath = qcPath,
            ClosureTemplatePath = clPath
        });

        Assert.Equal(["1453179", "1462680", "1453139001"], result.Comparison.Items.Select(i => i.MaterialCode).ToArray());
        Assert.Equal(["1453179", "1462680", "1453139001"], result.BultosItems.Select(i => i.MaterialCode).ToArray());
    }

    [Fact]
    public void Read_NingboTopwinCartonNos_ExtractsCartonsAndStillRejectsCtnNoRange()
    {
        string path = Path.Combine(_tempRoot, "ningbo_carton_nos.xlsx");
        using (SpreadsheetDocument doc = SpreadsheetDocument.Create(path, SpreadsheetDocumentType.Workbook))
        {
            WorkbookPart wbPart = doc.AddWorkbookPart();
            wbPart.Workbook = new Workbook();
            WorksheetPart wsPart = wbPart.AddNewPart<WorksheetPart>();
            var sd = new SheetData();
            wsPart.Worksheet = new Worksheet(sd);
            wbPart.Workbook.AppendChild(new Sheets()).AppendChild(new Sheet { Id = wbPart.GetIdOfPart(wsPart), SheetId = 1, Name = "Packing List" });

            sd.AppendChild(MakeRow(1, ["NINGBO TOPWIN CO.,LTD"]));
            sd.AppendChild(MakeRow(15, ["Shipping Marks", "Item", "Description", "Quantity", "", "Carton Nos.", "Gross Weight"]));
            sd.AppendChild(MakeRow(20, ["N/M", "AL694", "BB VASO CON BOQUILLA SUAVE", "960", "pc", "10", "120"]));
            sd.AppendChild(MakeRow(21, ["N/M", "G617", "CORTA UÑA", "1200", "set", "2", "54"]));
            sd.AppendChild(MakeRow(22, ["", "", "Total:", "", "12", "12", "174"]));
            wbPart.Workbook.Save();
        }

        IReadOnlyList<SupplierPackingListRow> rows = SupplierPackingListReader.Read(path);

        Assert.Equal(2, rows.Count);
        Assert.Equal("AL694", rows[0].MaterialCode);
        Assert.Equal(10, rows[0].Cartons);
        Assert.Equal("G617", rows[1].MaterialCode);
        Assert.Equal(2, rows[1].Cartons);

        string rangeCsv = Path.Combine(_tempRoot, "ctn_range.csv");
        File.WriteAllText(rangeCsv,
            "Carton Nos.,Item,Description,Quantity,TOTAL CTNS\n" +
            "18-35,AL694,BB VASO,960,18\n");

        IReadOnlyList<SupplierPackingListRow> rangeRows = SupplierPackingListReader.Read(rangeCsv);
        Assert.Single(rangeRows);
        Assert.Equal(18, rangeRows[0].Cartons);
    }

    [Fact]
    public void Read_ExcelBlankItemRow_EnrichesCodeFromSiblingInvoiceSheet()
    {
        string path = Path.Combine(_tempRoot, "blank_item_enrichment.xlsx");
        using (SpreadsheetDocument doc = SpreadsheetDocument.Create(path, SpreadsheetDocumentType.Workbook))
        {
            WorkbookPart wbPart = doc.AddWorkbookPart();
            wbPart.Workbook = new Workbook();
            Sheets sheets = wbPart.Workbook.AppendChild(new Sheets());

            WorksheetPart plPart = wbPart.AddNewPart<WorksheetPart>();
            var plSd = new SheetData();
            plPart.Worksheet = new Worksheet(plSd);
            sheets.AppendChild(new Sheet { Id = wbPart.GetIdOfPart(plPart), SheetId = 1, Name = "Packing List" });
            plSd.AppendChild(MakeRow(15, ["Shipping Marks", "Item", "Description", "Quantity", "", "Carton Nos."]));
            plSd.AppendChild(MakeRow(20, ["", "", "ARENA PARA GATO 4 KG LAVANDA", "2156", "PCS", "539"]));

            WorksheetPart invPart = wbPart.AddNewPart<WorksheetPart>();
            var invSd = new SheetData();
            invPart.Worksheet = new Worksheet(invSd);
            sheets.AppendChild(new Sheet { Id = wbPart.GetIdOfPart(invPart), SheetId = 2, Name = "Commercial Invoice" });
            invSd.AppendChild(MakeRow(15, ["Shipping Marks", "Item", "Description", "Quantity", "", "Unite Price@"]));
            invSd.AppendChild(MakeRow(20, ["", "TN-005", "ARENA PARA GATO 4 KG LAVANDA", "2156", "PCS", "0.97"]));

            wbPart.Workbook.Save();
        }

        IReadOnlyList<SupplierPackingListRow> rows = SupplierPackingListReader.Read(path);

        SupplierPackingListRow row = Assert.Single(rows);
        Assert.Equal("TN-005", row.MaterialCode);
        Assert.Equal(2156, row.Units);
        Assert.Equal(539, row.Cartons);
    }

    [Fact]
    public void MatchRows_BlankSupplierCode_MatchesUniqueDescriptionAndExactUnits()
    {
        var supplierRows = new List<SupplierPackingListRow>
        {
            new("", "ARENA PARA GATO 4 KG LAVANDA", 2156, 539, "PL!126", "raw")
        };
        var declaredItems = new List<DeclaredItem>
        {
            new() { MaterialCode = "5021627", VendorMaterial = "TN-005", Description = "ARENA PARA GATO 4 KG LAVANDA", DeclaredUnits = 2156 }
        };

        IReadOnlyList<MatchedSupplierPackingListGroup> matched =
            SupplierPackingListMatcher.MatchRows(supplierRows, declaredItems);

        MatchedSupplierPackingListGroup group = Assert.Single(matched);
        Assert.Equal("5021627", group.TargetMaterialCode);
        Assert.Equal("Descripción + Cant.", group.MatchType);
        Assert.True(group.AutoAcceptUnits);
        Assert.True(group.AutoAcceptCartons);
    }

    [Fact]
    public void MatchRows_PrefixSplitVendorCode_MatchesMultipleClosureTargetsAndSplitsCartons()
    {
        var supplierRows = new List<SupplierPackingListRow>
        {
            new("2604-EC915", "LIMA PARA UNAS", 4000, 4, "PL!24", "raw")
        };
        var declaredItems = new List<DeclaredItem>
        {
            new() { MaterialCode = "1462409", VendorMaterial = "2604-EC915-1", Description = "LIMA PARA UNAS", DeclaredUnits = 2000 },
            new() { MaterialCode = "1462410", VendorMaterial = "2604-EC915-2", Description = "LIMA PARA UNAS", DeclaredUnits = 2000 }
        };

        IReadOnlyList<MatchedSupplierPackingListGroup> matched =
            SupplierPackingListMatcher.MatchRows(supplierRows, declaredItems);

        MatchedSupplierPackingListGroup group = Assert.Single(matched);
        Assert.Equal("MAT. PROVEEDOR (Multi prefijo)", group.MatchType);
        Assert.True(group.AutoAcceptUnits);
        Assert.True(group.AutoAcceptCartons);

        IReadOnlyList<string> parsed = SupplierPackingListMatcher.ParseTargetMaterialCodes(group.TargetMaterialCode);
        Assert.Equal(["1462409", "1462410"], parsed);

        IReadOnlyDictionary<string, DeclaredItem> declMap = SupplierPackingListMatcher.BuildAggregatedDeclaredMap(declaredItems);
        IReadOnlyDictionary<string, (int? Units, int? Cartons)> allocated =
            SupplierPackingListMatcher.AllocateAcrossTargets(parsed, group.Units, group.Cartons, declMap);

        Assert.Equal((2000, 2), allocated["1462409"]);
        Assert.Equal((2000, 2), allocated["1462410"]);
    }

    [Fact]
    public void ReadMany_CombinesMultiplePackingListFilesAndPrefixesSourceLocation()
    {
        string pathA = Path.Combine(_tempRoot, "pl_30A.csv");
        string pathB = Path.Combine(_tempRoot, "pl_30B.csv");
        File.WriteAllText(pathA, "Item,Description,Quantity,Carton Nos.\nAL694,BB VASO,960,10\n");
        File.WriteAllText(pathB, "Item,Description,Quantity,Carton Nos.\nG617,CORTA UNA,1200,2\n");

        IReadOnlyList<string> paths = SupplierPackingListReader.ParseFilePaths($"\"{pathA}\"; {pathB}");
        Assert.Equal(2, paths.Count);

        IReadOnlyList<SupplierPackingListRow> combined = SupplierPackingListReader.ReadMany(paths);

        Assert.Equal(2, combined.Count);
        Assert.StartsWith("pl_30A.csv | ", combined[0].SourceLocation);
        Assert.StartsWith("pl_30B.csv | ", combined[1].SourceLocation);
    }

    private static Row MakeRow(uint rowIndex, string[] values)
    {
        var row = new Row { RowIndex = rowIndex };
        for (int i = 0; i < values.Length; i++)
        {
            string col = ((char)('A' + i)).ToString();
            row.AppendChild(new Cell
            {
                CellReference = $"{col}{rowIndex}",
                DataType = CellValues.InlineString,
                InlineString = new InlineString(new Text(values[i]))
            });
        }
        return row;
    }
}
