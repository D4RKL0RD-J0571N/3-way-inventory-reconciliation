using System.Text.RegularExpressions;
using Acr.Core.Models;
using Acr.Core.Services;
using Acr.Infrastructure.Excel;
using Acr.Infrastructure.Reporting;
using Acr.Infrastructure.Safety;

namespace Acr.Infrastructure.Receiving;

/// <summary>
/// Configuration options controlling a single end-to-end receiving reconciliation execution.
/// </summary>
public sealed record ReceivingPipelineOptions
{
    /// <summary>Path to the Quality Control (<c>CONTROL DATA</c>) workbook (optional when running in blind receiving mode).</summary>
    public string QcFilePath { get; init; } = "";

    /// <summary>Path to the closure template (<c>CIERRE RECEP</c>) workbook.</summary>
    public required string ClosureTemplatePath { get; init; }

    /// <summary>Optional operator-reviewed Packing List overrides keyed by normalized SAP material code.</summary>
    public IReadOnlyDictionary<string, SupplierPackingListOverride> SupplierPackingListOverrides { get; init; }
        = new Dictionary<string, SupplierPackingListOverride>(StringComparer.OrdinalIgnoreCase);

    /// <summary>Optional source path for the operator-reviewed supplier list.</summary>
    public string? SupplierPackingListPath { get; init; }

    /// <summary>Optional destination path to export a populated macro-safe closure workbook.</summary>
    public string? ExportOutputPath { get; init; }

    /// <summary>Optional directory where a local JSON <see cref="ProcessingReport"/> is persisted.</summary>
    public string? ReportsDirectory { get; init; }

    /// <summary>Optional local JSON operation history file path to append an entry into.</summary>
    public string? HistoryFilePath { get; init; }

    /// <summary>Optional operational safety guard enforcing Development, Testing, or Production access rules.</summary>
    public OperationalSafetyGuard? SafetyGuard { get; init; }

    /// <summary>Indica si se deben omitir materiales en cero (sin movimiento) de las tiras y hoja Bultos al pegar en Excel.</summary>
    public bool ExcludeZeroTotalFromStripsAndBultos { get; init; } = true;
}

/// <summary>
/// Complete structured output produced by <see cref="ReceivingPipeline.Execute"/>.
/// </summary>
public sealed record ReceivingPipelineResult
{
    /// <summary>Resolved container identifier.</summary>
    public required string ContainerId { get; init; }

    /// <summary>Supplier document and accepted per-material values used for this run, when supplied.</summary>
    public string? SupplierPackingListPath { get; init; }

    /// <summary>Accepted fields and source locations, keyed by normalized material code.</summary>
    public IReadOnlyDictionary<string, SupplierPackingListOverride> SupplierPackingListOverrides { get; init; }
        = new Dictionary<string, SupplierPackingListOverride>(StringComparer.OrdinalIgnoreCase);

    /// <summary>Parsed QC inspection report.</summary>
    public required QcInspectionReport QcReport { get; init; }

    /// <summary>Declared items extracted from <c>CIERRE RECEP</c>.</summary>
    public required IReadOnlyList<DeclaredItem> DeclaredItems { get; init; }

    /// <summary>Primary (non-child) physical items mapped from <see cref="QcReport"/>.</summary>
    public required IReadOnlyList<PhysicalItem> PhysicalItems { get; init; }

    /// <summary>Deterministic 3-way discrepancy comparison summary.</summary>
    public required ComparisonSummary Comparison { get; init; }

    /// <summary>Closure export result when <see cref="ReceivingPipelineOptions.ExportOutputPath"/> was specified.</summary>
    public ClosureExportResult? ExportResult { get; init; }

    /// <summary>Structured processing report generated for this run.</summary>
    public ProcessingReport? Report { get; init; }

    /// <summary>Saved JSON report file path when <see cref="ReceivingPipelineOptions.ReportsDirectory"/> was specified.</summary>
    public string? SavedReportPath { get; init; }

    /// <summary>Saved operation history JSON path when <see cref="ReceivingPipelineOptions.HistoryFilePath"/> was specified.</summary>
    public string? SavedHistoryPath { get; init; }

    /// <summary>Combined non-blocking warnings emitted during template reading or validation.</summary>
    public IReadOnlyList<string> Warnings { get; init; } = Array.Empty<string>();

    /// <summary>Proyección oficial para la hoja 'Bultos' y análisis de empaque.</summary>
    public IReadOnlyList<BultosPresentationItem> BultosItems { get; init; } = Array.Empty<BultosPresentationItem>();

    /// <summary>Lista completa de filas de CIERRE RECEP (incluyendo filas en cero) en orden exacto de hoja Excel.</summary>
    public IReadOnlyList<BultosPresentationItem> AllBultosItems { get; init; } = Array.Empty<BultosPresentationItem>();

    /// <summary>Tira 1 para pegar en Excel columnas AS:AT (Bultos y Unidades de Muelle).</summary>
    public string Tira1AsAtTsv { get; init; } = "";

    /// <summary>Tira 2 para pegar en Excel columnas AW:AY (Packing List y Empaque).</summary>
    public string Tira2AwAyTsv { get; init; } = "";
}

/// <summary>
/// End-to-end receiving orchestrator bridging <see cref="QcReader"/>, <see cref="ClosureTemplateReader"/>,
/// <see cref="DiscrepancyClassifier"/>, <see cref="ClosureExporter"/>, <see cref="JsonProcessingReportStore"/>,
/// and <see cref="OperationHistoryStore"/>.
/// </summary>
public static class ReceivingPipeline
{
    /// <summary>
    /// Executes the full receiving reconciliation workflow and optional export/reporting steps.
    /// </summary>
    public static ReceivingPipelineResult Execute(ReceivingPipelineOptions options)
    {
        ArgumentNullException.ThrowIfNull(options);
        if (string.IsNullOrWhiteSpace(options.ClosureTemplatePath) && string.IsNullOrWhiteSpace(options.QcFilePath))
            throw new ArgumentException("At least ClosureTemplatePath or QcFilePath must be provided.");

        string qcPath = options.QcFilePath ?? "";
        string closurePath = options.ClosureTemplatePath ?? "";

        // Auto-detect swapped workbooks, single closure workbook (blind setup), or hybrid workbooks using sheet signatures
        try
        {
            bool hasQcFile = !string.IsNullOrWhiteSpace(qcPath) && File.Exists(qcPath);
            bool hasClosureFile = !string.IsNullOrWhiteSpace(closurePath) && File.Exists(closurePath);

            if (hasQcFile && hasClosureFile)
            {
                WorkbookSignature sigQc = WorkbookSignatureScanner.Inspect(qcPath, options.SafetyGuard);
                WorkbookSignature sigClosure = WorkbookSignatureScanner.Inspect(closurePath, options.SafetyGuard);

                if (sigQc.Kind == WorkbookKind.ReceivingClosure && sigClosure.Kind == WorkbookKind.QcInspection)
                {
                    qcPath = options.ClosureTemplatePath!;
                    closurePath = options.QcFilePath!;
                }
            }
            else if (hasQcFile && !hasClosureFile)
            {
                WorkbookSignature sigQc = WorkbookSignatureScanner.Inspect(qcPath, options.SafetyGuard);
                if (sigQc.Kind is WorkbookKind.HybridQcAndClosure or WorkbookKind.ReceivingClosure)
                {
                    closurePath = qcPath;
                    if (sigQc.Kind == WorkbookKind.ReceivingClosure)
                        qcPath = "";
                }
            }
            else if (hasClosureFile && !hasQcFile)
            {
                WorkbookSignature sigClosure = WorkbookSignatureScanner.Inspect(closurePath, options.SafetyGuard);
                if (sigClosure.Kind == WorkbookKind.HybridQcAndClosure)
                {
                    qcPath = closurePath;
                }
            }
        }
        catch
        {
            // Fallback to configured paths on any inspection anomaly
        }

        ClosureTemplateData templateData = ClosureTemplateReader.ReadDeclaredItems(closurePath, options.SafetyGuard);
        if (options.SupplierPackingListOverrides.Count > 0)
        {
            var appliedUnitsKeys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var appliedCartonKeys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            IReadOnlyList<DeclaredItem> updatedItems = templateData.DeclaredItems.Select(item =>
            {
                string key = OpenXmlCellHelper.NormalizeMaterialCode(item.MaterialCode);
                if (!options.SupplierPackingListOverrides.TryGetValue(key, out SupplierPackingListOverride? imported))
                    return item;

                int? nextUnits = item.PackingListUnits;
                if (imported.Units.HasValue)
                    nextUnits = appliedUnitsKeys.Add(key) ? imported.Units.Value : 0;

                int nextCartons = item.DeclaredCartons;
                if (imported.Cartons.HasValue)
                    nextCartons = appliedCartonKeys.Add(key) ? imported.Cartons.Value : 0;

                return item with
                {
                    PackingListUnits = nextUnits,
                    DeclaredCartons = nextCartons
                };
            }).ToList();
            templateData = templateData with { DeclaredItems = updatedItems };
        }

        QcInspectionReport qcReport;
        bool canReadQc = !string.IsNullOrWhiteSpace(qcPath) && File.Exists(qcPath);
        if (canReadQc)
        {
            WorkbookSignature sigQcFinal = WorkbookSignatureScanner.Inspect(qcPath, options.SafetyGuard);
            canReadQc = sigQcFinal.Kind is WorkbookKind.QcInspection or WorkbookKind.HybridQcAndClosure;
        }

        if (canReadQc)
        {
            qcReport = QcReader.Read(qcPath, options.SafetyGuard);
        }
        else
        {
            qcReport = new QcInspectionReport
            {
                FilePath = closurePath,
                ContainerId = templateData.ContainerId ?? "",
                Warnings = ["[MONTAJE A CIEGAS] No se proporcionó libro de Control de Calidad (QC). Se analizan únicamente los valores declarados en la plantilla de cierre."]
            };
        }

        IReadOnlyList<PhysicalItem> physicalItems = MapPhysicalItems(qcReport);
        ComparisonSummary summary = DiscrepancyClassifier.CompareMerchandise(templateData.DeclaredItems, physicalItems);

        // Enrich discrepancy items with BOM proportional child SKU distribution, canonical packaging, and curves
        var declMap = new Dictionary<string, DeclaredItem>(StringComparer.OrdinalIgnoreCase);
        foreach (DeclaredItem declEntry in templateData.DeclaredItems)
        {
            string norm = OpenXmlCellHelper.NormalizeMaterialCode(declEntry.MaterialCode);
            if (norm.Length > 0)
                declMap.TryAdd(norm, declEntry);
        }

        var qcMap = new Dictionary<string, QcInspectionItem>(StringComparer.OrdinalIgnoreCase);
        foreach (QcInspectionItem qcEntry in qcReport.Items)
        {
            if (qcEntry.IsChildSku)
                continue;
            string norm = OpenXmlCellHelper.NormalizeMaterialCode(qcEntry.MaterialCode);
            if (norm.Length > 0)
                qcMap.TryAdd(norm, qcEntry);
        }
        var orderedEnriched = new List<(bool InClosure, int ClosureRow, int QcRow, DiscrepancyItem Item)>(summary.Items.Count);

        foreach (var item in summary.Items)
        {
            declMap.TryGetValue(item.MaterialCode, out DeclaredItem? decl);
            qcMap.TryGetValue(item.MaterialCode, out QcInspectionItem? qc);

            int sourceRow = decl?.SourceRow ?? qc?.RowIndex ?? 0;
            decimal unitCost = decl?.UnitCost ?? 0m;
            int curve = templateData.RowCurves.TryGetValue(sourceRow, out int rc) && rc > 0
                ? rc
                : (qc?.CurveSystem is > 0 ? qc.CurveSystem.Value : (qc?.CurvePhysical ?? 12));

            (int fullCartons, int unitsPerFull, int compCartons, int unitsInComp) =
                ResolvePackagingBreakdown(qc, curve, item.PhysicalUnits, item.PhysicalCartons);

            string canonicalPack = QuantityEngine.FormatPackagingExpression(
                fullCartons,
                unitsPerFull,
                compCartons,
                unitsInComp,
                curve,
                totalUnits: item.PhysicalUnits != 0 ? item.PhysicalUnits : item.DeclaredUnits,
                totalCartons: item.PhysicalCartons != 0 ? item.PhysicalCartons : item.DeclaredCartons);

            IReadOnlyList<ChildSkuItem> children = Array.Empty<ChildSkuItem>();
            if (qcReport.BomsByParent.TryGetValue(item.MaterialCode, out var bomDef) && bomDef.Count > 0)
            {
                int ped41Prk = curve > 0 ? item.DeclaredUnits / curve : 0;
                children = BomAllocationService.AllocateChildSkus(
                    bomDef,
                    item.DeclaredUnits,
                    item.PhysicalUnits,
                    ped41Prk,
                    curve,
                    item.Description,
                    unitCost,
                    qcReport.ChildDescriptions);
            }

            DiscrepancyItem enrichedItem = item with
            {
                SourceRow = sourceRow,
                UnitCost = unitCost,
                Curve = curve,
                ContainerPart = qcReport.DetectedParts.Count > 0 ? qcReport.DetectedParts[0] : null,
                CanonicalPackaging = canonicalPack,
                Children = children
            };
            orderedEnriched.Add((decl is not null, decl?.SourceRow ?? int.MaxValue, qc?.RowIndex ?? int.MaxValue, enrichedItem));
        }

        // Preserve CIERRE RECEP worksheet row order so UI grids and preview tables match Tira 1/2 and Excel rows
        // (avoids ASCII sorting putting 10-digit child SKUs like 1453139001 before 7-digit SKUs like 1453179).
        List<DiscrepancyItem> enrichedItems = orderedEnriched
            .OrderBy(e => e.InClosure ? 0 : 1)
            .ThenBy(e => e.ClosureRow)
            .ThenBy(e => e.QcRow)
            .ThenBy(e => e.Item.MaterialCode, StringComparer.Ordinal)
            .Select(e => e.Item)
            .ToList();

        summary = summary with { Items = enrichedItems };
        string containerId = ResolveContainerId(templateData, qcReport);

        ClosureExportResult? exportResult = ExportIfRequested(options, summary, qcReport);
        List<string> warnings = CollectWarnings(templateData, exportResult);
        warnings.AddRange(qcReport.Warnings);
        if (summary.IsBlindReceiving)
        {
            warnings.Add("[MONTAJE A CIEGAS] Se detectó una importación en montaje a ciegas sin datos de control de calidad o descarga física en muelle (Total Físico = 0). Las diferencias representan mercancía pendiente de recepción física y no deben tramitarse como reclamo NCR al proveedor.");
        }

        (IReadOnlyList<BultosPresentationItem> bultosItems, IReadOnlyList<BultosPresentationItem> allBultosItems, string tira1Tsv, string tira2Tsv) =
            BuildBultosAndPasteStrips(templateData, qcReport, summary, options.ExcludeZeroTotalFromStripsAndBultos);
        ProcessingReport report = BuildProcessingReport(containerId, qcReport, templateData, summary, exportResult, warnings);

        string? savedReportPath = SaveReportIfRequested(options, report);
        string? savedHistoryPath = AppendHistoryIfRequested(options, containerId, summary, exportResult, savedReportPath);

        return new ReceivingPipelineResult
        {
            ContainerId = containerId,
            SupplierPackingListPath = options.SupplierPackingListPath,
            SupplierPackingListOverrides = options.SupplierPackingListOverrides,
            QcReport = qcReport,
            DeclaredItems = templateData.DeclaredItems,
            PhysicalItems = physicalItems,
            Comparison = summary,
            ExportResult = exportResult,
            Report = report,
            SavedReportPath = savedReportPath,
            SavedHistoryPath = savedHistoryPath,
            Warnings = warnings,
            BultosItems = bultosItems,
            AllBultosItems = allBultosItems,
            Tira1AsAtTsv = tira1Tsv,
            Tira2AwAyTsv = tira2Tsv
        };
    }

    /// <summary>Generates Excel paste strips (Tira 1 AS:AT and Tira 2 AW:AY) from CIERRE RECEP rows.</summary>
    public static (string Tira1AsAtTsv, string Tira2AwAyTsv) FormatPasteStrips(
        IReadOnlyList<BultosPresentationItem> allItems,
        bool includeZeroRows)
    {
        ArgumentNullException.ThrowIfNull(allItems);
        var ordered = allItems
            .OrderBy(i => i.CierreRow > 0 ? i.CierreRow : int.MaxValue)
            .ToList();

        var tira1Sb = new System.Text.StringBuilder();
        var tira2Sb = new System.Text.StringBuilder();
        int previousRow = 0;

        foreach (BultosPresentationItem item in ordered)
        {
            if (!includeZeroRows)
            {
                if (item.IsZeroTotal)
                    continue;

                tira1Sb.AppendLine($"{item.PhysicalCartons}\t{item.PhysicalUnits}");
                tira2Sb.AppendLine($"{item.DeclaredCartons}\t{item.DeclaredUnits}\t{item.PackagingExpression}");
                continue;
            }

            if (previousRow > 0 && item.CierreRow > previousRow + 1)
            {
                int gap = item.CierreRow - previousRow - 1;
                for (int g = 0; g < gap; g++)
                {
                    tira1Sb.AppendLine("\t");
                    tira2Sb.AppendLine("\t\t");
                }
            }

            if (item.CierreRow > 0)
                previousRow = item.CierreRow;

            if (item.IsZeroTotal)
            {
                tira1Sb.AppendLine("0\t0");
                tira2Sb.AppendLine("0\t0\t0");
            }
            else
            {
                tira1Sb.AppendLine($"{item.PhysicalCartons}\t{item.PhysicalUnits}");
                tira2Sb.AppendLine($"{item.DeclaredCartons}\t{item.DeclaredUnits}\t{item.PackagingExpression}");
            }
        }

        return (tira1Sb.ToString(), tira2Sb.ToString());
    }

    private static (IReadOnlyList<BultosPresentationItem> Items, IReadOnlyList<BultosPresentationItem> AllItems, string Tira1Tsv, string Tira2Tsv) BuildBultosAndPasteStrips(
        ClosureTemplateData templateData,
        QcInspectionReport qcReport,
        ComparisonSummary summary,
        bool excludeZeroTotal = true)
    {
        var allBultosList = new List<BultosPresentationItem>();

        var qcMap = new Dictionary<string, QcInspectionItem>(StringComparer.OrdinalIgnoreCase);
        foreach (var q in qcReport.Items)
        {
            if (!q.IsChildSku)
            {
                string norm = OpenXmlCellHelper.NormalizeMaterialCode(q.MaterialCode);
                if (norm.Length > 0)
                    qcMap.TryAdd(norm, q);
            }
        }

        var discMap = new Dictionary<string, DiscrepancyItem>(StringComparer.OrdinalIgnoreCase);
        foreach (var d in summary.Items)
        {
            string norm = OpenXmlCellHelper.NormalizeMaterialCode(d.MaterialCode);
            if (norm.Length > 0)
                discMap.TryAdd(norm, d);
        }

        foreach (DeclaredItem decl in templateData.DeclaredItems)
        {
            string norm = OpenXmlCellHelper.NormalizeMaterialCode(decl.MaterialCode);
            qcMap.TryGetValue(norm, out QcInspectionItem? qcItem);
            discMap.TryGetValue(norm, out DiscrepancyItem? discItem);

            int physUnits = discItem?.PhysicalUnits ?? (qcItem?.CalculationResult?.CalculatedUnits ?? 0);
            int physCartons = discItem?.PhysicalCartons ?? (qcItem?.CalculationResult?.CalculatedCartons ?? 0);
            int declCartons = decl.DeclaredCartons;
            int declUnits = decl.PackingListUnits ?? decl.DeclaredUnits;

            int curve = templateData.RowCurves.TryGetValue(decl.SourceRow ?? 0, out int rc) && rc > 0
                ? rc
                : (qcItem?.CurveSystem is > 0 ? qcItem.CurveSystem.Value : (qcItem?.CurvePhysical ?? 1));

            (int fullCartons, int unitsPerFull, int compCartons, int unitsInComp) =
                ResolvePackagingBreakdown(qcItem, curve, physUnits, physCartons);

            string empaque = QuantityEngine.FormatPackagingExpression(
                fullCartons,
                unitsPerFull,
                compCartons,
                unitsInComp,
                curve,
                totalUnits: physUnits != 0 ? physUnits : declUnits,
                totalCartons: physCartons != 0 ? physCartons : declCartons);

            allBultosList.Add(new BultosPresentationItem
            {
                CierreRow = decl.SourceRow ?? 0,
                Category = decl.Category ?? qcItem?.Category ?? "",
                MaterialCode = decl.MaterialCode,
                Description = decl.Description ?? qcItem?.Description ?? "",
                PhysicalCartons = physCartons,
                PhysicalUnits = physUnits,
                ReceivedUnits = physUnits,
                Curve = curve,
                Uom = decl.Uom ?? qcItem?.Uom ?? "UN",
                PackagingExpression = empaque,
                FullCartons = fullCartons,
                UnitsPerFullCarton = unitsPerFull,
                ComplementCartons = compCartons,
                UnitsInComplement = unitsInComp,
                DeclaredCartons = declCartons,
                DeclaredUnits = declUnits,
                Observation = qcItem?.Observation ?? ""
            });
        }

        IReadOnlyList<BultosPresentationItem> filteredBultos = excludeZeroTotal
            ? allBultosList.Where(b => !b.IsZeroTotal).ToList()
            : allBultosList;
        (string tira1Tsv, string tira2Tsv) = FormatPasteStrips(allBultosList, includeZeroRows: !excludeZeroTotal);

        return (filteredBultos, allBultosList, tira1Tsv, tira2Tsv);
    }

    private static (int FullCartons, int UnitsPerFull, int CompCartons, int UnitsInComp) ResolvePackagingBreakdown(
        QcInspectionItem? qc,
        int curve,
        int physUnits,
        int physCartons)
    {
        int fullCartons = qc?.CalculationResult?.FullCartonsUsed
            ?? qc?.FullCartons
            ?? (curve > 0 ? physUnits / curve : physCartons);
        int unitsPerFull = qc?.CalculationResult?.UnitsPerFullCartonUsed
            ?? qc?.UnitsPerFullCarton
            ?? curve;
        int compCartons = qc?.CalculationResult?.ComplementCartonsUsed
            ?? qc?.ComplementCartons
            ?? 0;
        int unitsInComp = compCartons > 0
            ? (qc?.UnitsInComplement ?? (qc?.CalculationResult is { ComplementCartonsUsed: > 0 } cr ? cr.ComplementUnits / cr.ComplementCartonsUsed : 0))
            : (qc?.CalculationResult?.ComplementUnits ?? qc?.UnitsInComplement ?? 0);

        return (fullCartons, unitsPerFull, compCartons, unitsInComp);
    }

    private static IReadOnlyList<PhysicalItem> MapPhysicalItems(QcInspectionReport qcReport)
    {
        var list = new List<PhysicalItem>();
        foreach (QcInspectionItem item in qcReport.Items)
        {
            if (item.IsChildSku)
                continue;

            list.Add(new PhysicalItem
            {
                MaterialCode = OpenXmlCellHelper.NormalizeMaterialCode(item.MaterialCode),
                VendorMaterial = string.IsNullOrWhiteSpace(item.VendorMaterial) ? null : item.VendorMaterial,
                Description = string.IsNullOrWhiteSpace(item.Description) ? null : item.Description,
                Category = string.IsNullOrWhiteSpace(item.Category) ? null : item.Category,
                SourceRow = item.RowIndex,
                PhysicalUnits = item.CalculationResult?.CalculatedUnits ?? 0,
                PhysicalCartons = item.CalculationResult?.CalculatedCartons ?? 0,
                DamagedUnits = 0,
                Uom = item.Uom,
                Flags = item.CalculationResult?.Flags ?? Array.Empty<string>()
            });
        }
        return list;
    }

    private static string ResolveContainerId(ClosureTemplateData templateData, QcInspectionReport qcReport)
    {
        if (!string.IsNullOrWhiteSpace(templateData.ContainerId) && !IsPureNumeric(templateData.ContainerId))
            return templateData.ContainerId.Trim();
        if (!string.IsNullOrWhiteSpace(qcReport.ContainerId) && !IsPureNumeric(qcReport.ContainerId))
            return qcReport.ContainerId.Trim();

        // Check fallback from template filename
        string fileName = Path.GetFileName(templateData.FilePath);
        Match m = Regex.Match(fileName, @"\b(IMP)[\s\-_]*([0-9]+[A-Z0-9\-]*)(?=[_\s.\-]|$|\b)", RegexOptions.IgnoreCase);
        if (m.Success)
            return $"IMP-{m.Groups[2].Value.ToUpperInvariant()}";

        // Check fallback from QC filename
        string qcName = Path.GetFileName(qcReport.FilePath);
        Match mQc = Regex.Match(qcName, @"\b(IMP)[\s\-_]*([0-9]+[A-Z0-9\-]*)(?=[_\s.\-]|$|\b)", RegexOptions.IgnoreCase);
        if (mQc.Success)
            return $"IMP-{mQc.Groups[2].Value.ToUpperInvariant()}";

        if (!string.IsNullOrWhiteSpace(templateData.ContainerId))
            return templateData.ContainerId.Trim();
        if (!string.IsNullOrWhiteSpace(qcReport.ContainerId))
            return qcReport.ContainerId.Trim();

        return Path.GetFileNameWithoutExtension(templateData.FilePath);
    }

    private static bool IsPureNumeric(string? val) =>
        !string.IsNullOrWhiteSpace(val) && val.Trim().All(char.IsDigit);

    private static ClosureExportResult? ExportIfRequested(
        ReceivingPipelineOptions options,
        ComparisonSummary summary,
        QcInspectionReport qcReport)
    {
        if (string.IsNullOrWhiteSpace(options.ExportOutputPath))
            return null;

        string safeOutput = options.SafetyGuard is not null
            ? options.SafetyGuard.ResolveSafeWritePath(
                options.ExportOutputPath,
                OperationalActionKind.WriteToNewExportPath,
                OperationalTargetKind.ClosureExportOutput)
            : Path.GetFullPath(options.ExportOutputPath);

        return ClosureExporter.Export(options.ClosureTemplatePath, safeOutput, summary, qcReport, options.SafetyGuard);
    }

    private static List<string> CollectWarnings(ClosureTemplateData templateData, ClosureExportResult? exportResult)
    {
        var warnings = new List<string>(templateData.Warnings);
        if (exportResult is not null)
            warnings.AddRange(exportResult.Validation.Warnings);
        return warnings;
    }

    private static ProcessingReport BuildProcessingReport(
        string containerId,
        QcInspectionReport qcReport,
        ClosureTemplateData templateData,
        ComparisonSummary summary,
        ClosureExportResult? exportResult,
        IReadOnlyList<string> warnings)
    {
        ClosureValidationSummary? validationSummary = exportResult is null
            ? null
            : BuildValidationSummary(exportResult.Validation);

        return new ProcessingReport
        {
            ContainerId = containerId,
            QcSourcePath = qcReport.FilePath,
            ClosureTemplatePath = templateData.FilePath,
            ExportDestinationPath = exportResult?.OutputPath,
            MaterialsProcessedCount = summary.Items.Count,
            CleanMaterialsCount = summary.CleanMaterialsCount,
            DiscrepantMaterialsCount = summary.DiscrepantMaterialsCount,
            TotalDeclaredUnits = summary.TotalDeclaredUnits,
            TotalPhysicalUnits = summary.TotalPhysicalUnits,
            TotalDeclaredCartons = summary.TotalDeclaredCartons,
            TotalPhysicalCartons = summary.TotalPhysicalCartons,
            TotalShortageUnits = summary.TotalShortageUnits,
            TotalOverageUnits = summary.TotalOverageUnits,
            TotalDamagedUnits = summary.TotalDamagedUnits,
            RevueltoPairsCount = summary.RevueltoPairsCount,
            RevueltoMatches = summary.RevueltoMatches,
            ValidationResult = validationSummary,
            Warnings = warnings
        };
    }

    private static ClosureValidationSummary BuildValidationSummary(PrePrintValidationResult val) =>
        new()
        {
            IsValid = val.IsValid,
            VbaProjectSha256Preserved = val.VbaProjectHashPreserved,
            TemplateVbaSha256 = val.SourceHashes?.VbaProjectSha256,
            ExportedVbaSha256 = val.OutputHashes?.VbaProjectSha256,
            PreExistingErrorCount = val.PreExistingSourceErrors.Count,
            ExporterIntroducedErrorCount = val.ExporterIntroducedErrors.Count,
            LegitimateOptionalNaCount = val.LegitimateOptionalNas.Count,
            Warnings = val.Warnings,
            Errors = val.Errors
        };

    private static string? SaveReportIfRequested(ReceivingPipelineOptions options, ProcessingReport report)
    {
        if (string.IsNullOrWhiteSpace(options.ReportsDirectory))
            return null;

        return JsonProcessingReportStore.Save(report, options.ReportsDirectory, options.SafetyGuard);
    }

    private static string? AppendHistoryIfRequested(
        ReceivingPipelineOptions options,
        string containerId,
        ComparisonSummary summary,
        ClosureExportResult? exportResult,
        string? savedReportPath)
    {
        if (string.IsNullOrWhiteSpace(options.HistoryFilePath))
            return null;

        var entry = new OperationHistoryEntry
        {
            Kind = exportResult is null ? OperationHistoryKind.Reconciliation : OperationHistoryKind.ClosureExport,
            ContainerId = containerId,
            QcSourcePath = options.QcFilePath,
            ClosureTemplatePath = options.ClosureTemplatePath,
            OutputPath = exportResult?.OutputPath,
            ReportPath = savedReportPath,
            Succeeded = exportResult?.Validation.IsValid ?? true,
            SummaryText = $"{containerId}: {summary.Items.Count} materiales, {summary.DiscrepantMaterialsCount} discrepancias, {summary.RevueltoPairsCount} revueltos.",
            DiscrepantMaterialsCount = summary.DiscrepantMaterialsCount,
            RevueltoPairsCount = summary.RevueltoPairsCount,
            ErrorMessage = exportResult?.Validation.Errors.FirstOrDefault()
        };

        return OperationHistoryStore.Append(options.HistoryFilePath, entry, options.SafetyGuard);
    }
}
