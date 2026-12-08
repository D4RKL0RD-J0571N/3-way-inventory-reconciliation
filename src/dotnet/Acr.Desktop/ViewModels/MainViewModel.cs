using Acr.Core.Models;
using Acr.Core.SapKnowledge;
using Acr.Core.Services;
using Acr.Infrastructure.Excel;
using Acr.Infrastructure.Receiving;
using Acr.Infrastructure.Safety;
using Acr.Infrastructure.SapKnowledge;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using Microsoft.Win32;
using System.Collections.ObjectModel;
using System.IO;
using System.Windows;

namespace Acr.Desktop.ViewModels;

public sealed partial class MainViewModel : ObservableObject
{
    private readonly OperationalSafetyGuard _safetyGuard;

    // ==========================================
    // RECONCILIATION & CLOSURE PIPELINE
    // ==========================================
    [ObservableProperty]
    private string _qcFilePath = "";

    [ObservableProperty]
    private string _closureTemplatePath = "";

    [ObservableProperty]
    private string _supplierPackingListPath = "";

    [ObservableProperty]
    private string _exportOutputPath = "";

    [ObservableProperty]
    private string _statusMessage = "Listo para iniciar operaciones.";

    [ObservableProperty]
    private bool _isBusy;

    [ObservableProperty]
    private bool _hideZeroTotalItems = true;

    [ObservableProperty]
    private bool _isBlindReceiving;

    [ObservableProperty]
    private ReceivingPipelineResult? _lastReconciliationResult;

    [ObservableProperty]
    private ObservableCollection<DiscrepancyItem> _discrepancies = new();

    [ObservableProperty]
    private ObservableCollection<DiscrepancyItem> _filteredDiscrepancies = new();

    [ObservableProperty]
    private DiscrepancyItem? _selectedDiscrepancy;

    // ==========================================
    // TAB 1: CUADRE & BULTOS + CALCULATOR
    // ==========================================
    [ObservableProperty]
    private bool _strictCustomsMode;

    [ObservableProperty]
    private ObservableCollection<BultosPresentationItem> _bultosItems = new();

    [ObservableProperty]
    private ObservableCollection<BultosPresentationItem> _filteredBultosItems = new();

    [ObservableProperty]
    private BultosPresentationItem? _selectedBultoItem;

    [ObservableProperty]
    private int _totalBultosDescarga;

    [ObservableProperty]
    private int _totalBultosPl;

    [ObservableProperty]
    private int _difBultos;

    [ObservableProperty]
    private int _totalBultosEnteros;

    [ObservableProperty]
    private int _totalBultosComplementos;

    // Interactive carton calculator
    [ObservableProperty]
    private int _calcUnits = 420;

    [ObservableProperty]
    private int _calcCurve = 12;

    [ObservableProperty]
    private int _calcStdBox = 48;

    [ObservableProperty]
    private bool _calcHasOdds = true;

    [ObservableProperty]
    private bool _calcOddModeIsLoose;

    [ObservableProperty]
    private int _calcOddUnits = 36;

    [ObservableProperty]
    private int _calcTotalBoxes;

    [ObservableProperty]
    private int _calcBoxesFull;

    [ObservableProperty]
    private int _calcBoxesComp;

    [ObservableProperty]
    private double _calcResPrk;

    [ObservableProperty]
    private bool _calcCurveOk;

    [ObservableProperty]
    private string _calcPkgStr = "";

    // ==========================================
    // TAB 2: FICHA 360° MATERIAL
    // ==========================================
    [ObservableProperty]
    private DiscrepancyItem? _selectedInspectorItem;

    [ObservableProperty]
    private string _inspectorSearchQuery = "";

    [ObservableProperty]
    private string _inspectorStatusFilter = "ALL";

    [ObservableProperty]
    private ObservableCollection<DiscrepancyItem> _filteredInspectorItems = new();

    // ==========================================
    // TAB 3: TABLA SEMÁFORO
    // ==========================================
    [ObservableProperty]
    private string _semaforoSearchQuery = "";

    [ObservableProperty]
    private string _semaforoStatusFilter = "ALL";

    // ==========================================
    // TAB 4: EXPLOSIÓN CURVAS (BOM)
    // ==========================================
    [ObservableProperty]
    private ObservableCollection<DiscrepancyItem> _prepacksWithBom = new();

    [ObservableProperty]
    private DiscrepancyItem? _selectedBomPrepack;

    // ==========================================
    // TAB 5: VALIDADOR SAP (PORTAPAPELES)
    // ==========================================
    [ObservableProperty]
    private string _sapRawPasteText = "";

    [ObservableProperty]
    private SanitizedSapTable? _sanitizedTable;

    [ObservableProperty]
    private ObservableCollection<string> _sapSanitizedHeaders = new();

    [ObservableProperty]
    private ObservableCollection<IReadOnlyList<string>> _sapSanitizedRows = new();

    [ObservableProperty]
    private string _sapPasteError = "";

    [ObservableProperty]
    private string _sapDelimiterLabel = "Tabulación";

    // ==========================================
    // TAB 6: COPIAR A EXCEL & EXPORTAR
    // ==========================================
    [ObservableProperty]
    private int _excelExportSubTab;

    [ObservableProperty]
    private bool _includeZeroRowsInExcelStrips = true;

    [ObservableProperty]
    private ObservableCollection<DiscrepancyItem> _excelPreviewItems = new();

    [ObservableProperty]
    private string _excelStripsAlignmentSummary = "";

    [ObservableProperty]
    private string _tira1AsAtText = "";

    [ObservableProperty]
    private string _tira2AwAyText = "";

    [ObservableProperty]
    private string _xlsmVbaSha256Result = "";

    [ObservableProperty]
    private bool? _xlsmSha256Preserved;

    // ==========================================
    // TAB 7: CHECKLIST DE EXPEDIENTE FÍSICO
    // ==========================================
    [ObservableProperty]
    private bool _checklist1Portada = true;

    [ObservableProperty]
    private bool _checklist2DatosGenerales = true;

    [ObservableProperty]
    private bool _checklist3CierreRecep = true;

    [ObservableProperty]
    private bool _checklist4NotaCredito = true;

    [ObservableProperty]
    private bool _checklist5Mb51 = true;

    [ObservableProperty]
    private bool _checklist6Bultos = true;

    [ObservableProperty]
    private bool _checklist7Dua = true;

    [ObservableProperty]
    private string _checklist1Text = "";

    [ObservableProperty]
    private string _checklist2Text = "";

    [ObservableProperty]
    private string _checklist3Text = "";

    [ObservableProperty]
    private string _checklist4Text = "";

    [ObservableProperty]
    private string _checklist5Text = "";

    [ObservableProperty]
    private string _checklist6Text = "";

    [ObservableProperty]
    private string _checklist7Text = "";

    [ObservableProperty]
    private int _checklistCompletedCount = 7;

    [ObservableProperty]
    private int _checklistProgress = 100;

    [ObservableProperty]
    private bool _checklistIsComplete = true;

    // ==========================================
    // TAB 8: SAP & WIKI
    // ==========================================
    [ObservableProperty]
    private int _wikiSubTab;

    [ObservableProperty]
    private string _sapSearchQuery = "";

    [ObservableProperty]
    private ObservableCollection<TransactionEntry> _filteredSapTransactions = new();

    [ObservableProperty]
    private TransactionEntry? _selectedSapTransaction;

    [ObservableProperty]
    private ObservableCollection<DiagnosticGuide> _diagnosticGuides = new();

    [ObservableProperty]
    private DiagnosticGuide? _selectedDiagnosticGuide;

    [ObservableProperty]
    private string _sopManualText = "";

    // ==========================================
    // EXECUTIVE KPI STRIP
    // ==========================================
    [ObservableProperty]
    private string _kpiContainerId = "-";

    [ObservableProperty]
    private string _kpiPoNumber = "-";

    [ObservableProperty]
    private string _kpiPedidoNumber = "-";

    [ObservableProperty]
    private int _kpiTotalStyles;

    [ObservableProperty]
    private int _kpiCleanStyles;

    [ObservableProperty]
    private int _kpiDiscrepantStyles;

    [ObservableProperty]
    private int _kpiDeclaredUnits;

    [ObservableProperty]
    private int _kpiPhysicalUnits;

    [ObservableProperty]
    private int _kpiDeltaUnits;

    [ObservableProperty]
    private int _kpiDeclaredCartons;

    [ObservableProperty]
    private int _kpiPhysicalCartons;

    [ObservableProperty]
    private int _kpiDeltaCartons;

    [ObservableProperty]
    private int _kpiRevueltoPairs;

    [ObservableProperty]
    private int _kpiDamagedUnits;

    // ==========================================
    // DAILY LOG 6-STAGES (BACKWARD COMPAT)
    // ==========================================
    [ObservableProperty]
    private string _dailyLogFilePath = @"D:\Development\Software Development\3 Way Inventory Reconciliation\Control_Diario_Operaciones_Jostin.xlsx";

    [ObservableProperty]
    private string _containerId = "";

    [ObservableProperty]
    private string _po43Number = "";

    [ObservableProperty]
    private string _pedido41Number = "";

    [ObservableProperty]
    private string _entrega18Number = "";

    [ObservableProperty]
    private string _ewmTaskNumber = "";

    [ObservableProperty]
    private string _handlingUnit = "";

    [ObservableProperty]
    private Saludo _selectedSaludo = Saludo.BuenosDias;

    [ObservableProperty]
    private CustomsDuaStage _stage1Customs = CustomsDuaStage.DuaAndDocsReady;

    [ObservableProperty]
    private SapIntakeStage _stage2SapIntake = SapIntakeStage.ReadyAndNotified;

    [ObservableProperty]
    private BlindSetupStage _stage3BlindSetup = BlindSetupStage.ReadyComplete;

    [ObservableProperty]
    private QualityControlStage _stage4QualityControl = QualityControlStage.QcApprovedZDescarga;

    [ObservableProperty]
    private ReceptionClosureStage _stage5ReceptionClosure = ReceptionClosureStage.BalancedZeroDiff;

    [ObservableProperty]
    private DispatchClosureStage _stage6DispatchClosure = DispatchClosureStage.DispatchClosureReady;

    [ObservableProperty]
    private string _computedColumnO = "1. En Cola Conteo a Ciegas";

    [ObservableProperty]
    private string _computedColumnR = "-";

    [ObservableProperty]
    private string _clipboardSummary = "";

    public IReadOnlyList<Saludo> SaludoOptions { get; } = Enum.GetValues<Saludo>();
    public IReadOnlyList<CustomsDuaStage> Stage1Options { get; } = Enum.GetValues<CustomsDuaStage>();
    public IReadOnlyList<SapIntakeStage> Stage2Options { get; } = Enum.GetValues<SapIntakeStage>();
    public IReadOnlyList<BlindSetupStage> Stage3Options { get; } = Enum.GetValues<BlindSetupStage>();
    public IReadOnlyList<QualityControlStage> Stage4Options { get; } = Enum.GetValues<QualityControlStage>();
    public IReadOnlyList<ReceptionClosureStage> Stage5Options { get; } = Enum.GetValues<ReceptionClosureStage>();
    public IReadOnlyList<DispatchClosureStage> Stage6Options { get; } = Enum.GetValues<DispatchClosureStage>();

    [ObservableProperty]
    private int _selectedTabIndex;

    public MainViewModel()
    {
        string localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
        string baseDir = Path.Combine(localAppData, "ACR_ReceivingAssistant");
        Directory.CreateDirectory(baseDir);

        _safetyGuard = new OperationalSafetyGuard(
            OperationalSafetyMode.Production,
            baseDir,
            _dailyLogFilePath);

        foreach (var t in DefaultSapCatalog.Transactions)
        {
            FilteredSapTransactions.Add(t);
        }

        foreach (var g in DefaultSapCatalog.DiagnosticGuides)
        {
            DiagnosticGuides.Add(g);
        }

        InitializeSopManualText();
        RecalculateCartonCalculator();
        UpdateChecklistDynamicLabels();
        RecalculateDailyLogFormulas();
    }

    // ==========================================
    // CALCULATOR REACTIVITY
    // ==========================================
    partial void OnCalcUnitsChanged(int value) => RecalculateCartonCalculator();
    partial void OnCalcCurveChanged(int value) => RecalculateCartonCalculator();
    partial void OnCalcStdBoxChanged(int value) => RecalculateCartonCalculator();
    partial void OnCalcHasOddsChanged(bool value) => RecalculateCartonCalculator();
    partial void OnCalcOddModeIsLooseChanged(bool value) => RecalculateCartonCalculator();
    partial void OnCalcOddUnitsChanged(int value) => RecalculateCartonCalculator();

    public void RecalculateCartonCalculator()
    {
        int safeStd = Math.Max(1, CalcStdBox);
        int safeCurve = Math.Max(1, CalcCurve);
        int boxesFull = 0;
        int boxesComp = 0;
        int oddFinal = CalcHasOdds ? CalcOddUnits : 0;
        string pkgStr = "";

        if (CalcHasOdds && oddFinal > 0 && CalcUnits > oddFinal)
        {
            int fullBoxUnits = CalcUnits - oddFinal;
            boxesFull = fullBoxUnits / safeStd;
            int rem = fullBoxUnits % safeStd;
            if (rem > 0) oddFinal += rem;

            if (CalcOddModeIsLoose)
            {
                boxesComp = 0;
                pkgStr = $"{boxesFull}*{safeStd} +{oddFinal}";
            }
            else
            {
                boxesComp = 1;
                pkgStr = $"{boxesFull}*{safeStd} 1*{oddFinal}";
            }
        }
        else
        {
            boxesFull = CalcUnits / safeStd;
            int rem = CalcUnits % safeStd;
            if (rem > 0)
            {
                if (CalcOddModeIsLoose)
                {
                    boxesComp = 0;
                    pkgStr = $"{boxesFull}*{safeStd} +{rem}";
                }
                else
                {
                    boxesComp = 1;
                    pkgStr = $"{boxesFull}*{safeStd} 1*{rem}";
                }
            }
            else
            {
                boxesComp = 0;
                pkgStr = safeStd.ToString();
            }
        }

        CalcTotalBoxes = boxesFull + boxesComp;
        CalcBoxesFull = boxesFull;
        CalcBoxesComp = boxesComp;
        CalcResPrk = (double)CalcUnits / safeCurve;
        CalcCurveOk = CalcUnits % safeCurve == 0;
        CalcPkgStr = pkgStr;
    }

    // ==========================================
    // FILTERING REACTIVITY
    // ==========================================
    partial void OnHideZeroTotalItemsChanged(bool value)
    {
        ApplyDiscrepancyFilter();
        ApplyBultosFilter();
        ApplyInspectorFilter();
    }

    partial void OnSemaforoSearchQueryChanged(string value) => ApplyDiscrepancyFilter();
    partial void OnSemaforoStatusFilterChanged(string value) => ApplyDiscrepancyFilter();

    partial void OnInspectorSearchQueryChanged(string value) => ApplyInspectorFilter();
    partial void OnInspectorStatusFilterChanged(string value) => ApplyInspectorFilter();

    private void ApplyDiscrepancyFilter()
    {
        FilteredDiscrepancies.Clear();
        string q = (SemaforoSearchQuery ?? "").Trim().ToLowerInvariant();
        string status = (SemaforoStatusFilter ?? "ALL").Trim();

        foreach (var d in Discrepancies)
        {
            if (HideZeroTotalItems && d.IsZeroTotal)
                continue;

            if (status != "ALL" && !d.DiscrepancyTypeDescription.Contains(status, StringComparison.OrdinalIgnoreCase))
                continue;

            if (!string.IsNullOrWhiteSpace(q) &&
                !d.MaterialCode.ToLowerInvariant().Contains(q) &&
                !(d.VendorMaterial ?? "").ToLowerInvariant().Contains(q) &&
                !(d.Description ?? "").ToLowerInvariant().Contains(q))
            {
                continue;
            }

            FilteredDiscrepancies.Add(d);
        }
    }

    private void ApplyBultosFilter()
    {
        FilteredBultosItems.Clear();
        foreach (var b in BultosItems)
        {
            if (HideZeroTotalItems && b.IsZeroTotal)
                continue;
            FilteredBultosItems.Add(b);
        }
    }

    private void ApplyInspectorFilter()
    {
        FilteredInspectorItems.Clear();
        string q = (InspectorSearchQuery ?? "").Trim().ToLowerInvariant();
        string status = (InspectorStatusFilter ?? "ALL").Trim();

        foreach (var d in Discrepancies)
        {
            if (HideZeroTotalItems && d.IsZeroTotal)
                continue;

            if (status != "ALL" && !d.DiscrepancyTypeDescription.Contains(status, StringComparison.OrdinalIgnoreCase))
                continue;

            if (!string.IsNullOrWhiteSpace(q) &&
                !d.MaterialCode.ToLowerInvariant().Contains(q) &&
                !(d.VendorMaterial ?? "").ToLowerInvariant().Contains(q) &&
                !(d.Description ?? "").ToLowerInvariant().Contains(q))
            {
                continue;
            }

            FilteredInspectorItems.Add(d);
        }

        if (SelectedInspectorItem == null || !FilteredInspectorItems.Contains(SelectedInspectorItem))
        {
            SelectedInspectorItem = FilteredInspectorItems.FirstOrDefault();
        }
    }

    // ==========================================
    // CHECKLIST REACTIVITY
    // ==========================================
    partial void OnChecklist1PortadaChanged(bool value) => RecalculateChecklistProgress();
    partial void OnChecklist2DatosGeneralesChanged(bool value) => RecalculateChecklistProgress();
    partial void OnChecklist3CierreRecepChanged(bool value) => RecalculateChecklistProgress();
    partial void OnChecklist4NotaCreditoChanged(bool value) => RecalculateChecklistProgress();
    partial void OnChecklist5Mb51Changed(bool value) => RecalculateChecklistProgress();
    partial void OnChecklist6BultosChanged(bool value) => RecalculateChecklistProgress();
    partial void OnChecklist7DuaChanged(bool value) => RecalculateChecklistProgress();

    private void RecalculateChecklistProgress()
    {
        int count = 0;
        if (Checklist1Portada) count++;
        if (Checklist2DatosGenerales) count++;
        if (Checklist3CierreRecep) count++;
        if (Checklist4NotaCredito) count++;
        if (Checklist5Mb51) count++;
        if (Checklist6Bultos) count++;
        if (Checklist7Dua) count++;

        ChecklistCompletedCount = count;
        ChecklistProgress = (int)Math.Round((double)count / 7 * 100);
        ChecklistIsComplete = count == 7;
    }

    public void UpdateChecklistDynamicLabels()
    {
        string prov = LastReconciliationResult?.DeclaredItems.FirstOrDefault()?.VendorMaterial ?? "PROVEEDOR INTERNACIONAL";
        string impId = KpiContainerId != "-" ? KpiContainerId : "IMPORTACIÓN ACTIVA";

        Checklist1Text = $"1. Portada de Proveedor (Hoja 'PORTADA') — Carátula oficial con nombre del proveedor ({prov}) y código {impId}.";
        Checklist2Text = $"2. Datos Generales (Hoja 'DATOS GENERALES') — Resumen con POs ({KpiDeclaredUnits:N0} UN Factura 41) y totales.";
        Checklist3Text = $"3. Carátula del Cierre Oficial (Hoja 'CIERRE RECEP') — Balance general con unidades recibidas ({KpiPhysicalUnits:N0} UN) y bultos ({KpiPhysicalCartons:N0}).";

        decimal totalNcr = Discrepancies.Sum(d => d.NcrAmount);
        Checklist4Text = totalNcr == 0m
            ? "4. Formulario de Nota de Crédito (Hoja 'PARA N.C RECEP.') — Estado: LIMPIO ($0.00)."
            : $"4. Formulario de Nota de Crédito (Hoja 'PARA N.C RECEP.') — Estado: RECLAMO POR ${totalNcr:N2} USD.";

        Checklist5Text = "5. Respaldo en ERP de ingreso pedido 41 (Mov 101 en MB51) — Impresión de MB51, clases 101-102.";
        Checklist6Text = "6. Lista de Empaque de Bultos y Unidades en Excel (Hoja 'Bultos') — Desglose físico de cartones enteros y complementos.";
        Checklist7Text = "7. DUA (Documentación Única Aduanera) — Copia aduanera sellada con peso bruto y valor CIF.";

        if (IsBlindReceiving)
        {
            Checklist3Text = $"3. Carátula del Cierre Oficial (Hoja 'CIERRE RECEP') — Montaje a ciegas preliminar ({KpiDeclaredUnits:N0} UN Factura | Físico: 0 UN).";
            Checklist4Text = "4. Formulario de Nota de Crédito (Hoja 'PARA N.C RECEP.') — Estado: SUSPENDIDO (MONTAJE A CIEGAS, PENDIENTE CONTEO).";
            Checklist6Text = "6. Lista de Empaque de Bultos y Unidades (Hoja 'Bultos') — Estado: PENDIENTE (MONTAJE A CIEGAS, SIN CONTEO FÍSICO).";
            Checklist6Bultos = false;
        }

        RecalculateChecklistProgress();
    }

    // ==========================================
    // PIPELINE EXECUTION & DATA BINDING
    // ==========================================
    [RelayCommand]
    public void BrowseQcFile()
    {
        var dlg = new OpenFileDialog
        {
            Filter = "Archivos de Control de Calidad (*.xlsm;*.xlsx)|*.xlsm;*.xlsx|Todos los archivos (*.*)|*.*",
            Title = "Seleccionar libro de Control de Calidad (QC)"
        };
        if (dlg.ShowDialog() == true)
        {
            QcFilePath = dlg.FileName;
            StatusMessage = $"QC seleccionado: {Path.GetFileName(dlg.FileName)}";
        }
    }

    [RelayCommand]
    public void BrowseClosureTemplate()
    {
        var dlg = new OpenFileDialog
        {
            Filter = "Plantillas de Cierre (*.xlsm;*.xlsx)|*.xlsm;*.xlsx|Todos los archivos (*.*)|*.*",
            Title = "Seleccionar plantilla corporativa de Cierre de Recepción"
        };
        if (dlg.ShowDialog() == true)
        {
            ClosureTemplatePath = dlg.FileName;
            StatusMessage = $"Plantilla seleccionada: {Path.GetFileName(dlg.FileName)}";
        }
    }

    [RelayCommand]
    public void BrowseSupplierPackingList()
    {
        var dlg = new OpenFileDialog
        {
            Filter = "Packing List (Excel, CSV o PDF; imágenes requieren OCR) (*.xls;*.xlsx;*.xlsm;*.csv;*.pdf;*.png;*.jpg;*.jpeg;*.tif;*.tiff)|*.xls;*.xlsx;*.xlsm;*.csv;*.pdf;*.png;*.jpg;*.jpeg;*.tif;*.tiff|Todos los archivos (*.*)|*.*",
            Title = "Seleccionar uno o varios Packing Lists del proveedor (Ctrl+Clic)",
            Multiselect = true
        };
        if (dlg.ShowDialog() == true)
        {
            SupplierPackingListPath = string.Join("; ", dlg.FileNames);
            StatusMessage = dlg.FileNames.Length == 1
                ? $"Packing List seleccionado: {Path.GetFileName(dlg.FileName)}"
                : $"Packing Lists seleccionados ({dlg.FileNames.Length}): {string.Join(" + ", dlg.FileNames.Select(Path.GetFileName))}";
        }
    }

    [RelayCommand]
    public void ClearSupplierPackingList()
    {
        SupplierPackingListPath = "";
        StatusMessage = "Packing List del proveedor limpiado.";
    }

    [RelayCommand]
    public void ExecuteReconciliation()
    {
        bool hasQc = !string.IsNullOrWhiteSpace(QcFilePath) && File.Exists(QcFilePath);
        bool hasClosure = !string.IsNullOrWhiteSpace(ClosureTemplatePath) && File.Exists(ClosureTemplatePath);

        if (!hasClosure && !hasQc)
        {
            StatusMessage = "Seleccione al menos una plantilla de Cierre (y opcionalmente el archivo de Control de Calidad QC).";
            return;
        }

        IsBusy = true;
        StatusMessage = "Ejecutando conciliación 3-Way en streaming...";

        try
        {
            var options = new ReceivingPipelineOptions
            {
                QcFilePath = QcFilePath,
                ClosureTemplatePath = ClosureTemplatePath,
                SafetyGuard = _safetyGuard,
                ExcludeZeroTotalFromStripsAndBultos = false
            };

            ReceivingPipelineResult result = ReceivingPipeline.Execute(options);
            IReadOnlyList<string> packingListPaths = SupplierPackingListReader.ParseFilePaths(SupplierPackingListPath);
            if (packingListPaths.Count > 0)
            {
                string joinedPaths = string.Join("; ", packingListPaths);
                IReadOnlyList<SupplierPackingListRow> supplierRows = SupplierPackingListReader.ReadMany(packingListPaths);
                var review = new SupplierPackingListReviewWindow(
                    joinedPaths,
                    supplierRows,
                    result.DeclaredItems,
                    result.QcReport.Items)
                {
                    Owner = Application.Current.MainWindow
                };
                if (review.ShowDialog() != true)
                {
                    StatusMessage = "Importación del Packing List cancelada; no se aplicaron valores.";
                    return;
                }

                IReadOnlyDictionary<string, SupplierPackingListOverride> overrides =
                    review.AcceptedOverrides ?? new Dictionary<string, SupplierPackingListOverride>();
                if (overrides.Count > 0)
                {
                    options = options with
                    {
                        SupplierPackingListPath = joinedPaths,
                        SupplierPackingListOverrides = overrides
                    };
                    result = ReceivingPipeline.Execute(options);
                }
            }
            LastReconciliationResult = result;

            PopulateResults(result);
            UpdateChecklistDynamicLabels();

            if (result.Comparison.IsBlindReceiving)
            {
                StatusMessage = $"AVISO: Montaje a ciegas detectado (Facturado: {result.Comparison.TotalDeclaredUnits:N0} UN | Físico: 0 UN). Cierre preliminar en espera de descarga física.";
            }
            else
            {
                StatusMessage = $"Conciliación exitosa: Contenedor {result.ContainerId} | {result.Comparison.ActiveStylesCount} estilos activos procesados.";
            }
        }
        catch (Exception ex)
        {
            StatusMessage = $"Error durante la conciliación: {ex.Message}";
        }
        finally
        {
            IsBusy = false;
        }
    }

    partial void OnIncludeZeroRowsInExcelStripsChanged(bool value) => RebuildExcelStripsAndPreview();

    /// <summary>Rebuilds Tira 1/2 paste strips and the Excel preview grid according to alignment mode.</summary>
    public void RebuildExcelStripsAndPreview()
    {
        ExcelPreviewItems.Clear();
        if (LastReconciliationResult is null)
        {
            Tira1AsAtText = "";
            Tira2AwAyText = "";
            ExcelStripsAlignmentSummary = "";
            return;
        }

        IReadOnlyList<BultosPresentationItem> sourceBultos = LastReconciliationResult.AllBultosItems.Count > 0
            ? LastReconciliationResult.AllBultosItems
            : LastReconciliationResult.BultosItems;

        (Tira1AsAtText, Tira2AwAyText) = ReceivingPipeline.FormatPasteStrips(sourceBultos, IncludeZeroRowsInExcelStrips);

        foreach (DiscrepancyItem item in LastReconciliationResult.Comparison.Items)
        {
            if (IncludeZeroRowsInExcelStrips || !item.IsZeroTotal)
                ExcelPreviewItems.Add(item);
        }

        ExcelStripsAlignmentSummary = BuildAlignmentSummary(LastReconciliationResult.Comparison.Items, IncludeZeroRowsInExcelStrips);
    }

    private static string BuildAlignmentSummary(IReadOnlyList<DiscrepancyItem> items, bool includeZeroRows)
    {
        if (items.Count == 0)
            return "";

        int total = items.Count;
        List<int> zeroRows = items
            .Where(i => i.IsZeroTotal && i.SourceRow > 0)
            .Select(i => i.SourceRow)
            .OrderBy(r => r)
            .ToList();
        int active = items.Count(i => !i.IsZeroTotal);
        int firstRow = items.Where(i => i.SourceRow > 0).Select(i => i.SourceRow).DefaultIfEmpty(13).Min();
        string ranges = FormatRowRanges(zeroRows);

        if (includeZeroRows)
        {
            return zeroRows.Count > 0
                ? $"Pegado 1:1 en CIERRE RECEP desde fila {firstRow}: {total} filas ({active} activos + {zeroRows.Count} en cero que no llegaron: filas {ranges})."
                : $"Pegado 1:1 en CIERRE RECEP desde fila {firstRow}: {total} filas activas.";
        }

        return zeroRows.Count > 0
            ? $"Modo compacto (sin filas en cero): {active} filas activas ({zeroRows.Count} filas en cero omitidas: filas {ranges} — usar solo si eliminó esas filas en Excel)."
            : $"Modo compacto: {active} filas activas.";
    }

    private static string FormatRowRanges(IReadOnlyList<int> sortedRows)
    {
        if (sortedRows.Count == 0)
            return "";

        var parts = new List<string>();
        int start = sortedRows[0];
        int end = sortedRows[0];
        for (int i = 1; i < sortedRows.Count; i++)
        {
            if (sortedRows[i] == end + 1)
            {
                end = sortedRows[i];
                continue;
            }
            parts.Add(start == end ? start.ToString() : $"{start}-{end}");
            start = sortedRows[i];
            end = sortedRows[i];
        }
        parts.Add(start == end ? start.ToString() : $"{start}-{end}");
        return string.Join(", ", parts);
    }

    private void PopulateResults(ReceivingPipelineResult result)
    {
        RebuildExcelStripsAndPreview();

        Discrepancies.Clear();
        PrepacksWithBom.Clear();
        foreach (var item in result.Comparison.Items)
        {
            Discrepancies.Add(item);
            if (item.Children.Count > 0)
            {
                PrepacksWithBom.Add(item);
            }
        }
        SelectedBomPrepack = PrepacksWithBom.FirstOrDefault();

        BultosItems.Clear();
        foreach (var b in result.BultosItems)
        {
            BultosItems.Add(b);
        }

        TotalBultosDescarga = BultosItems.Sum(b => b.PhysicalCartons);
        TotalBultosPl = BultosItems.Sum(b => b.DeclaredCartons);
        DifBultos = TotalBultosDescarga - TotalBultosPl;
        TotalBultosEnteros = BultosItems.Sum(b => b.FullCartons);
        TotalBultosComplementos = BultosItems.Sum(b => b.ComplementCartons);

        ApplyDiscrepancyFilter();
        ApplyBultosFilter();
        ApplyInspectorFilter();

        // Update Executive KPI Strip
        KpiContainerId = result.ContainerId;
        KpiPoNumber = result.DeclaredItems.FirstOrDefault(d => !string.IsNullOrWhiteSpace(d.OrderPo43))?.OrderPo43 ?? "-";
        KpiPedidoNumber = result.Comparison.Items.FirstOrDefault()?.OrderPo43 ?? "-";
        KpiTotalStyles = result.Comparison.ActiveStylesCount;
        KpiCleanStyles = result.Comparison.CleanMaterialsCount;
        KpiDiscrepantStyles = result.Comparison.DiscrepantMaterialsCount;
        KpiDeclaredUnits = result.Comparison.TotalDeclaredUnits;
        KpiPhysicalUnits = result.Comparison.TotalPhysicalUnits;
        KpiDeltaUnits = result.Comparison.NetUnitDifference;
        KpiDeclaredCartons = result.Comparison.TotalDeclaredCartons;
        KpiPhysicalCartons = result.Comparison.TotalPhysicalCartons;
        KpiDeltaCartons = result.Comparison.NetCartonDifference;
        KpiRevueltoPairs = result.Comparison.RevueltoPairsCount;

        IsBlindReceiving = result.Comparison.IsBlindReceiving;
        KpiDamagedUnits = result.Comparison.TotalDamagedUnits;

        ContainerId = result.ContainerId;
        Po43Number = KpiPoNumber;
    }

    // ==========================================
    // VALIDADOR SAP (PORTAPAPELES)
    // ==========================================
    [RelayCommand]
    public void LoadSapSample()
    {
        SapRawPasteText = "Material\tDescripcion\tCantidad\tBultos\n" +
                          "000000001455102001\tCAMISETA ALGODON BASICA\t600.00\t10\n" +
                          "1.455102002E+09\tJEANS SLIM FIT INDIGO\t1,200\t20\n" +
                          "1455102003.0\tBLUSA POPELINA BLANCA\t(48)\t1\n" +
                          "1E2\tETIQUETA ALFANUMERICA\t$-50.00\t0";
        StatusMessage = "Datos de muestra de SAP cargados.";
    }

    [RelayCommand]
    public void SanitizeSapClipboard()
    {
        SapPasteError = "";
        if (string.IsNullOrWhiteSpace(SapRawPasteText))
        {
            SapPasteError = "El cuadro de texto está vacío. Pegue datos de SAP antes de validar.";
            return;
        }

        try
        {
            SanitizedTable = SapClipboardSanitizer.SanitizeSapTable(SapRawPasteText);
            SapSanitizedHeaders.Clear();
            foreach (var h in SanitizedTable.Headers)
                SapSanitizedHeaders.Add(h);

            SapSanitizedRows.Clear();
            foreach (var r in SanitizedTable.Rows)
                SapSanitizedRows.Add(r);

            SapDelimiterLabel = SanitizedTable.DelimiterLabel;
            StatusMessage = $"Tabla SAP sanitizada: {SanitizedTable.RowCount} filas limpias ({SanitizedTable.DelimiterLabel}).";
        }
        catch (Exception ex)
        {
            SapPasteError = $"Error al procesar: {ex.Message}";
        }
    }

    [RelayCommand]
    public void CopyCleanTsv()
    {
        if (SanitizedTable == null || string.IsNullOrWhiteSpace(SanitizedTable.CleanTsv))
        {
            StatusMessage = "No hay tabla sanitizada para copiar.";
            return;
        }

        try
        {
            Clipboard.SetText(SanitizedTable.CleanTsv);
            StatusMessage = "TSV limpio copiado al portapapeles. Listo para pegar en Excel o SAP.";
        }
        catch (Exception ex)
        {
            StatusMessage = $"Error al copiar: {ex.Message}";
        }
    }

    // ==========================================
    // EXPORT & CLIPBOARD ACTIONS
    // ==========================================
    [RelayCommand]
    public void CopyTira1AsAt()
    {
        if (string.IsNullOrWhiteSpace(Tira1AsAtText))
        {
            StatusMessage = "No hay datos de Tira 1 para copiar. Ejecute la conciliación primero.";
            return;
        }

        try
        {
            Clipboard.SetText(Tira1AsAtText);
            StatusMessage = "Tira 1 (AS:AT - Bultos y Unidades Físicas) copiada al portapapeles.";
        }
        catch (Exception ex)
        {
            StatusMessage = $"Error al copiar al portapapeles: {ex.Message}";
        }
    }

    [RelayCommand]
    public void CopyTira2AwAy()
    {
        if (string.IsNullOrWhiteSpace(Tira2AwAyText))
        {
            StatusMessage = "No hay datos de Tira 2 para copiar. Ejecute la conciliación primero.";
            return;
        }

        try
        {
            Clipboard.SetText(Tira2AwAyText);
            StatusMessage = "Tira 2 (AW:AY - Packing List y Empaque) copiada al portapapeles.";
        }
        catch (Exception ex)
        {
            StatusMessage = $"Error al copiar al portapapeles: {ex.Message}";
        }
    }

    [RelayCommand]
    public void ExportMacroSafeXlsm()
    {
        if (LastReconciliationResult == null)
        {
            StatusMessage = "Ejecute la conciliación primero antes de exportar.";
            return;
        }

        var dlg = new SaveFileDialog
        {
            Filter = "Libro de Excel habilitado para macros (*.xlsm)|*.xlsm",
            FileName = $"{KpiContainerId}_Cierre_Oficial_Cuadrado.xlsm",
            Title = "Guardar Cierre Oficial Macro-Safe (.xlsm)"
        };

        if (dlg.ShowDialog() == true)
        {
            try
            {
                var exportRes = ClosureExporter.Export(
                    ClosureTemplatePath,
                    dlg.FileName,
                    LastReconciliationResult.Comparison,
                    LastReconciliationResult.QcReport,
                    _safetyGuard);

                XlsmVbaSha256Result = exportRes.Validation.OutputHashes?.VbaProjectSha256 ?? "N/A";
                XlsmSha256Preserved = exportRes.Validation.VbaProjectHashPreserved;

                StatusMessage = $"Exportación Macro-Safe completada: {Path.GetFileName(dlg.FileName)} (SHA-256 VBA Preservado: {XlsmSha256Preserved}).";
            }
            catch (Exception ex)
            {
                StatusMessage = $"Error al exportar: {ex.Message}";
            }
        }
    }

    [RelayCommand]
    public void OpenDiagnosticGuideForDiscrepancy(DiscrepancyItem item)
    {
        if (item is null) return;

        DiagnosticGuide? matchedGuide = null;
        if (item.DiscrepancyType is DiscrepancyType.Shortage)
        {
            matchedGuide = DiagnosticGuides.FirstOrDefault(g => g.GuideId.Contains("FALTANTE", StringComparison.OrdinalIgnoreCase));
        }
        else if (item.DiscrepancyType is DiscrepancyType.Overage)
        {
            matchedGuide = DiagnosticGuides.FirstOrDefault(g => g.GuideId.Contains("SOBRANTE", StringComparison.OrdinalIgnoreCase));
        }
        else if (item.DiscrepancyType is DiscrepancyType.RevueltoCandidate)
        {
            matchedGuide = DiagnosticGuides.FirstOrDefault(g => g.GuideId.Contains("REVUELTO", StringComparison.OrdinalIgnoreCase));
        }

        if (matchedGuide is not null)
        {
            SelectedDiagnosticGuide = matchedGuide;
            SelectedTabIndex = 7; // Jump directly to SAP & Wiki Tab (Index 7)
            WikiSubTab = 1;      // Jump to Guías tab inside Wiki
            StatusMessage = $"Abriendo guía de diagnóstico para discrepancia '{item.DiscrepancyType}' del material {item.MaterialCode}.";
        }
        else
        {
            StatusMessage = $"No se encontró una guía específica para el tipo de discrepancia '{item.DiscrepancyType}'.";
        }
    }

    [RelayCommand]
    private void SearchSap()
    {
        FilteredSapTransactions.Clear();
        string q = (SapSearchQuery ?? "").Trim().ToLowerInvariant();

        foreach (var t in DefaultSapCatalog.Transactions)
        {
            if (string.IsNullOrWhiteSpace(q) ||
                t.Code.ToLowerInvariant().Contains(q) ||
                t.Title.ToLowerInvariant().Contains(q) ||
                t.Purpose.ToLowerInvariant().Contains(q))
            {
                FilteredSapTransactions.Add(t);
            }
        }
    }

    // ==========================================
    // DAILY LOG & FORMULAS (BACKWARD COMPAT)
    // ==========================================
    partial void OnStage1CustomsChanged(CustomsDuaStage value) => RecalculateDailyLogFormulas();
    partial void OnStage2SapIntakeChanged(SapIntakeStage value) => RecalculateDailyLogFormulas();
    partial void OnStage3BlindSetupChanged(BlindSetupStage value) => RecalculateDailyLogFormulas();
    partial void OnStage4QualityControlChanged(QualityControlStage value) => RecalculateDailyLogFormulas();
    partial void OnStage5ReceptionClosureChanged(ReceptionClosureStage value) => RecalculateDailyLogFormulas();
    partial void OnStage6DispatchClosureChanged(DispatchClosureStage value) => RecalculateDailyLogFormulas();
    partial void OnSelectedSaludoChanged(Saludo value) => RecalculateDailyLogFormulas();
    partial void OnContainerIdChanged(string value) => RecalculateDailyLogFormulas();
    partial void OnEntrega18NumberChanged(string value) => RecalculateDailyLogFormulas();

    public void RecalculateDailyLogFormulas()
    {
        var entry = new DailyLogEntry
        {
            ContainerId = ContainerId,
            Po43Numbers = string.IsNullOrWhiteSpace(Po43Number) ? Array.Empty<string>() : new[] { Po43Number },
            Pedido41 = string.IsNullOrWhiteSpace(Pedido41Number) ? null : Pedido41Number,
            EntregaVl31n = string.IsNullOrWhiteSpace(Entrega18Number) ? null : Entrega18Number,
            Greeting = SelectedSaludo,
            Stage1Customs = Stage1Customs,
            Stage2SapIntake = Stage2SapIntake,
            Stage3BlindSetup = Stage3BlindSetup,
            Stage4QualityControl = Stage4QualityControl,
            Stage5ReceptionClosure = Stage5ReceptionClosure,
            Stage6DispatchClosure = Stage6DispatchClosure
        };

        MasterContainerState state = DailyLogLifecycleValidator.ComputeMasterState(entry);
        ComputedColumnO = DailyLogCatalogs.ToExcelString(state);

        if (!string.IsNullOrWhiteSpace(Entrega18Number) && Entrega18Number.Trim() != "-")
        {
            string saludoText = DailyLogCatalogs.ToExcelString(SelectedSaludo);
            if (saludoText == "-") saludoText = "Buenos días";
            string rawContainer = string.IsNullOrWhiteSpace(ContainerId) ? "[CONTENEDOR]" : ContainerId.Replace("IMP-", "", StringComparison.OrdinalIgnoreCase).Trim();
            ComputedColumnR = $"{saludoText}, Se informa que el ingreso a nivel de sistema del Contenedor {rawContainer}, quedo listo.";
        }
        else
        {
            ComputedColumnR = "-";
        }
    }

    [RelayCommand]
    public void GenerateSapClipboardNotification()
    {
        RecalculateDailyLogFormulas();

        if (string.IsNullOrWhiteSpace(ContainerId))
        {
            StatusMessage = "Indique al menos el número de contenedor.";
            return;
        }

        ClipboardSummary = $"*RECEPCIÓN CONTENEDOR {ContainerId}*\n" +
                           $"PO: {Po43Number}\n" +
                           $"Pedido: {Pedido41Number}\n" +
                           $"Entrega: {Entrega18Number}\n" +
                           $"Tarea EWM: {EwmTaskNumber}\n" +
                           $"HU: {HandlingUnit}\n" +
                           $"Etapa Actual (Col O): {ComputedColumnO}\n" +
                           $"Notificación SAP (Col R): {ComputedColumnR}";

        try
        {
            Clipboard.SetText(ClipboardSummary);
            StatusMessage = "Resumen y notificación SAP copiados al portapapeles.";
        }
        catch
        {
            StatusMessage = "Resumen generado con éxito.";
        }
    }

    private void InitializeSopManualText()
    {
        SopManualText =
@"MANUAL INTEGRAL DE PROCESOS CEDI C001 — TIENDAS EKONO / ALMACEMA (v1.6)

1. REGLA CARDINAL DE DISCREPANCIAS Y 3-WAY
- Ninguna fuente aislada tiene autoridad absoluta: el cierre exige cuadre entre Aduana/PO (43/41), Muelle (CONTROL DATA) y SAP (MB51 101-102).
- Faltantes y sobrantes NUNCA se compensan algebraicamente entre sí (Regla Cardinal).
- En CONTROL DATA tomar SIEMPRE 'TOTAL DE UNIDADES' (ALISTO + A001 + A004 + Especial), nunca solo ALISTO.

2. INGRESO SAP S/4HANA + EMBEDDED EWM (C001)
- Solo Pedidos de Nacionalización 41... en ingresos (ME80FN: Tipo F, 9 cols hasta UMP, Alm. A001).
- Monitor (/SCWM/MON): Atributos masivos Z1 / C001 / ZALB / PICK / Z001.
- VL31N (Ident. ext. = IMP-XXX) -> /SCWM/PRDI Embalar (Ctrl+F3, Mat. 8000018, HU 18 dígitos) -> salir/reentrar PRDI -> Tarea hacia CLARIFICACION -> Confi.tarea.alma.fondo (doble Status C).
- /SCWM/RFUI (C001, TermEstán. YE00): atajo 522 (05-02-02), ClProc Y999, TipUMp Z002 -> UbicDest IMP-XXX.

3. REGLA DEL BULTO CERO Y EMPAQUE CANÓNICO
- Líneas sin movimiento o diferidas (Parte B/C en RADAR): 0 en AS:AT y AW:AY (nunca bulto fantasma 1).
- Formato canónico: '8*48 1*36' (complemento) vs '8*48 +36' (unidades sueltas sin caja extra).

4. 5 COMPUERTAS ANTES DE NCR Y FLUJO COMPLETO SOP-NCR-01 (40...)
- Compuertas: (1) CC aprobado (Montaje a Ciegas = NCR $0.00), (2) 4 destinos sumados, (3) Descartar Parte B en RADAR, (4) Descartar Revuelto en EINA/STPO, (5) Cuadre MB51 (101-102).
- Flujo NCR (solo faltante/daño confirmado):
  1) /SCWM/PACK (C001 / AC03 / UM 1 -> F8): crear HU 8000021 en AJUSTES <USUARIO>.
  2) /SCWM/RFUI 427: extraer unidades desde UMpOr (IMP) hacia HU nueva 8000021.
  3) /SCWM/RFUI 522 (Y999 / Z002): mover HU nueva a ubicación NOTAS DE CREDITO.
  4) /SCWM/MON: Modificar clase de stock F1->Q3 (si es F2, hacer F2->F1->Q3; nunca F2->Q3 directo), marcar Cantidad total.
  5) MM60 (Material + C001 -> GCP y Precio CRC) ÷ tipo de cambio compra más bajo BCCR (PROHIBIDO VKP2).
  6) ME21N: seleccionar primero 'Devol. prov. Importac.', CIMP, GCP, Sociedad 1000, A001/C001, texto bilingüe + INVOICE, grabar 1 sola vez -> 40... + PDF + PPT + 2 copias.

5. BTS (SOBRANTES / REVUELTOS), DESPACHO (641) Y ELIMINACIÓN EN 45...
- BTS (solo sobrantes, revueltos y saldos PRK -> Outlet): el cierre NO sale hasta despachar el último BTS. Pedidos 8000 trabados: Monitor (Cola mensajes) + /SCWM/ERP_STOCKCHECK + MB5T uno por uno.
- Cierre Despacho (CIERRE DESP): calcular SIEMPRE 1° Unidades (= Distribuida × Curva) y 2° Bultos (= Unidades ÷ Empaque). Checklist de 11 docs (1-4 impresos, 5-11 digitales).
- Eliminar posiciones en Pedidos 45... (SOP-IMP-06B): ME80FN (Ctd.máx. y Tipo vacíos) -> doble clic en 45... (ME23N) -> F7 -> marcar filas -> Basurero (Borrar) -> Sí -> Ctrl+S -> Grabar.
- Ajustes de inventario EWM (/SCWM/DIFF_ANALYZER): 711 = BAJA (- stock), 712 = ALZA (+ stock).
- Exportación Macro-Safe .xlsm: preserva xl/vbaProject.bin y valida SHA-256 antes y después.";
    }
}
