using System.Collections.ObjectModel;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Data;
using Acr.Core.Models;
using Acr.Infrastructure.Excel;
using Acr.Infrastructure.Receiving;
using CommunityToolkit.Mvvm.ComponentModel;

namespace Acr.Desktop;

/// <summary>Operator review surface for matching supplier list rows and accepting declared fields.</summary>
public sealed class SupplierPackingListReviewWindow : Window
{
    private readonly DataGrid _grid;
    private readonly ObservableCollection<PackingListReviewRow> _rows;
    private readonly string _sourceFile;
    private readonly HashSet<string> _validTargetCodes;
    private readonly IReadOnlyDictionary<string, DeclaredItem> _declaredByCode;
    private readonly IReadOnlyDictionary<string, QcInspectionItem> _qcByCode;

    public IReadOnlyDictionary<string, SupplierPackingListOverride>? AcceptedOverrides { get; private set; }

    public SupplierPackingListReviewWindow(
        string sourceFile,
        IReadOnlyList<SupplierPackingListRow> supplierRows,
        IReadOnlyList<DeclaredItem> declaredItems,
        IReadOnlyList<QcInspectionItem> qcItems)
    {
        _sourceFile = sourceFile;
        Title = "Revisar Packing List del proveedor";
        Width = 1280;
        Height = 640;
        MinWidth = 960;
        MinHeight = 440;
        WindowStartupLocation = WindowStartupLocation.CenterOwner;
        ResizeMode = ResizeMode.CanResize;

        _declaredByCode = SupplierPackingListMatcher.BuildAggregatedDeclaredMap(declaredItems);
        _validTargetCodes = _declaredByCode.Keys.ToHashSet(StringComparer.OrdinalIgnoreCase);
        _qcByCode = BuildQcByCodeMap(qcItems);

        IReadOnlyList<MatchedSupplierPackingListGroup> matchedGroups =
            SupplierPackingListMatcher.MatchRows(supplierRows, declaredItems);
        _rows = new ObservableCollection<PackingListReviewRow>(
            matchedGroups.Select(BuildReviewRow).ToList());

        Content = BuildLayout(sourceFile, out _grid);
    }

    private static Dictionary<string, QcInspectionItem> BuildQcByCodeMap(IReadOnlyList<QcInspectionItem> qcItems)
    {
        var map = new Dictionary<string, QcInspectionItem>(StringComparer.OrdinalIgnoreCase);
        foreach (QcInspectionItem item in qcItems)
        {
            if (item.IsChildSku) continue;
            string norm = SupplierPackingListMatcher.NormalizeMaterialCode(item.MaterialCode);
            if (norm.Length > 0)
                map.TryAdd(norm, item);
        }
        return map;
    }

    private PackingListReviewRow BuildReviewRow(MatchedSupplierPackingListGroup matched)
    {
        IReadOnlyList<MaterialCandidateOption> candidates = BuildCandidateOptions(matched.VendorCandidateCodes);
        var row = new PackingListReviewRow
        {
            SupplierCode = matched.SupplierCode,
            Color = matched.Color,
            Description = matched.Description,
            MatchType = matched.MatchType,
            SourceLocation = matched.SourceLocation,
            SourceRows = matched.SourceRows,
            Units = matched.Units,
            Cartons = matched.Cartons,
            ConfidencePercent = matched.ConfidencePercent,
            SuggestedMaterialCode = matched.SuggestedMaterialCode,
            CandidateOptions = candidates,
            TargetMaterialCode = matched.TargetMaterialCode,
            AcceptUnits = matched.AutoAcceptUnits,
            AcceptCartons = matched.AutoAcceptCartons
        };
        RefreshTargetMetrics(row, autoSelectIfValid: false);
        row.TargetMaterialChanged = targetRow => RefreshTargetMetrics(targetRow, autoSelectIfValid: true);
        return row;
    }

    private IReadOnlyList<MaterialCandidateOption> BuildCandidateOptions(IReadOnlyList<string> preferredCodes)
    {
        var options = new List<MaterialCandidateOption>
        {
            new("", "(Sin asignar / omitir)")
        };
        var added = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        foreach (string code in preferredCodes)
        {
            string norm = SupplierPackingListMatcher.NormalizeMaterialCode(code);
            if (added.Add(norm) && _declaredByCode.TryGetValue(norm, out DeclaredItem? item))
                options.Add(FormatCandidateOption(item));
        }

        foreach (DeclaredItem item in _declaredByCode.Values.OrderBy(x => x.MaterialCode, StringComparer.OrdinalIgnoreCase))
        {
            string norm = SupplierPackingListMatcher.NormalizeMaterialCode(item.MaterialCode);
            if (added.Add(norm))
                options.Add(FormatCandidateOption(item));
        }
        return options;
    }

    private static MaterialCandidateOption FormatCandidateOption(DeclaredItem item) =>
        new(item.MaterialCode, $"{item.MaterialCode} — {item.Description} ({item.DeclaredUnits:N0} u)");

    private void RefreshTargetMetrics(PackingListReviewRow row, bool autoSelectIfValid)
    {
        string norm = SupplierPackingListMatcher.NormalizeMaterialCode(row.TargetMaterialCode);
        if (norm.Length > 0 && _declaredByCode.TryGetValue(norm, out DeclaredItem? target))
        {
            _qcByCode.TryGetValue(norm, out QcInspectionItem? qc);
            row.ClosureUnits = target.PackingListUnits ?? target.DeclaredUnits;
            row.ClosureCartons = target.DeclaredCartons;
            row.QcUnits = qc?.CalculationResult?.CalculatedUnits;
            row.QcCartons = qc?.CalculationResult?.CalculatedCartons;
            if (autoSelectIfValid && row.ConfidencePercent >= 85)
            {
                row.AcceptUnits = row.Units.HasValue;
                row.AcceptCartons = row.Cartons.HasValue;
            }
        }
        else
        {
            row.ClosureUnits = null;
            row.ClosureCartons = null;
            row.QcUnits = null;
            row.QcCartons = null;
            if (autoSelectIfValid)
            {
                row.AcceptUnits = false;
                row.AcceptCartons = false;
            }
        }
    }

    private DockPanel BuildLayout(string sourceFile, out DataGrid grid)
    {
        var root = new DockPanel { Margin = new Thickness(12) };
        var title = new TextBlock
        {
            Text = $"Documento: {Path.GetFileName(sourceFile)} — Revise la coincidencia y marque los campos que desea usar.",
            FontWeight = FontWeights.SemiBold,
            Margin = new Thickness(0, 0, 0, 10),
            TextWrapping = TextWrapping.Wrap,
            ToolTip = "Archivo proveedor que se está revisando. Los valores solo se aplican después de confirmar."
        };
        DockPanel.SetDock(title, Dock.Top);
        root.Children.Add(title);

        var bulkSelection = BuildToolbar();
        DockPanel.SetDock(bulkSelection, Dock.Top);
        root.Children.Add(bulkSelection);

        grid = CreateReviewGrid();
        var buttons = BuildBottomButtons();
        DockPanel.SetDock(buttons, Dock.Bottom);
        root.Children.Add(buttons);
        root.Children.Add(grid);
        return root;
    }

    private WrapPanel BuildToolbar()
    {
        var panel = new WrapPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 0, 0, 8) };
        AddBulkButton(panel, "Marcar todas las unidades", "Selecciona las unidades disponibles en todas las filas, incluso las que tengan confianza OCR baja.", () => SetAll(row => row.AcceptUnits = row.Units.HasValue));
        AddBulkButton(panel, "Marcar todos los bultos", "Selecciona los bultos disponibles en todas las filas, incluso las que tengan confianza OCR baja.", () => SetAll(row => row.AcceptCartons = row.Cartons.HasValue));
        AddBulkButton(panel, "Marcar todo", "Selecciona unidades y bultos disponibles en todas las filas.", () => SetAll(row =>
        {
            row.AcceptUnits = row.Units.HasValue;
            row.AcceptCartons = row.Cartons.HasValue;
        }));
        AddBulkButton(panel, "Desmarcar todo", "Quita la selección de unidades y bultos en todas las filas.", () => SetAll(row =>
        {
            row.AcceptUnits = false;
            row.AcceptCartons = false;
        }));
        AddBulkButton(panel, "Duplicar fila (dividir material)", "Crea una copia de la fila seleccionada para repartir sus unidades/bultos entre dos materiales SAP.", DuplicateSelectedRow);
        return panel;
    }

    private DataGrid CreateReviewGrid()
    {
        var grid = new DataGrid
        {
            ItemsSource = _rows,
            AutoGenerateColumns = false,
            CanUserAddRows = false,
            CanUserDeleteRows = false,
            IsReadOnly = false,
            SelectionUnit = DataGridSelectionUnit.FullRow,
            FrozenColumnCount = 2,
            Margin = new Thickness(0, 0, 0, 10),
            ToolTip = "Revise los valores detectados, compare con el cierre y QC, y seleccione qué campos importar."
        };
        AddTextColumn(grid, "Código proveedor", nameof(PackingListReviewRow.SupplierCode), 115, true, "Código o referencia del artículo detectado en el documento del proveedor.");
        AddTextColumn(grid, "Color", nameof(PackingListReviewRow.Color), 105, true, "Color o variante detectada en el Packing List.");
        AddTextColumn(grid, "Descripción", nameof(PackingListReviewRow.Description), 160, true, "Descripción del producto detectada en el documento del proveedor.");
        AddTextColumn(grid, "Tipo coincidencia", nameof(PackingListReviewRow.MatchType), 140, true, "Indica si coincidió por Código SAP, MAT. PROVEEDOR, Color o Cantidad.");
        AddTextColumn(grid, "Ubicación fuente", nameof(PackingListReviewRow.SourceLocation), 145, true, "Página, hoja y fila de donde se extrajeron los valores.");
        AddTextColumn(grid, "Unidades PL", nameof(PackingListReviewRow.Units), 80, false, "Unidades declaradas por el proveedor. Puede corregir este valor antes de importarlo.");
        AddTextColumn(grid, "Bultos PL", nameof(PackingListReviewRow.Cartons), 70, false, "Bultos declarados por el proveedor. Puede corregir este valor antes de importarlo.");
        AddTextColumn(grid, "Unidades Cierre", nameof(PackingListReviewRow.ClosureUnits), 95, true, "Unidades de Packing List o Pedido 41 en la plantilla de cierre.");
        AddTextColumn(grid, "Bultos Cierre", nameof(PackingListReviewRow.ClosureCartons), 85, true, "Bultos de Packing List que ya están en la plantilla de cierre.");
        AddTextColumn(grid, "Unidades QC", nameof(PackingListReviewRow.QcUnits), 80, true, "Unidades físicas calculadas desde Control de Calidad.");
        AddTextColumn(grid, "Bultos QC", nameof(PackingListReviewRow.QcCartons), 70, true, "Bultos físicos calculados desde Control de Calidad.");
        AddTextColumn(grid, "OCR %", nameof(PackingListReviewRow.ConfidencePercent), 55, true, "Confianza promedio OCR. Valores menores a 85% quedan desmarcados.");
        AddTextColumn(grid, "PL − QC u", nameof(PackingListReviewRow.UnitsDifferenceFromQc), 75, true, "Diferencia entre unidades del proveedor y unidades físicas de QC.");
        AddTextColumn(grid, "PL − QC b", nameof(PackingListReviewRow.CartonsDifferenceFromQc), 75, true, "Diferencia entre bultos del proveedor y bultos físicos de QC.");
        AddTextColumn(grid, "Sugerencia", nameof(PackingListReviewRow.SuggestedMaterialCode), 120, true, "Candidatos sugeridos por MAT. PROVEEDOR o descripción.");
        AddTargetMaterialComboColumn(grid);
        AddCheckColumn(grid, "Usar u.", nameof(PackingListReviewRow.AcceptUnits), 65, "Marque para importar las unidades de Packing List.");
        AddCheckColumn(grid, "Usar b.", nameof(PackingListReviewRow.AcceptCartons), 65, "Marque para importar los bultos de Packing List.");
        return grid;
    }

    private StackPanel BuildBottomButtons()
    {
        var buttons = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right };
        var apply = new Button
        {
            Content = "Aplicar valores seleccionados",
            MinWidth = 190,
            Padding = new Thickness(12, 7, 12, 7),
            Margin = new Thickness(0, 0, 8, 0),
            IsDefault = true,
            ToolTip = "Confirma los campos seleccionados y los usa en esta conciliación y en la próxima exportación."
        };
        apply.Click += (_, _) => ApplyAndClose();
        var cancel = new Button
        {
            Content = "Cancelar",
            MinWidth = 90,
            Padding = new Thickness(12, 7, 12, 7),
            IsCancel = true,
            ToolTip = "Cierra la revisión y descarta los valores del proveedor para esta conciliación."
        };
        buttons.Children.Add(apply);
        buttons.Children.Add(cancel);
        return buttons;
    }

    private void DuplicateSelectedRow()
    {
        if (_grid.SelectedItem is not PackingListReviewRow selected)
            return;

        int index = _rows.IndexOf(selected);
        var copy = new PackingListReviewRow
        {
            SupplierCode = selected.SupplierCode,
            Color = selected.Color,
            Description = selected.Description,
            MatchType = selected.MatchType.Length > 0 ? $"{selected.MatchType} (dividida)" : "Dividida",
            SourceLocation = selected.SourceLocation,
            SourceRows = selected.SourceRows,
            Units = selected.Units,
            Cartons = selected.Cartons,
            ConfidencePercent = selected.ConfidencePercent,
            SuggestedMaterialCode = selected.SuggestedMaterialCode,
            CandidateOptions = selected.CandidateOptions,
            TargetMaterialCode = "",
            AcceptUnits = false,
            AcceptCartons = false
        };
        copy.TargetMaterialChanged = targetRow => RefreshTargetMetrics(targetRow, autoSelectIfValid: true);
        _rows.Insert(index >= 0 ? index + 1 : _rows.Count, copy);
        _grid.SelectedItem = copy;
    }

    private void AddBulkButton(Panel panel, string label, string tooltip, Action action)
    {
        var button = new Button
        {
            Content = label,
            Padding = new Thickness(9, 5, 9, 5),
            Margin = new Thickness(0, 0, 6, 0),
            ToolTip = tooltip
        };
        button.Click += (_, _) => action();
        panel.Children.Add(button);
    }

    private void SetAll(Action<PackingListReviewRow> update)
    {
        _grid.CommitEdit(DataGridEditingUnit.Cell, true);
        _grid.CommitEdit(DataGridEditingUnit.Row, true);
        foreach (PackingListReviewRow row in _rows)
            update(row);
    }

    private static void AddTextColumn(DataGrid grid, string header, string property, double width, bool readOnly, string tooltip)
    {
        var headerStyle = new Style(typeof(DataGridColumnHeader));
        headerStyle.Setters.Add(new Setter(FrameworkElement.ToolTipProperty, tooltip));
        var cellStyle = new Style(typeof(DataGridCell));
        cellStyle.Setters.Add(new Setter(FrameworkElement.ToolTipProperty,
            new Binding(property) { StringFormat = $"{header}: {{0}}" }));
        grid.Columns.Add(new DataGridTextColumn
        {
            Header = header,
            Binding = new Binding(property) { UpdateSourceTrigger = UpdateSourceTrigger.LostFocus },
            Width = new DataGridLength(width),
            IsReadOnly = readOnly,
            HeaderStyle = headerStyle,
            CellStyle = cellStyle
        });
    }

    private static void AddTargetMaterialComboColumn(DataGrid grid)
    {
        var headerStyle = new Style(typeof(DataGridColumnHeader));
        headerStyle.Setters.Add(new Setter(FrameworkElement.ToolTipProperty,
            "Seleccione de la lista o escriba el código SAP de la plantilla al que se aplicarán los valores."));

        var viewTemplate = new DataTemplate();
        var textFactory = new FrameworkElementFactory(typeof(TextBlock));
        textFactory.SetBinding(TextBlock.TextProperty, new Binding(nameof(PackingListReviewRow.TargetMaterialCode)));
        textFactory.SetValue(FrameworkElement.VerticalAlignmentProperty, VerticalAlignment.Center);
        textFactory.SetValue(FrameworkElement.MarginProperty, new Thickness(4, 0, 4, 0));
        viewTemplate.VisualTree = textFactory;

        var editTemplate = new DataTemplate();
        var comboFactory = new FrameworkElementFactory(typeof(ComboBox));
        comboFactory.SetValue(ComboBox.IsEditableProperty, false);
        comboFactory.SetValue(ComboBox.IsTextSearchEnabledProperty, true);
        comboFactory.SetValue(TextSearch.TextPathProperty, nameof(MaterialCandidateOption.MaterialCode));
        comboFactory.SetValue(ComboBox.SelectedValuePathProperty, nameof(MaterialCandidateOption.MaterialCode));
        comboFactory.SetValue(ComboBox.DisplayMemberPathProperty, nameof(MaterialCandidateOption.DisplayLabel));
        comboFactory.SetBinding(ItemsControl.ItemsSourceProperty, new Binding(nameof(PackingListReviewRow.CandidateOptions)));
        comboFactory.SetBinding(Selector.SelectedValueProperty, new Binding(nameof(PackingListReviewRow.TargetMaterialCode))
        {
            Mode = BindingMode.TwoWay,
            UpdateSourceTrigger = UpdateSourceTrigger.PropertyChanged
        });
        editTemplate.VisualTree = comboFactory;

        grid.Columns.Add(new DataGridTemplateColumn
        {
            Header = "Material de cierre (lista o código)",
            Width = new DataGridLength(245),
            HeaderStyle = headerStyle,
            CellTemplate = viewTemplate,
            CellEditingTemplate = editTemplate
        });
    }

    private static void AddCheckColumn(DataGrid grid, string header, string property, double width, string tooltip)
    {
        var headerStyle = new Style(typeof(DataGridColumnHeader));
        headerStyle.Setters.Add(new Setter(FrameworkElement.ToolTipProperty, tooltip));
        var cellStyle = new Style(typeof(DataGridCell));
        cellStyle.Setters.Add(new Setter(FrameworkElement.ToolTipProperty, tooltip));
        grid.Columns.Add(new DataGridCheckBoxColumn
        {
            Header = header,
            Binding = new Binding(property) { UpdateSourceTrigger = UpdateSourceTrigger.PropertyChanged },
            Width = new DataGridLength(width),
            HeaderStyle = headerStyle,
            CellStyle = cellStyle
        });
    }

    private void ApplyAndClose()
    {
        _grid.CommitEdit(DataGridEditingUnit.Cell, true);
        _grid.CommitEdit(DataGridEditingUnit.Row, true);

        bool hasInvalidAcceptedTarget = _rows.Any(row =>
            (row.AcceptUnits || row.AcceptCartons) &&
            !_validTargetCodes.Contains(SupplierPackingListMatcher.NormalizeMaterialCode(row.TargetMaterialCode)));
        if (hasInvalidAcceptedTarget)
        {
            MessageBox.Show(this,
                "Cada fila marcada para importar debe tener un Material de cierre que exista en la plantilla. Revise el código destino o desmarque los campos.",
                "Material destino no válido",
                MessageBoxButton.OK,
                MessageBoxImage.Warning);
            return;
        }

        var chosen = _rows
            .Where(row => !string.IsNullOrWhiteSpace(row.TargetMaterialCode) &&
                          _validTargetCodes.Contains(SupplierPackingListMatcher.NormalizeMaterialCode(row.TargetMaterialCode)) &&
                          ((row.AcceptUnits && row.Units.HasValue) || (row.AcceptCartons && row.Cartons.HasValue)))
            .GroupBy(row => SupplierPackingListMatcher.NormalizeMaterialCode(row.TargetMaterialCode), StringComparer.OrdinalIgnoreCase)
            .Where(group => group.Key.Length > 0);

        var overrides = new Dictionary<string, SupplierPackingListOverride>(StringComparer.OrdinalIgnoreCase);
        foreach (var group in chosen)
        {
            int? units = group.Any(row => row.AcceptUnits && row.Units.HasValue)
                ? group.Where(row => row.AcceptUnits && row.Units.HasValue).Sum(row => row.Units!.Value)
                : null;
            int? cartons = group.Any(row => row.AcceptCartons && row.Cartons.HasValue)
                ? group.Where(row => row.AcceptCartons && row.Cartons.HasValue).Sum(row => row.Cartons!.Value)
                : null;
            string unitsLocation = string.Join(", ", group
                .Where(row => row.AcceptUnits && row.Units.HasValue)
                .SelectMany(row => row.SourceRows.Where(source => source.Units.HasValue).Select(source => source.SourceLocation))
                .Distinct());
            string cartonsLocation = string.Join(", ", group
                .Where(row => row.AcceptCartons && row.Cartons.HasValue)
                .SelectMany(row => row.SourceRows.Where(source => source.Cartons.HasValue).Select(source => source.SourceLocation))
                .Distinct());
            overrides[group.Key] = new SupplierPackingListOverride(units, cartons, _sourceFile, unitsLocation, cartonsLocation);
        }

        AcceptedOverrides = overrides;
        DialogResult = true;
    }
}

public sealed partial class PackingListReviewRow : ObservableObject
{
    public Action<PackingListReviewRow>? TargetMaterialChanged { get; set; }

    [ObservableProperty] private string _supplierCode = "";
    [ObservableProperty] private string _color = "";
    [ObservableProperty] private string _description = "";
    [ObservableProperty] private string _matchType = "";
    [ObservableProperty] private string _sourceLocation = "";
    [ObservableProperty] private string _targetMaterialCode = "";
    [ObservableProperty] private string _suggestedMaterialCode = "";
    [ObservableProperty] private int? _units;
    [ObservableProperty] private int? _cartons;
    [ObservableProperty] private int? _closureUnits;
    [ObservableProperty] private int? _closureCartons;
    [ObservableProperty] private int? _qcUnits;
    [ObservableProperty] private int? _qcCartons;
    [ObservableProperty] private int _confidencePercent = 100;
    public int? UnitsDifferenceFromQc => Units.HasValue && QcUnits.HasValue ? Units.Value - QcUnits.Value : null;
    public int? CartonsDifferenceFromQc => Cartons.HasValue && QcCartons.HasValue ? Cartons.Value - QcCartons.Value : null;
    [ObservableProperty] private bool _acceptUnits;
    [ObservableProperty] private bool _acceptCartons;
    [ObservableProperty] private IReadOnlyList<SupplierPackingListRow> _sourceRows = Array.Empty<SupplierPackingListRow>();
    [ObservableProperty] private IReadOnlyList<MaterialCandidateOption> _candidateOptions = Array.Empty<MaterialCandidateOption>();

    partial void OnUnitsChanged(int? value) => OnPropertyChanged(nameof(UnitsDifferenceFromQc));
    partial void OnCartonsChanged(int? value) => OnPropertyChanged(nameof(CartonsDifferenceFromQc));
    partial void OnQcUnitsChanged(int? value) => OnPropertyChanged(nameof(UnitsDifferenceFromQc));
    partial void OnQcCartonsChanged(int? value) => OnPropertyChanged(nameof(CartonsDifferenceFromQc));
    partial void OnTargetMaterialCodeChanged(string value) => TargetMaterialChanged?.Invoke(this);
}
