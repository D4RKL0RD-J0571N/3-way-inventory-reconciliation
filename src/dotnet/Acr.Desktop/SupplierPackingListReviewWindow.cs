using System.Collections.ObjectModel;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Data;
using System.Windows.Media;
using Acr.Core.Models;
using Acr.Infrastructure.Excel;
using Acr.Infrastructure.Receiving;
using CommunityToolkit.Mvvm.ComponentModel;

namespace Acr.Desktop;

/// <summary>Operator review surface for matching supplier list rows (1:1 or 1:N) and accepting declared fields.</summary>
public sealed class SupplierPackingListReviewWindow : Window
{
    private readonly DataGrid _grid;
    private readonly TextBlock _unassignedBanner;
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
        Width = 1320;
        Height = 680;
        MinWidth = 980;
        MinHeight = 460;
        WindowStartupLocation = WindowStartupLocation.CenterOwner;
        ResizeMode = ResizeMode.CanResize;

        _declaredByCode = SupplierPackingListMatcher.BuildAggregatedDeclaredMap(declaredItems);
        _validTargetCodes = _declaredByCode.Keys.ToHashSet(StringComparer.OrdinalIgnoreCase);
        _qcByCode = BuildQcByCodeMap(qcItems);

        IReadOnlyList<MatchedSupplierPackingListGroup> matchedGroups =
            SupplierPackingListMatcher.MatchRows(supplierRows, declaredItems);
        _rows = new ObservableCollection<PackingListReviewRow>(
            matchedGroups.Select(BuildReviewRow).ToList());

        Content = BuildLayout(sourceFile, out _grid, out _unassignedBanner);
        RefreshUnassignedBanner();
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
        row.TargetMaterialChanged = targetRow =>
        {
            RefreshTargetMetrics(targetRow, autoSelectIfValid: true);
            RefreshUnassignedBanner();
        };
        return row;
    }

    private IReadOnlyList<MaterialCandidateOption> BuildCandidateOptions(IReadOnlyList<string> preferredCodes)
    {
        var options = new List<MaterialCandidateOption>();
        var added = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        foreach (string code in preferredCodes)
        {
            string norm = SupplierPackingListMatcher.NormalizeMaterialCode(code);
            if (added.Add(norm) && _declaredByCode.TryGetValue(norm, out DeclaredItem? item))
                options.Add(FormatCandidateOption(item));
        }

        foreach (DeclaredItem item in _declaredByCode.Values
            .OrderBy(x => x.SourceRow ?? int.MaxValue)
            .ThenBy(x => x.MaterialCode, StringComparer.OrdinalIgnoreCase))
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
        IReadOnlyList<string> codes = SupplierPackingListMatcher.ParseTargetMaterialCodes(row.TargetMaterialCode);
        bool allValid = codes.Count > 0 && codes.All(c => _validTargetCodes.Contains(c));

        if (allValid)
        {
            row.ClosureUnits = codes.Sum(c => _declaredByCode[c].PackingListUnits ?? _declaredByCode[c].DeclaredUnits);
            row.ClosureCartons = codes.Sum(c => _declaredByCode[c].DeclaredCartons);
            List<QcInspectionItem> matchedQc = codes
                .Where(c => _qcByCode.ContainsKey(c))
                .Select(c => _qcByCode[c])
                .ToList();
            row.QcUnits = matchedQc.Count > 0 ? matchedQc.Sum(q => q.CalculationResult?.CalculatedUnits ?? 0) : null;
            row.QcCartons = matchedQc.Count > 0 ? matchedQc.Sum(q => q.CalculationResult?.CalculatedCartons ?? 0) : null;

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

    private void RefreshUnassignedBanner()
    {
        if (_unassignedBanner is null) return;

        HashSet<string> assignedCodes = _rows
            .SelectMany(r => SupplierPackingListMatcher.ParseTargetMaterialCodes(r.TargetMaterialCode))
            .Where(c => _validTargetCodes.Contains(c))
            .ToHashSet(StringComparer.OrdinalIgnoreCase);

        List<DeclaredItem> missing = _declaredByCode.Values
            .Where(d => d.DeclaredUnits > 0 && !assignedCodes.Contains(SupplierPackingListMatcher.NormalizeMaterialCode(d.MaterialCode)))
            .OrderBy(d => d.SourceRow ?? int.MaxValue)
            .ThenBy(d => d.MaterialCode, StringComparer.OrdinalIgnoreCase)
            .ToList();

        if (missing.Count == 0)
        {
            _unassignedBanner.Text = "Cobertura completa: todos los materiales activos de la plantilla de cierre están asignados.";
            _unassignedBanner.Foreground = new SolidColorBrush(Color.FromRgb(22, 101, 52));
        }
        else
        {
            string preview = string.Join(" | ", missing.Take(8).Select(d => $"{d.MaterialCode} ({d.VendorMaterial}: {d.Description}, {d.DeclaredUnits:N0}u)"));
            if (missing.Count > 8)
                preview += $" ... (+{missing.Count - 8} más)";
            _unassignedBanner.Text = $"Materiales de cierre sin asignar ({missing.Count}): {preview}";
            _unassignedBanner.Foreground = new SolidColorBrush(Color.FromRgb(180, 83, 9));
        }
    }

    private DockPanel BuildLayout(string sourceFile, out DataGrid grid, out TextBlock unassignedBanner)
    {
        var root = new DockPanel { Margin = new Thickness(12) };
        IReadOnlyList<string> sourceFiles = SupplierPackingListReader.ParseFilePaths(sourceFile);
        string docLabel = sourceFiles.Count > 1
            ? $"Documentos ({sourceFiles.Count}): {string.Join(" + ", sourceFiles.Select(Path.GetFileName))}"
            : $"Documento: {Path.GetFileName(sourceFile)}";

        var title = new TextBlock
        {
            Text = $"{docLabel} — Revise la coincidencia (puede escribir o marcar uno o varios códigos SAP en 'Material de cierre', separados por coma).",
            FontWeight = FontWeights.SemiBold,
            Margin = new Thickness(0, 0, 0, 8),
            TextWrapping = TextWrapping.Wrap,
            ToolTip = "Archivo proveedor que se está revisando. Los valores solo se aplican después de confirmar."
        };
        DockPanel.SetDock(title, Dock.Top);
        root.Children.Add(title);

        var bulkSelection = BuildToolbar();
        DockPanel.SetDock(bulkSelection, Dock.Top);
        root.Children.Add(bulkSelection);

        unassignedBanner = new TextBlock
        {
            Margin = new Thickness(0, 0, 0, 8),
            FontSize = 11.5,
            FontWeight = FontWeights.SemiBold,
            TextWrapping = TextWrapping.Wrap,
            ToolTip = "Lista en vivo de los materiales de CIERRE RECEP que todavía no tienen una fila del Packing List asignada."
        };
        DockPanel.SetDock(unassignedBanner, Dock.Top);
        root.Children.Add(unassignedBanner);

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
        AddBulkButton(panel, "Duplicar fila (dividir material)", "Crea una copia de la fila seleccionada para repartir sus unidades/bultos manualmente.", DuplicateSelectedRow);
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
        AddTextColumn(grid, "Cód. proveedor", nameof(PackingListReviewRow.SupplierCode), 105, true, "Código o referencia del artículo detectado en el documento del proveedor.");
        AddTextColumn(grid, "Color", nameof(PackingListReviewRow.Color), 100, true, "Color o variante detectada en el Packing List.");
        AddTextColumn(grid, "Unid. PL", nameof(PackingListReviewRow.Units), 68, false, "Unidades declaradas por el proveedor. Puede corregir este valor antes de importarlo.");
        AddTextColumn(grid, "Bult. PL", nameof(PackingListReviewRow.Cartons), 62, false, "Bultos declarados por el proveedor. Puede corregir este valor antes de importarlo.");
        AddTextColumn(grid, "Unid. Cierre", nameof(PackingListReviewRow.ClosureUnits), 82, true, "Unidades de Packing List o Pedido 41 en la plantilla de cierre.");
        AddTextColumn(grid, "Bult. Cierre", nameof(PackingListReviewRow.ClosureCartons), 76, true, "Bultos de Packing List que ya están en la plantilla de cierre.");
        AddTextColumn(grid, "Unid. QC", nameof(PackingListReviewRow.QcUnits), 72, true, "Unidades físicas calculadas desde Control de Calidad.");
        AddTextColumn(grid, "Bult. QC", nameof(PackingListReviewRow.QcCartons), 66, true, "Bultos físicos calculados desde Control de Calidad.");
        AddTextColumn(grid, "PL−QC u", nameof(PackingListReviewRow.UnitsDifferenceFromQc), 68, true, "Diferencia entre unidades del proveedor y unidades físicas de QC.");
        AddTextColumn(grid, "PL−QC b", nameof(PackingListReviewRow.CartonsDifferenceFromQc), 68, true, "Diferencia entre bultos del proveedor y bultos físicos de QC.");
        AddTextColumn(grid, "Sugerencia", nameof(PackingListReviewRow.SuggestedMaterialCode), 130, true, "Candidatos sin asignar sugeridos por MAT. PROVEEDOR o descripción.");
        AddTargetMaterialMultiColumn(grid);
        AddCheckColumn(grid, "Usar u.", nameof(PackingListReviewRow.AcceptUnits), 60, "Marque para importar las unidades de Packing List.");
        AddCheckColumn(grid, "Usar b.", nameof(PackingListReviewRow.AcceptCartons), 60, "Marque para importar los bultos de Packing List.");
        AddTextColumn(grid, "Tipo coincidencia", nameof(PackingListReviewRow.MatchType), 135, true, "Indica si coincidió por Código SAP, MAT. PROVEEDOR, Color, Cantidad o Multi.");
        AddTextColumn(grid, "Descripción", nameof(PackingListReviewRow.Description), 150, true, "Descripción del producto detectada en el documento del proveedor.");
        AddTextColumn(grid, "Ubicación fuente", nameof(PackingListReviewRow.SourceLocation), 145, true, "Página, hoja y fila de donde se extrajeron los valores.");
        AddTextColumn(grid, "OCR %", nameof(PackingListReviewRow.ConfidencePercent), 55, true, "Confianza promedio OCR. Valores menores a 85% quedan desmarcados.");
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
        copy.TargetMaterialChanged = targetRow =>
        {
            RefreshTargetMetrics(targetRow, autoSelectIfValid: true);
            RefreshUnassignedBanner();
        };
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

    private void AddTargetMaterialMultiColumn(DataGrid grid)
    {
        var headerStyle = new Style(typeof(DataGridColumnHeader));
        headerStyle.Setters.Add(new Setter(FrameworkElement.ToolTipProperty,
            "Escriba uno o varios códigos SAP separados por coma (ej. 1453179, 1453139001) o use el botón ▾ para seleccionar múltiples."));

        var template = new DataTemplate();
        var dockFactory = new FrameworkElementFactory(typeof(DockPanel));
        dockFactory.SetValue(FrameworkElement.VerticalAlignmentProperty, VerticalAlignment.Center);

        var btnFactory = new FrameworkElementFactory(typeof(Button));
        btnFactory.SetValue(ContentControl.ContentProperty, "▾");
        btnFactory.SetValue(FrameworkElement.WidthProperty, 22.0);
        btnFactory.SetValue(FrameworkElement.MarginProperty, new Thickness(2, 1, 1, 1));
        btnFactory.SetValue(FrameworkElement.ToolTipProperty, "Seleccionar uno o varios códigos SAP de la lista");
        btnFactory.SetValue(DockPanel.DockProperty, Dock.Right);
        btnFactory.AddHandler(ButtonBase.ClickEvent, new RoutedEventHandler(OnOpenMultiCodePickerClick));
        dockFactory.AppendChild(btnFactory);

        var textBoxFactory = new FrameworkElementFactory(typeof(TextBox));
        textBoxFactory.SetValue(TextBoxBase.BorderThicknessProperty, new Thickness(0));
        textBoxFactory.SetValue(Control.BackgroundProperty, Brushes.Transparent);
        textBoxFactory.SetValue(FrameworkElement.VerticalAlignmentProperty, VerticalAlignment.Center);
        textBoxFactory.SetValue(Control.PaddingProperty, new Thickness(3, 1, 3, 1));
        textBoxFactory.SetBinding(TextBox.TextProperty, new Binding(nameof(PackingListReviewRow.TargetMaterialCode))
        {
            Mode = BindingMode.TwoWay,
            UpdateSourceTrigger = UpdateSourceTrigger.PropertyChanged
        });
        dockFactory.AppendChild(textBoxFactory);

        template.VisualTree = dockFactory;
        grid.Columns.Add(new DataGridTemplateColumn
        {
            Header = "Material de cierre (1 o varios)",
            Width = new DataGridLength(200),
            HeaderStyle = headerStyle,
            CellTemplate = template
        });
    }

    private void OnOpenMultiCodePickerClick(object sender, RoutedEventArgs e)
    {
        if (sender is not Button button || button.DataContext is not PackingListReviewRow row)
            return;

        HashSet<string> selectedOnRow = SupplierPackingListMatcher.ParseTargetMaterialCodes(row.TargetMaterialCode)
            .ToHashSet(StringComparer.OrdinalIgnoreCase);

        HashSet<string> assignedElsewhere = _rows
            .Where(r => !ReferenceEquals(r, row))
            .SelectMany(r => SupplierPackingListMatcher.ParseTargetMaterialCodes(r.TargetMaterialCode))
            .ToHashSet(StringComparer.OrdinalIgnoreCase);

        var menu = new ContextMenu { MaxHeight = 360 };
        foreach (MaterialCandidateOption option in row.CandidateOptions)
        {
            string code = SupplierPackingListMatcher.NormalizeMaterialCode(option.MaterialCode);
            if (code.Length == 0) continue;

            string suffix = assignedElsewhere.Contains(code) ? " [Ya asignado]" : "";
            var checkBox = new CheckBox
            {
                Content = option.DisplayLabel + suffix,
                IsChecked = selectedOnRow.Contains(code),
                Margin = new Thickness(2)
            };
            checkBox.Checked += (_, _) =>
            {
                selectedOnRow.Add(code);
                row.TargetMaterialCode = string.Join(", ", selectedOnRow);
            };
            checkBox.Unchecked += (_, _) =>
            {
                selectedOnRow.Remove(code);
                row.TargetMaterialCode = string.Join(", ", selectedOnRow);
            };
            menu.Items.Add(new MenuItem { Header = checkBox, StaysOpenOnClick = true });
        }

        menu.PlacementTarget = button;
        menu.Placement = PlacementMode.Bottom;
        menu.IsOpen = true;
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

    private void SetAll(Action<PackingListReviewRow> update)
    {
        _grid.CommitEdit(DataGridEditingUnit.Cell, true);
        _grid.CommitEdit(DataGridEditingUnit.Row, true);
        foreach (PackingListReviewRow row in _rows)
            update(row);
    }

    private void ApplyAndClose()
    {
        _grid.CommitEdit(DataGridEditingUnit.Cell, true);
        _grid.CommitEdit(DataGridEditingUnit.Row, true);

        foreach (PackingListReviewRow row in _rows)
        {
            if (!row.AcceptUnits && !row.AcceptCartons) continue;
            IReadOnlyList<string> codes = SupplierPackingListMatcher.ParseTargetMaterialCodes(row.TargetMaterialCode);
            if (codes.Count == 0 || codes.Any(c => !_validTargetCodes.Contains(c)))
            {
                MessageBox.Show(this,
                    $"La fila '{row.SupplierCode} {row.Color}' tiene un Material de cierre inválido ('{row.TargetMaterialCode}'). Ingrese uno o varios códigos SAP válidos separados por coma, o desmarque la fila.",
                    "Material destino no válido",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning);
                return;
            }
        }

        var perTargetUnits = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        var perTargetCartons = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        var perTargetUnitsLoc = new Dictionary<string, HashSet<string>>(StringComparer.OrdinalIgnoreCase);
        var perTargetCartonsLoc = new Dictionary<string, HashSet<string>>(StringComparer.OrdinalIgnoreCase);

        foreach (PackingListReviewRow row in _rows)
        {
            IReadOnlyList<string> codes = SupplierPackingListMatcher.ParseTargetMaterialCodes(row.TargetMaterialCode);
            if (codes.Count == 0 || codes.Any(c => !_validTargetCodes.Contains(c)))
                continue;

            int? unitsToApply = row.AcceptUnits && row.Units.HasValue ? row.Units.Value : null;
            int? cartonsToApply = row.AcceptCartons && row.Cartons.HasValue ? row.Cartons.Value : null;
            if (!unitsToApply.HasValue && !cartonsToApply.HasValue)
                continue;

            IReadOnlyDictionary<string, (int? Units, int? Cartons)> allocated =
                SupplierPackingListMatcher.AllocateAcrossTargets(codes, unitsToApply, cartonsToApply, _declaredByCode, _qcByCode);

            foreach ((string targetCode, (int? allocUnits, int? allocCartons)) in allocated)
            {
                if (allocUnits.HasValue)
                {
                    perTargetUnits[targetCode] = perTargetUnits.GetValueOrDefault(targetCode) + allocUnits.Value;
                    AddLocations(perTargetUnitsLoc, targetCode, row.SourceRows.Where(s => s.Units.HasValue).Select(s => s.SourceLocation));
                }
                if (allocCartons.HasValue)
                {
                    perTargetCartons[targetCode] = perTargetCartons.GetValueOrDefault(targetCode) + allocCartons.Value;
                    AddLocations(perTargetCartonsLoc, targetCode, row.SourceRows.Where(s => s.Cartons.HasValue).Select(s => s.SourceLocation));
                }
            }
        }

        var overrides = new Dictionary<string, SupplierPackingListOverride>(StringComparer.OrdinalIgnoreCase);
        foreach (string code in perTargetUnits.Keys.Union(perTargetCartons.Keys, StringComparer.OrdinalIgnoreCase))
        {
            int? u = perTargetUnits.TryGetValue(code, out int uv) ? uv : null;
            int? c = perTargetCartons.TryGetValue(code, out int cv) ? cv : null;
            string uLoc = perTargetUnitsLoc.TryGetValue(code, out var ul) ? string.Join(", ", ul) : "";
            string cLoc = perTargetCartonsLoc.TryGetValue(code, out var cl) ? string.Join(", ", cl) : "";
            overrides[code] = new SupplierPackingListOverride(u, c, _sourceFile, uLoc, cLoc);
        }

        AcceptedOverrides = overrides;
        DialogResult = true;
    }

    private static void AddLocations(
        Dictionary<string, HashSet<string>> map,
        string code,
        IEnumerable<string> locations)
    {
        if (!map.TryGetValue(code, out HashSet<string>? set))
        {
            set = new HashSet<string>(StringComparer.Ordinal);
            map[code] = set;
        }
        foreach (string loc in locations)
            set.Add(loc);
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
