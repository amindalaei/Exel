using System.IO;
using System.Collections.ObjectModel;
using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using ClosedXML.Excel;
using Microsoft.Win32;
using MyExcel.Models;
using MyExcel.Services;

namespace MyExcel;

public partial class MainWindow : Window
{
    private const int MinimumRows = 100;
    private const int MaximumVisibleRows = 1000;
    private const int MinimumColumns = 20;
    private const int MaximumVisibleColumns = 50;

    private XLWorkbook? _workbook;
    private IXLWorksheet? _worksheet;
    private string? _filePath;
    private bool _isDirty;
    private bool _ignoreSheetSelection;
    private bool _isUpdatingFormulaBar;
    private readonly ObservableCollection<SpreadsheetRow> _rows = new();
    private readonly ObservableCollection<string> _sheetNames = new();
    private readonly Dictionary<(int Row, int Column), string> _originalValues = new();

    public MainWindow()
    {
        InitializeComponent();
        WorkbookGrid.ItemsSource = _rows;
        SheetList.ItemsSource = _sheetNames;
        WorkbookGrid.CurrentCellChanged += WorkbookGrid_CurrentCellChanged;
        Closing += MainWindow_Closing;
        CreateNewWorkbook();
    }

    private void New_Click(object sender, RoutedEventArgs e)
    {
        if (!ConfirmDiscardOrSave()) return;
        CreateNewWorkbook();
    }

    private void Open_Click(object sender, RoutedEventArgs e)
    {
        if (!ConfirmDiscardOrSave()) return;
        var dialog = new OpenFileDialog
        {
            Title = "بازکردن فایل اکسل",
            Filter = "Excel Workbook (*.xlsx;*.xlsm)|*.xlsx;*.xlsm|Excel Workbook (*.xlsx)|*.xlsx|Macro-enabled Workbook (*.xlsm)|*.xlsm",
            Multiselect = false,
            CheckFileExists = true
        };
        if (dialog.ShowDialog(this) != true) return;
        try
        {
            LoadWorkbook(dialog.FileName);
        }
        catch (Exception ex)
        {
            ShowError("بازکردن فایل ناموفق بود", ex);
        }
    }

    private void Save_Click(object sender, RoutedEventArgs e) => SaveWorkbookWithDialogIfNeeded();

    private void SaveAs_Click(object sender, RoutedEventArgs e)
    {
        if (_workbook is null) return;
        CommitGridEdits();
        var dialog = new SaveFileDialog
        {
            Title = "ذخیره با نام جدید",
            Filter = "Excel Workbook (*.xlsx)|*.xlsx|Macro-enabled Workbook (*.xlsm)|*.xlsm",
            DefaultExt = ".xlsx",
            AddExtension = true,
            FileName = Path.GetFileName(_filePath ?? "MyWorkbook.xlsx")
        };
        if (dialog.ShowDialog(this) == true)
            SaveWorkbookToPath(dialog.FileName);
    }

    private void CreateNewWorkbook()
    {
        CloseWorkbook();
        _workbook = new XLWorkbook();
        _worksheet = _workbook.Worksheets.Add("Sheet1");
        _filePath = null;
        _isDirty = true;
        RefreshSheetTabs("Sheet1");
        LoadWorksheetToGrid();
        FileNameText.Text = "دفترکار جدید — هنوز ذخیره نشده";
        SetStatus("دفترکار جدید آماده است.");
    }

    private void LoadWorkbook(string path)
    {
        CloseWorkbook();
        _workbook = new XLWorkbook(path);
        _filePath = Path.GetFullPath(path);
        _isDirty = false;
        var firstSheet = _workbook.Worksheets.FirstOrDefault()
            ?? _workbook.Worksheets.Add("Sheet1");
        RefreshSheetTabs(firstSheet.Name);
        LoadWorksheetToGrid();
        FileNameText.Text = Path.GetFileName(_filePath);
        SetStatus($"فایل باز شد: {_workbook.Worksheets.Count} شیت");
    }

    private void CloseWorkbook()
    {
        WorkbookGrid.ItemsSource = null;
        _rows.Clear();
        _sheetNames.Clear();
        _originalValues.Clear();
        _worksheet = null;
        _workbook?.Dispose();
        _workbook = null;
    }

    private void RefreshSheetTabs(string? selectedName)
    {
        if (_workbook is null) return;
        _ignoreSheetSelection = true;
        _sheetNames.Clear();
        foreach (var sheet in _workbook.Worksheets)
            _sheetNames.Add(sheet.Name);
        SheetList.SelectedItem = selectedName;
        _ignoreSheetSelection = false;
        if (selectedName is not null)
            _worksheet = _workbook.Worksheet(selectedName);
    }

    private void LoadWorksheetToGrid()
    {
        if (_worksheet is null) return;
        _rows.Clear();
        _originalValues.Clear();
        WorkbookGrid.Columns.Clear();

        var lastRow = _worksheet.LastRowUsed()?.RowNumber() ?? 1;
        var lastColumn = _worksheet.LastColumnUsed()?.ColumnNumber() ?? 1;
        var rowCount = Math.Clamp(lastRow + 25, MinimumRows, MaximumVisibleRows);
        var columnCount = Math.Clamp(lastColumn + 5, MinimumColumns, MaximumVisibleColumns);

        for (var column = 1; column <= columnCount; column++)
        {
            var letter = GetColumnLetter(column);
            var cellStyle = new Style(typeof(DataGridCell));
            cellStyle.Setters.Add(new Setter(Control.FontFamilyProperty, new System.Windows.Data.Binding($"Cells[{column - 1}].FontFamily")));
            cellStyle.Setters.Add(new Setter(Control.FontSizeProperty, new System.Windows.Data.Binding($"Cells[{column - 1}].FontSize")));
            cellStyle.Setters.Add(new Setter(Control.FontWeightProperty, new System.Windows.Data.Binding($"Cells[{column - 1}].FontWeight")));
            cellStyle.Setters.Add(new Setter(Control.BackgroundProperty, new System.Windows.Data.Binding($"Cells[{column - 1}].Background")));
            cellStyle.Setters.Add(new Setter(Control.ForegroundProperty, new System.Windows.Data.Binding($"Cells[{column - 1}].Foreground")));
            cellStyle.Setters.Add(new Setter(Control.HorizontalContentAlignmentProperty, new System.Windows.Data.Binding($"Cells[{column - 1}].HorizontalContentAlignment")));

            var textStyle = new Style(typeof(TextBlock));
            textStyle.Setters.Add(new Setter(TextBlock.TextAlignmentProperty, new System.Windows.Data.Binding($"Cells[{column - 1}].TextAlignment")));

            WorkbookGrid.Columns.Add(new DataGridTextColumn
            {
                Header = letter,
                Binding = new System.Windows.Data.Binding($"Cells[{column - 1}].Text")
                {
                    Mode = System.Windows.Data.BindingMode.TwoWay,
                    UpdateSourceTrigger = System.Windows.Data.UpdateSourceTrigger.PropertyChanged
                },
                CellStyle = cellStyle,
                ElementStyle = textStyle,
                Width = new DataGridLength(120),
                MinWidth = 65
            });
        }

        for (var rowNumber = 1; rowNumber <= rowCount; rowNumber++)
        {
            var row = new SpreadsheetRow(rowNumber, columnCount);
            for (var column = 1; column <= columnCount; column++)
            {
                var cell = _worksheet.Cell(rowNumber, column);
                var display = cell.GetFormattedString();
                if (cell.HasFormula)
                    display = cell.GetFormattedString();
                row.Cells[column - 1].Text = display;
                LoadCellStyleToModel(row.Cells[column - 1], cell);
                _originalValues[(rowNumber, column)] = display;
            }
            _rows.Add(row);
        }

        WorkbookGrid.ItemsSource = _rows;
        if (_rows.Count > 0 && WorkbookGrid.Columns.Count > 0)
        {
            WorkbookGrid.SelectedIndex = 0;
            WorkbookGrid.CurrentCell = new DataGridCellInfo(_rows[0], WorkbookGrid.Columns[0]);
        }
        UpdateFormulaBar();

        if (lastRow > MaximumVisibleRows || lastColumn > MaximumVisibleColumns)
            SetStatus($"שים לב: הקובץ מכיל נתונים מעבר לתצוגת גרסה זו ({MaximumVisibleRows} ردیف × {MaximumVisibleColumns} ستون). داده‌های خارج از محدوده حفظ می‌شوند اما هنوز در شبکه قابل ویرایش نیستند.");
    }

    private void SheetList_SelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (_ignoreSheetSelection || _workbook is null || SheetList.SelectedItem is not string name)
            return;
        try
        {
            CommitGridEdits();
            _worksheet = _workbook.Worksheet(name);
            LoadWorksheetToGrid();
            SetStatus($"شیت فعال: {name}");
        }
        catch (Exception ex)
        {
            ShowError("تغییر شیت ناموفق بود", ex);
        }
    }

    private void AddSheet_Click(object sender, RoutedEventArgs e)
    {
        if (_workbook is null) return;
        try
        {
            CommitGridEdits();
            var index = 1;
            string name;
            do { name = $"Sheet{index++}"; } while (_workbook.Worksheets.Any(s => s.Name.Equals(name, StringComparison.OrdinalIgnoreCase)));
            _worksheet = _workbook.Worksheets.Add(name);
            _isDirty = true;
            RefreshSheetTabs(name);
            LoadWorksheetToGrid();
            SetStatus($"شیت {name} اضافه شد.");
        }
        catch (Exception ex) { ShowError("ساخت شیت ناموفق بود", ex); }
    }

    private void RenameSheet_Click(object sender, RoutedEventArgs e)
    {
        if (_worksheet is null || _workbook is null) return;
        var newName = PromptForText("تغییر نام شیت", "نام جدید شیت:", _worksheet.Name, "تغییر نام");
        if (string.IsNullOrWhiteSpace(newName)) return;
        newName = newName.Trim();
        if (newName.Length > 31 || newName.IndexOfAny(new[] { '\\', '/', '?', '*', '[', ']', ':' }) >= 0)
        {
            MessageBox.Show(this, "نام شیت باید حداکثر ۳۱ نویسه داشته باشد و شامل \\ / ? * [ ] : نباشد.", "نام نامعتبر", MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }
        if (_workbook.Worksheets.Any(sheet => !ReferenceEquals(sheet, _worksheet) && sheet.Name.Equals(newName, StringComparison.OrdinalIgnoreCase)))
        {
            MessageBox.Show(this, "شیتی با این نام وجود دارد.", "نام تکراری", MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }
        try
        {
            var oldName = _worksheet.Name;
            _worksheet.Name = newName;
            _isDirty = true;
            RefreshSheetTabs(newName);
            SetStatus($"نام شیت از {oldName} به {newName} تغییر کرد.");
        }
        catch (Exception ex) { ShowError("تغییر نام شیت ناموفق بود", ex); }
    }

    private void DeleteSheet_Click(object sender, RoutedEventArgs e)
    {
        if (_workbook is null || _worksheet is null) return;
        if (_workbook.Worksheets.Count <= 1)
        {
            MessageBox.Show(this, "دفترکار باید حداقل یک شیت داشته باشد.", "امکان حذف نیست", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }
        var name = _worksheet.Name;
        if (MessageBox.Show(this, $"شیت «{name}» حذف شود؟ این کار پس از ذخیره قابل بازگشت نیست.", "تأیید حذف", MessageBoxButton.YesNo, MessageBoxImage.Warning) != MessageBoxResult.Yes)
            return;
        try
        {
            _workbook.Worksheets.Delete(name);
            var nextName = _workbook.Worksheets.First().Name;
            _worksheet = _workbook.Worksheet(nextName);
            _isDirty = true;
            RefreshSheetTabs(nextName);
            LoadWorksheetToGrid();
            SetStatus($"شیت {name} حذف شد.");
        }
        catch (Exception ex) { ShowError("حذف شیت ناموفق بود", ex); }
    }

    private void SaveWorkbookWithDialogIfNeeded()
    {
        if (_workbook is null) return;
        CommitGridEdits();
        if (string.IsNullOrWhiteSpace(_filePath))
        {
            var dialog = new SaveFileDialog
            {
                Title = "ذخیره دفترکار",
                Filter = "Excel Workbook (*.xlsx)|*.xlsx|Macro-enabled Workbook (*.xlsm)|*.xlsm",
                DefaultExt = ".xlsx",
                AddExtension = true,
                FileName = "MyWorkbook.xlsx"
            };
            if (dialog.ShowDialog(this) != true) return;
            _filePath = dialog.FileName;
        }
        SaveWorkbookToPath(_filePath);
    }

    private void SaveWorkbookToPath(string path)
    {
        if (_workbook is null) return;
        try
        {
            CommitGridEdits();
            if (File.Exists(path))
            {
                var backup = path + ".bak";
                File.Copy(path, backup, true);
            }
            _workbook.SaveAs(path);
            _filePath = Path.GetFullPath(path);
            _isDirty = false;
            FileNameText.Text = Path.GetFileName(_filePath);
            UpdateOriginalValuesFromGrid();
            SetStatus($"ذخیره شد: {Path.GetFileName(_filePath)} — نسخه پشتیبان قبلی در فایل .bak نگهداری شد.");
        }
        catch (Exception ex)
        {
            ShowError("ذخیره فایل ناموفق بود", ex);
        }
    }

    private void CommitGridEdits()
    {
        if (_worksheet is null) return;
        WorkbookGrid.CommitEdit(DataGridEditingUnit.Cell, true);
        WorkbookGrid.CommitEdit(DataGridEditingUnit.Row, true);
        foreach (var row in _rows)
        {
            for (var column = 1; column <= row.Cells.Count; column++)
            {
                var text = row.Cells[column - 1].Text ?? string.Empty;
                _originalValues.TryGetValue((row.RowNumber, column), out var original);
                if (string.Equals(text, original ?? string.Empty, StringComparison.Ordinal))
                    continue;

                var cell = _worksheet.Cell(row.RowNumber, column);
                SetCellContent(cell, text);
                var displayedText = cell.HasFormula ? cell.GetFormattedString() : text;
                row.Cells[column - 1].Text = displayedText;
                LoadCellStyleToModel(row.Cells[column - 1], cell);
                _originalValues[(row.RowNumber, column)] = displayedText;
                _isDirty = true;
            }
        }
    }

    private void LoadCellStyleToModel(SpreadsheetCell model, IXLCell cell)
    {
        var style = cell.Style;
        var fontName = string.IsNullOrWhiteSpace(style.Font.FontName) ? "Calibri" : style.Font.FontName;
        model.FontFamily = new System.Windows.Media.FontFamily(fontName);
        model.FontSize = style.Font.FontSize;
        model.FontWeight = style.Font.Bold ? System.Windows.FontWeights.Bold : System.Windows.FontWeights.Normal;

        model.TextAlignment = style.Alignment.Horizontal switch
        {
            XLAlignmentHorizontalValues.Center => System.Windows.TextAlignment.Center,
            XLAlignmentHorizontalValues.Right => System.Windows.TextAlignment.Right,
            XLAlignmentHorizontalValues.Justify => System.Windows.TextAlignment.Justify,
            _ => System.Windows.TextAlignment.Left
        };
        model.HorizontalContentAlignment = style.Alignment.Horizontal switch
        {
            XLAlignmentHorizontalValues.Center => System.Windows.HorizontalAlignment.Center,
            XLAlignmentHorizontalValues.Right => System.Windows.HorizontalAlignment.Right,
            _ => System.Windows.HorizontalAlignment.Left
        };

        var fill = style.Fill.PatternType == XLFillPatternValues.Solid
            ? style.Fill.PatternColor
            : style.Fill.BackgroundColor;
        model.Background = fill.ColorType == XLColorType.Color
            ? new System.Windows.Media.SolidColorBrush(System.Windows.Media.Color.FromArgb(fill.Color.A, fill.Color.R, fill.Color.G, fill.Color.B))
            : System.Windows.Media.Brushes.Transparent;

        var fontColor = style.Font.FontColor;
        model.Foreground = fontColor.ColorType == XLColorType.Color
            ? new System.Windows.Media.SolidColorBrush(System.Windows.Media.Color.FromArgb(fontColor.Color.A, fontColor.Color.R, fontColor.Color.G, fontColor.Color.B))
            : System.Windows.Media.Brushes.Black;
    }

    private static void SetCellContent(IXLCell cell, string text)
    {
        if (string.IsNullOrEmpty(text))
        {
            cell.Clear(XLClearOptions.Contents);
            return;
        }
        if (text.StartsWith("=", StringComparison.Ordinal))
        {
            cell.FormulaA1 = text;
            return;
        }
        if (bool.TryParse(text, out var booleanValue))
        {
            cell.Value = booleanValue;
            return;
        }
        if (double.TryParse(text, NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.CurrentCulture, out var number) ||
            double.TryParse(text, NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture, out number))
        {
            cell.Value = number;
            return;
        }
        cell.Value = text;
    }

    private void UpdateOriginalValuesFromGrid()
    {
        foreach (var row in _rows)
            for (var column = 1; column <= row.Cells.Count; column++)
                _originalValues[(row.RowNumber, column)] = row.Cells[column - 1].Text ?? string.Empty;
    }

    private void WorkbookGrid_CellEditEnding(object? sender, DataGridCellEditEndingEventArgs e)
    {
        _isDirty = true;
        Dispatcher.BeginInvoke(new Action(UpdateFormulaBar), System.Windows.Threading.DispatcherPriority.Background);
    }

    private void WorkbookGrid_LoadingRow(object? sender, DataGridRowEventArgs e)
    {
        if (e.Row.Item is SpreadsheetRow row)
            e.Row.Header = row.RowNumber;
    }

    private void WorkbookGrid_CurrentCellChanged(object? sender, EventArgs e) => UpdateFormulaBar();

    private void UpdateFormulaBar()
    {
        if (_isUpdatingFormulaBar || _worksheet is null || WorkbookGrid.CurrentCell.Item is not SpreadsheetRow row || WorkbookGrid.CurrentCell.Column is null)
            return;
        var columnIndex = WorkbookGrid.Columns.IndexOf(WorkbookGrid.CurrentCell.Column) + 1;
        if (columnIndex < 1 || columnIndex > row.Cells.Count) return;
        var cell = _worksheet.Cell(row.RowNumber, columnIndex);
        _isUpdatingFormulaBar = true;
        CellAddressText.Text = cell.Address.ToString();
        FormulaInput.Text = cell.HasFormula ? cell.FormulaA1 : row.Cells[columnIndex - 1].Text;
        _isUpdatingFormulaBar = false;
    }

    private void FormulaInput_KeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key != Key.Enter || _worksheet is null || WorkbookGrid.CurrentCell.Item is not SpreadsheetRow row || WorkbookGrid.CurrentCell.Column is null)
            return;
        var columnIndex = WorkbookGrid.Columns.IndexOf(WorkbookGrid.CurrentCell.Column);
        if (columnIndex < 0 || columnIndex >= row.Cells.Count) return;
        var targetCell = _worksheet.Cell(row.RowNumber, columnIndex + 1);
        SetCellContent(targetCell, FormulaInput.Text);
        row.Cells[columnIndex].Text = targetCell.HasFormula ? targetCell.GetFormattedString() : FormulaInput.Text;
        LoadCellStyleToModel(row.Cells[columnIndex], targetCell);
        _originalValues[(row.RowNumber, columnIndex + 1)] = row.Cells[columnIndex].Text;
        _isDirty = true;
        WorkbookGrid.Items.Refresh();
        SetStatus($"مقدار سلول {CellAddressText.Text} ثبت شد.");
        e.Handled = true;
    }

    private void Bold_Click(object sender, RoutedEventArgs e)
    {
        ApplyToSelectedCells(cell => cell.Style.Font.Bold = !cell.Style.Font.Bold);
    }

    private void Left_Click(object sender, RoutedEventArgs e)
    {
        ApplyToSelectedCells(cell => cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left);
    }

    private void Center_Click(object sender, RoutedEventArgs e)
    {
        ApplyToSelectedCells(cell => cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center);
    }

    private void Right_Click(object sender, RoutedEventArgs e)
    {
        ApplyToSelectedCells(cell => cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Right);
    }

    private void FontColor_Click(object sender, RoutedEventArgs e)
    {
        if (FontColorCombo.SelectedItem is not ComboBoxItem item || item.Tag is not string hex) return;
        ApplyToSelectedCells(cell => cell.Style.Font.FontColor = XLColor.FromHtml("#" + hex));
    }

    private void Fill_Click(object sender, RoutedEventArgs e)
    {
        if (FillColorCombo.SelectedItem is not ComboBoxItem item || item.Tag is not string hex) return;
        ApplyToSelectedCells(cell =>
        {
            if (hex == "FFFFFF")
            {
                cell.Style.Fill.PatternType = XLFillPatternValues.None;
                cell.Style.Fill.BackgroundColor = XLColor.NoColor;
                cell.Style.Fill.PatternColor = XLColor.NoColor;
            }
            else
            {
                var color = XLColor.FromHtml("#" + hex);
                cell.Style.Fill.PatternType = XLFillPatternValues.Solid;
                cell.Style.Fill.PatternColor = color;
                cell.Style.Fill.BackgroundColor = color;
            }
        });
    }

    private void FontFamilyCombo_SelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (_worksheet is null || FontFamilyCombo.SelectedItem is not ComboBoxItem item || item.Content is not string fontName) return;
        ApplyToSelectedCells(cell => cell.Style.Font.FontName = fontName, updateStatus: false);
    }

    private void FontSizeCombo_SelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (_worksheet is null || FontSizeCombo.SelectedItem is not ComboBoxItem item || !double.TryParse(item.Content?.ToString(), out var size)) return;
        ApplyToSelectedCells(cell => cell.Style.Font.FontSize = size, updateStatus: false);
    }

    private void ApplyToSelectedCells(Action<IXLCell> action, bool updateStatus = true)
    {
        if (_worksheet is null) return;
        try
        {
            var targets = WorkbookGrid.SelectedCells
                .Where(info => info.Item is SpreadsheetRow && info.Column is not null)
                .Select(info => (Row: (SpreadsheetRow)info.Item, Column: WorkbookGrid.Columns.IndexOf(info.Column) + 1))
                .Where(x => x.Column > 0)
                .Distinct()
                .ToList();
            if (targets.Count == 0 && WorkbookGrid.CurrentCell.Item is SpreadsheetRow currentRow && WorkbookGrid.CurrentCell.Column is not null)
                targets.Add((currentRow, WorkbookGrid.Columns.IndexOf(WorkbookGrid.CurrentCell.Column) + 1));

            foreach (var target in targets)
            {
                var cell = _worksheet.Cell(target.Row.RowNumber, target.Column);
                action(cell);
                LoadCellStyleToModel(target.Row.Cells[target.Column - 1], cell);
            }

            _isDirty = true;
            if (updateStatus) SetStatus($"قالب‌بندی روی {targets.Count} سلول اعمال شد؛ برای ثبت نهایی فایل را ذخیره کنید.");
        }
        catch (Exception ex) { ShowError("اعمال قالب‌بندی ناموفق بود", ex); }
    }

    private void Search_Click(object sender, RoutedEventArgs e)
    {
        var query = SearchBox.Text.Trim();
        if (string.IsNullOrEmpty(query)) return;
        foreach (var row in _rows)
        {
            for (var column = 0; column < row.Cells.Count; column++)
            {
                if (row.Cells[column].Text.Contains(query, StringComparison.CurrentCultureIgnoreCase))
                {
                    WorkbookGrid.CurrentCell = new DataGridCellInfo(row, WorkbookGrid.Columns[column]);
                    WorkbookGrid.SelectedCells.Clear();
                    WorkbookGrid.SelectedCells.Add(WorkbookGrid.CurrentCell);
                    WorkbookGrid.ScrollIntoView(row, WorkbookGrid.Columns[column]);
                    UpdateFormulaBar();
                    SetStatus($"نتیجه پیدا شد: {GetColumnLetter(column + 1)}{row.RowNumber}");
                    return;
                }
            }
        }
        SetStatus("موردی پیدا نشد.");
    }

    private void ImportBas_Click(object sender, RoutedEventArgs e)
    {
        if (_workbook is null) return;
        if (!VbaAutomationService.IsExcelInstalled())
        {
            MessageBox.Show(this, "برای افزودن و اجرای ماژول VBA، نسخه دسکتاپ Microsoft Excel باید روی این ویندوز نصب باشد.", "نیاز به Microsoft Excel", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        var moduleDialog = new OpenFileDialog
        {
            Title = "انتخاب فایل‌های ماژول VBA",
            Filter = "VBA Module (*.bas)|*.bas",
            Multiselect = true,
            CheckFileExists = true
        };
        if (moduleDialog.ShowDialog(this) != true) return;

        CommitGridEdits();
        if (string.IsNullOrWhiteSpace(_filePath))
        {
            var saveDialog = new SaveFileDialog
            {
                Title = "ابتدا فایل اکسل را ذخیره کنید",
                Filter = "Excel Workbook (*.xlsx)|*.xlsx",
                DefaultExt = ".xlsx",
                AddExtension = true,
                FileName = "MyWorkbook.xlsx"
            };
            if (saveDialog.ShowDialog(this) != true) return;
            SaveWorkbookToPath(saveDialog.FileName);
            if (_isDirty || !File.Exists(saveDialog.FileName)) return;
        }
        else if (_isDirty)
        {
            var existingWorkbookPath = _filePath;
            if (string.IsNullOrWhiteSpace(existingWorkbookPath)) return;
            SaveWorkbookToPath(existingWorkbookPath);
            if (_isDirty) return;
        }

        var sourceWorkbookPath = _filePath;
        if (string.IsNullOrWhiteSpace(sourceWorkbookPath) || !File.Exists(sourceWorkbookPath))
        {
            MessageBox.Show(this, "فایل اکسل منبع ذخیره نشده یا پیدا نمی‌شود.", "فایل منبع نامعتبر", MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }

        var defaultName = Path.GetFileNameWithoutExtension(sourceWorkbookPath) + "_macro.xlsm";
        var outputDialog = new SaveFileDialog
        {
            Title = "ذخیره فایل دارای ماکرو",
            Filter = "Excel Macro-enabled Workbook (*.xlsm)|*.xlsm",
            DefaultExt = ".xlsm",
            AddExtension = true,
            FileName = defaultName
        };
        if (outputDialog.ShowDialog(this) != true) return;
        if (string.Equals(Path.GetFullPath(outputDialog.FileName), Path.GetFullPath(sourceWorkbookPath), StringComparison.OrdinalIgnoreCase))
        {
            MessageBox.Show(this, "فایل خروجی باید نامی جدا از فایل اصلی داشته باشد تا نسخهٔ منبع دست‌نخورده بماند.", "مسیر خروجی نامعتبر", MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }

        try
        {
            if (File.Exists(outputDialog.FileName))
            {
                File.Copy(outputDialog.FileName, outputDialog.FileName + ".bak", true);
                File.Delete(outputDialog.FileName);
            }
            SetStatus("در حال واردکردن ماژول‌ها از طریق Microsoft Excel...");
            VbaAutomationService.ImportBasModules(sourceWorkbookPath, moduleDialog.FileNames, outputDialog.FileName);
            LoadWorkbook(outputDialog.FileName);
            MessageBox.Show(this,
                $"{moduleDialog.FileNames.Length} ماژول وارد شد. فایل خروجی با فرمت XLSM ذخیره شده است.\n\nبرای اجرای ماکروها، از دکمه «اجرای ماکرو» استفاده کنید.",
                "واردکردن موفق", MessageBoxButton.OK, MessageBoxImage.Information);
        }
        catch (Exception ex) { ShowError("واردکردن BAS ناموفق بود", ex); }
    }

    private void RunMacro_Click(object sender, RoutedEventArgs e)
    {
        var workbookPath = _filePath;
        if (string.IsNullOrWhiteSpace(workbookPath) || !File.Exists(workbookPath))
        {
            MessageBox.Show(this, "ابتدا فایل اکسل را ذخیره کنید.", "فایل ذخیره نشده", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }
        if (!string.Equals(Path.GetExtension(workbookPath), ".xlsm", StringComparison.OrdinalIgnoreCase))
        {
            MessageBox.Show(this, "این فایل XLSX است و ماکرو در آن ذخیره نمی‌شود. ابتدا یک فایل BAS وارد کنید تا نسخه XLSM ساخته شود.", "نیاز به XLSM", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }
        if (_isDirty)
        {
            SaveWorkbookToPath(workbookPath);
            if (_isDirty) return;
        }
        var macroName = PromptForMacroName();
        if (macroName is null) return;
        try
        {
            SetStatus("در حال اجرای ماکرو در Microsoft Excel...");
            VbaAutomationService.RunMacro(workbookPath, macroName);
            LoadWorkbook(workbookPath);
            SetStatus($"ماکرو «{macroName}» اجرا شد و فایل دوباره بارگذاری شد.");
        }
        catch (Exception ex) { ShowError("اجرای ماکرو ناموفق بود", ex); }
    }

    private string? PromptForMacroName() => PromptForText("اجرای ماکرو", "نام ماکرو (مثلاً Module1.Main):", "", "اجرا");

    private string? PromptForText(string title, string prompt, string initialValue, string okLabel)
    {
        var dialog = new Window
        {
            Title = title,
            Width = 390,
            Height = 175,
            WindowStartupLocation = WindowStartupLocation.CenterOwner,
            Owner = this,
            ResizeMode = ResizeMode.NoResize,
            FlowDirection = FlowDirection.RightToLeft,
            Background = System.Windows.Media.Brushes.White
        };
        var panel = new StackPanel { Margin = new Thickness(18) };
        panel.Children.Add(new TextBlock { Text = prompt, Margin = new Thickness(0, 0, 0, 8) });
        var input = new TextBox { Text = initialValue, Margin = new Thickness(0, 0, 0, 12) };
        panel.Children.Add(input);
        var buttons = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Left };
        var ok = new Button { Content = okLabel, IsDefault = true, MinWidth = 75 };
        var cancel = new Button { Content = "انصراف", IsCancel = true, MinWidth = 75 };
        ok.Click += (_, _) => dialog.DialogResult = true;
        buttons.Children.Add(ok);
        buttons.Children.Add(cancel);
        panel.Children.Add(buttons);
        dialog.Content = panel;
        return dialog.ShowDialog() == true && !string.IsNullOrWhiteSpace(input.Text) ? input.Text.Trim() : null;
    }

    private void MainWindow_Closing(object? sender, System.ComponentModel.CancelEventArgs e)
    {
        if (!ConfirmDiscardOrSave())
            e.Cancel = true;
        else
            _workbook?.Dispose();
    }

    private bool ConfirmDiscardOrSave()
    {
        if (!_isDirty) return true;
        var result = MessageBox.Show(this, "تغییرات ذخیره نشده‌اند. آیا می‌خواهید قبل از ادامه ذخیره شوند؟", "تغییرات ذخیره نشده", MessageBoxButton.YesNoCancel, MessageBoxImage.Warning);
        if (result == MessageBoxResult.Cancel) return false;
        if (result == MessageBoxResult.No) return true;
        SaveWorkbookWithDialogIfNeeded();
        return !_isDirty;
    }

    private void ShowError(string title, Exception ex)
    {
        SetStatus("عملیات با خطا روبه‌رو شد.");
        MessageBox.Show(this, ex.Message, title, MessageBoxButton.OK, MessageBoxImage.Error);
    }

    private void SetStatus(string message) => StatusText.Text = message;

    private static string GetColumnLetter(int column)
    {
        var result = string.Empty;
        while (column > 0)
        {
            var remainder = (column - 1) % 26;
            result = (char)('A' + remainder) + result;
            column = (column - 1) / 26;
        }
        return result;
    }
}
