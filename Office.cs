using System;
using System.Data;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Input;

internal sealed partial class EditorWindow
{
    private Engine engine;
    private string officePath;
    private DateTime officeTime;
    private int index, rowStart, colStart;
    private double zoom;
    private bool updating, pdf, slides, previewOnly, legacySheet;
    private DataGrid cells;
    private ComboBox sheets;
    private Reply view;
    private string priorValue;
    private int[] rowMap = new int[0];
    private readonly bool[,] locked = new bool[200, 26];
    private string CurrentPath { get { return engine == null ? file.PathName : officePath; } }

    private void SetupOffice()
    {
        cells = Find<DataGrid>("Cells");
        sheets = Find<ComboBox>("Sheets");
        pages = Find<Canvas>("Pages");
        scroll = Find<ScrollViewer>("PageScroll");
        scroll.ScrollChanged += delegate { if (pdf && view != null) RefreshPages(); };
        sheets.SelectionChanged += delegate {
            if (!updating && sheets.SelectedIndex >= 0) TryOffice(() => Navigate(sheets.SelectedIndex, 0, 0, 1));
        };
        cells.LoadingRow += (sender, args) => {
            int i = args.Row.GetIndex();
            if (i >= 0 && i < rowMap.Length) args.Row.Header = rowStart + rowMap[i] + 1;
        };
        cells.BeginningEdit += (sender, args) => {
            args.Cancel = locked[args.Row.GetIndex(), args.Column.DisplayIndex];
            priorValue = Convert.ToString(((DataRowView)args.Row.Item)[args.Column.DisplayIndex]);
        };
        cells.RowEditEnding += (sender, args) => {
            if (args.EditAction == DataGridEditAction.Cancel) ((DataRowView)args.Row.Item).EndEdit();
        };
        cells.CellEditEnding += EditCell;
        Action<string, Action> bind = (name, action) => Find<Button>(name).Click += delegate { TryOffice(action); };
        bind("SheetObjects", () => {
            if (CommitCell()) engine.Workbook.ShowObjects(Window,index,rowStart,colStart);
        });
        bind("UpRows", () => Navigate(index, rowStart - 200, colStart, 1));
        bind("DownRows", () => Navigate(index, rowStart + 200, colStart, 1));
        bind("LeftCols", () => Navigate(index, rowStart, colStart - 26, 1));
        bind("RightCols", () => Navigate(index, rowStart, colStart + 26, 1));
        bind("Larger", () => LayoutPages(zoom + .25));
        bind("Smaller", () => LayoutPages(zoom - .25));
        bind("UndoNote", delegate {
            bool more;
            int page = engine.UndoText(out more);
            MarkChanged();
            RefreshEditedPage(page, more);
        });
    }

    private void TryOffice(Action action)
    {
        try { action(); }
        catch (Exception error)
        {
            updating = true;
            sheets.SelectedIndex = index;
            updating = false;
            MessageBox.Show(Window, error.Message, "操作失败", MessageBoxButton.OK, MessageBoxImage.Information);
        }
    }

    private void MarkChanged() { dirty = true; Describe(); }

    internal void AddText(int page, double x, double y)
    {
        var input = Find<TextBox>("Note");
        if (String.IsNullOrWhiteSpace(input.Text)) { input.Focus(); return; }
        engine.AddText(page, x, y, input.Text);
        MarkChanged();
        input.Clear();
        RefreshEditedPage(page, true);
    }

    private bool CommitCell()
    {
        return engine == null || pdf || (cells.CommitEdit(DataGridEditingUnit.Cell, true) && cells.CommitEdit(DataGridEditingUnit.Row, true));
    }

    private void EditCell(object sender, DataGridCellEditEndingEventArgs args)
    {
        if (args.EditAction != DataGridEditAction.Commit) return;
        int row = args.Row.GetIndex(), col = args.Column.DisplayIndex;
        string value = ((TextBox)args.EditingElement).Text;
        if (value == priorValue) return;
        args.Cancel = true;
        TryOffice(delegate {
            string shown = engine.EditCell(index, rowStart+rowMap[row]+1, colStart+col+1, value);
            ((TextBox)args.EditingElement).Text = shown;
            args.Cancel = false;
            MarkChanged();
        });
    }

    private void SwitchView(Engine next, string path)
    {
        if (engine != null) engine.Dispose();
        engine = next;
        savedCopy = false;
        view = null;
        officePath = path;
        slides = IsSlides(path);
        string extension = Path.GetExtension(path ?? "").ToLowerInvariant();
        legacySheet = extension == ".xls";
        previewOnly = legacySheet || extension == ".docm" || extension == ".xlsm" || extension == ".pptm";
        TextArea.IsReadOnly = cells.IsReadOnly = reading || previewOnly;
        pdf = slides || (next != null && path.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase));
        foreach (string name in new[] { "SaveFile", "SaveAs", "Note", "NoteHint", "UndoNote" })
            Find<FrameworkElement>(name).Visibility = slides || previewOnly ? Visibility.Collapsed : Visibility.Visible;
        Find<WrapPanel>("WordTools").Visibility = next == null && !previewOnly ? Visibility.Visible : Visibility.Collapsed;
        feedback.Stop();
        findBar.Visibility = Visibility.Collapsed;
        Find<Border>("WordPane").Visibility = Find<Button>("FindButton").Visibility = next == null ? Visibility.Visible : Visibility.Collapsed;
        Find<DockPanel>("SheetPane").Visibility = next != null && !pdf ? Visibility.Visible : Visibility.Collapsed;
        Find<DockPanel>("PdfPane").Visibility = pdf ? Visibility.Visible : Visibility.Collapsed;
        Find<TextBox>("Note").Clear();
        pages.Children.Clear();
        visiblePages.Clear();
        offsets = null;
        cells.ItemsSource = null;
        dirty = false;
    }

    private void OpenOffice(string path, System.Threading.Tasks.Task<Engine> prepared)
    {
        Mouse.OverrideCursor = Cursors.Wait;
        Engine next = null;
        try
        {
            next = (prepared ?? System.Threading.Tasks.Task.Run(() => Engine.Open(path, false))).GetAwaiter().GetResult();
            SwitchView(next, path);
            next = null;
            officeTime = engine.LastWrite;
            Display(engine.First, 0, 0, 0, 1);
            Describe();
        }
        finally { Mouse.OverrideCursor = null; if (next != null) next.Dispose(); }
    }

    private void Navigate(int number, int row, int col, double scale)
    {
        if (!CommitCell()) return;
        row = Math.Max(0, Math.Min(1048376, row));
        col = Math.Max(0, Math.Min(16358, col));
        var result = engine.Sheet(number, row, col);
        Display(result, number, row, col, scale);
    }

    private void Display(Reply result, int number, int row, int col, double scale)
    {
        view = result;
        index = number;
        rowStart = row;
        colStart = col;
        zoom = scale;
        if (pdf)
        {
            Find<Button>("UndoNote").IsEnabled = false;
            double width = Window.ActualWidth > 0 ? Window.ActualWidth : Window.Width;
            LayoutPages(slides ? Math.Min(1, (width - 60) * .75 / result.sizes[0][0]) : 1);
            count.Text = (slides ? "幻灯片" : "PDF") + "  ·  连续阅读  ·  共 " + result.sizes.Length + " 页";
            return;
        }
        updating = true;
        sheets.ItemsSource = result.names;
        sheets.SelectedIndex = index;
        updating = false;
        cells.ItemsSource = null;
        cells.Columns.Clear();
        Find<Button>("SheetObjects").Visibility = engine.Workbook != null && engine.Workbook.HasObjects(number)
            ? Visibility.Visible : Visibility.Collapsed;
        var table = new DataTable();
        foreach (string header in result.columns)
        {
            table.Columns.Add(header);
            cells.Columns.Add(new DataGridTextColumn { Header = header, Width = 124,
                Visibility = result.hiddenColumns != null && result.hiddenColumns[cells.Columns.Count]
                    ? Visibility.Collapsed : Visibility.Visible,
                Binding = new Binding("[" + header + "]") { Mode = BindingMode.TwoWay, UpdateSourceTrigger = UpdateSourceTrigger.LostFocus } });
        }
        rowMap = Enumerable.Range(0,200).Where(i=>result.hiddenRows==null || !result.hiddenRows[i]).ToArray();
        int[] visible = new int[200];
        for (int i=0; i<rowMap.Length; i++)
        {
            visible[rowMap[i]]=i;
            table.Rows.Add(table.NewRow());
        }
        Array.Clear(locked, 0, locked.Length);
        foreach (var cell in result.cells)
        {
            int offset = visible[(int)cell[0]], column = (int)cell[1];
            table.Rows[offset][column] = cell[2];
            locked[offset, column] = (bool)cell[3];
            if (engine.Csv == null && cell[2].ToString().Length >= 15 && cells.Columns[column].Width.Value < 188)
                cells.Columns[column].Width = 188;
        }
        cells.ItemsSource = table.DefaultView;
        var first = cells.Columns.FirstOrDefault(c => c.Visibility == Visibility.Visible);
        if (first != null && cells.Items.Count > 0) cells.ScrollIntoView(cells.Items[0], first);
        Find<Button>("UpRows").IsEnabled = row > 0;
        Find<Button>("DownRows").IsEnabled = row < 1048376;
        Find<Button>("LeftCols").IsEnabled = col > 0;
        Find<Button>("RightCols").IsEnabled = col < 16358;
        Find<TextBlock>("Extent").Text = "数据范围  " + result.extent;
        bool csv = officePath.EndsWith(".csv", StringComparison.OrdinalIgnoreCase);
        count.Text = (previewOnly ? "只读  ·  " : "双击编辑  ·  ") + (legacySheet ? "已有结果" : csv ? "CSV 文本" : "公式显示为表达式") + "  ·  第 " + (row + 1) + "–" + (row + 200) + " 行";
    }
}
