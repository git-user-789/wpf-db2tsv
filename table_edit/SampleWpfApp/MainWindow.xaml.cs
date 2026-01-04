using ClosedXML.Excel;
using System.Data;
using Microsoft.Data.SqlClient;
using System.IO;
using System.Text;
using System.Windows;
using System.Windows.Controls;

namespace SampleWpfApp
{
    public partial class MainWindow : Window
    {
        private DataTable? _table;

        public MainWindow()
        {
            InitializeComponent();
            LoadTable();

            // 行番号を表示するイベント
            MyGrid.LoadingRow += MyGrid_LoadingRow;
            MyGrid.LayoutUpdated += MyGrid_LayoutUpdated;

            LoadTableList();


        }
        private void MyGrid_LoadingRow(object? sender, DataGridRowEventArgs e)
        {
            // 行番号を表示（0始まりなので +1）
            e.Row.Header = (e.Row.GetIndex() + 1).ToString();
        }
        private void MyGrid_LayoutUpdated(object? sender, EventArgs e)
        {
            var newRow = MyGrid.ItemContainerGenerator.ContainerFromIndex(MyGrid.Items.Count - 1) as DataGridRow;

            if (newRow != null && newRow.IsNewItem)
            {
                newRow.Header = ""; // ← 新規追加行の番号を消す
            }
        }

        private void LoadTable()
        {
            _table = new DataTable();
            _table.Columns.Add("列1");
            _table.Columns.Add("列2");
            _table.Columns.Add("列3");

            _table.Rows.Add("A1", "B1", "C1");
            _table.Rows.Add("A2", "B2", "C2");
            _table.Rows.Add("A3", "B3", "C3");

            MyGrid.ItemsSource = _table.DefaultView;
        }

        private void OnExportSqlClick(object sender, RoutedEventArgs e)
        {
            string folder = @"c:\temp";

            if (!Directory.Exists(folder))
            {
                Directory.CreateDirectory(folder);
            }

            string path = Path.Combine(folder, "output.sql");

            var sb = new StringBuilder();

            // ▼ GUI の列順を取得（TSV と同じ）
            var orderedColumns = MyGrid.Columns
                .OrderBy(c => c.DisplayIndex)
                .ToList();

            foreach (var item in MyGrid.Items)
            {
                if (item is not DataRowView rowView)
                    continue;

                DataRow row = rowView.Row;

                // INSERT 文の開始
                sb.Append("INSERT INTO YourTableName (");

                // ▼ 列名（GUI の列順）
                for (int i = 0; i < orderedColumns.Count; i++)
                {
                    sb.Append(orderedColumns[i].SortMemberPath);

                    if (i < orderedColumns.Count - 1)
                        sb.Append(", ");
                }

                sb.Append(") VALUES (");

                // ▼ 値（GUI の列順）
                for (int i = 0; i < orderedColumns.Count; i++)
                {
                    var col = orderedColumns[i];
                    var columnName = col.SortMemberPath;

                    var value = row[columnName];

                    // NULL の扱い
                    if (value == DBNull.Value)
                    {
                        sb.Append("NULL");
                    }
                    else
                    {
                        // SQL エスケープ
                        var escaped = value.ToString()?.Replace("'", "''");
                        sb.Append($"'{escaped}'");
                    }

                    if (i < orderedColumns.Count - 1)
                        sb.Append(", ");
                }

                sb.AppendLine(");");
            }

            File.WriteAllText(path, sb.ToString(), Encoding.UTF8);

            MessageBox.Show($"SQLファイルを出力しました。\n{path}");
        }

        private void OnExportTsvClick(object sender, RoutedEventArgs e)
        {
            string folder = @"c:\temp";

            if (!Directory.Exists(folder))
            {
                Directory.CreateDirectory(folder);
            }

            string path = Path.Combine(folder, "output.tsv");

            StringBuilder sb = new StringBuilder();

            var orderedColumns = MyGrid.Columns
                .OrderBy(c => c.DisplayIndex)
                .ToList();

            // ▼ ヘッダー行（GUI の列順）
            for (int i = 0; i < orderedColumns.Count; i++)
            {
                sb.Append(orderedColumns[i].Header?.ToString());

                if (i < orderedColumns.Count - 1)
                    sb.Append('\t');   // 最後の列にはタブを付けない
            }
            sb.AppendLine();

            // ▼ データ行（GUI の列順）
            foreach (var item in MyGrid.Items)
            {
                if (item is not DataRowView rowView)
                    continue;

                DataRow row = rowView.Row;

                for (int i = 0; i < orderedColumns.Count; i++)
                {
                    var col = orderedColumns[i];
                    var columnName = col.SortMemberPath;

                    sb.Append(row[columnName]?.ToString());

                    if (i < orderedColumns.Count - 1)
                        sb.Append('\t');   // 最後の列にはタブを付けない
                }

                sb.AppendLine();
            }

            File.WriteAllText(path, sb.ToString(), Encoding.UTF8);

            MessageBox.Show($"TSVファイルを出力しました。\n{path}");
        }
        private void LoadTsvButton_Click(object sender, RoutedEventArgs e)
        {
            var dialog = new Microsoft.Win32.OpenFileDialog
            {
                Filter = "TSV Files (*.tsv)|*.tsv|All Files (*.*)|*.*"
            };

            if (dialog.ShowDialog() == true)
            {
                LoadTsv(dialog.FileName);
            }
        }
        private void OnExportExcelClick(object sender, RoutedEventArgs e)
        {
            var dialog = new Microsoft.Win32.SaveFileDialog
            {
                Filter = "Excel ファイル (*.xlsx)|*.xlsx",
                FileName = "export.xlsx"
            };

            if (dialog.ShowDialog() == true)
            {
                ExportExcel(dialog.FileName);
                MessageBox.Show("Excelファイルを出力しました。");
            }
        }
        private void LoadTsv(string filePath)
        {
            var lines = File.ReadAllLines(filePath, Encoding.UTF8);

            if (lines.Length == 0)
                return;

            // 新しい DataTable を作成
            var dt = new DataTable();

            // 1行目はヘッダー
            var headers = lines[0].Split('\t');
            foreach (var header in headers)
            {
                dt.Columns.Add(header);
            }

            // 2行目以降はデータ
            for (int i = 1; i < lines.Length; i++)
            {
                var values = lines[i].Split('\t');
                dt.Rows.Add(values);
            }

            // DataGrid に反映
            _table = dt;
            MyGrid.ItemsSource = _table.DefaultView;

            MessageBox.Show($"TSVファイルを読込みました。\n{filePath}");
        }
        private void ExportExcel(string filePath)
        {
            using var workbook = new XLWorkbook();
            var ws = workbook.Worksheets.Add("Sheet1");

            var orderedColumns = MyGrid.Columns
                .OrderBy(c => c.DisplayIndex)
                .ToList();

            // ヘッダー
            for (int col = 0; col < orderedColumns.Count; col++)
            {
                ws.Cell(1, col + 1).Value = orderedColumns[col].Header?.ToString();
            }

            // データ
            int rowIndex = 2;

            foreach (var item in MyGrid.Items)
            {
                if (item is not DataRowView rowView)
                    continue;

                DataRow row = rowView.Row;

                for (int col = 0; col < orderedColumns.Count; col++)
                {
                    var columnName = orderedColumns[col].SortMemberPath;
                    ws.Cell(rowIndex, col + 1).Value = row[columnName]?.ToString();
                }

                rowIndex++;
            }

            workbook.SaveAs(filePath);
        }
        private void LoadTableList()
        {
            string connectionString =
                "Server=localhost\\SQLEXPRESS;" +
                "Database=sample001;" +
                "User Id=sa;" +
                "Password=zaq12wsx;" +
                "TrustServerCertificate=True;";

            using var conn = new SqlConnection(connectionString);
            conn.Open();

            // テーブル一覧を取得するクエリ
            string sql = @"
                SELECT TABLE_NAME
                FROM INFORMATION_SCHEMA.TABLES
                WHERE TABLE_TYPE = 'BASE TABLE'
                ORDER BY TABLE_NAME;
            ";

            using var cmd = new SqlCommand(sql, conn);
            using var adapter = new SqlDataAdapter(cmd);

            var dt = new DataTable();
            adapter.Fill(dt);

            // DataGrid に表示
            TableListGrid.ItemsSource = dt.DefaultView;
        }
        private void TableListGrid_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (TableListGrid.SelectedItem is DataRowView row)
            {
                string tableName = row["TABLE_NAME"]?.ToString() ?? "";
                LoadTableData(tableName);
            }
        }
        private void LoadTableData(string tableName)
        {
            string connectionString =
                "Server=localhost\\SQLEXPRESS;" +
                "Database=sample001;" +
                "User Id=sa;" +
                "Password=zaq12wsx;" +
                "TrustServerCertificate=True;";

            using var conn = new SqlConnection(connectionString);
            conn.Open();

            string sql = $"SELECT * FROM [{tableName}]";

            using var cmd = new SqlCommand(sql, conn);
            using var adapter = new SqlDataAdapter(cmd);

            var dt = new DataTable();
            adapter.Fill(dt);

            // 既存の DataGrid に表示
            MyGrid.ItemsSource = dt.DefaultView;
        }
    }
}
