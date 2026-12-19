using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using ClosedXML.Excel;

namespace SimplexSolver
{
    public partial class MainWindow : Window
    {
        private DataTable dt;

        public MainWindow()
        {
            InitializeComponent();
            InitializeGrid();
        }

        #region Управление таблицей (Строки и Столбцы)

        private void InitializeGrid()
        {
            dt = new DataTable();
            dt.Columns.Add("Тип строки", typeof(string));
            dt.Columns.Add("x1", typeof(string));
            dt.Columns.Add("x2", typeof(string));
            dt.Columns.Add("Знак", typeof(string));
            dt.Columns.Add("Ресурсы", typeof(string));

            dt.Rows.Add("Ограничение 1", "0", "0", "≤", "0");
            dt.Rows.Add("Ограничение 2", "0", "0", "≤", "0");
            dt.Rows.Add("Целевая функция", "0", "0", "", "0");

            BindGrid();
        }

        private void BindGrid()
        {
            InputGrid.ItemsSource = null;
            InputGrid.Columns.Clear();

            // 1. Столбец "Тип строки"
            InputGrid.Columns.Add(new DataGridTextColumn
            {
                Header = "Тип строки",
                Binding = new System.Windows.Data.Binding("Тип строки"),
                IsReadOnly = true,
                Width = 180
            });

            // 2. Столбцы переменных x1, x2, ...
            int numVars = dt.Columns.Count - 3; // минус "Тип строки", "Знак", "Ресурсы"

            for (int i = 1; i <= numVars; i++)
            {
                InputGrid.Columns.Add(new DataGridTextColumn
                {
                    Header = dt.Columns[i].ColumnName,
                    Binding = new System.Windows.Data.Binding(dt.Columns[i].ColumnName),
                    Width = 80
                });
            }

            // 3. Столбец "Знак" — ComboBox с выбором ≤, ≥, =
            var signColumn = new DataGridComboBoxColumn
            {
                Header = "Знак",
                Width = 70,
                SelectedValueBinding = new System.Windows.Data.Binding("Знак")
                {
                    UpdateSourceTrigger = System.Windows.Data.UpdateSourceTrigger.PropertyChanged
                }
            };

            var signsList = new List<string> { "≤", "≥", "=" };
            signColumn.ItemsSource = signsList;

            var comboStyle = new Style(typeof(ComboBox));
            comboStyle.Setters.Add(new Setter(ComboBox.ItemsSourceProperty, signsList));
            signColumn.ElementStyle = comboStyle;
            signColumn.EditingElementStyle = comboStyle;

            InputGrid.Columns.Add(signColumn);

            // 4. Столбец "Ресурсы"
            InputGrid.Columns.Add(new DataGridTextColumn
            {
                Header = "Ресурсы",
                Binding = new System.Windows.Data.Binding("Ресурсы"),
                Width = 120
            });

            InputGrid.ItemsSource = dt.DefaultView;
        }

        private void AddVariable_Click(object sender, RoutedEventArgs e)
        {
            int currentVars = dt.Columns.Count - 3;
            string newColName = $"x{currentVars + 1}";

            int signColIndex = dt.Columns.IndexOf("Знак");
            dt.Columns.Add(newColName, typeof(string));
            dt.Columns[newColName].SetOrdinal(signColIndex);

            foreach (DataRow row in dt.Rows)
                row[newColName] = "0";

            BindGrid();
        }

        private void RemoveVariable_Click(object sender, RoutedEventArgs e)
        {
            if (dt.Columns.Count <= 4) // минимум: Тип + x1 + Знак + Ресурсы
            {
                MessageBox.Show("Нельзя удалить последнюю переменную!", "Ошибка",
                    MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            int signColIndex = dt.Columns.IndexOf("Знак");
            dt.Columns.RemoveAt(signColIndex - 1);

            BindGrid();
        }

        private void AddConstraint_Click(object sender, RoutedEventArgs e)
        {
            int constraintsCount = dt.Rows.Count - 1;

            DataRow newRow = dt.NewRow();
            newRow["Тип строки"] = $"Ограничение {constraintsCount + 1}";
            newRow["Знак"] = "≤";

            for (int i = 1; i < dt.Columns.Count; i++)
            {
                if (dt.Columns[i].ColumnName != "Знак")
                    newRow[i] = "0";
            }

            dt.Rows.InsertAt(newRow, dt.Rows.Count - 1);
            BindGrid();
        }

        private void RemoveConstraint_Click(object sender, RoutedEventArgs e)
        {
            if (dt.Rows.Count <= 2)
            {
                MessageBox.Show("Нельзя удалить последнее ограничение!", "Ошибка",
                    MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            dt.Rows.RemoveAt(dt.Rows.Count - 2);
            BindGrid();
        }

        private void ClearAll_Click(object sender, RoutedEventArgs e)
        {
            OutputText.Clear();
            dt.Clear();
            dt.Columns.Clear();
            InitializeGrid();
        }

        #endregion

        #region Алгоритм Симплекс-метода

        private double ParseDouble(object value)
        {
            if (value == null || string.IsNullOrWhiteSpace(value.ToString()))
                return 0.0;

            if (double.TryParse(value.ToString().Replace(',', '.'),
                System.Globalization.NumberStyles.Any,
                System.Globalization.CultureInfo.InvariantCulture,
                out double result))
            {
                return result;
            }

            return 0.0;
        }

        private void Solve_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                OutputText.Clear();

                int m = dt.Rows.Count - 1;      // кол-во ограничений
                int n = dt.Columns.Count - 3;   // кол-во переменных

                if (m < 1 || n < 1)
                    throw new Exception("Добавьте переменные и ограничения.");

                bool isMax = RadioMax.IsChecked == true;
                string taskType = isMax ? "МАКСИМИЗАЦИЯ" : "МИНИМИЗАЦИЯ";

                // === 1. Анализ знаков ограничений ===
                int numSlack = 0;
                int numArtificial = 0;
                string[] signs = new string[m];

                for (int i = 0; i < m; i++)
                {
                    signs[i] = dt.Rows[i]["Знак"].ToString().Trim();

                    if (signs[i] == "≤" || signs[i] == "<=")
                    {
                        numSlack++;
                    }
                    else if (signs[i] == "≥" || signs[i] == ">=")
                    {
                        numSlack++;
                        numArtificial++;
                    }
                    else if (signs[i] == "=")
                    {
                        numArtificial++;
                    }
                    else
                    {
                        throw new Exception($"Неверный знак в строке {i + 1}: '{signs[i]}'. Допустимые: ≤, ≥, =");
                    }
                }

                // === 2. Инициализация симплекс-таблицы ===
                // Столбцы: x1..xn | S1..Sk | A1..Ap | RHS | Отношение
                int totalVars = n + numSlack + numArtificial;
                double[,] tab = new double[m + 1, totalVars + 2];

                int slackIdx = 0;
                int artIdx = 0;
                int[] basis = new int[m];

                for (int i = 0; i < m; i++)
                {
                    // Коэффициенты переменных
                    for (int j = 0; j < n; j++)
                    {
                        tab[i, j] = ParseDouble(dt.Rows[i][j + 1]);
                    }

                    // RHS
                    tab[i, totalVars] = ParseDouble(dt.Rows[i]["Ресурсы"]);

                    // Обработка знака
                    if (signs[i] == "≤" || signs[i] == "<=")
                    {
                        tab[i, n + slackIdx] = 1.0;
                        basis[i] = n + slackIdx;
                        slackIdx++;
                    }
                    else if (signs[i] == "≥" || signs[i] == ">=")
                    {
                        tab[i, n + slackIdx] = -1.0;   // surplus
                        slackIdx++;
                        tab[i, n + numSlack + artIdx] = 1.0;
                        basis[i] = n + numSlack + artIdx;
                        artIdx++;
                    }
                    else if (signs[i] == "=")
                    {
                        tab[i, n + numSlack + artIdx] = 1.0;
                        basis[i] = n + numSlack + artIdx;
                        artIdx++;
                    }
                }

                // === 3. М-метод: заполняем F-строку ===
                double M = 10000;

                for (int j = 0; j < n; j++)
                {
                    double coeff = ParseDouble(dt.Rows[m][j + 1]);
                    tab[m, j] = isMax ? -coeff : coeff;
                }

                // Искусственные переменные: штраф M
                for (int j = n + numSlack; j < n + numSlack + numArtificial; j++)
                {
                    tab[m, j] = M;
                }

                tab[m, totalVars] = 0.0;

                // Обнуляем коэффициенты при базисных artificial переменных в F-строке
                for (int i = 0; i < m; i++)
                {
                    int b = basis[i];
                    if (b >= n + numSlack)
                    {
                        double factor = tab[m, b];
                        for (int j = 0; j <= totalVars; j++)
                        {
                            tab[m, j] -= factor * tab[i, j];
                        }
                    }
                }

                // === 4. Вывод начальной таблицы ===
                OutputText.AppendText("═══════════════════════════════════════\n");
                OutputText.AppendText($"ЗАДАЧА: {taskType} (М-метод, M = {M})\n");
                OutputText.AppendText("═══════════════════════════════════════\n");
                OutputText.AppendText("НАЧАЛЬНАЯ СИМПЛЕКС-ТАБЛИЦА\n");
                OutputText.AppendText("═══════════════════════════════════════\n");
                PrintTableau(tab, basis, m, n, numSlack, numArtificial);

                // === 5. Итерационный процесс ===
                int iteration = 1;
                const double EPS = 1e-9;

                while (true)
                {
                    int pivotCol = -1;
                    double extremeVal;

                    if (isMax)
                    {
                        extremeVal = -EPS;
                        for (int j = 0; j < totalVars; j++)
                        {
                            if (tab[m, j] < extremeVal)
                            {
                                extremeVal = tab[m, j];
                                pivotCol = j;
                            }
                        }
                    }
                    else
                    {
                        extremeVal = EPS;
                        for (int j = 0; j < totalVars; j++)
                        {
                            if (tab[m, j] > extremeVal)
                            {
                                extremeVal = tab[m, j];
                                pivotCol = j;
                            }
                        }
                    }

                    if (pivotCol == -1)
                    {
                        string word = isMax ? "отрицательных" : "положительных";
                        OutputText.AppendText($"\n✅ В F-строке нет {word} элементов — решение оптимально!\n");
                        break;
                    }

                    // Поиск разрешающей строки
                    int pivotRow = -1;
                    double minRatio = double.MaxValue;

                    for (int i = 0; i < m; i++)
                    {
                        if (tab[i, pivotCol] > EPS)
                        {
                            double ratio = tab[i, totalVars] / tab[i, pivotCol];
                            tab[i, totalVars + 1] = ratio;

                            if (ratio < minRatio - EPS)
                            {
                                minRatio = ratio;
                                pivotRow = i;
                            }
                        }
                        else
                        {
                            tab[i, totalVars + 1] = double.NaN;
                        }
                    }

                    if (pivotRow == -1)
                    {
                        OutputText.AppendText("\n❌ ЗАДАЧА НЕ ИМЕЕТ РЕШЕНИЯ (функция не ограничена).\n");
                        return;
                    }

                    // Пересчёт таблицы
                    double pivotElement = tab[pivotRow, pivotCol];

                    for (int j = 0; j <= totalVars; j++)
                        tab[pivotRow, j] /= pivotElement;

                    tab[pivotRow, totalVars + 1] = 1.0;

                    for (int i = 0; i <= m; i++)
                    {
                        if (i != pivotRow)
                        {
                            double factor = tab[i, pivotCol];

                            for (int j = 0; j <= totalVars; j++)
                                tab[i, j] -= factor * tab[pivotRow, j];

                            tab[i, totalVars + 1] = double.NaN;
                        }
                    }

                    // Округление почти нулей
                    for (int i = 0; i <= m; i++)
                    {
                        for (int j = 0; j <= totalVars; j++)
                        {
                            if (Math.Abs(tab[i, j]) < EPS)
                                tab[i, j] = 0.0;
                        }
                    }

                    basis[pivotRow] = pivotCol;

                    OutputText.AppendText("\n═══════════════════════════════════════\n");
                    OutputText.AppendText($"ИТЕРАЦИЯ {iteration}\n");
                    OutputText.AppendText("═══════════════════════════════════════\n");
                    PrintTableau(tab, basis, m, n, numSlack, numArtificial);

                    iteration++;
                    if (iteration > 100)
                    {
                        OutputText.AppendText("\n⚠ Превышен лимит итераций (100).\n");
                        break;
                    }
                }

                // === 6. Проверка: остались ли искусственные переменные в базисе ===
                bool hasArtificialInBasis = false;

                for (int i = 0; i < m; i++)
                {
                    if (basis[i] >= n + numSlack)
                    {
                        if (Math.Abs(tab[i, totalVars]) > EPS)
                        {
                            hasArtificialInBasis = true;
                            break;
                        }
                    }
                }

                if (hasArtificialInBasis)
                {
                    OutputText.AppendText("\n❌ ЗАДАЧА НЕ ИМЕЕТ РЕШЕНИЯ (система ограничений несовместна).\n");
                    OutputText.AppendText("В оптимальном решении остались искусственные переменные с ненулевым значением.\n");
                    return;
                }

                // === 7. Извлечение ответа ===
                OutputText.AppendText("\n═══════════════════════════════════════\n");
                OutputText.AppendText("ОПТИМАЛЬНЫЙ ПЛАН\n");
                OutputText.AppendText("═══════════════════════════════════════\n");

                double[] x = new double[n];

                for (int i = 0; i < m; i++)
                {
                    int varIndex = basis[i];
                    if (varIndex < n)
                        x[varIndex] = tab[i, totalVars];
                }

                for (int j = 0; j < n; j++)
                    OutputText.AppendText($"x{j + 1} = {Math.Round(x[j], 4)}\n");

                double result = tab[m, totalVars];
                string resultText = isMax ? "МАКСИМАЛЬНОЕ" : "МИНИМАЛЬНОЕ";
                OutputText.AppendText($"\n💰 {resultText} ЗНАЧЕНИЕ ЦФ: Z = {Math.Round(result, 4)}\n");
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка: {ex.Message}", "Ошибка",
                    MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void PrintTableau(double[,] tab, int[] basis, int m, int n, int numSlack, int numArtificial)
        {
            int totalCols = n + numSlack + numArtificial + 1;
            StringBuilder sb = new StringBuilder();

            // Заголовок
            sb.Append("Базис\t|");
            for (int j = 0; j < n; j++) sb.Append($" x{j + 1,6} |");
            for (int j = 0; j < numSlack; j++) sb.Append($" S{j + 1,6} |");
            for (int j = 0; j < numArtificial; j++) sb.Append($" A{j + 1,6} |");
            sb.Append($" {"RHS",8} | {"Отн.",8}\n");
            sb.Append(new string('-', 20 + totalCols * 8) + "\n");

            for (int i = 0; i <= m; i++)
            {
                string rowName;
                if (i == m)
                {
                    rowName = "F-стр";
                }
                else
                {
                    int b = basis[i];
                    if (b < n) rowName = $"x{b + 1}";
                    else if (b < n + numSlack) rowName = $"S{b - n + 1}";
                    else rowName = $"A{b - n - numSlack + 1}";
                }

                sb.Append($"{rowName,5}\t|");

                for (int j = 0; j < totalCols; j++)
                {
                    double val = tab[i, j];
                    string formatted = (Math.Abs(val - Math.Round(val)) < 1e-9)
                        ? $"{Math.Round(val),6}"
                        : $"{val,6:F2}";
                    sb.Append($" {formatted} |");
                }

                if (i < m)
                {
                    double ratio = tab[i, n + numSlack + numArtificial + 1];
                    sb.Append($" {(double.IsNaN(ratio) ? "—" : ratio.ToString("F2")),-8}");
                }
                else
                {
                    sb.Append($" {"—",-8}");
                }

                sb.Append("\n");
            }

            OutputText.AppendText(sb.ToString());
        }

        #endregion

        #region Работа с Excel (Выгрузка и Загрузка)

        private void ExportToExcel_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                using (var workbook = new XLWorkbook())
                {
                    var sheet = workbook.Worksheets.Add("ЗЛП Симплекс");

                    // Заголовки
                    sheet.Cell(1, 1).Value = "Тип";
                    for (int i = 1; i < dt.Columns.Count; i++)
                    {
                        sheet.Cell(1, i + 1).Value = dt.Columns[i].ColumnName;
                    }

                    // Данные
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        for (int j = 0; j < dt.Columns.Count; j++)
                        {
                            sheet.Cell(i + 2, j + 1).Value = dt.Rows[i][j].ToString();
                        }
                    }

                    // Форматирование заголовков
                    var headerRange = sheet.Range(1, 1, 1, dt.Columns.Count);
                    headerRange.Style.Font.Bold = true;
                    headerRange.Style.Fill.BackgroundColor = XLColor.LightBlue;

                    sheet.Columns().AdjustToContents();

                    // Лист с результатом
                    if (!string.IsNullOrEmpty(OutputText.Text))
                    {
                        var sheet2 = workbook.Worksheets.Add("Результат");
                        sheet2.Cell(1, 1).Value = OutputText.Text;
                        sheet2.Cell(1, 1).Style.Alignment.WrapText = true;
                        sheet2.Columns().AdjustToContents();
                    }

                    var saveDialog = new Microsoft.Win32.SaveFileDialog
                    {
                        Filter = "Excel files (*.xlsx)|*.xlsx",
                        FileName = "ЗЛП_Результат.xlsx"
                    };

                    if (saveDialog.ShowDialog() == true)
                    {
                        workbook.SaveAs(saveDialog.FileName);
                        MessageBox.Show($"Файл сохранён:\n{saveDialog.FileName}",
                            "Успех", MessageBoxButton.OK, MessageBoxImage.Information);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка при выгрузке: {ex.Message}", "Ошибка",
                    MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void ImportFromExcel_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                var openDialog = new Microsoft.Win32.OpenFileDialog
                {
                    Filter = "Excel files (*.xlsx)|*.xlsx",
                    Title = "Выберите файл с данными ЗЛП"
                };

                if (openDialog.ShowDialog() != true)
                    return;

                using (var workbook = new XLWorkbook(openDialog.FileName))
                {
                    var sheet = workbook.Worksheets.FirstOrDefault();
                    if (sheet == null)
                    {
                        MessageBox.Show("В файле нет листов.", "Ошибка",
                            MessageBoxButton.OK, MessageBoxImage.Error);
                        return;
                    }

                    int lastRow = sheet.LastRowUsed()?.RowNumber() ?? 0;
                    int lastCol = sheet.LastColumnUsed()?.ColumnNumber() ?? 0;

                    if (lastRow < 2 || lastCol < 4)
                    {
                        MessageBox.Show("Файл не соответствует формату (минимум 2 строки и 4 столбца).",
                            "Ошибка", MessageBoxButton.OK, MessageBoxImage.Error);
                        return;
                    }

                    // Кол-во переменных = всего столбцов - 3 (Тип, Знак, Ресурсы)
                    int numVars = lastCol - 3;
                    if (numVars < 1)
                    {
                        MessageBox.Show("Не найдено ни одной переменной.", "Ошибка",
                            MessageBoxButton.OK, MessageBoxImage.Error);
                        return;
                    }

                    // Пересоздаём DataTable
                    dt = new DataTable();
                    dt.Columns.Add("Тип строки", typeof(string));
                    for (int i = 1; i <= numVars; i++)
                        dt.Columns.Add($"x{i}", typeof(string));
                    dt.Columns.Add("Знак", typeof(string));
                    dt.Columns.Add("Ресурсы", typeof(string));

                    // Читаем строки данных (со строки 2)
                    for (int r = 2; r <= lastRow; r++)
                    {
                        DataRow dr = dt.NewRow();
                        dr["Тип строки"] = sheet.Cell(r, 1).GetString();

                        for (int c = 2; c <= numVars + 1; c++)
                            dr[$"x{c - 1}"] = sheet.Cell(r, c).GetString();

                        dr["Знак"] = sheet.Cell(r, numVars + 2).GetString();
                        dr["Ресурсы"] = sheet.Cell(r, numVars + 3).GetString();

                        dt.Rows.Add(dr);
                    }

                    // Проверка, что последняя строка — целевая функция
                    if (dt.Rows.Count > 0 &&
                        !dt.Rows[dt.Rows.Count - 1]["Тип строки"].ToString()
                            .ToLower().Contains("целев"))
                    {
                        DataRow cfRow = dt.NewRow();
                        cfRow["Тип строки"] = "Целевая функция";
                        for (int i = 1; i < dt.Columns.Count; i++)
                            cfRow[i] = "0";
                        dt.Rows.Add(cfRow);
                    }

                    BindGrid();
                    OutputText.AppendText($"✅ Данные загружены из файла: {openDialog.FileName}\n");
                    OutputText.AppendText($"Переменных: {numVars}, строк: {dt.Rows.Count}\n");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка при загрузке: {ex.Message}", "Ошибка",
                    MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        #endregion
    }
}