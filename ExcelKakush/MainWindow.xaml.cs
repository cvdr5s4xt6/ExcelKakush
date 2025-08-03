using ClosedXML.Excel;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Windows;
using System.Diagnostics;

namespace ExcelKakush
{
    public partial class MainWindow : Window
    {
        public MainWindow()
        {
            InitializeComponent();
        }

        private void OnInsertClick(object sender, RoutedEventArgs e)
        {
            string input = InputTextBox.Text;
            if (string.IsNullOrWhiteSpace(input))
            {
                MessageBox.Show("Пожалуйста, вставьте текст отчета.");
                return;
            }

            input = FormatInput(input);
            input = input.Replace("\r\n", "\n")
                         .Replace('\r', '\n')
                         .Replace("\u2028", "\n")
                         .Replace("\u2029", "\n");

            input = CleanText(input);

            if (!input.Contains("\n"))
            {
                MessageBox.Show("Отчет должен содержать переносы строк. Пример:\nДата: 01.07.2025\nСотрудник: Иван\nПеревозка: 100");
                return;
            }

            string filePath = @"C:\Users\asdot\Downloads\Artur.xlsx";
            if (!File.Exists(filePath))
            {
                MessageBox.Show($"Файл Excel не найден по пути: {filePath}");
                return;
            }

            try
            {
                // Разделяем входной текст на отдельные отчеты
                var reports = SplitReports(input);
                if (reports.Count == 0)
                {
                    MessageBox.Show("Не найдено ни одного отчета в тексте.");
                    return;
                }

                using (var workbook = new XLWorkbook(filePath))
                {
                    var ws = workbook.Worksheet(1);

                    foreach (var report in reports)
                    {
                        try
                        {
                            ProcessSingleReport(report, ws);
                        }
                        catch (Exception ex)
                        {
                            MessageBox.Show($"Ошибка при обработке отчета:\n{report}\n\nОшибка: {ex.Message}");
                            return;
                        }
                    }

                    workbook.Save();
                    MessageBox.Show($"Успешно обработано {reports.Count} отчетов. Файл сохранён: {File.GetLastWriteTime(filePath)}");

                    Process.Start(new ProcessStartInfo
                    {
                        FileName = filePath,
                        UseShellExecute = true
                    });
                }
            }
            catch (Exception ex)
            {
                string errorText = $"Ошибка: {ex.Message}\n\nСтек:\n{ex.StackTrace}";
                File.WriteAllText(@"C:\Users\asdot\OneDrive\Рабочий стол\error.txt", errorText);
                MessageBox.Show("Произошла ошибка при записи в Excel. Подробности в файле error.txt на рабочем столе.");
            }
        }

        private List<string> SplitReports(string input)
        {
            var reports = new List<string>();
            var lines = input.Split(new[] { '\n' }, StringSplitOptions.RemoveEmptyEntries);

            int currentReportStart = 0;
            for (int i = 0; i < lines.Length; i++)
            {
                if (lines[i].Trim().StartsWith("Дата:", StringComparison.OrdinalIgnoreCase) && i > currentReportStart)
                {
                    reports.Add(string.Join("\n", lines.Skip(currentReportStart).Take(i - currentReportStart)));
                    currentReportStart = i;
                }
            }

            // Добавляем последний отчет
            if (currentReportStart < lines.Length)
            {
                reports.Add(string.Join("\n", lines.Skip(currentReportStart)));
            }

            return reports;
        }

        private void ProcessSingleReport(string reportText, IXLWorksheet ws)
        {
            Dictionary<string, string> values;
            DateTime date;

            values = ParseText(reportText, out date);

            // Проверка обязательных полей
            if (date == DateTime.MinValue)
            {
                throw new Exception("Поле \"Дата\" обязательно для заполнения и должно быть корректным.");
            }

            if (!values.ContainsKey("пвз") || string.IsNullOrWhiteSpace(values["пвз"]))
            {
                throw new Exception("Поле \"ПВЗ\" обязательно для заполнения.");
            }

            if (!values.ContainsKey("сотрудник") || string.IsNullOrWhiteSpace(values["сотрудник"]))
            {
                throw new Exception("Поле \"Сотрудник\" обязательно для заполнения.");
            }

            // Преобразуем ПВЗ в число для проверки
            if (!int.TryParse(values["пвз"], out int currentPvz))
            {
                throw new Exception("Поле 'ПВЗ' должно содержать число.");
            }

            // Рассчитываем суммы
            int perevozkaMain = GetInt(values, "перевозка основная");
            int perevozka2 = GetInt(values, "перевозка 2");
            int fresh = GetInt(values, "фреш");
            int totalPerevozka = perevozkaMain + perevozka2 + fresh;

            if (totalPerevozka == 0)
            {
                throw new Exception("Сумма перевозок должна быть больше 0.");
            }

            int vydano = GetInt(values, "выдано");
            if (vydano == 0)
            {
                throw new Exception("Поле \"Выдано\" обязательно для заполнения и должно быть больше 0.");
            }

            // Находим все строки с нужной датой
            var targetCells = ws.Column("A").CellsUsed()
                .Where(c => c.GetFormattedString().Trim() == date.ToString("dd.MM.yyyy"))
                .ToList();

            // Проверяем, есть ли уже запись с такой датой и таким же ПВЗ
            bool pvzExists = false;
            int targetRow = ws.LastRowUsed().RowNumber() + 1; // По умолчанию добавляем в конец
            int firstEmptyRowForDate = -1;

            foreach (var cell in targetCells)
            {
                int rowNum = cell.Address.RowNumber;
                var pvzCell = ws.Cell(rowNum, "B"); // Столбец B - ПВЗ
                var employeeCell = ws.Cell(rowNum, "C"); // Столбец C - Сотрудник

                // Проверяем, есть ли строка с таким же ПВЗ
                if (pvzCell.TryGetValue<int>(out int existingPvz) && existingPvz == currentPvz)
                {
                    // Нашли строку с такой же датой и таким же ПВЗ - перезаписываем
                    targetRow = rowNum;
                    pvzExists = true;
                    break;
                }

                // Проверяем, есть ли пустая строка (без ПВЗ и сотрудника)
                if (string.IsNullOrWhiteSpace(pvzCell.GetString()))
                {
                    // Запоминаем первую пустую строку для этой даты
                    if (firstEmptyRowForDate == -1)
                    {
                        firstEmptyRowForDate = rowNum;
                    }
                }
            }
            // Если не нашли строку с таким же ПВЗ
            if (!pvzExists)
            {
                // Если есть пустая строка для этой даты - используем ее
                if (firstEmptyRowForDate != -1)
                {
                    targetRow = firstEmptyRowForDate;
                }
                else
                {
                    // Иначе добавляем новую строку в конец
                    targetRow = ws.LastRowUsed().RowNumber() + 1;
                }
            }

            // Записываем данные в целевую строку
            ws.Cell(targetRow, "A").Value = date.ToString("dd.MM.yyyy");
            ws.Cell(targetRow, "B").Value = currentPvz;
            ws.Cell(targetRow, "C").Value = values["сотрудник"];

            int vydanoValue = GetInt(values, "выдано");
            int seller = GetInt(values, "селлер") + GetInt(values, "fbo");
            int bagazh = GetInt(values, "багаж");
            int vydacha = GetInt(values, "выдача см");

            ws.Cell(targetRow, "D").Value = totalPerevozka > 0 ? totalPerevozka : (int?)null;
            ws.Cell(targetRow, "E").Value = vydanoValue > 0 ? vydanoValue : (int?)null;
            ws.Cell(targetRow, "F").Value = seller > 0 ? seller : (int?)null;
            ws.Cell(targetRow, "G").Value = bagazh > 0 ? bagazh : (int?)null;
            ws.Cell(targetRow, "I").Value = vydacha > 0 ? vydacha : (int?)null;

            ws.Cell(targetRow, "H").Value = "";
            ws.Cell(targetRow, "L").Value = "";
            ws.Cell(targetRow, "M").Value = "";
            ws.Cell(targetRow, "N").Value = 1;

            try
            {
                var rowRange = ws.Range($"A{targetRow}:N{targetRow}");
                rowRange.Style.Font.FontName = "Arial";
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Не удалось применить стиль: " + ex.Message);
            }
        }
        private string FormatInput(string input)
        {
            string[] keys = {
                "Дата:", "Сотрудник:", "ПВЗ:", "Перевозка основная:", "Перевозка 2:", "Фреш:",
                "Выдано:", "Селлер:", "Багаж:", "Выдача СМ:", "FBO:",
                "Недостачи:", "Почта:"
            };

            foreach (var key in keys)
            {
                input = Regex.Replace(input, @"(?<!^)(?<!\n)" + Regex.Escape(key), "\n" + key, RegexOptions.IgnoreCase);
            }

            return input;
        }

        private string CleanText(string input)
        {
            var cleaned = new string(input
                .Where(c => c == '\n' || c == '\r' || (c >= 32 && c != 127 && c < 0x2000))
                .ToArray());

            return cleaned.Replace('\u00A0', ' ').Replace('\u200B', ' ').Trim();
        }

        private Dictionary<string, string> ParseText(string input, out DateTime date)
        {
            var lines = input.Split(new[] { '\n', '\r' }, StringSplitOptions.RemoveEmptyEntries);
            var dict = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            date = DateTime.MinValue;

            foreach (var line in lines)
            {
                var cleanLine = line.Trim();
                if (cleanLine.StartsWith("Дата:", StringComparison.OrdinalIgnoreCase))
                {
                    string rawDate = cleanLine.Split(new[] { ':' }, 2)[1].Trim();
                    rawDate = CleanText(rawDate).Replace('。', '.').Replace(',', '.');

                    // Пробуем распарсить в формате dd.MM.yyyy
                    if (!DateTime.TryParseExact(rawDate, "dd.MM.yyyy", CultureInfo.InvariantCulture, DateTimeStyles.None, out date))
                    {
                        // Если не получилось, пробуем формат dd.MM.yy
                        if (!DateTime.TryParseExact(rawDate, "dd.MM.yy", CultureInfo.InvariantCulture, DateTimeStyles.None, out date))
                        {
                            throw new Exception($"Дата '{rawDate}' должна быть в формате ДД.ММ.ГГГГ или ДД.ММ.ГГ");
                        }
                    }
                }
                else if (cleanLine.Contains(":"))
                {
                    var parts = cleanLine.Split(new[] { ':' }, 2);
                    dict[parts[0].Trim().ToLower()] = parts[1].Trim();
                }
            }

            if (date == DateTime.MinValue)
                throw new Exception("Дата не найдена или указана неверно.");

            return dict;
        }

        private int GetInt(Dictionary<string, string> dict, string key)
        {
            if (dict.TryGetValue(key.ToLower(), out string val))
            {
                // Ищем первое число в строке (перед скобками или другими символами)
                var match = Regex.Match(val, @"^(-?\d+)");
                if (match.Success && int.TryParse(match.Value, out int num))
                    return num;
            }
            return 0;
        }
    }
}