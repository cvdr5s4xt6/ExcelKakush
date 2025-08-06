using ClosedXML.Excel;
using Newtonsoft.Json;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Windows;

namespace ExcelKakush
{
    public partial class MainWindow : Window
    {
        private const string GoogleScriptUrl = "https://script.google.com/macros/s/AKfycbyukl18WEOcHO39iBH_jHvFSLD19yyvxzo3FaFUJP_HSsK_7eXTnr1hmhqNE52Dn7lSTA/exec";
        private const string ErrorLogPath = @"C:\Users\asdot\OneDrive\Рабочий стол\error.txt";
        private const string ExcelFilePath = @"C:\Users\asdot\Downloads\Artur.xlsx";

        public MainWindow()
        {
            InitializeComponent();
        }

        private void LogError(string message, Exception ex = null)
        {
            try
            {
                string errorText = $"[{DateTime.Now}] {message}\n";
                if (ex != null)
                {
                    errorText += $"Exception: {ex.Message}\nStack Trace: {ex.StackTrace}\n\n";
                }

                File.AppendAllText(ErrorLogPath, errorText);
            }
            catch (Exception logEx)
            {
                MessageBox.Show($"Не удалось записать в лог ошибок: {logEx.Message}");
            }
        }

        private void OnInsertClick(object sender, RoutedEventArgs e)
        {
            string input = InputTextBox.Text;
            if (string.IsNullOrWhiteSpace(input))
            {
                LogError("Пользователь не ввел текст отчета.");
                MessageBox.Show("Пожалуйста, вставьте текст отчета.");
                return;
            }

            try
            {
                input = FormatInput(input);
                input = input.Replace("\r\n", "\n")
                             .Replace('\r', '\n')
                             .Replace("\u2028", "\n")
                             .Replace("\u2029", "\n");

                input = CleanText(input);

                if (!input.Contains("\n"))
                {
                    string errorMsg = "Отчет должен содержать переносы строк. Пример:\nДата: 01.07.2025\nСотрудник: Иван\nПеревозка: 100";
                    LogError(errorMsg);
                    MessageBox.Show(errorMsg);
                    return;
                }

                if (!File.Exists(ExcelFilePath))
                {
                    string errorMsg = $"Файл Excel не найден по пути: {ExcelFilePath}";
                    LogError(errorMsg);
                    MessageBox.Show(errorMsg);
                    return;
                }

                var reports = SplitReports(input);
                if (reports.Count == 0)
                {
                    string errorMsg = "Не найдено ни одного отчета в тексте.";
                    LogError(errorMsg);
                    MessageBox.Show(errorMsg);
                    return;
                }

                // Попытка открыть файл Excel с несколькими попытками
                bool excelSaved = false;
                int attempts = 0;
                const int maxAttempts = 5;
                const int delayMs = 1000;

                while (attempts < maxAttempts && !excelSaved)
                {
                    try
                    {
                        using (var workbook = new XLWorkbook(ExcelFilePath))
                        {
                            var ws = workbook.Worksheet(1);

                            foreach (var report in reports)
                            {
                                try
                                {
                                    ProcessSingleReport(report, ws);
                                    // Отправка в Google Sheets теперь в отдельном блоке try-catch
                                    try
                                    {
                                        ProcessSingleReportForGoogleSheets(report);
                                    }
                                    catch (Exception gsEx)
                                    {
                                        LogError($"Ошибка при отправке в Google Sheets (отчет будет сохранен в Excel):\n{report}", gsEx);
                                        // Продолжаем обработку, даже если Google Sheets не работает
                                    }
                                }
                                catch (Exception ex)
                                {
                                    string errorMsg = $"Ошибка при обработке отчета:\n{report}\n\nОшибка: {ex.Message}";
                                    LogError(errorMsg, ex);
                                    MessageBox.Show(errorMsg);
                                    return;
                                }
                            }

                            workbook.Save();
                            excelSaved = true;
                            string successMsg = $"Успешно обработано {reports.Count} отчетов. Файл сохранён: {File.GetLastWriteTime(ExcelFilePath)}";
                            LogError(successMsg);
                            MessageBox.Show(successMsg);

                            Process.Start(new ProcessStartInfo
                            {
                                FileName = ExcelFilePath,
                                UseShellExecute = true
                            });
                        }
                    }
                    catch (IOException ioEx) when (ioEx.Message.Contains("used by another process"))
                    {
                        attempts++;
                        if (attempts < maxAttempts)
                        {
                            LogError($"Файл Excel занят, попытка {attempts} из {maxAttempts}. Ожидание {delayMs}мс...");
                            Thread.Sleep(delayMs);
                        }
                        else
                        {
                            LogError("Не удалось получить доступ к файлу Excel после нескольких попыток", ioEx);
                            MessageBox.Show("Файл Excel занят другим процессом. Закройте его и попробуйте снова.");
                            return;
                        }
                    }
                    catch (Exception ex)
                    {
                        LogError("Критическая ошибка при работе с Excel", ex);
                        MessageBox.Show("Произошла критическая ошибка при работе с Excel. Подробности в файле error.txt на рабочем столе.");
                        return;
                    }
                }
            }
            catch (Exception ex)
            {
                LogError("Критическая ошибка в основном потоке обработки", ex);
                MessageBox.Show("Произошла критическая ошибка. Подробности в файле error.txt на рабочем столе.");
            }
        }

        private void ProcessSingleReportForGoogleSheets(string reportText)
        {
            try
            {
                Dictionary<string, string> values;
                DateTime date;

                values = ParseText(reportText, out date);

                if (date == DateTime.MinValue)
                    throw new Exception("Поле \"Дата\" обязательно для заполнения.");

                if (!values.ContainsKey("пвз") || string.IsNullOrWhiteSpace(values["пвз"]))
                    throw new Exception("Поле \"ПВЗ\" обязательно для заполнения.");

                if (!values.ContainsKey("сотрудник") || string.IsNullOrWhiteSpace(values["сотрудник"]))
                    throw new Exception("Поле \"Сотрудник\" обязательно для заполнения.");

                if (!int.TryParse(values["пвз"], out int currentPvz))
                    throw new Exception("Поле 'ПВЗ' должно содержать число.");

                int perevozkaMain = GetInt(values, "перевозка основная");
                int perevozka2 = GetInt(values, "перевозка 2");
                int fresh = GetInt(values, "фреш");
                int totalPerevozka = perevozkaMain + perevozka2 + fresh;

                if (totalPerevozka == 0)
                    throw new Exception("Сумма перевозок должна быть больше 0.");

                int vydano = GetInt(values, "выдано");
                if (vydano == 0)
                    throw new Exception("Поле \"Выдано\" обязательно для заполнения.");

                var postData = new Dictionary<string, object>
                {
                    { "date", date.ToString("dd.MM.yyyy") }, // Изменено на формат dd.MM.yyyy
                    { "pvz", currentPvz },
                    { "employee", values["сотрудник"] },
                    { "perevozka", totalPerevozka },
                    { "vydano", vydano },
                    { "seller", GetInt(values, "селлер") + GetInt(values, "fbo") },
                    { "bagazh", GetInt(values, "багаж") },
                    { "vydacha", GetInt(values, "выдача см") },
                    { "h_value", "" },
                    { "l_value", "" },
                    { "m_value", "" },
                    { "n_value", 1 }
                };

                SendDataToGoogleSheets(postData);
            }
            catch (Exception ex)
            {
                LogError($"Ошибка в ProcessSingleReportForGoogleSheets для отчета: {reportText}", ex);
                throw;
            }
        }

        private void SendDataToGoogleSheets(Dictionary<string, object> data)
        {
            try
            {
                string json = JsonConvert.SerializeObject(data);
                using (var client = new WebClient())
                {
                    client.Headers[HttpRequestHeader.ContentType] = "application/json";
                    client.Encoding = Encoding.UTF8;

                    // Добавляем debug-параметр
                    string url = $"{GoogleScriptUrl}?debug=true";
                    string responseContent = client.UploadString(url, "POST", json);

                    // Десериализация ответа
                    var result = JsonConvert.DeserializeObject<GoogleSheetsResponse>(responseContent);

                    if (result == null)
                        throw new Exception("Не удалось разобрать ответ сервера");

                    if (result.Status != "success")
                    {
                        string errorDetails = $"Ошибка от Google Sheets:\n" +
                                            $"Status: {result.Status}\n" +
                                            $"Message: {result.Message}\n";

                        if (result.Logs != null)
                            errorDetails += "Logs:\n" + string.Join("\n", result.Logs);

                        throw new Exception(errorDetails);
                    }

                    // Успешная обработка
                    string successMessage = $"Данные сохранены в лист 'Data'\n" +
                                          $"Действие: {result.Details.Action}\n" +
                                          $"Строка: {result.Details.Row}";

                    LogError(successMessage);
                    MessageBox.Show(successMessage);
                }
            }
            catch (Exception ex)
            {
                LogError("Ошибка при отправке в Google Sheets: " + ex.Message, ex);
                MessageBox.Show($"Ошибка при отправке в Google Sheets:\n{ex.Message}");
            }
        }

        // Классы для десериализации ответа
        public class GoogleSheetsResponse
        {
            [JsonProperty("status")]
            public string Status { get; set; }

            [JsonProperty("message")]
            public string Message { get; set; }

            [JsonProperty("error")]
            public string Error { get; set; }

            [JsonProperty("details")]
            public ResponseDetails Details { get; set; }

            [JsonProperty("logs")]
            public List<string> Logs { get; set; }

            [JsonProperty("timestamp")]
            public string Timestamp { get; set; }
        }

        public class ResponseDetails
        {
            [JsonProperty("action")]
            public string Action { get; set; }

            [JsonProperty("row")]
            public int? Row { get; set; }

            [JsonProperty("processingTime")]
            public double? ProcessingTime { get; set; }

            [JsonProperty("dataPreview")]
            public List<object> DataPreview { get; set; }

            [JsonProperty("updatedFields")]
            public List<UpdatedField> UpdatedFields { get; set; }
        }

        public class UpdatedField
        {
            [JsonProperty("column")]
            public int Column { get; set; }

            [JsonProperty("header")]
            public string Header { get; set; }

            [JsonProperty("oldValue")]
            public string OldValue { get; set; }

            [JsonProperty("newValue")]
            public string NewValue { get; set; }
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

            if (currentReportStart < lines.Length)
            {
                reports.Add(string.Join("\n", lines.Skip(currentReportStart)));
            }

            return reports;
        }

        private void ProcessSingleReport(string reportText, IXLWorksheet ws)
        {
            try
            {
                Dictionary<string, string> values;
                DateTime date;

                values = ParseText(reportText, out date);

                if (date == DateTime.MinValue)
                    throw new Exception("Поле \"Дата\" обязательно для заполнения.");

                if (!values.ContainsKey("пвз") || string.IsNullOrWhiteSpace(values["пвз"]))
                    throw new Exception("Поле \"ПВЗ\" обязательно для заполнения.");

                if (!values.ContainsKey("сотрудник") || string.IsNullOrWhiteSpace(values["сотрудник"]))
                    throw new Exception("Поле \"Сотрудник\" обязательно для заполнения.");

                if (!int.TryParse(values["пвз"], out int currentPvz))
                    throw new Exception("Поле 'ПВЗ' должно содержать число.");

                int perevozkaMain = GetInt(values, "перевозка основная");
                int perevozka2 = GetInt(values, "перевозка 2");
                int fresh = GetInt(values, "фреш");
                int totalPerevozka = perevozkaMain + perevozka2 + fresh;

                if (totalPerevozka == 0)
                    throw new Exception("Сумма перевозок должна быть больше 0.");

                int vydano = GetInt(values, "выдано");
                if (vydano == 0)
                    throw new Exception("Поле \"Выдано\" обязательно для заполнения.");

                var targetCells = ws.Column("A").CellsUsed()
                    .Where(c => c.GetFormattedString().Trim() == date.ToString("dd.MM.yyyy"))
                    .ToList();

                bool pvzExists = false;
                int targetRow = ws.LastRowUsed().RowNumber() + 1;
                int firstEmptyRowForDate = -1;

                foreach (var cell in targetCells)
                {
                    int rowNum = cell.Address.RowNumber;
                    var pvzCell = ws.Cell(rowNum, "B");
                    var employeeCell = ws.Cell(rowNum, "C");

                    if (pvzCell.TryGetValue<int>(out int existingPvz) && existingPvz == currentPvz)
                    {
                        targetRow = rowNum;
                        pvzExists = true;
                        break;
                    }

                    if (string.IsNullOrWhiteSpace(pvzCell.GetString()))
                    {
                        if (firstEmptyRowForDate == -1)
                            firstEmptyRowForDate = rowNum;
                    }
                }

                if (!pvzExists)
                {
                    targetRow = firstEmptyRowForDate != -1 ? firstEmptyRowForDate : ws.LastRowUsed().RowNumber() + 1;
                }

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
                catch (Exception styleEx)
                {
                    LogError("Ошибка при применении стилей к строке", styleEx);
                }
            }
            catch (Exception ex)
            {
                LogError($"Ошибка в ProcessSingleReport для отчета: {reportText}", ex);
                throw;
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
            date = DateTime.MinValue;
            var dict = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

            if (string.IsNullOrWhiteSpace(input))
            {
                LogError("Входные данные пусты");
                return dict;
            }

            try
            {
                var lines = input.Split(new[] { '\n', '\r' }, StringSplitOptions.RemoveEmptyEntries);

                foreach (var line in lines)
                {
                    var cleanLine = line.Trim();
                    if (cleanLine.StartsWith("Дата:", StringComparison.OrdinalIgnoreCase))
                    {
                        string rawDate = cleanLine.Split(new[] { ':' }, 2)[1].Trim();
                        rawDate = CleanText(rawDate).Replace('。', '.').Replace(',', '.');

                        // Пробуем разные форматы даты
                        string[] formats = { "dd.MM.yyyy", "dd.MM.yy", "d.M.yyyy", "d.M.yy" };
                        if (!DateTime.TryParseExact(rawDate, formats, CultureInfo.InvariantCulture,
                            DateTimeStyles.None, out date))
                        {
                            LogError($"Не удалось распознать дату: {rawDate}");
                            throw new Exception($"Дата '{rawDate}' должна быть в формате ДД.ММ.ГГГГ или ДД.ММ.ГГ");
                        }
                    }
                    else if (cleanLine.Contains(":"))
                    {
                        var parts = cleanLine.Split(new[] { ':' }, 2);
                        if (parts.Length == 2)
                        {
                            dict[parts[0].Trim().ToLower()] = parts[1].Trim();
                        }
                    }
                }

                if (date == DateTime.MinValue)
                {
                    throw new Exception("Дата не найдена или указана неверно. Убедитесь, что строка начинается с 'Дата:'");
                }

                return dict;
            }
            catch (Exception ex)
            {
                LogError($"Ошибка в ParseText для ввода: {input}", ex);
                throw;
            }
        }

        private int GetInt(Dictionary<string, string> dict, string key)
        {
            try
            {
                if (dict.TryGetValue(key.ToLower(), out string val))
                {
                    var match = Regex.Match(val, @"^(-?\d+)");
                    if (match.Success && int.TryParse(match.Value, out int num))
                        return num;
                }
                return 0;
            }
            catch (Exception ex)
            {
                LogError($"Ошибка в GetInt для ключа: {key}", ex);
                return 0;
            }
        }
    }
}