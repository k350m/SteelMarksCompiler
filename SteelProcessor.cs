using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using ClosedXML.Excel;
using ExcelDataReader;

namespace SteelMarksCompiler
{
    public sealed class MarkRecord
    {
        public int Count;
        public double WeightKg;
        public readonly Dictionary<string, int> NameFrequencies = new(StringComparer.OrdinalIgnoreCase);
        public string BadNameExample = "";
    }

    public sealed class ResultRow
    {
        public string Mark { get; set; } = "";
        public string Material { get; set; } = "";
        public int Count { get; set; }
        public double WeightKg { get; set; }
        public string Status { get; set; } = "";
    }

    public static class SteelProcessor
    {
        public static (int UniqueMarks, int FixedNames, int SkippedTouchUp, int Dupes) ProcessFiles(
            string[] filePaths, string outputExcelPath, IProgress<(int pct, string msg)> progress, CancellationToken ct)
        {
            Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);

            var fileResults = new ConcurrentBag<Dictionary<string, MarkRecord>>();
            var globalAccessIds = new ConcurrentDictionary<string, byte>(StringComparer.OrdinalIgnoreCase);
            int totalSkippedTouchUp = 0;
            int totalDupes = 0;
            int filesCompleted = 0;

            progress?.Report((5, $"Запуск параллельного чтения {filePaths.Length} файлов..."));

            Parallel.ForEach(filePaths, new ParallelOptions { CancellationToken = ct }, file =>
            {
                var localDict = new Dictionary<string, MarkRecord>(StringComparer.OrdinalIgnoreCase);
                int localTouchUp = 0;
                int localDupes = 0;

                using var stream = new FileStream(file, FileMode.Open, FileAccess.Read, FileShare.ReadWrite, 1048576, FileOptions.SequentialScan);
                using var reader = ExcelReaderFactory.CreateReader(stream);

                do
                {
                    if (!reader.Name.Contains("SteelStructureDATA", StringComparison.OrdinalIgnoreCase))
                        continue;

                    int rowIdx = 0;
                    while (reader.Read())
                    {
                        rowIdx++;
                        if (rowIdx < 5) continue;
                        if (reader.FieldCount < 33) continue;

                        if (rowIdx % 25000 == 0) ct.ThrowIfCancellationRequested();

                        string disc = GetStr(reader, 32); // AG
                        if (!disc.Contains("Steel Structures", StringComparison.OrdinalIgnoreCase) &&
                            !disc.Contains("металлоконструкции", StringComparison.OrdinalIgnoreCase))
                            continue;

                        // Фильтр подкраски Touch-up (AE = 0)
                        if (GetStr(reader, 30) == "0")
                        {
                            localTouchUp++;
                            continue;
                        }

                        // Контроль дублей по Access ID (AI)
                        if (reader.FieldCount > 34)
                        {
                            string accessId = GetStr(reader, 34);
                            if (accessId.Length > 0 && !globalAccessIds.TryAdd(accessId, 0))
                            {
                                localDupes++;
                                continue;
                            }
                        }

                        // COMPONENT TAG (L = 11)
                        string cleanMark = CleanComponentTag(GetStr(reader, 11));
                        if (cleanMark.Length == 0) continue;

                        string matName = CleanSpacesFast(GetStr(reader, 19)); // T
                        string unit1 = GetStr(reader, 23);                     // X
                        string unit2 = GetStr(reader, 25);                     // Z
                        double qty1 = GetDouble(reader, 22);                   // W
                        double qty2 = GetDouble(reader, 24);                   // Y

                        double weightKg = (IsSquareMeter(unit1) && IsKilogram(unit2) && qty2 > 0)
                            ? qty2
                            : (IsTon(unit1) ? qty1 * 1000.0 : qty1);

                        if (!localDict.TryGetValue(cleanMark, out var rec))
                        {
                            rec = new MarkRecord();
                            localDict[cleanMark] = rec;
                        }

                        rec.Count++;
                        rec.WeightKg += weightKg;

                        if (matName.Length > 0)
                        {
                            if (IsTechnicalCodeFast(matName, cleanMark))
                            {
                                if (rec.BadNameExample.Length == 0) rec.BadNameExample = matName;
                            }
                            else
                            {
                                rec.NameFrequencies.TryGetValue(matName, out int c);
                                rec.NameFrequencies[matName] = c + 1;
                            }
                        }
                    }
                    break;
                } while (reader.NextResult());

                fileResults.Add(localDict);
                Interlocked.Add(ref totalSkippedTouchUp, localTouchUp);
                Interlocked.Add(ref totalDupes, localDupes);

                int done = Interlocked.Increment(ref filesCompleted);
                int pct = 5 + (done * 70 / filePaths.Length);
                progress?.Report((pct, $"Обработано файлов: {done} из {filePaths.Length}"));
            });

            ct.ThrowIfCancellationRequested();
            progress?.Report((80, "Объединение данных и сверка наименований..."));

            var masterDict = new Dictionary<string, MarkRecord>(StringComparer.OrdinalIgnoreCase);
            foreach (var part in fileResults)
            {
                foreach (var kvp in part)
                {
                    if (!masterDict.TryGetValue(kvp.Key, out var target))
                    {
                        masterDict[kvp.Key] = kvp.Value;
                    }
                    else
                    {
                        target.Count += kvp.Value.Count;
                        target.WeightKg += kvp.Value.WeightKg;
                        if (target.BadNameExample.Length == 0) target.BadNameExample = kvp.Value.BadNameExample;
                        foreach (var nf in kvp.Value.NameFrequencies)
                        {
                            target.NameFrequencies.TryGetValue(nf.Key, out int cur);
                            target.NameFrequencies[nf.Key] = cur + nf.Value;
                        }
                    }
                }
            }

            progress?.Report((90, "Пакетная выгрузка в Excel..."));
            int fixedCount = ExportFastToExcel(masterDict, outputExcelPath, filePaths.Length, totalSkippedTouchUp, totalDupes);
            progress?.Report((100, "Готово!"));

            return (masterDict.Count, fixedCount, totalSkippedTouchUp, totalDupes);
        }
        private static int ExportFastToExcel(
            Dictionary<string, MarkRecord> marksDict, string outputPath, int filesCount, int skippedTouchUp, int dupes)
        {
            int fixedCount = 0;
            var rows = new List<ResultRow>(marksDict.Count);

            foreach (var kvp in marksDict.OrderBy(x => x.Key, StringComparer.OrdinalIgnoreCase))
            {
                string mark = kvp.Key;
                var rec = kvp.Value;
                string bestMat = "";
                string status = "ОК";

                if (rec.NameFrequencies.Count > 0)
                {
                    bestMat = rec.NameFrequencies.OrderByDescending(x => x.Value).First().Key;
                    if (rec.NameFrequencies.Count > 1)
                    {
                        var others = string.Join("; ", rec.NameFrequencies.Keys.Where(k => !k.Equals(bestMat, StringComparison.OrdinalIgnoreCase)));
                        status = $"Сверено (отброшено: {others})";
                        fixedCount++;
                    }
                    else if (rec.BadNameExample.Length > 0)
                    {
                        status = $"Сверено (очищен шифр: {rec.BadNameExample})";
                        fixedCount++;
                    }
                }
                else if (rec.BadNameExample.Length > 0)
                {
                    bestMat = rec.BadNameExample;
                    status = "Требует проверки (в БД шифр)";
                    fixedCount++;
                }
                else
                {
                    bestMat = "Не заполнено в БД";
                    status = "Пустое наименование";
                    fixedCount++;
                }

                rows.Add(new ResultRow
                {
                    Mark = mark,
                    Material = bestMat,
                    Count = rec.Count,
                    WeightKg = rec.WeightKg,
                    Status = status
                });
            }

            using var wb = new XLWorkbook();
            var ws = wb.Worksheets.Add("Свод_Марок_МК");
            ws.Style.Font.FontName = "Segoe UI";
            ws.Style.Font.FontSize = 10;

            ws.Range("A1:E1").Merge().Value = "СВОДНАЯ ВЕДОМОСТЬ УНИКАЛЬНЫХ МАРОК МК (ПО COMPONENT TAG СО СВЕРКОЙ)";
            var banner = ws.Range("A1:E1");
            banner.Style.Font.FontSize = 13;
            banner.Style.Font.Bold = true;
            banner.Style.Font.FontColor = XLColor.White;
            banner.Style.Fill.BackgroundColor = XLColor.FromArgb(31, 78, 120);
            banner.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
            ws.Row(1).Height = 32;

            ws.Range("A2:E2").Merge().Value = $"Файлов БД: {filesCount} | Уникальных марок: {marksDict.Count:N0} | Сверено названий: {fixedCount:N0} | Без Touch-up: {skippedTouchUp:N0} | Дублей: {dupes:N0}";
            ws.Range("A2:E2").Style.Font.Italic = true;
            ws.Range("A2:E2").Style.Fill.BackgroundColor = XLColor.FromArgb(242, 244, 248);
            ws.Row(2).Height = 20;

            string[] headers = { "Уникальная марка", "Наименование конструкции", "Количество общее, шт", "Общий вес конструкций, кг", "Статус сверки наименования" };
            for (int c = 0; c < headers.Length; c++)
                ws.Cell(4, c + 1).Value = headers[c];
            ws.Row(4).Height = 28;

            if (rows.Count > 0)
            {
                ws.Cell(5, 1).InsertData(rows);

                int lastRow = 4 + rows.Count;
                ws.Range(5, 1, lastRow, 1).Style.NumberFormat.Format = "@";

                var table = ws.Range(4, 1, lastRow, 5).CreateTable("Tbl_VerifiedMarks");
                table.Theme = XLTableTheme.TableStyleMedium2;
                table.ShowTotalsRow = true;
                table.Field(0).TotalsRowFunction = XLTotalsRowFunction.Count;
                table.Field(2).TotalsRowFunction = XLTotalsRowFunction.Sum;
                table.Field(3).TotalsRowFunction = XLTotalsRowFunction.Sum;

                ws.Column(3).Style.NumberFormat.Format = "#,##0";
                ws.Column(4).Style.NumberFormat.Format = "#,##0.00";
            }

            ws.SheetView.FreezeRows(4);
            ws.Columns(1, 5).AdjustToContents(12, 60);

            wb.SaveAs(outputPath);
            return fixedCount;
        }

        private static string CleanComponentTag(string raw)
        {
            if (raw.Length == 0) return "";
            ReadOnlySpan<char> span = raw.AsSpan().Trim();
            int slashIdx = span.LastIndexOf('/');
            if (slashIdx > 0 && span.Length - slashIdx <= 5)
            {
                bool allDigits = true;
                for (int i = slashIdx + 1; i < span.Length; i++)
                {
                    if (!char.IsDigit(span[i])) { allDigits = false; break; }
                }
                if (allDigits) span = span[..slashIdx].Trim();
            }

            Span<char> buf = span.Length <= 256 ? stackalloc char[span.Length] : new char[span.Length];
            for (int i = 0; i < span.Length; i++)
            {
                char ch = char.ToUpperInvariant(span[i]);
                buf[i] = ch switch
                {
                    'А' => 'A', 'В' => 'B', 'Е' => 'E', 'К' => 'K', 'М' => 'M',
                    'Н' => 'H', 'О' => 'O', 'Р' => 'P', 'С' => 'C', 'Т' => 'T', 'Х' => 'X',
                    _ => ch
                };
            }
            return new string(buf);
        }

        private static string CleanSpacesFast(string txt)
        {
            if (txt.Length == 0) return "";
            txt = txt.Trim();
            while (txt.Contains("  ")) txt = txt.Replace("  ", " ");
            return txt;
        }

        private static bool IsTechnicalCodeFast(string mat, string mark)
        {
            if (mat.Length >= 3 && (mat[0] == 'G' || mat[0] == 'g') && char.IsDigit(mat[1]) && mat[2] == '-') return true;
            if (mat.StartsWith("R-", StringComparison.OrdinalIgnoreCase) || mat.StartsWith("GLE-", StringComparison.OrdinalIgnoreCase)) return true;
            return mat.Contains(mark, StringComparison.OrdinalIgnoreCase);
        }

        private static bool IsSquareMeter(string u) => u.Equals("m2", StringComparison.OrdinalIgnoreCase) || u.Equals("м2", StringComparison.OrdinalIgnoreCase);
        private static bool IsKilogram(string u) => u.Equals("kg", StringComparison.OrdinalIgnoreCase) || u.Equals("кг", StringComparison.OrdinalIgnoreCase);
        private static bool IsTon(string u) => u.Equals("t", StringComparison.OrdinalIgnoreCase) || u.Equals("т", StringComparison.OrdinalIgnoreCase) || u.Equals("ton", StringComparison.OrdinalIgnoreCase);

        private static string GetStr(IExcelDataReader r, int idx) => r.GetValue(idx)?.ToString()?.Trim() ?? "";

        private static double GetDouble(IExcelDataReader r, int idx)
        {
            var val = r.GetValue(idx);
            if (val is null) return 0;
            if (val is double d) return d;
            string s = val.ToString()!.Replace(',', '.');
            double.TryParse(s, NumberStyles.Any, CultureInfo.InvariantCulture, out double res);
            return res;
        }
    }
}
