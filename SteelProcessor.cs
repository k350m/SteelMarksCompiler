using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using ClosedXML.Excel;
using ExcelDataReader;

namespace SteelMarksCompiler
{
    public static class SteelProcessor
    {
        private const int MAX_ROWS_PER_SHEET = 900_000;

        // Точный список 5 исключаемых позиций из колонки V (индекс 21)
        private static readonly HashSet<string> ExcludedColumnV = new(StringComparer.OrdinalIgnoreCase)
        {
            "Painting of bolt connection",
            "Touch up of primary steel structures for pipe racks",
            "Touch up of primary steel structures for steel buildings and shelters",
            "Touch up of secondary steel structures",
            "Touch up primary metal structures for equipment"
        };

        public static (long KeptRows, long RemovedRows, int SheetsCreated, string FinalSavedPath) MergeAndFilterSheets(
            string[] filePaths, string targetXlsbPath, bool isRussian, IProgress<(int pct, string msg)> progress, CancellationToken ct)
        {
            Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);

            long totalKept = 0;
            long totalRemoved = 0;
            int sheetIndex = 1;
            int rowsInCurrentSheet = 0;
            int maxColsDetected = 0;

            var headerRows = new List<object?[]>();
            var rowBuffer = new List<object?[]>(10_000);

            using var wbOut = new XLWorkbook();
            var wsCurrent = wbOut.Worksheets.Add($"SteelStructureDATA_{sheetIndex}");

            for (int f = 0; f < filePaths.Length; f++)
            {
                ct.ThrowIfCancellationRequested();
                string file = filePaths[f];
                string fileName = Path.GetFileName(file);
                int basePct = (f * 75) / filePaths.Length;

                progress?.Report((basePct, isRussian
                    ? $"Чтение файла {f + 1}/{filePaths.Length}: {fileName}"
                    : $"Reading file {f + 1}/{filePaths.Length}: {fileName}"));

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
                        int fieldCount = reader.FieldCount;
                        if (fieldCount > maxColsDetected) maxColsDetected = fieldCount;

                        // Захватываем оригинальную шапку (строки 1-4) из первого файла
                        if (rowIdx <= 4)
                        {
                            if (f == 0)
                            {
                                var hdr = new object?[fieldCount];
                                for (int c = 0; c < fieldCount; c++) hdr[c] = reader.GetValue(c);
                                headerRows.Add(hdr);

                                if (rowIdx == 4)
                                    WriteHeaderToSheet(wsCurrent, headerRows);
                            }
                            continue;
                        }

                        if (rowIdx % 25_000 == 0)
                        {
                            ct.ThrowIfCancellationRequested();
                            progress?.Report((basePct, isRussian
                                ? $"Файл {f + 1}/{filePaths.Length} ({fileName}) | Сохранено строк: {totalKept:N0} | Лист #{sheetIndex}"
                                : $"File {f + 1}/{filePaths.Length} ({fileName}) | Kept rows: {totalKept:N0} | Sheet #{sheetIndex}"));
                        }

                        // Проверяем колонку V (0-based индекс = 21)
                        string colV = fieldCount > 21 ? (reader.GetValue(21)?.ToString()?.Trim() ?? "") : "";
                        if (colV.Length > 0 && ExcludedColumnV.Contains(colV))
                        {
                            totalRemoved++;
                            continue;
                        }

                        // Копируем всю строку целиком без изменений
                        var rowData = new object?[fieldCount];
                        for (int c = 0; c < fieldCount; c++)
                            rowData[c] = reader.GetValue(c);

                        rowBuffer.Add(rowData);
                        totalKept++;
                        rowsInCurrentSheet++;

                        if (rowBuffer.Count >= 10_000)
                        {
                            FlushBufferToSheet(wsCurrent, rowBuffer, rowsInCurrentSheet - rowBuffer.Count);
                            rowBuffer.Clear();
                        }

                        // Достигнут лимит 900,000 строк -> создаем новый лист
                        if (rowsInCurrentSheet >= MAX_ROWS_PER_SHEET)
                        {
                            if (rowBuffer.Count > 0)
                            {
                                FlushBufferToSheet(wsCurrent, rowBuffer, rowsInCurrentSheet - rowBuffer.Count);
                                rowBuffer.Clear();
                            }

                            FormatSheetHeaderAndFreeze(wsCurrent, maxColsDetected);
                            sheetIndex++;
                            rowsInCurrentSheet = 0;
                            wsCurrent = wbOut.Worksheets.Add($"SteelStructureDATA_{sheetIndex}");
                            WriteHeaderToSheet(wsCurrent, headerRows);
                        }
                    }
                    break;
                } while (reader.NextResult());
            }

            if (rowBuffer.Count > 0)
            {
                FlushBufferToSheet(wsCurrent, rowBuffer, rowsInCurrentSheet - rowBuffer.Count);
                rowBuffer.Clear();
            }
            FormatSheetHeaderAndFreeze(wsCurrent, maxColsDetected);

            string tempXlsx = Path.Combine(Path.GetTempPath(), $"merge_tmp_{Guid.NewGuid():N}.xlsx");
            progress?.Report((80, isRussian ? "Сохранение промежуточного файла..." : "Writing intermediate workbook..."));
            wbOut.SaveAs(tempXlsx);

            progress?.Report((90, isRussian ? "Конвертация в бинарный формат .xlsb..." : "Converting to binary .xlsb format..."));
            string finalPath = ConvertXlsxToXlsb(tempXlsx, targetXlsbPath);

            try { if (File.Exists(tempXlsx)) File.Delete(tempXlsx); } catch { }

            progress?.Report((100, isRussian ? "Готово!" : "Completed!"));
            return (totalKept, totalRemoved, sheetIndex, finalPath);
        }
        private static void WriteHeaderToSheet(IXLWorksheet ws, List<object?[]> headerRows)
        {
            for (int r = 0; r < headerRows.Count; r++)
            {
                var row = headerRows[r];
                for (int c = 0; c < row.Length; c++)
                {
                    if (row[c] != null)
                        ws.Cell(r + 1, c + 1).Value = XLCellValue.FromObject(row[c]);
                }
            }
        }

        private static void FlushBufferToSheet(IXLWorksheet ws, List<object?[]> buffer, int startOffset)
        {
            int startExcelRow = 5 + startOffset;
            for (int r = 0; r < buffer.Count; r++)
            {
                var row = buffer[r];
                int targetRow = startExcelRow + r;
                for (int c = 0; c < row.Length; c++)
                {
                    if (row[c] != null)
                        ws.Cell(targetRow, c + 1).Value = XLCellValue.FromObject(row[c]);
                }
            }
        }

        private static void FormatSheetHeaderAndFreeze(IXLWorksheet ws, int colCount)
        {
            if (colCount < 1) colCount = 35;
            var hdrRange = ws.Range(1, 1, 4, colCount);
            hdrRange.Style.Font.FontName = "Segoe UI";
            hdrRange.Style.Font.FontSize = 9;
            hdrRange.Style.Font.Bold = true;
            hdrRange.Style.Fill.BackgroundColor = XLColor.FromArgb(31, 78, 120);
            hdrRange.Style.Font.FontColor = XLColor.White;
            hdrRange.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            hdrRange.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
            hdrRange.Style.Alignment.WrapText = true;
            ws.Row(4).Height = 28;
            ws.SheetView.FreezeRows(4);
        }

        private static string ConvertXlsxToXlsb(string sourceXlsx, string targetXlsb)
        {
            Type? excelType = Type.GetTypeFromProgID("Excel.Application");
            if (excelType == null)
            {
                string fallbackXlsx = Path.ChangeExtension(targetXlsb, ".xlsx");
                File.Copy(sourceXlsx, fallbackXlsx, true);
                return fallbackXlsx;
            }

            dynamic? excelApp = null;
            dynamic? workbooks = null;
            dynamic? wb = null;

            try
            {
                excelApp = Activator.CreateInstance(excelType);
                excelApp!.Visible = false;
                excelApp.DisplayAlerts = false;
                excelApp.ScreenUpdating = false;

                workbooks = excelApp.Workbooks;
                wb = workbooks.Open(sourceXlsx);

                // 50 = xlExcel12 (.xlsb бинарный формат)
                wb.SaveAs(targetXlsb, 50);
                wb.Close(false);
                excelApp.Quit();
                return targetXlsb;
            }
            catch
            {
                string fallbackXlsx = Path.ChangeExtension(targetXlsb, ".xlsx");
                File.Copy(sourceXlsx, fallbackXlsx, true);
                return fallbackXlsx;
            }
            finally
            {
                if (wb != null) Marshal.FinalReleaseComObject(wb);
                if (workbooks != null) Marshal.FinalReleaseComObject(workbooks);
                if (excelApp != null) Marshal.FinalReleaseComObject(excelApp);
            }
        }
    }
}
