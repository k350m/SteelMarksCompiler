using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace SteelMarksCompiler
{
    public sealed class MainForm : Form
    {
        private readonly Label lblTitle;
        private readonly Label lblSubInfo;
        private readonly Button btnSelectFiles;
        private readonly Button btnCancel;
        private readonly Button btnLang;
        private readonly CheckBox chkOpenAfter;
        private readonly ProgressBar progressBar;
        private readonly Label lblStatus;

        private CancellationTokenSource? _cts;
        private bool _isRussian = false;

        public MainForm()
        {
            Size = new Size(540, 265);
            StartPosition = FormStartPosition.CenterScreen;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            BackColor = Color.White;

            lblTitle = new Label
            {
                Font = new Font("Segoe UI", 11f, FontStyle.Bold),
                ForeColor = Color.FromArgb(31, 78, 120),
                Location = new Point(20, 16),
                AutoSize = true
            };

            btnLang = new Button
            {
                Text = "RU / EN",
                Font = new Font("Segoe UI", 8.5f, FontStyle.Bold),
                Location = new Point(435, 14),
                Size = new Size(70, 26),
                Cursor = Cursors.Hand
            };
            btnLang.Click += (_, _) =>
            {
                _isRussian = !_isRussian;
                ApplyLanguage();
            };

            lblSubInfo = new Label
            {
                Font = new Font("Segoe UI", 8.5f),
                ForeColor = Color.FromArgb(90, 90, 90),
                Location = new Point(20, 44),
                Size = new Size(485, 18)
            };

            btnSelectFiles = new Button
            {
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                BackColor = Color.FromArgb(31, 78, 120),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Location = new Point(20, 72),
                Size = new Size(370, 38),
                Cursor = Cursors.Hand
            };
            btnSelectFiles.Click += BtnSelectFiles_Click;

            btnCancel = new Button
            {
                Font = new Font("Segoe UI", 9.5f),
                Location = new Point(400, 72),
                Size = new Size(105, 38),
                Enabled = false
            };
            btnCancel.Click += (_, _) => _cts?.Cancel();

            chkOpenAfter = new CheckBox
            {
                Font = new Font("Segoe UI", 9f),
                Location = new Point(20, 120),
                AutoSize = true,
                Checked = true
            };

            progressBar = new ProgressBar
            {
                Location = new Point(20, 150),
                Size = new Size(485, 22),
                Minimum = 0,
                Maximum = 100
            };

            lblStatus = new Label
            {
                Font = new Font("Segoe UI", 8.5f),
                ForeColor = Color.DimGray,
                Location = new Point(20, 182),
                Size = new Size(485, 28)
            };

            Controls.AddRange(new Control[] { lblTitle, btnLang, lblSubInfo, btnSelectFiles, btnCancel, chkOpenAfter, progressBar, lblStatus });
            ApplyLanguage();
        }

        private void ApplyLanguage()
        {
            if (_isRussian)
            {
                Text = "Объединение SteelStructureDATA (.XLSB) v3.1";
                lblTitle.Text = "Объединение листов SteelStructureDATA в .XLSB";
                lblSubInfo.Text = "Фильтр колонки AN (12 позиций + пустые) • Авто-разбивка по 900 000 строк";
                btnSelectFiles.Text = "Выбрать файлы (.xlsb / .xlsx) и объединить";
                btnCancel.Text = "Отмена";
                chkOpenAfter.Text = "Открыть готовый файл .xlsb после завершения";
                if (btnSelectFiles.Enabled) lblStatus.Text = "Готов к работе. Выберите исходные таблицы.";
            }
            else
            {
                Text = "SteelStructureDATA Merger (.XLSB) v3.1";
                lblTitle.Text = "Merge SteelStructureDATA Sheets to .XLSB";
                lblSubInfo.Text = "Column AN Filter (12 items + Blanks) • Auto-split every 900,000 rows per sheet";
                btnSelectFiles.Text = "Select Workbooks (.xlsb / .xlsx) & Merge";
                btnCancel.Text = "Cancel";
                chkOpenAfter.Text = "Open output .xlsb file after completion";
                if (btnSelectFiles.Enabled) lblStatus.Text = "Ready. Select source workbooks.";
            }
        }

        private async void BtnSelectFiles_Click(object? sender, EventArgs e)
        {
            using var ofd = new OpenFileDialog
            {
                Title = _isRussian ? "Выберите таблицы с листом SteelStructureDATA" : "Select workbooks containing SteelStructureDATA",
                Filter = "Excel Files (*.xlsb;*.xlsx;*.xlsm)|*.xlsb;*.xlsx;*.xlsm",
                Multiselect = true
            };

            if (ofd.ShowDialog() != DialogResult.OK) return;

            string folder = Path.GetDirectoryName(ofd.FileNames[0]) ?? Environment.GetFolderPath(Environment.SpecialFolder.Desktop);
            string outPath = Path.Combine(folder, $"Merged_SteelStructureDATA_{DateTime.Now:yyyy-MM-dd_HH-mm}.xlsb");

            btnSelectFiles.Enabled = false;
            btnCancel.Enabled = true;
            progressBar.Value = 0;
            _cts = new CancellationTokenSource();

            var progress = new Progress<(int pct, string msg)>(p =>
            {
                progressBar.Value = Math.Clamp(p.pct, 0, 100);
                lblStatus.Text = p.msg;
            });

            try
            {
                var sw = Stopwatch.StartNew();
                var res = await Task.Run(() => SteelProcessor.MergeAndFilterSheets(ofd.FileNames, outPath, _isRussian, progress, _cts.Token));
                sw.Stop();

                if (chkOpenAfter.Checked && File.Exists(res.FinalSavedPath))
                    Process.Start(new ProcessStartInfo(res.FinalSavedPath) { UseShellExecute = true });

                string summary = _isRussian
                    ? $"Объединение завершено за {sw.Elapsed.TotalSeconds:F2} сек.!\n\n" +
                      $"• Сохранено строк: {res.KeptRows:N0}\n" +
                      $"• Исключено по фильтру (колонка AN): {res.RemovedRows:N0}\n" +
                      $"• Создано листов (лимит 900 тыс.): {res.SheetsCreated}\n\n" +
                      $"Файл: {res.FinalSavedPath}"
                    : $"Merge completed in {sw.Elapsed.TotalSeconds:F2} sec.!\n\n" +
                      $"• Kept rows: {res.KeptRows:N0}\n" +
                      $"• Filtered out (Column AN): {res.RemovedRows:N0}\n" +
                      $"• Sheets created (900k limit): {res.SheetsCreated}\n\n" +
                      $"Saved to: {res.FinalSavedPath}";

                MessageBox.Show(summary, _isRussian ? "Готово" : "Completed", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (OperationCanceledException)
            {
                lblStatus.Text = _isRussian ? "Операция отменена." : "Operation cancelled.";
                progressBar.Value = 0;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, _isRussian ? "Ошибка" : "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                btnSelectFiles.Enabled = true;
                btnCancel.Enabled = false;
                _cts?.Dispose();
                _cts = null;
            }
        }
    }
}
