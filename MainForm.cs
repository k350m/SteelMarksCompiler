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
        private readonly Button btnSelectFiles;
        private readonly Button btnCancel;
        private readonly CheckBox chkOpenAfter;
        private readonly ProgressBar progressBar;
        private readonly Label lblStatus;

        private CancellationTokenSource? _cts;

        public MainForm()
        {
            Text = "Компилятор марок МК v2.0 (SteelStructureDATA)";
            Size = new Size(500, 245);
            StartPosition = FormStartPosition.CenterScreen;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            BackColor = Color.White;

            var lblTitle = new Label
            {
                Text = "Сводка уникальных марок МК (по COMPONENT TAG со сверкой)",
                Font = new Font("Segoe UI", 10.5f, FontStyle.Bold),
                ForeColor = Color.FromArgb(31, 78, 120),
                Location = new Point(20, 16),
                AutoSize = true
            };

            btnSelectFiles = new Button
            {
                Text = "Выбрать файлы БД (.xlsb / .xlsx) и запустить",
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                BackColor = Color.FromArgb(31, 78, 120),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Location = new Point(20, 50),
                Size = new Size(325, 38),
                Cursor = Cursors.Hand
            };
            btnSelectFiles.Click += BtnSelectFiles_Click;

            btnCancel = new Button
            {
                Text = "Отмена",
                Font = new Font("Segoe UI", 9.5f),
                Location = new Point(355, 50),
                Size = new Size(105, 38),
                Enabled = false
            };
            btnCancel.Click += (_, _) => _cts?.Cancel();

            chkOpenAfter = new CheckBox
            {
                Text = "Открыть готовый Excel сразу после завершения",
                Font = new Font("Segoe UI", 9f),
                Location = new Point(20, 96),
                AutoSize = true,
                Checked = true
            };

            progressBar = new ProgressBar
            {
                Location = new Point(20, 126),
                Size = new Size(440, 22),
                Minimum = 0,
                Maximum = 100
            };

            lblStatus = new Label
            {
                Text = "Готов к работе.",
                Font = new Font("Segoe UI", 8.5f),
                ForeColor = Color.DimGray,
                Location = new Point(20, 158),
                Size = new Size(440, 25)
            };

            Controls.AddRange(new Control[] { lblTitle, btnSelectFiles, btnCancel, chkOpenAfter, progressBar, lblStatus });
        }

        private async void BtnSelectFiles_Click(object? sender, EventArgs e)
        {
            using var ofd = new OpenFileDialog
            {
                Title = "Выберите файлы БД (лист SteelStructureDATA)",
                Filter = "Файлы Excel (*.xlsb;*.xlsx;*.xlsm)|*.xlsb;*.xlsx;*.xlsm",
                Multiselect = true
            };

            if (ofd.ShowDialog() != DialogResult.OK) return;

            string folder = Path.GetDirectoryName(ofd.FileNames[0]) ?? Environment.GetFolderPath(Environment.SpecialFolder.Desktop);
            string outPath = Path.Combine(folder, $"Сводка_МК_Сверка_{DateTime.Now:yyyy-MM-dd_HH-mm}.xlsx");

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
                var res = await Task.Run(() => SteelProcessor.ProcessFiles(ofd.FileNames, outPath, progress, _cts.Token));
                sw.Stop();

                if (chkOpenAfter.Checked && File.Exists(outPath))
                    Process.Start(new ProcessStartInfo(outPath) { UseShellExecute = true });

                MessageBox.Show(
                    $"Готово за {sw.Elapsed.TotalSeconds:F2} сек.!\n\n" +
                    $"• Уникальных марок: {res.UniqueMarks:N0}\n" +
                    $"• Сверено названий: {res.FixedNames:N0}\n" +
                    $"• Без Touch-up: {res.SkippedTouchUp:N0}\n" +
                    $"• Дублей отсеяно: {res.Dupes:N0}",
                    "Завершено", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (OperationCanceledException)
            {
                lblStatus.Text = "Операция отменена пользователем.";
                progressBar.Value = 0;
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка:\n{ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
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
