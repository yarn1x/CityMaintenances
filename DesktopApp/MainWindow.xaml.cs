using CityMaintenances.Config;
using System;
using System.Configuration;
using System.Data;
using System.Data.SqlClient;
using System.Data.SqlTypes;
using System.Windows;
using System.Windows.Controls;
using WordApp = Microsoft.Office.Interop.Word.Application;
using WordDoc = Microsoft.Office.Interop.Word.Document;
using ExcelApp = Microsoft.Office.Interop.Excel.Application;
using ExcelWorkbook = Microsoft.Office.Interop.Excel.Workbook;
using ExcelWorksheet = Microsoft.Office.Interop.Excel.Worksheet;
using Microsoft.Win32;
using System.Runtime.InteropServices;
using System.Windows.Documents;
using System.Windows.Media;

namespace CityMaintenances.DesktopApp
{
    public partial class MainWindow : Window
    {
        private string connString = SQLConnection.ConnectionString;
        private int currentUserId;
        private string currentUserName;
        private int currentRoleId;

        public MainWindow(int userId, string fullName, int roleId)
        {
            InitializeComponent();
            currentUserId = userId;
            currentUserName = fullName;
            currentRoleId = roleId;

            TxtUserInfo.Text = $"Пользователь: {currentUserName} ({(roleId == 2 ? "Сотрудник" : "Житель")})";

            LoadStatuses();
            LoadRequests();
        }

        private void LoadStatuses()
        {
            using (SqlConnection conn = new SqlConnection(connString))
            {
                SqlDataAdapter da = new SqlDataAdapter("SELECT StatusID, StatusName FROM Statuses", conn);
                DataTable dt = new DataTable();
                da.Fill(dt);

                DataRow dr = dt.NewRow();
                dr["StatusID"] = 0;
                dr["StatusName"] = "Все статусы";
                dt.Rows.InsertAt(dr, 0);

                CmbStatusFilter.ItemsSource = dt.DefaultView;
                CmbStatusFilter.DisplayMemberPath = "StatusName";
                CmbStatusFilter.SelectedValuePath = "StatusID";
                CmbStatusFilter.SelectedIndex = 0;
            }
        }

        public void LoadRequests()
        {
            using (SqlConnection conn = new SqlConnection(connString))
            {
                string query = @"SELECT r.RequestID, r.Title, r.Address, r.CreatedDate,
                                        CONCAT(u.LastName, ' ', u.FirstName, ' ', NULLIF(u.MiddleName, '')) AS FullName,
                                        s.StatusName 
                                 FROM Requests r
                                 JOIN Users u ON r.UserID = u.UserID
                                 JOIN Statuses s ON r.StatusID = s.StatusID
                                 WHERE 1=1";

                SqlCommand cmd = new SqlCommand();
                cmd.Connection = conn;

                if (CmbStatusFilter.SelectedValue != null && Convert.ToInt32(CmbStatusFilter.SelectedValue) > 0)
                {
                    query += " AND r.StatusID = @StatusID";
                    cmd.Parameters.AddWithValue("@StatusID", CmbStatusFilter.SelectedValue);
                }

                query += " ORDER BY r.CreatedDate DESC";
                cmd.CommandText = query;

                SqlDataAdapter da = new SqlDataAdapter(cmd);
                DataTable dt = new DataTable();
                da.Fill(dt);
                DgRequests.ItemsSource = dt.DefaultView;
            }
        }
        private void CmbStatusFilter_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            LoadRequests();
        }

        private void BtnRefresh_Click(object sender, RoutedEventArgs e)
        {
            LoadRequests();
        }

        private void BtnDetails_Click(object sender, RoutedEventArgs e)
        {
            Button btn = sender as Button;
            if (btn != null && btn.Tag != null)
            {
                int requestId = Convert.ToInt32(btn.Tag);
                RequestDetailWindow detailWin = new RequestDetailWindow(requestId, currentRoleId, this);
                detailWin.ShowDialog();
            }
        }

        private void BtnExportExcel_Click(object sender, RoutedEventArgs e)
        {
            DataView view = DgRequests.ItemsSource as DataView;
            if (view == null || view.Count == 0)
            {
                MessageBox.Show("Список заявок пуст — нечего экспортировать.",
                                "Предупреждение", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            SaveFileDialog sfd = new SaveFileDialog
            {
                Filter = "Excel файл (*.xlsx)|*.xlsx",
                FileName = $"Заявки_{DateTime.Now:yyyy-MM-dd_HH-mm}.xlsx"
            };
            if (sfd.ShowDialog() != true) return;

            ExcelApp excel = null;
            ExcelWorkbook workbook = null;
            ExcelWorksheet sheet = null;

            try
            {
                excel = new ExcelApp();
                excel.Visible = false;
                excel.DisplayAlerts = false;

                workbook = excel.Workbooks.Add();
                sheet = (ExcelWorksheet)workbook.Sheets[1];
                sheet.Name = "Заявки";

                string[] headers = { "№", "Тема", "Адрес", "Заявитель", "Дата", "Статус" };
                for (int i = 0; i < headers.Length; i++)
                {
                    sheet.Cells[1, i + 1] = headers[i];
                }

                var headerRange = sheet.Range[sheet.Cells[1, 1], sheet.Cells[1, headers.Length]];

                int row = 2;
                foreach (DataRowView drv in view)
                {
                    DataRow r = drv.Row;
                    sheet.Cells[row, 1] = Convert.ToInt32(r["RequestID"]);
                    sheet.Cells[row, 2] = r["Title"].ToString();
                    sheet.Cells[row, 3] = r["Address"].ToString();
                    sheet.Cells[row, 4] = r["FullName"].ToString();
                    sheet.Cells[row, 5] = Convert.ToDateTime(r["CreatedDate"]).ToString("dd.MM.yyyy HH:mm");
                    sheet.Cells[row, 6] = r["StatusName"].ToString();
                    row++;
                }

                var usedRange = sheet.Range[sheet.Cells[1, 1], sheet.Cells[row - 1, headers.Length]];
                sheet.Columns.AutoFit();

                workbook.SaveAs(sfd.FileName, Microsoft.Office.Interop.Excel.XlFileFormat.xlOpenXMLWorkbook);
                workbook.Close(false);
                excel.Quit();

                MessageBox.Show("Экспорт в Excel выполнен успешно!", "Успех");
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ошибка экспорта в Excel: " + ex.Message, "Ошибка");
            }
            finally
            {
                if (sheet != null) Marshal.ReleaseComObject(sheet);
                if (workbook != null) Marshal.ReleaseComObject(workbook);
                if (excel != null) Marshal.ReleaseComObject(excel);

                sheet = null;
                workbook = null;
                excel = null;

                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
        }

        private void BtnExportWord_Click(object sender, RoutedEventArgs e)
        {
            Button btn = sender as Button;
            if (btn == null || btn.Tag == null) return;

            int requestId = Convert.ToInt32(btn.Tag);

            string title = "", description = "", address = "", fullName = "", statusName = "";
            DateTime createdDate = DateTime.Now;

            using (SqlConnection conn = new SqlConnection(connString))
            {
                conn.Open();
                string query = @"SELECT r.Title, r.Description, r.Address, r.CreatedDate,
                                        u.LastName + ' ' + u.FirstName + ISNULL(' ' + u.MiddleName, '') AS FullName,
                                        s.StatusName
                                FROM Requests r
                                JOIN Users u ON r.UserID = u.UserID
                                JOIN Statuses s ON r.StatusID = s.StatusID
                                WHERE r.RequestID = @ID";
                SqlCommand cmd = new SqlCommand(query, conn);
                cmd.Parameters.AddWithValue("@ID", requestId);

                using (SqlDataReader reader = cmd.ExecuteReader())
                {
                    if (!reader.Read())
                    {
                        MessageBox.Show("Заявка не найдена.", "Ошибка", MessageBoxButton.OK, MessageBoxImage.Error);
                        return;
                    }
                    title = reader["Title"].ToString();
                    description = reader["Description"].ToString();
                    address = reader["Address"].ToString();
                    fullName = reader["FullName"].ToString();
                    createdDate = Convert.ToDateTime(reader["CreatedDate"]);
                    statusName = reader["StatusName"].ToString();
                }
            }

            SaveFileDialog sfd = new SaveFileDialog
            {
                Filter = "Word файл (*.docx)|*.docx",
                FileName = $"Заявка_{requestId}_{DateTime.Now:yyyy-MM-dd}.docx"
            };
            if (sfd.ShowDialog() != true) return;

            WordApp word = null;
            WordDoc doc = null;

            try
            {
                word = new WordApp();
                word.Visible = false;
                word.DisplayAlerts = 0;

                doc = word.Documents.Add();
                object missing = System.Reflection.Missing.Value;

                Microsoft.Office.Interop.Word.Paragraph pTitle = doc.Content.Paragraphs.Add(ref missing);
                pTitle.Range.Text = $"Заявка № {requestId}\n";
                pTitle.Range.Font.Size = 16;
                pTitle.Range.Font.Bold = 1;
                pTitle.Range.ParagraphFormat.Alignment =
                    Microsoft.Office.Interop.Word.WdParagraphAlignment.wdAlignParagraphCenter;

                doc.Content.InsertParagraphAfter();

                AddWordParagraph(doc, $"Тема: {title}", true, 12);
                AddWordParagraph(doc, $"Заявитель: {fullName}", false, 11);
                AddWordParagraph(doc, $"Адрес: {address}", false, 11);
                AddWordParagraph(doc, $"Дата подачи: {createdDate:dd.MM.yyyy HH:mm}", false, 11);
                AddWordParagraph(doc, $"Статус: {statusName}\n", false, 11);
                AddWordParagraph(doc, "Описание проблемы:", true, 12);
                AddWordParagraph(doc, description, false, 11);

                doc.SaveAs2(sfd.FileName, Microsoft.Office.Interop.Word.WdSaveFormat.wdFormatXMLDocument);
                doc.Close(false);
                word.Quit();

                MessageBox.Show("Экспорт в Word выполнен успешно!", "Успех");
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ошибка экспорта в Word: " + ex.Message, "Ошибка");
            }
            finally
            {
                if (doc != null) Marshal.ReleaseComObject(doc);
                if (word != null) Marshal.ReleaseComObject(word);

                doc = null;
                word = null;

                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
        }

        private void AddWordParagraph(WordDoc doc, string text, bool bold, int size)
        {
            object missing = System.Reflection.Missing.Value;

            var p = doc.Content.Paragraphs.Add(ref missing);
            p.Range.Text = text + "\n";
            p.Range.Font.Size = size;
            p.Range.Font.Bold = bold ? 1 : 0;
        }

        private void BtnPrintRequest_Click(object sender, RoutedEventArgs e)
        {
            Button btn = sender as Button;
            if (btn == null || btn.Tag == null) return;

            int requestId = Convert.ToInt32(btn.Tag);

            // Загружаем полные данные заявки (в DataGrid нет Description)
            string title = "", description = "", address = "", fullName = "", statusName = "";
            DateTime createdDate = DateTime.Now;

            using (SqlConnection conn = new SqlConnection(connString))
            {
                conn.Open();
                string query = @"SELECT r.Title, r.Description, r.Address, r.CreatedDate,
                                       u.LastName + ' ' + u.FirstName + ISNULL(' ' + u.MiddleName, '') AS FullName,
                                       s.StatusName
                                FROM Requests r
                                JOIN Users u ON r.UserID = u.UserID
                                JOIN Statuses s ON r.StatusID = s.StatusID
                                WHERE r.RequestID = @ID";
                SqlCommand cmd = new SqlCommand(query, conn);
                cmd.Parameters.AddWithValue("@ID", requestId);

                using (SqlDataReader reader = cmd.ExecuteReader())
                {
                    if (!reader.Read())
                    {
                        MessageBox.Show("Заявка не найдена.", "Ошибка", MessageBoxButton.OK, MessageBoxImage.Error);
                        return;
                    }
                    title = reader["Title"].ToString();
                    description = reader["Description"].ToString();
                    address = reader["Address"].ToString();
                    fullName = reader["FullName"].ToString();
                    createdDate = Convert.ToDateTime(reader["CreatedDate"]);
                    statusName = reader["StatusName"].ToString();
                }
            }

            // Формируем FlowDocument — содержимое для печати
            FlowDocument doc = BuildRequestFlowDocument(requestId, title, description, address, fullName, createdDate, statusName);

            // Стандартный диалог печати
            PrintDialog printDialog = new PrintDialog();
            if (printDialog.ShowDialog() != true) return;

            try
            {
                // Подгоняем документ под ширину страницы
                doc.PageWidth = printDialog.PrintableAreaWidth;
                doc.PageHeight = printDialog.PrintableAreaHeight;
                doc.ColumnWidth = printDialog.PrintableAreaWidth;

                IDocumentPaginatorSource idpSource = doc;
                printDialog.PrintDocument(idpSource.DocumentPaginator, $"Заявка № {requestId}");

                MessageBox.Show("Документ отправлен на печать.", "Успех",
                                MessageBoxButton.OK, MessageBoxImage.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ошибка печати: " + ex.Message, "Ошибка",
                                MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
        private FlowDocument BuildRequestFlowDocument(int requestId, string title, string description, string address, string fullName, DateTime createdDate, string statusName)
        {
            FlowDocument doc = new FlowDocument
            {
                FontFamily = new FontFamily("Times New Roman"),
                FontSize = 13,
                PagePadding = new Thickness(40),
                ColumnGap = 0
            };

            // Заголовок по центру
            Paragraph header = new Paragraph(new Run($"Заявка № {requestId}"))
            {
                FontSize = 18,
                FontWeight = FontWeights.Bold,
                TextAlignment = TextAlignment.Center,
                Margin = new Thickness(0, 0, 0, 20)
            };
            doc.Blocks.Add(header);

            // Поля заявки
            doc.Blocks.Add(MakeFieldParagraph("Тема: ", title, bold: true));
            doc.Blocks.Add(MakeFieldParagraph("Заявитель: ", fullName));
            doc.Blocks.Add(MakeFieldParagraph("Адрес: ", address));
            doc.Blocks.Add(MakeFieldParagraph("Дата подачи: ", createdDate.ToString("dd.MM.yyyy HH:mm")));
            doc.Blocks.Add(MakeFieldParagraph("Статус: ", statusName));

            // Описание
            doc.Blocks.Add(new Paragraph
            {
                Margin = new Thickness(0, 15, 0, 5),
                FontWeight = FontWeights.Bold,
                Inlines = { new Run("Описание проблемы:") }
            });
            doc.Blocks.Add(new Paragraph(new Run(description))
            {
                TextAlignment = TextAlignment.Justify
            });

            return doc;
        }

        private Paragraph MakeFieldParagraph(string label, string value, bool bold = false)
        {
            Paragraph p = new Paragraph { Margin = new Thickness(0, 0, 0, 4) };

            Run labelRun = new Run(label) { FontWeight = FontWeights.Bold };
            Run valueRun = new Run(value ?? "");

            if (bold)
                valueRun.FontWeight = FontWeights.Bold;

            p.Inlines.Add(labelRun);
            p.Inlines.Add(valueRun);
            return p;
        }
    }
}