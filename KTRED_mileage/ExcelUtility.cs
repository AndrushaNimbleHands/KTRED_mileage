using System.Collections.ObjectModel;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using ClosedXML.Excel;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Wordprocessing;
using KTRED_mileage;
using Microsoft.EntityFrameworkCore;
using Microsoft.Win32;
using MongoDB.Driver;
using SharpCompress.Common;
using static System.Runtime.InteropServices.JavaScript.JSType;

public class ExcelUtility
{
    public static void ExportToExcel(ObservableCollection<Trolleybus> trolleybuses, string filePath)
    {
        try
        {
            using (var workbook = new XLWorkbook())
            {
                var worksheet = workbook.Worksheets.Add($"Пробіг станом на 01.{DateTime.Now.AddMonths(0):MM}.{DateTime.Now.Year}");

                worksheet.Cell(1, 1).Value = "№ з/п";
                worksheet.Cell(1, 2).Value = "Тип РС";
                worksheet.Cell(1, 3).Value = "Борт.№";
                worksheet.Cell(1, 4).Value = "Інв.№";
                worksheet.Cell(1, 5).Value = "Дата введення в експлуатацію";
                worksheet.Cell(1, 6).Value = "Пробіг загальний";
                worksheet.Cell(1, 7).Value = "Дата останнього СР-2";
                worksheet.Cell(1, 8).Value = "Пробіг між СР-2";
                worksheet.Cell(1, 9).Value = "Дата останнього ТО-2";
                worksheet.Cell(1, 10).Value = "Пробіг між ТО-2";
                worksheet.Cell(1, 11).Value = "Пробіг за місяць";

                int row = 2;
                int index = 1;
                var sorted = trolleybuses.OrderBy(t => t.tailNumber).ToList();
                foreach (var trolleybus in sorted)
                {
                    worksheet.Cell(row, 1).Value = index++;
                    worksheet.Cell(row, 2).Value = trolleybus.type;
                    worksheet.Cell(row, 3).Value = trolleybus.tailNumber.ToString();
                    worksheet.Cell(row, 4).Value = trolleybus.inventoryNumber;
                    worksheet.Cell(row, 5).Value = $"{trolleybus.startDate.Date.ToLocalTime():dd.MM.yyyy}";
                    worksheet.Cell(row, 6).Value = trolleybus.generalMileage.ToString("0.0");
                    worksheet.Cell(row, 7).Value = $"{trolleybus.lastSr2Date.Date.ToLocalTime():dd.MM.yyyy}";
                    worksheet.Cell(row, 8).Value = trolleybus.sr2Mileage.ToString("0.0");
                    worksheet.Cell(row, 9).Value = $"{trolleybus.lastTo2Date.Date.ToLocalTime():dd.MM.yyyy}";
                    worksheet.Cell(row, 10).Value = trolleybus.to2Mileage.ToString("0.0");
                    worksheet.Cell(row, 11).Value = trolleybus.monthMileage.ToString("0.0");
                    row++;
                }

                var headerRange = worksheet.Range("A1:K1");
                headerRange.Style.Font.Bold = true;
                headerRange.Style.Font.FontName = "Times New Roman";
                headerRange.Style.Font.FontSize = 14;
                headerRange.Style.Fill.BackgroundColor = XLColor.LightGray;

                var dataRange = worksheet.Range($"A1:K{row - 1}");
                var defaultStyle = dataRange.Style;
                defaultStyle.Border.SetOutsideBorder(XLBorderStyleValues.Thick);
                defaultStyle.Border.SetInsideBorder(XLBorderStyleValues.Thin);
                defaultStyle.Font.FontName = "Times New Roman";
                defaultStyle.Font.FontSize = 14;
                defaultStyle.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                defaultStyle.Alignment.Vertical = XLAlignmentVerticalValues.Center;
                defaultStyle.Alignment.WrapText = true;
                defaultStyle.Border.InsideBorder = XLBorderStyleValues.Thin;
                defaultStyle.Border.OutsideBorder = XLBorderStyleValues.Thin;

                worksheet.Columns().AdjustToContents();
                worksheet.Column("E").Width = 12;
                worksheet.Column("G").Width = 12;
                worksheet.Column("I").Width = 12;

                workbook.SaveAs(filePath);
                MessageBoxResult result = MessageBox.Show(
                        $"Файл з пробігами станом на 01.{DateTime.Now.AddMonths(0):MM}.{DateTime.Now.Year} створено.\n" +
                        $"Доступний для перегляду за назвою \"Пробіг станом на " +
                        $"01.{DateTime.Now.AddMonths(0):MM}.{DateTime.Now.Year}\" у папці \"Пробіги\".\n" +
                        $"Відкрити?",
                        "Файл створено!",
                        MessageBoxButton.YesNo,
                        MessageBoxImage.Question);
                if (result == MessageBoxResult.Yes)
                {
                    try
                    {
                        Process.Start(new ProcessStartInfo(filePath) { UseShellExecute = true });
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show($"Не вдалося відкрити файл:\n{ex.Message}", "Помилка", MessageBoxButton.OK, MessageBoxImage.Error);
                    }
                }
            }
        }
        catch (IOException)
        {
            MessageBox.Show(
                "Можливо файл відкритий або використовується іншою програмою.\n" +
                "Закрийте файл або іншу програму та повторіть спробу.",
                "Не вдається отримати доступ до файлу!",
                MessageBoxButton.OK,
                MessageBoxImage.Warning
            );
        }
    }
    private static void CreateNewGeneralMileageExcel(ObservableCollection<Trolleybus> trolleybuses, string filePath, XLWorkbook workbook)
    {
        IXLWorksheet worksheet = workbook.Worksheets.FirstOrDefault(ws => ws.Name == $"{DateTime.Now.Year.ToString()}")!;
        if (worksheet == null)
        {
            worksheet = workbook.Worksheets.Add($"{DateTime.Now.Year.ToString()}");
        }
        worksheet.Cell(1, 1).Value = "Інформація";
        worksheet.Range("A1:G1").Merge();
        worksheet.Cell(2, 1).Value = "№ з/п";
        worksheet.Cell(2, 2).Value = "Тип РС";
        worksheet.Cell(2, 3).Value = "Борт.№";
        worksheet.Cell(2, 4).Value = "Інв.№";
        worksheet.Cell(2, 5).Value = "Дата введення в експлуатацію";
        worksheet.Cell(2, 6).Value = "Дата останнього СР-2";
        worksheet.Cell(2, 7).Value = "Дата останнього ТО-2";

        int row = 3;
        int index = 1;
        var sorted = trolleybuses.OrderBy(t => t.tailNumber).ToList();
        foreach (var trolleybus in sorted)
        {
            worksheet.Cell(row, 1).Value = index++;
            worksheet.Cell(row, 2).Value = trolleybus.type;
            worksheet.Cell(row, 3).Value = trolleybus.tailNumber.ToString();
            worksheet.Cell(row, 4).Value = trolleybus.inventoryNumber;
            worksheet.Cell(row, 5).Value = $"{trolleybus.startDate.Date:dd.MM.yyyy}";
            worksheet.Cell(row, 6).Value = $"{trolleybus.lastSr2Date.Date:dd.MM.yyyy}";
            worksheet.Cell(row, 7).Value = $"{trolleybus.lastTo2Date.Date:dd.MM.yyyy}";
            row++;
        }

        var headerRange = worksheet.Range("A1:G2");
        headerRange.Style.Font.Bold = true;
        headerRange.Style.Font.FontName = "Times New Roman";
        headerRange.Style.Font.FontSize = 14;
        headerRange.Style.Fill.BackgroundColor = XLColor.LightGray;

        var dataRange = worksheet.Range($"A1:G{row - 1}");
        var defaultStyle = dataRange.Style;
        defaultStyle.Border.SetOutsideBorder(XLBorderStyleValues.Thick);
        defaultStyle.Border.SetInsideBorder(XLBorderStyleValues.Thin);
        defaultStyle.Font.FontName = "Times New Roman";
        defaultStyle.Font.FontSize = 14;
        defaultStyle.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        defaultStyle.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        defaultStyle.Alignment.WrapText = true;
        defaultStyle.Border.InsideBorder = XLBorderStyleValues.Thin;
        defaultStyle.Border.OutsideBorder = XLBorderStyleValues.Thin;

        worksheet.Columns().AdjustToContents();
        worksheet.Column("E").Width = 12;
        worksheet.Column("F").Width = 12;
        worksheet.Column("G").Width = 12;

        workbook.SaveAs(filePath);
    }
    public static void ExportAddingToExcel(ObservableCollection<Trolleybus> trolleybuses, ObservableCollection<int> trolleybusesNumbers, string filePath, string currentYear, string currentMonth)
    {
        try
        {
            if (!File.Exists(filePath))
            {
                CreateNewGeneralMileageExcel(trolleybuses, filePath, new XLWorkbook());
                MessageBoxResult result = MessageBox.Show(
                        $"Файл з пробігами було створено.\nДодайте пробіги у файл повторно для збереження.",
                        "Створено новий файл!",
                        MessageBoxButton.OK,
                        MessageBoxImage.Information
                );
                return;
            }

            using (var workbook = new XLWorkbook(filePath))
            {
                IXLWorksheet worksheet = workbook.Worksheets.FirstOrDefault(ws => ws.Name == currentYear)!;
                if (worksheet == null)
                {
                    CreateNewGeneralMileageExcel(trolleybuses, filePath, workbook);
                    MessageBox.Show(
                            $"Новий аркуш з пробігами за {currentYear} рік було створено.\n" +
                            $"Додайте пробіги у файл повторно для збереження.",
                            "Створено новий аркуш!",
                            MessageBoxButton.OK,
                            MessageBoxImage.Information
                    );
                    return;
                }
                int _row = 3;
                int _index = 1;
                var existingDates = new Dictionary<int, DateTime>();
                int lastColumn = worksheet.LastColumnUsed()!.ColumnNumber();
                int insertPosition = lastColumn + 1;
                bool update = false;
                DateTime newMonth = new DateTime(int.Parse(currentYear), int.Parse(currentMonth), 1);

                var sorted = trolleybuses.OrderBy(t => t.tailNumber).ToList();

                foreach (var trolleybus in sorted)
                {
                    int targetRow = sorted.IndexOf(trolleybus) + 3;

                    bool rowHasTrolleybus = int.TryParse(
                        worksheet.Cell(targetRow, 3).GetString(),
                        out int existingTailNumber);

                    if (!rowHasTrolleybus || existingTailNumber != trolleybus.tailNumber)
                    {
                        worksheet.Row(targetRow).InsertRowsAbove(1);
                    }

                    worksheet.Cell(targetRow, 1).Value = _index++;
                    worksheet.Cell(targetRow, 2).Value = trolleybus.type;
                    worksheet.Cell(targetRow, 3).Value = trolleybus.tailNumber.ToString();
                    worksheet.Cell(targetRow, 4).Value = trolleybus.inventoryNumber;
                    worksheet.Cell(targetRow, 5).Value = $"{trolleybus.startDate.Date:dd.MM.yyyy}";
                    worksheet.Cell(targetRow, 6).Value = $"{trolleybus.lastSr2Date.Date:dd.MM.yyyy}";
                    worksheet.Cell(targetRow, 7).Value = $"{trolleybus.lastTo2Date.Date:dd.MM.yyyy}";
                }

                var dataRange = worksheet.Range($"A3:G{worksheet.LastRowUsed()!.RowNumber()}");
                var defaultStyle = dataRange.Style;
                defaultStyle.Border.SetOutsideBorder(XLBorderStyleValues.Thick);
                defaultStyle.Border.SetInsideBorder(XLBorderStyleValues.Thin);
                defaultStyle.Font.FontName = "Times New Roman";
                defaultStyle.Font.FontSize = 14;
                defaultStyle.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                defaultStyle.Alignment.Vertical = XLAlignmentVerticalValues.Center;
                defaultStyle.Alignment.WrapText = true;
                defaultStyle.Border.InsideBorder = XLBorderStyleValues.Thin;
                defaultStyle.Border.OutsideBorder = XLBorderStyleValues.Thin;
                for (int col = 1; col <= lastColumn; col++)
                {
                    string header = worksheet.Cell(1, col).GetString();

                    if (DateTime.TryParseExact(header, "MM.yyyy", CultureInfo.InvariantCulture, DateTimeStyles.None, out DateTime date))
                    {
                        existingDates[col] = date;
                    }
                }
                if (existingDates.Values.Contains(newMonth))
                {
                    MessageBoxResult result_ = MessageBox.Show(
                        $"Пробіги за {newMonth.ToString("MM.yyyy")} вже введені.\nОновити у файлі?",
                        "Дані вже існують!",
                        MessageBoxButton.YesNo,
                        MessageBoxImage.Question);
                    if (result_ == MessageBoxResult.No) { return; }
                    else { insertPosition = existingDates.FirstOrDefault(x => x.Value == newMonth).Key; update = true; }
                }
                
                if (!update)
                {
                    var sortedDates = existingDates.OrderBy(x => x.Value).ToList();
                    for (int i = 0; i < sortedDates.Count; i++)
                    {
                        if (newMonth <= sortedDates[i].Value)
                        {
                            insertPosition = sortedDates[i].Key;
                            break;
                        }
                    }
                    worksheet.Column(insertPosition).InsertColumnsBefore(4);
                }
                
                var __ = newMonth.ToString("MM.yyyy");
                worksheet.Cell(1, insertPosition).Value = newMonth.ToString("MM.yyyy");
                worksheet.Range(1, insertPosition, 1, insertPosition + 3).Merge();
                worksheet.Cell(1, insertPosition).Value = newMonth.ToString("MM.yyyy");
                worksheet.Cell(1, insertPosition).Style.Font.Bold = true;
                worksheet.Cell(1, insertPosition).Style.Font.FontSize = 14;
                worksheet.Cell(1, insertPosition).Style.Font.FontName = "Times New Roman";
                worksheet.Cell(1, insertPosition).Style.Fill.BackgroundColor = XLColor.LightGray;
                worksheet.Cell(1, insertPosition).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                worksheet.Cell(1, insertPosition).Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
                worksheet.Range(1, insertPosition, 1, insertPosition + 3).Style.Border.SetOutsideBorder(XLBorderStyleValues.Thin);
                worksheet.Range(1, insertPosition, 1, insertPosition + 3).Style.Border.SetInsideBorder(XLBorderStyleValues.Thin);
                worksheet.Range(1, insertPosition, 1, insertPosition + 3).Style.Border.InsideBorder = XLBorderStyleValues.Thin;
                worksheet.Range(1, insertPosition, 1, insertPosition + 3).Style.Border.OutsideBorder = XLBorderStyleValues.Thin;

                string[] newColumns = { "Пробіг за місяць", "Пробіг між ТО-2", "Пробіг між СР-2", "Пробіг загальний" };
                XLColor[] colors = { XLColor.LightBlue, XLColor.LightGreen, XLColor.Beige, XLColor.Salmon};

                for (int i = 0; i < newColumns.Length; i++)
                {
                    int colIndex = insertPosition + i;
                    var cell = worksheet.Cell(2, colIndex);
                    cell.Value = newColumns[i];
                    cell.Style.Font.Bold = true;
                    cell.Style.Font.FontSize = 12;
                    cell.Style.Font.FontName = "Times New Roman";
                    cell.Style.Alignment.TextRotation = 90;
                    cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                    cell.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
                    cell.Style.Fill.BackgroundColor = colors[i];
                    cell.Style.Border.SetOutsideBorder(XLBorderStyleValues.Thin);
                }
                int lastRow = sorted.Count + 2;
                for (int row = 3; row <= lastRow; row++)
                {
                    int trolleybusNumber =worksheet.Cell(row, 3).GetValue<int>(); 

                    var trolleybus = trolleybuses.FirstOrDefault(t => t.tailNumber == trolleybusNumber);

                    if (trolleybus != null) 
                    {
                        worksheet.Cell(row, insertPosition).Value = trolleybus.monthMileage.ToString("0.0");
                        worksheet.Cell(row, insertPosition + 1).Value = trolleybus.to2Mileage.ToString("0.0");
                        worksheet.Cell(row, insertPosition + 2).Value = trolleybus.sr2Mileage.ToString("0.0");
                        worksheet.Cell(row, insertPosition + 3).Value = trolleybus.generalMileage.ToString("0.0");

                        for (int colOffset = 0; colOffset < colors.Length; colOffset++)
                        {
                            int colIndex = insertPosition + colOffset;
                            worksheet.Cell(row, colIndex).Style.Fill.BackgroundColor = colors[colOffset];
                            worksheet.Cell(row, colIndex).Style.Border.SetOutsideBorder(XLBorderStyleValues.Thin);
                            worksheet.Cell(row, colIndex).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                            worksheet.Cell(row, colIndex).Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
                            worksheet.Cell(row, colIndex).Style.Font.FontName = "Times New Roman";
                            worksheet.Cell(row, colIndex).Style.Font.FontSize = 12;
                            worksheet.Cell(row, colIndex).Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
                        }
                    }
                }

                worksheet.Rows().AdjustToContents();
                worksheet.Columns().AdjustToContents();
                worksheet.Column("E").Width = 12;
                worksheet.Column("F").Width = 12;
                worksheet.Column("G").Width = 12;
                worksheet.Row(2).Height = 100;

                workbook.Save();

                MessageBoxResult result = MessageBox.Show(
                        $"Файл з пробігами оновлено.\n" +
                        $"Доступний для перегляду за назвою \"Пробіг загальний\".\n" +
                        $"Відкрити?",
                        "Файл оновлено!",
                        MessageBoxButton.YesNo,
                        MessageBoxImage.Question);
                if (result == MessageBoxResult.Yes) 
                {
                    try
                    {
                        Process.Start(new ProcessStartInfo(filePath) { UseShellExecute = true });
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show($"Не вдалося відкрити файл:\n{ex.Message}", "Помилка", MessageBoxButton.OK, MessageBoxImage.Error);
                    }
                }
            }
        }
        catch (IOException)
        {
            MessageBox.Show(
                "Можливо файл відкритий або використовується іншою програмою.\n" +
                "Закрийте файл або іншу програму та повторіть спробу.",
                "Не вдається отримати доступ до файлу!",
                MessageBoxButton.OK,
                MessageBoxImage.Warning
            );
        }
        
    }
    public static void DisplayOnScreenFromExcel(ObservableCollection<TrolleybusData> trolleybusCollection, string filePath, string selectedPeriod)
    {
        if (!File.Exists(filePath))
        {
            MessageBox.Show(
                "Файлу з пробігами не існує.\n" +
                "Створіть файл, натиснувши на кнопку \"Додати у файл\", а потім повторіть спробу.",
                "Файл не знайдено!", 
                MessageBoxButton.OK, 
                MessageBoxImage.Error);
            return;
        }
        try
        {
            using (var workbook = new XLWorkbook(filePath))
            {
                var parts = selectedPeriod.Split('.');
                if (parts.Length != 2 || parts[1].Length != 4 || !int.TryParse(parts[1], out int yearFromPeriod))
                {
                    MessageBox.Show(
                        $"Некоректний формат періоду: '{selectedPeriod}'. Очікується 'MM.yyyy'.",
                        "Помилка",
                        MessageBoxButton.OK,
                        MessageBoxImage.Error);
                    return;
                }

                string sheetYear = yearFromPeriod.ToString();
                var worksheet = workbook.Worksheets.FirstOrDefault(ws => ws.Name == sheetYear);

                if (worksheet == null)
                {
                    MessageBox.Show(
                        $"Аркуш '{sheetYear}' не знайдено у файлі.\n" +
                        $"Оновіть файл, натиснувши на кнопку \"Додати у файл\", а потім повторіть спробу.", 
                        "Аркуш не знайдено!", 
                        MessageBoxButton.OK, 
                        MessageBoxImage.Error);
                    return;
                }

                IXLCell? headerCell = null;
                foreach (var range in worksheet.MergedRanges)
                {
                    var cell = range.FirstCell();

                    if (cell.DataType == XLDataType.DateTime)
                    {
                        var date = cell.GetDateTime();

                        if ($"{date:MM.yyyy}" == selectedPeriod)
                        {
                            headerCell = cell;
                            break;
                        }
                    }
                    else if (cell.GetString().Trim() == selectedPeriod)
                    {
                        headerCell = cell;
                        break;
                    }
                }


                if (headerCell == null)
                {
                    MessageBox.Show(
                        $"Дані за період '{selectedPeriod}' не знайдено.\n" +
                        $"Оновіть файл, натиснувши на кнопку \"Додати у файл\", а потім повторіть спробу.",
                        "Дані не знайдено!", 
                        MessageBoxButton.OK, 
                        MessageBoxImage.Error);
                    return;
                }

                int startColumn = headerCell.Address.ColumnNumber;
                trolleybusCollection.Clear();
                int lastRow = worksheet.LastRowUsed()!.RowNumber();
                for (int row = 3; row <= lastRow; row++) 
                {
                    var trolleybus = new TrolleybusData
                    {
                        tailNumber = Convert.ToInt32(worksheet.Cell(row, 3).GetString()),
                        type = worksheet.Cell(row, 2).GetString(),
                        monthMileage = worksheet.Cell(row, startColumn).GetValue<double>(),
                        to2Mileage = worksheet.Cell(row, startColumn + 1).GetValue<double>(),
                        sr2Mileage = worksheet.Cell(row, startColumn + 2).GetValue<double>(),
                        generalMileage = worksheet.Cell(row, startColumn + 3).GetValue<double>()
                    };

                    trolleybusCollection.Add(trolleybus);
                }
            }

            MessageBox.Show(
                $"Дані за період '{selectedPeriod}' виведено на екран.", 
                "Дані виведено!", 
                MessageBoxButton.OK, 
                MessageBoxImage.Information);
        }
        catch (IOException)
        {
            MessageBox.Show(
                "Можливо файл відкритий або використовується іншою програмою.\n" +
                "Закрийте файл або іншу програму та повторіть спробу.",
                "Не вдається отримати доступ до файлу!",
                MessageBoxButton.OK,
                MessageBoxImage.Warning
            );
        }
        catch (Exception ex)
        {
            MessageBox.Show($"Помилка: {ex.Message}", "Помилка", MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }
    public static void ImportMileageFromExcel(ObservableCollection<TrolleybusData> trolleybusCollection, string filePath)
    {
        if (!File.Exists(filePath))
        {
            MessageBox.Show(
                "Файлу з пробігами не існує.\n" +
                "Завантажте файл, а потім повторіть спробу.",
                "Файл не знайдено!",
                MessageBoxButton.OK,
                MessageBoxImage.Error);
            return;
        }
        try
        {
            using (var workbook = new XLWorkbook(filePath))
            {
                var worksheet = workbook.Worksheets.First();

                int lastRow = worksheet.LastRowUsed()!.RowNumber();
                int lastColumn = worksheet.LastColumnUsed()!.ColumnNumber();

                foreach (var tr in trolleybusCollection)
                {
                    tr.monthMileage = 0;
                }

                var trolleybusList = new List<Trolleybus>();

                for (int row = 6; row <= lastRow; row++) 
                {
                    for (int col = 2; col <= lastColumn; col += 3) 
                    {
                        if (!worksheet.Cell(row, col).IsEmpty()) 
                        {
                            int tailNumber = worksheet.Cell(row, col).GetValue<int>(); // № РО
                            double mileage = Math.Floor(worksheet.Cell(row, col + 1).GetValue<double>() * 10) / 10; // Пробіг, км.
                            if (tailNumber > 0)
                            {
                                var tr = trolleybusCollection.FirstOrDefault(tb => tb.tailNumber == tailNumber);
                                if (tr != null)
                                {
                                    tr.monthMileage = mileage;
                                    tr.to2Mileage = Math.Floor((tr.to2Mileage + mileage) * 10) / 10;
                                    tr.sr2Mileage = Math.Floor((tr.sr2Mileage + mileage) * 10) / 10;
                                    tr.generalMileage = Math.Floor((tr.generalMileage + mileage) * 10) / 10;
                                }
                            }
                        }
                    }
                }
               
            }
        }
        catch (Exception)
        {

            throw;
        }
    }
    public static string GetDatefromImportingExcel(string filePath)
    {
        string date = "";
        using (var workbook = new XLWorkbook(filePath))
        {
            var worksheet = workbook.Worksheets.First();
            date = worksheet.Cell("D3").GetText().Split(" ").Last();
        }
            return $"Пробіг по {date}";
    }
    public static void To2SaveToExcel (List<TrolleybusData> trolleybusesData, ObservableCollection<Trolleybus> trolleybuses, string filePath, string header)
    {
        try
        {
            using (var workbook = new XLWorkbook())
            {
                var worksheet = workbook.Worksheets.Add("ТО-2");
                worksheet.Cell(1, 1).Value = "№ з/п";
                worksheet.Cell(1, 2).Value = "Борт.№";
                worksheet.Cell(1, 3).Value = "Тип";
                worksheet.Cell(1, 4).Value = $"Пробіг між ТО-2 станом на 01.{DateTime.Now:MM.yyyy}";
                worksheet.Cell(1, 5).Value = $"{header}";
               
                for (int i = 0; i < trolleybusesData.Count; i++)
                {
                    var trolleybus = trolleybuses.FirstOrDefault(tr => tr.tailNumber == trolleybusesData[i].tailNumber);
                    worksheet.Cell(i + 2, 1).Value = i + 1;
                    worksheet.Cell(i + 2, 2).Value = trolleybusesData[i].tailNumber;
                    worksheet.Cell(i + 2, 3).Value = trolleybusesData[i].type;
                    worksheet.Cell(i + 2, 4).Value = trolleybuses.FirstOrDefault(tr => tr.tailNumber == trolleybusesData[i].tailNumber)!.to2Mileage;
                    worksheet.Cell(i + 2, 5).Value = Math.Round(trolleybusesData[i].to2Mileage, 1);
                }

                var dataRange = worksheet.Range($"A1:{worksheet.LastCellUsed().Address}");
                var defaultStyle = dataRange.Style;
                defaultStyle.Border.SetOutsideBorder(XLBorderStyleValues.Thick);
                defaultStyle.Border.SetInsideBorder(XLBorderStyleValues.Thin);
                defaultStyle.Font.FontName = "Times New Roman";
                defaultStyle.Font.FontSize = 14;
                defaultStyle.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                defaultStyle.Alignment.Vertical = XLAlignmentVerticalValues.Center;
                defaultStyle.Alignment.WrapText = true;
                defaultStyle.Border.InsideBorder = XLBorderStyleValues.Thin;
                defaultStyle.Border.OutsideBorder = XLBorderStyleValues.Thin;
                worksheet.Columns().AdjustToContents();
                worksheet.Column(2).Width = 10;        
                worksheet.Column(3).Width = 20;        
                
                workbook.SaveAs(filePath);

                MessageBoxResult result = MessageBox.Show(
                            $"Файл успішно створено.\n" +
                            $"Доступний для перегляду за назвою \"Розрахунок ТО-2\".\n" +
                            $"Відкрити?",
                            "Файл оновлено!",
                            MessageBoxButton.YesNo,
                            MessageBoxImage.Question);
                if (result == MessageBoxResult.Yes)
                {
                    try
                    {
                        Process.Start(new ProcessStartInfo(filePath) { UseShellExecute = true });
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show($"Не вдалося відкрити файл:\n{ex.Message}", "Помилка", MessageBoxButton.OK, MessageBoxImage.Error);
                    }
                }
            }
        }
        catch (IOException)
        {
            MessageBox.Show(
                "Можливо файл відкритий або використовується іншою програмою.\n" +
                "Закрийте файл або іншу програму та повторіть спробу.",
                "Не вдається отримати доступ до файлу!",
                MessageBoxButton.OK,
                MessageBoxImage.Warning
            );
        }
        
    }
    public static void AddYearTotalMileageColumn(string filePath, string year)
    {
        try
        {
            if (!File.Exists(filePath))
            {
                MessageBox.Show(
                    "Файл не знайдено.",
                    "Помилка",
                    MessageBoxButton.OK,
                    MessageBoxImage.Error
                );
                return;
            }

            using var workbook = new XLWorkbook(filePath);

            var worksheet = workbook.Worksheets
                .FirstOrDefault(ws => ws.Name == year);

            if (worksheet == null)
            {
                MessageBox.Show(
                    $"Аркуш за {year} рік у файлі відсутній.",
                    "Рік не знайдено",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning
                );
                return;
            }

            int lastRow = worksheet.LastRowUsed()?.RowNumber() ?? 0;
            if (lastRow < 3)
            {
                MessageBox.Show(
                    $"На аркуші {year} року відсутні дані.",
                    "Немає даних",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning
                );
                return;
            }

            const int baseColumns = 7;
            const int monthBlockSize = 4;
            const int monthsCount = 12;

            bool hasAnyMileage = false;

            for (int row = 3; row <= lastRow && !hasAnyMileage; row++)
            {
                for (int m = 0; m < monthsCount; m++)
                {
                    int col = baseColumns + 1 + m * monthBlockSize;
                    var cell = worksheet.Cell(row, col);

                    if (!cell.IsEmpty())
                    {
                        string raw = cell.GetString();

                        if (double.TryParse(
                            raw,
                            NumberStyles.Any,
                            CultureInfo.InvariantCulture,
                            out double value) && value != 0)
                        {
                            hasAnyMileage = true;
                            break;
                        }
                    }
                }
            }

            if (!hasAnyMileage)
            {
                MessageBox.Show(
                    $"За {year} рік відсутні пробіги.\nРічний підсумок не може бути сформований.",
                    "Немає пробігів",
                    MessageBoxButton.OK,
                    MessageBoxImage.Information
                );
                return;
            }

            int yearTotalCol = baseColumns + monthsCount * monthBlockSize + 1;

            worksheet.Cell(2, yearTotalCol).Value = "Пробіг за рік";
            worksheet.Cell(2, yearTotalCol).Style.Font.Bold = true;
            worksheet.Cell(2, yearTotalCol).Style.Font.FontName = "Times New Roman";
            worksheet.Cell(2, yearTotalCol).Style.Font.FontSize = 12;
            worksheet.Cell(2, yearTotalCol).Style.Alignment.Horizontal =
                XLAlignmentHorizontalValues.Center;
            worksheet.Cell(2, yearTotalCol).Style.Alignment.Vertical =
                XLAlignmentVerticalValues.Center;

            worksheet.Column(yearTotalCol).Width = 14;

            for (int row = 3; row <= lastRow; row++)
            {
                List<string> monthCells = new();

                for (int m = 0; m < monthsCount; m++)
                {
                    int col = baseColumns + 1 + m * monthBlockSize;
                    monthCells.Add(worksheet.Cell(row, col).Address.ToString());
                }

                var valueCells = monthCells.Select(addr => $"VALUE({addr})");

                worksheet.Cell(row, yearTotalCol).FormulaA1 =
                    $"SUM({string.Join(",", valueCells)})";

                worksheet.Cell(row, yearTotalCol).Style.Font.FontName = "Times New Roman";
                worksheet.Cell(row, yearTotalCol).Style.Font.FontSize = 12;
                worksheet.Cell(row, yearTotalCol).Style.Alignment.Horizontal =
                    XLAlignmentHorizontalValues.Center;
            }

            workbook.Save();

            MessageBoxResult result = MessageBox.Show(
                $"Річні пробіги успішно додано до файлу за {year} рік.\nВідкрити файл?",
                "Готово",
                MessageBoxButton.YesNo,
                MessageBoxImage.Question
            );

            if (result == MessageBoxResult.Yes)
            {
                try
                {
                    Process.Start(new ProcessStartInfo(filePath)
                    {
                        UseShellExecute = true
                    });
                }
                catch (Exception ex)
                {
                    MessageBox.Show(
                        $"Не вдалося відкрити файл:\n{ex.Message}",
                        "Помилка",
                        MessageBoxButton.OK,
                        MessageBoxImage.Error
                    );
                }
            }
        }
        catch (IOException)
        {
            MessageBox.Show(
                "Можливо файл відкритий або використовується іншою програмою.\n" +
                "Закрийте файл та повторіть спробу.",
                "Не вдається отримати доступ до файлу",
                MessageBoxButton.OK,
                MessageBoxImage.Warning
            );
        }
    }


}

