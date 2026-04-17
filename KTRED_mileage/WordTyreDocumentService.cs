using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using System.IO;
using System.Reflection;
using OVML = DocumentFormat.OpenXml.Vml;

namespace KTRED_mileage
{
    public static class WordTyreDocumentService
    {
        private const string TemplateResourceName = "KTRED_mileage.шаблон.docx";

        public static void BuildTyreDocument(string filePath, List<TyreCardExportData> cards)
        {
            if (cards == null || cards.Count == 0)
                return;

            Directory.CreateDirectory(System.IO.Path.GetDirectoryName(filePath)!);

            byte[] templateBytes = ReadEmbeddedTemplate();

            if (File.Exists(filePath))
                File.Delete(filePath);

            File.WriteAllBytes(filePath, templateBytes);

            using (var targetDocument = WordprocessingDocument.Open(filePath, true))
            {
                FillTemplateDocument(targetDocument, cards[0]);

                for (int i = 1; i < cards.Count; i++)
                {
                    AppendCardFromTemplate(targetDocument, templateBytes, cards[i]);
                }

                EnsureSectionPropertiesAtEnd(targetDocument.MainDocumentPart!.Document.Body!);
                targetDocument.MainDocumentPart!.Document.Save();
            }
        }
        private static byte[] ReadEmbeddedTemplate()
        {
            var assembly = Assembly.GetExecutingAssembly();

            var resourceName = assembly
                .GetManifestResourceNames()
                .FirstOrDefault(n => n.EndsWith("шаблон.docx"));

            if (resourceName == null)
                throw new Exception("Шаблон не знайдено як Embedded Resource.");

            using var stream = assembly.GetManifestResourceStream(resourceName)
                ?? throw new Exception("Stream шаблону = null.");

            using var ms = new MemoryStream();
            stream.CopyTo(ms);

            var bytes = ms.ToArray();

            if (bytes.Length < 1000)
                throw new Exception("Шаблон зчитано некоректно (занадто малий).");

            return bytes;
        }
        private static void EnsureSectionPropertiesAtEnd(Body body)
        {
            var sectPr = body.Elements<SectionProperties>().LastOrDefault();
            if (sectPr == null)
                return;

            sectPr.Remove();
            body.AppendChild(sectPr);
        }
        private static void AppendCardFromTemplate( WordprocessingDocument targetDocument, byte[] templateBytes, TyreCardExportData card)
        {
            string tempFile = System.IO.Path.Combine(
                System.IO.Path.GetTempPath(),
                $"tyre_template_{Guid.NewGuid():N}.docx");

            try
            {
                File.WriteAllBytes(tempFile, templateBytes);

                using var sourceDocument = WordprocessingDocument.Open(tempFile, true);

                FillTemplateDocument(sourceDocument, card);
                sourceDocument.MainDocumentPart!.Document.Save();

                var sourceBody = sourceDocument.MainDocumentPart!.Document.Body!;
                var targetBody = targetDocument.MainDocumentPart!.Document.Body!;

                var targetSectPr = targetBody.Elements<SectionProperties>().LastOrDefault();

                var pageBreakParagraph = new Paragraph(new Run(new Break { Type = BreakValues.Page }));

                if (targetSectPr != null)
                    targetBody.InsertBefore(pageBreakParagraph, targetSectPr);
                else
                    targetBody.AppendChild(pageBreakParagraph);

                foreach (var element in sourceBody.Elements())
                {
                    if (element is SectionProperties)
                        continue;

                    var clonedElement = (OpenXmlElement)element.CloneNode(true);
                    if (targetSectPr != null)
                        targetBody.InsertBefore(clonedElement, targetSectPr);
                    else
                        targetBody.AppendChild(clonedElement);
                }
            }
            finally
            {
                try
                {
                    if (File.Exists(tempFile))
                        File.Delete(tempFile);
                }
                catch
                {
                }
            }
        }
        private static void AppendTextToFirstParagraph(TableCell cell, string textToAppend, bool underline = false)
        {
            var firstParagraph = cell.Elements<Paragraph>().FirstOrDefault();

            if (firstParagraph == null)
            {
                firstParagraph = new Paragraph();
                cell.Append(firstParagraph);
            }

            var runProps = new RunProperties();
            if (underline)
                runProps.Append(new Underline { Val = UnderlineValues.Single });

            firstParagraph.Append(
                new Run(
                    runProps,
                    new Text(textToAppend) { Space = SpaceProcessingModeValues.Preserve }
                )
            );
        }
        private static void FillTemplateDocument(WordprocessingDocument document, TyreCardExportData card)
        {
            var body = document.MainDocumentPart!.Document.Body
                ?? throw new InvalidOperationException("У шаблоні відсутній Body.");

            var tables = body.Elements<Table>().ToList();

            if (tables.Count < 2)
                throw new InvalidOperationException(
                    "Структура шаблону змінена: очікувалось 2 таблиці (шапка + операції).");

            FillHeaderTable(tables[0], card);
            FillOperationsTable(tables[1], card.Tyre, card.Operations);
            ReplaceBackgroundTyreNumber(document, card.Tyre.number ?? "");
        }
        private static void FillHeaderTable(Table table, TyreCardExportData card)
        {
            var rows = table.Elements<TableRow>().ToList();

            if (rows.Count < 2)
                throw new InvalidOperationException("У шаблоні пошкоджена таблиця шапки.");

            var row0 = rows[0].Elements<TableCell>().ToList();
            var row1 = rows[1].Elements<TableCell>().ToList();

            if (row0.Count < 4)
                throw new InvalidOperationException("У верхньому рядку шапки замало клітинок.");

            if (row1.Count < 3)
                throw new InvalidOperationException("У нижньому рядку шапки замало клітинок.");

            AppendTextToFirstParagraph(row0[0], card.Tyre.number ?? "", true);
            SetCellValueOnly(row0[1], card.Tyre.condition);
            SetLabeledValue(row0[2], "Розмір - ", card.Tyre.size);
            SetLabeledValue(row0[3], "Модель - ", card.Tyre.model);

            SetLabeledValue(row1[1], "Сорт - ", card.Tyre.sort);
            SetLabeledValue(row1[2], "Серійний № - ", card.Tyre.serialNumber);
        }
        private static void FillOperationsTable(Table table, Tyre tyre, List<TyreOperation> operations)
        {
            var rows = table.Elements<TableRow>().ToList();

            if (rows.Count < 4)
                throw new InvalidOperationException("У шаблоні пошкоджена таблиця операцій.");

            var templateDataRow = (TableRow)rows[3].CloneNode(true);

            TableRow? footerRow = rows
                .Skip(4)
                .FirstOrDefault(IsSpecialTemplateRow);

            for (int i = rows.Count - 1; i >= 3; i--)
            {
                var row = rows[i];

                if (row == footerRow)
                    continue;

                if (IsSpecialTemplateRow(row))
                    continue;

                row.Remove();
            }

            var currentRows = table.Elements<TableRow>().ToList();
            if (currentRows.Count > 3 && !IsSpecialTemplateRow(currentRows[3]))
            {
                currentRows[3].Remove();
            }

            OpenXmlElement insertBefore = footerRow ?? table.Elements<TableRow>().Last();

            foreach (var operation in operations.OrderBy(x => x.rowNo))
            {
                var newRow = (TableRow)templateDataRow.CloneNode(true);
                FillOperationRow(newRow, operation);
                table.InsertBefore(newRow, insertBefore);
            }

            if (string.Equals(tyre?.condition?.Trim(), "утильна", StringComparison.OrdinalIgnoreCase))
            {
                var scrapRow = CreateScrapRow(templateDataRow);
                table.InsertBefore(scrapRow, insertBefore);
            }
        }
        private static void FillOperationRow(TableRow row, TyreOperation operation)
        {
            var cells = row.Elements<TableCell>().ToList();

            if (cells.Count < 8)
                throw new InvalidOperationException("У шаблонному рядку операцій має бути 8 клітинок.");

            bool isTechnicalRow =
                string.IsNullOrWhiteSpace(operation.trolleybusInventoryNumber) &&
                string.IsNullOrWhiteSpace(operation.installPosition) &&
                operation.installDate == null &&
                operation.removeDate == null &&
                operation.mileagePeriod == null &&
                operation.mileageTotal != null;

            SetCellText(cells[0], Convert.ToString(operation.rowNo));

            if (isTechnicalRow)
            {
                SetCellText(cells[1], "");
                SetCellText(cells[2], "");
                SetCellText(cells[3], "");
                SetCellText(cells[4], "");
                SetCellText(cells[5], "");
                SetCellText(cells[6], FormatMileage(operation.mileageTotal));
                SetCellText(cells[7], operation.replacementReason ?? "");
                return;
            }

            SetCellText(cells[1], operation.trolleybusInventoryNumber ?? "");
            SetCellText(cells[2], operation.installPosition ?? "");
            SetCellText(cells[3], FormatDate(operation.installDate));
            SetCellText(cells[4], FormatDate(operation.removeDate));
            SetCellText(cells[5], FormatMileage(operation.mileagePeriod));
            SetCellText(cells[6], operation.mileageTotal == null ? "початок" : FormatMileage(operation.mileageTotal));
            SetCellText(cells[7], operation.replacementReason ?? "");
        }
        private static bool IsSpecialTemplateRow(TableRow row)
        {
            if (row == null)
                return false;

            if (row.Descendants<DocumentFormat.OpenXml.Wordprocessing.Picture>().Any())
                return true;

            if (row.Descendants<OVML.Shape>().Any())
                return true;

            if (row.InnerText.Contains("шина"))
                return true;

            var cells = row.Elements<TableCell>().Count();
            if (cells < 8)
                return true;

            return false;
        }
        private static void SetCellText(TableCell cell, string value)
        {
            var paragraph = cell.Elements<Paragraph>().FirstOrDefault();
            var paragraphProps = paragraph?.ParagraphProperties?.CloneNode(true);

            cell.RemoveAllChildren<Paragraph>();

            var p = new Paragraph();

            if (paragraphProps != null)
                p.Append(paragraphProps.CloneNode(true));

            p.Append(
                new Run(
                    new Text(value ?? "") { Space = SpaceProcessingModeValues.Preserve }
                )
            );

            cell.Append(p);
        }
        private static void SetCellValueOnly(TableCell cell, string value)
        {
            var paragraph = cell.Elements<Paragraph>().FirstOrDefault();
            var paragraphProps = paragraph?.ParagraphProperties?.CloneNode(true);

            cell.RemoveAllChildren<Paragraph>();

            var p = new Paragraph();

            if (paragraphProps != null)
                p.Append(paragraphProps.CloneNode(true));

            p.Append(
                new Run(
                    new RunProperties(new Underline { Val = UnderlineValues.Single }),
                    new Text(value ?? "") { Space = SpaceProcessingModeValues.Preserve }
                )
            );

            cell.Append(p);
        }
        private static void SetLabeledValue(TableCell cell, string label, string value)
        {
            var paragraph = cell.Elements<Paragraph>().FirstOrDefault();
            var paragraphProps = paragraph?.ParagraphProperties?.CloneNode(true);

            cell.RemoveAllChildren<Paragraph>();

            var p = new Paragraph();

            if (paragraphProps != null)
                p.Append(paragraphProps.CloneNode(true));
            p.Append(
                new Run(
                    new Text(label) { Space = SpaceProcessingModeValues.Preserve }
                )
            );
            p.Append(
                new Run(
                    new RunProperties(new Underline { Val = UnderlineValues.Single }),
                    new Text(value ?? "") { Space = SpaceProcessingModeValues.Preserve }
                )
            );

            cell.Append(p);
        }
        private static TableRow CreateScrapRow(TableRow templateRow)
        {
            var row = (TableRow)templateRow.CloneNode(true);
            var cells = row.Elements<TableCell>().ToList();

            if (cells.Count == 0)
                throw new InvalidOperationException("Шаблонний рядок таблиці не містить клітинок.");

            for (int i = cells.Count - 1; i >= 1; i--)
            {
                cells[i].Remove();
            }

            var firstCell = row.Elements<TableCell>().First();

            var tcPr = firstCell.GetFirstChild<TableCellProperties>();
            if (tcPr == null)
            {
                tcPr = new TableCellProperties();
                firstCell.PrependChild(tcPr);
            }

            tcPr.GridSpan = new GridSpan() { Val = cells.Count };

            firstCell.RemoveAllChildren<Paragraph>();
            firstCell.Append(
                new Paragraph(
                    new ParagraphProperties(
                        new Justification() { Val = JustificationValues.Center }
                    ),
                    new Run(
                        new RunProperties(
                            new Bold(),
                            new Caps()
                        ),
                        new Text("УТИЛЬ")
                    )
                )
            );

            return row;
        }
        private static void ReplaceBackgroundTyreNumber(WordprocessingDocument document, string tyreNumber)
        {
            var texts = document.MainDocumentPart!
                .Document
                .Descendants<Text>()
                .ToList();

            foreach (var text in texts)
            {
                if (string.IsNullOrWhiteSpace(text.Text))
                    continue;

                if (text.Text.Contains("шина"))
                {
                    text.Text = text.Text.Replace("шина", tyreNumber);
                }
            }
        }
        private static string FormatDate(DateTime? date)
        {
            return date?.ToString("dd.MM.yyyy") ?? "";
        }
        private static string FormatMileage(double? value)
        {
            return value?.ToString("0.0").Replace('.', ',') ?? "";
        }
    }
}