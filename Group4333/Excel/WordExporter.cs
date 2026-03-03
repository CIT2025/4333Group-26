using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Group4333.Models;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Group4333.Excel
{
    class WordExporter
    {
        public void ExportToFile(Dictionary<string, List<Service>> groupedServices, string filePath)
        {
            using (WordprocessingDocument wordDocument = WordprocessingDocument.Create(filePath, WordprocessingDocumentType.Document))
            {
                MainDocumentPart mainPart = wordDocument.AddMainDocumentPart();
                mainPart.Document = new Document();
                Body body = mainPart.Document.AppendChild(new Body());

                Paragraph titlePara = body.AppendChild(new Paragraph());
                Run titleRun = titlePara.AppendChild(new Run());
                titleRun.AppendChild(new Text("Отчет по услугам"));
                titleRun.RunProperties = new RunProperties();
                titleRun.RunProperties.AppendChild(new Bold());
                titleRun.RunProperties.AppendChild(new FontSize() { Val = "32" });

                body.AppendChild(new Paragraph());

                int pageCounter = 1;
                foreach (var group in groupedServices)
                {
                    if (pageCounter > 1)
                    {
                        body.AppendChild(new Paragraph(new Run(new Break() { Type = BreakValues.Page })));
                    }

                    Paragraph categoryPara = body.AppendChild(new Paragraph());
                    Run categoryRun = categoryPara.AppendChild(new Run());
                    categoryRun.AppendChild(new Text($"Категория: {group.Key}"));
                    categoryRun.RunProperties = new RunProperties();
                    categoryRun.RunProperties.AppendChild(new Bold());
                    categoryRun.RunProperties.AppendChild(new FontSize() { Val = "28" });

                    body.AppendChild(new Paragraph());

                    Table table = new Table();

                    TableProperties tableProperties = new TableProperties();
                    TableBorders borders = new TableBorders(
                        new TopBorder() { Val = BorderValues.Single, Size = 1 },
                        new BottomBorder() { Val = BorderValues.Single, Size = 1 },
                        new LeftBorder() { Val = BorderValues.Single, Size = 1 },
                        new RightBorder() { Val = BorderValues.Single, Size = 1 },
                        new InsideHorizontalBorder() { Val = BorderValues.Single, Size = 1 },
                        new InsideVerticalBorder() { Val = BorderValues.Single, Size = 1 }
                    );
                    tableProperties.AppendChild(borders);
                    table.AppendChild(tableProperties);

                    TableRow headerRow = new TableRow();

                    AddCell(headerRow, "ID", true);
                    AddCell(headerRow, "Название услуги", true);
                    AddCell(headerRow, "Стоимость (руб)", true);

                    table.AppendChild(headerRow);

                    foreach (var service in group.Value.OrderBy(s => s.Price))
                    {
                        TableRow dataRow = new TableRow();

                        AddCell(dataRow, service.Id.ToString(), false);
                        AddCell(dataRow, service.Name, false);
                        AddCell(dataRow, service.Price.ToString("F2"), false);

                        table.AppendChild(dataRow);
                    }

                    TableRow totalRow = new TableRow();
                    AddCell(totalRow, "Итого:", true);
                    AddCell(totalRow, $"{group.Value.Count} услуг", true);
                    AddCell(totalRow, $"{group.Value.Sum(s => s.Price):F2} руб.", true);

                    table.AppendChild(totalRow);

                    body.AppendChild(table);
                    body.AppendChild(new Paragraph()); // Пустая строка после таблицы

                    pageCounter++;
                }
            }
        }

        private void AddCell(TableRow row, string text, bool isHeader)
        {
            TableCell cell = new TableCell();
            cell.AppendChild(new Paragraph(new Run(new Text(text))));

            cell.TableCellProperties = new TableCellProperties();
            cell.TableCellProperties.AppendChild(new TableCellWidth() { Width = "2000" });

            if (isHeader)
            {
                cell.TableCellProperties.AppendChild(new TableCellBorders(
                    new TopBorder() { Val = BorderValues.Single, Size = 2 },
                    new BottomBorder() { Val = BorderValues.Single, Size = 2 },
                    new LeftBorder() { Val = BorderValues.Single, Size = 2 },
                    new RightBorder() { Val = BorderValues.Single, Size = 2 }
                ));

                cell.Descendants<Run>().First().RunProperties = new RunProperties();
                cell.Descendants<Run>().First().RunProperties.AppendChild(new Bold());
            }

            row.AppendChild(cell);
        }
    }
}
