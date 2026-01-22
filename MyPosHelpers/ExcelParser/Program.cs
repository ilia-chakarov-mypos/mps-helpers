using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace ExcelParser
{
    internal class Program
    {
        static void Main(string[] args)
        {
            string filename = @"C:\Users\ilia.chakarov\Documents\SVETLIO\Rentals push messages phase 3 DONE (1).xlsx";
            string exportFolderRoot = @"C:\Users\ilia.chakarov\Documents\SVETLIO\exports\";

            using (SpreadsheetDocument spreadSheet = SpreadsheetDocument.Open(filename, false))
            {
                WorkbookPart workbookPart = spreadSheet.WorkbookPart;
                
                var sheetWithPushes = workbookPart.Workbook.Sheets.Elements<Sheet>().First(s => s.Name == "Лист1");

                var worksheetPart = (WorksheetPart)workbookPart.GetPartById(sheetWithPushes.Id!);

                var sheetData = worksheetPart.Worksheet.GetFirstChild<SheetData>();

                var sharedStrings = workbookPart.SharedStringTablePart?.SharedStringTable;

                var rows = sheetData.Elements<Row>().ToList();

                var headerRow = rows.First();

                var notificationTemplates = new List<NotificationTemplate>();

                foreach (var row in rows.Skip(1))
                {
                    var dto = new NotificationTemplate();

                    foreach(var cell in row.Elements<Cell>())
                    {
                        if(cell.CellReference!.Value.StartsWith("A"))
                            dto.Event = GetCellString(cell, sharedStrings!) ?? string.Empty;
                        else if (cell.CellReference!.Value.StartsWith("B"))
                            dto.TemplateKey = GetCellString(cell, sharedStrings!) ?? string.Empty;
                        else
                        {
                            var correspondingHeaderCell = headerRow.Elements<Cell>()
                                .First(c => c.CellReference!.Value == cell.CellReference!.Value.Replace(row.RowIndex.ToString(), "1"));

                            var headerVal = GetCellString(correspondingHeaderCell, sharedStrings!);

                            dto.Translations.Add(headerVal, GetCellString(cell, sharedStrings!) ?? string.Empty);
                        }

                    }
                    notificationTemplates.Add(dto);
                }

                foreach(var cell in headerRow.Elements<Cell>())
                {
                    if(!cell.CellReference!.Value.StartsWith("A") && !cell.CellReference!.Value.StartsWith("B"))
                    {
                        Countries.CountriesWithAbbreviation.TryGetValue(GetCellString(cell, sharedStrings!) ?? string.Empty, out var cC);
                        Directory.CreateDirectory(Path.Combine(exportFolderRoot, cC!.ToLower()));
                    }
                }

                foreach(var template in notificationTemplates)
                {
                    foreach(var translation in template.Translations)
                    {
                        Countries.CountriesWithAbbreviation.TryGetValue(translation.Key, out var cC);
                        var folderPath = Path.Combine(exportFolderRoot, cC!.ToLower());
                        var filePath = Path.Combine(folderPath, $"{template.TemplateKey}");
                        string translationModified = translation.Value.Replace("<", "<!--");
                        File.WriteAllText(filePath, translationModified);
                    }
                }

            }
        }

        static string? GetCellString(Cell cell, SharedStringTable sharedStringTable)
        {
            if(CellValues.SharedString == cell.DataType)
                return sharedStringTable.ElementAt(int.Parse(cell.CellValue!.Text)).InnerText;

            return null;
        }
    }
}
