using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;

using Autodesk.Revit.DB;

using ClosedXML.Excel;

namespace RevitExportSpecExcel.Models {
    internal class ScheduleExporter : IScheduleExporter {
        private readonly RevitRepository _revitRepository;

        public ScheduleExporter(RevitRepository revitRepository) {
            _revitRepository = revitRepository;
        }

        public void ExportSchedules(
            DirectoryInfo targetDirectory,
            IReadOnlyList<ViewSchedule> schedules,
            bool saveAllInOneFile) {

            if(targetDirectory is null) { throw new ArgumentNullException(nameof(targetDirectory)); }
            if(schedules is null || schedules.Count == 0) { return; }

            if(saveAllInOneFile) {
                using var workbook = new XLWorkbook();
                foreach(ViewSchedule schedule in schedules) {
                    string sheetName = CleanSheetName(schedule.Name);
                    var worksheet = workbook.Worksheets.Add(sheetName);
                    WriteScheduleToWorksheet(schedule, worksheet);
                    worksheet.Columns().AdjustToContents();
                }

                string fileName = CleanFileName(schedules.First().Name) + ".xlsx";
                string path = GetNonConflictingPath(targetDirectory.FullName, fileName);
                workbook.SaveAs(path);
            } else {
                foreach(ViewSchedule schedule in schedules) {
                    using var workbook = new XLWorkbook();
                    string sheetName = CleanSheetName(schedule.Name);
                    var worksheet = workbook.Worksheets.Add(sheetName);
                    WriteScheduleToWorksheet(schedule, worksheet);
                    worksheet.Columns().AdjustToContents();

                    string fileName = CleanFileName(schedule.Name) + ".xlsx";
                    string path = GetNonConflictingPath(targetDirectory.FullName, fileName);
                    workbook.SaveAs(path);
                }
            }
        }

        private void WriteScheduleToWorksheet(ViewSchedule schedule, IXLWorksheet worksheet) {
            TableData tableData = schedule.GetTableData();

            AlignColumns(tableData, worksheet);
            int currentRow = 1;
            WriteSection(SectionType.Header, schedule, tableData, worksheet, ref currentRow);
            WriteSection(SectionType.Body, schedule, tableData, worksheet, ref currentRow);
        }

        private void AlignColumns(TableData tableData, IXLWorksheet worksheet) {
            TableSectionData body = tableData.GetSectionData(SectionType.Body);
            int columns = body.NumberOfColumns;
            for(int colIdx = 0; colIdx < columns; colIdx++) {
                double columnWidth = body.GetColumnWidthInPixels(colIdx) / 6d;
                worksheet.Column(colIdx + 1).Width = columnWidth;
            }
        }

        // reserved
        private int GetSectionRowCount(TableData tableData, SectionType sectionType) {
            TableSectionData section = tableData.GetSectionData(sectionType);
            return section.NumberOfRows;
        }

        private void WriteSection(
            SectionType sectionType,
            ViewSchedule schedule,
            TableData tableData,
            IXLWorksheet worksheet,
            ref int varRow) {

            TableSectionData section = tableData.GetSectionData(sectionType);
            int numberOfRows = section.NumberOfRows;
            int numberOfColumns = section.NumberOfColumns;
            int firstRow = section.FirstRowNumber;
            int firstColumn = section.FirstColumnNumber;

            int currentRow = varRow == 0 ? 1 : varRow;
            int currentColumn;

            for(int rowNumber = firstRow; rowNumber < firstRow + numberOfRows; rowNumber++) {
                double rowHeight = section.GetRowHeightInPixels(rowNumber);
                worksheet.Row(currentRow).Height = rowHeight;
                currentColumn = 1;
                for(int columnNumber = firstColumn; columnNumber < firstColumn + numberOfColumns; columnNumber++) {
                    ExportCell(rowNumber, columnNumber, sectionType, schedule, tableData, worksheet, currentRow, currentColumn);
                    currentColumn++;
                }
                currentRow++;
            }

            varRow = currentRow;
        }

        private void ExportCell(
            int row,
            int column,
            SectionType sectionType,
            ViewSchedule schedule,
            TableData tableData,
            IXLWorksheet worksheet,
            int currentRow,
            int currentColumn) {

            TableSectionData section = tableData.GetSectionData(sectionType);
            TableMergedCell mergedCell = section.GetMergedCell(row, column);
            if(row == mergedCell.Top && column == mergedCell.Left) {
                string cellText = schedule.GetCellText(sectionType, row, column) ?? string.Empty;
                TableCellStyle cellStyle = section.GetTableCellStyle(row, column);
                var excelCell = worksheet.Cell(currentRow, currentColumn);

                if(TryParseNumeric(cellText, out double numericValue, out string numberFormat)) {
                    excelCell.Value = numericValue;
                    if(!string.IsNullOrEmpty(numberFormat)) {
                        excelCell.Style.NumberFormat.Format = numberFormat;
                    }
                } else {
                    excelCell.Value = cellText;
                }

                excelCell.Style.Font.Bold = cellStyle.IsFontBold;
                excelCell.Style.Font.Italic = cellStyle.IsFontItalic;
                //excelCell.Style.Font.Underline = cellStyle.IsFontUnderline;
                excelCell.Style.Font.FontSize = cellStyle.TextSize;
                excelCell.Style.Font.FontName = cellStyle.FontName;
                excelCell.Style.Alignment.WrapText = true;

                switch(cellStyle.FontHorizontalAlignment) {
                    case HorizontalAlignmentStyle.Center:
                        excelCell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                        break;
                    case HorizontalAlignmentStyle.Left:
                        excelCell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;
                        break;
                    default:
                        excelCell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Right;
                        break;
                }

                switch(cellStyle.FontVerticalAlignment) {
                    case VerticalAlignmentStyle.Top:
                        excelCell.Style.Alignment.Vertical = XLAlignmentVerticalValues.Top;
                        break;
                    case VerticalAlignmentStyle.Middle:
                        excelCell.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
                        break;
                    default:
                        excelCell.Style.Alignment.Vertical = XLAlignmentVerticalValues.Bottom;
                        break;
                }

                int rowRange = mergedCell.Bottom - row;
                int columnRange = mergedCell.Right - column;
                if(rowRange > 0 || columnRange > 0) {
                    worksheet.Range(currentRow, currentColumn, currentRow + rowRange, currentColumn + columnRange).Merge();
                }
            }
        }

        private static bool TryParseNumeric(string text, out double value, out string numberFormat) {
            value = default;
            numberFormat = null;

            if(string.IsNullOrWhiteSpace(text)) { return false; }

            var parts = text.Split(',');
            if(parts.Length <= 2 && parts.All(p => p.All(char.IsDigit))) {
                string invariant = string.Join(".", parts);
                if(double.TryParse(invariant, NumberStyles.Any, CultureInfo.InvariantCulture, out value)) {
                    numberFormat = parts.Length == 1 ? "0" : "0." + new string('0', parts[1].Length);
                    return true;
                }
            }
            return false;
        }

        private static string CleanSheetName(string name) {
            return CleanFileName(name).Trim();
        }

        private static string CleanFileName(string name) {
            char[] invalid = new[] {'/', '\\', ':', '*', '<', '>', '|'};
            foreach(char c in invalid) {
                name = string.Join(string.Empty, name.Split(c));
            }
            return name;
        }

        private static string GetNonConflictingPath(string directory, string fileName) {
            string path = Path.Combine(directory, fileName);
            if(!File.Exists(path)) { return path; }

            string name = Path.GetFileNameWithoutExtension(fileName);
            string ext = Path.GetExtension(fileName);
            int index = 1;
            while(true) {
                string candidate = Path.Combine(directory, $"{name}-{index}{ext}");
                if(!File.Exists(candidate)) {
                    return candidate;
                }
                index++;
            }
        }
    }
}


