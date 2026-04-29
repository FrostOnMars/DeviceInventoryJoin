using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using ClosedXML.Excel;

namespace DeviceInventoryJoin
{
    internal partial class Program
    {
        static void Main(string[] args)
        {
            var filePath = @"C:\Users\document\FilePath.xlsx";

            // Input sheet
            var inventorySheetName = "DeviceInventory 4-29";
            var usersSheetName = "Users";

            // Output sheet 
            var outputSheetName = "Joined";

            Console.WriteLine("Opening workbook...");
            using var wb = new XLWorkbook(filePath);

            var inventoryWs = wb.Worksheet(inventorySheetName);
            var usersWs = wb.Worksheet(usersSheetName);

            Console.WriteLine("Building Users lookup...");
            var usersLookup = BuildUsersLookup(usersWs);

            Console.WriteLine("Creating output sheet...");
            CreateJoinedSheet(wb, inventoryWs, usersLookup, outputSheetName);

            Console.WriteLine("Saving workbook...");
            wb.Save();

            Console.WriteLine("Done. Sheet created: " + outputSheetName);
        }

        /// <summary>
        /// Reads the Users sheet and builds a lookup by normalized displayName.
        /// </summary>
        private static Dictionary<string, (string Department, string JobTitle)> BuildUsersLookup(IXLWorksheet usersWs)
        {
            // Find header columns by name
            var headerRow = usersWs.FirstRowUsed();
            var colDisplayName = FindColumnIndex(headerRow, "displayName");
            var colDepartment = FindColumnIndex(headerRow, "department");
            var colJobTitle = FindColumnIndex(headerRow, "jobTitle");

            var lookup = new Dictionary<string, (string Department, string JobTitle)>(StringComparer.OrdinalIgnoreCase);

            // Data begins after header row
            foreach (var row in usersWs.RowsUsed().Skip(1))
            {
                var displayName = row.Cell(colDisplayName).GetString();
                if (string.IsNullOrWhiteSpace(displayName))
                    continue;

                var key = NormalizeKey(displayName);

                var department = row.Cell(colDepartment).GetString();
                var jobTitle = row.Cell(colJobTitle).GetString();

                lookup[key] = (department, jobTitle);
            }

            return lookup;
        }

        /// <summary>
        /// Creates (or recreates) an output sheet where inventory rows are copied and department/jobTitle appended.
        /// </summary>
        private static void CreateJoinedSheet(
            XLWorkbook wb,
            IXLWorksheet inventoryWs,
            Dictionary<string, (string Department, string JobTitle)> usersLookup,
            string outputSheetName)
        {
            // Delete existing output sheet if it exists
            var existing = wb.Worksheets.FirstOrDefault(ws => ws.Name.Equals(outputSheetName, StringComparison.OrdinalIgnoreCase));
            if (existing != null)
                wb.Worksheets.Delete(existing.Name);

            var outputWs = wb.AddWorksheet(outputSheetName);

            // Identify inventory headers
            var invHeaderRow = inventoryWs.FirstRowUsed();
            var invLastCol = invHeaderRow.LastCellUsed().Address.ColumnNumber;

            // Find displayName column in inventory
            var invColDisplayName = FindColumnIndex(invHeaderRow, "displayName");

            // Copy headers
            for (var c = 1; c <= invLastCol; c++)
            {
                outputWs.Cell(1, c).Value = invHeaderRow.Cell(c).Value;
            }

            // Append new headers
            var outColDepartment = invLastCol + 1;
            var outColJobTitle = invLastCol + 2;

            outputWs.Cell(1, outColDepartment).Value = "department";
            outputWs.Cell(1, outColJobTitle).Value = "jobTitle";

            // Copy inventory rows + joined columns
            var outRow = 2;
            foreach (var invRow in inventoryWs.RowsUsed().Skip(1))
            {
                // Copy inventory row cells
                for (var c = 1; c <= invLastCol; c++)
                    outputWs.Cell(outRow, c).Value = invRow.Cell(c).Value;

                // Join lookup
                var displayName = invRow.Cell(invColDisplayName).GetString();
                var key = NormalizeKey(displayName);

                if (!string.IsNullOrWhiteSpace(key) && usersLookup.TryGetValue(key, out var userData))
                {
                    outputWs.Cell(outRow, outColDepartment).Value = userData.Department;
                    outputWs.Cell(outRow, outColJobTitle).Value = userData.JobTitle;
                }
                else
                {
                    // Leave blank if not found
                    outputWs.Cell(outRow, outColDepartment).Value = "";
                    outputWs.Cell(outRow, outColJobTitle).Value = "";
                }

                outRow++;
            }

            FormatColumnsAndFreezeRows(outputWs);
        }

        private static void FormatColumnsAndFreezeRows(IXLWorksheet outputWs)
        {
            outputWs.Columns().AdjustToContents();
            outputWs.RangeUsed().SetAutoFilter();
            outputWs.SheetView.FreezeRows(1);
        }

        /// <summary>
        /// Finds a column index in a header row by matching the header text (case-insensitive).
        /// </summary>
        private static int FindColumnIndex(IXLRow headerRow, string headerName)
        {
            foreach (var cell in headerRow.CellsUsed())
            {
                var text = cell.GetString().Trim();
                if (text.Equals(headerName, StringComparison.OrdinalIgnoreCase))
                    return cell.Address.ColumnNumber;
            }

            throw new InvalidOperationException($"Could not find required column '{headerName}' in header row.");
        }

        /// <summary>
        /// Normalizes displayName for reliable matching (trim, collapse whitespace).
        /// </summary>
        private static string NormalizeKey(string input)
        {
            if (string.IsNullOrWhiteSpace(input))
                return "";

            // Trim and collapse multiple spaces into one
            var trimmed = input.Trim();
            return TrimAndCollapseSpaces().Replace(trimmed, " ");
        }

        [GeneratedRegex(@"\s+")]
        private static partial Regex TrimAndCollapseSpaces();
    }
}