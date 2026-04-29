using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using ClosedXML.Excel;

namespace DeviceInventoryJoin
{
    internal partial class Program
    {
        static void Main()
        {
            // ==========================
            // CONFIG (edit this section to match your specific sheet setup)
            // ==========================
            var config = new JoinConfig
            {
                FilePath = @"C:\Users\document\FilePath.xlsx",

                // Input sheets for joining
                LeftSheetName = "DeviceInventory 4-29", 
                RightSheetName = "Users",                   

                // Output sheet 
                OutputSheetName = "Joined",   
                OverwriteOutputSheet = true,

                // Join keys (headers in each sheet)
                InventoryJoinKeyHeader = "displayName",    // Change these values to match your desired key
                UsersJoinKeyHeader = "displayName",

                // Columns to bring from the Right sheet into the Left sheet's data for the Join
                // Key = Users column header, Value = Output column header (can be the same or renamed)
                ColumnsToBringOver =
                [
                    new BringOverColumn(UsersHeader: "department", OutputHeader: "department"),
                    new BringOverColumn(UsersHeader: "jobTitle", OutputHeader: "jobTitle")
                ],
            };

            using var wb = OpenAndLoadWorksheet(config, out var inventoryWs, out var usersWs);

            Console.WriteLine("Building Users lookup...");
            var usersLookup = BuildUsersLookup(usersWs, config);

            Console.WriteLine("Creating output sheet...");
            CreateJoinedSheet(wb, inventoryWs, usersLookup, config);

            Console.WriteLine("Saving workbook...");
            wb.Save();

            Console.WriteLine($"Done. Sheet created: {config.OutputSheetName}");
        }

        private static XLWorkbook OpenAndLoadWorksheet(JoinConfig config, out IXLWorksheet inventoryWs,
            out IXLWorksheet usersWs)
        {
            XLWorkbook? wb = null;
            try
            {
                Console.WriteLine("Opening workbook...");
                wb = new XLWorkbook(config.FilePath);

                inventoryWs = wb.Worksheet(config.LeftSheetName);
                usersWs = wb.Worksheet(config.RightSheetName);
                return wb;
            }
            catch
            {
                wb?.Dispose();
                throw;
            }
        }

        /// <summary>
        /// Users lookup:
        /// Key = normalized join key (e.g., displayName)
        /// Value = dictionary of (usersHeader -> value) for each column we want to bring over
        /// </summary>
        private static Dictionary<string, Dictionary<string, string>> BuildUsersLookup(IXLWorksheet usersWs, JoinConfig config)
        {
            var headerRow = usersWs.FirstRowUsed();

            var usersKeyCol = FindColumnIndex(headerRow, config.UsersJoinKeyHeader);

            // Pre-resolve the column indices for all bring-over columns (fast + validates headers exist)
            var bringOverColIndices = config.ColumnsToBringOver.ToDictionary(
                c => c.UsersHeader,
                c => FindColumnIndex(headerRow, c.UsersHeader),
                StringComparer.OrdinalIgnoreCase
            );

            var lookup = new Dictionary<string, Dictionary<string, string>>(StringComparer.OrdinalIgnoreCase);

            foreach (var row in usersWs.RowsUsed().Skip(1))
            {
                var rawKey = row.Cell(usersKeyCol).GetString();
                if (string.IsNullOrWhiteSpace(rawKey))
                    continue;

                var key = NormalizeKey(rawKey);

                var values = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                foreach (var kvp in bringOverColIndices)
                {
                    var usersHeader = kvp.Key;
                    var colIndex = kvp.Value;

                    values[usersHeader] = row.Cell(colIndex).GetString();
                }

                // Current behavior: last-in wins if duplicate keys exist
                lookup[key] = values;
            }

            return lookup;
        }

        private static void CreateJoinedSheet(
            XLWorkbook wb,
            IXLWorksheet inventoryWs,
            Dictionary<string, Dictionary<string, string>> usersLookup,
            JoinConfig config)
        {
            if (config.OverwriteOutputSheet)
            {
                var existing = wb.Worksheets.FirstOrDefault(ws =>
                    ws.Name.Equals(config.OutputSheetName, StringComparison.OrdinalIgnoreCase));

                if (existing != null)
                    wb.Worksheets.Delete(existing.Name);
            }

            var outputWs = wb.AddWorksheet(config.OutputSheetName);

            var invHeaderRow = inventoryWs.FirstRowUsed();
            var invLastCol = invHeaderRow.LastCellUsed().Address.ColumnNumber;

            var invKeyCol = FindColumnIndex(invHeaderRow, config.InventoryJoinKeyHeader);

            // 1) Copy inventory headers
            for (var c = 1; c <= invLastCol; c++)
                outputWs.Cell(1, c).Value = invHeaderRow.Cell(c).Value;

            // 2) Append bring-over headers
            var outputColMap = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            var nextCol = invLastCol + 1;

            foreach (var bringOver in config.ColumnsToBringOver)
            {
                outputWs.Cell(1, nextCol).Value = bringOver.OutputHeader;
                outputColMap[bringOver.UsersHeader] = nextCol;
                nextCol++;
            }

            // 3) Copy inventory rows + join values
            var outRow = 2;
            foreach (var invRow in inventoryWs.RowsUsed().Skip(1))
            {
                // Copy inventory cells
                for (var c = 1; c <= invLastCol; c++)
                    outputWs.Cell(outRow, c).Value = invRow.Cell(c).Value;

                // Join
                var rawKey = invRow.Cell(invKeyCol).GetString();
                var key = NormalizeKey(rawKey);

                if (!string.IsNullOrWhiteSpace(key) && usersLookup.TryGetValue(key, out var userFields))
                {
                    foreach (var bringOver in config.ColumnsToBringOver)
                    {
                        var usersHeader = bringOver.UsersHeader;
                        var outCol = outputColMap[usersHeader];

                        userFields.TryGetValue(usersHeader, out var value);
                        outputWs.Cell(outRow, outCol).Value = value ?? "";
                    }

                }
                else
                {
                    // Not found: leave bring-over columns blank
                    foreach (var bringOver in config.ColumnsToBringOver)
                    {
                        var outCol = outputColMap[bringOver.UsersHeader];
                        outputWs.Cell(outRow, outCol).Value = "";
                    }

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

        private static string NormalizeKey(string input)
        {
            if (string.IsNullOrWhiteSpace(input))
                return "";

            var trimmed = input.Trim();

            // Collapse whitespace runs into one space
            // Example: "  Abigail   Valdez " -> "Abigail Valdez"
            return CollapseWhitespaceRegex().Replace(trimmed, " ");
        }

        [GeneratedRegex(@"\s+")]
        public static partial Regex CollapseWhitespaceRegex();
    }

    internal sealed class JoinConfig
    {
        public string FilePath { get; init; } = "";

        public string LeftSheetName { get; init; } = "";
        public string RightSheetName { get; init; } = "";

        public string OutputSheetName { get; init; } = "Joined";
        public bool OverwriteOutputSheet { get; init; } = true;

        public string InventoryJoinKeyHeader { get; init; } = "displayName";
        public string UsersJoinKeyHeader { get; init; } = "displayName";

        public List<BringOverColumn> ColumnsToBringOver { get; init; } = [];

    }

    internal readonly record struct BringOverColumn(string UsersHeader, string OutputHeader);
}
