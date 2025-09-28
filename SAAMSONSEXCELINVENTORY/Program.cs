using System;
using System.IO;
using System.Linq;
using ClosedXML.Excel;
using SAAMSONSEXCELINVENTORY;

namespace SAAMSONSEXCELINVENTORY
{
    class Program
    {
        static void Main(string[] args)
        {
            // Adjust as needed
            string path = @"C:\Users\saams\Downloads\ToBeCopied";
            string[] files = Directory.GetFiles(path, "*.xlsx");

            foreach (var file in files)
            {
                try
                {
                    using (var wb = new XLWorkbook(file))
                    {
                        // Expect "Sheet1" and dates in Column A (1-based)
                        if (!wb.Worksheets.TryGetWorksheet("Sheet1", out var ws))
                        {
                            Console.WriteLine($"[i] Sheet 'Sheet1' not found in {Path.GetFileName(file)}. Skipping.");
                            continue;
                        }

                        var used = ws.RangeUsed();
                        if (used == null)
                        {
                            wb.Save();
                            continue;
                        }

                        int lastRow = used.LastRow().RowNumber();

                        for (int r = 2; r <= lastRow; r++) // assume row 1 is header
                        {
                            var cell = ws.Cell(r, 1);
                            string raw = cell.GetString();
                            if (string.IsNullOrWhiteSpace(raw))
                                continue;

                            // 1) Remove any existing "dl" (case-insensitive), trim spaces
                            string cleaned = raw.Replace("dl", "", StringComparison.OrdinalIgnoreCase).Trim();

                            // 2) Determine delimiter and split (support "/" or "-")
                            char delim = cleaned.Contains('/') ? '/' :
                                         cleaned.Contains('-') ? '-' : '\0';

                            if (delim == '\0')
                                continue; // not a recognizable date string

                            var parts = cleaned.Split(delim);
                            if (parts.Length < 3)
                                continue; // not in d/m/y form

                            // Normalize and parse day & month (allow 1 or 2 digits)
                            if (!TryParseTwoDigit(parts[0], out int day) || !TryParseTwoDigit(parts[1], out int month))
                                continue;

                            string year = parts[2].Trim(); // keep year as-is

                            // 3) Apply rule:
                            //    - If day >= 13 => leave unchanged, just append dl
                            //    - If day <= 12 => swap day and month, then append dl
                            string result;
                            if (day >= 13)
                            {
                                // Keep original order/formatting (except we may zero-pad for safety)
                                result = $"{Pad2(parts[0])}{delim}{Pad2(parts[1])}{delim}{year}dl";
                            }
                            else
                            {
                                // Swap day <-> month
                                result = $"{Pad2(parts[1])}{delim}{Pad2(parts[0])}{delim}{year}dl";
                            }

                            cell.Value = result;
                        }

                        wb.Save();
                        Console.WriteLine($"[✓] Processed: {Path.GetFileName(file)}");
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"[!] Error on {Path.GetFileName(file)}: {ex.Message}");
                }
            }

            Console.WriteLine("Done.");
        }

        // Helpers
        private static bool TryParseTwoDigit(string s, out int val)
        {
            s = s.Trim();
            // allow "9" or "09" etc.
            return int.TryParse(s, out val) && val >= 0 && val <= 99;
        }

        private static string Pad2(string s)
        {
            s = s.Trim();
            if (int.TryParse(s, out int v))
                return v.ToString("00");
            return s; // fallback
        }
    }

    internal static class WorksheetExtensions
    {
        public static bool TryGetWorksheet(this IXLWorksheets sheets, string name, out IXLWorksheet ws)
        {
            if (sheets.TryGetWorksheet(name, out ws))
                return true;
            ws = null!;
            return false;
        }
    }
}
