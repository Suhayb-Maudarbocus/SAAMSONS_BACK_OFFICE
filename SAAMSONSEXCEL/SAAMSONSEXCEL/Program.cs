using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using ClosedXML.Excel;

namespace ExcelFileOpener_NoInterop
{
    class Program
    {
        static void Main(string[] args)
        {
            string path = @"C:\Users\saams\Downloads\ToBeCopied";
            string[] files = Directory.GetFiles(path, "*.xlsx");

            // Set your desired starting input date here
            DateTime inputDate = new DateTime(2025, 7, 25);

            int totalRowCount = 0;
            DateTime? latestExtractedDate = null;

            // Pass 1: get total rows and latest extracted date
            foreach (var file in files)
            {
                using (var wb = new XLWorkbook(file))
                {
                    var ws = wb.Worksheet("Sheet1");
                    var usedRange = ws.RangeUsed();
                    if (usedRange == null) continue;

                    int rowCount = usedRange.RowCount(); // includes header row
                    // Your sheet seems to have headers, so data starts at row 2
                    int dataRows = Math.Max(0, rowCount - 1);
                    totalRowCount += dataRows;

                    for (int i = 2; i <= rowCount; i++)
                    {
                        var raw = ws.Cell(i, 1).GetString(); // Column A
                        if (string.IsNullOrWhiteSpace(raw)) continue;

                        // Remove "dl"
                        string dateStr = raw.Replace("dl", "").Trim();

                        // Try parse dd/MM/yyyy first; if needed, try MM/dd/yyyy
                        if (!DateTime.TryParseExact(dateStr, "dd/MM/yyyy", CultureInfo.InvariantCulture, DateTimeStyles.None, out DateTime extracted))
                        {
                            if (!DateTime.TryParseExact(dateStr, "MM/dd/yyyy", CultureInfo.InvariantCulture, DateTimeStyles.None, out extracted))
                            {
                                continue; // skip unparsable
                            }
                        }

                        if (latestExtractedDate == null || extracted > latestExtractedDate)
                            latestExtractedDate = extracted;
                    }
                }
            }

            if (latestExtractedDate == null)
            {
                Console.WriteLine("No valid extracted dates found.");
                return;
            }

            // Build working dates from inputDate up to AND INCLUDING latestExtractedDate, skipping Sundays
            var workingDates = BuildWorkingDates(inputDate, latestExtractedDate.Value);
            if (workingDates.Count == 0)
            {
                Console.WriteLine("No working days in the date range.");
                return;
            }

            // Split rows across available working days
            int avgRowsPerDay = (int)Math.Ceiling((double)totalRowCount / workingDates.Count);

            Console.WriteLine($"Total rows (all files, excluding header): {totalRowCount}");
            Console.WriteLine($"Working days available: {workingDates.Count}");
            Console.WriteLine($"Rows per day (ceil): {avgRowsPerDay}");

            // Pass 2: assign dates in order, capped by workingDates
            int globalAssigned = 0;
            int dateIndex = 0;

            foreach (var file in files)
            {
                using (var wb = new XLWorkbook(file))
                {
                    var ws = wb.Worksheet("Sheet1");
                    var usedRange = ws.RangeUsed();
                    if (usedRange == null)
                    {
                        wb.Save();
                        continue;
                    }

                    int lastRow = usedRange.LastRow().RowNumber();
                    for (int r = 2; r <= lastRow; r++) // start at row 2
                    {
                        if (dateIndex >= workingDates.Count)
                            break; // DO NOT exceed extracted date range

                        DateTime assignDate = workingDates[dateIndex];
                        ws.Cell(r, 1).Value = assignDate.ToString("dd/MM/yyyy") + "dl";

                        globalAssigned++;
                        if (globalAssigned % avgRowsPerDay == 0)
                            dateIndex++;
                    }

                    wb.Save();
                }

                if (dateIndex >= workingDates.Count)
                    break; // no more dates to assign
            }

            Console.WriteLine("Done.");
        }

        static List<DateTime> BuildWorkingDates(DateTime start, DateTime end)
        {
            var dates = new List<DateTime>();
            var cur = start.Date;
            var last = end.Date;
            while (cur <= last)
            {
                if (cur.DayOfWeek != DayOfWeek.Sunday)
                    dates.Add(cur);

                cur = cur.AddDays(1);
            }
            return dates;
        }
    }
}
