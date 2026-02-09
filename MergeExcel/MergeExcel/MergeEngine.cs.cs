using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using ClosedXML.Excel;

namespace MergeExcelWpf
{
    public class MergeResult
    {
        public int BaseRowCount { get; set; }
        public int FillRowCount { get; set; }
        public int MatchedRows { get; set; }
        public int FilledCells { get; set; }
        public string OutputFile { get; set; } = "";
    }

    public static class MergeEngine
    {
        public static readonly string[] FillColumns = new[]
        {
            "管内水温","管外水温","管内压力","管外压力","舱内温度",
            "倾角","俯仰角","横滚角","航向角",
            "超声波测孔径","距离1","距离2","距离3","位移","机械测孔径",
            "振动X轴","振动Y轴","振动Z轴"
        };

        public const string TimeColName = "时间";

        private class BaseRow
        {
            public DateTime Time { get; set; }
            public object?[] Cells { get; set; } = Array.Empty<object?>();
        }

        private class FillRow
        {
            public DateTime Time { get; set; }
            public Dictionary<string, object?> Values { get; set; } = new();
        }

        public static MergeResult Run(
            List<string> baseFiles,
            List<string> fillFiles,
            string outFile,
            int maxDiffSec,
            Action<string>? log = null,
            Action<int>? progress = null,            // 0..100
            Func<bool>? isCancelRequested = null)
        {
            void Log(string s) => log?.Invoke(s);

            if (baseFiles.Count == 0) throw new ArgumentException("未选择工控机文件。");
            if (fillFiles.Count == 0) throw new ArgumentException("未选择随钻文件。");
            if (string.IsNullOrWhiteSpace(outFile)) throw new ArgumentException("未设置输出文件。");

            foreach (var f in baseFiles.Concat(fillFiles))
                if (!File.Exists(f)) throw new FileNotFoundException($"找不到文件: {f}");

            Log("1/5 读取工控机表头（并集）...");
            progress?.Invoke(5);

            var canonicalHeaders = BuildUnionHeaders(baseFiles);
            if (!canonicalHeaders.Contains(TimeColName))
                throw new InvalidOperationException("工控机文件缺少“时间”列。");

            var headerIndex = canonicalHeaders.Select((h, i) => (h, i)).ToDictionary(x => x.h, x => x.i);

            Log("2/5 读取工控机数据（主表）...");
            progress?.Invoke(15);

            var baseRows = ReadRowsAsBase(baseFiles, canonicalHeaders, headerIndex, isCancelRequested);
            if (baseRows.Count == 0) throw new InvalidOperationException("未读取到任何工控机数据行。");

            Log("3/5 读取随钻数据（填充表）...");
            progress?.Invoke(35);

            var fillRows = ReadRowsAsFill(fillFiles, FillColumns, isCancelRequested);

            Log("4/5 按时间最近邻补齐...");
            progress?.Invoke(60);

            var (matched, filled) = MergeByNearestTime(baseRows, fillRows, headerIndex, FillColumns, maxDiffSec, isCancelRequested);

            Log("5/5 输出合并结果...");
            progress?.Invoke(85);

            WriteOutput(outFile, canonicalHeaders, baseRows, headerIndex);

            progress?.Invoke(100);

            return new MergeResult
            {
                BaseRowCount = baseRows.Count,
                FillRowCount = fillRows.Count,
                MatchedRows = matched,
                FilledCells = filled,
                OutputFile = outFile
            };
        }

        private static List<string> BuildUnionHeaders(List<string> baseFiles)
        {
            var union = new List<string>();

            foreach (var file in baseFiles)
            {
                using var wb = new XLWorkbook(file);
                var ws = wb.Worksheets.First();

                var lastCol = ws.Row(1).LastCellUsed()?.Address.ColumnNumber ?? 0;
                if (lastCol == 0) continue;

                for (int c = 1; c <= lastCol; c++)
                {
                    var header = (ws.Cell(1, c).GetString() ?? "").Trim();
                    if (string.IsNullOrWhiteSpace(header)) continue;
                    if (!union.Contains(header)) union.Add(header);
                }
            }
            return union;
        }

        private static Dictionary<string, int> BuildHeaderToColumnMap(IXLWorksheet ws)
        {
            var map = new Dictionary<string, int>();
            var lastCol = ws.Row(1).LastCellUsed()?.Address.ColumnNumber ?? 0;

            for (int c = 1; c <= lastCol; c++)
            {
                var h = (ws.Cell(1, c).GetString() ?? "").Trim();
                if (string.IsNullOrWhiteSpace(h)) continue;
                if (!map.ContainsKey(h)) map[h] = c;
            }
            return map;
        }

        private static List<BaseRow> ReadRowsAsBase(
            List<string> baseFiles,
            List<string> canonicalHeaders,
            Dictionary<string, int> canonicalIndex,
            Func<bool>? isCancelRequested)
        {
            var rows = new List<BaseRow>();

            foreach (var file in baseFiles)
            {
                if (isCancelRequested?.Invoke() == true) break;

                using var wb = new XLWorkbook(file);
                var ws = wb.Worksheets.First();

                var map = BuildHeaderToColumnMap(ws);
                if (!map.TryGetValue(TimeColName, out var timeCol)) continue;

                var lastRow = ws.LastRowUsed()?.RowNumber() ?? 0;
                if (lastRow < 2) continue;

                for (int r = 2; r <= lastRow; r++)
                {
                    if (isCancelRequested?.Invoke() == true) return rows;

                    var timeCell = ws.Cell(r, timeCol);
                    if (!TryParseTime(timeCell, out var dt)) continue;

                    var br = new BaseRow
                    {
                        Time = dt,
                        Cells = new object?[canonicalHeaders.Count]
                    };

                    for (int i = 0; i < canonicalHeaders.Count; i++)
                    {
                        var h = canonicalHeaders[i];
                        if (!map.TryGetValue(h, out var col)) continue;
                        br.Cells[i] = ReadCellValue(ws.Cell(r, col));
                    }

                    br.Cells[canonicalIndex[TimeColName]] = dt;
                    rows.Add(br);
                }
            }

            rows.Sort((a, b) => a.Time.CompareTo(b.Time));
            return rows;
        }

        private static List<FillRow> ReadRowsAsFill(
            List<string> fillFiles,
            string[] fillColumns,
            Func<bool>? isCancelRequested)
        {
            var rows = new List<FillRow>();

            foreach (var file in fillFiles)
            {
                if (isCancelRequested?.Invoke() == true) break;

                using var wb = new XLWorkbook(file);
                var ws = wb.Worksheets.First();

                var map = BuildHeaderToColumnMap(ws);
                if (!map.TryGetValue(TimeColName, out var timeCol)) continue;

                var lastRow = ws.LastRowUsed()?.RowNumber() ?? 0;
                if (lastRow < 2) continue;

                for (int r = 2; r <= lastRow; r++)
                {
                    if (isCancelRequested?.Invoke() == true) return rows;

                    var timeCell = ws.Cell(r, timeCol);
                    if (!TryParseTime(timeCell, out var dt)) continue;

                    var fr = new FillRow { Time = dt };

                    foreach (var colName in fillColumns)
                    {
                        if (!map.TryGetValue(colName, out var col)) continue;
                        fr.Values[colName] = ReadCellValue(ws.Cell(r, col));
                    }

                    rows.Add(fr);
                }
            }

            rows.Sort((a, b) => a.Time.CompareTo(b.Time));
            return rows;
        }

        private static (int matchedRows, int filledCells) MergeByNearestTime(
            List<BaseRow> baseRows,
            List<FillRow> fillRows,
            Dictionary<string, int> canonicalIndex,
            string[] fillColumns,
            int maxDiffSec,
            Func<bool>? isCancelRequested)
        {
            if (fillRows.Count == 0) return (0, 0);

            int matched = 0;
            int filled = 0;

            int j = 0;
            for (int i = 0; i < baseRows.Count; i++)
            {
                if (isCancelRequested?.Invoke() == true) break;

                var bt = baseRows[i].Time;

                while (j < fillRows.Count && fillRows[j].Time < bt) j++;
                int best = GetNearestIndex(fillRows, bt, j);
                if (best < 0) continue;

                var diff = Math.Abs((fillRows[best].Time - bt).TotalSeconds);
                if (maxDiffSec > 0 && diff > maxDiffSec) continue;

                matched++;

                foreach (var colName in fillColumns)
                {
                    if (!canonicalIndex.TryGetValue(colName, out int idx)) continue;
                    var baseVal = baseRows[i].Cells[idx];
                    if (!IsEmptyForFill(baseVal)) continue;

                    fillRows[best].Values.TryGetValue(colName, out var fillVal);
                    if (IsEmptyForFill(fillVal)) continue;

                    baseRows[i].Cells[idx] = fillVal;
                    filled++;
                }
            }

            return (matched, filled);
        }

        private static int GetNearestIndex(List<FillRow> fillRows, DateTime target, int cursor)
        {
            if (fillRows.Count == 0) return -1;
            if (cursor <= 0) return 0;
            if (cursor >= fillRows.Count) return fillRows.Count - 1;

            int a = cursor - 1;
            int b = cursor;

            var da = Math.Abs((fillRows[a].Time - target).TotalSeconds);
            var db = Math.Abs((fillRows[b].Time - target).TotalSeconds);

            return da <= db ? a : b;
        }

        private static void WriteOutput(
            string outFile,
            List<string> headers,
            List<BaseRow> rows,
            Dictionary<string, int> canonicalIndex)
        {
            using var wb = new XLWorkbook();
            var ws = wb.Worksheets.Add("合并");

            for (int c = 0; c < headers.Count; c++)
                ws.Cell(1, c + 1).Value = headers[c];

            int timeIdx = canonicalIndex[TimeColName];

            for (int r = 0; r < rows.Count; r++)
            {
                var row = rows[r];
                for (int c = 0; c < headers.Count; c++)
                {
                    var cell = ws.Cell(r + 2, c + 1);
                    var val = row.Cells[c];

                    if (val is null)
                    {
                        cell.Clear();
                        continue;
                    }

                    if (c == timeIdx && val is DateTime dt)
                    {
                        cell.Value = dt;
                        cell.Style.DateFormat.Format = "yyyy-mm-dd hh:mm:ss";
                        continue;
                    }

                    // 关键：不要直接 cell.Value = object
                    SetCellValueSafe(cell, val);
                }
            }

            ws.Columns().AdjustToContents();
            wb.SaveAs(outFile);
        }

        private static void SetCellValueSafe(IXLCell cell, object val)
        {
            switch (val)
            {
                case DateTime dt:
                    cell.Value = dt;
                    break;
                case double d:
                    cell.Value = d;
                    break;
                case float f:
                    cell.Value = (double)f;
                    break;
                case int i:
                    cell.Value = i;
                    break;
                case long l:
                    cell.Value = l;
                    break;
                case bool b:
                    cell.Value = b;
                    break;
                case decimal dec:
                    cell.Value = (double)dec;
                    break;
                case string s:
                    cell.Value = s;
                    break;
                default:
                    cell.Value = val.ToString();
                    break;
            }
        }

        private static object? ReadCellValue(IXLCell cell)
        {
            if (cell.IsEmpty()) return null;

            return cell.DataType switch
            {
                XLDataType.DateTime => cell.GetDateTime(),
                XLDataType.Boolean => cell.GetBoolean(),
                XLDataType.Number => cell.GetDouble(),
                XLDataType.Text => cell.GetString(),
                _ => cell.Value.ToString()
            };
        }

        private static bool TryParseTime(IXLCell cell, out DateTime dt)
        {
            dt = default;
            if (cell.IsEmpty()) return false;

            if (cell.DataType == XLDataType.DateTime)
            {
                dt = cell.GetDateTime();
                return true;
            }

            if (cell.DataType == XLDataType.Number)
            {
                try
                {
                    dt = DateTime.FromOADate(cell.GetDouble());
                    return true;
                }
                catch { return false; }
            }

            var s = (cell.GetString() ?? "").Trim();
            if (string.IsNullOrWhiteSpace(s)) return false;

            var dot = s.IndexOf('.');
            if (dot >= 0) s = s.Substring(0, dot);

            s = s.Replace('T', ' ');

            string[] fmts =
            {
                "yyyy-MM-dd HH:mm:ss",
                "yyyy/MM/dd HH:mm:ss",
                "yyyy-MM-dd HH:mm",
                "yyyy/MM/dd HH:mm"
            };

            if (DateTime.TryParseExact(s, fmts, CultureInfo.InvariantCulture, DateTimeStyles.AllowWhiteSpaces, out dt))
                return true;

            return DateTime.TryParse(s, out dt);
        }

        private static bool IsEmptyForFill(object? val)
        {
            if (val == null) return true;
            if (val is string s)
            {
                var t = s.Trim();
                if (t.Length == 0) return true;
                var low = t.ToLowerInvariant();
                return low == "n/a" || low == "na" || low == "null" || low == "none";
            }
            return false;
        }
    }
}
