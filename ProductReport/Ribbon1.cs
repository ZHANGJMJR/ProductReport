using Microsoft.Office.Tools.Ribbon;
using ProductReport;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;

using Microsoft.Office.Core;
using Microsoft.Office.Interop.Excel;
using System;
using System.IO;
using System.Runtime.InteropServices; // 用于释放COM对象
using System.Windows.Forms; // 需添加System.Windows.Forms引用
using Excel = Microsoft.Office.Interop.Excel;


namespace ProductReport
{
    public partial class Ribbon1
    {
        private void Ribbon1_Load(object sender, RibbonUIEventArgs e)
        {

        }




        private void makedata_Click(object sender, RibbonControlEventArgs e)
        {
            Excel.Application app = Globals.ThisAddIn.Application;

            Excel.Workbook activeWb = app.ActiveWorkbook;
            if (activeWb == null)
            {
                MessageBox.Show("请先打开一个Excel文件。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            Excel.Workbook sourceWb = null;
            Excel.Workbook targetWb = null;
            bool sourceOpenedByAddin = false;

            bool oldDisplayAlerts = app.DisplayAlerts;
            bool oldScreenUpdating = app.ScreenUpdating;

            try
            {
                app.DisplayAlerts = false;
                app.ScreenUpdating = false;

                // 规则：
                // (1) 当前文件包含 Production_Report + Stockpiles_Report => 当前文件就是源数据
                //     => 不弹框；创建【新工作簿】作为目标；把数据提取到新工作簿
                // (2) 当前文件不包含这两个Sheet => 弹框选择源数据文件(隐藏打开)
                //     => 目标为【当前工作簿】，并在当前创建这两个Sheet后写入
                bool activeHasBoth = WorkbookHasSheets(activeWb, "Production_Report", "Stockpiles_Report");

                if (activeHasBoth)
                {
                    sourceWb = activeWb;
                    targetWb = app.Workbooks.Add(); // 新建目标
                }
                else
                {
                    string filePath = PickExcelFile();
                    if (string.IsNullOrWhiteSpace(filePath))
                        return;

                    sourceWb = app.Workbooks.Open(
                        filePath,
                        ReadOnly: true,
                        UpdateLinks: 0,
                        IgnoreReadOnlyRecommended: true,
                        AddToMru: false
                    );
                    sourceOpenedByAddin = true;

                    HideWorkbookWindowIfPossible(sourceWb);

                    if (!WorkbookHasSheets(sourceWb, "Production_Report", "Stockpiles_Report"))
                        throw new InvalidOperationException("选择的文件不包含所需的工作表：Production_Report 和 Stockpiles_Report。");

                    targetWb = activeWb; // 当前为目标
                }

                // 确保目标Sheet存在
                Excel.Worksheet targetPR = EnsureSheet(targetWb, "Production_Report", clear: true);
                // 提取 Production_Report 到目标
                ExtractProductionReport(app, sourceWb, targetPR);

                Excel.Worksheet targetSR = EnsureSheet(targetWb, "Stockpiles_Report", clear: true); // 先清空占位，后续你再做 Stockpiles 的提取
                ExtractStockpilesReport(sourceWb, targetSR);


                // 如果目标是新工作簿，让它显示出来
                try { targetWb.Activate(); } catch { /* ignore */ }

                MessageBox.Show("已完成 Production_Report 提取。", "完成", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                // 关闭隐藏打开的源数据文件
                if (sourceOpenedByAddin && sourceWb != null)
                {
                    try { sourceWb.Close(false); } catch { /* ignore */ }
                }

                app.DisplayAlerts = oldDisplayAlerts;
                app.ScreenUpdating = oldScreenUpdating;
            }
        }


        // ==============================
        // EnsureSheet
        // ==============================
        private static Excel.Worksheet EnsureSheet(Excel.Workbook wb, string sheetName, bool clear)
        {
            if (wb == null) throw new InvalidOperationException("目标工作簿为空。");

            Excel.Worksheet ws = null;
            foreach (Excel.Worksheet s in wb.Worksheets)
            {
                if (string.Equals(s.Name, sheetName, StringComparison.OrdinalIgnoreCase))
                {
                    ws = s;
                    break;
                }
            }

            if (ws == null)
            {
                ws = (Excel.Worksheet)wb.Worksheets.Add(After: wb.Worksheets[wb.Worksheets.Count]);
                ws.Name = sheetName;
            }

            if (clear)
            {
                ws.Cells.Clear();
            }

            return ws;
        }


        // ==============================
        // Production_Report 提取（可单独调整）
        // ==============================
        // ==============================
        // Production_Report 提取（按你最新三条要求重写）
        // 1) 列：第1列、第2列、第二次出现的Actual列、第三次出现的Actual列（本月/本年）
        // 2) 行过滤：完全对齐你 Python get_df_basic 的逻辑
        // 3) 公司汇总：公司名行下面“最近的含Total行”，取同样四列的值，写回公司行
        //    最终输出：BASIC + COMPANY_TOTAL
        // ==============================
        private static void ExtractProductionReport(Excel.Application app, Excel.Workbook sourceWb, Excel.Worksheet targetPR)
        {
            Excel.Worksheet srcWs = GetWorksheet(sourceWb, "Production_Report");

            // Python: header=3 => Excel 第4行是表头
            const int headerRow = 4;
            int firstDataRow = headerRow + 1;

            // 列要求：第1列、第2列
            int col1 = 1; // A
            int col2 = 2; // B

            // 第二次出现的Actual列、第三次出现的Actual列
            List<int> actualCols = FindColumnsByHeaderContains(srcWs, headerRow, "Actual");
            if (actualCols.Count < 3)
                throw new InvalidOperationException("Production_Report 中包含 'Actual' 的列不足 3 个，无法取第2/第3个 Actual 列。");

            int actual2 = actualCols[1]; // 第二次出现
            int actual3 = actualCols[2]; // 第三次出现

            // UsedRange 边界
            int usedRowStart = srcWs.UsedRange.Row;
            int usedRows = srcWs.UsedRange.Rows.Count;
            int usedColStart = srcWs.UsedRange.Column;
            int usedCols = srcWs.UsedRange.Columns.Count;
            int lastRow = usedRowStart + usedRows - 1;
            int lastCol = usedColStart + usedCols - 1;

            // 读取所有行的 Item（按你Python：target_col="Unnamed: 0" 对应第一列）
            // 这里用 A 列作为 Item 过滤列
            var allItems = new List<(int row, string item)>();
            for (int r = firstDataRow; r <= lastRow; r++)
            {
                object itemObj = srcWs.Cells[r, col1].Value2;
                if (itemObj == null) continue;
                string item = itemObj.ToString().Trim();
                if (!string.IsNullOrEmpty(item))
                    allItems.Add((r, item));
            }

            // BASIC：按你Python过滤逻辑
            var basicRows = new List<(int srcRow, object c1, object c2, object v2, object v3)>();
            for (int r = firstDataRow; r <= lastRow; r++)
            {
                object itemObj = srcWs.Cells[r, col1].Value2;
                if (itemObj == null) continue;

                string item = itemObj.ToString().Trim();
                if (string.IsNullOrEmpty(item)) continue;

                if (MatchBasicItem(item))
                {
                    object vCol1 = srcWs.Cells[r, col1].Value2;
                    object vCol2 = srcWs.Cells[r, col2].Value2;
                    object v2 = srcWs.Cells[r, actual2].Value2; // 本月
                    object v3 = srcWs.Cells[r, actual3].Value2; // 本年
                    basicRows.Add((r, vCol1, vCol2, v2, v3));
                }
            }

            // COMPANY_TOTAL：公司名行下面最近一行含 Total（且不跨公司块）
            var companies = new List<string>
    {
        "Southgobi Sands LLC SGS",
        "ZKH LLC",
        "B&U LLC",
        "SINOHYDRO LLC",
        "JHP LLC",
        "TAIGU LLC",
        "TH LLC",
        "B FIELD B"
    };
            string totalKey = "Total";

            var companyRows = new List<(int srcRow, object c1, object c2, object v2, object v3)>();

            foreach (string company in companies)
            {
                var companyHit = allItems.FirstOrDefault(x =>
                    x.item.IndexOf(company, StringComparison.OrdinalIgnoreCase) >= 0);
                if (companyHit.row == 0) continue;

                int totalRow = FindNearestTotalRowWithinCompanyBlock(allItems, companyHit.row, companies, totalKey);
                if (totalRow == 0) continue;

                // 从 Total 行取 4 列的值，写回“公司行”
                object totalC1 = srcWs.Cells[totalRow, col1].Value2;   // Total行的第一列（通常是 Total 文本）
                object companyC1 = srcWs.Cells[companyHit.row, col1].Value2; // 公司行第一列（公司名）
                object companyC2 = srcWs.Cells[companyHit.row, col2].Value2; // 公司行第二列（若为空也照搬）

                object tv2 = srcWs.Cells[totalRow, actual2].Value2;
                object tv3 = srcWs.Cells[totalRow, actual3].Value2;

                // 输出行：第一列用公司名行的内容（更符合“公司汇总”）
                companyRows.Add((companyHit.row, companyC1 ?? company, companyC2, tv2, tv3));
            }

            // ======================
            // 输出到 targetPR（保样式）
            // ======================
            targetPR.Cells.Clear();

            // 复制源表表头（含格式）
            Excel.Range headerRange = srcWs.Range[srcWs.Cells[1, 1], srcWs.Cells[headerRow, lastCol]];
            headerRange.Copy(targetPR.Cells[1, 1]);

            // 同步列宽（整张表）
            try
            {
                for (int c = 1; c <= lastCol; c++)
                {
                    ((Excel.Range)targetPR.Columns[c]).ColumnWidth = ((Excel.Range)srcWs.Columns[c]).ColumnWidth;
                    ((Excel.Range)targetPR.Columns[c]).Hidden = ((Excel.Range)srcWs.Columns[c]).Hidden;
                }
            }
            catch { /* ignore */ }

            int outRow = headerRow + 1;

            // BASIC
            outRow = WriteSection4ColsWithFormat_ClearRowContents(srcWs, targetPR, basicRows, outRow, "BASIC", col1, col2, actual2, actual3);

            // 空一行
            outRow += 1;

            // COMPANY_TOTAL
            WriteSection4ColsWithFormat_ClearRowContents(srcWs, targetPR, companyRows, outRow, "COMPANY_TOTAL", col1, col2, actual2, actual3);


            // 合并单元格，以及本月本年替换
            ApplyProductionReportPostProcess(srcWs, targetPR);


            // C、D 列设置为数字无小数位
            try
            {
                Excel.Range colC = targetPR.Columns[3];
                Excel.Range colD = targetPR.Columns[4];

                colC.NumberFormat = "#,##0";
                colD.NumberFormat = "#,##0";
                colC.HorizontalAlignment = Excel.XlHAlign.xlHAlignRight;
                colD.HorizontalAlignment = Excel.XlHAlign.xlHAlignRight;

                colC.Font.Size = 11;
                colD.Font.Size = 11;
                colD.Font.Bold = false;
                colC.Font.Bold = false;

            }
            catch { /* ignore */ }

            // 合并第 1 行 A1:D1
            ForceMergeHeaderA1D1(targetPR);
            // 强制转值（保险）
            Excel.Range used = targetPR.UsedRange;
            used.Value2 = used.Value2;

            // 冻结表头
            try
            {
                targetPR.Activate();
                app.ActiveWindow.SplitRow = headerRow;
                app.ActiveWindow.FreezePanes = true;
            }
            catch { /* ignore */ }

            try { targetPR.Columns.AutoFit(); } catch { /* ignore */ }
        }

        private static int WriteSection4ColsWithFormat_ClearRowContents(
            Excel.Worksheet srcWs,
            Excel.Worksheet dstWs,
            List<(int srcRow, object c1, object c2, object v2, object v3)> rows,
            int startOutRow,
            string title,
            int srcCol1,
            int srcCol2,
            int srcActual2,
            int srcActual3)
        {
            dstWs.Cells[startOutRow, 1].Value2 = title;
            ((Excel.Range)dstWs.Cells[startOutRow, 1]).Font.Bold = true;

            int outRow = startOutRow + 1;

            foreach (var r in rows)
            {
                // 复制源行格式
                Excel.Range srcRowRange = srcWs.Rows[r.srcRow];
                Excel.Range dstRowRange = dstWs.Rows[outRow];
                srcRowRange.Copy(dstRowRange);

                // 清空内容（保留格式）
                dstRowRange.ClearContents();

                // 写入 4 列：第1列、第2列、Actual2、Actual3
                dstWs.Cells[outRow, 1].Value2 = r.c1;
                dstWs.Cells[outRow, 2].Value2 = r.c2;

                // 这里按“输出干净”写到第3、第4列（对应你提取结果的4列）
                dstWs.Cells[outRow, 3].Value2 = r.v2;
                dstWs.Cells[outRow, 4].Value2 = r.v3;

                ((Excel.Range)dstWs.Cells[outRow, 1]).Font.Bold = false;

                // 同时把第3/4列的样式“借用源表对应Actual列的单元格样式”（更像原表）
                try
                {
                    Excel.Range srcA2 = srcWs.Cells[r.srcRow, srcActual2];
                    Excel.Range srcA3 = srcWs.Cells[r.srcRow, srcActual3];
                    Excel.Range dst3 = dstWs.Cells[outRow, 3];
                    Excel.Range dst4 = dstWs.Cells[outRow, 4];
                    srcA2.Copy(dst3); dst3.Value2 = r.v2; // Copy会连值一起拷贝，所以再覆盖值
                    srcA3.Copy(dst4); dst4.Value2 = r.v3;
                }
                catch { /* ignore */ }

                outRow++;
            }

            return outRow;
        }

        private static int FindNearestTotalRowWithinCompanyBlock(
            List<(int row, string item)> allItems,
            int companyRow,
            List<string> companies,
            string totalKey)
        {
            foreach (var x in allItems.Where(x => x.row > companyRow).OrderBy(x => x.row))
            {
                // 遇到下一个公司块起始 => 终止（防跨公司）
                bool isNextCompany = companies.Any(c =>
                    x.item.IndexOf(c, StringComparison.OrdinalIgnoreCase) >= 0);
                if (isNextCompany) return 0;

                // 最近的 Total
                if (x.item.IndexOf(totalKey, StringComparison.OrdinalIgnoreCase) >= 0)
                    return x.row;
            }
            return 0;
        }

        // 你Python筛选逻辑的等价实现
        private static bool MatchBasicItem(string item)
        {
            if (string.IsNullOrWhiteSpace(item))
                return false;

            // =====================================================
            // 【一票否决区】—— 先排除，后判断（关键！）
            // =====================================================
            if (
                item.IndexOf("Mixed B", StringComparison.OrdinalIgnoreCase) >= 0 ||
                item.IndexOf("配煤", StringComparison.OrdinalIgnoreCase) >= 0
            )
            {
                return false;   // ❌ 直接排除，后面所有条件都不再看
            }

            // =====================================================
            // 以下才是你 Python get_df_basic 的等价逻辑
            // =====================================================

            bool waste =
                item.StartsWith("Waste", StringComparison.OrdinalIgnoreCase) &&
                item.EndsWith("表土", StringComparison.OrdinalIgnoreCase);

            bool coal =
                item.StartsWith("Coal", StringComparison.OrdinalIgnoreCase) &&
                item.EndsWith("原煤", StringComparison.OrdinalIgnoreCase);

            bool totalVolu =
                item.StartsWith("Total Volu", StringComparison.OrdinalIgnoreCase) &&
                item.EndsWith("剥离方量", StringComparison.OrdinalIgnoreCase);

            bool aExport =
                item.IndexOf("A", StringComparison.OrdinalIgnoreCase) >= 0 &&
                item.IndexOf("Coal Exported", StringComparison.OrdinalIgnoreCase) >= 0 &&
                item.EndsWith("出口", StringComparison.OrdinalIgnoreCase);

            bool minusAExport =
                item.IndexOf("-A", StringComparison.OrdinalIgnoreCase) >= 0 &&
                item.IndexOf("Coal Exported", StringComparison.OrdinalIgnoreCase) >= 0 &&
                item.EndsWith("出口", StringComparison.OrdinalIgnoreCase);

            bool bExport =
                item.IndexOf("B", StringComparison.OrdinalIgnoreCase) >= 0 &&
                item.IndexOf("Coal Exported", StringComparison.OrdinalIgnoreCase) >= 0 &&
                item.EndsWith("出口", StringComparison.OrdinalIgnoreCase);

            bool fgxExport =
                item.IndexOf("FGX", StringComparison.OrdinalIgnoreCase) >= 0 &&
                item.IndexOf("Coal Exported", StringComparison.OrdinalIgnoreCase) >= 0 &&
                item.EndsWith("出口", StringComparison.OrdinalIgnoreCase);

            bool totalExport =
                item.IndexOf("Total", StringComparison.OrdinalIgnoreCase) >= 0 &&
                item.IndexOf("Coal Exported", StringComparison.OrdinalIgnoreCase) >= 0 &&
                item.EndsWith("出口总计", StringComparison.OrdinalIgnoreCase);

            return
                waste ||
                coal ||
                totalVolu ||
                aExport ||
                minusAExport ||
                bExport ||
                fgxExport ||
                totalExport;
        }




        // ==============================
        // 输出：复制行样式 + 清空整行内容 + 写三列值（避免残留数据导致“不正确”）
        // ==============================
        private static int WriteSectionWithFormat_ClearRowContents(
            Excel.Worksheet srcWs,
            Excel.Worksheet dstWs,
            List<(int srcRow, string item, object v1, object v2)> rows,
            int startOutRow,
            string title)
        {
            // 标题行（只写第1列）
            dstWs.Cells[startOutRow, 1].Value2 = title;
            ((Excel.Range)dstWs.Cells[startOutRow, 1]).Font.Bold = true;

            int outRow = startOutRow + 1;

            foreach (var r in rows)
            {
                Excel.Range srcRowRange = srcWs.Rows[r.srcRow];
                Excel.Range dstRowRange = dstWs.Rows[outRow];

                // 复制整行格式
                srcRowRange.Copy(dstRowRange);

                // 清空整行内容（保留格式）
                dstRowRange.ClearContents();

                // 写入三列
                dstWs.Cells[outRow, 1].Value2 = r.item;
                dstWs.Cells[outRow, 2].Value2 = r.v1;
                dstWs.Cells[outRow, 3].Value2 = r.v2;

                outRow++;
            }

            return outRow;
        }

        private static int FindTotalRowWithinCompanyBlock(
            List<(int row, string item)> allItems,
            int companyRow,
            List<string> companies,
            string totalKey)
        {
            // 从公司行下一行开始，直到遇到下一个“公司行”前寻找 Total
            foreach (var x in allItems.Where(x => x.row > companyRow).OrderBy(x => x.row))
            {
                // 遇到下一个公司块起始 => 终止（避免跨公司）
                bool isNextCompany = companies.Any(c =>
                    x.item.IndexOf(c, StringComparison.OrdinalIgnoreCase) >= 0);
                if (isNextCompany)
                    return 0;

                if (x.item.IndexOf(totalKey, StringComparison.OrdinalIgnoreCase) >= 0)
                    return x.row;
            }
            return 0;
        }

        private static Excel.Worksheet GetWorksheet(Excel.Workbook wb, string name)
        {
            foreach (Excel.Worksheet s in wb.Worksheets)
                if (string.Equals(s.Name, name, StringComparison.OrdinalIgnoreCase))
                    return s;

            throw new InvalidOperationException($"未找到工作表：{name}");
        }

        private static List<int> FindColumnsByHeaderContains(Excel.Worksheet ws, int headerRow, string keyword)
        {
            var cols = new List<int>();
            int usedColStart = ws.UsedRange.Column;
            int usedCols = ws.UsedRange.Columns.Count;
            int lastCol = usedColStart + usedCols - 1;

            for (int c = 1; c <= lastCol; c++)
            {
                object v = ws.Cells[headerRow, c].Value2;
                if (v == null) continue;
                string s = v.ToString();
                if (s.IndexOf(keyword, StringComparison.OrdinalIgnoreCase) >= 0)
                    cols.Add(c);
            }
            return cols;
        }

        

        // ==============================
        // 源文件选择 + 隐藏打开
        // ==============================
        private static string PickExcelFile()
        {
            using (var ofd = new OpenFileDialog())
            {
                ofd.Title = "请选择包含 Production_Report 和 Stockpiles_Report 的源数据文件";
                ofd.Filter = "Excel 文件 (*.xlsx;*.xlsm;*.xls)|*.xlsx;*.xlsm;*.xls";
                ofd.Multiselect = false;
                ofd.CheckFileExists = true;
                ofd.CheckPathExists = true;

                return ofd.ShowDialog() == DialogResult.OK ? ofd.FileName : null;
            }
        }

        private static void HideWorkbookWindowIfPossible(Excel.Workbook wb)
        {
            try
            {
                if (wb != null && wb.Windows.Count > 0)
                    wb.Windows[1].Visible = false;
            }
            catch { /* ignore */ }
        }

        private static bool WorkbookHasSheets(Excel.Workbook wb, params string[] sheetNames)
        {
            if (wb == null) return false;
            var set = wb.Worksheets.Cast<Excel.Worksheet>()
                .Select(s => s.Name)
                .ToHashSet(StringComparer.OrdinalIgnoreCase);
            return sheetNames.All(n => set.Contains(n));
        }



        // ✅ 你这个情况：源表头里已经有 B1:D1 的合并，直接 Merge A1:D1 会失败/无效
        // 解决：先把【与 A1:D1 相交的所有合并区域】全部解除，再合并 A1:D1
        // 把下面两个方法复制到你的代码里，然后在后处理最后调用 ForceMergeHeaderA1D1(targetPR);

        private static void ForceMergeHeaderA1D1(Excel.Worksheet targetPR)
        {
            try
            {
                Excel.Range rng = targetPR.Range["A1:D1"];

                // 先解除所有相交合并（包括 B1:D1 这种）
                UnmergeIntersecting(targetPR, rng);

                // 再合并 A1:D1
                rng.Merge();

                // 可选：居中
                rng.HorizontalAlignment = Excel.XlHAlign.xlHAlignCenter;
                rng.VerticalAlignment = Excel.XlVAlign.xlVAlignCenter;
            }
            catch { /* ignore */ }
        }

        private static void UnmergeIntersecting(Excel.Worksheet ws, Excel.Range rng)
        {
            foreach (Excel.Range cell in rng.Cells)
            {
                try
                {
                    if ((bool)cell.MergeCells)
                    {
                        cell.MergeArea.UnMerge();
                    }
                }
                catch { /* ignore */ }
            }
        }

        //
        // 需求实现：
        // 1) 删除第5列及以后所有列（E列开始）
        // 2) 合并 C2:C4 写 “This Month 9月本月”（月来自源表 TODAY 上一行单元格的日期）
        // 3) 合并 D2:D4 写 “This Year 2025年本年”（年同上）
        // 4) 日期来源：源数据表中找到 “TODAY” 这个单元格，取其上一行同一列的单元格值作为日期

        private static void ApplyProductionReportPostProcess(Excel.Worksheet srcWs, Excel.Worksheet targetPR)
        {
            // 1) 删除第5列及以后列（E列开始）
            try
            {
                Excel.Range delRange = targetPR.Range["E:XFD"];
                delRange.EntireColumn.Delete();
            }
            catch { /* ignore */ }

            // 2) 从源表获取“报表日期”
            DateTime reportDate = FindReportDateFromToday(srcWs);

            int m = reportDate.Month;
            int y = reportDate.Year;

            // 3) 合并 C2:C4 并写本月
            MergeAndSet(targetPR, "C2:C4", $"This Month {m}月");

            // 4) 合并 D2:D4 并写本年
            MergeAndSet(targetPR, "D2:D4", $"This Year {y}年");
            // 3) 合并 C2:C4 并写本月
            MergeAndSet(targetPR, "C2:C4", $"This Month {m}月");
        }

        private static void MergeAndSet(Excel.Worksheet ws, string address, string text)
        {
            Excel.Range rng = ws.Range[address];

            // 如果之前有合并，先解除再合并，避免报错
            try { if ((bool)rng.MergeCells) rng.UnMerge(); } catch { /* ignore */ }

            rng.Merge();

            rng.Value2 = text;

            // 居中（可按你需要调整）
            try
            {
                rng.HorizontalAlignment = Excel.XlHAlign.xlHAlignCenter;
                rng.VerticalAlignment = Excel.XlVAlign.xlVAlignCenter;
                rng.WrapText = true;
                rng.Font.Bold = true;
            }
            catch { /* ignore */ }
        }

        private static DateTime FindReportDateFromToday(Excel.Worksheet srcWs)
        {
            // 在 UsedRange 内寻找值为 "TODAY" 的单元格
            Excel.Range used = srcWs.UsedRange;
            int r0 = used.Row;
            int c0 = used.Column;
            int r1 = r0 + used.Rows.Count - 1;
            int c1 = c0 + used.Columns.Count - 1;

            for (int r = r0; r <= r1; r++)
            {
                for (int c = c0; c <= c1; c++)
                {
                    object v = srcWs.Cells[r, c].Value2;
                    if (v == null) continue;

                    string s = v.ToString().Trim();
                    if (s.IndexOf("TODAY", StringComparison.OrdinalIgnoreCase) < 0)
                        continue;

                    // 取 TODAY 上一行、同一列
                    int dateRow = r - 1;
                    if (dateRow < 1) break;

                    object dv = srcWs.Cells[dateRow, c].Value2;
                    if (dv == null)
                        throw new InvalidOperationException("已找到 TODAY，但其上一行单元格为空，无法获取报表日期。");

                    return ParseExcelDate(dv);
                }
            }

            throw new InvalidOperationException("未在源数据表中找到 'TODAY' 单元格，无法获取报表日期。");
        }

        private static DateTime ParseExcelDate(object dv)
        {
            // Excel 日期可能是 OADate（double），也可能是字符串
            if (dv is double d)
                return DateTime.FromOADate(d);

            if (dv is DateTime dt)
                return dt;

            string s = dv.ToString().Trim();

            // 尝试按常见格式解析
            if (DateTime.TryParse(s, out DateTime parsed))
                return parsed;

            // 再尝试把类似 “2025年9月” / “2025/9/30” 这种交给系统解析失败的情况简单清洗
            s = s.Replace("年", "-").Replace("月", "-").Replace("日", "").Replace("/", "-");
            if (DateTime.TryParse(s, out parsed))
                return parsed;

            throw new InvalidOperationException($"无法解析报表日期：{dv}");
        }



        /*
         * 以下为Stockpiles_Report 提取
         * */

        // ==============================
        // Stockpiles_Report 提取：整表复制到目标(保留样式/合并/列宽等) + 公式转值
        // 并删除列：从 “Opening Balance” 到 “Grand total” 之间的列（不包含 Grand total 列）
        // 用法：在 makedata_Click 里拿到 sourceWb、targetWb 后：
        //   var targetSR = EnsureSheet(targetWb, "Stockpiles_Report", clear:true);
        //   ExtractStockpilesReport(sourceWb, targetSR);
        // ==============================

        // ==============================
        // Stockpiles_Report 提取：整表复制到目标(保留样式/合并/列宽等) + 公式转值
        // 并删除列：从 “Opening Balance” 到 “Grand total” 之间的列（不包含 Grand total 列）
        //
        // 关键：用于定位列的匹配规则是【包含 + 不区分大小写】（不是等于）
        //
        // 用法：
        //   Excel.Worksheet targetSR = EnsureSheet(targetWb, "Stockpiles_Report", clear:true);
        //   ExtractStockpilesReport(sourceWb, targetSR);
        // ==============================

        private static void ExtractStockpilesReport(Excel.Workbook sourceWb, Excel.Worksheet targetSR)
        {
            Excel.Worksheet srcWs = GetWorksheet(sourceWb, "Stockpiles_Report");

            // 1) 清空目标
            targetSR.Cells.Clear();

            // 2) 复制整张表（最保真：格式、合并、列宽、行高、边框、颜色等）
            srcWs.Cells.Copy(targetSR.Cells[1, 1]);

            // 3) 公式转值（保留格式）
            Excel.Range used = targetSR.UsedRange;
            used.Value2 = used.Value2;
            // ------------------- 新增：备份Comment行B列数据 -------------------
            // 先从源表/目标表备份（目标表刚复制完，数据一致）
            string commentBValue = GetCommentRowBValueFromSource(targetSR);
            //MessageBox.Show(commentBValue);
            // 4) 删除列：Opening Balance -> (Grand total 前一列)
            DeleteColumnsBetweenHeadersContains(targetSR, "Opening Balance", "Grand total");


            // 5) 删除最后一列
            DeleteLastUsedColumn(targetSR);

            // 6) 删除整行：包含 Washed A 或 Mixed B
            DeleteRowsContainingAnyKeyword(targetSR, new[] { "Washed A", "Mixed B" });

            // ------------------- 新增：回填Comment行B列数据 -------------------
            if (!string.IsNullOrWhiteSpace(commentBValue))
            {
                RestoreCommentRowBValueToTarget(targetSR, commentBValue);
            }

            // 5) 可选：自动列宽
            try { targetSR.Columns.AutoFit(); } catch { /* ignore */ }
        }


        // ==============================
        // 修正版：不再假设“表头在UsedRange第一行”
        // 而是：在整个UsedRange里【搜索包含关键字的单元格】(包含+不区分大小写)，
        // 找到后取它的 Column 作为列号。
        // 然后删除列：Opening Balance 列 与 Grand total 列之间（不含 Grand total 列）
        //
        // 直接替换你现有的 DeleteColumnsBetweenHeadersContains / FindHeaderColumnContains 即可。
        // ==============================

        // ✅ 修改：删除范围要【包含 Opening Balance 列】，但仍【不包含 Grand total 列】
        // 只需要把 delFrom 改成 startCol（而不是 startCol+1）

        private static void DeleteColumnsBetweenHeadersContains(Excel.Worksheet ws, string startHeader, string endHeader)
        {
            int startCol = FindColumnByCellContains(ws, startHeader);
            int endCol = FindColumnByCellContains(ws, endHeader);

            if (startCol == 0)
                throw new InvalidOperationException($"未找到包含关键字“{startHeader}”的单元格。");
            if (endCol == 0)
                throw new InvalidOperationException($"未找到包含关键字“{endHeader}”的单元格。");
            if (endCol <= startCol)
                throw new InvalidOperationException($"列顺序异常：{startHeader} 在 {endHeader} 之后或相同。");

            int delFrom = startCol;     // ✅ 包含 Opening Balance 列
            int delTo = endCol - 1;     // ✅ 不包含 Grand total 列

            if (delTo < delFrom) return;

            // 从右往左删，避免列号变化
            for (int c = delTo; c >= delFrom; c--)
            {
                try { ((Excel.Range)ws.Columns[c]).Delete(); } catch { /* ignore */ }
            }
        }


        /// <summary>
        /// 在整个 UsedRange 内搜索“包含 keyword 的单元格”，返回该单元格的列号（包含+不区分大小写）
        /// </summary>
        private static int FindColumnByCellContains(Excel.Worksheet ws, string keyword)
        {
            Excel.Range used = ws.UsedRange;
            int r0 = used.Row;
            int c0 = used.Column;
            int r1 = r0 + used.Rows.Count - 1;
            int c1 = c0 + used.Columns.Count - 1;

            for (int r = r0; r <= r1; r++)
            {
                for (int c = c0; c <= c1; c++)
                {
                    object v = ws.Cells[r, c].Value2;
                    if (v == null) continue;

                    string s = v.ToString().Trim();
                    if (s.Length == 0) continue;

                    if (s.IndexOf(keyword, StringComparison.OrdinalIgnoreCase) >= 0)
                        return c; // ✅ 返回列号
                }
            }

            return 0;
        }

         

        /// <summary>
        /// 在指定表头行范围内查找“包含关键字”的列（不区分大小写）
        /// </summary>
        private static int FindHeaderColumnContains(Excel.Worksheet ws, int headerRow, int firstCol, int lastCol, string keyword)
        {
            for (int c = firstCol; c <= lastCol; c++)
            {
                object v = ws.Cells[headerRow, c].Value2;
                if (v == null) continue;

                string s = v.ToString().Trim();
                if (s.Length == 0) continue;

                // ✅ 包含匹配，不区分大小写（核心要求）
                if (s.IndexOf(keyword, StringComparison.OrdinalIgnoreCase) >= 0)
                    return c;
            }
            return 0;
        }


        // ------------------- 删除最后一列（按当前 UsedRange） -------------------
        private static void DeleteLastUsedColumn(Excel.Worksheet ws)
        {
            try
            {
                Excel.Range used = ws.UsedRange;
                int lastCol = used.Column + used.Columns.Count - 1;
                ((Excel.Range)ws.Columns[lastCol]).Delete();
            }
            catch { /* ignore */ }
        }

        // ------------------- 删除包含关键字的整行（包含 + 不区分大小写） -------------------
        private static void DeleteRowsContainingAnyKeyword(Excel.Worksheet ws, string[] keywords)
        {
            try
            {
                Excel.Range used = ws.UsedRange;
                int r0 = used.Row;
                int c0 = used.Column;
                int r1 = r0 + used.Rows.Count - 1;
                int c1 = c0 + used.Columns.Count - 1;

                // 从下往上删，避免行号变化
                for (int r = r1; r >= r0; r--)
                {
                    bool hit = false;

                    for (int c = c0; c <= c1; c++)
                    {
                        object v = ws.Cells[r, c].Value2;
                        if (v == null) continue;

                        string s = v.ToString();
                        if (string.IsNullOrWhiteSpace(s)) continue;

                        foreach (var kw in keywords)
                        {
                            if (s.IndexOf(kw, StringComparison.OrdinalIgnoreCase) >= 0)
                            {
                                hit = true;
                                break;
                            }
                        }
                        if (hit) break;
                    }

                    if (hit)
                    {
                        try { ((Excel.Range)ws.Rows[r]).Delete(); } catch { /* ignore */ }
                    }
                }
            }
            catch { /* ignore */ }
        }


        // ------------------- 从源表获取 Comment 行的 B 列值（支持合并单元格） -------------------
        private static string GetCommentRowBValueFromSource(Excel.Worksheet srcWs)
        {
            try
            {
                Excel.Range used = srcWs.UsedRange;
                int r0 = used.Row;
                int c0 = used.Column;
                int r1 = r0 + used.Rows.Count - 1;
                int c1 = c0 + used.Columns.Count - 1;

                for (int r = r0; r <= r1; r++)
                {
                    // 用整行扫描，找到包含 "Comment" 的那一行
                    bool isCommentRow = false;

                    for (int c = c0; c <= c1; c++)
                    {
                        string text = GetCellTextConsideringMerge(srcWs.Cells[r, c]);
                        if (string.IsNullOrWhiteSpace(text)) continue;

                        if (text.IndexOf("omment", StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            isCommentRow = true;
                            break;
                        }
                    }

                    if (!isCommentRow) continue;

                    // 取该行 B 列（列号=2）的值；若B是合并区，取合并区左上角
                    Excel.Range bCell = srcWs.Cells[r, 2];
                    string bText = GetCellTextConsideringMerge(bCell);

                    return bText ?? "";
                }
            }
            catch { /* ignore */ }

            return "";
        }

        // ------------------- 回填到目标表 Comment 行 B 列（支持合并单元格） -------------------
        private static void RestoreCommentRowBValueToTarget(Excel.Worksheet targetWs, string commentBValue)
        {
            if (commentBValue == null) commentBValue = "";

            try
            {
                Excel.Range used = targetWs.UsedRange;
                int r0 = used.Row;
                int c0 = used.Column;
                int r1 = r0 + used.Rows.Count - 1;
                int c1 = c0 + used.Columns.Count - 1;

                for (int r = r0; r <= r1; r++)
                {
                    bool isCommentRow = false;

                    for (int c = c0; c <= c1; c++)
                    {
                        string text = GetCellTextConsideringMerge(targetWs.Cells[r, c]);
                        if (string.IsNullOrWhiteSpace(text)) continue;

                        if (text.IndexOf("omment", StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            isCommentRow = true;
                            break;
                        }
                    }

                    if (!isCommentRow) continue;

                    Excel.Range bCell = targetWs.Cells[r, 2];

                    // 写到合并区左上角，避免写入失败
                    Excel.Range writeCell = bCell;
                    try
                    {
                        if ((bool)bCell.MergeCells)
                            writeCell = bCell.MergeArea.Cells[1, 1];
                    }
                    catch { /* ignore */ }

                    writeCell.Value2 = commentBValue;
                    return;
                }
            }
            catch { /* ignore */ }
        }

        // ------------------- 合并单元格取值工具 -------------------
        private static string GetCellTextConsideringMerge(Excel.Range cell)
        {
            try
            {
                object v;
                if ((bool)cell.MergeCells)
                    v = cell.MergeArea.Cells[1, 1].Value2;
                else
                    v = cell.Value2;

                return v?.ToString();
            }
            catch
            {
                return null;
            }
        }

       





    }
}
