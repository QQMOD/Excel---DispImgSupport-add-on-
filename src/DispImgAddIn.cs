using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;

namespace DispImgSupport
{
    /// <summary>
    /// Main Excel-DNA Add-in entry point.
    /// Hooks WorkbookOpen (optional auto-render) and exposes the DISPIMG() worksheet function.
    /// </summary>
    public class DispImgAddIn : IExcelAddIn
    {
        internal static bool AutoLoadOnOpen = true;
        private static readonly HashSet<string> PendingCells = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        private static bool _queueScheduled;

        public void AutoOpen()
        {
            try
            {
                dynamic app = ExcelDnaUtil.Application;
                WorkbookOpenHook.Attach(app);

                // Also render any workbooks that were already opened before the add-in finished loading
                // (e.g. when launching Excel by double-clicking a .xlsx file directly)
                if (AutoLoadOnOpen)
                {
                    ExcelAsyncUtil.QueueAsMacro(() =>
                    {
                        try
                        {
                            dynamic a = ExcelDnaUtil.Application;
                            int count = (int)a.Workbooks.Count;
                            for (int i = 1; i <= count; i++)
                            {
                                dynamic wb = a.Workbooks[i];
                                WorkbookOpenHook.TryAutoRenderWorkbook(wb);
                            }
                        }
                        catch (Exception ex)
                        {
                            DiagLog("AutoOpen initial scan error: " + ex);
                        }
                    });
                }
            }
            catch (Exception ex)
            {
                DiagLog("AutoOpen hook error: " + ex);
            }
        }

        internal static void DiagLog(string msg)
        {
            try
            {
                string dir = Path.Combine(Path.GetTempPath(), "DispImgSupport");
                Directory.CreateDirectory(dir);
                File.AppendAllText(
                    Path.Combine(dir, "diag.log"),
                    DateTime.Now.ToString("HH:mm:ss.fff") + " " + msg + Environment.NewLine);
            }
            catch { }
        }

        [ExcelCommand(Name = "DispImg_RenderWorkbook")]
        public static void CmdRenderWorkbook()
        {
            dynamic app = ExcelDnaUtil.Application;
            DispImgRenderer.RenderWorkbook(app.ActiveWorkbook, clearFormulas: false, showSummary: false);
        }

        [ExcelCommand(Name = "DispImg_ConvertShareable")]
        public static void CmdConvertShareable()
        {
            dynamic app = ExcelDnaUtil.Application;
            DispImgRenderer.RenderWorkbook(app.ActiveWorkbook, clearFormulas: true, showSummary: false);
        }

        public void AutoClose()
        {
            WorkbookOpenHook.Detach();
        }

        /// <summary>
        /// Worksheet function: =DISPIMG("ID_...", 1)
        /// Also resolves WPS =_xlfn.DISPIMG("ID_...", 1) formulas once loaded.
        /// Returns "" (empty string) to eliminate #NAME? and queues image placement into the calling cell.
        /// </summary>
        [ExcelFunction(
            Name = "DISPIMG",
            Description = "Displays an embedded WPS Office cell image (ID_...) inside Microsoft Excel.",
            Category = "DISPIMG Support",
            IsMacroType = true)]
        public static object DISPIMG(
            [ExcelArgument(Name = "ImageId", Description = "WPS Image ID, e.g. ID_16357BA3B9B242EAAF6161914D65055A")] string imageId,
            [ExcelArgument(Name = "Mode", Description = "Display mode (1 = fit inside cell)")] object mode)
        {
            if (string.IsNullOrWhiteSpace(imageId))
                return "";

            try
            {
                var caller = XlCall.Excel(XlCall.xlfCaller) as ExcelReference;
                if (caller != null)
                {
                    string sheetNm = XlCall.Excel(XlCall.xlSheetNm, caller) as string;
                    if (!string.IsNullOrEmpty(sheetNm))
                    {
                        // Format: "[Workbook.xlsx]SheetName"
                        string key = sheetNm + "|" + (caller.RowFirst + 1) + "|" + (caller.ColumnFirst + 1) + "|" + imageId.Trim();
                        lock (PendingCells)
                        {
                            PendingCells.Add(key);
                            if (!_queueScheduled)
                            {
                                _queueScheduled = true;
                                ExcelAsyncUtil.QueueAsMacro(ProcessPendingCells);
                            }
                        }
                    }
                }
            }
            catch
            {
                // Never throw #VALUE! from UDF
            }

            return "";
        }

        private static void ProcessPendingCells()
        {
            List<string> items;
            lock (PendingCells)
            {
                items = new List<string>(PendingCells);
                PendingCells.Clear();
                _queueScheduled = false;
            }

            if (items.Count == 0)
                return;

            try
            {
                dynamic app = ExcelDnaUtil.Application;
                bool prevUpdating = (bool)app.ScreenUpdating;
                app.ScreenUpdating = false;
                try
                {
                    foreach (string item in items)
                    {
                        string[] parts = item.Split('|');
                        if (parts.Length != 4)
                            continue;

                        string sheetNm = parts[0];
                        int row = int.Parse(parts[1]);
                        int col = int.Parse(parts[2]);
                        string imageId = parts[3];

                        int rb = sheetNm.IndexOf(']');
                        if (rb <= 1 || !sheetNm.StartsWith("[", StringComparison.Ordinal))
                            continue;

                        string wbName = sheetNm.Substring(1, rb - 1);
                        string wsName = sheetNm.Substring(rb + 1);

                        dynamic wb = null;
                        try { wb = app.Workbooks[wbName]; } catch { continue; }
                        if (wb == null) continue;

                        string fullPath = (string)wb.FullName;
                        if (string.IsNullOrEmpty(fullPath) || !File.Exists(fullPath))
                            continue;

                        string imgFile = DispImgExtractor.GetImageFile(fullPath, imageId);
                        if (string.IsNullOrEmpty(imgFile))
                            continue;

                        dynamic ws = null;
                        try { ws = wb.Worksheets[wsName]; } catch { continue; }
                        if (ws == null) continue;

                        if ((bool)ws.ProtectContents)
                            continue;

                        dynamic cell = ws.Cells[row, col];
                        DispImgRenderer.PlaceImageInCell(ws, cell, imgFile);
                    }
                }
                finally
                {
                    app.ScreenUpdating = prevUpdating;
                }
            }
            catch
            {
                // Ignore transient COM busy states
            }
        }
    }

    /// <summary>
    /// Hooks Excel.Application.WorkbookOpen via COM connection points (IConnectionPointContainer)
    /// without requiring Microsoft.Office.Interop.Excel PIA dependencies.
    /// </summary>
    internal static class WorkbookOpenHook
    {
        private static System.Runtime.InteropServices.ComTypes.IConnectionPoint _connectionPoint;
        private static int _cookie;
        private static AppEventsSink _sink;

        // AppEvents dispinterface GUID: {00024413-0000-0000-C000-000000000046}
        private static readonly Guid AppEventsGuid = new Guid("00024413-0000-0000-C000-000000000046");

        public static void Attach(object excelApp)
        {
            Detach();
            var cpc = excelApp as System.Runtime.InteropServices.ComTypes.IConnectionPointContainer;
            if (cpc == null)
            {
                DispImgAddIn.DiagLog("Attach: excelApp is not IConnectionPointContainer");
                return;
            }

            Guid guid = AppEventsGuid;
            System.Runtime.InteropServices.ComTypes.IConnectionPoint cp;
            cpc.FindConnectionPoint(ref guid, out cp);
            if (cp == null)
            {
                DispImgAddIn.DiagLog("Attach: FindConnectionPoint returned null");
                return;
            }

            _sink = new AppEventsSink();
            cp.Advise(_sink, out _cookie);
            _connectionPoint = cp;
            DispImgAddIn.DiagLog("Attach: Advised AppEvents cookie=" + _cookie);
        }

        public static void Detach()
        {
            if (_connectionPoint != null && _cookie != 0)
            {
                try { _connectionPoint.Unadvise(_cookie); } catch { }
            }
            _connectionPoint = null;
            _cookie = 0;
            _sink = null;
        }
        private static readonly HashSet<string> AutoRenderedWorkbooks =
            new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        public static void TryAutoRenderWorkbook(object wb)
        {
            if (!DispImgAddIn.AutoLoadOnOpen || wb == null)
                return;

            try
            {
                dynamic workbook = wb;
                string fullPath = (string)workbook.FullName;
                if (string.IsNullOrEmpty(fullPath) || !File.Exists(fullPath))
                    return;

                lock (AutoRenderedWorkbooks)
                {
                    if (AutoRenderedWorkbooks.Contains(fullPath))
                        return;
                }

                if (!DispImgExtractor.WorkbookHasCellImages(fullPath))
                    return;

                lock (AutoRenderedWorkbooks)
                {
                    AutoRenderedWorkbooks.Add(fullPath);
                }

                string wbName = (string)workbook.Name;
                ExcelAsyncUtil.QueueAsMacro(() =>
                {
                    try
                    {
                        dynamic app = ExcelDnaUtil.Application;
                        dynamic targetWb = app.Workbooks[wbName];
                        int rendered = DispImgRenderer.RenderWorkbook(targetWb, clearFormulas: false, showSummary: false);
                        DispImgAddIn.DiagLog("AutoRender '" + wbName + "' -> " + rendered + " image(s)");
                    }
                    catch (Exception ex)
                    {
                        lock (AutoRenderedWorkbooks) { AutoRenderedWorkbooks.Remove(fullPath); }
                        DispImgAddIn.DiagLog("AutoRender macro error: " + ex);
                    }
                });
            }
            catch (Exception ex)
            {
                DispImgAddIn.DiagLog("TryAutoRenderWorkbook error: " + ex);
            }
        }

        public static void ForgetWorkbook(string fullPath)
        {
            if (string.IsNullOrEmpty(fullPath)) return;
            lock (AutoRenderedWorkbooks) { AutoRenderedWorkbooks.Remove(fullPath); }
        }
    }

    [ComVisible(true)]
    [Guid("00024413-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IExcelAppEvents
    {
        [DispId(1567)]
        void WorkbookOpen([In, MarshalAs(UnmanagedType.IDispatch)] object wb);

        [DispId(1568)]
        void WorkbookActivate([In, MarshalAs(UnmanagedType.IDispatch)] object wb);

        [DispId(1570)]
        void WorkbookBeforeClose([In, MarshalAs(UnmanagedType.IDispatch)] object wb, [In, Out] ref bool cancel);
    }

    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.None)]
    [ComDefaultInterface(typeof(IExcelAppEvents))]
    public class AppEventsSink : IExcelAppEvents
    {
        public void WorkbookOpen(object wb)
        {
            WorkbookOpenHook.TryAutoRenderWorkbook(wb);
        }

        public void WorkbookActivate(object wb)
        {
            // Catches workbooks exiting Protected View ("Enable Editing") or opened before AutoOpen
            WorkbookOpenHook.TryAutoRenderWorkbook(wb);
        }

        public void WorkbookBeforeClose(object wb, ref bool cancel)
        {
            try
            {
                if (wb != null)
                {
                    dynamic workbook = wb;
                    WorkbookOpenHook.ForgetWorkbook((string)workbook.FullName);
                }
            }
            catch { }
        }
    }

    /// <summary>
    /// Scans worksheets for DISPIMG / _xlfn.DISPIMG formulas and renders the embedded images into each cell.
    /// </summary>
    public static class DispImgRenderer
    {
        private const string ShapePrefix = "DISPIMG_";

        public static int RenderWorkbook(dynamic wb, bool clearFormulas, bool showSummary)
        {
            if (wb == null)
                return 0;

            string fullPath = (string)wb.FullName;
            if (string.IsNullOrEmpty(fullPath) || !File.Exists(fullPath))
            {
                if (showSummary)
                {
                    ShowMessage("Please save the workbook as an .xlsx file first, or open a saved WPS .xlsx file.");
                }
                return 0;
            }

            DispImgExtractor.InvalidateWorkbook(fullPath);

            if (!DispImgExtractor.WorkbookHasCellImages(fullPath))
            {
                if (showSummary)
                {
                    ShowMessage("No embedded WPS cell images (xl/cellimages.xml) were found in:\n" + fullPath);
                }
                return 0;
            }

            dynamic app = ExcelDnaUtil.Application;
            bool prevUpdating = (bool)app.ScreenUpdating;
            int prevCalc = (int)app.Calculation;
            app.ScreenUpdating = false;
            try
            {
                int totalRendered = 0;
                int sheetCount = (int)wb.Worksheets.Count;
                for (int i = 1; i <= sheetCount; i++)
                {
                    dynamic ws = wb.Worksheets[i];
                    totalRendered += RenderWorksheetInternal(ws, fullPath, clearFormulas);
                }

                if (showSummary)
                {
                    string modeText = clearFormulas
                        ? "Converted and embedded (formulas removed — ready to share!)."
                        : "Rendered into cells (formulas preserved).";
                    ShowMessage(string.Format("DISPIMG Support: {0} image(s) processed.\n{1}", totalRendered, modeText));
                }

                return totalRendered;
            }
            finally
            {
                app.ScreenUpdating = prevUpdating;
            }
        }

        public static int RenderActiveSheet(bool clearFormulas, bool showSummary)
        {
            dynamic app = ExcelDnaUtil.Application;
            dynamic wb = app.ActiveWorkbook;
            dynamic ws = app.ActiveSheet;
            if (wb == null || ws == null)
                return 0;

            string fullPath = (string)wb.FullName;
            if (string.IsNullOrEmpty(fullPath) || !File.Exists(fullPath))
            {
                if (showSummary)
                    ShowMessage("Please open a saved .xlsx workbook containing DISPIMG formulas.");
                return 0;
            }

            DispImgExtractor.InvalidateWorkbook(fullPath);

            bool prevUpdating = (bool)app.ScreenUpdating;
            app.ScreenUpdating = false;
            try
            {
                int count = RenderWorksheetInternal(ws, fullPath, clearFormulas);
                if (showSummary)
                    ShowMessage(string.Format("DISPIMG Support: {0} image(s) rendered on sheet '{1}'.", count, (string)ws.Name));
                return count;
            }
            finally
            {
                app.ScreenUpdating = prevUpdating;
            }
        }

        public static int ClearRenderedImagesOnActiveSheet(bool showSummary)
        {
            dynamic app = ExcelDnaUtil.Application;
            dynamic ws = app.ActiveSheet;
            if (ws == null)
                return 0;

            if ((bool)ws.ProtectContents)
            {
                if (showSummary)
                    ShowMessage("The active sheet is protected. Unprotect it first to clear images.");
                return 0;
            }

            int removed = 0;
            bool prevUpdating = (bool)app.ScreenUpdating;
            app.ScreenUpdating = false;
            try
            {
                int count = (int)ws.Shapes.Count;
                for (int i = count; i >= 1; i--)
                {
                    dynamic shp = ws.Shapes.Item(i);
                    string name = (string)shp.Name;
                    if (!string.IsNullOrEmpty(name) && name.StartsWith(ShapePrefix, StringComparison.OrdinalIgnoreCase))
                    {
                        shp.Delete();
                        removed++;
                    }
                }
            }
            finally
            {
                app.ScreenUpdating = prevUpdating;
            }

            if (showSummary)
                ShowMessage(string.Format("Removed {0} rendered DISPIMG image(s) from the active sheet.", removed));

            return removed;
        }

        private static int RenderWorksheetInternal(dynamic ws, string workbookPath, bool clearFormulas)
        {
            if ((bool)ws.ProtectContents)
                return 0;

            dynamic usedRange = ws.UsedRange;
            if (usedRange == null)
                return 0;

            // Fast path: collect formula cells via SpecialCells(xlCellTypeFormulas = -4123)
            dynamic formulaCells = null;
            try
            {
                formulaCells = usedRange.SpecialCells(-4123);
            }
            catch
            {
                // No formulas on this sheet
                return 0;
            }

            if (formulaCells == null)
                return 0;

            int rendered = 0;
            foreach (dynamic cell in formulaCells)
            {
                string formula = null;
                try
                {
                    formula = cell.Formula as string;
                }
                catch
                {
                    continue;
                }

                if (string.IsNullOrEmpty(formula) || formula.IndexOf("DISPIMG", StringComparison.OrdinalIgnoreCase) < 0)
                    continue;

                string imageId = DispImgExtractor.ExtractImageIdFromFormula(formula);
                if (string.IsNullOrEmpty(imageId))
                    continue;

                string imgFile = DispImgExtractor.GetImageFile(workbookPath, imageId);
                if (string.IsNullOrEmpty(imgFile))
                    continue;

                PlaceImageInCell(ws, cell, imgFile);

                if (clearFormulas)
                {
                    cell.ClearContents();
                }
                else if (formula.IndexOf("_xlfn.DISPIMG", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    // Rewrite =_xlfn.DISPIMG(...) -> =DISPIMG(...) so Excel resolves our XLL function & clears #NAME?
                    string normalized = Regex.Replace(formula, @"_xlfn\.DISPIMG", "DISPIMG", RegexOptions.IgnoreCase);
                    try { cell.Formula = normalized; } catch { }
                }

                rendered++;
            }

            return rendered;
        }

        public static void PlaceImageInCell(dynamic ws, dynamic cell, string imageFilePath)
        {
            dynamic target = (bool)cell.MergeCells ? cell.MergeArea : cell;
            string addr = (string)target.Address[false, false];
            string shapeName = ShapePrefix + addr;

            // Remove existing rendered shape for this cell so we never stack duplicates
            try
            {
                dynamic existing = ws.Shapes.Item(shapeName);
                if (existing != null)
                    existing.Delete();
            }
            catch
            {
                // Shape didn't exist yet
            }

            double cellLeft = Convert.ToDouble(target.Left);
            double cellTop = Convert.ToDouble(target.Top);
            double cellWidth = Convert.ToDouble(target.Width);
            double cellHeight = Convert.ToDouble(target.Height);

            double pad = (cellWidth > 10.0 && cellHeight > 10.0) ? 2.0 : 0.5;
            double availW = Math.Max(4.0, cellWidth - pad * 2.0);
            double availH = Math.Max(4.0, cellHeight - pad * 2.0);

            // AddPicture(Filename, LinkToFile:=msoFalse(0), SaveWithDocument:=msoTrue(-1), Left, Top, Width:=-1, Height:=-1)
            dynamic shape = ws.Shapes.AddPicture(imageFilePath, 0, -1, (float)cellLeft, (float)cellTop, -1.0f, -1.0f);

            double natW = Math.Max(1.0, Convert.ToDouble(shape.Width));
            double natH = Math.Max(1.0, Convert.ToDouble(shape.Height));

            // Lock aspect ratio (msoTrue = -1)
            shape.LockAspectRatio = -1;

            double scale = Math.Min(availW / natW, availH / natH);
            double finalW = Math.Max(2.0, natW * scale);
            double finalH = Math.Max(2.0, natH * scale);

            shape.Width = (float)finalW;
            shape.Height = (float)finalH;
            shape.Left = (float)(cellLeft + (cellWidth - finalW) / 2.0);
            shape.Top = (float)(cellTop + (cellHeight - finalH) / 2.0);

            // xlMoveAndSize = 1 so the picture moves and resizes with the cell
            shape.Placement = 1;
            shape.Name = shapeName;
        }

        private static void ShowMessage(string message)
        {
            try
            {
                System.Windows.Forms.MessageBox.Show(
                    message,
                    "DISPIMG Support",
                    System.Windows.Forms.MessageBoxButtons.OK,
                    System.Windows.Forms.MessageBoxIcon.Information);
            }
            catch
            {
            }
        }
    }

    /// <summary>
    /// Adds a dedicated "DISPIMG" Ribbon tab right next to Home so it is always visible.
    /// </summary>
    [ComVisible(true)]
    public class DispImgRibbon : ExcelRibbon
    {
        public override string GetCustomUI(string ribbonId)
        {
            return @"
<customUI xmlns='http://schemas.microsoft.com/office/2009/07/customui'>
  <ribbon>
    <tabs>
      <tab id='TabDispImg' label='DISPIMG' insertAfterMso='TabHome'>
        <group id='DispImgGroup' label='WPS Cell Images'>
          <button id='BtnRenderWorkbook'
                  label='Load All Images'
                  size='large'
                  imageMso='PictureInsertFromFile'
                  screentip='Load DISPIMG Images (Workbook)'
                  supertip='Extracts and displays all WPS =DISPIMG() images across the entire workbook.'
                  onAction='OnRenderWorkbook'/>
          <button id='BtnRenderSheet'
                  label='Load Active Sheet'
                  size='large'
                  imageMso='PictureChange'
                  screentip='Load Active Sheet'
                  supertip='Displays WPS =DISPIMG() images on the active worksheet only.'
                  onAction='OnRenderSheet'/>
          <button id='BtnConvertShareable'
                  label='Convert (Shareable)'
                  size='large'
                  imageMso='FileSaveAs'
                  screentip='Convert to Standard Excel'
                  supertip='Embeds all DISPIMG images and clears the formulas so anyone can view the file without this add-in.'
                  onAction='OnConvertShareable'/>
          <button id='BtnClearImages'
                  label='Clear Images'
                  size='normal'
                  imageMso='PictureReset'
                  screentip='Clear Rendered Images'
                  supertip='Removes rendered DISPIMG images from the active sheet.'
                  onAction='OnClearImages'/>
          <checkBox id='ChkAutoLoad'
                    label='Auto-Load on Open'
                    getPressed='GetAutoLoadPressed'
                    onAction='OnToggleAutoLoad'/>
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>";
        }

        public void OnRenderWorkbook(IRibbonControl control)
        {
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                dynamic app = ExcelDnaUtil.Application;
                DispImgRenderer.RenderWorkbook(app.ActiveWorkbook, clearFormulas: false, showSummary: true);
            });
        }

        public void OnRenderSheet(IRibbonControl control)
        {
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                DispImgRenderer.RenderActiveSheet(clearFormulas: false, showSummary: true);
            });
        }

        public void OnConvertShareable(IRibbonControl control)
        {
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                dynamic app = ExcelDnaUtil.Application;
                DispImgRenderer.RenderWorkbook(app.ActiveWorkbook, clearFormulas: true, showSummary: true);
            });
        }

        public void OnClearImages(IRibbonControl control)
        {
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                DispImgRenderer.ClearRenderedImagesOnActiveSheet(showSummary: true);
            });
        }

        public bool GetAutoLoadPressed(IRibbonControl control)
        {
            return DispImgAddIn.AutoLoadOnOpen;
        }

        public void OnToggleAutoLoad(IRibbonControl control, bool pressed)
        {
            DispImgAddIn.AutoLoadOnOpen = pressed;
        }
    }
}
