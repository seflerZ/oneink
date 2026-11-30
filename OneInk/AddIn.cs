/*
 *  Copyright (c) Microsoft. All rights reserved. Licensed under the MIT license.
 *  OneInk - OneNote Ink Operations COM AddIn
 */

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Diagnostics.CodeAnalysis;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using ClassInterfaceType = System.Runtime.InteropServices.ClassInterfaceType;
using System.Windows.Forms;
using System.Xml.Linq;
using Extensibility;
using Microsoft.Office.Core;
using Application = Microsoft.Office.Interop.OneNote.Application;
using IRibbonControl = Microsoft.Office.Core.IRibbonControl;
using IStream = System.Runtime.InteropServices.ComTypes.IStream;

// Win32 APIs for window management
internal static class Win32Api
{
    [DllImport("user32.dll")]
    internal static extern bool SetForegroundWindow(IntPtr hWnd);

    [DllImport("user32.dll")]
    internal static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);

    internal const int SW_RESTORE = 9;
}

#pragma warning disable CS3003 // Type is not CLS-compliant

namespace OneInk
{
    /// <summary>
    /// Main COM AddIn class for OneNote ink operations.
    /// Implements IDTExtensibility2 for COM add-in lifecycle and IRibbonExtensibility for ribbon UI.
    /// </summary>
    [ComVisible(true)]
    [Guid("E1F2A3B4-CF2D-409B-B65A-BDBACB9F21DC"), ProgId("OneInk.AddIn")]
    [ClassInterface(ClassInterfaceType.AutoDual)]
    public class AddIn : IDTExtensibility2, IRibbonExtensibility
    {
        private static readonly string LogPath = Path.Combine(Path.GetTempPath(), "OneInk.log");

        private static void Log(string message)
        {
            try
            {
                var timestamp = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff");
                var logLine = $"[{timestamp}] {message}";

                // Keep the log bounded: rotate to a single ".1" backup at 1 MB,
                // so the pair never grows past roughly 2 MB.
                try
                {
                    var info = new FileInfo(LogPath);
                    if (info.Exists && info.Length > 1024 * 1024)
                    {
                        var backup = LogPath + ".1";
                        if (File.Exists(backup))
                            File.Delete(backup);
                        File.Move(LogPath, backup);
                    }
                }
                catch { }

                File.AppendAllText(LogPath, logLine + Environment.NewLine);
                Debug.WriteLine(logLine);
            }
            catch { }
        }

        /// <summary>
        /// Reference to the OneNote application object.
        /// </summary>
        protected Application OneNoteApplication { get; set; }

        private static IRibbonUI _ribbon;
        private static int _selectedDensityIndex = 1; // default to medium
        private static int _selectedSmoothIndex = 0; // default to curve (0)
        private static int _selectedAlignIndex = 0; // default to top (0), bottom (1), left (2), right (3)

        private enum AlignDirection { Top, Bottom, Left, Right }

        public AddIn()
        {
            Log("OneInk loaded");
        }

        /// <summary>
        /// Returns the XML in Ribbon.xml so OneNote knows how to render our ribbon.
        /// </summary>
        /// <param name="RibbonID">The ribbon ID.</param>
        /// <returns>XML string defining the ribbon UI.</returns>
        public string GetCustomUI(string RibbonID)
        {
            try
            {
                return Properties.Resources.ribbon;
            }
            catch (Exception ex)
            {
                Log($"GetCustomUI ERROR: {ex}");
                throw;
            }
        }

        /// <summary>
        /// Called by OneNote when the ribbon is loaded. Stores reference to ribbon UI.
        /// </summary>
        public void OnRibbonLoad(IRibbonUI ribbon)
        {
            _ribbon = ribbon;
            Log("Ribbon loaded");
        }

        public void OnAddInsUpdate(ref Array custom)
        {
        }

        /// <summary>
        /// Cleanup when add-in is shutting down.
        /// </summary>
        /// <param name="custom">Custom parameters.</param>
        public void OnBeginShutdown(ref Array custom)
        {
        }

        /// <summary>
        /// Called upon startup. Keeps a reference to the current OneNote application object.
        /// </summary>
        /// <param name="Application">The application object.</param>
        /// <param name="ConnectMode">The connection mode.</param>
        /// <param name="AddInInst">The add-in instance.</param>
        /// <param name="custom">Custom parameters.</param>
        public void OnConnection(object Application, ext_ConnectMode ConnectMode, object AddInInst, ref Array custom)
        {
            try
            {
                SetOneNoteApplication((Application)Application);
            }
            catch (Exception ex)
            {
                Log($"OnConnection ERROR: {ex}");
                throw;
            }
        }

        public void SetOneNoteApplication(Application application)
        {
            OneNoteApplication = application;
        }

        /// <summary>
        /// Cleanup when add-in is disconnected.
        /// </summary>
        /// <param name="RemoveMode">The disconnection mode.</param>
        /// <param name="custom">Custom parameters.</param>
        [SuppressMessage("Microsoft.Reliability", "CA2001:AvoidCallingProblematicMethods", MessageId = "System.GC.Collect")]
        public void OnDisconnection(ext_DisconnectMode RemoveMode, ref Array custom)
        {
            try
            {
                OneNoteApplication = null;
                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
            catch { }
        }

        public void OnStartupComplete(ref Array custom)
        {
        }

        /// <summary>
        /// Button click handler for clearing all ink on current page.
        /// If the user has ink selected on the page, only selected ink is cleared.
        /// Otherwise, all ink on the page is cleared.
        /// </summary>
        /// <param name="control">The ribbon control that triggered the action.</param>
        public void ClearInkButtonClicked(IRibbonControl control)
        {
            try
            {
                if (OneNoteApplication == null)
                {
                    MessageBox.Show(Strings.AppNotAvailable);
                    return;
                }

                string pageId = OneNoteApplication.Windows.CurrentWindow.CurrentPageId;

                // Step 1: Get selection info using piSelection (fast ~20ms)
                OneNoteApplication.GetPageContent(pageId, out string xmlSelection, Microsoft.Office.Interop.OneNote.PageInfo.piSelection);

                var selSettings = new System.Xml.XmlReaderSettings { DtdProcessing = System.Xml.DtdProcessing.Ignore };
                XDocument docSel;
                using (var reader = System.Xml.XmlReader.Create(new System.IO.StringReader(xmlSelection ?? ""), selSettings))
                    docSel = XDocument.Load(reader);
                XNamespace ns = docSel.Root.Name.Namespace;

                // Get selected ink object IDs (marked with selected="all")
                var selectedObjectIds = new HashSet<string>(
                    docSel.Descendants(ns + "InkDrawing")
                          .Where(e => e.Attribute("selected")?.Value == "all")
                          .Select(e => e.Attribute("objectID")?.Value ?? "")
                          .Where(id => !string.IsNullOrEmpty(id))
                );
                bool hasSelection = selectedObjectIds.Count > 0;

                // Check for partial selection - split merged InkDrawings if needed, then return
                if (CheckAndHandlePartialSelection(docSel, pageId, selSettings, ns, "ClearInk"))
                    return;

                // Step 2: Get all ink object IDs using piBasic (fast ~20ms, no binary data)
                OneNoteApplication.GetPageContent(pageId, out string xmlBasic, Microsoft.Office.Interop.OneNote.PageInfo.piBasic);

                XDocument docBasic;
                using (var reader = System.Xml.XmlReader.Create(new System.IO.StringReader(xmlBasic ?? ""), selSettings))
                    docBasic = XDocument.Load(reader);

                var allInkIds = docBasic.Descendants(ns + "InkDrawing")
                                   .Select(e => e.Attribute("objectID")?.Value ?? "")
                                   .Where(id => !string.IsNullOrEmpty(id))
                                   .ToList();

                // Step 3: delete the target inks with progress feedback
                var idsToDelete = hasSelection
                    ? allInkIds.Where(id => selectedObjectIds.Contains(id)).ToList()
                    : allInkIds;

                int deletedCount = idsToDelete.Count;
                DeleteInkObjectsWithProgress(pageId, idsToDelete);

                if (deletedCount == 0)
                    MessageBox.Show(hasSelection ? Strings.NoInkStrokesInSelection : Strings.NoInkStrokes);
            }
            catch (Exception ex)
            {
                MessageBox.Show(string.Format(Strings.ErrorClear, ex.Message));
            }
        }

        /// <summary>
        /// Button click handler for converting selected ink to dashed/dotted lines.
        /// Breaks each stroke into segments with gaps at regular intervals.
        /// If the user has ink selected, only selected ink is converted.
        /// </summary>
        /// <param name="control">The ribbon control that triggered the action.</param>
        public void ToDashedInkButtonClicked(IRibbonControl control)
        {
            ExecuteToDashed();
        }

        public void SmoothInkButtonClicked(IRibbonControl control)
        {
            ExecuteToSmooth(_selectedSmoothIndex == 0); // Use current selection
        }

        private void ExecuteToDashed()
        {
            try
            {
                if (OneNoteApplication == null)
                {
                    MessageBox.Show(Strings.AppNotAvailable);
                    return;
                }

                string pageId = OneNoteApplication.Windows.CurrentWindow.CurrentPageId;

                // Get spacing from ribbon dropdown selection (fixed size in ink units)
                int dashGapSize;
                switch (_selectedDensityIndex)
                {
                    case 0: dashGapSize = InkDashedConverter.DenseDashGap; break;
                    case 2: dashGapSize = InkDashedConverter.SparseDashGap; break;
                    default: dashGapSize = InkDashedConverter.MediumDashGap; break;
                }

                // Step 1: Get selection info using piSelection (fast ~20ms)
                OneNoteApplication.GetPageContent(pageId, out string xmlSelection, Microsoft.Office.Interop.OneNote.PageInfo.piSelection);

                var selSettings = new System.Xml.XmlReaderSettings { DtdProcessing = System.Xml.DtdProcessing.Ignore };
                XDocument docSel;
                using (var reader = System.Xml.XmlReader.Create(new System.IO.StringReader(xmlSelection ?? ""), selSettings))
                    docSel = XDocument.Load(reader);
                XNamespace ns = docSel.Root.Name.Namespace;

                // Get selected ink object IDs (marked with selected="all")
                var selectedObjectIds = new HashSet<string>(
                    docSel.Descendants(ns + "InkDrawing")
                          .Where(e => e.Attribute("selected")?.Value == "all")
                          .Select(e => e.Attribute("objectID")?.Value ?? "")
                          .Where(id => !string.IsNullOrEmpty(id))
                );

                // Check for partial selection - split merged InkDrawings if needed, then return
                if (CheckAndHandlePartialSelection(docSel, pageId, selSettings, ns, "ToDashed"))
                    return;

                if (selectedObjectIds.Count == 0)
                {
                    try
                    {
                        var window = OneNoteApplication.Windows.CurrentWindow;
                        var hwnd = new IntPtr(Convert.ToInt64(window.WindowHandle));
                        MessageBox.Show(new OneNoteWindowOwner(hwnd), Strings.NoSelectionForDashed);
                    }
                    catch
                    {
                        MessageBox.Show(Strings.NoSelectionForDashed);
                    }
                    return;
                }

                // Step 2: Get page structure using piBasic (fast ~20ms)
                OneNoteApplication.GetPageContent(pageId, out string xmlBasic, Microsoft.Office.Interop.OneNote.PageInfo.piBasic);

                XDocument docBasic;
                using (var reader = System.Xml.XmlReader.Create(new System.IO.StringReader(xmlBasic ?? ""), selSettings))
                    docBasic = XDocument.Load(reader);

                // Build a dictionary of selected ink elements (for Position, Size, lastModifiedTime)
                var selectedInkElements = docBasic.Descendants(ns + "InkDrawing")
                    .Where(e => selectedObjectIds.Contains(e.Attribute("objectID")?.Value ?? ""))
                    .ToList();

                // Step 3: For each selected ink, get binary data and convert
                int convertedCount = 0;
                var inkXmlParts = new List<XElement>();

                foreach (var inkEl in selectedInkElements)
                {
                    string objectId = inkEl.Attribute("objectID")?.Value;
                    string lastModified = inkEl.Attribute("lastModifiedTime")?.Value ?? "";

                    if (string.IsNullOrEmpty(objectId))
                        continue;

                    // Get binary data for this specific ink using GetBinaryPageContent
                    OneNoteApplication.GetBinaryPageContent(pageId, objectId, out string isfBase64);
                    if (string.IsNullOrEmpty(isfBase64))
                        continue;

                    // Convert to dashed
                    string dashedBase64 = InkDashedConverter.ConvertToDashed(isfBase64, dashGapSize);
                    if (string.IsNullOrEmpty(dashedBase64))
                        continue;

                    // Build ink XML element with Position, Size, and new Data
                    var inkXmlEl = new XElement(ns + "InkDrawing",
                        new XAttribute("objectID", objectId),
                        new XAttribute("lastModifiedTime", lastModified),
                        inkEl.Element(ns + "Position"),
                        inkEl.Element(ns + "Size"),
                        new XElement(ns + "Data", dashedBase64)
                    );
                    inkXmlParts.Add(inkXmlEl);
                    convertedCount++;
                }

                if (convertedCount == 0)
                {
                    MessageBox.Show(Strings.NoInkStrokesInSelection);
                    return;
                }

                // Step 4: Update page with partial XML (just the modified ink elements)
                var pageEl = new XElement(ns + "Page",
                    new XAttribute("ID", pageId)
                );
                foreach (var inkEl in inkXmlParts)
                    pageEl.Add(inkEl);

                var pageDoc = new XDocument(pageEl);
                string pageXml = pageDoc.ToString(SaveOptions.DisableFormatting);
                OneNoteApplication.UpdatePageContent(pageXml);
            }
            catch (Exception ex)
            {
                Log($"ExecuteToDashed ERROR: {ex}");
                MessageBox.Show(string.Format(Strings.ErrorDashed, ex.Message));
            }
        }

        private void ExecuteToSmooth(bool curveSmoothing)
        {
            try
            {
                if (OneNoteApplication == null)
                {
                    MessageBox.Show(Strings.AppNotAvailable);
                    return;
                }

                string pageId = OneNoteApplication.Windows.CurrentWindow.CurrentPageId;

                // Step 1: Get selection info using piSelection (fast ~20ms)
                OneNoteApplication.GetPageContent(pageId, out string xmlSelection, Microsoft.Office.Interop.OneNote.PageInfo.piSelection);

                var selSettings = new System.Xml.XmlReaderSettings { DtdProcessing = System.Xml.DtdProcessing.Ignore };
                XDocument docSel;
                using (var reader = System.Xml.XmlReader.Create(new System.IO.StringReader(xmlSelection ?? ""), selSettings))
                    docSel = XDocument.Load(reader);
                XNamespace ns = docSel.Root.Name.Namespace;

                // Get selected ink object IDs (marked with selected="all")
                var selectedObjectIds = new HashSet<string>(
                    docSel.Descendants(ns + "InkDrawing")
                          .Where(e => e.Attribute("selected")?.Value == "all")
                          .Select(e => e.Attribute("objectID")?.Value ?? "")
                          .Where(id => !string.IsNullOrEmpty(id))
                );

                // Check for partial selection - split merged InkDrawings if needed, then return
                if (CheckAndHandlePartialSelection(docSel, pageId, selSettings, ns, "Smooth"))
                    return;

                if (selectedObjectIds.Count == 0)
                {
                    try
                    {
                        var window = OneNoteApplication.Windows.CurrentWindow;
                        var hwnd = new IntPtr(Convert.ToInt64(window.WindowHandle));
                        MessageBox.Show(new OneNoteWindowOwner(hwnd), Strings.NoSelectionForDashed);
                    }
                    catch
                    {
                        MessageBox.Show(Strings.NoSelectionForDashed);
                    }
                    return;
                }

                // Step 2: Get page structure using piBasic (fast ~20ms)
                OneNoteApplication.GetPageContent(pageId, out string xmlBasic, Microsoft.Office.Interop.OneNote.PageInfo.piBasic);

                XDocument docBasic;
                using (var reader = System.Xml.XmlReader.Create(new System.IO.StringReader(xmlBasic ?? ""), selSettings))
                    docBasic = XDocument.Load(reader);

                // Build a dictionary of selected ink elements (for Position, Size, lastModifiedTime)
                var selectedInkElements = docBasic.Descendants(ns + "InkDrawing")
                    .Where(e => selectedObjectIds.Contains(e.Attribute("objectID")?.Value ?? ""))
                    .ToList();

                // Step 3: For each selected ink, get binary data and smooth
                int convertedCount = 0;
                var inkXmlParts = new List<XElement>();

                foreach (var inkEl in selectedInkElements)
                {
                    string objectId = inkEl.Attribute("objectID")?.Value;
                    string lastModified = inkEl.Attribute("lastModifiedTime")?.Value ?? "";

                    if (string.IsNullOrEmpty(objectId))
                        continue;

                    // Get binary data for this specific ink using GetBinaryPageContent
                    OneNoteApplication.GetBinaryPageContent(pageId, objectId, out string isfBase64);
                    if (string.IsNullOrEmpty(isfBase64))
                        continue;

                    // Smooth the stroke
                    string smoothedBase64 = InkDashedConverter.SmoothStroke(isfBase64, curveSmoothing);
                    if (string.IsNullOrEmpty(smoothedBase64))
                        continue;

                    // Build ink XML element with Position, Size, and new Data
                    var inkXmlEl = new XElement(ns + "InkDrawing",
                        new XAttribute("objectID", objectId),
                        new XAttribute("lastModifiedTime", lastModified),
                        inkEl.Element(ns + "Position"),
                        inkEl.Element(ns + "Size"),
                        new XElement(ns + "Data", smoothedBase64)
                    );
                    inkXmlParts.Add(inkXmlEl);
                    convertedCount++;
                }

                if (convertedCount == 0)
                {
                    MessageBox.Show(Strings.NoInkStrokesInSelection);
                    return;
                }

                // Step 4: Update page with partial XML (just the modified ink elements)
                var pageEl = new XElement(ns + "Page",
                    new XAttribute("ID", pageId)
                );
                foreach (var inkEl in inkXmlParts)
                    pageEl.Add(inkEl);

                var pageDoc = new XDocument(pageEl);
                string pageXml = pageDoc.ToString(SaveOptions.DisableFormatting);
                OneNoteApplication.UpdatePageContent(pageXml);
            }
            catch (Exception ex)
            {
                Log($"ExecuteToSmooth ERROR: {ex}");
                MessageBox.Show(string.Format(Strings.ErrorSmooth, ex.Message));
            }
        }

        /// <summary>
        /// <summary>
        /// Checks for partial selection and handles it by splitting merged InkDrawings.
        /// Returns true if any partial selection was found and handled (caller should return).
        /// </summary>
        private bool CheckAndHandlePartialSelection(XDocument docSel, string pageId, System.Xml.XmlReaderSettings selSettings, XNamespace ns, string operationName)
        {
            // Check for partial selection - if any InkDrawing is selected="partial", split it and return
            var partialInkElements = docSel.Descendants(ns + "InkDrawing")
                .Where(e => e.Attribute("selected")?.Value == "partial")
                .ToList();

            if (partialInkElements.Count == 0)
                return false;

            Log($"CheckAndHandlePartialSelection: Detected {partialInkElements.Count} partial selection(s) during {operationName}");

            // Ask user if they want to split
            DialogResult result;
            try
            {
                var window = OneNoteApplication.Windows.CurrentWindow;
                var hwnd = new IntPtr(Convert.ToInt64(window.WindowHandle));
                // Ensure OneNote window is active so dialog appears on top
                Win32Api.ShowWindow(hwnd, Win32Api.SW_RESTORE);
                Win32Api.SetForegroundWindow(hwnd);
                result = MessageBox.Show(new OneNoteWindowOwner(hwnd),
                    Strings.PartialSelectionSplit,
                    Strings.PartialSelectionSplitTitle,
                    MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            }
            catch
            {
                result = MessageBox.Show(Strings.PartialSelectionSplit,
                    Strings.PartialSelectionSplitTitle,
                    MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            }

            if (result != DialogResult.Yes)
            {
                // User chose not to split, return true to indicate we handled the partial selection
                // (by choosing not to proceed with the operation)
                return true;
            }

            // Get page content with basic info (Position, Size)
            OneNoteApplication.GetPageContent(pageId, out string xmlBasic, Microsoft.Office.Interop.OneNote.PageInfo.piBasic);
            XDocument docBasic;
            using (var reader = System.Xml.XmlReader.Create(new System.IO.StringReader(xmlBasic ?? ""), selSettings))
                docBasic = XDocument.Load(reader);

            int totalSplitCount = 0;
            foreach (var partialEl in partialInkElements)
            {
                string objectId = partialEl.Attribute("objectID")?.Value;
                if (string.IsNullOrEmpty(objectId))
                    continue;

                // Find the corresponding element in basic info for Position/Size
                var basicEl = docBasic.Descendants(ns + "InkDrawing")
                    .FirstOrDefault(e => e.Attribute("objectID")?.Value == objectId);

                if (basicEl == null)
                    continue;

                // Get binary data
                OneNoteApplication.GetBinaryPageContent(pageId, objectId, out string isfBase64);
                if (string.IsNullOrEmpty(isfBase64))
                    continue;

                int splitCount = HandlePartialSelection(basicEl, pageId, isfBase64, ns);
                totalSplitCount += splitCount;
            }

            if (totalSplitCount > 0)
            {
                Log($"CheckAndHandlePartialSelection: Split into {totalSplitCount} independent InkDrawings");
                
                // Determine message based on split count
                string message = totalSplitCount == 1 
                    ? Strings.PartialSelectionFailed 
                    : Strings.PartialSelectionComplete;
                string title = totalSplitCount == 1 
                    ? Strings.PartialSelectionFailedTitle 
                    : Strings.PartialSelectionCompleteTitle;
                MessageBoxIcon icon = totalSplitCount == 1 
                    ? MessageBoxIcon.Warning 
                    : MessageBoxIcon.Information;
                
                try
                {
                    var window = OneNoteApplication.Windows.CurrentWindow;
                    var hwnd = new IntPtr(Convert.ToInt64(window.WindowHandle));
                    // Ensure OneNote window is active so dialog appears on top
                    Win32Api.ShowWindow(hwnd, Win32Api.SW_RESTORE);
                    Win32Api.SetForegroundWindow(hwnd);
                    MessageBox.Show(new OneNoteWindowOwner(hwnd), message, title, MessageBoxButtons.OK, icon);
                }
                catch
                {
                    MessageBox.Show(message, title, MessageBoxButtons.OK, icon);
                }
            }

            return true; // Partial selection was handled, caller should return
        }

        /// <summary>
        /// Handles partial selection by splitting the merged InkDrawing into multiple independent InkDrawings.
        /// Shows a message to the user and returns after splitting - caller should not proceed with the operation.
        /// </summary>
        /// <param name="partialInkElement">The InkDrawing XML element with selected="partial".</param>
        /// <param name="pageId">The page ID.</param>
        /// <param name="isfBase64">Full ISF data for the partial InkDrawing.</param>
        /// <param name="ns">XML namespace.</param>
        /// <returns>Number of new InkDrawings created, or 0 on error.</returns>
        private int HandlePartialSelection(XElement partialInkElement, string pageId, string isfBase64, XNamespace ns)
        {
            try
            {
                string objectId = partialInkElement.Attribute("objectID")?.Value;
                string lastModified = partialInkElement.Attribute("lastModifiedTime")?.Value ?? "";
                var positionEl = partialInkElement.Element(ns + "Position");
                var sizeEl = partialInkElement.Element(ns + "Size");

                if (string.IsNullOrEmpty(objectId) || positionEl == null || sizeEl == null)
                    return 0;

                double posX = double.Parse(positionEl.Attribute("x")?.Value ?? "0", System.Globalization.CultureInfo.InvariantCulture);
                double posY = double.Parse(positionEl.Attribute("y")?.Value ?? "0", System.Globalization.CultureInfo.InvariantCulture);
                double sizeW = double.Parse(sizeEl.Attribute("width")?.Value ?? "0", System.Globalization.CultureInfo.InvariantCulture);
                double sizeH = double.Parse(sizeEl.Attribute("height")?.Value ?? "0", System.Globalization.CultureInfo.InvariantCulture);

                // Split ISF by connectivity
                var clusters = InkDashedConverter.SplitInkDrawingByConnectivity(isfBase64, posX, posY, sizeW, sizeH, 500.0, 20.0);
                if (clusters.Count == 0)
                    return 0;

                // Calculate overall ISF bounding box for position calculation
                double overallIsfMinX = clusters.Min(c => c.BoundingBoxX);
                double overallIsfMinY = clusters.Min(c => c.BoundingBoxY);
                double overallIsfMaxX = clusters.Max(c => c.BoundingBoxX + c.BoundingBoxWidth);
                double overallIsfMaxY = clusters.Max(c => c.BoundingBoxY + c.BoundingBoxHeight);
                double overallIsfW = overallIsfMaxX - overallIsfMinX;
                double overallIsfH = overallIsfMaxY - overallIsfMinY;

                // Calculate scale factors (page size / ISF size)
                double scaleX = overallIsfW > 0 ? sizeW / overallIsfW : 1;
                double scaleY = overallIsfH > 0 ? sizeH / overallIsfH : 1;

                Log($"HandlePartialSelection: Splitting {objectId} into {clusters.Count} clusters, scale=({scaleX:F3},{scaleY:F3})");

                // Build new InkDrawing elements
                var newInkElements = new List<XElement>();
                foreach (var cluster in clusters)
                {
                    // Extract strokes for this cluster
                    // Note: ExtractStrokes offsets the ISF data so that the cluster's minX/minY becomes (0,0)
                    // It returns the original bounding box in ISF coordinates (isfX, isfY, isfW, isfH)
                    string clusterIsf = InkDashedConverter.ExtractStrokes(
                        isfBase64, cluster.StrokeIndices,
                        out double isfX, out double isfY, out double isfW, out double isfH);

                    if (string.IsNullOrEmpty(clusterIsf))
                        continue;

                    // Generate new objectID with proper format: {GUID}{数字}{字母+数字}
                    string newId = "{" + Guid.NewGuid().ToString("B").ToUpperInvariant().Trim('{', '}') + "}{1}{A0}";

                    // Calculate new Position: original Position + (cluster offset from ISF origin * scale)
                    // Use isfX/isfY from ExtractStrokes (the original bounding box before offset)
                    double newPosX = posX + (isfX - overallIsfMinX) * scaleX;
                    double newPosY = posY + (isfY - overallIsfMinY) * scaleY;

                    // Calculate new Size based on cluster bounding box * scale
                    // Use isfW/isfH from ExtractStrokes
                    double newSizeW = Math.Max(isfW * scaleX, 1);
                    double newSizeH = Math.Max(isfH * scaleY, 1);

                    var newPos = new XElement(ns + "Position",
                        new XAttribute("x", newPosX.ToString(System.Globalization.CultureInfo.InvariantCulture)),
                        new XAttribute("y", newPosY.ToString(System.Globalization.CultureInfo.InvariantCulture))
                    );

                    var newSize = new XElement(ns + "Size",
                        new XAttribute("width", newSizeW.ToString(System.Globalization.CultureInfo.InvariantCulture)),
                        new XAttribute("height", newSizeH.ToString(System.Globalization.CultureInfo.InvariantCulture))
                    );

                    var newInkEl = new XElement(ns + "InkDrawing",
                        new XAttribute("objectID", newId),
                        new XAttribute("lastModifiedTime", lastModified),
                        newPos,
                        newSize,
                        new XElement(ns + "Data", clusterIsf)
                    );

                    newInkElements.Add(newInkEl);
                    Log($"  Created cluster: newId={newId}, strokes={cluster.StrokeIndices.Count}, pos=({newPosX:F0},{newPosY:F0}), size=({newSizeW:F0}x{newSizeH:F0})");
                }

                if (newInkElements.Count == 0)
                    return 0;

                // Insert all new InkDrawings via UpdatePageContent
                var pageEl = new XElement(ns + "Page",
                    new XAttribute("ID", pageId)
                );
                foreach (var el in newInkElements)
                    pageEl.Add(el);

                var pageDoc = new XDocument(pageEl);
                string pageXml = pageDoc.ToString(SaveOptions.DisableFormatting);
                OneNoteApplication.UpdatePageContent(pageXml);

                // Delete the original merged InkDrawing
                OneNoteApplication.DeletePageContent(pageId, objectId);
                Log($"  Deleted original: {objectId}");

                return newInkElements.Count;
            }
            catch (Exception ex)
            {
                Log($"HandlePartialSelection ERROR: {ex}");
                return 0;
            }
        }

        private void ExecuteAlign(AlignDirection direction)
        {
            try
            {
                if (OneNoteApplication == null)
                {
                    MessageBox.Show(Strings.AppNotAvailable);
                    return;
                }

                string pageId = OneNoteApplication.Windows.CurrentWindow.CurrentPageId;

                // Step 1: Get selection info using piSelection (fast ~20ms)
                OneNoteApplication.GetPageContent(pageId, out string xmlSelection, Microsoft.Office.Interop.OneNote.PageInfo.piSelection);

                var selSettings = new System.Xml.XmlReaderSettings { DtdProcessing = System.Xml.DtdProcessing.Ignore };
                XDocument docSel;
                using (var reader = System.Xml.XmlReader.Create(new System.IO.StringReader(xmlSelection ?? ""), selSettings))
                    docSel = XDocument.Load(reader);
                XNamespace ns = docSel.Root.Name.Namespace;

                // Get selected ink object IDs (marked with selected="all")
                var selectedObjectIds = new HashSet<string>(
                    docSel.Descendants(ns + "InkDrawing")
                          .Where(e => e.Attribute("selected")?.Value == "all")
                          .Select(e => e.Attribute("objectID")?.Value ?? "")
                          .Where(id => !string.IsNullOrEmpty(id))
                );

                // Check for partial selection - split merged InkDrawings if needed, then return
                if (CheckAndHandlePartialSelection(docSel, pageId, selSettings, ns, "Align"))
                    return;

                if (selectedObjectIds.Count == 0)
                {
                    try
                    {
                        var window = OneNoteApplication.Windows.CurrentWindow;
                        var hwnd = new IntPtr(Convert.ToInt64(window.WindowHandle));
                        MessageBox.Show(new OneNoteWindowOwner(hwnd), Strings.NoSelectionForDashed);
                    }
                    catch
                    {
                        MessageBox.Show(Strings.NoSelectionForDashed);
                    }
                    return;
                }

                if (selectedObjectIds.Count < 2)
                {
                    MessageBox.Show(Strings.IsChinese ? "请选择至少两个墨迹对象进行对齐。" : "Please select at least two ink objects to align.");
                    return;
                }

                // Step 2: Get page structure using piBasic (fast ~20ms)
                OneNoteApplication.GetPageContent(pageId, out string xmlBasic, Microsoft.Office.Interop.OneNote.PageInfo.piBasic);

                XDocument docBasic;
                using (var reader = System.Xml.XmlReader.Create(new System.IO.StringReader(xmlBasic ?? ""), selSettings))
                    docBasic = XDocument.Load(reader);

                // Build a list of selected ink elements with Position and Size
                var selectedInkElements = docBasic.Descendants(ns + "InkDrawing")
                    .Where(e => selectedObjectIds.Contains(e.Attribute("objectID")?.Value ?? ""))
                    .ToList();

                if (selectedInkElements.Count < 2)
                {
                    MessageBox.Show(Strings.IsChinese ? "请选择至少两个墨迹对象进行对齐。" : "Please select at least two ink objects to align.");
                    return;
                }

                // Step 3: Get ISF data and positions for each selected ink
                var objectIds = selectedInkElements
                        .Select(e => e.Attribute("objectID")?.Value ?? "")
                        .Where(id => !string.IsNullOrEmpty(id))
                        .ToArray();

                var inkDrawingYPositions = selectedInkElements
                        .Select(e => double.Parse(e.Element(ns + "Position")?.Attribute("y")?.Value ?? "0"))
                        .ToArray();

                var inkDrawingHeights = selectedInkElements
                        .Select(e => double.Parse(e.Element(ns + "Size")?.Attribute("height")?.Value ?? "0"))
                        .ToArray();

                var inkDrawingXPositions = selectedInkElements
                        .Select(e => double.Parse(e.Element(ns + "Position")?.Attribute("x")?.Value ?? "0"))
                        .ToArray();

                var inkDrawingWidths = selectedInkElements
                        .Select(e => double.Parse(e.Element(ns + "Size")?.Attribute("width")?.Value ?? "0"))
                        .ToArray();

                var isfDataArray = new string[objectIds.Length];
                for (int i = 0; i < objectIds.Length; i++)
                {
                    OneNoteApplication.GetBinaryPageContent(pageId, objectIds[i], out string isfBase64);
                    isfDataArray[i] = isfBase64 ?? "";
                }

                // Calculate collective bounding box of all selected strokes
                // Use point-based connectivity clustering to group strokes belonging to the same shape
                var clusters = InkAlignmentCluster.ClusterStrokesByConnectivity(isfDataArray, objectIds, inkDrawingXPositions, inkDrawingYPositions, inkDrawingWidths, inkDrawingHeights, 500.0, 20.0);

                if (clusters.Count == 0)
                {
                    MessageBox.Show(Strings.IsChinese ? "没有可对齐的墨迹。" : "No ink strokes to align.");
                    return;
                }

                Log($"ExecuteAlign: hierarchical clustering got {clusters.Count} clusters");

                // Calculate reference and offsets based on alignment direction
                double reference;
                bool isHorizontal = direction == AlignDirection.Left || direction == AlignDirection.Right;

                if (isHorizontal)
                {
                    // Left/Right alignment
                    if (direction == AlignDirection.Left)
                    {
                        // Left alignment: align all strokes' left edges to the leftmost (smallest X)
                        // Use page-level PositionX, not GroupX (which is ISF internal)
                        double minX = double.MaxValue;
                        for (int i = 0; i < objectIds.Length; i++)
                        {
                            if (inkDrawingXPositions[i] < minX) minX = inkDrawingXPositions[i];
                        }
                        reference = minX;
                    }
                    else
                    {
                        // Right alignment: align all strokes' right edges to the rightmost
                        // Right = PositionX + SizeWidth
                        double maxRight = double.MinValue;
                        for (int i = 0; i < objectIds.Length; i++)
                        {
                            double right = inkDrawingXPositions[i] + inkDrawingWidths[i];
                            if (right > maxRight) maxRight = right;
                        }
                        reference = maxRight;
                    }
                }
                else
                {
                    // Top/Bottom alignment
                    if (direction == AlignDirection.Top)
                    {
                        // Top alignment: align all strokes' tops to the highest (smallest Y)
                        double minTop = double.MaxValue;
                        for (int i = 0; i < objectIds.Length; i++)
                        {
                            if (inkDrawingYPositions[i] < minTop) minTop = inkDrawingYPositions[i];
                        }
                        reference = minTop;
                    }
                    else
                    {
                        // Bottom alignment: align all strokes' bottoms to the lowest bottom
                        double maxBottom = double.MinValue;
                        for (int i = 0; i < objectIds.Length; i++)
                        {
                            double bottom = inkDrawingYPositions[i] + inkDrawingHeights[i];
                            if (bottom > maxBottom) maxBottom = bottom;
                        }
                        reference = maxBottom;
                    }
                }

                Log($"ExecuteAlign: direction={direction}, reference={reference}, clusters={clusters.Count}");

                // Log all ink drawing positions
                for (int i = 0; i < objectIds.Length; i++)
                {
                    Log($"  InkDrawing: ObjectId={objectIds[i]}, PositionX={inkDrawingXPositions[i]}, PositionY={inkDrawingYPositions[i]}, SizeW={inkDrawingWidths[i]}, SizeH={inkDrawingHeights[i]}");
                }

                // Calculate offset for each object based on its cluster
                var inkOffsets = new Dictionary<string, double>();
                foreach (var cluster in clusters)
                {
                    double offset;
                    if (isHorizontal)
                    {
                        if (direction == AlignDirection.Left)
                        {
                            // Find cluster's left edge using page-level PositionX
                            double clusterLeft = double.MaxValue;
                            foreach (var pt in cluster.Points)
                            {
                                int idx = Array.IndexOf(objectIds, pt.ObjectId);
                                if (idx >= 0)
                                {
                                    if (inkDrawingXPositions[idx] < clusterLeft) clusterLeft = inkDrawingXPositions[idx];
                                }
                            }
                            offset = reference - clusterLeft;
                        }
                        else
                        {
                            // Right alignment: find cluster's right edge (max of PositionX + SizeWidth)
                            double clusterRight = double.MinValue;
                            foreach (var pt in cluster.Points)
                            {
                                int idx = Array.IndexOf(objectIds, pt.ObjectId);
                                if (idx >= 0 && idx < inkDrawingWidths.Length)
                                {
                                    double right = inkDrawingXPositions[idx] + inkDrawingWidths[idx];
                                    if (right > clusterRight) clusterRight = right;
                                }
                            }
                            offset = reference - clusterRight;
                        }
                        Log($"  Cluster: xOffset={offset}");
                    }
                    else
                    {
                        if (direction == AlignDirection.Top)
                        {
                            // Find cluster's top edge using page-level PositionY
                            double clusterTop = double.MaxValue;
                            foreach (var pt in cluster.Points)
                            {
                                int idx = Array.IndexOf(objectIds, pt.ObjectId);
                                if (idx >= 0)
                                {
                                    if (inkDrawingYPositions[idx] < clusterTop) clusterTop = inkDrawingYPositions[idx];
                                }
                            }
                            offset = reference - clusterTop;
                        }
                        else
                        {
                            // Bottom alignment: find cluster's bottom (max of PositionY + SizeHeight)
                            double clusterBottom = double.MinValue;
                            foreach (var pt in cluster.Points)
                            {
                                int idx = Array.IndexOf(objectIds, pt.ObjectId);
                                if (idx >= 0 && idx < inkDrawingHeights.Length)
                                {
                                    double bottom = inkDrawingYPositions[idx] + inkDrawingHeights[idx];
                                    if (bottom > clusterBottom) clusterBottom = bottom;
                                }
                            }
                            offset = reference - clusterBottom;
                        }
                        Log($"  Cluster: GroupY={cluster.GroupY}, yOffset={offset}");
                    }

                    foreach (var pt in cluster.Points)
                    {
                        Log($"    ObjectId={pt.ObjectId}");
                    }

                    if (Math.Abs(offset) < 0.01)
                        continue;

                    foreach (var pt in cluster.Points)
                    {
                        inkOffsets[pt.ObjectId] = offset;
                        Log($"    ObjectId={pt.ObjectId}, offset={offset}");
                    }
                }

                if (inkOffsets.Count == 0)
                    return;

                // Build modified ink elements - update Position X or Y based on direction, keep ISF data unchanged
                var inkXmlParts = new List<XElement>();
                for (int i = 0; i < selectedInkElements.Count; i++)
                {
                    var inkEl = selectedInkElements[i];
                    string objectId = inkEl.Attribute("objectID")?.Value;
                    if (string.IsNullOrEmpty(objectId) || !inkOffsets.TryGetValue(objectId, out double offset))
                        continue;

                    int idx = Array.IndexOf(objectIds, objectId);
                    if (idx < 0 || string.IsNullOrEmpty(isfDataArray[idx]))
                        continue;

                    double inkX = inkDrawingXPositions[i];
                    double inkY = inkDrawingYPositions[i];
                    double targetX = isHorizontal ? inkX + offset : inkX;
                    double targetY = isHorizontal ? inkY : inkY + offset;

                    string lastModified = inkEl.Attribute("lastModifiedTime")?.Value ?? "";

                    var newPos = new XElement(ns + "Position",
                        new XAttribute("x", targetX.ToString(System.Globalization.CultureInfo.InvariantCulture)),
                        new XAttribute("y", targetY.ToString(System.Globalization.CultureInfo.InvariantCulture))
                    );

                    var size = inkEl.Element(ns + "Size");

                    var inkXmlEl = new XElement(ns + "InkDrawing",
                        new XAttribute("objectID", objectId),
                        new XAttribute("lastModifiedTime", lastModified),
                        newPos,
                        size,
                        new XElement(ns + "Data", isfDataArray[idx])
                    );

                    inkXmlParts.Add(inkXmlEl);
                }

                if (inkXmlParts.Count == 0)
                    return;

                Log($"ExecuteAlign: Updating page with {inkXmlParts.Count} ink elements");
                UpdatePage(pageId, ns, inkXmlParts);
            }
            catch (Exception ex)
            {
                Log($"ExecuteAlign ERROR: {ex}");
                MessageBox.Show(string.Format(Strings.ErrorAlign, ex.Message));
            }
        }

        private void BuildModifiedInkXml(XElement inkEl, string[] objectIds, string[] isfDataArray, double yOffset, XNamespace ns, List<XElement> inkXmlParts)
        {
            string objectId = inkEl.Attribute("objectID")?.Value;
            string lastModified = inkEl.Attribute("lastModifiedTime")?.Value ?? "";
            var pos = inkEl.Element(ns + "Position");
            var size = inkEl.Element(ns + "Size");

            if (pos == null || size == null)
                return;

            double inkX = double.Parse(pos.Attribute("x")?.Value ?? "0");
            double inkY = double.Parse(pos.Attribute("y")?.Value ?? "0");
            double targetY = inkY + yOffset;

            int idx = Array.IndexOf(objectIds, objectId);
            if (idx < 0 || string.IsNullOrEmpty(isfDataArray[idx]))
                return;

            string movedBase64 = InkDashedConverter.MoveStroke(isfDataArray[idx], 0, yOffset);
            if (string.IsNullOrEmpty(movedBase64))
                return;

            var newPos = new XElement(ns + "Position",
                new XAttribute("x", inkX.ToString(System.Globalization.CultureInfo.InvariantCulture)),
                new XAttribute("y", targetY.ToString(System.Globalization.CultureInfo.InvariantCulture))
            );

            var inkXmlEl = new XElement(ns + "InkDrawing",
                new XAttribute("objectID", objectId),
                new XAttribute("lastModifiedTime", lastModified),
                newPos,
                size,
                new XElement(ns + "Data", movedBase64)
            );
            inkXmlParts.Add(inkXmlEl);
        }

        private void UpdatePage(string pageId, XNamespace ns, List<XElement> inkXmlParts)
        {
            var pageEl = new XElement(ns + "Page",
                new XAttribute("ID", pageId)
            );
            foreach (var inkEl in inkXmlParts)
                pageEl.Add(inkEl);

            var pageDoc = new XDocument(pageEl);
            string pageXml = pageDoc.ToString(SaveOptions.DisableFormatting);
            OneNoteApplication.UpdatePageContent(pageXml);
        }

        /// <summary>
        /// Button click handler for deleting ink strokes by selected color.
        /// Parses ISF (Ink Serialized Format) data from each InkDrawing to extract
        /// accurate stroke colors, then deletes matching strokes.
        /// If the user has ink selected, only selected ink is considered.
        /// </summary>
        /// <param name="control">The ribbon control that triggered the action.</param>
        /// <summary>
        /// Deletes whole InkDrawing objects that match the chosen color.
        /// For stroke-level erasing (keeping other colors in the same object),
        /// use the Color Eraser button instead.
        /// </summary>
        public void SelectInkColorButtonClicked(IRibbonControl control)
        {
            try
            {
                if (OneNoteApplication == null)
                {
                    MessageBox.Show(Strings.AppNotAvailable);
                    return;
                }

                string pageId = OneNoteApplication.Windows.CurrentWindow.CurrentPageId;
                var selSettings = new System.Xml.XmlReaderSettings { DtdProcessing = System.Xml.DtdProcessing.Ignore };

                OneNoteApplication.GetPageContent(pageId, out string xmlSelection, Microsoft.Office.Interop.OneNote.PageInfo.piSelection);
                XDocument docSel;
                using (var reader = System.Xml.XmlReader.Create(new System.IO.StringReader(xmlSelection ?? ""), selSettings))
                    docSel = XDocument.Load(reader);
                XNamespace ns = docSel.Root.Name.Namespace;

                var selectedObjectIds = new HashSet<string>(
                    docSel.Descendants(ns + "InkDrawing")
                          .Where(e => e.Attribute("selected")?.Value == "all")
                          .Select(e => e.Attribute("objectID")?.Value ?? "")
                          .Where(id => !string.IsNullOrEmpty(id))
                );
                bool hasSelection = selectedObjectIds.Count > 0;

                if (CheckAndHandlePartialSelection(docSel, pageId, selSettings, ns, "SelectInkColor"))
                    return;

                OneNoteApplication.GetPageContent(pageId, out string xmlBasic, Microsoft.Office.Interop.OneNote.PageInfo.piBasic);
                XDocument docBasic;
                using (var reader = System.Xml.XmlReader.Create(new System.IO.StringReader(xmlBasic ?? ""), selSettings))
                    docBasic = XDocument.Load(reader);

                var allInkElements = docBasic.Descendants(ns + "InkDrawing").ToList();
                if (allInkElements.Count == 0)
                {
                    MessageBox.Show(Strings.NoInkStrokes);
                    return;
                }

                if (!hasSelection)
                {
                    try
                    {
                        var window = OneNoteApplication.Windows.CurrentWindow;
                        var hwnd = new IntPtr(Convert.ToInt64(window.WindowHandle));
                        MessageBox.Show(new OneNoteWindowOwner(hwnd), Strings.NoSelectionForDashed);
                    }
                    catch
                    {
                        MessageBox.Show(Strings.NoSelectionForDashed);
                    }
                    return;
                }

                // Fast path: most InkDrawing elements carry a quickStyleIndex that maps
                // straight to a color in the page XML, so no COM round-trip is needed.
                var quickStyleMap = new Dictionary<int, string>();
                foreach (var def in docBasic.Descendants(ns + "QuickStyleDef"))
                {
                    var idxAttr = def.Attribute("index");
                    var colorAttr = def.Attribute("color");
                    if (idxAttr != null && colorAttr != null && int.TryParse(idxAttr.Value, out int qsIndex))
                        quickStyleMap[qsIndex] = NormalizeColor(colorAttr.Value);
                }

                var colorObjectIds = new Dictionary<string, List<string>>(StringComparer.OrdinalIgnoreCase);
                var unresolved = new List<string>();

                foreach (var el in allInkElements)
                {
                    string objectId = el.Attribute("objectID")?.Value ?? "";
                    if (string.IsNullOrEmpty(objectId) || !selectedObjectIds.Contains(objectId))
                        continue;

                    string xmlColor = TryReadXmlColor(el, ns, quickStyleMap);
                    if (xmlColor != null)
                    {
                        if (!colorObjectIds.TryGetValue(xmlColor, out var list))
                            colorObjectIds[xmlColor] = list = new List<string>();
                        list.Add(objectId);
                    }
                    else
                    {
                        unresolved.Add(objectId);
                    }
                }

                // Slow path: serial over the cached host instance. OneNote's automation
                // object serializes internally, so parallel calls only add activation
                // cost, and calling it back from MTA threads is a deadlock risk.
                int fallbackSkipped = 0;
                var fallbackWatch = System.Diagnostics.Stopwatch.StartNew();

                foreach (string objectId in unresolved)
                {
                    try
                    {
                        OneNoteApplication.GetBinaryPageContent(pageId, objectId, out string isfBase64);
                        if (string.IsNullOrEmpty(isfBase64))
                        {
                            fallbackSkipped++;
                            Log($"SelectInkColor: empty ISF for {objectId}");
                            continue;
                        }

                        var isfColors = InkColorExtractor.ExtractInkColors(isfBase64);
                        if (isfColors.Count == 0)
                        {
                            fallbackSkipped++;
                            Log($"SelectInkColor: ISF parse failed for {objectId}");
                            continue;
                        }

                        string color = isfColors[0];
                        if (!colorObjectIds.TryGetValue(color, out var list))
                            colorObjectIds[color] = list = new List<string>();
                        list.Add(objectId);
                    }
                    catch (Exception ex)
                    {
                        fallbackSkipped++;
                        Log($"SelectInkColor: binary read failed for {objectId}: {ex.Message}");
                    }
                }

                fallbackWatch.Stop();
                Log($"SelectInkColor: {allInkElements.Count} ink(s), {colorObjectIds.Count} color(s), {unresolved.Count} ISF fallback(s), {fallbackSkipped} skipped, fallback {fallbackWatch.ElapsedMilliseconds}ms");

                if (colorObjectIds.Count == 0)
                {
                    MessageBox.Show(Strings.NoInkStrokesInSelection);
                    return;
                }

                using (var dialog = new ColorSelectionDialog(colorObjectIds.Keys.OrderByDescending(c => c).ToList()))
                {
                    try
                    {
                        var window = OneNoteApplication.Windows.CurrentWindow;
                        var hwnd = new IntPtr(Convert.ToInt64(window.WindowHandle));
                        dialog.ShowDialog(new OneNoteWindowOwner(hwnd));
                    }
                    catch
                    {
                        dialog.ShowDialog();
                    }

                    if (dialog.DialogResult != DialogResult.OK || dialog.SelectedColors.Count == 0)
                        return;

                    var idsToDelete = new List<string>();
                    foreach (string selectedColor in dialog.SelectedColors)
                    {
                        if (colorObjectIds.ContainsKey(selectedColor))
                            idsToDelete.AddRange(colorObjectIds[selectedColor]);
                    }

                    DeleteInkObjectsWithProgress(pageId, idsToDelete);
                }
            }
            catch (Exception ex)
            {
                Log($"SelectInkColorButtonClicked ERROR: {ex}");
                MessageBox.Show(string.Format(Strings.ErrorDelete, ex.Message));
            }
        }

        public void ColorEraserButtonClicked(IRibbonControl control)
        {
            try
            {
                if (OneNoteApplication == null)
                {
                    MessageBox.Show(Strings.AppNotAvailable);
                    return;
                }

                string pageId = OneNoteApplication.Windows.CurrentWindow.CurrentPageId;

                var selSettings = new System.Xml.XmlReaderSettings { DtdProcessing = System.Xml.DtdProcessing.Ignore };

                // Step 1: Get selection info using piSelection (fast ~20ms)
                OneNoteApplication.GetPageContent(pageId, out string xmlSelection, Microsoft.Office.Interop.OneNote.PageInfo.piSelection);

                XDocument docSel;
                using (var reader = System.Xml.XmlReader.Create(new System.IO.StringReader(xmlSelection ?? ""), selSettings))
                    docSel = XDocument.Load(reader);
                XNamespace ns = docSel.Root.Name.Namespace;

                var selectedObjectIds = new HashSet<string>(
                    docSel.Descendants(ns + "InkDrawing")
                          .Where(e => e.Attribute("selected")?.Value == "all")
                          .Select(e => e.Attribute("objectID")?.Value ?? "")
                          .Where(id => !string.IsNullOrEmpty(id))
                );
                bool hasSelection = selectedObjectIds.Count > 0;

                // Check for partial selection - split merged InkDrawings if needed, then return
                if (CheckAndHandlePartialSelection(docSel, pageId, selSettings, ns, "SelectInkColor"))
                    return;

                // Step 2: Get page structure using piBasic (fast ~20ms)
                OneNoteApplication.GetPageContent(pageId, out string xmlBasic, Microsoft.Office.Interop.OneNote.PageInfo.piBasic);

                XDocument docBasic;
                using (var reader = System.Xml.XmlReader.Create(new System.IO.StringReader(xmlBasic ?? ""), selSettings))
                    docBasic = XDocument.Load(reader);

                var allInkElements = docBasic.Descendants(ns + "InkDrawing").ToList();
                if (allInkElements.Count == 0)
                {
                    MessageBox.Show(Strings.NoInkStrokes);
                    return;
                }

                // With a selection only those inks are checked; without one the whole
                // page is scanned, so the eraser works without lassoing first.
                var inksToCheck = hasSelection
                    ? allInkElements.Where(e => selectedObjectIds.Contains(e.Attribute("objectID")?.Value ?? "")).ToList()
                    : allInkElements.ToList();

                // Step 3: Get binary data for each ink in parallel, with per-stroke colors
                var objectIds = inksToCheck
                    .Select(e => e.Attribute("objectID")?.Value ?? "")
                    .Where(id => !string.IsNullOrEmpty(id))
                    .ToList();

                var parallelResults = new System.Collections.Concurrent.ConcurrentDictionary<string, InkStrokeInfo>(StringComparer.OrdinalIgnoreCase);

                System.Threading.Tasks.Parallel.ForEach(objectIds,
                    new System.Threading.Tasks.ParallelOptions { MaxDegreeOfParallelism = 8 },
                    objectId =>
                {
                    var app = (Application)Activator.CreateInstance(System.Type.GetTypeFromProgID("OneNote.Application"));
                    app.GetBinaryPageContent(pageId, objectId, out string isfBase64);
                    if (!string.IsNullOrEmpty(isfBase64))
                    {
                        var strokeColors = InkColorExtractor.GetStrokeColors(isfBase64);
                        if (strokeColors.Count > 0)
                        {
                            parallelResults[objectId] = new InkStrokeInfo
                            {
                                Isf = isfBase64,
                                StrokeColors = strokeColors,
                            };
                        }
                    }
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(app);
                });

                // Aggregate stroke counts per color across every selected ink
                var colorStrokeCounts = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
                foreach (var kvp in parallelResults)
                {
                    foreach (string color in kvp.Value.StrokeColors)
                    {
                        int count;
                        colorStrokeCounts.TryGetValue(color, out count);
                        colorStrokeCounts[color] = count + 1;
                    }
                }

                if (colorStrokeCounts.Count == 0)
                {
                    MessageBox.Show(hasSelection ? Strings.NoInkStrokesInSelection : Strings.NoInkStrokes);
                    return;
                }

                var orderedColors = colorStrokeCounts
                    .OrderByDescending(kvp => kvp.Value)
                    .ThenBy(kvp => kvp.Key, StringComparer.OrdinalIgnoreCase)
                    .Select(kvp => kvp.Key)
                    .ToList();

                using (var dialog = new ColorSelectionDialog(orderedColors))
                {
                    try
                    {
                        var window = OneNoteApplication.Windows.CurrentWindow;
                        var hwnd = new IntPtr(Convert.ToInt64(window.WindowHandle));
                        dialog.ShowDialog(new OneNoteWindowOwner(hwnd));
                    }
                    catch
                    {
                        dialog.ShowDialog();
                    }

                    if (dialog.DialogResult != DialogResult.OK || dialog.SelectedColors.Count == 0)
                        return;

                    var selectedColors = new HashSet<string>(dialog.SelectedColors, StringComparer.OrdinalIgnoreCase);

                    // Step 4: Remove matching strokes per InkDrawing.
                    // Fully matched inks are deleted; partially matched inks are rewritten
                    // with only the non-matching strokes, keeping their original Position/Size.
                    var updatedInkElements = new List<XElement>();
                    var idsToDelete = new List<string>();

                    foreach (var kvp in parallelResults)
                    {
                        string objectId = kvp.Key;
                        InkStrokeInfo info = kvp.Value;

                        var removeIndices = new HashSet<int>();
                        for (int i = 0; i < info.StrokeColors.Count; i++)
                        {
                            if (selectedColors.Contains(info.StrokeColors[i]))
                                removeIndices.Add(i);
                        }

                        if (removeIndices.Count == 0)
                            continue;

                        if (removeIndices.Count == info.StrokeColors.Count)
                        {
                            idsToDelete.Add(objectId);
                            continue;
                        }

                        string newIsf = InkDashedConverter.RemoveStrokes(info.Isf, removeIndices);
                        if (newIsf == null)
                            continue;
                        if (newIsf.Length == 0)
                        {
                            idsToDelete.Add(objectId);
                            continue;
                        }

                        var inkEl = inksToCheck.FirstOrDefault(e => e.Attribute("objectID")?.Value == objectId);
                        if (inkEl == null || inkEl.Element(ns + "Position") == null || inkEl.Element(ns + "Size") == null)
                            continue;

                        updatedInkElements.Add(new XElement(ns + "InkDrawing",
                            new XAttribute("objectID", objectId),
                            new XAttribute("lastModifiedTime", inkEl.Attribute("lastModifiedTime")?.Value ?? ""),
                            new XElement(inkEl.Element(ns + "Position")),
                            new XElement(inkEl.Element(ns + "Size")),
                            new XElement(ns + "Data", newIsf)
                        ));
                    }

                    // Commit all rewritten inks in one update, then delete fully erased inks
                    if (updatedInkElements.Count > 0)
                    {
                        var pageEl = new XElement(ns + "Page",
                            new XAttribute("ID", pageId)
                        );
                        foreach (var el in updatedInkElements)
                            pageEl.Add(el);

                        OneNoteApplication.UpdatePageContent(new XDocument(pageEl).ToString(SaveOptions.DisableFormatting));
                    }

                    DeleteInkObjectsWithProgress(pageId, idsToDelete);

                    Log($"SelectInkColor: erased {selectedColors.Count} color(s), rewrote {updatedInkElements.Count} ink(s), deleted {idsToDelete.Count} ink(s)");
                }
            }
            catch (Exception ex)
            {
                Log($"SelectInkColorButtonClicked ERROR: {ex}");
                MessageBox.Show(string.Format(Strings.ErrorDelete, ex.Message));
            }
        }

        // ===== Annotation mode =====
        // A snapshot of per-ink stroke fingerprints taken when annotation mode starts.
        // Strokes that appear afterwards are treated as annotation strokes; when the
        // user finishes, they choose to keep or discard them.

        private AnnotationSnapshot _annotationSnapshot;
        private System.Threading.Tasks.Task _annotationCaptureTask;

        // Deletes pile up in the OneNote host; track how many this session has done
        // for diagnostics. Degradation itself is detected by per-delete timing.
        private static int _deletedInSession;

        private sealed class AnnotationSnapshot
        {
            public string PageId;
            // Per-stroke fingerprints recorded when annotation starts, so strokes drawn
            // into an existing InkDrawing can still be told apart at the end. Reading
            // them is the expensive part, hence the parallel capture below.
            // Written by the background capture task, read by EndAnnotation.
            public System.Collections.Concurrent.ConcurrentDictionary<string, List<string>> FingerprintsByObjectId =
                new System.Collections.Concurrent.ConcurrentDictionary<string, List<string>>(StringComparer.OrdinalIgnoreCase);
            public Dictionary<string, string> LastModifiedByObjectId =
                new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        }

        public void AnnotationButtonClicked(IRibbonControl control)
        {
            try
            {
                if (OneNoteApplication == null)
                {
                    MessageBox.Show(Strings.AppNotAvailable);
                    return;
                }

                if (_annotationSnapshot == null)
                    BeginAnnotation();
                else
                    EndAnnotation();
            }
            catch (Exception ex)
            {
                Log($"AnnotationButtonClicked ERROR: {ex}");
                _annotationSnapshot = null;
                MessageBox.Show(string.Format(Strings.ErrorAnnotation, ex.Message));
                InvalidateAnnotationButton();
            }
        }

        private void BeginAnnotation()
        {
            string pageId = OneNoteApplication.Windows.CurrentWindow.CurrentPageId;
            var snapshot = new AnnotationSnapshot { PageId = pageId };

            var selSettings = new System.Xml.XmlReaderSettings { DtdProcessing = System.Xml.DtdProcessing.Ignore };
            OneNoteApplication.GetPageContent(pageId, out string xmlBasic, Microsoft.Office.Interop.OneNote.PageInfo.piBasic);

            XDocument docBasic;
            using (var reader = System.Xml.XmlReader.Create(new System.IO.StringReader(xmlBasic ?? ""), selSettings))
                docBasic = XDocument.Load(reader);
            XNamespace ns = docBasic.Root.Name.Namespace;

            // Capture only the object list: reading every ISF here cost ~4s on a
            // 235-ink page and is unnecessary, because strokes drawn in annotation
            // mode show up as new InkDrawings.
            var inkItems = docBasic.Descendants(ns + "InkDrawing")
                .Select(e => new
                {
                    Id = e.Attribute("objectID")?.Value,
                    Modified = e.Attribute("lastModifiedTime")?.Value ?? "",
                })
                .Where(x => !string.IsNullOrEmpty(x.Id))
                .ToList();

            foreach (var item in inkItems)
                snapshot.LastModifiedByObjectId[item.Id] = item.Modified;

            _annotationSnapshot = snapshot;
            // No modal confirmation here: the button label flips to "结束注解",
            // which is feedback enough and avoids a dialog hiding behind OneNote.
            InvalidateAnnotationButton();
            Log($"BeginAnnotation: page={pageId}, inks={inkItems.Count}, capture starting in background");

            // Reading 235 ISFs takes ~4s and OneNote's COM does not parallelize, so the
            // click must not wait for it. Capture the baseline in the background while
            // the user draws; EndAnnotation waits for it before comparing.
            var captureItems = inkItems.Select(x => x.Id).ToList();
            var captureSnapshot = snapshot;
            _annotationCaptureTask = System.Threading.Tasks.Task.Run(
                () => CaptureAnnotationFingerprints(pageId, captureItems, captureSnapshot));
        }

        /// <summary>
        /// Background half of BeginAnnotation: records per-stroke fingerprints so strokes
        /// drawn into an existing InkDrawing can still be told apart.
        /// </summary>
        private void CaptureAnnotationFingerprints(string pageId, List<string> objectIds, AnnotationSnapshot snapshot)
        {
            var watch = System.Diagnostics.Stopwatch.StartNew();
            int captured = 0;
            int consecutiveFailures = 0;

            foreach (string objectId in objectIds)
            {
                try
                {
                    var app = (Application)Activator.CreateInstance(System.Type.GetTypeFromProgID("OneNote.Application"));
                    try
                    {
                        app.GetBinaryPageContent(pageId, objectId, out string isf);
                        if (!string.IsNullOrEmpty(isf))
                        {
                            snapshot.FingerprintsByObjectId[objectId] = InkDashedConverter.GetStrokeFingerprints(isf);
                            captured++;
                        }
                        consecutiveFailures = 0;
                    }
                    finally
                    {
                        System.Runtime.InteropServices.Marshal.ReleaseComObject(app);
                    }
                }
                catch
                {
                    // If the host stops answering (closed, crashed) every remaining read
                    // would just wait for an RPC timeout, so give up early.
                    consecutiveFailures++;
                    if (consecutiveFailures >= 3)
                    {
                        Log("BeginAnnotation: background capture aborted, the OneNote host appears to be gone");
                        break;
                    }
                }
            }

            watch.Stop();
            Log($"BeginAnnotation: background capture done, {captured}/{objectIds.Count} ink(s) in {watch.ElapsedMilliseconds}ms");
        }

        private void EndAnnotation()
        {
            var snapshot = _annotationSnapshot;
            if (snapshot == null)
                return;

            // The baseline capture started in BeginAnnotation runs in the background;
            // wait for it before comparing. Normally it finished while the user drew.
            var captureTask = _annotationCaptureTask;
            if (captureTask != null)
            {
                var waitWatch = System.Diagnostics.Stopwatch.StartNew();
                bool finished = false;
                try { finished = captureTask.Wait(TimeSpan.FromSeconds(30)); }
                catch { }
                _annotationCaptureTask = null;

                // If the host vanished the baseline is incomplete; comparing against it
                // would be misleading, so drop the snapshot and tell the user.
                if (!finished || captureTask.IsFaulted)
                {
                    _annotationSnapshot = null;
                    InvalidateAnnotationButton();
                    ShowNoteMessage(Strings.AnnotationHostGone);
                    return;
                }

                Log($"EndAnnotation: waited {waitWatch.ElapsedMilliseconds}ms for baseline capture");
            }

            string pageId = OneNoteApplication.Windows.CurrentWindow.CurrentPageId;
            if (!string.Equals(pageId, snapshot.PageId, StringComparison.OrdinalIgnoreCase))
            {
                _annotationSnapshot = null;
                ShowNoteMessage(Strings.AnnotationPageChanged);
                InvalidateAnnotationButton();
                return;
            }

            var selSettings = new System.Xml.XmlReaderSettings { DtdProcessing = System.Xml.DtdProcessing.Ignore };
            OneNoteApplication.GetPageContent(pageId, out string xmlBasic, Microsoft.Office.Interop.OneNote.PageInfo.piBasic);

            XDocument docBasic;
            using (var reader = System.Xml.XmlReader.Create(new System.IO.StringReader(xmlBasic ?? ""), selSettings))
                docBasic = XDocument.Load(reader);
            XNamespace ns = docBasic.Root.Name.Namespace;

            // Find strokes added since the snapshot. Inks whose lastModifiedTime is
            // unchanged are skipped without reading their ISF at all.
            var newIndicesByObject = new Dictionary<string, List<int>>(StringComparer.OrdinalIgnoreCase);
            var isfByObject = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            var strokeCountByObject = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            int totalNew = 0;
            int skipped = 0;

            foreach (var inkEl in docBasic.Descendants(ns + "InkDrawing"))
            {
                string objectId = inkEl.Attribute("objectID")?.Value;
                if (string.IsNullOrEmpty(objectId))
                    continue;

                string baselineModified;
                if (snapshot.LastModifiedByObjectId.TryGetValue(objectId, out baselineModified)
                    && string.Equals(inkEl.Attribute("lastModifiedTime")?.Value ?? "", baselineModified, StringComparison.Ordinal))
                {
                    skipped++;
                    continue;
                }

                string isf;
                try { OneNoteApplication.GetBinaryPageContent(pageId, objectId, out isf); }
                catch { continue; }
                if (string.IsNullOrEmpty(isf))
                    continue;

                List<string> baseline;
                snapshot.FingerprintsByObjectId.TryGetValue(objectId, out baseline);

                var current = InkDashedConverter.GetStrokeFingerprints(isf);
                var newIndices = InkDashedConverter.FindNewStrokeIndices(baseline, current);
                if (newIndices.Count == 0)
                    continue;

                newIndicesByObject[objectId] = newIndices;
                isfByObject[objectId] = isf;
                strokeCountByObject[objectId] = current.Count;
                totalNew += newIndices.Count;
            }

            Log($"EndAnnotation: skipped {skipped} unchanged, {newIndicesByObject.Count} ink(s) changed, {totalNew} new stroke(s)");

            if (totalNew == 0)
            {
                _annotationSnapshot = null;
                InvalidateAnnotationButton();
                ShowNoteMessage(Strings.AnnotationNothingNew);
                return;
            }

            DialogResult choice;
            try
            {
                var window = OneNoteApplication.Windows.CurrentWindow;
                var hwnd = new IntPtr(Convert.ToInt64(window.WindowHandle));
                choice = MessageBox.Show(new OneNoteWindowOwner(hwnd),
                    Strings.AnnotationPrompt(totalNew),
                    Strings.AnnotationPromptTitle,
                    MessageBoxButtons.YesNoCancel,
                    MessageBoxIcon.Question);
            }
            catch
            {
                choice = MessageBox.Show(
                    Strings.AnnotationPrompt(totalNew),
                    Strings.AnnotationPromptTitle,
                    MessageBoxButtons.YesNoCancel,
                    MessageBoxIcon.Question);
            }

            if (choice == DialogResult.Cancel)
            {
                // Stay in annotation mode with the original snapshot.
                return;
            }

            if (choice == DialogResult.No)
            {
                _annotationSnapshot = null;
                Log("EndAnnotation: kept the annotation strokes");
                InvalidateAnnotationButton();
                return;
            }

            // Discard the new strokes: a fully-new ink is deleted whole, otherwise the
            // InkDrawing is rewritten with only the untouched strokes kept.
            var updatedInkElements = new List<XElement>();
            var idsToDelete = new List<string>();

            foreach (var kvp in newIndicesByObject)
            {
                string objectId = kvp.Key;
                List<int> indices = kvp.Value;

                if (indices.Count >= strokeCountByObject[objectId])
                {
                    idsToDelete.Add(objectId);
                    continue;
                }

                string newIsf = InkDashedConverter.RemoveStrokes(isfByObject[objectId], new HashSet<int>(indices));
                if (newIsf == null)
                    continue;
                if (newIsf.Length == 0)
                {
                    idsToDelete.Add(objectId);
                    continue;
                }

                var inkEl = docBasic.Descendants(ns + "InkDrawing")
                    .FirstOrDefault(e => e.Attribute("objectID")?.Value == objectId);
                if (inkEl == null)
                    continue;

                var posEl = inkEl.Element(ns + "Position");
                var sizeEl = inkEl.Element(ns + "Size");
                if (posEl == null || sizeEl == null)
                    continue;

                updatedInkElements.Add(new XElement(ns + "InkDrawing",
                    new XAttribute("objectID", objectId),
                    new XAttribute("lastModifiedTime", inkEl.Attribute("lastModifiedTime")?.Value ?? ""),
                    new XElement(posEl),
                    new XElement(sizeEl),
                    new XElement(ns + "Data", newIsf)
                ));
            }

            if (updatedInkElements.Count > 0)
            {
                var pageEl = new XElement(ns + "Page",
                    new XAttribute("ID", pageId)
                );
                foreach (var el in updatedInkElements)
                    pageEl.Add(el);

                OneNoteApplication.UpdatePageContent(new XDocument(pageEl).ToString(SaveOptions.DisableFormatting));
            }

            DeleteInkObjectsWithProgress(pageId, idsToDelete);

            _annotationSnapshot = null;
            Log($"EndAnnotation: discarded {totalNew} stroke(s), rewrote {updatedInkElements.Count} ink(s), deleted {idsToDelete.Count} ink(s)");
            InvalidateAnnotationButton();
        }

        /// <summary>
        /// Simple non-modal progress window shown while deleting many ink objects.
        /// Mass deletes can take many seconds on some builds, so the user needs to
        /// see that something is happening.
        /// </summary>
        private sealed class DeleteProgressForm : Form
        {
            private readonly ProgressBar _bar;
            private readonly Label _label;
            private readonly int _total;

            public DeleteProgressForm(int total)
            {
                _total = Math.Max(total, 1);
                Text = Strings.DeleteProgressTitle;
                FormBorderStyle = FormBorderStyle.FixedSingle;
                StartPosition = FormStartPosition.CenterParent;
                MaximizeBox = false;
                MinimizeBox = false;
                ShowInTaskbar = false;
                ControlBox = false;
                ClientSize = new Size(340, 84);

                _label = new Label
                {
                    Left = 12,
                    Top = 12,
                    Width = 316,
                    Height = 20,
                    Text = string.Format(Strings.DeleteProgressFormat, 0, total),
                };
                _bar = new ProgressBar
                {
                    Left = 12,
                    Top = 42,
                    Width = 316,
                    Height = 22,
                    Minimum = 0,
                    Maximum = _total,
                };
                Controls.Add(_label);
                Controls.Add(_bar);
            }

            public void SetProgress(int done)
            {
                _bar.Value = Math.Min(done, _total);
                _label.Text = string.Format(Strings.DeleteProgressFormat, done, _total);
            }
        }

        /// <summary>
        /// Deletes the given object ids with progress feedback and throttling.
        /// Stops early when the host stops answering.
        /// </summary>
        private void DeleteInkObjectsWithProgress(string pageId, List<string> idsToDelete)
        {
            if (idsToDelete == null || idsToDelete.Count == 0)
                return;

            DeleteProgressForm progress = null;
            if (idsToDelete.Count >= 3)
            {
                try
                {
                    progress = new DeleteProgressForm(idsToDelete.Count);
                    var window = OneNoteApplication.Windows.CurrentWindow;
                    var hwnd = new IntPtr(Convert.ToInt64(window.WindowHandle));
                    progress.Show(new OneNoteWindowOwner(hwnd));
                }
                catch
                {
                    try { progress?.Show(); } catch { }
                }
            }

            int done = 0;
            int consecutiveFailures = 0;
            int slowStreak = 0;
            bool degradedAbort = false;
            var batchWatch = System.Diagnostics.Stopwatch.StartNew();
            try
            {
                foreach (string objectId in idsToDelete)
                {
                    var itemWatch = System.Diagnostics.Stopwatch.StartNew();
                    try
                    {
                        OneNoteApplication.DeletePageContent(pageId, objectId);
                        consecutiveFailures = 0;
                        itemWatch.Stop();
                        done++;   // only count actual successes
                    }
                    catch (Exception ex)
                    {
                        itemWatch.Stop();
                        consecutiveFailures++;
                        Log($"DeletePageContent failed for {objectId}: {ex.Message}");
                        if (consecutiveFailures >= 2)
                        {
                            Log("Deletes aborted: the OneNote host appears to be gone");
                            break;
                        }
                        continue;
                    }

                    try { progress?.SetProgress(done); } catch { }

                    // Circuit breaker: when single deletes suddenly take far longer,
                    // the host is degrading and will soon drop the RPC channel. Stop
                    // cleanly instead of letting it crash mid-batch.
                    if (itemWatch.ElapsedMilliseconds > 500)
                        slowStreak++;
                    else
                        slowStreak = 0;

                    if (slowStreak >= 3)
                    {
                        Log($"Deletes aborted: {slowStreak} consecutive deletes over 500ms, host degrading");
                        degradedAbort = true;
                        break;
                    }

                    System.Windows.Forms.Application.DoEvents();

                    if (done % 10 == 0)
                    {
                        batchWatch.Stop();
                        Log($"DeleteInkObjectsWithProgress: {done}/{idsToDelete.Count} in {batchWatch.ElapsedMilliseconds}ms (last 10)");
                        batchWatch.Restart();
                        System.Threading.Thread.Sleep(100);
                    }
                    else
                    {
                        System.Threading.Thread.Sleep(5);
                    }
                }
            }
            finally
            {
                if (progress != null)
                {
                    try { progress.Close(); progress.Dispose(); } catch { }
                }
            }

            _deletedInSession += done;
            Log($"DeleteInkObjectsWithProgress: {done}/{idsToDelete.Count} deleted (session total {_deletedInSession})");

            if (degradedAbort)
                ShowNoteMessage(string.Format(Strings.DeletePausedHostDegrading, done, idsToDelete.Count));
        }

        /// <summary>
        /// Shows a message owned by the OneNote window so it cannot end up hidden
        /// behind it and look like a freeze.
        /// </summary>
        private void ShowNoteMessage(string text)
        {
            try
            {
                var window = OneNoteApplication.Windows.CurrentWindow;
                var hwnd = new IntPtr(Convert.ToInt64(window.WindowHandle));
                MessageBox.Show(new OneNoteWindowOwner(hwnd), text, "OneInk",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch
            {
                MessageBox.Show(text, "OneInk", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }

        /// <summary>
        /// Refreshes the annotation button label.
        /// Office documents that calling InvalidateControl synchronously from inside a
        /// ribbon callback (onAction) can hang the whole ribbon, so the refresh is
        /// deferred to a timer tick on the UI thread instead.
        /// </summary>
        private void InvalidateAnnotationButton()
        {
            try
            {
                if (_ribbon == null)
                    return;

                // Never invalidate synchronously from inside a ribbon callback: Office
                // documents that it can leave the ribbon unresponsive. Posting to the
                // message loop keeps the call off the callback stack but still updates
                // the button right after the click returns.
                var ctx = System.Threading.SynchronizationContext.Current;
                if (ctx != null)
                {
                    ctx.Post(_ =>
                    {
                        try { _ribbon.InvalidateControl("buttonAnnotation"); }
                        catch { }
                    }, null);
                }
                else
                {
                    _ribbon.InvalidateControl("buttonAnnotation");
                }
            }
            catch { }
        }

        /// <summary>
        /// Normalizes a color string from OneNote XML ("FF336699", "336699", "#336699")
        /// into "#RRGGBB" so it matches the values returned by InkColorExtractor.
        /// </summary>
        private static string NormalizeColor(string raw)
        {
            if (string.IsNullOrEmpty(raw))
                return null;

            raw = raw.Trim().TrimStart('#');
            if (raw.Length == 8)
                raw = raw.Substring(2); // strip alpha
            if (raw.Length != 6)
                return null;
            foreach (char ch in raw)
            {
                if (!Uri.IsHexDigit(ch))
                    return null;
            }
            return "#" + raw.ToUpperInvariant();
        }

        /// <summary>
        /// Reads a color straight from the page XML: quickStyleIndex first, then a
        /// Stroke color attribute. Returns null when the XML carries no color, in
        /// which case the caller falls back to parsing the ISF payload.
        /// </summary>
        private static string TryReadXmlColor(XElement inkEl, XNamespace ns, Dictionary<int, string> quickStyleMap)
        {
            var qsiAttr = inkEl.Attribute("quickStyleIndex");
            if (qsiAttr != null && int.TryParse(qsiAttr.Value, out int qsi) && quickStyleMap.TryGetValue(qsi, out string qsColor))
                return qsColor;

            var strokeEl = inkEl.Element(ns + "Stroke");
            var strokeColor = strokeEl?.Attribute("color")?.Value;
            if (!string.IsNullOrEmpty(strokeColor))
                return NormalizeColor(strokeColor);

            return null;
        }

        /// <summary>
        /// ISF payload plus per-stroke color index for one InkDrawing.
        /// </summary>
        private sealed class InkStrokeInfo
        {
            public string Isf;
            public List<string> StrokeColors;
        }

        /// <summary>
        /// Fallback color extraction from XML attributes when ISF parsing is unavailable.
        /// </summary>
        private static string ExtractColorFromXml(XElement ink, XNamespace ns, XDocument doc)
        {
            // Try quickStyleIndex mapping via QuickStyleDef
            var quickStyleMap = new Dictionary<int, string>(32);
            foreach (var def in doc.Descendants(ns + "QuickStyleDef"))
            {
                var indexAttr = def.Attribute("index");
                var colorAttr = def.Attribute("color");
                if (indexAttr != null && colorAttr != null && int.TryParse(indexAttr.Value, out int idx))
                    quickStyleMap[idx] = colorAttr.Value;
            }

            var qsiAttr = ink.Attribute("quickStyleIndex");
            if (qsiAttr != null && int.TryParse(qsiAttr.Value, out int qsi) && quickStyleMap.TryGetValue(qsi, out string qsColor))
                return qsColor;

            // Try Stroke element color attribute
            var strokeEl = ink.Element(ns + "Stroke");
            if (strokeEl != null)
            {
                var strokeColor = strokeEl.Attribute("color")?.Value;
                if (!string.IsNullOrEmpty(strokeColor))
                    return strokeColor;
            }

            return "#000000";
        }

        /// <summary>
        /// Returns the localized label for a ribbon control.
        /// </summary>
        public string GetLabel(IRibbonControl control)
        {
            try
            {
                string label;
                switch (control.Id)
                {
                    case "tabOneInk": label = Strings.RibbonTabLabel; break;
                    case "groupInkTools": label = Strings.RibbonGroupLabel; break;
                    case "buttonClearInk": label = Strings.ButtonClearInkLabel; break;
                    case "buttonDeleteByColor": label = Strings.ButtonDeleteByColorLabel; break;
                    case "buttonColorEraser": label = Strings.ButtonColorEraserLabel; break;
                    case "buttonAnnotation": label = _annotationSnapshot == null ? Strings.AnnotationBeginLabel : Strings.AnnotationEndLabel; break;
                    case "buttonToDashed": label = GetCurrentDashedLabel(); break;
                    case "buttonSmooth": label = GetCurrentSmoothLabel(); break;
                    case "buttonAlign": label = GetCurrentAlignLabel(); break;
                    default: label = null; break;
                }
                return label;
            }
            catch (Exception ex)
            {
                Log($"GetLabel({control.Id}) ERROR: {ex.Message}");
                return null;
            }
        }

        /// <summary>
        /// Returns the localized screentip for a ribbon control.
        /// </summary>
        public string GetScreentip(IRibbonControl control)
        {
            try
            {
                string tip;
                switch (control.Id)
                {
                    case "buttonClearInk": tip = Strings.ButtonClearInkScreentip; break;
                    case "buttonDeleteByColor": tip = Strings.ButtonDeleteByColorScreentip; break;
                    case "buttonColorEraser": tip = Strings.ButtonColorEraserScreentip; break;
                    case "buttonAnnotation": tip = Strings.AnnotationBeginTip; break;
                    case "buttonToDashed": tip = Strings.ButtonToDashedScreentip; break;
                    case "buttonSmooth": tip = Strings.ButtonSmoothCurveScreentip; break;
                    case "buttonAlign":
                        string[] alignScreentips = { Strings.ButtonAlignTopScreentip, Strings.ButtonAlignBottomScreentip, Strings.ButtonAlignLeftScreentip, Strings.ButtonAlignRightScreentip };
                        tip = alignScreentips[_selectedAlignIndex];
                        break;
                    default: tip = null; break;
                }
                return tip;
            }
            catch (Exception ex)
            {
                Log($"GetScreentip({control.Id}) ERROR: {ex.Message}");
                return null;
            }
        }

        /// <summary>
        /// Called when Dense menu item is clicked.
        /// </summary>
        public void OnMenuDenseClicked(IRibbonControl control)
        {
            _selectedDensityIndex = 0;
            Log($"OnMenuDenseClicked");
            if (_ribbon != null)
                _ribbon.InvalidateControl("buttonToDashed");
        }

        /// <summary>
        /// Called when Medium menu item is clicked.
        /// </summary>
        public void OnMenuMediumClicked(IRibbonControl control)
        {
            _selectedDensityIndex = 1;
            Log($"OnMenuMediumClicked");
            if (_ribbon != null)
                _ribbon.InvalidateControl("buttonToDashed");
        }

        /// <summary>
        /// Called when Sparse menu item is clicked.
        /// </summary>
        public void OnMenuSparseClicked(IRibbonControl control)
        {
            _selectedDensityIndex = 2;
            Log($"OnMenuSparseClicked");
            if (_ribbon != null)
                _ribbon.InvalidateControl("buttonToDashed");
        }

        /// <summary>
        /// Called when Smooth Curve menu item is clicked.
        /// </summary>
        public void OnMenuSmoothCurveClicked(IRibbonControl control)
        {
            _selectedSmoothIndex = 0;
            Log($"OnMenuSmoothCurveClicked");
            if (_ribbon != null)
                _ribbon.InvalidateControl("buttonSmooth");
        }

        /// <summary>
        /// Called when Smooth Poly menu item is clicked.
        /// </summary>
        public void OnMenuSmoothPolyClicked(IRibbonControl control)
        {
            _selectedSmoothIndex = 1;
            Log($"OnMenuSmoothPolyClicked");
            if (_ribbon != null)
                _ribbon.InvalidateControl("buttonSmooth");
        }

        /// <summary>
        /// Button click handler for aligning selected ink.
        /// </summary>
        public void AlignInkButtonClicked(IRibbonControl control)
        {
            ExecuteAlign((AlignDirection)_selectedAlignIndex);
        }

        /// <summary>
        /// Called when Align Top menu item is clicked.
        /// </summary>
        public void OnMenuAlignTopClicked(IRibbonControl control)
        {
            _selectedAlignIndex = 0;
            Log($"OnMenuAlignTopClicked");
            if (_ribbon != null)
                _ribbon.InvalidateControl("buttonAlign");
        }

        /// <summary>
        /// Called when Align Bottom menu item is clicked.
        /// </summary>
        public void OnMenuAlignBottomClicked(IRibbonControl control)
        {
            _selectedAlignIndex = 1;
            Log($"OnMenuAlignBottomClicked");
            if (_ribbon != null)
                _ribbon.InvalidateControl("buttonAlign");
        }

        /// <summary>
        /// Called when Align Left menu item is clicked.
        /// </summary>
        public void OnMenuAlignLeftClicked(IRibbonControl control)
        {
            _selectedAlignIndex = 2;
            Log($"OnMenuAlignLeftClicked");
            if (_ribbon != null)
                _ribbon.InvalidateControl("buttonAlign");
        }

        /// <summary>
        /// Called when Align Right menu item is clicked.
        /// </summary>
        public void OnMenuAlignRightClicked(IRibbonControl control)
        {
            _selectedAlignIndex = 3;
            Log($"OnMenuAlignRightClicked");
            if (_ribbon != null)
                _ribbon.InvalidateControl("buttonAlign");
        }

        private static string GetCurrentDashedLabel()
        {
            string densityName;
            switch (_selectedDensityIndex)
            {
                case 0: densityName = Strings.DashedDense; break;
                case 2: densityName = Strings.DashedSparse; break;
                default: densityName = Strings.DashedMedium; break;
            }
            return $"{Strings.ButtonToDashedLabel}（{densityName}）";
        }

        private static string GetCurrentSmoothLabel()
        {
            string smoothName = _selectedSmoothIndex == 0 ? Strings.ButtonSmoothCurveLabel : Strings.ButtonSmoothPolyLabel;
            return $"{Strings.ButtonSmoothLabel}（{smoothName}）";
        }

        private static string GetCurrentAlignLabel()
        {
            string[] alignNames = { Strings.ButtonAlignTopLabel, Strings.ButtonAlignBottomLabel, Strings.ButtonAlignLeftLabel, Strings.ButtonAlignRightLabel };
            string alignName = alignNames[_selectedAlignIndex];
            return $"{Strings.ButtonAlignLabel}（{alignName}）";
        }

        /// <summary>
        /// Returns the appropriate image for the ToDashed button based on selected density.
        /// </summary>
        public IStream GetToDashedImage(IRibbonControl control)
        {
            string densityImage;
            switch (_selectedDensityIndex)
            {
                case 0: densityImage = "ToDashedDense.png"; break;
                case 2: densityImage = "ToDashedSparse.png"; break;
                default: densityImage = "ToDashedMedium.png"; break;
            }
            return GetImage(densityImage);
        }

        /// <summary>
        /// Returns the appropriate image for the Smooth button based on selected type.
        /// </summary>
        public IStream GetSmoothImage(IRibbonControl control)
        {
            string smoothImage = _selectedSmoothIndex == 0 ? "SmoothCurve.png" : "SmoothPoly.png";
            return GetImage(smoothImage);
        }

        public IStream GetAnnotationImage(IRibbonControl control)
        {
            return GetImage(_annotationSnapshot == null ? "Annotation.png" : "AnnotationActive.png");
        }

        /// <summary>
        /// Returns the appropriate image for the Align button based on selected type.
        /// </summary>
        public IStream GetAlignImage(IRibbonControl control)
        {
            string[] alignImages = { "AlignTop.png", "AlignBottom.png", "AlignLeft.png", "AlignRight.png" };
            return GetImage(alignImages[_selectedAlignIndex]);
        }

        /// <summary>
        /// Specified as the loadImage callback in Ribbon.xml, this method returns the
        /// image to display on the ribbon button.
        /// </summary>
        /// <param name="imageName">The name of the image to retrieve.</param>
        /// <returns>IStream containing the PNG image data.</returns>
        public IStream GetImage(string imageName)
        {
            try
            {
                var assemblyDir = Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location);
                var imagePath = Path.Combine(assemblyDir, "Resources", imageName);
                if (!File.Exists(imagePath))
                    imagePath = Path.Combine(assemblyDir, imageName);
                if (!File.Exists(imagePath))
                {
                    return null;
                }
                using (var bitmap = new Bitmap(imagePath))
                    return bitmap.GetReadOnlyStream();
            }
            catch
            {
                return null;
            }
        }
    }

    internal class OneNoteWindowOwner : IWin32Window
    {
        public OneNoteWindowOwner(IntPtr handle) { Handle = handle; }
        public IntPtr Handle { get; }
    }
}
