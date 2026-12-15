using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Xml.Linq;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;
using Office = Microsoft.Office.Core;
using Microsoft.Office.Interop.PowerPoint;

namespace PowerPointLatexPlugin
{
    public partial class ThisAddIn
    {

        // NEW: handles our own LaTeX field drawing mode
        private LatexFieldDrawer latexFieldDrawer;

        private PowerPoint.Shape activeLatexField = null;

        private bool isSwitchingLatexMode = false;

        private System.Windows.Forms.Timer latexPreviewTimer;
        private PowerPoint.Shape activeLatexPreview = null;

        private float lastPreviewLeft;
        private float lastPreviewTop;
        private float lastPreviewWidth;
        private float lastPreviewHeight;

        private string lastObservedLatexText = "";
        private string lastRenderedPreviewText = "";
        private DateTime lastLatexTextChangeTime;
        private bool previewNeedsRerender = false;
        private const int PreviewRenderDebounceMs = 50;

        private int activeLatexFieldId = -1;
        private PowerPoint.Slide activeLatexFieldSlide = null;

        private void ThisAddIn_Startup(object sender, System.EventArgs e)
        {
            // NEW
            latexFieldDrawer =
                new LatexFieldDrawer(this.Application);

            latexFieldDrawer.DrawingFinished += () =>
            {
                Globals.Ribbons.MathRibbon.ResetInsertLatexToggle();
            };

            this.Application.WindowSelectionChange +=
                Application_WindowSelectionChange;

            latexPreviewTimer = new System.Windows.Forms.Timer();

            latexPreviewTimer.Interval = 50;

            latexPreviewTimer.Tick += LatexPreviewTimer_Tick;
        }


        public void StartLatexFieldDrawing()
        {
            latexFieldDrawer.Start();
        }


        private void ThisAddIn_Shutdown(object sender, System.EventArgs e)
        {
            latexPreviewTimer?.Stop();
            latexPreviewTimer?.Dispose();

            latexFieldDrawer?.Dispose();
        }

        private void Application_WindowSelectionChange(
            PowerPoint.Selection selection)
        {

            if (isSwitchingLatexMode)
                return;

            CleanupDeletedLatexField();

            PowerPoint.Shape renderedShapeToOpen = null;

            try
            {
                if ((selection.Type ==
                    PowerPoint.PpSelectionType.ppSelectionShapes ||
                    selection.Type ==
                    PowerPoint.PpSelectionType.ppSelectionText)
                    && selection.ShapeRange.Count == 1)
                {
                    PowerPoint.Shape selectedShape =
                        selection.ShapeRange[1];

                    if (selectedShape.Tags["LatexRender"] == "true")
                    {
                        renderedShapeToOpen = selectedShape;
                    }
                }
            }
            catch
            {
            }

            PowerPoint.Shape currentLatexField = null;

            try
            {
                if (selection.Type ==
                        PowerPoint.PpSelectionType.ppSelectionShapes ||
                    selection.Type ==
                        PowerPoint.PpSelectionType.ppSelectionText)
                {
                    if (selection.ShapeRange.Count == 1)
                    {
                        PowerPoint.Shape shape =
                            selection.ShapeRange[1];

                        if (shape.Tags["LatexField"] == "true")
                        {
                            currentLatexField = shape;
                        }
                    }
                }
            }
            catch
            {
                // Aktives Feld nicht verlieren
            }


            // 1. Altes LaTeX-Feld wurde verlassen → Source speichern
            if (activeLatexField != null)
            {
                bool stillSameField =
                    currentLatexField != null &&
                    currentLatexField.Id == activeLatexField.Id;

                if (!stillSameField)
                {
                    isSwitchingLatexMode = true;

                    latexPreviewTimer.Stop();
                    activeLatexPreview = null;

                    previewNeedsRerender = false;
                    lastObservedLatexText = "";
                    lastRenderedPreviewText = "";

                    try
                    {
                        string latexSource =
                            activeLatexField.TextFrame.TextRange.Text;

                        activeLatexField.Tags.Add(
                            "LatexSource",
                            latexSource
                        );

                        PowerPoint.Slide slide = (PowerPoint.Slide)activeLatexField.Parent;

                        // Preview beim verlassen immer entfernen
                        DeleteExistingPreview(slide, activeLatexField.Id);

                        if (string.IsNullOrWhiteSpace(latexSource))
                        {
                            DeleteExistingRender(slide, activeLatexField.Id);

                            // Leeres Feld sichtbar lassen
                            activeLatexField.Visible = Office.MsoTriState.msoTrue;

                            // Grauer Rahmen
                            activeLatexField.Line.Visible = Office.MsoTriState.msoTrue;

                            activeLatexField.Line.ForeColor.RGB = 0xA0A0A0;
                            activeLatexField.Line.Weight = 1.0f;

                            activeLatexField.Tags.Add("LatexEmpty", "true");
                            activeLatexField.Tags.Add("LatexError", "false");
                        }
                        else
                        {

                            //Formel rendern
                            string imagePath = LatexRenderer.RenderToSvg(latexSource);

                            DeleteExistingRender(slide, activeLatexField.Id);

                            PowerPoint.Shape renderedFormula =
                                slide.Shapes.AddPicture(
                                    imagePath,
                                    Office.MsoTriState.msoFalse,
                                    Office.MsoTriState.msoTrue,
                                    activeLatexField.Left,
                                    activeLatexField.Top,
                                    -1,
                                    -1
                                );

                            FitShapeIntoLatexField(renderedFormula, activeLatexField);

                            // Rendering kennzeichnen
                            renderedFormula.Tags.Add("LatexRender", "true");

                            renderedFormula.Tags.Add(
                                "SourceShapeId",
                                activeLatexField.Id.ToString()
                            );

                            if (string.Equals(
                                activeLatexField.Tags["LatexError"],
                                "true", StringComparison.OrdinalIgnoreCase)
                            ||
                            string.Equals(activeLatexField.Tags["LatexEmpty"],
                            "true", StringComparison.OrdinalIgnoreCase)) 
                            {
                                activeLatexField.Line.Visible = Office.MsoTriState.msoFalse;

                                activeLatexField.Tags.Add("LatexError", "false");
                                activeLatexField.Tags.Add("LatexEmpty", "false");
                            }

                            // LaTeX-Quelltext verstecken
                            activeLatexField.Visible = Office.MsoTriState.msoFalse;
                        }
                    }
                    catch (Exception ex)
                    {
                        System.Diagnostics.Debug.WriteLine(
                            "LaTeX rendering failed: " + ex.Message);

                        try
                        {
                            // Quelltext sichtbar lassen
                            activeLatexField.Visible = Office.MsoTriState.msoTrue;

                            // Roten Fehlerramen anzeigen
                            activeLatexField.Line.Visible = Office.MsoTriState.msoTrue;

                            activeLatexField.Line.ForeColor.RGB = 255;
                            activeLatexField.Line.Weight = 1.5f;

                            activeLatexField.Tags.Add("LatexError", "true");
                        }
                        catch (Exception shapeException)
                        {
                            System.Diagnostics.Debug.WriteLine(shapeException.Message);
                        }
                    }
                    finally
                    {
                        activeLatexField = null;
                        activeLatexFieldSlide = null;
                        activeLatexFieldId = -1;
                        isSwitchingLatexMode = false;
                    }
                }
            }

            if (renderedShapeToOpen != null)
            {
                OpenLatexEditor(renderedShapeToOpen);
                return;
            }

            // 2. Neues LaTeX-Feld wurde ausgewählt
            if (currentLatexField != null)
            {
                bool isNewSelection =
                    activeLatexField == null ||
                    activeLatexField.Id != currentLatexField.Id;

                if (isNewSelection)
                {
                    activeLatexField = currentLatexField;

                    activeLatexFieldId = currentLatexField.Id;

                    activeLatexFieldSlide = (PowerPoint.Slide)currentLatexField.Parent;

                    try
                    {
                        string savedLatex =
                            currentLatexField.Tags["LatexSource"];
                    }
                    catch
                    {
                    }
                }
            }
        }

        private void OpenLatexEditor(PowerPoint.Shape renderedShape)
        {
            string sourceShapeIdText = renderedShape.Tags["SourceShapeId"];

            if (!int.TryParse(sourceShapeIdText, out int sourceShapeId))
                return;

            PowerPoint.Slide slide = this.Application.ActiveWindow.View.Slide;

            PowerPoint.Shape sourceShape = null;

            foreach (PowerPoint.Shape shape in slide.Shapes)
            {
                if (shape.Id == sourceShapeId)
                {
                    sourceShape = shape;
                    break;
                }
            }

            if (sourceShape == null)
                return;

            isSwitchingLatexMode = true;

            try
            {
                // Gerenderte Formel verstecken
                renderedShape.Visible = Office.MsoTriState.msoFalse;

                // Ursprüngliches LaTeX-Feld wieder anzeigen
                sourceShape.Visible = Office.MsoTriState.msoTrue;

                // Als aktives LaTeX-Feld merken
                activeLatexField = sourceShape;

                activeLatexFieldId = sourceShape.Id;

                activeLatexFieldSlide = (PowerPoint.Slide)sourceShape.Parent;

                // halbtransparente Formel-Vorschau erstellen
                activeLatexPreview =
                    CreateLatexPreview(sourceShape);

                // Aktuelle Position/Größe merken
                lastPreviewLeft = sourceShape.Left;
                lastPreviewTop = sourceShape.Top;
                lastPreviewWidth = sourceShape.Width;
                lastPreviewHeight = sourceShape.Height;

                string currentText = sourceShape.TextFrame.TextRange.Text;

                lastObservedLatexText = currentText;
                lastRenderedPreviewText = currentText;
                lastLatexTextChangeTime = DateTime.Now;
                previewNeedsRerender = false;

                // Live-Synchronisierung starten
                if (activeLatexPreview != null)
                {
                    latexPreviewTimer.Start();
                }

                // Shape auswählen
                sourceShape.Select(Office.MsoTriState.msoTrue);
            }
            finally
            {
                isSwitchingLatexMode = false;
            }
        }

        private void DeleteExistingRender(
            PowerPoint.Slide slide, int sourceShapeId)
        {
            for (int i = slide.Shapes.Count; i >= 1; i--)
            {
                PowerPoint.Shape shape = slide.Shapes[i];

                try
                {
                    bool isLatexRender = shape.Tags["LatexRender"] == "true";

                    bool belongsToSource = shape.Tags["SourceShapeId"] == sourceShapeId.ToString();

                    if (isLatexRender && belongsToSource)
                    {
                        shape.Delete();
                    }
                }
                catch
                {
                    // Shape ist kein LaTeX-Render -> ignorieren
                }
            }
        }

        private void LatexPreviewTimer_Tick(object sender, EventArgs e)
        {
            if (isSwitchingLatexMode)
                return;

            if (CleanupDeletedLatexField())
                return;

            if (activeLatexField == null ||
                activeLatexPreview == null)
            {
                return;
            }

            string currentText = activeLatexField.TextFrame.TextRange.Text;

            if (currentText != lastObservedLatexText)
            {
                lastObservedLatexText = currentText;
                lastLatexTextChangeTime = DateTime.Now;
                previewNeedsRerender = true;
            }

            if (previewNeedsRerender)
            {
                double idleMs = (DateTime.Now - lastLatexTextChangeTime).TotalMilliseconds;

                if (idleMs >= PreviewRenderDebounceMs)
                {
                    try
                    {
                        RebuildLatexPreview();

                        lastRenderedPreviewText = currentText;
                    }
                    catch (Exception ex)
                    {
                        System.Diagnostics.Debug.WriteLine(
                            "LaTeX preview rendering failed: " +
                            ex.Message);
                    }
                    finally
                    {
                        previewNeedsRerender = false;
                    }
                }
            }

            try
            {
                float currentLeft =
                    activeLatexField.Left;

                float currentTop =
                    activeLatexField.Top;

                float currentWidth =
                    activeLatexField.Width;

                float currentHeight =
                    activeLatexField.Height;

                bool changed =
                    Math.Abs(currentLeft - lastPreviewLeft) > 0.1f ||
                    Math.Abs(currentTop - lastPreviewTop) > 0.1f ||
                    Math.Abs(currentWidth - lastPreviewWidth) > 0.1f ||
                    Math.Abs(currentHeight - lastPreviewHeight) > 0.1f;

                if (!changed)
                    return;

                FitShapeIntoLatexField(
                    activeLatexPreview,
                    activeLatexField
                );

                lastPreviewLeft = currentLeft;
                lastPreviewTop = currentTop;
                lastPreviewWidth = currentWidth;
                lastPreviewHeight = currentHeight;
            }
            catch
            {
                latexPreviewTimer.Stop();
                activeLatexPreview = null;
            }
        }

        private PowerPoint.Shape CreateLatexPreview(
            PowerPoint.Shape sourceShape)
        {
            string latexSource =
                sourceShape.TextFrame.TextRange.Text;

            if (string.IsNullOrEmpty(latexSource))
                return null;

            PowerPoint.Slide slide =
                this.Application.ActiveWindow.View.Slide;

            string previewPath =
                LatexRenderer.RenderToSvg(
                    latexSource,
                    0.35
                );

            // Alte Preview erst nach erfolgreichem Rendering löschen
            DeleteExistingPreview(
                slide,
                sourceShape.Id
            );

            PowerPoint.Shape preview =
                slide.Shapes.AddPicture(
                    previewPath,
                    Office.MsoTriState.msoFalse,
                    Office.MsoTriState.msoTrue,
                    sourceShape.Left,
                    sourceShape.Top,
                    -1,
                    -1
                );

            FitShapeIntoLatexField(
                preview,
                sourceShape
            );

            preview.Tags.Add(
                "LatexPreview",
                "true"
            );

            preview.Tags.Add(
                "SourceShapeId",
                sourceShape.Id.ToString()
            );

            preview.ZOrder(
                Office.MsoZOrderCmd.msoSendBackward
            );

            return preview;
        }

        private void DeleteExistingPreview(PowerPoint.Slide slide, int sourceShapeId)
        {
            for (int i = slide.Shapes.Count; i >= 1; i--)
            {
                PowerPoint.Shape shape = slide.Shapes[i];

                try
                {
                    bool isPreview = shape.Tags["LatexPreview"] == "true";

                    bool belongsToSource = shape.Tags["SourceShapeId"] == sourceShapeId.ToString();

                    if(isPreview && belongsToSource)
                    {
                        shape.Delete();
                    }
                }
                catch
                {
                }     
            }
        }

        private void FitShapeIntoLatexField(
            PowerPoint.Shape shape,
            PowerPoint.Shape sourceShape)
        {
            float maxWidth = sourceShape.Width;
            float maxHeight = sourceShape.Height;

            float originalWidth = shape.Width;
            float originalHeight = shape.Height;

            float widthScale =
                maxWidth / originalWidth;

            float heightScale =
                maxHeight / originalHeight;

            float scaleFactor =
                Math.Min(widthScale, heightScale);

            // Wichtig:
            // Breite UND Höhe explizit proportional setzen
            shape.LockAspectRatio =
                Office.MsoTriState.msoFalse;

            shape.Width =
                originalWidth * scaleFactor;

            shape.Height =
                originalHeight * scaleFactor;

            // Im LaTeX-Feld zentrieren
            shape.Left =
                sourceShape.Left +
                (maxWidth - shape.Width) / 2;

            shape.Top =
                sourceShape.Top +
                (maxHeight - shape.Height) / 2;
        }

        private void RebuildLatexPreview()
        {
            if (activeLatexField == null)
                return;

            activeLatexPreview = CreateLatexPreview(activeLatexField);

            if (activeLatexPreview != null)
            {
                lastPreviewLeft = activeLatexField.Left;
                lastPreviewTop = activeLatexField.Top;
                lastPreviewWidth = activeLatexField.Width;
                lastPreviewHeight = activeLatexField.Height;
            }
        }


        private bool CleanupDeletedLatexField()
        {
            if (activeLatexField == null || activeLatexFieldSlide == null)
            {
                return false;
            }

            try
            {
                // Check ob Sourcefeld noch existiert
                foreach (PowerPoint.Shape shape in activeLatexFieldSlide.Shapes)
                {
                    if (shape.Id == activeLatexFieldId)
                        return false;
                }

                // Kein Sourcefeld mehr
                isSwitchingLatexMode = true;

                try
                {
                    latexPreviewTimer.Stop();

                    DeleteExistingPreview(activeLatexFieldSlide, activeLatexFieldId);

                    DeleteExistingRender(activeLatexFieldSlide, activeLatexFieldId);
                }
                finally
                {
                    activeLatexPreview = null;
                    activeLatexField = null;
                    activeLatexFieldSlide = null;
                    activeLatexFieldId = -1;

                    previewNeedsRerender = false;
                    lastObservedLatexText = "";
                    lastRenderedPreviewText = "";

                    isSwitchingLatexMode = false;
                }
                return true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine(
                    "LaTex cleanup failed: " + ex.Message);

                return false;
            }
        }

        #region VSTO generated code

        /// <summary>
        /// Required method for Designer support - do not modify
        /// the contents of this method with the code editor.
        /// </summary>
        private void InternalStartup()
        {
            this.Startup += new System.EventHandler(ThisAddIn_Startup);
            this.Shutdown += new System.EventHandler(ThisAddIn_Shutdown);
        }

        #endregion
    }
}