using System;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;
using Office = Microsoft.Office.Core;

namespace PowerPointLatexPlugin
{
    public partial class ThisAddIn
    {

        // Handles custom LaTeX field drawing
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
        private DateTime lastLatexTextChangeTime;
        private bool previewNeedsRerender = false;
        private const int PreviewRenderDebounceMs = 50;

        private int activeLatexFieldId = -1;
        private PowerPoint.Slide activeLatexFieldSlide = null;

        private void ThisAddIn_Startup(object sender, System.EventArgs e)
        {
            latexFieldDrawer = new LatexFieldDrawer(this.Application);

            latexFieldDrawer.DrawingFinished +=
                LatexFieldDrawer_DrawingFinished;

            latexPreviewTimer = new System.Windows.Forms.Timer();
            latexPreviewTimer.Interval = 50;
            latexPreviewTimer.Tick += LatexPreviewTimer_Tick;

            this.Application.WindowSelectionChange +=
                Application_WindowSelectionChange;
        }


        public void StartLatexFieldDrawing()
        {
            latexFieldDrawer.Start();
        }

        public void StopLatexFieldDrawing()
        {
            latexFieldDrawer?.Stop();
        }


        private void ThisAddIn_Shutdown(object sender, System.EventArgs e)
        {
            // Unsubscribe PowerPoint events
            try
            {
                this.Application.WindowSelectionChange -=
                    Application_WindowSelectionChange;
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine(
                    "Failed to unsubscribe selection event: " + ex);
            }

            // Stop and dispose preview timer
            if (latexPreviewTimer != null)
            {
                latexPreviewTimer.Stop();

                latexPreviewTimer.Tick -= LatexPreviewTimer_Tick;

                latexPreviewTimer.Dispose();
                latexPreviewTimer = null;
            }

            // Unsubscribe drawing event and dispose drawer
            if (latexFieldDrawer != null)
            {
                latexFieldDrawer.DrawingFinished -=
                    LatexFieldDrawer_DrawingFinished;

                latexFieldDrawer.Dispose();
                latexFieldDrawer = null;
            }
        }

        private void Application_WindowSelectionChange(
            PowerPoint.Selection selection)
        {

            if (isSwitchingLatexMode)
                return;

            CleanupDeletedLatexField();

            PowerPoint.Shape renderedShapeToOpen = null;
            PowerPoint.Shape currentLatexField = null;

            try
            {
                PowerPoint.PpSelectionType selectionType = selection.Type;

                if (selectionType == PowerPoint.PpSelectionType.ppSelectionShapes ||
                    selectionType == PowerPoint.PpSelectionType.ppSelectionText)
                {
                    PowerPoint.ShapeRange shapeRange = selection.ShapeRange;

                    if (shapeRange.Count == 1)
                    {
                        PowerPoint.Shape selectedShape = shapeRange[1];

                        if (HasTrueTag(selectedShape, "LatexRender"))
                        {
                            renderedShapeToOpen = selectedShape;
                        }

                        if (HasTrueTag(selectedShape, "LatexField"))
                        {
                            currentLatexField = selectedShape;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine(
                    "Failed to detect selected LaTeX shape: " + ex);
            }


            // Save and render the previous LaTeX field
            if (activeLatexField != null)
            {
                bool stillSameField =
                    IsSameLatexField(currentLatexField, activeLatexField);

                if (!stillSameField)
                {
                    isSwitchingLatexMode = true;

                    latexPreviewTimer.Stop();
                    activeLatexPreview = null;

                    previewNeedsRerender = false;
                    lastObservedLatexText = "";

                    PowerPoint.Shape renderedFormula = null;

                    try
                    {
                        string latexSource =
                            activeLatexField.TextFrame.TextRange.Text;

                        activeLatexField.Tags.Add(
                            "LatexSource",
                            latexSource
                        );

                        PowerPoint.Slide slide = (PowerPoint.Slide)activeLatexField.Parent;

                        // Remove preview when leaving the field
                        DeleteExistingPreview(slide, activeLatexField.Id);

                        if (string.IsNullOrWhiteSpace(latexSource))
                        {
                            DeleteExistingRender(slide, activeLatexField.Id);

                            // Keep empty field visible
                            activeLatexField.Visible = Office.MsoTriState.msoTrue;

                            // Display grey border
                            activeLatexField.Line.Visible = Office.MsoTriState.msoTrue;

                            activeLatexField.Line.ForeColor.RGB = 0xA0A0A0;
                            activeLatexField.Line.Weight = 1.0f;

                            activeLatexField.Tags.Add("LatexEmpty", "true");
                            activeLatexField.Tags.Add("LatexError", "false");
                        }
                        else
                        {
                            // Render LaTeX
                            string imagePath = LatexRenderer.RenderToSvg(latexSource);

                            renderedFormula = slide.Shapes.AddPicture(
                                imagePath,
                                Office.MsoTriState.msoFalse,
                                Office.MsoTriState.msoTrue,
                                activeLatexField.Left,
                                activeLatexField.Top,
                                -1,
                                -1
                            );

                            FitShapeIntoLatexField(renderedFormula, activeLatexField);

                            // Tag rendered formula
                            renderedFormula.Tags.Add("LatexRender", "true");

                            renderedFormula.Tags.Add(
                                "SourceShapeId",
                                activeLatexField.Id.ToString()
                            );

                            // Remove error or empty field border
                            if (HasTrueTag(activeLatexField, "LatexError") ||
                                    HasTrueTag(activeLatexField, "LatexEmpty"))
                            {
                                activeLatexField.Line.Visible =
                                    Office.MsoTriState.msoFalse;

                                activeLatexField.Tags.Add("LatexError", "false");
                                activeLatexField.Tags.Add("LatexEmpty", "false");
                            }

                            // Hide LaTeX source
                            activeLatexField.Visible = Office.MsoTriState.msoFalse;

                            // Remove old render shapes only after successful rendering
                            try
                            {
                                DeleteExistingRender(
                                    slide,
                                    activeLatexField.Id,
                                    renderedFormula.Id
                                );
                            }
                            catch (Exception ex)
                            {
                                System.Diagnostics.Debug.WriteLine(
                                    "Old render cleanup failed: " + ex.Message);
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        System.Diagnostics.Debug.WriteLine(
                            "LaTeX rendering failed: " + ex.Message);

                        // Remove incomplete render shape
                        try
                        {
                            if (renderedFormula != null)
                            {
                                renderedFormula.Delete();
                            }
                        }
                        catch (Exception cleanupException)
                        {
                            System.Diagnostics.Debug.WriteLine(
                                "Failed render cleanup: " +
                                cleanupException.Message);
                        }

                        try
                        {
                            // Keep source visible
                            activeLatexField.Visible =
                                Office.MsoTriState.msoTrue;

                            // Display red error border
                            activeLatexField.Line.Visible =
                                Office.MsoTriState.msoTrue;

                            activeLatexField.Line.ForeColor.RGB = 255;
                            activeLatexField.Line.Weight = 1.5f;

                            activeLatexField.Tags.Add("LatexError", "true");
                        }
                        catch (Exception shapeException)
                        {
                            System.Diagnostics.Debug.WriteLine(
                                shapeException.Message);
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

            // Handle newly selected LaTeX field
            if (currentLatexField != null)
            {
                bool isNewSelection =
                    !IsSameLatexField(activeLatexField, currentLatexField);

                if (isNewSelection)
                {
                    activeLatexField = currentLatexField;

                    activeLatexFieldId = currentLatexField.Id;

                    activeLatexFieldSlide = (PowerPoint.Slide)currentLatexField.Parent;
                }
            }
        }

        private bool IsSameLatexField(PowerPoint.Shape first, PowerPoint.Shape second)
        {
            if (first == null || second == null)
                return false;

            try
            {
                PowerPoint.Slide firstSlide = (PowerPoint.Slide)first.Parent;

                PowerPoint.Slide secondSlide = (PowerPoint.Slide)second.Parent;

                return first.Id == second.Id &&
                    firstSlide.SlideID == secondSlide.SlideID &&
                    object.ReferenceEquals(firstSlide.Parent, secondSlide.Parent);
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine(
                    "LaTeX field comparison failed: " + ex.Message);

                return false;
            }
        }

        private void OpenLatexEditor(PowerPoint.Shape renderedShape)
        {
            PowerPoint.Shape sourceShape = null;

            isSwitchingLatexMode = true;

            try
            {

                string sourceShapeIdText = renderedShape.Tags["SourceShapeId"];

                if (!int.TryParse(sourceShapeIdText, out int sourceShapeId))
                    return;

                PowerPoint.Slide slide = (PowerPoint.Slide)renderedShape.Parent;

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

                // Switch to edit mode
                renderedShape.Visible = Office.MsoTriState.msoFalse;
                sourceShape.Visible = Office.MsoTriState.msoTrue;

                activeLatexField = sourceShape;
                activeLatexFieldId = sourceShape.Id;
                activeLatexFieldSlide = slide;

                // Create preview without blocking the editor on failure
                activeLatexPreview = null;

                try
                {
                    activeLatexPreview = CreateLatexPreview(sourceShape);
                }
                catch (Exception ex)
                {
                    System.Diagnostics.Debug.WriteLine(
                        "LaTeX preview creation failed: " + ex.Message);
                }

                lastPreviewLeft = sourceShape.Left;
                lastPreviewTop = sourceShape.Top;
                lastPreviewWidth = sourceShape.Width;
                lastPreviewHeight = sourceShape.Height;

                string currentText = sourceShape.TextFrame.TextRange.Text;

                lastObservedLatexText = currentText;
                lastLatexTextChangeTime = DateTime.Now;
                previewNeedsRerender = false;

                if (activeLatexPreview != null)
                {
                    latexPreviewTimer.Start();
                }

                sourceShape.Select(Office.MsoTriState.msoTrue);

            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine(
                        "Failed to open LaTeX editor: " + ex.Message);

                latexPreviewTimer.Stop();

                try
                {
                    //Restore original rendered formula
                    renderedShape.Visible = Office.MsoTriState.msoTrue;

                    if (sourceShape != null)
                    {
                        sourceShape.Visible = Office.MsoTriState.msoFalse;

                        DeleteExistingPreview(
                            (PowerPoint.Slide)sourceShape.Parent, sourceShape.Id);
                    }
                }
                catch (Exception restoreException)
                {
                    System.Diagnostics.Debug.WriteLine(
                        "Failed to restore LaTeX field: " +
                        restoreException.Message);
                }

                activeLatexPreview = null;
                activeLatexField = null;
                activeLatexFieldSlide = null;
                activeLatexFieldId = -1;

                previewNeedsRerender = false;
                lastObservedLatexText = "";
            }
            finally
            {
                isSwitchingLatexMode = false;
            }
        }

        private void DeleteExistingRender(
            PowerPoint.Slide slide, int sourceShapeId, int keepShapeId = -1)
        {
            for (int i = slide.Shapes.Count; i >= 1; i--)
            {
                try
                {
                    PowerPoint.Shape shape = slide.Shapes[i];

                    if (shape.Id == keepShapeId)
                        continue;

                    bool isLatexRender = HasTrueTag(shape, "LatexRender");

                    bool belongsToSource = shape.Tags["SourceShapeId"] == sourceShapeId.ToString();

                    if (isLatexRender && belongsToSource)
                    {
                        shape.Delete();
                    }
                }
                catch (Exception ex)
                {
                    System.Diagnostics.Debug.WriteLine(
                        "Render cleanup failed: " + ex.Message);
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

            string currentText;

            try
            {
                currentText = activeLatexField.TextFrame.TextRange.Text;
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine(
                    "Failed to read LaTeX source text: " + ex);

                return;
            }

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
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine(
                    "LaTeX preview synchronization failed: " + ex);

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
                (PowerPoint.Slide)sourceShape.Parent;

            string previewPath =
                LatexRenderer.RenderToSvg(
                    latexSource,
                    0.35
                );

            PowerPoint.Shape preview = null;

            try
            {
                preview = slide.Shapes.AddPicture(
                    previewPath,
                    Office.MsoTriState.msoFalse,
                    Office.MsoTriState.msoTrue,
                    sourceShape.Left,
                    sourceShape.Top,
                    -1,
                    -1);

                FitShapeIntoLatexField(preview, sourceShape);

                preview.Tags.Add("LatexPreview", "true");

                preview.Tags.Add(
                    "SourceShapeId",
                    sourceShape.Id.ToString()
                );

                preview.ZOrder(
                    Office.MsoZOrderCmd.msoSendBackward
                );


            }
            catch
            {
                // Remove incomplete preview
                try
                {
                    if (preview != null)
                    {
                        preview.Delete();
                    }
                }
                catch (Exception cleanupException)
                {
                    System.Diagnostics.Debug.WriteLine(
                        "Failed preview cleanup: " +
                        cleanupException.Message);
                }
                throw;
            }

            // Remove old previews only after successful creation
            try
            {
                DeleteExistingPreview(
                    slide,
                    sourceShape.Id,
                    preview.Id);
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine(
                    "Old preview cleanup failed: " + ex.Message);
            }
            return preview;
        }


        private void DeleteExistingPreview(PowerPoint.Slide slide, int sourceShapeId, int keepShapeId = -1)
        {
            for (int i = slide.Shapes.Count; i >= 1; i--)
            {
                try
                {
                    PowerPoint.Shape shape = slide.Shapes[i];

                    if (shape.Id == keepShapeId)
                        continue;

                    bool isPreview = HasTrueTag(shape, "LatexPreview");

                    bool belongsToSource = shape.Tags["SourceShapeId"] == sourceShapeId.ToString();

                    if (isPreview && belongsToSource)
                    {
                        shape.Delete();
                    }
                }
                catch (Exception ex)
                {
                    System.Diagnostics.Debug.WriteLine(
                        "Preview cleanup failed: " + ex.Message);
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

            shape.LockAspectRatio =
                Office.MsoTriState.msoFalse;

            shape.Width =
                originalWidth * scaleFactor;

            shape.Height =
                originalHeight * scaleFactor;

            // Centre the formula within the LaTeX field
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

            string currentText = activeLatexField.TextFrame.TextRange.Text;

            // Keep the last valid preview when the input is empty
            if (string.IsNullOrWhiteSpace(currentText))
                return;

            PowerPoint.Shape newPreview = CreateLatexPreview(activeLatexField);

            if (newPreview == null)
                return;

            activeLatexPreview = newPreview;

            lastPreviewLeft = activeLatexField.Left;
            lastPreviewTop = activeLatexField.Top;
            lastPreviewWidth = activeLatexField.Width;
            lastPreviewHeight = activeLatexField.Height;
        }


        private bool CleanupDeletedLatexField()
        {
            if (activeLatexField == null || activeLatexFieldSlide == null)
            {
                return false;
            }

            try
            {
                // Check whether the source field still exists
                foreach (PowerPoint.Shape shape in activeLatexFieldSlide.Shapes)
                {
                    if (shape.Id == activeLatexFieldId)
                        return false;
                }

                // Source field no longer exists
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

                    isSwitchingLatexMode = false;
                }
                return true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine(
                    "LaTeX cleanup failed: " + ex.Message);

                return false;
            }
        }

        private bool HasTrueTag(PowerPoint.Shape shape, string tagName)
        {
            return string.Equals(shape.Tags[tagName], "true", StringComparison.OrdinalIgnoreCase);

        }

        private void LatexFieldDrawer_DrawingFinished()
        {
            Globals.Ribbons.MathRibbon.ResetInsertLatexToggle();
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