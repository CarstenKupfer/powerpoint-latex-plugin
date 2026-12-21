using Microsoft.Office.Tools.Ribbon;

namespace PowerPointLatexPlugin
{
    public partial class MathRibbon
    {
        private void MathRibbon_Load(object sender, RibbonUIEventArgs e)
        {

        }

        private void tglInsertLatex_Click(object sender, RibbonControlEventArgs e)
        {
            if (tglInsertLatex.Checked)
            {
                Globals.ThisAddIn.StartLatexFieldDrawing();
            }
            else
            {
                Globals.ThisAddIn.StopLatexFieldDrawing();
            }
        }

        public void ResetInsertLatexToggle()
        {
            tglInsertLatex.Checked = false;
        }
    }
}
