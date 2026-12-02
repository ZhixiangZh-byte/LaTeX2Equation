using System;

namespace LatexOffice
{
    internal sealed class OfficeSelection
    {
        public readonly object Target;
        public readonly Formula Formula;

        private OfficeSelection(object target, Formula formula) { Target = target; Formula = formula; }

        public static OfficeSelection InWord(object application)
        {
            dynamic app = application;
            if ((int)app.Documents.Count == 0) throw new InvalidOperationException("Open a document first.");
            dynamic selected = app.Selection.Range.Duplicate;
            int start = (int)selected.Start, end = (int)selected.End;
            if (end - start > FormulaLocator.MaxLength + 4)
                throw new InvalidOperationException("Select a single formula.");
            dynamic context = selected.Duplicate;
            context.MoveStart(1, -FormulaLocator.ContextLength); // wdCharacter
            if (end > start) context.MoveEnd(1, 2);  // Include any adjoining closing delimiter.
            string text = (string)context.Text ?? "";
            int offset = start - (int)context.Start;
            Formula formula = FormulaLocator.Locate(text, offset, end - start);
            dynamic target = context.Duplicate;
            int left = (int)context.Start + formula.Start;
            target.SetRange(left, left + formula.Length);
            Verify(text, formula, target.Text);
            return new OfficeSelection(target, formula);
        }

        public static OfficeSelection InPowerPoint(object application)
        {
            dynamic app = application;
            if ((int)app.Windows.Count == 0) throw new InvalidOperationException("Open a presentation first.");
            dynamic selection = app.ActiveWindow.Selection;
            if ((int)selection.Type != 3) // ppSelectionText
                throw new InvalidOperationException("Place the cursor in a text box, or select LaTeX text.");
            dynamic selected = selection.TextRange;
            dynamic story = selected.Parent.TextRange;
            string text = (string)story.Text ?? "";
            int offset = (int)selected.Start - (int)story.Start;
            int length = (int)selected.Length;
            if (length > FormulaLocator.MaxLength + 4) throw new InvalidOperationException("Select a single formula.");
            int start = Math.Max(0, offset - FormulaLocator.ContextLength);
            int end = Math.Min(text.Length, offset + length + 2);
            string context = text.Substring(start, end - start);
            Formula formula = FormulaLocator.Locate(context, offset - start, length);
            dynamic target = story.Characters(start + formula.Start + 1, formula.Length);
            Verify(context, formula, target.Text);
            return new OfficeSelection(target, formula);
        }

        private static void Verify(string text, Formula formula, string actual)
        {
            if (!String.Equals(text.Substring(formula.Start, formula.Length), actual, StringComparison.Ordinal))
                throw new InvalidOperationException("Office changed the text range. Select just the formula and retry.");
        }
    }
}
