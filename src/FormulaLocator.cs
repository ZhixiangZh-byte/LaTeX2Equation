using System;
using System.Collections.Generic;

namespace LatexOffice
{
    public sealed class Formula
    {
        public int Start, Length;
        public string Tex;
        public bool Display;
    }

    public static class FormulaLocator
    {
        public const int MaxLength = 16000;
        public const int ContextLength = MaxLength + 256;

        public static Formula Locate(string text, int selectionStart, int selectionLength)
        {
            if (text == null || selectionStart < 0 || selectionLength < 0 ||
                selectionStart > text.Length - selectionLength)
                throw new ArgumentOutOfRangeException("selectionStart");

            int end = selectionStart + selectionLength;
            var formulas = Scan(text);
            if (selectionLength != 0)
            {
                // Use the complete expression even if only its body is selected.
                foreach (Formula formula in formulas)
                {
                    if (formula.Start <= selectionStart && formula.Start + formula.Length >= end)
                        return formula;
                }

                string raw = text.Substring(selectionStart, selectionLength);
                string value = raw.Trim();
                foreach (Formula formula in formulas)
                {
                    if (formula.Start >= selectionStart && formula.Start + formula.Length <= end)
                    {
                        if (value.Length == formula.Length) return formula;
                        throw new InvalidOperationException("Select one formula without surrounding text.");
                    }
                }

                if (value.Length == 0 || value.IndexOf('\a') >= 0 ||
                    value.StartsWith("$") || value.EndsWith("$") ||
                    value.StartsWith(@"\(") || value.StartsWith(@"\[") ||
                    value.EndsWith(@"\)") || value.EndsWith(@"\]"))
                    throw new InvalidOperationException("The selection has unmatched delimiters or crosses a cell boundary.");

                return new Formula { Start = selectionStart + raw.IndexOf(value, StringComparison.Ordinal),
                    Length = value.Length, Tex = value, Display = false };
            }

            for (int index = formulas.Count - 1; index >= 0; index--)
            {
                Formula formula = formulas[index];
                int formulaEnd = formula.Start + formula.Length;
                if (formula.Start < selectionStart && (selectionStart <= formulaEnd ||
                    OnlyHorizontalSpace(text, formulaEnd, selectionStart))) return formula;
            }
            throw new InvalidOperationException("Type a delimited formula and press the shortcut, or select one LaTeX formula.");
        }

        private static bool OnlyHorizontalSpace(string text, int start, int end)
        {
            for (int i = start; i < end; i++)
                if (text[i] != ' ' && text[i] != '\t' && text[i] != '\u00a0') return false;
            return true;
        }

        private static List<Formula> Scan(string text)
        {
            var formulas = new List<Formula>();
            string close = null;
            int start = 0, contentStart = 0;
            bool display = false, comment = false;
            for (int i = 0; i < text.Length; i++)
            {
                char ch = text[i];
                bool lineBreak = ch == '\r' || ch == '\n' || ch == '\v';
                if (ch == '\a' || (close == "$" && lineBreak))
                {
                    close = null;
                    comment = false;
                    continue;
                }
                if (comment)
                {
                    if (lineBreak) comment = false;
                    continue;
                }
                if (ch == '\\' && i + 1 < text.Length)
                {
                    char next = text[i + 1];
                    if (close == null && (next == '(' || next == '['))
                    {
                        start = i; contentStart = i + 2;
                        display = next == '[';
                        close = display ? @"\]" : @"\)";
                    }
                    else if ((next == ')' && close == @"\)") || (next == ']' && close == @"\]"))
                    {
                        Add(text, formulas, start, contentStart, i, 2, display);
                        close = null;
                    }
                    if ("\\$%()[]".IndexOf(next) >= 0) i++;
                    continue;
                }
                if (ch == '%' && close != null) { comment = true; continue; }
                if (ch != '$') continue;

                int width = 1;
                while (i + width < text.Length && text[i + width] == '$') width++;
                if (width <= 2)
                {
                    string token = width == 1 ? "$" : "$$";
                    if (close == null)
                    {
                        start = i; contentStart = i + width;
                        close = token; display = width == 2;
                    }
                    else if (close == token)
                    {
                        Add(text, formulas, start, contentStart, i, width, display);
                        close = null;
                    }
                    else if (close == "$" && width == 2)
                    {
                        start = i; contentStart = i + width;
                        close = token; display = true;
                    }
                }
                i += width - 1;
            }
            return formulas;
        }

        private static void Add(string text, List<Formula> formulas, int start, int contentStart,
            int closeStart, int closeWidth, bool display)
        {
            if (closeStart <= contentStart) return;
            string body = text.Substring(contentStart, closeStart - contentStart).Trim();
            if (body.Length > 0)
                formulas.Add(new Formula { Start = start, Length = closeStart + closeWidth - start,
                    Tex = body, Display = display });
        }
    }
}
