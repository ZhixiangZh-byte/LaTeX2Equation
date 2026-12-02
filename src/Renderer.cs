using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Text;
using System.Threading.Tasks;
using System.Xml.Linq;

namespace LatexOffice
{
    [DataContract]
    public sealed class RenderResult
    {
        [DataMember] public string mathml { get; set; }
        [DataMember] public string kind { get; set; }
        [DataMember] public string error { get; set; }
    }

    public sealed class Renderer : IDisposable
    {
        private const int TimeoutMs = 1500;
        private readonly string node, script;
        [DataContract]
        private sealed class Request
        {
            [DataMember] public string tex;
            [DataMember] public bool display;
        }
        private readonly DataContractJsonSerializer requests = new DataContractJsonSerializer(typeof(Request));
        private readonly DataContractJsonSerializer results = new DataContractJsonSerializer(typeof(RenderResult));
        private Process process;

        public Renderer(string nodePath, string scriptPath) { node = nodePath; script = scriptPath; }

        public RenderResult Render(string tex, bool display)
        {
            if (tex == null || tex.Length > FormulaLocator.MaxLength)
                throw new InvalidOperationException("Formula exceeds 16,000 characters.");
            try
            {
                EnsureProcess();
                using (var message = new MemoryStream())
                {
                    requests.WriteObject(message, new Request { tex = tex, display = display });
                    // The Office process may use a legacy Windows code page for stdin.
                    process.StandardInput.WriteLine(Convert.ToBase64String(message.ToArray()));
                }
                process.StandardInput.Flush();
                Task<string> response = process.StandardOutput.ReadLineAsync();
                if (!response.Wait(TimeoutMs)) throw new TimeoutException("LaTeX renderer timed out.");
                if (String.IsNullOrEmpty(response.Result)) throw new IOException("LaTeX renderer closed unexpectedly.");
                RenderResult result;
                using (var message = new MemoryStream(Encoding.UTF8.GetBytes(response.Result)))
                    result = (RenderResult)results.ReadObject(message);
                if (result.mathml != null)
                {
                    try { result.mathml = Normalize(result.mathml); }
                    catch (NotSupportedException error)
                    {
                        return new RenderResult { kind = "office", error = error.Message };
                    }
                }
                return result;
            }
            catch
            {
                Dispose();
                throw;
            }
        }

        private static string Normalize(string mathml)
        {
            if (mathml.Length > 1000000) throw new IOException("The MathML result is too large.");
            XNamespace ns = "http://www.w3.org/1998/Math/MathML";
            XElement root = XElement.Parse(mathml, LoadOptions.PreserveWhitespace);
            if (root.Name != ns + "math") throw new IOException("The renderer did not return valid MathML.");
            foreach (XElement item in root.DescendantsAndSelf().ToList())
            {
                if (item.Name == ns + "mspace" && item.Attribute("mathbackground") != null)
                    throw new NotSupportedException("Office cannot preserve a LaTeX filled rule in an editable equation.");
                if (item.Name == ns + "mo" && item.Value == "/")
                {
                    // Office may consume adjacent operators or limits when it builds a
                    // linear fraction out of an ordinary slash. Keep it as a literal glyph.
                    item.ReplaceWith(new XElement(ns + "mtext", "/"));
                    continue;
                }
                string style = (string)item.Attribute("style") ?? "";
                foreach (string property in style.Split(';'))
                {
                    if (property.StartsWith("color:", StringComparison.Ordinal))
                        item.SetAttributeValue("mathcolor", property.Substring(6).Trim());
                }
                if (item.Name == ns + "mrow" && style.Contains("border:1px solid;"))
                {
                    item.Name = ns + "menclose";
                    item.SetAttributeValue("notation", "box");
                }
                if (item.Name != ns + "mover" && item.Name != ns + "munder") continue;
                XElement mark = item.LastNode as XElement;
                if (mark == null || mark.Name != ns + "mo") continue;
                string classes = (string)mark.Attribute("class") ?? "";
                if (classes.IndexOf("acc", StringComparison.Ordinal) < 0) continue;
                if (mark.Value == "‾")
                {
                    XNode content = item.FirstNode;
                    content.Remove();
                    item.ReplaceWith(new XElement(ns + "menclose",
                        new XAttribute("notation", item.Name == ns + "mover" ? "top" : "bottom"), content));
                }
                else item.SetAttributeValue(item.Name.LocalName == "mover" ? "accent" : "accentunder", "true");
            }
            return root.ToString(SaveOptions.DisableFormatting);
        }

        private void EnsureProcess()
        {
            if (process != null && !process.HasExited) return;
            Dispose();
            if (!File.Exists(node) || !File.Exists(script))
                throw new FileNotFoundException("The configured Node.js runtime or formula engine is missing. Run the installer again.");

            var start = new ProcessStartInfo(node, "\"" + script + "\"") {
                UseShellExecute = false, CreateNoWindow = true, RedirectStandardInput = true,
                RedirectStandardOutput = true, RedirectStandardError = true,
                StandardOutputEncoding = Encoding.UTF8, StandardErrorEncoding = Encoding.UTF8,
                WorkingDirectory = Path.GetDirectoryName(script)
            };
            start.EnvironmentVariables.Remove("NODE_OPTIONS");
            start.EnvironmentVariables.Remove("NODE_PATH");
            process = Process.Start(start);
            process.ErrorDataReceived += delegate {};
            process.BeginErrorReadLine();
        }

        public void Dispose()
        {
            if (process == null) return;
            try
            {
                if (!process.HasExited) process.StandardInput.Close();
                if (!process.WaitForExit(100)) process.Kill();
            }
            catch (InvalidOperationException) {}
            catch (IOException) {}
            catch (System.ComponentModel.Win32Exception) {}
            finally { process.Dispose(); process = null; }
        }
    }
}
