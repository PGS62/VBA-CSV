using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using ExcelDna.Integration;

namespace CSVReadWrite.AddIn
{
    // Full-length IntelliSense help for the worksheet functions. Excel-DNA cuts the descriptions
    // it registers to Excel's 255-character limit, and IntelliSense reads that registered copy.
    // But IntelliSense also reads a file beside each loaded .xll, with the same name ending
    // ".intellisense.xml", whose descriptions have no limit and override the registered ones
    // (ExcelDna.IntelliSense 1.9.0: XmlIntelliSenseProvider). So the Insert Function dialog shows
    // the short descriptions of the [ExcelFunction] and [ExcelArgument] attributes, and the
    // tooltips as you type the long ones of the documentation site's CSVRead and CSVWrite
    // pages, docs/src/csvread.md and csvwrite.md (embedded).
    //
    // IntelliSense reads the file only if it exists when the display server starts, so
    // AutoOpen writes it before IntelliSenseServer.Install. Ported from CallFromExcel, where the
    // file also lists functions registered later; here the list is fixed.
    internal static class IntelliSenseFile
    {
        private const string Namespace = "http://schemas.excel-dna.net/intellisense/1.0";

        internal class Function
        {
            internal string Name, Description;
            internal string[] ArgumentNames, ArgumentDescriptions;
        }

        // Writes the file beside the .xll, unless it already holds the same text. Failure to
        // write (the add-in in a read-only folder, say) only loses the long descriptions.
        internal static void Write()
        {
            string temp = null;
            try
            {
                string path = Path.ChangeExtension(ExcelDnaUtil.XllPath, ".intellisense.xml");
                string xml = ToXml(Functions());
                if (File.Exists(path) && File.ReadAllText(path, Encoding.UTF8) == xml) return;
                // Written whole, then put in place, so another Excel starting at the same time
                // never reads half a file.
                temp = path + "." + System.Diagnostics.Process.GetCurrentProcess().Id + ".tmp";
                File.WriteAllText(temp, xml, new UTF8Encoding(false));
                if (File.Exists(path)) File.Replace(temp, path, null);
                else File.Move(temp, path);
            }
            catch (Exception)
            {
                try { if (temp != null) File.Delete(temp); } catch (Exception) { }
            }
        }

        internal static string ToXml(IList<Function> functions)
        {
            var sb = new StringBuilder();
            // NewLineHandling.Entitize keeps line breaks in attributes as &#xA;, which a reader
            // turns back into line breaks (a literal one in an attribute becomes a space).
            // No declaration: written to a string, it would say utf-16, but the file is UTF-8.
            var settings = new XmlWriterSettings { Indent = true, OmitXmlDeclaration = true, NewLineHandling = NewLineHandling.Entitize };
            using (var w = XmlWriter.Create(sb, settings))
            {
                w.WriteStartElement("IntelliSense", Namespace);
                w.WriteStartElement("FunctionInfo", Namespace);
                foreach (Function f in functions)
                {
                    w.WriteStartElement("Function", Namespace);
                    w.WriteAttributeString("Name", f.Name);
                    w.WriteAttributeString("Description", f.Description);
                    for (int k = 0; k < f.ArgumentNames.Length; k++)
                    {
                        w.WriteStartElement("Argument", Namespace);
                        w.WriteAttributeString("Name", f.ArgumentNames[k]);
                        w.WriteAttributeString("Description", f.ArgumentDescriptions[k]);
                        w.WriteEndElement();
                    }
                    w.WriteEndElement();
                }
                w.WriteEndElement();
                w.WriteEndElement();
            }
            return sb.ToString();
        }

        // The worksheet functions, named as registered (CSVRead_DNA, ...), described as in the
        // documentation page for the VBA function of the same name (CSVRead, ...) where there
        // is one, else as registered.
        internal static List<Function> Functions()
        {
            Dictionary<string, DocumentedFunction> docs;
            try { docs = ReadDocumentation(); }
            catch (Exception) { docs = new Dictionary<string, DocumentedFunction>(); }

            var result = new List<Function>();
            foreach (MethodInfo m in typeof(WorksheetFunctions).GetMethods(BindingFlags.Public | BindingFlags.Static))
            {
                var fa = m.GetCustomAttribute<ExcelFunctionAttribute>();
                if (fa == null || fa.IsHidden) continue;
                string name = fa.Name ?? m.Name;
                string vbaName = name.EndsWith(WorksheetFunctions.NameSuffix, StringComparison.Ordinal)
                    ? name.Substring(0, name.Length - WorksheetFunctions.NameSuffix.Length) : name;
                DocumentedFunction d;
                docs.TryGetValue(vbaName, out d);
                var f = new Function { Name = name, Description = fa.Description ?? "" };
                if (d != null && d.Description != "") f.Description = d.Description;
                var names = new List<string>();
                var descriptions = new List<string>();
                foreach (ParameterInfo p in m.GetParameters())
                {
                    var aa = p.GetCustomAttribute<ExcelArgumentAttribute>();
                    string argName = aa?.Name ?? p.Name;
                    string description = aa?.Description ?? "";
                    string documented;
                    if (d != null && d.Arguments.TryGetValue(argName, out documented)) description = documented;
                    names.Add(argName);
                    descriptions.Add(description);
                }
                f.ArgumentNames = names.ToArray();
                f.ArgumentDescriptions = descriptions.ToArray();
                result.Add(f);
            }
            result.Sort((a, b) => string.CompareOrdinal(a.Name, b.Name));
            return result;
        }

        // "Function" or "Function(Argument)" for each worksheet function, or argument, that the
        // documentation does not describe (so has only its short description): for the test harness.
        internal static List<string> Undocumented()
        {
            var docs = ReadDocumentation();
            var result = new List<string>();
            foreach (MethodInfo m in typeof(WorksheetFunctions).GetMethods(BindingFlags.Public | BindingFlags.Static))
            {
                var fa = m.GetCustomAttribute<ExcelFunctionAttribute>();
                if (fa == null || fa.IsHidden) continue;
                string name = fa.Name ?? m.Name;
                string vbaName = name.EndsWith(WorksheetFunctions.NameSuffix, StringComparison.Ordinal)
                    ? name.Substring(0, name.Length - WorksheetFunctions.NameSuffix.Length) : name;
                DocumentedFunction d;
                if (!docs.TryGetValue(vbaName, out d) || d.Description == "") { result.Add(name); continue; }
                foreach (ParameterInfo p in m.GetParameters())
                {
                    string argName = p.GetCustomAttribute<ExcelArgumentAttribute>()?.Name ?? p.Name;
                    if (!d.Arguments.ContainsKey(argName)) result.Add(name + "(" + argName + ")");
                }
            }
            return result;
        }

        private class DocumentedFunction
        {
            internal string Description = "";
            internal readonly Dictionary<string, string> Arguments = new Dictionary<string, string>(StringComparer.Ordinal);
        }

        // The documentation pages: for each "# Name" heading (a page's title), the lines before
        // the signature (a fenced block) describe the function, and the rows of its
        // |Argument|Description| table its arguments.
        private static Dictionary<string, DocumentedFunction> ReadDocumentation()
        {
            string text;
            using (Stream s = typeof(IntelliSenseFile).Assembly.GetManifestResourceStream("Documentation.md"))
            using (var r = new StreamReader(s, Encoding.UTF8))
            {
                text = r.ReadToEnd();
            }
            var result = new Dictionary<string, DocumentedFunction>(StringComparer.Ordinal);
            DocumentedFunction current = null;
            bool inDescription = false;
            var description = new List<string>();
            foreach (string raw in text.Replace("\r", "").Split('\n'))
            {
                string line = raw.TrimEnd();
                Match heading = Regex.Match(line, @"^#\s+([A-Za-z0-9]+)$");
                if (heading.Success)
                {
                    current = new DocumentedFunction();
                    result[heading.Groups[1].Value] = current;
                    inDescription = true;
                    description.Clear();
                    continue;
                }
                if (current == null) continue;
                if (inDescription)
                {
                    if (line.StartsWith("```", StringComparison.Ordinal))
                    {
                        current.Description = Plain(string.Join("\n", description));
                        inDescription = false;
                    }
                    else description.Add(line);
                    continue;
                }
                // A table row other than the header and the |:---| line under it.
                if (line.StartsWith("|", StringComparison.Ordinal) && line.EndsWith("|", StringComparison.Ordinal)
                    && !line.StartsWith("|Argument|", StringComparison.Ordinal) && !line.StartsWith("|:", StringComparison.Ordinal))
                {
                    string row = line.Substring(1, line.Length - 2);
                    int bar = row.IndexOf('|');
                    if (bar < 0) continue;
                    current.Arguments[Plain(row.Substring(0, bar))] = Plain(row.Substring(bar + 1));
                }
            }
            return result;
        }

        // Markdown to plain text: links keep their text, code and bold lose their marks, <br/>
        // is a line break, and the VBA functions' names become the worksheet functions'.
        // Other line breaks in the source, and runs of spaces, are single spaces; blank lines
        // separate paragraphs.
        internal static string Plain(string s)
        {
            s = Regex.Replace(s, @"\[([^\]]*)\]\([^)]*\)", "$1");
            s = Regex.Replace(s, @"`(CSVRead|CSVWrite)`", "`$1" + WorksheetFunctions.NameSuffix + "`");
            s = s.Replace("`", "").Replace("**", "");
            var paragraphs = new List<string>();
            foreach (string paragraph in Regex.Split(s.Trim(), @"\n\s*\n"))
            {
                string p = Regex.Replace(paragraph, @"\s+", " ").Trim();
                p = Regex.Replace(p, @"\s*<br\s*/?>\s*", "\n");
                if (p != "") paragraphs.Add(p);
            }
            return string.Join("\n\n", paragraphs);
        }
    }
}
