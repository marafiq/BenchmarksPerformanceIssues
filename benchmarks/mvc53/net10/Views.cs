using Microsoft.CodeAnalysis;
using System.CodeDom;
using System.Text;
using System.Web.Razor;
using System.Web.Razor.Generator;
using System.Web.Razor.Parser;
using Microsoft.CodeAnalysis.CSharp;
using Microsoft.CodeAnalysis.CSharp.Syntax;
using Microsoft.CSharp;

sealed class RazorHost : RazorEngineHost
{
    public RazorHost(string[] imports, bool start) : base(new CSharpRazorCodeLanguage())
    {
        DefaultBaseClass = start ? "System.Web.Mvc.ViewStartPage" : "System.Web.Mvc.WebViewPage<dynamic>";
        DefaultNamespace = "ASP";
        GeneratedClassContext = new GeneratedClassContext("Execute", "Write", "WriteLiteral", "WriteTo",
            "WriteLiteralTo", "System.Web.WebPages.HelperResult", "DefineSection", "BeginContext", "EndContext")
            { ResolveUrlMethodName = "Href" };
        foreach (var entry in imports) NamespaceImports.Add(entry);
    }
    public override ParserBase DecorateCodeParser(ParserBase incoming) => new ModelParser();
}

sealed record SourcePage(string Path, string Name, string Key, string[] Imports);
sealed record Shape(string Header, string Body);
sealed record Page(SourcePage Source, Shape Shape, string[] Literals, string? Standalone);
sealed record Batch(string Path, string Code);

static class Views
{
    private const char Slot = '\u0001';
    private const string ApplicationProperty = "protected global::ASP.global_asax ApplicationInstance { get { return (global::ASP.global_asax)Context.ApplicationInstance; } }";
    private const string Reserved = "__RazorBatch";
    internal static Page Parse(SourcePage src, string text, out System.Web.Razor.Parser.SyntaxTree.Block document)
    {
        bool start = System.IO.Path.GetFileName(src.Path).Equals("_ViewStart.cshtml", StringComparison.OrdinalIgnoreCase);
        var host = new RazorHost(src.Imports, start);
        var engine = new RazorTemplateEngine(host);
        using var reader = new StringReader(text);
        var result = engine.GenerateCode(reader,src.Name,"ASP",src.Path);
        document = result.Document;
        if (!result.Success)
            throw new InvalidDataException(src.Path + " " + string.Join(" | ",result.ParserErrors.Select(e =>
                $"line {e.Location.LineIndex + 1} {e.Message}")));
        var ns = result.GeneratedCode.Namespaces[0];
        var type = ns.Types[0];
        var execute = type.Members.OfType<CodeMemberMethod>().Single(m => m.Name == "Execute");
        string baseType = type.BaseTypes[0].BaseType;
        string header = "namespace ASP {\n" + string.Concat(ns.Imports.Cast<CodeNamespaceImport>().Select(i => "using " + i.Namespace + ";\n"));
        if (type.Members.Cast<CodeTypeMember>().Any(m => m != execute && m is not CodeConstructor &&
            m is not CodeSnippetTypeMember { Text: "#line hidden" }) ||
            execute.Statements.Cast<CodeStatement>().Any(s => s is not CodeSnippetStatement) ||
            !baseType.StartsWith("System.Web.Mvc.WebViewPage<",StringComparison.Ordinal))
            return Original(src,result.GeneratedCode,type);

        var body = new StringBuilder(8192);
        var values = new List<string>();
        foreach (CodeSnippetStatement statement in execute.Statements)
        {
            var snippet = statement.Value;
            if (snippet.AsSpan().TrimStart().StartsWith("Write(",StringComparison.Ordinal))
                snippet = snippet.TrimStart();
            if (snippet.Contains(Slot) || snippet.Contains(Reserved,StringComparison.Ordinal) ||
                snippet.Contains('#') && snippet.TrimStart().StartsWith('#') || snippet.Contains("@\"") ||
                snippet.Contains("/*") || snippet.Contains("//") || snippet.Contains('\''))
                return Original(src,result.GeneratedCode,type);
            int cursor = 0;
            while (cursor < snippet.Length)
            {
                int begin = snippet.IndexOf('"',cursor);
                if (begin < 0) break;
                int end = begin + 1;
                for (; end < snippet.Length && snippet[end] != '"'; end++)
                    if (snippet[end] == '\\') end++;
                if (end >= snippet.Length) return Original(src,result.GeneratedCode,type);
                body.Append(snippet,cursor,begin-cursor).Append(Slot);
                values.Add(snippet.Substring(begin,end-begin+1));
                cursor = end + 1;
            }
            body.Append(snippet,cursor,snippet.Length-cursor).Append('\n');
        }
        return new(src,new Shape(header + "\0" + baseType,body.ToString()),values.ToArray(),null);
    }

    private static Page Original(SourcePage src, CodeCompileUnit unit, CodeTypeDeclaration type)
    {
        type.Members.Add(new CodeSnippetTypeMember(ApplicationProperty));
        using var provider = new CSharpCodeProvider();
        using var output = new StringWriter();
        provider.GenerateCodeFromCompileUnit(unit,output,new());
        return new(src,new Shape(src.Path,""),[],output.ToString());
    }

    internal static string Errors(string site, SourcePage[] inputs, CSharpCompilation compilation,
                                  SyntaxTree application, IEnumerable<Diagnostic> diagnostics)
    {
        var errors = diagnostics.Where(d=>d.Severity==DiagnosticSeverity.Error).Take(16).ToArray();
        var views = inputs.ToDictionary(p=>p.Path,StringComparer.Ordinal);
        var paths = errors.Select(d=>d.Location.SourceTree?.FilePath).OfType<string>()
            .Where(views.ContainsKey).Distinct(StringComparer.Ordinal);
        var originals = new List<SyntaxTree> { application };
        foreach (var path in paths)
        {
            var src = views[path];
            var host = new RazorHost(src.Imports,Path.GetFileName(src.Path).Equals("_ViewStart.cshtml",StringComparison.OrdinalIgnoreCase));
            var engine = new RazorTemplateEngine(host);
            using var reader = new StreamReader(Path.Combine(site,path[1..]),new UTF8Encoding(false,true));
            var result = engine.GenerateCode(reader,src.Name,"ASP",path);
            if (!result.Success) continue;
            var unit = result.GeneratedCode;
            var page = Original(src,unit,unit.Namespaces[0].Types[0]);
            originals.Add(CSharpSyntaxTree.ParseText(page.Standalone!,Program.Options,path,Encoding.UTF8));
        }
        var mapped = compilation.RemoveAllSyntaxTrees().AddSyntaxTrees(originals).GetDiagnostics()
            .Where(d=>d.Severity==DiagnosticSeverity.Error && d.Location.GetMappedLineSpan().HasMappedPath)
            .ToList();
        var output = new List<string>();
        foreach (var error in errors)
        {
            var match = mapped.FirstOrDefault(d=>d.Location.SourceTree?.FilePath==error.Location.SourceTree?.FilePath &&
                d.Id==error.Id && d.GetMessage()==error.GetMessage());
            if (match==null)
                output.Add("Generated C# " + error);
            else
            {
                var location = match.Location.GetMappedLineSpan();
                var point = location.StartLinePosition;
                output.Add($"{location.Path}({point.Line+1},{point.Character+1}): error {match.Id}: {match.GetMessage()}");
                mapped.Remove(match);
            }
        }
        return string.Join("\n",output);
    }

    private static bool Eligible(string body, int[] offsets)
    {
        const string prefix = "class Test { void Execute() {\n";
        var tree = CSharpSyntaxTree.ParseText(prefix + body + "\n}}",Program.Options);
        var root = tree.GetRoot();
        if (root.ContainsDiagnostics || root.ContainsDirectives) return false;
        foreach (int offset in offsets)
        {
            var token = root.FindToken(prefix.Length + offset);
            if (token.SpanStart != prefix.Length + offset || token.Parent is not LiteralExpressionSyntax literal) return false;
            if (literal.Parent is ArgumentSyntax { Parent.Parent: InvocationExpressionSyntax call })
            {
                if (call.Expression.ToString() is "WriteLiteral" or "Html.Partial" or "Ajax.BeginForm") continue;
            }
            if (literal.Parent is AssignmentExpressionSyntax assignment &&
                assignment.Left is MemberAccessExpressionSyntax member && member.Expression.ToString()=="ViewBag" &&
                assignment.IsKind(SyntaxKind.SimpleAssignmentExpression)) continue;
            return false;
        }
        return true;
    }

    private static string ClassBody(string name, string parent, string body) =>
        "public class " + name + " : " + parent + "{\n" + ApplicationProperty +
        "\npublic override void Execute(){\n" + body + "\n}\n}\n";

    internal static IEnumerable<Batch> EmitGroup(Page[] pages,int group,List<Forwarders> plans)
    {
        var template = pages[0];
        if (template.Standalone != null)
        {
            yield return new(template.Source.Path,template.Standalone);
            yield break;
        }
        var header = template.Shape.Header.Split('\0');
        var fragments = template.Shape.Body.Split(Slot);
        string Body(string[] values, List<int>? positions = null, bool[]? diff = null)
        {
            var output = new StringBuilder(fragments[0]);
            for (int i=0;i<values.Length;i++)
            {
                if (diff?[i] == true) positions?.Add(output.Length);
                output.Append(values[i]).Append(fragments[i+1]);
            }
            return output.ToString();
        }

        bool[] changes = new bool[template.Literals.Length];
        foreach (var page in pages)
            for (int i=0;i<changes.Length;i++) changes[i] |= template.Literals[i] != page.Literals[i];
        var slots = Enumerable.Range(0,changes.Length).Where(i=>changes[i]).ToArray();
        List<int> positions = [];
        string first = Body(template.Literals,positions,changes);
        if (pages.Length == 1 || slots.Length > 64 || !Eligible(first,positions.ToArray()))
        {
            foreach (var page in pages)
                yield return new(page.Source.Path,header[0]+ClassBody(page.Source.Name,header[1],Body(page.Literals))+"}\n");
            yield break;
        }

        string common = Reserved + group;
        string Arg(int n) => Reserved + "Arg" + n;
        var arguments = template.Literals.ToArray();
        foreach (int index in slots) arguments[index] = Arg(index);
        var declaration = string.Join(",",slots.Select(i => "string " + Arg(i)));
        yield return new(template.Source.Path,header[0] + "public abstract class " + common + " : " + header[1] +
            "{\n" + ApplicationProperty + "\nprotected void " + Reserved + "Render(" + declaration + "){\n" +
            Body(arguments) + "\n}}}\n");
        if (Forwarders.Plan(common,pages,slots) is { } plan)
        {
            plans.Add(plan);
            pages=[template];
        }
        foreach (var part in pages.Chunk(192))
        {
            var output = new StringBuilder("namespace ASP {\n");
            foreach (var page in part)
            {
                output.Append("public class ").Append(page.Source.Name).Append(" : ").Append(common)
                    .Append(" {public override void Execute(){").Append(Reserved).Append("Render(")
                    .AppendJoin(',',slots.Select(i=>page.Literals[i])).AppendLine(");}}");
            }
            yield return new(part[0].Source.Path,output.AppendLine("}").ToString());
        }
    }
}
