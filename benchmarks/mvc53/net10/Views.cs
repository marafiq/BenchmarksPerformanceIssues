// MVC host and ApplicationInstance adapted from AspNetWebStack. See LICENSE.txt.
using Microsoft.CodeAnalysis;
using Microsoft.CodeAnalysis.CSharp;
using Microsoft.CSharp;
using System.CodeDom;
using System.Text;
using System.Web.Razor;
using System.Web.Razor.Generator;
using System.Web.Razor.Parser;

sealed class RazorHost : RazorEngineHost
{
    private readonly string applicationType;
    public RazorHost(SourcePage page,bool application) : base(new CSharpRazorCodeLanguage())
    {
        applicationType=application ? "ASP.global_asax" : "System.Web.HttpApplication";
        DefaultBaseClass = Path.GetFileNameWithoutExtension(page.Path).ToLowerInvariant() switch
        {
            "_viewstart" => "System.Web.Mvc.ViewStartPage",
            "_pagestart" => "System.Web.WebPages.StartPage",
            "_appstart" => "System.Web.WebPages.ApplicationStartPage",
            _ => "System.Web.Mvc.WebViewPage<dynamic>"
        };
        DefaultNamespace = "ASP";
        GeneratedClassContext = new GeneratedClassContext("Execute", "Write", "WriteLiteral", "WriteTo",
            "WriteLiteralTo", "System.Web.WebPages.HelperResult", "DefineSection", "BeginContext", "EndContext")
            { ResolveUrlMethodName = "Href" };
        foreach (var entry in page.Imports) NamespaceImports.Add(entry);
    }

    public override ParserBase DecorateCodeParser(ParserBase incoming) => new ModelParser();

    public override void PostProcessGeneratedCode(CodeGeneratorContext context)
    {
        base.PostProcessGeneratedCode(context);
        var property=new CodeMemberProperty
        {
            Name="ApplicationInstance",
            Type=new CodeTypeReference(applicationType),
            HasGet=true,
            Attributes=MemberAttributes.Family | MemberAttributes.Final
        };
        property.GetStatements.Add(new CodeMethodReturnStatement(new CodeCastExpression(
            new CodeTypeReference(applicationType),new CodePropertyReferenceExpression(
                new CodePropertyReferenceExpression(null,"Context"),"ApplicationInstance"))));
        context.GeneratedClass.Members.Insert(0,property);
    }
}

sealed record SourcePage(string Path, string Name, string Key, string[] Imports);

static class Views
{
    internal static SyntaxTree Generate(string site, SourcePage page, bool application)
    {
        string physical=Path.GetFullPath(Path.Combine(site,page.Path[1..]));
        var engine=new RazorTemplateEngine(new RazorHost(page,application));
        using var reader=new StreamReader(physical,new UTF8Encoding(false,true));
        var result=engine.GenerateCode(reader,page.Name,"ASP",physical);
        if (!result.Success)
            throw new InvalidDataException(page.Path+" "+string.Join(" | ",result.ParserErrors.Select(e =>
                $"line {e.Location.LineIndex + 1} {e.Message}")));
        using var provider=new CSharpCodeProvider();
        using var output=new StringWriter();
        provider.GenerateCodeFromCompileUnit(result.GeneratedCode,output,new());
        return CSharpSyntaxTree.ParseText(output.ToString(),Program.Options,page.Path,Encoding.UTF8);
    }

    internal static string Errors(IEnumerable<Diagnostic> diagnostics)
    {
        return string.Join("\n",diagnostics.Where(d=>d.Severity==DiagnosticSeverity.Error).Take(16).Select(d=>
        {
            var span=d.Location.GetMappedLineSpan();
            if (!span.HasMappedPath) return "Generated C# "+d;
            var point=span.StartLinePosition;
            return $"{span.Path.Replace('\\','/')}({point.Line+1},{point.Character+1}): error {d.Id}: {d.GetMessage()}";
        }));
    }
}
