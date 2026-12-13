// Adapted from AspNetWebStack MvcCSharpRazorCodeParser.cs and SetModelTypeCodeGenerator.cs.
// Copyright (c) .NET Foundation. Licensed under Apache 2.0. See LICENSE.txt.
using System.Web.Razor.Generator;
using System.Web.Razor.Parser;
using System.Web.Razor.Text;

sealed class ModelParser : CSharpCodeParser
{
    private bool model;
    private SourceLocation? inherits;
    public ModelParser() => MapDirectives(ModelDirective, "model");

    protected override void InheritsDirective()
    {
        AssertDirective(SyntaxConstants.CSharp.InheritsKeyword);
        AcceptAndMoveNext();
        inherits = CurrentLocation;
        InheritsDirectiveCore();
        CheckInherits();
    }

    private void CheckInherits()
    {
        if (model && inherits is { } location)
            Context.OnError(location, "A view cannot specify both @model and @inherits.");
    }

    private void ModelDirective()
    {
        AssertDirective("model");
        AcceptAndMoveNext();
        var location = CurrentLocation;
        BaseTypeDirective("The model keyword requires a type name.",
            type => new SetBaseTypeCodeGenerator("System.Web.Mvc.WebViewPage<" + type.Trim() + ">"));
        if (model) Context.OnError(location, "Only one @model statement is allowed.");
        model = true;
        CheckInherits();
    }
}
