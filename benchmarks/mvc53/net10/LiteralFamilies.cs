using System.Text;
using System.Web.Razor.Parser.SyntaxTree;
using System.Web.Razor.Tokenizer.Symbols;

static class LiteralFamilies
{
    private const int Marker = 0xe000;
    private const int Limit = 512;
    private sealed record Item(int Index, SourcePage Source, string Text);
    private sealed record Family(string Imports,string Layout);
    private sealed record Change(int Offset,int Source);

    public static Page[] Generate(string site,SourcePage[] inputs,ParallelOptions jobs)
    {
        var pages = new Page[inputs.Length];
        var items = new Item[inputs.Length];
        var encoding = new UTF8Encoding(false,true);
        var full = Environment.GetEnvironmentVariable("MVC53_PARSE_EACH")=="1";
        Parallel.For(0,items.Length,jobs,i=>{
            var page=inputs[i];
            var text=File.ReadAllText(Path.Combine(site,page.Path[1..]),encoding);
            items[i]=new Item(i,page,text);
        });
        if (!full)
        {
            var groups=items.Where(item=>!Path.GetFileName(item.Source.Path).Equals("_ViewStart.cshtml",StringComparison.OrdinalIgnoreCase))
                .GroupBy(item=>new Family(string.Join('\0',item.Source.Imports),Fold(item.Text)))
                .Where(group=>group.Count()>=3).Select(group=>group.ToArray()).ToArray();
            Parallel.ForEach(groups,jobs,group=>TryBind(group,pages));
        }
        int reused=pages.Count(page=>page!=null);
        Parallel.ForEach(items,jobs,item=>pages[item.Index]??=Views.Parse(item.Source,item.Text,out _));
        Console.WriteLine($"LITERAL_FAMILIES covered={reused} fallback={items.Length-reused} inputs={items.Length}");
        return pages;
    }

    private static string Fold(string source) => string.Create(source.Length,source,(dest,src)=>{
        for (int i=0;i<src.Length;i++)
            dest[i]=char.IsAsciiLetter(src[i])?'A':char.IsAsciiDigit(src[i])?'0':src[i];
    });

    private static bool[] Allowed(string text,Block document)
    {
        var safe=new bool[text.Length];
        foreach (var span in document.Flatten())
        {
            int start=span.Start.AbsoluteIndex;
            if (start<0 || start+span.Length>text.Length || !text.AsSpan(start,span.Length).SequenceEqual(span.Content)) continue;
            if (span.Kind==SpanKind.Code)
            {
                foreach (var token in span.Symbols)
                {
                    var raw=token.Content;
                    if (token is CSharpSymbol {Type:CSharpSymbolType.StringLiteral} &&
                        raw.Length>=2 && raw[0]=='"' && raw[^1]=='"' && !raw.Contains('\\') &&
                        start+raw.Length<=text.Length && text.AsSpan(start,raw.Length).SequenceEqual(raw))
                        Array.Fill(safe,true,start+1,raw.Length-2);
                    start+=raw.Length;
                }
            }
            else if (span.Kind==SpanKind.Markup)
            {
                bool content=false, quoted=false;
                for (int i=start;i<start+span.Length;i++)
                {
                    char c=text[i];
                    if (c=='"')
                    {
                        quoted=!quoted && i>start && text[i-1]=='=';
                        content=false;
                    }
                    else if (c=='<') content=quoted=false;
                    else if (c=='>') { content=true; quoted=false; }
                    else if (c is '@' or '&' or '\\' or '\'') content=quoted=false;
                    else if (content || quoted) safe[i]=true;
                }
            }
        }
        return safe;
    }

    private static void TryBind(Item[] items,Page[] pages)
    {
        var first=items[0];
        string source=first.Text;
        if (source.Any(c=>c>=Marker && c<Marker+Limit)) return;
        var varies=new bool[source.Length];
        foreach (var item in items)
            for (int i=0;i<source.Length;i++)
                if (source[i]!=item.Text[i]) varies[i]=true;

        var original=Views.Parse(first.Source,source,out var document);
        if (original.Standalone!=null) return;
        var safe=Allowed(source,document);
        var tagged=source.ToCharArray();
        List<int> offsets=[];
        for (int i=0;i<source.Length;i++)
        {
            if (!varies[i]) continue;
            if (!safe[i] || offsets.Count>=Limit || !char.IsAsciiLetterOrDigit(source[i])) return;
            tagged[i]=(char)(Marker+offsets.Count);
            offsets.Add(i);
        }
        if (offsets.Count==0)
        {
            foreach (var item in items) pages[item.Index]=original with {Source=item.Source};
            return;
        }
        Page probe;
        try { probe=Views.Parse(first.Source,new string(tagged),out _); }
        catch (InvalidDataException) { return; }
        if (probe.Standalone!=null || probe.Shape!=original.Shape || probe.Literals.Length!=original.Literals.Length) return;
        var substitutions=new Dictionary<int,List<Change>>();
        var seen=new HashSet<int>();
        for (int i=0;i<probe.Literals.Length;i++)
        {
            var a=original.Literals[i];
            var b=probe.Literals[i];
            if (a.Length!=b.Length) return;
            for (int j=0;j<a.Length;j++)
            {
                if (a[j]==b[j]) continue;
                int mark=b[j]-Marker;
                if ((uint)mark>=(uint)offsets.Count || source[offsets[mark]]!=a[j] || !seen.Add(mark)) return;
                if (!substitutions.TryGetValue(i,out var changes)) substitutions[i]=changes=[];
                changes.Add(new Change(j,offsets[mark]));
            }
        }
        if (seen.Count!=offsets.Count) return;
        foreach (var item in items)
        {
            var literals=(string[])original.Literals.Clone();
            foreach (var (index,changes) in substitutions)
            {
                var chars=literals[index].ToCharArray();
                foreach (var change in changes) chars[change.Offset]=item.Text[change.Source];
                literals[index]=new string(chars);
            }
            pages[item.Index]=new Page(item.Source,original.Shape,literals,null);
        }
    }
}
