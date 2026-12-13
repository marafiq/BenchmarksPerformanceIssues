using System.IO.Compression;
using Mono.Cecil;
using Mono.Cecil.Cil;

internal static class WrapperCheck
{
    static AssemblyDefinition Read(ZipArchive zip)
    {
        using var source=zip.GetEntry("bin/BenchmarkViews.dll")!.Open();
        var stream=new MemoryStream();
        source.CopyTo(stream);
        stream.Position=0;
        return AssemblyDefinition.ReadAssembly(stream);
    }

    static string Operand(object? value) => value switch
    {
        null => "",
        string s => "string "+s,
        Instruction target => "branch "+target.Offset,
        Instruction[] targets => "switch "+string.Join(",",targets.Select(t=>t.Offset)),
        MemberReference member => member.FullName,
        ParameterDefinition p => "argument "+p.Index,
        VariableDefinition v => "local "+v.Index,
        _ => value.ToString()!
    };

    static IEnumerable<string> Describe(TypeDefinition type)
    {
        yield return type.FullName;
        yield return type.Attributes.ToString();
        yield return type.BaseType?.FullName ?? "";
        foreach (var f in type.Fields.OrderBy(f=>f.FullName,StringComparer.Ordinal))
            yield return f.Attributes+" "+f.FullName;
        foreach (var m in type.Methods.OrderBy(m=>m.FullName,StringComparer.Ordinal))
        {
            yield return m.Attributes+" "+m.ImplAttributes+" "+m.FullName;
            if (!m.HasBody) continue;
            foreach (var variable in m.Body.Variables) yield return variable.VariableType.FullName;
            foreach (var i in m.Body.Instructions) yield return i.OpCode.Name+" "+Operand(i.Operand);
            foreach (var h in m.Body.ExceptionHandlers)
                yield return $"{h.HandlerType} {h.CatchType} {h.TryStart.Offset} {h.TryEnd?.Offset} {h.HandlerStart.Offset} {h.HandlerEnd?.Offset} {h.FilterStart?.Offset}";
        }
    }

    internal static int Callers(string path)
    {
        using var archive=ZipFile.OpenRead(path);
        using var image=Read(archive);
        int count=0;
        foreach (var entry in archive.Entries.Where(x=>x.FullName.EndsWith(".compiled",StringComparison.OrdinalIgnoreCase)))
        {
            using var content=entry.Open();
            var map=System.Xml.Linq.XElement.Load(content);
            if ((string?)map.Attribute("resultType")!="2") continue;
            var type=image.MainModule.GetType((string)map.Attribute("type")!);
            var method=type.Methods.Single(m=>m.Name=="Execute" && m.IsPublic && m.IsVirtual && !m.HasParameters);
            if (type.BaseType.FullName!="System.Web.Mvc.WebViewPage`1<System.String>")
                throw new InvalidDataException("Unexpected MVC base "+type.BaseType.FullName);
            var calls=method.Body.Instructions.Where(i=>i.OpCode==OpCodes.Call &&
                i.Operand is MethodReference m && m.DeclaringType.FullName=="Evidence.Helper")
                .ToDictionary(i=>((MethodReference)i.Operand).Name,i=>i.Previous);
            string name=Path.GetFileName((string)map.Attribute("virtualPath")!);
            if (calls.Count!=3 || calls["Who"].OpCode!=OpCodes.Ldstr || (string)calls["Who"].Operand!="Execute" ||
                calls["File"].OpCode!=OpCodes.Ldstr || Path.GetFileName((string)calls["File"].Operand)!=name ||
                calls["Line"].OpCode!=OpCodes.Ldc_I4_4)
                throw new InvalidDataException("Caller mismatch in "+type.FullName);
            count++;
        }
        if (count!=40) throw new InvalidDataException("Missing caller test pages");
        Console.WriteLine("Checked 40 declared Execute methods, caller names, source files, line numbers and MVC base types");
        return 0;
    }

    internal static int Compare(string original,string candidate)
    {
        using var a=ZipFile.OpenRead(original);
        using var b=ZipFile.OpenRead(candidate);
        if (!a.Entries.Select(e=>e.FullName).Order().SequenceEqual(b.Entries.Select(e=>e.FullName).Order()))
            throw new InvalidDataException("Deployment inventory differs");
        var pageTypes=new HashSet<string>(StringComparer.Ordinal);
        foreach (var file in a.Entries)
        {
            if (file.FullName=="bin/BenchmarkViews.dll") continue;
            using var left=file.Open();
            using var right=b.GetEntry(file.FullName)!.Open();
            if (!System.Security.Cryptography.SHA256.HashData(left).AsSpan().SequenceEqual(System.Security.Cryptography.SHA256.HashData(right)))
                throw new InvalidDataException(file.FullName);
            if (file.FullName.EndsWith(".compiled",StringComparison.OrdinalIgnoreCase))
            {
                using var content=file.Open();
                var mapping=System.Xml.Linq.XElement.Load(content);
                if ((string?)mapping.Attribute("resultType")=="2" && !pageTypes.Add((string)mapping.Attribute("type")!))
                    throw new InvalidDataException("Duplicate mapped type "+file.FullName);
            }
        }
        using var expected=Read(a);
        using var actual=Read(b);
        if (!expected.MainModule.AssemblyReferences.Select(r=>r.FullName).Order().SequenceEqual(
            actual.MainModule.AssemblyReferences.Select(r=>r.FullName).Order())) throw new InvalidDataException("References differ");
        var types=actual.MainModule.GetTypes().ToDictionary(t=>t.FullName);
        int pages=pageTypes.Count,methods=0;
        foreach (var type in expected.MainModule.GetTypes())
        {
            if (!types.Remove(type.FullName,out var other) || !Describe(type).SequenceEqual(Describe(other)))
                throw new InvalidDataException("Type or IL mismatch in "+type.FullName);
            pageTypes.Remove(type.FullName);
            methods+=type.Methods.Count;
        }
        if (types.Count!=0 || pageTypes.Count!=0 || pages==0) throw new InvalidDataException("Unexpected deployment types");
        Console.WriteLine($"Matched {pages} pages, {methods} method definitions, decoded IL, assembly references and {a.Entries.Count-1} other files");
        return 0;
    }
}
