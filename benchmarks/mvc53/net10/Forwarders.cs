using Microsoft.CodeAnalysis.CSharp;
using Mono.Cecil;
using Mono.Cecil.Cil;

sealed record Wrapper(string Name,string[] Values);
sealed record Forwarders(string Base,Wrapper[] Pages)
{
    internal static Forwarders? Plan(string parent,Page[] pages,int[] slots)
    {
        if (pages.Length<32 || Environment.GetEnvironmentVariable("MVC53_ROSLYN_WRAPPERS")=="1") return null;
        var result = new Wrapper[pages.Length];
        for (int n=0;n<pages.Length;n++)
        {
            var page=pages[n];
            if (!SyntaxFacts.IsValidIdentifier(page.Source.Name) ||
                page.Source.Name.Any(c=>c>127)) return null;
            var values=new string[slots.Length];
            for (int i=0;i<slots.Length;i++)
            {
                var literal=page.Literals[slots[i]];
                var token=SyntaxFactory.ParseToken(literal);
                if (token.RawKind!=(int)SyntaxKind.StringLiteralToken || token.ContainsDiagnostics ||
                    token.Text!=literal || token.Value is not string value) return null;
                values[i]=value;
            }
            result[n]=new(page.Source.Name,values);
        }
        return new(parent,result);
    }

    internal static MemoryStream Expand(MemoryStream compiled,List<Forwarders> plans,string refs,string bin)
    {
        if (plans.Count==0) return compiled;
        compiled.Position=0;
        using var resolver=new DefaultAssemblyResolver();
        resolver.AddSearchDirectory(refs);
        resolver.AddSearchDirectory(bin);
        using var assembly=AssemblyDefinition.ReadAssembly(compiled,new ReaderParameters{AssemblyResolver=resolver});
        var module=assembly.MainModule;
        foreach (var plan in plans) plan.AddTo(module);
        var output=new MemoryStream();
        assembly.Write(output,new WriterParameters{Timestamp=0,DeterministicMvid=true});
        return output;
    }

    private void AddTo(ModuleDefinition module)
    {
        var first=Pages[0];
        var source=module.GetType("ASP",first.Name);
        if (source.BaseType.FullName!="ASP."+Base || source.HasGenericParameters || source.HasCustomAttributes ||
            source.HasFields || source.HasProperties || source.HasEvents || source.HasInterfaces || source.HasNestedTypes ||
            source.Methods.Count!=2) throw new InvalidDataException("Unexpected page type "+source.FullName);
        var methods=source.Methods.Select(m=>
        {
            bool ctor=m.Name==".ctor";
            int count=ctor ? 0 : first.Values.Length;
            if (!ctor && (m.Name!="Execute" || !m.IsVirtual) || !m.HasThis || !m.IsPublic || m.HasParameters ||
                m.HasGenericParameters || m.HasCustomAttributes || m.ReturnType.MetadataType!=MetadataType.Void ||
                !m.HasBody || m.Body.HasExceptionHandlers || m.Body.HasVariables)
                throw new InvalidDataException("Unexpected method "+m.FullName);
            var code=m.Body.Instructions;
            if (code.Count!=count+3 || code[0].OpCode!=OpCodes.Ldarg_0 || code[^1].OpCode!=OpCodes.Ret ||
                code[^2].OpCode!=OpCodes.Call || code[^2].Operand is not MethodReference target ||
                target.Name!=(ctor ? ".ctor" : "__RazorBatchRender") || target.DeclaringType.FullName!=source.BaseType.FullName ||
                !target.HasThis || target.ReturnType.MetadataType!=MetadataType.Void || target.Parameters.Count!=count ||
                target.Parameters.Any(p=>p.ParameterType.MetadataType!=MetadataType.String))
                throw new InvalidDataException("Unexpected call in "+m.FullName);
            for (int i=0;i<count;i++)
                if (code[i+1].OpCode!=OpCodes.Ldstr || (string)code[i+1].Operand!=first.Values[i])
                    throw new InvalidDataException("Unexpected argument in "+m.FullName);
            return (m,target,ctor);
        }).ToArray();
        if (methods.Count(x=>x.ctor)!=1) throw new InvalidDataException("Missing page constructor");
        foreach (var page in Pages.AsSpan(1))
        {
            var clone=new TypeDefinition(source.Namespace,page.Name,source.Attributes,source.BaseType);
            module.Types.Add(clone);
            foreach (var (method,target,ctor) in methods)
            {
                var copy=new MethodDefinition(method.Name,method.Attributes,method.ReturnType){ImplAttributes=method.ImplAttributes};
                clone.Methods.Add(copy);
                var il=copy.Body.GetILProcessor();
                il.Emit(OpCodes.Ldarg_0);
                if (!ctor) foreach (var value in page.Values) il.Emit(OpCodes.Ldstr,value);
                il.Emit(OpCodes.Call,target);
                il.Emit(OpCodes.Ret);
            }
        }
    }
}
