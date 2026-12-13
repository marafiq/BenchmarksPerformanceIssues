"""Windows x64 MVC 5.3 clean Release benchmark. Run py -3.12 benchmark.py."""
import sys, os
if not __debug__:
    raise RuntimeError("Checks must be enabled")
if sys.argv[1:2]!=['--step']:
    import argparse, subprocess, tempfile
    from pathlib import Path
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--quick',action='store_true')
    parser.add_argument('--merge',action='store_true',help='Merge all ASP.NET output before creating the ZIP')
    parser.add_argument('--shared',action='store_true',help='Compare scoped builds with and without output sharing, both merged')
    parser.add_argument('--net10',action='store_true',help='Compare the previous shared compiler against the .NET 10 source merge')
    args=parser.parse_args()
    if os.name!='nt' or sys.version_info<(3,11):
        parser.error('Use Python 3.11 or newer on Windows')
    dest=Path(tempfile.mkdtemp(prefix='mvc53-'))
    print('Results and packages',dest,flush=True)
    order='CA'
    env=dict(os.environ,ORDER=order,MERGE_OUTPUT=str(int(args.merge or args.shared or args.net10)),
             SHARED_WRITES=str(int(args.shared or args.net10)),NET10_MERGE=str(int(args.net10)),GROUPS_COUNT='2' if args.quick else '13',RUNNER_TEMP=str(dest),
             GITHUB_STEP_SUMMARY=str(dest/'results.md'),GITHUB_OUTPUT=str(dest/'steps.txt'))
    for step in [[],*[[str(i)] for i in range(len(order))],['compare']]:
        subprocess.run([sys.executable,'-I',str(Path(__file__).resolve()),'--step',*step],env=env,check=True)
    sys.exit(0)
sys.argv.pop(1)
import io, json, os, platform, shutil, subprocess, time, urllib.request, winreg, zipfile
import xml.etree.ElementTree as XML
from pathlib import Path

exe = Path(os.environ['SystemRoot']) / 'Microsoft.NET/Framework64/v4.0.30319/aspnet_compiler.exe'
assert exe.is_file()
with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, r'SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full') as key:
    release = winreg.QueryValueEx(key, 'Release')[0]
assert release >= 528040
print('Compiler', exe, 'Windows', platform.version(), 'framework release', release, 'logical CPUs', os.cpu_count(), flush=True)
root = Path(os.environ['RUNNER_TEMP']) / 'hierarchy'
root.mkdir(exist_ok=True)
libs = root / 'libs'
libs.mkdir(exist_ok=True)
for package,version,tfm in [('microsoft.aspnet.mvc','5.3.0','net45'), ('microsoft.aspnet.webpages','3.3.0','net45'), ('microsoft.aspnet.razor','3.3.0','net45'), ('microsoft.web.infrastructure','1.0.0','net40')]:
    if (root / "ready").exists():
        continue
    url = f'https://api.nuget.org/v3-flatcontainer/{package}/{version}/{package}.{version}.nupkg'
    for attempt in range(3):
        try:
            with urllib.request.urlopen(url, timeout=40) as response:
                data = response.read()
            break
        except OSError:
            if attempt == 2:
                raise
            time.sleep(2)
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        names = [n for n in z.namelist() if n.startswith('lib/') and n.count('/') == 2 and n.lower().endswith('.dll')]
        files = [n for n in names if n.split('/')[1] == tfm] or names
        assert files, package
        for name in files:
            (libs / Path(name).name).write_bytes(z.read(name))
            print(package, version, name)

viewconfig = """<configuration>
<configSections>
<sectionGroup name="system.web.webPages.razor" type="System.Web.WebPages.Razor.Configuration.RazorWebSectionGroup, System.Web.WebPages.Razor">
<section name="host" type="System.Web.WebPages.Razor.Configuration.HostSection, System.Web.WebPages.Razor" requirePermission="false"/>
<section name="pages" type="System.Web.WebPages.Razor.Configuration.RazorPagesSection, System.Web.WebPages.Razor" requirePermission="false"/>
</sectionGroup>
</configSections>
<system.web.webPages.razor>
<host factoryType="System.Web.Mvc.MvcWebRazorHostFactory, System.Web.Mvc"/>
<pages pageBaseType="System.Web.Mvc.WebViewPage">
<namespaces><add namespace="System.Web.Mvc"/><add namespace="System.Web.Mvc.Html"/><add namespace="System.Web.Mvc.Ajax"/></namespaces>
</pages>
</system.web.webPages.razor>
</configuration>"""


import hashlib, sys
clock = time.perf_counter
cases = int(os.environ['GROUPS_COUNT'])
pergroup = 4
controllers = 10 if cases==13 else 1
pages = 10
count = cases*pergroup*controllers*pages
source = root/'web'
probe = root/'Probe.exe'
msbuild = Path(os.environ['ProgramFiles'])/'Microsoft Visual Studio/2022/Enterprise/MSBuild/Current/Bin/amd64/MSBuild.exe'
if not msbuild.exists():
    vswhere = Path(os.environ['ProgramFiles(x86)'])/'Microsoft Visual Studio/Installer/vswhere.exe'
    msbuild = Path(subprocess.check_output([str(vswhere),'-latest','-products','*','-requires','Microsoft.Component.MSBuild','-find',r'MSBuild\**\Bin\amd64\MSBuild.exe'],text=True).strip().splitlines()[0])
assert msbuild.is_file()
def put(f,s):
    f.parent.mkdir(parents=True, exist_ok=True)
    f.write_text(s,encoding='utf-8')
def digest(f):
    with f.open('rb') as stream:
        return hashlib.file_digest(stream,'sha256').hexdigest()
def metadata(s):
    return {f.relative_to(s).as_posix():digest(f) for f in s.rglob('*') if f.is_file()}
def generate():
    put(source/'Web.config','<configuration><appSettings><add key="UnobtrusiveJavaScriptEnabled" value="true"/></appSettings><system.web><compilation debug="false" targetFramework="4.8"/><httpRuntime targetFramework="4.8"/></system.web></configuration>')
    put(source/'Global.asax','<%@ Application Inherits="Bench.Application" Language="C#" %>')
    put(source/'Views/Web.config',viewconfig)
    put(source/'Views/Shared/_Site.cshtml',"""<!doctype html><html><head><title>@ViewBag.Title</title></head>
<body data-site="root">@Html.Partial("~/Views/Shared/_Nav.cshtml", (object)Model)
@RenderBody()
<footer>@RenderSection("Actions", required: true)</footer></body></html>""")
    put(source/'Views/Shared/_Nav.cshtml','@model Bench.Row\n<nav data-id="@Model.Id">@Model.Name</nav>')
    put(source/'Views/Shared/EditorTemplates/Entry.cshtml','@model System.String\n<div class="editor">@Html.TextBox("", Model)</div>')
    put(source/'Views/Shared/DisplayTemplates/Value.cshtml','@model System.Int32\n<b class="value">@Model</b>')
    code = ["""using System;
using System.Web.Mvc;
namespace Bench {
    public sealed class Row {
        public int Id { get; set; }
        public string Name { get; set; }
        public int[] Items { get; set; }
    }
    public class Application : System.Web.HttpApplication {
        protected void Application_Start() { AreaRegistration.RegisterAllAreas(); }
    }
}"""]
    urls = []
    for g in range(cases):
        group = f'Group{g:02d}'
        grp = source/'Areas'/group
        put(grp/'Views/Web.config',viewconfig)
        put(grp/'Views/Shared/_Group.cshtml','@{ Layout = "~/Views/Shared/_Site.cshtml"; }\n<div data-group="'+group+'">@RenderBody()</div>\n@section Actions {<span>group-'+group+'</span>@RenderSection("Actions", required: true)}')
        for a in range(pergroup):
            area = f'Area{a:02d}'
            key = group+'/'+area
            ns = 'Bench.Areas.'+group+'.'+area
            base = grp/area/'Views'
            put(base/'Web.config',viewconfig)
            put(base/'_ViewStart.cshtml','@{ Layout = "~/Areas/'+key+'/Views/Shared/_Area.cshtml"; }')
            put(base/'Shared/_Area.cshtml','@{ Layout = "~/Areas/'+group+'/Views/Shared/_Group.cshtml"; }\n<main data-area="'+key+'">@RenderBody()</main>\n@section Actions {<span>area-'+area+'</span>@RenderSection("Actions", required: true)}')
            put(base/'Shared/_Summary.cshtml','@model Bench.Row\n<aside>'+key+' @Model.Id</aside>')
            code.append('namespace '+ns+' { public class Registration : AreaRegistration { public override string AreaName { get { return "'+key+'"; } } public override void RegisterArea(AreaRegistrationContext ctx) {')
            members = []
            for c in range(controllers):
                ctrl = f'Section{c:02d}'
                members.append('public class '+ctrl+'Controller : Controller {')
                for k in range(pages):
                    page = f'Page{k:02d}'
                    route = key+'/'+ctrl+'/'+page
                    urls.append(route)
                    idx = len(urls)
                    code.append('ctx.MapRoute("'+route.replace('/','_')+'", "'+route+'", new {controller="'+ctrl+'", action="'+page+'"}, new string[] {"'+ns+'"});')
                    members.append('public ActionResult '+page+'() { return View("'+page+'", new Bench.Row { Id='+str(idx)+', Name="A & B <'+str(idx)+'>", Items=new int[]{ 3,5,7,11 } }); }')
                    body = """@model Bench.Row
@{ ViewBag.Title = "ROUTE"; }
<h1>ROUTE</h1>
@Html.Partial("_Summary", (object)Model)
@using (Ajax.BeginForm("PAGE", "CTRL", new AjaxOptions { HttpMethod = "POST", UpdateTargetId = "details" })) {
    @Html.HiddenFor(m => m.Id)
    @Html.EditorFor(m => m.Name, "Entry")
    @Html.ValidationMessageFor(m => m.Name)
    <button type="submit">Update</button>
}
<div id="details">@Html.Partial("_DetailPAGE", (object)Model)</div>
@section Actions { <a href="#details">open-ROUTE</a> }
""".replace('ROUTE',route).replace('PAGE',page).replace('CTRL',ctrl)
                    rows = [f'<label data-idx="{j}">Field {j} @Model.Name</label><span>@(Model.Id + {j})</span>' for j in range(36)]
                    put(base/ctrl/(page+'.cshtml'),body+'\n'.join(rows))
                    detail = """@model Bench.Row
<article data-detail="ROUTE">
@Html.DisplayFor(m => m.Id, "Value")
@if (Model.Id % 2 == 0) { <strong>even</strong> } else { <em>odd</em> }
<ul>@foreach (var item in Model.Items) { <li>@(item + Model.Id)</li> }</ul>
</article>
""".replace('ROUTE',route)
                    more = [f'<div data-line="{j}">@Model.Name <small>@(Model.Id * {j+1})</small></div>' for j in range(24)]
                    put(base/ctrl/('_Detail'+page+'.cshtml'),detail+'\n'.join(more))
                members.append('}')
            code.extend(['} }',*members,'}'])
    put(root/'Application.cs','\n'.join(code))
    assert len(set(urls))==count
    put(root/'urls.txt','\n'.join(urls))
    refs = ''.join('<Reference Include="'+f.stem+'"><HintPath>deps\\'+f.name+'</HintPath><Private>true</Private></Reference>' for f in libs.glob('*.dll'))
    put(root/'Sample.csproj',"""<Project DefaultTargets="Build" ToolsVersion="Current" xmlns="http://schemas.microsoft.com/developer/msbuild/2003">
<PropertyGroup><Configuration>Release</Configuration><OutputType>Library</OutputType><AssemblyName>Sample</AssemblyName><RootNamespace>Bench</RootNamespace>
<TargetFrameworkVersion>v4.8</TargetFrameworkVersion><OutputPath>web\\bin\\</OutputPath>
<Optimize>true</Optimize><DebugSymbols>false</DebugSymbols><DebugType>none</DebugType><Deterministic>true</Deterministic></PropertyGroup>
<ItemGroup><Compile Include="Application.cs"/><Reference Include="System"/><Reference Include="System.Core"/><Reference Include="System.Web"/>"""+refs+"""</ItemGroup>
<Import Project="$(MSBuildToolsPath)\\Microsoft.CSharp.targets"/></Project>""")
    assert len(list(source.rglob('*.cshtml')))==2*count+cases*13+4
def make_probe():
    host = root/'ProbeHost.cs'
    host.write_text("""
using System;
using System.IO;
using System.Web.Compilation;
public sealed class ProbeHost : MarshalByRefObject {
    private sealed class Request : System.Web.Hosting.SimpleWorkerRequest {
        public readonly System.Threading.ManualResetEvent Done = new System.Threading.ManualResetEvent(false);
        public int Status = 200;
        public string Mime = "";
        public override void SendStatus(int code, string description) { Status = code; base.SendStatus(code,description); }
        public override void SendKnownResponseHeader(int index, string value) {
            if (index==System.Web.HttpWorkerRequest.HeaderContentType) Mime=value;
            base.SendKnownResponseHeader(index,value);
        }
        public Request(string url,TextWriter writer) : base(url,"",writer) {}
        public override void EndOfRequest() {
            base.EndOfRequest();
            Done.Set();
        }
    }
    public string Render(string url) {
        using (var w = new StringWriter()) {
            var req = new Request(url,w);
            System.Web.HttpRuntime.ProcessRequest(req);
            if (!req.Done.WaitOne(30000)) throw new Exception("Request timeout " + url);
            req.Done.Dispose();
            string text = w.ToString();
            if (req.Status!=200 || !req.Mime.StartsWith("text/html", StringComparison.OrdinalIgnoreCase)) {
                Console.WriteLine("Failed response " + req.Status + " " + req.Mime + " " + text.Substring(0,Math.Min(text.Length,1800)));
                throw new Exception("HTTP failure " + url);
            }
            return req.Status + "|" + req.Mime + "|" + text;
        }
    }
    public int CompareAll(string list, string output) {
        string[] urls = File.ReadAllLines(list);
        var routes = System.Web.Routing.RouteTable.Routes;
        string[] hashes = new string[urls.Length];
        System.Action<int> verify = i => {
                int n = i+1;
                string url = urls[i];
                string html = Render(url);
                string[] path = url.Split('/');
                string key = path[0]+"/"+path[1];
                foreach (string token in new string[] { "<title>"+url+"</title>", "<h1>"+url+"</h1>",
                    "data-site=\\"root\\"", "data-group=\\""+path[0]+"\\"", "data-area=\\""+key+"\\"",
                    "data-detail=\\""+url+"\\"", "open-"+url+"</a>", "group-"+path[0]+"</span>", "area-"+path[1]+"</span>",
                    "<aside>"+key+" "+n+"</aside>", "<b class=\\"value\\">"+n+"</b>", "class=\\"editor\\"", "data-ajax=\\"true\\"",
                    "A &amp; B &lt;"+n+"&gt;", (n%2==0 ? "<strong>even</strong>" : "<em>odd</em>"),
                    "<li>"+(11+n)+"</li>", "Field 35", "data-line=\\"23\\"" }) {
                    if (!html.Contains(token)) {
                        Console.WriteLine("Missing " + token + " in " + html.Substring(0,Math.Min(1400,html.Length)));
                        throw new Exception("Model or view mismatch " + url);
                    }
                }
                using (var sha = System.Security.Cryptography.SHA256.Create())
                    hashes[i] = url+" "+Convert.ToBase64String(sha.ComputeHash(System.Text.Encoding.UTF8.GetBytes(html)));
        };
        if (Environment.GetEnvironmentVariable("MERGE_OUTPUT") == "1") {
            Type application = BuildManager.GetGlobalAsaxType();
            var assembly = application.Assembly.GetName().Name;
            Console.WriteLine("Global.asax " + application.FullName + " in " + assembly);
            if (!String.Equals(assembly,"BenchmarkViews",StringComparison.OrdinalIgnoreCase))
                throw new Exception("Global.asax was not merged");
            if (Environment.GetEnvironmentVariable("SHARED_WRITES") == "1") {
                int helpers = 0;
                foreach (Type t in application.Assembly.GetTypes())
                    if (t.GetMethod("__MvcSharedWrites", System.Reflection.BindingFlags.Static |
                        System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.DeclaredOnly) != null)
                        helpers++;
                Console.WriteLine("Shared write methods " + helpers);
                bool expected = Environment.GetEnvironmentVariable("EXPECT_POOL") == "1";
                if (expected != (helpers != 0) || helpers >= urls.Length)
                    throw new Exception("Unexpected number of shared write methods " + helpers);
            }
        }
        verify(0);
        System.Threading.Tasks.Parallel.For(1, urls.Length,
            new System.Threading.Tasks.ParallelOptions { MaxDegreeOfParallelism = 4 }, verify);
        using (var file = new StreamWriter(output,false)) {
            foreach (var row in hashes) {
                if (String.IsNullOrEmpty(row)) throw new Exception("Missing response");
                file.WriteLine(row);
            }
        }
        Console.WriteLine("Registered " + routes.Count + " rendered " + hashes.Length);
        if (routes.Count!=hashes.Length) throw new Exception("Unexpected route count");
        return hashes.Length;
    }
    public int Check(string catalog) {
        int n = 0;
        foreach (var entry in File.ReadAllLines(catalog)) {
            var item = entry.Split('|');
            var t = BuildManager.GetCompiledType("~" + item[0]);
            if (t == null || t.FullName != item[1] || !String.Equals(t.Assembly.GetName().Name, item[2], StringComparison.OrdinalIgnoreCase))
                throw new Exception("Mapping mismatch at " + item[0]);
            n++;
        }
        return n;
    }
}""")
    runner = root / 'Probe.cs'
    runner.write_text("""
using System;
using System.IO;
using System.Web.Hosting;
class Probe {
    static int Main(string[] args) {
        var host = (ProbeHost)ApplicationHost.CreateApplicationHost(
            typeof(ProbeHost), "/", Path.GetFullPath(args[0]) + Path.DirectorySeparatorChar);
        var watch = System.Diagnostics.Stopwatch.StartNew();
        int n = host.Check(args[1]);
        Console.WriteLine("Type resolution ms " + watch.ElapsedMilliseconds);
        Console.WriteLine("Resolved " + n + " precompiled types");
        if (n != Int32.Parse(args[2])) return 1;
        if (args.Length == 3) return 0;
        watch.Restart();
        int rendered = host.CompareAll(args[3],args[4]);
        Console.WriteLine("Render checks ms " + watch.ElapsedMilliseconds);
        return rendered == Int32.Parse(args[5]) ? 0 : 2;
    }
}""")
    csc = exe.with_name('csc.exe')
    probelib = root / 'ProbeHost.dll'
    subprocess.run([str(csc),'-nologo','-target:library','-r:System.Web.dll','-out:'+str(probelib),str(host)],check=True)
    subprocess.run([str(csc),'-nologo','-platform:x64','-r:System.Web.dll','-r:'+str(probelib),'-out:'+str(probe),str(runner)],check=True)

    for dep in libs.glob('*.dll'):
        shutil.copy2(dep,root/dep.name)

toolsdir=root/'tools'
merging=os.environ.get('MERGE_OUTPUT','0')=='1'
sharing=os.environ.get('SHARED_WRITES','0')=='1'
assert not sharing or merging
modes={'A':'scopes','C':'shared'} if sharing else {'A':'folders','C':'scopes'}
rewrite=os.environ.get('NET10_MERGE','0')=='1'
if rewrite:
    import runpy
    assert sharing and merging
    modes={'A':'shared','C':'net10'}
    direct=runpy.run_path(str(Path(__file__).resolve().parents[1]/'net10/driver.py'))
if merging:
    import runpy
    merger=runpy.run_path(str(Path(__file__).with_name('merge_tools.py')))

def catalog(work):
    return work/('merged-catalog.txt' if merging else 'catalog.txt')

def setup_fork():
    import runpy
    tool=runpy.run_path(str(Path(__file__).with_name('build.py')))
    tool['compile_tools'](toolsdir,msbuild,exe.parent/'csc.exe',libs if sharing else None)
    if merging:
        merger['prepare'](toolsdir,msbuild)
    if rewrite:
        direct['setup'](toolsdir,libs)

def forkbuild(app,out,label,negative=None):
    t=clock()
    mode=modes[label]
    if mode=='net10':
        return direct['invoke'](toolsdir,app,out,negative)
    compiler=toolsdir/mode/'bin/Release/MvcCleanCompiler.exe'
    r=subprocess.run([str(compiler),'-jobs','4','-nologo','-errorstack','-c','-v','/','-p',str(app),str(out)],
                     stdout=subprocess.PIPE,stderr=subprocess.STDOUT,text=True,errors='replace',timeout=900)
    print(r.stdout[:2600],flush=True)
    if negative:
        assert r.returncode and negative in r.stdout and not out.exists(),r.stdout[:1400]
        print('REJECTED',label,negative,flush=True)
        return
    r.check_returncode()
    return clock()-t

def smoke_shared():
    site=root/'check-provider'
    out=root/'check-provider-output'
    shutil.copytree(libs,site/'bin')
    shutil.copyfile(source/'Web.config',site/'Web.config')
    put(site/'Views/Web.config',viewconfig)
    rows='\n'.join(f'<span data-line="{i}">@Model.Length <b>@(Model.Length + {i})</b></span>' for i in range(20))
    for name in ('First','Second'):
        put(site/'Views'/(name+'.cshtml'),'@model System.String\n@{ ViewBag.Title = "'+name+'"; }\n'+rows)
    forkbuild(site,out,'A' if rewrite else 'C')
    dlls=list((out/'bin').glob('App_Web_*.dll'))
    assert len(dlls)==1 and len(list((out/'bin').glob('*.compiled')))==2
    assert b'__MvcSharedWrites\x00' in dlls[0].read_bytes(),'No shared method in two-view preflight'
    if rewrite:
        put(site/'Global.asax','<%@ Application Inherits="System.Web.HttpApplication" Language="C#" %>')
        package=root/'check-net10.zip'
        stats=direct['invoke'](toolsdir,site,package)
        unpacked=root/'check-net10'
        with zipfile.ZipFile(package) as z:
            z.extractall(unpacked)
        direct['check_archive'](package,site,unpacked,2,stats)
        inputs=metadata(site)
        expected={'/'+f.lower() for f in inputs if f.lower().endswith('.cshtml')}
        merger['inspect_merged'](unpacked,expected,unpacked,inputs)
        shutil.copy2(root/'ProbeHost.dll',unpacked/'bin/ProbeHost.dll')
        subprocess.run([str(probe),str(unpacked),str(catalog(unpacked)),'2'],check=True,timeout=90)
    print('Razor preflight passed for two separate test pages',flush=True)

def emit(msg):
    print(msg,flush=True)
    with open(os.environ['GITHUB_STEP_SUMMARY'],'a',encoding='utf-8') as f:
        print(msg,file=f)
def timer(s):
    with open(os.environ['GITHUB_OUTPUT'],'a',encoding='utf-8') as f:
        print('timing='+s,file=f)
def restore_and_build(work,stage_views=True):
    app = work/'web'
    if stage_views:
        shutil.copytree(source,app)
    else:
        app.mkdir()
    shutil.copytree(libs,work/'deps')
    for name in ['Sample.csproj','Application.cs']:
        shutil.copy2(root/name,work/name)
    assert not (app/'bin').exists() and not (work/'obj').exists()
    subprocess.run([str(msbuild),str(work/'Sample.csproj'),'/t:Rebuild','/p:Configuration=Release','/p:UseSharedCompilation=false','/nr:false','/nologo','/v:minimal'],check=True,timeout=240)
    assert (app/'bin/Sample.dll').is_file()
    for dll in libs.glob('*.dll'):
        assert digest(dll)==digest(app/'bin'/dll.name)
    return app

def check_build(out,expected,work,cache=None):
    assert XML.parse(out/'PrecompiledApp.config').getroot().get('updatable')=='false'
    table, assemblies, rows = {},set(),[]
    for f in (out/'bin').glob('*.compiled'):
        element = XML.parse(f).getroot()
        if cache is not None:
            cache[f.name]=element
        m = element.attrib
        k = m.get('virtualPath','').lower()
        if k.endswith('.cshtml'):
            assert k not in table and m['type']
            assert (out/'bin'/(m['assembly']+'.dll')).is_file()
            table[k] = m['type']
            assemblies.add(m['assembly'].lower())
            rows.append('|'.join([m['virtualPath'],m['type'],m['assembly']]))
    assert table.keys()==expected, list(expected-table.keys())[:4]
    assert assemblies=={f.stem.lower() for f in (out/'bin').glob('App_Web_*.dll')}
    for f in out.rglob('*.cshtml'):
        assert f.stat().st_size < 250 and b'@' not in f.read_bytes()
    put(work/'types.json',json.dumps(table,sort_keys=True))
    put(work/'catalog.txt','\n'.join(rows))
    groups={}
    for line in rows:
        path,typename,assembly=line.split('|')
        groups.setdefault(assembly,[]).append(path.lower())
    put(work/'groups.json',json.dumps(sorted(sorted(paths) for paths in groups.values())))
    return len(assemblies)

def build(label):
    work = root/label
    work.mkdir()
    start = clock()
    path = work/'release.zip'
    if modes[label]=='net10':
        app=source
        stats,compiled,emitted=direct['pipeline'](toolsdir,app,work,path,restore_and_build)
        direct['check_archive'](path,app,work,2*count+cases*13+4,stats,work/'web/bin')
        checked=clock()
        sha=digest(path)
        packaged=clock()
        report=dict(label=label,compiler=modes[label],release=compiled-start,combined=emitted-compiled,
                    sourceMerge=stats,zipReady=emitted-start,archiveChecks=checked-emitted,hashSeconds=packaged-checked,
                    toZIP=packaged-start,zipBytes=path.stat().st_size,sha256=sha)
        print('RAW',json.dumps(report),flush=True)
        return verify(work,app,path,report,1,start,packaged,label)
    app = restore_and_build(work)
    compiled = clock()
    out = work/'compiled'
    proc = [forkbuild(app,out,label)]
    precompiled = clock()
    merge_report=None
    before=None
    if merging:
        manifest={'/'+f.relative_to(app).as_posix().lower() for f in app.rglob('*.cshtml')}
        assert len(manifest)==count*2+cases*13+4
        cache={} if modes[label]=='shared' else None
        before=check_build(out,manifest,work,cache)
        required=cases*(1+4*(controllers+2))+3 if modes[label]=='folders' else cases*5+1
        assert before==required,(before,required)
        print('BEFORE_MERGE',label,round(precompiled-compiled,3),'seconds',before,'view DLLs',len(manifest),'paths',flush=True)
        merge_report=merger['run'](toolsdir,out,cache)
        del cache
    merged=clock() if merging else precompiled
    with zipfile.ZipFile(path,'w',compression=zipfile.ZIP_DEFLATED,compresslevel=6) as z:
        for f in sorted(out.rglob('*')):
            if f.is_file():
                z.write(f, f.relative_to(out).as_posix())
    zip_ready = clock()
    sha = digest(path)
    packaged = clock()
    report = dict(label=label,compiler=modes[label],processes=proc,release=compiled-start,views=precompiled-compiled,zip=packaged-merged,zipReady=zip_ready-start,hashSeconds=packaged-zip_ready,toZIP=packaged-start,zipBytes=path.stat().st_size,sha256=sha)
    merge_seconds=merge_report['seconds'] if merging else 0.0
    report.update(merge=merge_seconds,preMergeChecks=merged-precompiled-merge_seconds,mergeTool=merge_report)
    print('RAW',json.dumps(report),flush=True)
    return verify(work,app,path,report,before,start,packaged,label)

def verify(work,app,path,report,before,start,packaged,label):
    extracted = work/'unpacked'
    with zipfile.ZipFile(path) as archive:
        archive.extractall(extracted)
    inputs = metadata(app)
    if modes[label]=='net10':
        binaries=metadata(work/'web')
        assert binaries and all(p.lower().startswith('bin/') and p.lower().endswith('.dll') for p in binaries)
        assert inputs.keys().isdisjoint(binaries)
        inputs.update(binaries)
    put(work/'inputs.json',json.dumps(inputs,sort_keys=True))
    expected = {'/'+k.lower() for k in inputs if k.lower().endswith('.cshtml')}
    assert len(expected)==count*2+cases*13+4
    report['files']=len(expected)
    if merging:
        report['dlls']=before
        report['mergedDlls']=merger['inspect_merged'](extracted,expected,work,inputs)
        assert report['mergedDlls']==1
    else:
        report['dlls']=check_build(extracted,expected,work)
    assert not any(f.name.lower().startswith(('mvcscope','batchhost','compilerengine','microsoft.codeanalysis')) for f in (extracted/'bin').iterdir())
    static = {f.relative_to(extracted).as_posix():digest(f) for f in extracted.rglob('*') if f.is_file() and 'bin' not in f.relative_to(extracted).parts}
    put(work/'static.json', json.dumps(static, sort_keys=True))
    for k,d in inputs.items():
        if k.endswith('.config') or k.endswith('.dll'):
            assert digest(extracted/k)==d,k
    shutil.copy2(root/'ProbeHost.dll',extracted/'bin/ProbeHost.dll')
    ready = clock()
    env=dict(os.environ,EXPECT_POOL='1' if modes[label]=='shared' else '0')
    subprocess.run([str(probe),str(extracted),str(catalog(work)),str(len(expected)),str(root/'urls.txt'),str(work/'responses.txt'),str(count)],check=True,timeout=1100,env=env)
    end = clock()
    report.update(packageChecks=ready-packaged,render=end-ready,total=end-start)
    print('TIMED',json.dumps(report),flush=True)
    put(work/'report.json',json.dumps(report))
    if rewrite:
        combined=report['zipReady']-report['release']
        emit(f"|{report['compiler']}|{report['release']:.3f}|{combined:.3f}|{report['zipReady']:.3f}|{report['toZIP']:.3f}|{report['packageChecks']:.3f}|{report['render']:.3f}|{report['total']:.3f}|")
        timer(f"{label} ZIP ready {report['zipReady']:.2f}s verified {report['total']:.2f}s")
        return
    emit('|'+label+'|'+str(report['dlls'])+'|'+str(report.get('mergedDlls',report['dlls']))+'|'+ '|'.join(f'{report[k]:.3f}' for k in ['release','views','preMergeChecks','merge','zip','toZIP','packageChecks','render','total'])+'|')
    timer(f'{label} views {report["views"]:.2f}s merge {report["merge"]:.2f}s package {report["toZIP"]:.2f}s verified {report["total"]:.2f}s')

def negative_controls():
    target = f'/areas/group{cases-1:02d}/area03/views/section{controllers-1:02d}/_detailpage09.cshtml'
    for label in ('CA' if merging else 'C'):
        work=root/label
        damaged=work/'unpacked'
        meta=next(f for f in (damaged/'bin').glob('*.compiled') if XML.parse(f).getroot().get('virtualPath','').lower()==target)
        hidden=work/'excluded.mapping'
        meta.rename(hidden)
        try:
            r=subprocess.run([str(probe),str(damaged),str(catalog(work)),str(2*count+cases*13+4),str(root/'urls.txt'),str(work/'unexpected.txt'),str(count)],capture_output=True,text=True,errors='replace',timeout=160)
        finally:
            hidden.rename(meta)
        assert r.returncode and '_detailpage09.cshtml' in (r.stderr+r.stdout).lower(),(r.stdout+r.stderr)[:1500]
        print('REJECTED',label,'missing mapping',target,flush=True)
    src = root/'bad-source'
    app = root/'A/web'
    shutil.copytree(app/'bin',src/'bin')
    shutil.copyfile(app/'Web.config',src/'Web.config')
    base = 'Areas/Group12/Area03/Views'
    put(src/base/'Web.config',viewconfig)
    put(src/base/'Section09/_DetailPage09.cshtml','@model Bench.Row\n<p>@Model.MissingTypedMember</p>')
    r = subprocess.run([str(exe),'-nologo','-c','-v','/','-p',str(src),str(root/'bad-output')],capture_output=True,text=True,errors='replace',timeout=120)
    assert r.returncode and 'MissingTypedMember' in r.stdout+r.stderr,(r.stdout+r.stderr)[:1400]
    for label in 'AC':
        forkbuild(src,root/('bad-'+label),label,'MissingTypedMember')
    if sharing:
        template='@model Bench.Row\n' + '<span>@Model.Name</span>\n'*40
        put(src/base/'Section09/Valid.cshtml',template)
        put(src/base/'Section09/_DetailPage09.cshtml',template.replace('Model.Name','Model.MissingSharedMember',1))
        for label in 'AC':
            forkbuild(src,root/('shared-bad-'+label),label,'MissingSharedMember')
    put(src/base/'Section09/Web.config','<configuration/>')
    forkbuild(src,root/'unsupported','C','Unsupported file or configuration boundary')
    if rewrite:
        forkbuild(src,root/'unsupported-shared','A','Unsupported file or configuration boundary')
    emit('\nExtra checks outside timing passed. Every compiler rejected an invalid model member. A missing partial mapping failed a fresh lookup. Grouping rejected a nested configuration.')

def compare():
    a,c = root/'A',root/'C'
    if merging:
        assert (a/'merged-types.json').read_bytes()==(c/'merged-types.json').read_bytes()
    for name in ['inputs.json','types.json','responses.txt','static.json']:
        assert (a/name).read_bytes()==(c/name).read_bytes(),name
    assert len((a/'responses.txt').read_text().splitlines())==count
    if cases==13:
        assert digest(a/'responses.txt')=='df998d686b56380be751e53d76783a98f897af84a3b1d9b13b9db27da74f1d17'
    results = [json.loads((d/'report.json').read_text()) for d in (a,c)]
    emit('\nMatched input hashes, static output, all virtual paths, CLR types, statuses, content types and HTML for '+str(count)+' registered routes. SHA-256 '+digest(a/'responses.txt')+'.')
    if rewrite:
        previous,candidate=results
        assert previous['compiler']=='shared' and candidate['compiler']=='net10'
        assert previous['dlls']==cases*5+1 and candidate['dlls']==1
        assert previous['mergedDlls']==candidate['mergedDlls']==1
        assert previous['mergeTool']['viewMappings']==candidate['sourceMerge']['views']==2*count+cases*13+4
        assert candidate['sourceMerge']['independent']==2*count+cases*13+4
        scopes={}
        for key in json.loads((a/'types.json').read_text()):
            scopes.setdefault(key.split('/views/')[0],[]).append(key)
        assert sorted(sorted(g) for g in scopes.values())==json.loads((a/'groups.json').read_text())
        assert json.loads((c/'groups.json').read_text())==[sorted(json.loads((a/'types.json').read_text()))]
        for folder in (a,c):
            with zipfile.ZipFile(folder/'release.zip') as z:
                keys=sorted(Path(k).name.lower() for k in z.namelist() if k.lower().endswith('.compiled'))
                assert keys==json.loads((c/'archive-files.json').read_text()),'Mapping filename mismatch'
        emit('\nBoth packages contain Global.asax and every view in one BenchmarkViews.dll. All mapping filenames matched.')
        for key in ['zipReady','toZIP','total']:
            x,z=previous[key],candidate[key]
            emit(f'\n{key} previous / .NET 10 {x/z:.3f}x. Difference {x-z:.3f}s. 100x target {x/100:.3f}s. Target met {z<=x/100}.')
        return
    emit('\nPrecompiler view assembly counts '+str([r['dlls'] for r in results])+'.')
    if merging:
        assert results[0]['mergeTool']['toolHash']==results[1]['mergeTool']['toolHash']
        assert [r['mergedDlls'] for r in results]==[1,1]
        emit('\nEach ZIP contains one generated BenchmarkViews.dll. Both used the same SDK merger and matched the pre-merge paths and types.')
    if sharing:
        assert (a/'groups.json').read_bytes()==(c/'groups.json').read_bytes()
        assert results[0]['dlls']==cases*5+1
    else:
        assert results[0]['dlls']==cases*(1+4*(controllers+2))+3
    assert results[1]['dlls']==cases*5+1
    for d in (a,c):
        split=(lambda p:p.rsplit('/',1)[0]) if d==a and not sharing else (lambda p:p.split('/views/')[0])
        expected={}
        for path in json.loads((d/'types.json').read_text()):
            expected.setdefault(split(path),[]).append(path)
        assert sorted(sorted(paths) for paths in expected.values())==json.loads((d/'groups.json').read_text()),d
    for k in (['views','merge','toZIP','total'] if merging else ['views','toZIP','total']):
        x,z=(r[k] for r in results)
        pair='scoped / shared' if sharing else 'directory / scope'
        emit(f'\n{k} ratio {pair} {x/z:.3f}x. Difference {x-z:.3f} seconds.')
    if sharing:
        target=results[0]['total']/100
        emit(f'\n100x verified target {target:.3f}s. Candidate {results[1]["total"]:.3f}s. Target met {results[1]["total"]<=target}.')

if not __debug__:
    raise RuntimeError('Checks must be enabled')
if len(sys.argv)==1:
    setup_fork()
    generate()
    make_probe()
    if sharing:
        smoke_shared()
    if rewrite:
        parity=runpy.run_path(str(Path(__file__).resolve().parents[1]/'net10/parity.py'))
        parity['windows'](root,source,libs,exe,toolsdir,direct)
    put(root/'ready','generated')
    print('Inputs',count,'routes',2*count+cases*13+4,'views','MSBuild',msbuild,flush=True)
    if rewrite:
        emit(f'## Clean builds of {count} MVC routes\n\nBoth start from identical source with fresh output and a Release MSBuild rebuild of the same .NET Framework 4.8 app. The previous compiler stages the web tree, checks mappings, shares writes and uses the SDK merger. The .NET 10 tool reads the source directly during MSBuild, compiles each view independently and emits all types in one assembly. ZIP ready includes the application build, view compilation, merge and compression. The next column adds any archive checks and hashing. Verification includes extraction, static files, dependencies, all type lookups and every HTTP response. Setup, independent two-page preflight, intentional faults and comparisons between outputs are outside both timers.\n\n|Compiler|Until app built|Remaining to ZIP|ZIP ready|Through ZIP checks|Unpack and inspect|Resolve and render|Total|\n|---|---:|---:|---:|---:|---:|---:|---:|')
        sys.exit(0)
    packaging='Both check the input mappings, run aspnet_merge -o BenchmarkViews, compress the complete merged output and hash the ZIP.' if merging else 'Both compress the complete unmerged output and hash the ZIP.'
    methods=('A uses four workers grouping views by configuration. C uses the same grouping and shares repeated Razor writes within each assembly, preparing additional mappings during the SDK merge.' if sharing else 'A uses the previous four-worker compiler with one batch per directory. C schedules complete Views configurations across four workers and groups their Razor inputs.')
    emit(f'## Clean builds of {count} MVC routes with {cases*4} Areas\n\n{methods} Both use the installed Framework C# compiler and identical concurrent checks on the same machine. Compiler tool build and package downloads happen before timing. All begin by copying the same source and local dependencies, rebuilding C# using MSBuild Release for .NET Framework 4.8 with no compiler server, and precompiling every Razor file. {packaging} All then extract it, check every mapping, add only the test host to the extracted copy, resolve every view through System.Web and render every route. The generator, test host compilation and initial NuGet downloads are outside the timers. No precompiled inputs or incremental steps. All durations in seconds.\n\n|Path|View DLLs before|Generated assembly count after merge or view DLLs if unmerged|Stage and C#|Views incl assembly|Check before merge|Merge|Compress and hash|To ZIP|Unpack and inspect|Resolve and render|Total|\n|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|')
elif sys.argv[1]=='compare':
    negative_controls()
    compare()
else:
    label = os.environ['ORDER'][int(sys.argv[1])]
    build(label)
