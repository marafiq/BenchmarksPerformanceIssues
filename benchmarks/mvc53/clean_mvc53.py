"""Reproduce the clean MVC 5.3 benchmark using only a generated site.

On Windows run py -3.12 clean_mvc53.py. Requires 64-bit .NET Framework 4.8
or newer, Visual Studio 2022 MSBuild, the .NET Framework 4.8 targeting pack
and access to nuget.org. No pip installs or application checkout are needed.
The --quick option checks a small fixture. Use the default for measurements.

Both approaches compile all views. The output is an unmerged compressed ZIP.
Only generated synthetic data is used. Nothing is deployed.
"""
import argparse
import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile

def run_pairs():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--quick',action='store_true',help='Verify mechanics using 80 routes')
    parser.add_argument('--keep',action='store_true',help='Keep generated sites, packages and outputs in the results directory')
    args = parser.parse_args()
    if os.name!='nt' or sys.version_info<(3,11) or not __debug__:
        parser.error('Use Windows with Python 3.11 or later and assertions enabled')
    dest = Path(tempfile.mkdtemp(prefix='mvc53-',dir=Path.cwd()))
    summary = dest/'results.md'
    print('Results',dest,flush=True)
    groups = 2 if args.quick else 13
    records = []
    signatures = set()
    for order in ['AB','BA']:
        with tempfile.TemporaryDirectory(prefix='mvc-') as scratch:
            folder = Path(scratch) if not args.keep else dest/order
            folder.mkdir(exist_ok=True)
            with summary.open('a',encoding='utf-8') as notes:
                print('\n# Order '+order+'\n',file=notes)
            env = dict(os.environ, ORDER=order, GROUPS_COUNT=str(groups), RUNNER_TEMP=str(folder),
                       GITHUB_STEP_SUMMARY=str(summary), GITHUB_OUTPUT=str(dest/'steps.txt'))
            for step in [[],['0'],['1'],['compare']]:
                subprocess.run([sys.executable,'-I',str(Path(__file__).resolve()),'--internal',*step],
                               check=True,cwd=folder,env=env)
            work = folder/'hierarchy'
            for label in ['A','B']:
                record = json.loads((work/label/'report.json').read_text())
                record['order'] = order
                records.append(record)
                signatures.add((work/label/'responses.txt').read_bytes())
            (dest/('pair-'+order+'.json')).write_text(json.dumps(records[-2:],indent=2))
    if len(signatures)!=1:
        raise RuntimeError('Route responses differed across clean runs')
    with summary.open('a',encoding='utf-8') as out:
        print('\n# Paired means in seconds\n',file=out)
        for title,key in [('Build through compressed ZIP','toZIP'),('Build and all package checks','total')]:
            a,b = (sum(row[key] for row in records if row['label']==label)/2 for label in ['A','B'])
            line = f'{title} with one process {a:.3f}s, with parallel compilation {b:.3f}s, ratio {a/b:.3f}x.'
            print(line)
            print(line+'\n',file=out)
    print('PASS. See',summary)

if len(sys.argv)<2 or sys.argv[1]!='--internal':
    run_pairs()
    sys.exit(0)

sys.argv.pop(1)
import io, json, os, platform, shutil, statistics, subprocess, tempfile, time, urllib.request, winreg, zipfile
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
from concurrent.futures import ThreadPoolExecutor
clock = time.perf_counter
cases = int(os.environ['GROUPS_COUNT'])
pergroup = 4
controllers = 10 if cases==13 else 1
pages = 10
workers = min(4,cases)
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
        int n = 0;
        var routes = System.Web.Routing.RouteTable.Routes;
        using (var sha = System.Security.Cryptography.SHA256.Create())
        using (var file = new StreamWriter(output,false)) {
            foreach (string url in File.ReadAllLines(list)) {
                string html = Render(url);
                string[] path = url.Split('/');
                string key = path[0]+"/"+path[1];
                n++;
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
                file.WriteLine(url+" "+Convert.ToBase64String(sha.ComputeHash(System.Text.Encoding.UTF8.GetBytes(html))));
                if (n%500==0) Console.WriteLine("Rendered " + n);
            }
        }
        Console.WriteLine("Registered " + routes.Count + " rendered " + n);
        if (routes.Count!=n) throw new Exception("Unexpected route count");
        return n;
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
        int n = host.Check(args[1]);
        Console.WriteLine("Resolved " + n + " precompiled types");
        if (n != Int32.Parse(args[2])) return 1;
        return host.CompareAll(args[3],args[4]) == Int32.Parse(args[5]) ? 0 : 2;
    }
}""")
    csc = exe.with_name('csc.exe')
    probelib = root / 'ProbeHost.dll'
    subprocess.run([str(csc),'-nologo','-target:library','-r:System.Web.dll','-out:'+str(probelib),str(host)],check=True)
    subprocess.run([str(csc),'-nologo','-platform:x64','-r:System.Web.dll','-r:'+str(probelib),'-out:'+str(probe),str(runner)],check=True)

    for dep in libs.glob('*.dll'):
        shutil.copy2(dep,root/dep.name)

def native(src,dest,clean=True):
    start = clock()
    r = subprocess.run([str(exe),'-nologo',*(['-c'] if clean else []),'-v','/','-p',str(src),str(dest)],stdout=subprocess.PIPE,stderr=subprocess.STDOUT,text=True,errors='replace',timeout=1200)
    if r.returncode:
        print(r.stdout[:3500], flush=True)
        r.check_returncode()
    return clock()-start

def move_unique(f,folder):
    target = folder / f.name
    assert not target.exists(), target
    f.rename(target)

def split_compile(i,count,label,app):
    src = app.parent / f'in{i}'
    out = app.parent / f'out{i}'
    shutil.copytree(app/'bin',src/'bin')
    for f in ['Web.config','Global.asax']:
        shutil.copyfile(app/f,src/f)
    if i == 0:
        shutil.copytree(app/'Views',src/'Views')
    for area in sorted((app/'Areas').iterdir())[i::count]:
        shutil.copytree(area,src/'Areas'/area.name)
    return out,native(src,out)

def combine(first,others):
    for out in others:
        assert XML.parse(out/'PrecompiledApp.config').getroot().get('updatable') == 'false'
        if (out/'Areas').exists():
            for folder in list((out/'Areas').iterdir()):
                move_unique(folder,first/'Areas')
        dlls = set()
        for f in list((out/'bin').glob('*.compiled')):
            m = XML.parse(f).getroot().attrib
            if m.get('virtualPath','').lower().endswith('.cshtml'):
                assert m['virtualPath'].lower().startswith('/areas/')
                assert m['assembly'].lower().startswith('app_web_')
                dlls.add(m['assembly'])
                move_unique(f,first/'bin')
        for name in dlls:
            move_unique(out/'bin'/(name+'.dll'),first/'bin')



def emit(msg):
    print(msg,flush=True)
    with open(os.environ['GITHUB_STEP_SUMMARY'],'a',encoding='utf-8') as f:
        print(msg,file=f)
def timer(s):
    with open(os.environ['GITHUB_OUTPUT'],'a',encoding='utf-8') as f:
        print('timing='+s,file=f)
def restore_and_build(work):
    app = work/'web'
    shutil.copytree(source,app)
    shutil.copytree(libs,work/'deps')
    for name in ['Sample.csproj','Application.cs']:
        shutil.copy2(root/name,work/name)
    assert not (app/'bin').exists() and not (work/'obj').exists()
    subprocess.run([str(msbuild),str(work/'Sample.csproj'),'/t:Rebuild','/p:Configuration=Release','/p:UseSharedCompilation=false','/nr:false','/nologo','/v:minimal'],check=True,timeout=240)
    assert (app/'bin/Sample.dll').is_file()
    for dll in libs.glob('*.dll'):
        assert digest(dll)==digest(app/'bin'/dll.name)
    return app

def check_build(out,expected,work):
    assert XML.parse(out/'PrecompiledApp.config').getroot().get('updatable')=='false'
    table, assemblies, rows = {},set(),[]
    for f in (out/'bin').glob('*.compiled'):
        m = XML.parse(f).getroot().attrib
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
    return len(assemblies)

def build(label,parallel):
    work = root/label
    work.mkdir()
    start = clock()
    app = restore_and_build(work)
    compiled = clock()
    out = work/'compiled'
    if parallel:
        with ThreadPoolExecutor(max_workers=workers) as pool:
            parts = list(pool.map(lambda i: split_compile(i,workers,label,app),range(workers)))
        parts[0][0].rename(out)
        combine(out,[d for d,t in parts[1:]])
        proc = [t for d,t in parts]
    else:
        proc=[native(app,out)]
    precompiled = clock()
    path = work/'release.zip'
    with zipfile.ZipFile(path,'w',compression=zipfile.ZIP_DEFLATED,compresslevel=6) as z:
        for f in sorted(out.rglob('*')):
            if f.is_file():
                z.write(f, f.relative_to(out).as_posix())
    sha = digest(path)
    packaged = clock()
    report = dict(label=label,parallel=parallel,processes=proc,release=compiled-start,views=precompiled-compiled,zip=packaged-precompiled,toZIP=packaged-start,zipBytes=path.stat().st_size,sha256=sha)
    print('RAW',json.dumps(report),flush=True)
    extracted = work/'unpacked'
    with zipfile.ZipFile(path) as archive:
        archive.extractall(extracted)
    inputs = metadata(app)
    put(work/'inputs.json',json.dumps(inputs,sort_keys=True))
    expected = {'/'+k.lower() for k in inputs if k.lower().endswith('.cshtml')}
    assert len(expected)==count*2+cases*13+4
    report['files']=len(expected)
    report['dlls']=check_build(extracted,expected,work)
    for k,d in inputs.items():
        if k.endswith('.config') or k.endswith('.dll'):
            assert digest(extracted/k)==d,k
    shutil.copy2(root/'ProbeHost.dll',extracted/'bin/ProbeHost.dll')
    ready = clock()
    subprocess.run([str(probe),str(extracted),str(work/'catalog.txt'),str(len(expected)),str(root/'urls.txt'),str(work/'responses.txt'),str(count)],check=True,timeout=1100)
    end = clock()
    report.update(packageChecks=ready-packaged,render=end-ready,total=end-start)
    print('TIMED',json.dumps(report),flush=True)
    put(work/'report.json',json.dumps(report))
    emit('|'+label+'|'+str(report['dlls'])+'|'+ '|'.join(f'{report[k]:.3f}' for k in ['release','views','zip','toZIP','packageChecks','render','total'])+'|')
    timer(f'{label} package {report["toZIP"]:.2f}s verified {report["total"]:.2f}s')

def negative_controls():
    damaged = root/'B/unpacked'
    target = f'/areas/group{cases-1:02d}/area03/views/section{controllers-1:02d}/_detailpage09.cshtml'
    meta = next(f for f in (damaged/'bin').glob('*.compiled') if XML.parse(f).getroot().get('virtualPath','').lower()==target)
    meta.rename(root/'excluded.mapping')
    r = subprocess.run([str(probe),str(damaged),str(root/'B/catalog.txt'),str(2*count+cases*13+4),str(root/'urls.txt'),str(root/'unexpected.txt'),str(count)],capture_output=True,text=True,errors='replace',timeout=160)
    assert r.returncode and '_detailpage09.cshtml' in (r.stderr+r.stdout).lower(),(r.stdout+r.stderr)[:1500]
    src = root/'bad-source'
    app = root/'A/web'
    shutil.copytree(app/'bin',src/'bin')
    shutil.copyfile(app/'Web.config',src/'Web.config')
    base = 'Areas/Group12/Area03/Views'
    put(src/base/'Web.config',viewconfig)
    put(src/base/'Section09/_DetailPage09.cshtml','@model Bench.Row\n<p>@Model.MissingTypedMember</p>')
    r = subprocess.run([str(exe),'-nologo','-c','-v','/','-p',str(src),str(root/'bad-output')],capture_output=True,text=True,errors='replace',timeout=120)
    assert r.returncode and 'MissingTypedMember' in r.stdout+r.stderr,(r.stdout+r.stderr)[:1400]
    emit('\nExtra checks outside timing passed. Removing one nested partial mapping failed a fresh System.Web lookup. A nonexistent model member failed the native compiler.')

def compare():
    a,b = root/'A',root/'B'
    for name in ['inputs.json','types.json','responses.txt']:
        assert (a/name).read_bytes()==(b/name).read_bytes(),name
    assert len((a/'responses.txt').read_text().splitlines())==count
    results = [json.loads((d/'report.json').read_text()) for d in (a,b)]
    assert results[0]['dlls']==results[1]['dlls']
    emit('\nMatched the staged input hashes, complete virtual-path and CLR type map, and status, content type and HTML for all '+str(count)+' registered routes. Response list SHA-256 '+digest(a/'responses.txt')+'.')
    for k in ['toZIP','total']:
        x,y = (r[k] for r in results)
        emit(f'\n{k} ratio {x/y:.3f}x. Saved {x-y:.3f} seconds.')

if not __debug__:
    raise RuntimeError('Checks must be enabled')
if len(sys.argv)==1:
    generate()
    make_probe()
    put(root/'ready','generated')
    print('Inputs',count,'routes',2*count+cases*13+4,'views','MSBuild',msbuild,flush=True)
    emit(f'## Clean builds of {count} MVC routes with {cases*4} Areas\n\nA uses one x64 aspnet_compiler -c process. B uses {workers} clean processes with disjoint groups, then combines the view DLLs and mappings. Both begin by copying the same source and local dependencies, rebuilding C# using MSBuild Release for .NET Framework 4.8 with no compiler server, and precompiling every Razor file. Both create a complete unmerged compressed ZIP with its SHA-256. Both then extract it, check every mapping, add only the test host to the extracted copy, resolve every view through System.Web and render every route. The generator, test host compilation and initial NuGet downloads are outside both timers. No precompiled inputs or incremental steps. All durations in seconds.\n\n|Path|View DLLs|Stage and C#|Views incl assembly|Compress and hash|To ZIP|Unpack and inspect|Resolve and render|Total|\n|---|---:|---:|---:|---:|---:|---:|---:|---:|')
elif sys.argv[1]=='compare':
    compare()
    negative_controls()
else:
    label = os.environ['ORDER'][int(sys.argv[1])]
    build(label,label=='B')
