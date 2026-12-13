"""Exercise duplicate views, caller information and static files. On Windows compare with aspnet_compiler."""
import argparse
import re
from pathlib import Path
import shutil
import subprocess
import tempfile
import zipfile

APPLICATION = """using System;
using System.Runtime.CompilerServices;
using System.Web.Mvc;
using System.Web.Routing;
namespace Evidence {
    public class Application : System.Web.HttpApplication {
        protected void Application_Start() {
            RouteTable.Routes.MapRoute("proof", "{controller}/{action}");
        }
    }
    public class ProofController : Controller {
        public ActionResult First() { return View(); }
        public ActionResult Second() { return View(); }
    }
    public static class Helper {
        public static string Who([CallerMemberName] string member = "") { return member; }
        public static string File([CallerFilePath] string file = "") { return System.IO.Path.GetFileName(file); }
        public static int Line([CallerLineNumber] int line = 0) { return line; }
    }
}
"""
VIEW = """@model System.String
<p>@Evidence.Helper.Who()</p>
<b>@Evidence.Helper.File()</b>
<i>@Evidence.Helper.Line()</i>
<em>@GetType().BaseType.Name</em>
"""
RUNNER = """using System;
using System.IO;
using System.Web.Hosting;
class CallerProbe {
    static int Main(string[] args) {
        var host = (ProbeHost)ApplicationHost.CreateApplicationHost(
            typeof(ProbeHost), "/", Path.GetFullPath(args[0]) + Path.DirectorySeparatorChar);
        using (var file = new StreamWriter(args[1],false)) {
            foreach (string name in new string[] { "First", "Second" }) {
                string result=host.Render("Proof/"+name);
                if (!result.Contains("<p>Execute</p>") ||
                    !result.Contains("<em>WebViewPage" + (char)96 + "1</em>"))
                    throw new Exception("Unexpected caller or view base for "+name+" "+result);
                file.WriteLine(result);
            }
        }
        return 0;
    }
}
"""
ASSETS={"Content/site.css":b"p { color: #222; }\r\n","Scripts/app.min.js":b"void 0;\n",
        "Content/media/test.png":bytes(range(256))}

def run(args):
    result=subprocess.run(list(map(str,args)),capture_output=True,timeout=180,text=True,errors='replace')
    if result.returncode:
        raise RuntimeError('Command failed '+str(args[0])+'\n'+(result.stdout+result.stderr)[:2200])
    return result.stdout

def build_application(root,site,csc,refs,location):
    src=root/'CallerTest.cs'
    source=APPLICATION
    if not location:
        source='\n'.join(line for line in source.splitlines() if '[CallerFilePath]' not in line and '[CallerLineNumber]' not in line)
    src.write_text(source,encoding='utf-8')
    binaries=site/'bin'
    if refs is None:
        command=[csc,'-nologo','-r:System.Web.dll']
    else:
        sdk=run(['dotnet','--list-sdks']).strip().splitlines()
        version,path=next(row.split(' ',1) for row in reversed(sdk) if row.startswith('10.'))
        command=['dotnet',Path(path.strip('[]'))/version/'Roslyn/bincore/csc.dll','-nologo','-noconfig','-nostdlib+']
        command.extend('-r:'+str(refs/(dll+'.dll')) for dll in ('mscorlib','System','System.Core','System.Web'))
    run([*command,'-target:library','-out:'+str(binaries/'CallerTest.dll'),'-r:'+str(binaries/'System.Web.Mvc.dll'),src])

def fixture(root,source,libs,csc=None,refs=None,location=True):
    site=root/'caller-input'
    shutil.copytree(libs,site/'bin')
    views=site/'Views/Proof'
    views.mkdir(parents=True)
    for relative in ['Web.config','Views/Web.config']:
        shutil.copyfile(source/relative,site/relative)
    (site/'Global.asax').write_text('<%@ Application Inherits="Evidence.Application" Language="C#" %>',encoding='utf-8')
    for relative,data in ASSETS.items():
        (site/relative).parent.mkdir(parents=True,exist_ok=True)
        (site/relative).write_bytes(data)
    build_application(root,site,csc,refs,location)
    view=VIEW if location else '\n'.join(line for line in VIEW.splitlines() if 'Helper.File' not in line and 'Helper.Line' not in line)
    for name in ['First','Second',*['Other'+str(i) for i in range(38)]]:
        (views/(name+'.cshtml')).write_text(view,encoding='utf8')
    return site

def contents(package):
    with zipfile.ZipFile(package) as z:
        for path,data in ASSETS.items():
            assert z.read(path)==data,path
        image=z.read('bin/BenchmarkViews.dll')
        assert b'__RazorBatch' not in image and 'Execute'.encode('utf-16-le') in image
        assert len([n for n in z.namelist() if n.endswith('.compiled')])==41
        return image

def windows(root,source,libs,exe,tools,driver):
    csc=exe.with_name('csc.exe')
    runner=root/'CallerProbe.exe'
    code=root/'CallerProbe.cs'
    code.write_text(RUNNER,encoding='utf-8')
    host=root/'ProbeHost.dll'
    run([csc,'-nologo','-platform:x64','-r:System.Web.dll','-r:'+str(host),'-out:'+str(runner),code])
    for location in (False,True):
        work=root/('location' if location else 'member')
        work.mkdir()
        site=fixture(work,source,libs,csc,location=location)
        stock=work/'caller-stock'
        candidate=work/'caller-candidate'
        package=work/'caller-candidate.zip'
        if location:
            stats=driver['invoke'](tools,site,package,reference_copy=stock)
            assert stats['original'] and stats['views']==40
        else:
            run([exe,'-nologo','-c','-v','/','-p',site,stock])
            stats=driver['invoke'](tools,site,package)
            assert stats['views']==40 and stats['independent']==40
            contents(package)
            compiler,_=driver['tool_files'](tools)
            print(run(['dotnet',compiler,'--check-callers',package]),flush=True)
        with zipfile.ZipFile(package) as z:
            z.extractall(candidate)
        results=[]
        for folder in (stock,candidate):
            for path,data in ASSETS.items():
                assert (folder/path).read_bytes()==data,path
            shutil.copy2(host,folder/'bin/ProbeHost.dll')
            file=folder.with_suffix('.txt')
            run([runner,folder,file])
            data=file.read_bytes()
            if location:
                assert len(re.findall(rb'<b>App_Web_[^<>]+[.]cs</b>',data,re.I))==2,data
                assert len(re.findall(rb'<i>[1-9][0-9]*</i>',data))==2,data
            results.append(data)
        assert results[0] and results[0]==results[1],results
        print('STOCK_PARITY',work.name,'exact System.Web responses, MVC base and 3 static assets',flush=True)

def main():
    parser=argparse.ArgumentParser()
    parser.add_argument('compiler',type=Path)
    parser.add_argument('references',type=Path)
    parser.add_argument('site',type=Path)
    opts=parser.parse_args()
    with tempfile.TemporaryDirectory() as folder:
        root=Path(folder)
        site=fixture(root,opts.site,opts.site/'bin',refs=opts.references,location=False)
        package=root/'test.zip'
        stats=run(['dotnet',opts.compiler,site,package,opts.references])
        assert 'independent=40' in stats,stats
        contents(package)
        print(run(['dotnet',opts.compiler,'--check-callers',package]),flush=True)
        def blocked(src,output):
            r=subprocess.run(['dotnet',str(opts.compiler),str(src),str(output),str(opts.references)],
                              text=True,capture_output=True,timeout=180)
            assert r.returncode==42 and 'STOCK_REQUIRED ' in r.stderr and not output.exists(),r.stderr
            assert not list(output.parent.glob(output.name+'.stage-*'))
            print(r.stderr.strip(),flush=True)
        location=fixture(root/'location',opts.site,opts.site/'bin',refs=opts.references)
        blocked(location,root/'blocked.zip')
        view=site/'Views/Proof/First.cshtml'
        view.write_text('''@functions { public int Number([System.Runtime.CompilerServices.CallerLineNumber] int value=0) { return value; } }
<p>@Number()</p>''',encoding='utf-8')
        blocked(site,root/'inline.zip')
        print('PASS. Independent methods and assets. Both location-dependent builds require System.Web.')

if __name__=='__main__':
    main()
