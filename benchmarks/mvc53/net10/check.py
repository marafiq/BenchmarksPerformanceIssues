"""Independent compiler checks on a locally generated synthetic MVC application."""
from pathlib import Path
import argparse
import runpy
import tempfile
import subprocess
import shutil
import zipfile

args=argparse.ArgumentParser()
args.add_argument('compiler',type=Path)
args.add_argument('reference_assemblies',type=Path)
args.add_argument('site',type=Path,help='Fixture web directory after the Release MSBuild step')
a=args.parse_args()
validate=runpy.run_path(str(Path(__file__).with_name('driver.py')))['check_archive']

def compile_site(label,fail=None):
    out=temp/(label+'.zip')
    proc=subprocess.run(['dotnet',str(a.compiler),str(site),str(out),str(a.reference_assemblies)],
                        capture_output=True,text=True,timeout=150)
    text=proc.stdout+proc.stderr
    if fail:
        assert proc.returncode and fail in text and not out.exists(),text[:1200]
        assert not list(temp.glob(label+'.zip.stage-*'))
        print('Rejected',label,fail,flush=True)
        return text
    else:
        assert proc.returncode==0 and out.is_file(),text[:1200]
        return out,text

with tempfile.TemporaryDirectory() as t:
    temp=Path(t)
    site=temp/'site'
    shutil.copytree(a.site/'bin',site/'bin')
    for p in ['Web.config','Views/Web.config','Global.asax']:
        (site/p).parent.mkdir(parents=True,exist_ok=True)
        shutil.copy2(a.site/p,site/p)
    pages=site/'Views'
    one=pages/'One.cshtml'
    two=pages/'Two.cshtml'
    three=pages/'Three.cshtml'
    body='@model Bench.Row\n@{ ViewBag.Title = "TITLE"; }\n<div>TITLE @Model.Name @(Model.Id + 6)</div>'
    one.write_text(body.replace('TITLE','Red'),encoding='utf8')
    two.write_text(body.replace('TITLE','Green'),encoding='utf8')
    three.write_text(body.replace('TITLE','Blue').replace('+ 6','* 9'),encoding='utf8')
    path,log=compile_site('distinct')
    assert 'views=3 groups=3 ' in log,log
    with zipfile.ZipFile(path) as archive:
        image=archive.read('bin/BenchmarkViews.dll')
        assert all(s.encode('utf-16-le') in image for s in ('Red','Green','Blue'))
        validate(path,site,temp,3,dict(views=3,imageBytes=len(image)))
    two.write_text(body.replace('Model.Id','Model.MissingSharedMember'))
    message=compile_site('member','MissingSharedMember')
    assert '/Views/Two.cshtml(3,' in message and 'Generated C#' not in message,message[:1200]
    two.write_text('@model Bench.Row\n<p>@Model.MissingTypedMember</p>')
    message=compile_site('short-member','MissingTypedMember')
    assert '/Views/Two.cshtml(2,' in message and 'Generated C#' not in message,message[:1200]
    two.write_text('@model Bench.Row\n@model System.String\n<div>@Model</div>')
    compile_site('twomodels','Only one @model')
    two.write_text('@model Bench.Row\n@inherits System.Web.Mvc.WebViewPage<Bench.Row>\n@Model')
    compile_site('inherits','both @model and @inherits')
    two.write_text('@model Bench.Row\n@if (true) { <p>broken</p>')
    compile_site('malformed','Two.cshtml')
    two.write_text(body)
    for path in ['App_Data/confidential.css','App_Code/source.cs','secrets.config','backup.cshtml.bak','bin/invalid.js']:
        (site/path).parent.mkdir(exist_ok=True)
        (site/path).write_text('must never be published')
        compile_site(path.replace('/','_'),'Unsupported file or configuration boundary')
        (site/path).unlink()
        if path.startswith('App_'):
            (site/path).parent.rmdir()
    config=site/'Web.config'
    initial=config.read_bytes()
    config.write_bytes(initial.replace(b'debug="false"',b'debug="true"'))
    compile_site('debug','Expected the .NET 4.8')
    config.write_bytes(initial)
    (pages/'Nested').mkdir()
    (pages/'Nested/Web.config').write_text('<configuration/>')
    compile_site('nested','Unsupported file or configuration boundary')
    (pages/'Nested/Web.config').unlink()
    two.write_text(body)
    (pages/'Nested/Index.cshtml').write_text(body)
    (pages/'Nested_Index.cshtml').write_text(body)
    compile_site('collision','collision')
    print('PASS. Synthetic code generation and rejection tests. HTTP checks require Windows.')
