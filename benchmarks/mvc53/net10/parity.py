"""Compare full parsing to within-build reuse on fresh independent compiles."""
from pathlib import Path
import argparse
import os
import re
import shutil
import subprocess
import tempfile
from zipfile import ZipFile
import hashlib

def check_pair(compiler,site,refs,root,case,failure=None):
    artifacts=[]
    for mode in ('1','0'):
        out=root/(case+'-'+mode+'.zip')
        run=subprocess.run(['dotnet',str(compiler),str(site),str(out),str(refs)],
            env=dict(os.environ,MVC53_PARSE_EACH=mode),capture_output=True,text=True,timeout=300)
        log=run.stdout+run.stderr
        print(case,mode,log.splitlines()[0][:300],flush=True)
        if failure:
            assert run.returncode and failure in log and not out.exists(),log[:1200]
            continue
        assert run.returncode==0 and out.exists(),log[:1200]
        covered=int(re.search(r'covered=(\d+)',log).group(1))
        if mode=='1':
            assert covered==0
        else:
            assert covered>0
        artifacts.append(out)
    if failure:
        return
    with ZipFile(artifacts[0]) as a,ZipFile(artifacts[1]) as b:
        assert a.namelist()==b.namelist()
        for name in a.namelist():
            assert a.read(name)==b.read(name),name
        print('Matched',len(a.namelist()),'files, assembly SHA-256',
              hashlib.sha256(a.read('bin/BenchmarkViews.dll')).hexdigest(),flush=True)

def check_forwarders(compiler,site,refs,root,case):
    packages=[]
    for mode in ('1','0'):
        path=root/(case+'-forwarders-'+mode+'.zip')
        r=subprocess.run(['dotnet',str(compiler),str(site),str(path),str(refs)],
            env=dict(os.environ,MVC53_ROSLYN_WRAPPERS=mode,MVC53_PARSE_EACH='0'),
            capture_output=True,text=True,timeout=360)
        assert r.returncode==0,(r.stdout+r.stderr)[:1500]
        count=int(re.search(r'forwarders=(\d+)',r.stdout)[1])
        print(case,'forwarders',count,flush=True)
        assert (count==0)==(mode=='1')
        packages.append(str(path))
    subprocess.run(['dotnet',str(compiler),'--compare',*packages],check=True,timeout=180)

def main():
    parser=argparse.ArgumentParser()
    parser.add_argument('compiler',type=Path)
    parser.add_argument('references',type=Path)
    parser.add_argument('fixture',type=Path)
    parser.add_argument('--full',action='store_true')
    opts=parser.parse_args()
    with tempfile.TemporaryDirectory() as folder:
        root=Path(folder)
        site=root/'src'
        shutil.copytree(opts.fixture/'bin',site/'bin')
        for relative in ('Web.config','Views/Web.config','Global.asax'):
            (site/relative).parent.mkdir(exist_ok=True)
            shutil.copyfile(opts.fixture/relative,site/relative)
        for i in range(8):
            for name,body in [
                ('literal','@{ ViewBag.Title = "ValueNN"; }\n<div data-value="TextNN">RowNN @Model.Name</div>'),
                ('expression','<em>@(Model.Id + NN)</em>'),
                ('identifier','@{ var localNN = Model.Name; }<i>@localNN</i>'),
                ('escape',r'@{ ViewBag.Title = "\u00NN"; }<b>@ViewBag.Title</b>'),
                ('tag','<elementNN>@Model.Name</elementNN>'),
                ('section','@section SectionNN {<b>@Model.Id</b>}'),
                ('variable','<span>@Model.Name</span>'),
                ('expressiontext','<div>1234 @Model.Name MoreNN</div>')]:
                text='@model Bench.Row\n'+body.replace('NN',str(i+10))
                (site/'Views'/(name+str(i)+'.cshtml')).write_text(text,encoding='utf-8')
        check_pair(opts.compiler,site,opts.references,root,'different')
        bad=site/'Views/variable2.cshtml'
        bad.write_text('@model Bench.Row\n<span>@Model.Nope</span>')
        check_pair(opts.compiler,site,opts.references,root,'invalid','Nope')
        bad.write_text('@model Bench.Row\n<span>@(Model.Id + 08</span>')
        check_pair(opts.compiler,site,opts.references,root,'syntax','variable2.cshtml')
        bad.unlink()
        for i in range(40):
            value=fr'User{i:02d} \\ \" \u03a9'
            path=site/'Views'/f'Forward{i:02d}.cshtml'
            path.write_text('@model Bench.Row\n@{ ViewBag.Title = "'+value+'"; }\n<span>Label'+str(i)+' @Model.Name</span>',encoding='utf8')
        check_forwarders(opts.compiler,site,opts.references,root,'escaped')
        path.write_text('@model Bench.Row\n<p>@Model.Nope</p>')
        check_pair(opts.compiler,site,opts.references,root,'broken-forwarder','Nope')
        if opts.full:
            check_pair(opts.compiler,opts.fixture,opts.references,root,'full')
            check_forwarders(opts.compiler,opts.fixture,opts.references,root,'full')

if __name__=='__main__':
    main()
