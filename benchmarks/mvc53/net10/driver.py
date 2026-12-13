"""Build the .NET 10 tool, invoke it and check the complete deployment archive."""
from pathlib import Path
import json
import os
import hashlib
import runpy
import shutil
import tempfile
import re
import subprocess
import time
import xml.etree.ElementTree as XML
import zipfile

def tool_files(tools):
    compiler=tools/'net10/BatchCompiler.dll'
    refs=Path(os.environ['ProgramFiles(x86)'])/'Reference Assemblies/Microsoft/Framework/.NETFramework/v4.8'
    assert (refs/'mscorlib.dll').is_file() and compiler.is_file()
    return compiler,refs

def setup(tools,libs):
    here=Path(__file__).resolve().parent
    version=subprocess.check_output(['dotnet','--version'],text=True,cwd=here).strip()
    print('Using SDK',version,flush=True)
    assert version.startswith('10.')
    subprocess.run(['dotnet','build',str(here/'BatchCompiler.csproj'),'-c','Release','--nologo','-v:q',
                    '-p:UseSharedCompilation=false','-p:RazorLibs='+str(libs),'-o',str(tools/'net10')],cwd=here,check=True)
    tool_files(tools)

def original_build(tools,app,path,bin_dir=None,reference_copy=None):
    if os.name!='nt' or path.suffix.lower()!='.zip' or path.exists():
        raise RuntimeError('A fresh ZIP destination and Windows .NET Framework are required for the original build')
    exe=Path(os.environ['SystemRoot'])/'Microsoft.NET/Framework64/v4.0.30319/aspnet_compiler.exe'
    merge=runpy.run_path(str(Path(__file__).resolve().parents[1]/'scoped/merge_tools.py'))
    with tempfile.TemporaryDirectory(dir=path.parent,prefix='stock-') as tmp:
        temp=Path(tmp)
        if bin_dir is not None:
            shutil.copytree(app,temp/'web')
            app=temp/'web'
            shutil.copytree(bin_dir,app/'bin')
        expected={p.relative_to(app).as_posix():hashlib.sha256(p.read_bytes()).digest()
                  for p in app.rglob('*') if p.is_file() and p.suffix.lower() not in ('.asax','.cshtml')}
        output=temp/'compiled'
        subprocess.run([str(exe),'-nologo','-c','-v','/','-p',str(app),str(output)],check=True,timeout=900)
        if reference_copy is not None:
            shutil.copytree(output,reference_copy)
        result=merge['run'](tools,output)
        count=sum(1 for _ in app.rglob('*.cshtml'))
        if count!=result['viewMappings']:
            raise ValueError('Original compiler mapping count differs')
        image=output/'bin/BenchmarkViews.dll'
        if not image.is_file():
            raise ValueError('Missing merged reference assembly')
        for name,digest in expected.items():
            if hashlib.sha256((output/name).read_bytes()).digest()!=digest:
                raise ValueError('Changed original artifact '+name)
        stats=dict(views=count,groups=result['viewAssemblies'],independent=0,imageBytes=image.stat().st_size,
                   original=True)
        staged=temp/'stock.zip'
        with zipfile.ZipFile(staged,'w',compression=zipfile.ZIP_DEFLATED,compresslevel=6) as z:
            for f in sorted(output.rglob('*')):
                if f.is_file():
                    z.write(f,f.relative_to(output).as_posix())
        check_archive(staged,app,temp,count,stats)
        staged.rename(path)
        print('STOCK_FALLBACK x64 aspnet_compiler and SDK merge',count,'views',flush=True)
        return stats

def invoke(tools,app,path,negative=None,reference_copy=None):
    compiler,refs=tool_files(tools)
    r=subprocess.run(['dotnet',str(compiler),str(app),str(path),str(refs)],
                     capture_output=True,text=True,errors='replace',timeout=600)
    text=r.stdout+r.stderr
    print(text[:2200],flush=True)
    if negative:
        assert r.returncode and negative in text and not path.exists(),text[:1200]
        print('REJECTED C',negative,flush=True)
        return
    if r.returncode==42 and 'STOCK_REQUIRED ' in text:
        return original_build(tools,app,path,reference_copy=reference_copy)
    r.check_returncode()
    return parse_result(text,path)

def parse_result(text,path):
    parsed=re.search(r'SOURCE_MERGE views=(\d+) groups=(\d+) units=(\d+) emits=1 bytes=(\d+)',text)
    assert parsed and path.exists()
    stats=dict(zip(['views','groups','units','imageBytes'],map(int,parsed.groups())))
    count=re.search(r'independent=(\d+)',text)
    assert count and int(count[1])==stats['views']==stats['groups']==stats['units']-1
    stats['independent']=int(count[1])
    return stats

def pipeline(tools,source,work,path,rebuild):
    compiler,refs=tool_files(tools)
    binary=work/'web/bin'
    assert not (source/'bin').exists() and not binary.exists()
    with subprocess.Popen(['dotnet',str(compiler),str(source),str(path),str(refs),str(binary),'--wait'],
                          stdin=subprocess.PIPE,stdout=subprocess.PIPE,stderr=subprocess.STDOUT,
                          text=True,errors='replace') as process:
        try:
            rebuild(work,stage_views=False)
            compiled=time.perf_counter()
            text,_=process.communicate('READY\n',timeout=600)
            emitted=time.perf_counter()
        except BaseException:
            process.kill()
            process.communicate()
            raise
        print(text[:2200],flush=True)
        if process.returncode==42 and 'STOCK_REQUIRED ' in text:
            stats=original_build(tools,source,path,binary)
            return stats,compiled,time.perf_counter()
        if process.returncode:
            raise subprocess.CalledProcessError(process.returncode,process.args,output=text)
        stats=parse_result(text,path)
        return stats,compiled,emitted

def check_archive(path,app,work,count,stats,bin_dir=None):
    expected={'/'+p.relative_to(app).as_posix().lower() for p in app.rglob('*.cshtml')}
    assert count==len(expected)==stats['views']
    table={}
    filenames=[]
    with zipfile.ZipFile(path) as z:
        names={p.lower() for p in z.namelist()}
        assert len(names)==len(z.namelist())
        assert XML.fromstring(z.read('PrecompiledApp.config')).get('updatable')=='false'
        assert z.getinfo('bin/BenchmarkViews.dll').file_size==stats['imageBytes']
        orig={f.relative_to(app).as_posix().lower() for f in app.rglob('*.dll')}
        if bin_dir is not None:
            assert not orig and (bin_dir/'Sample.dll').is_file()
            orig={'bin/'+f.name.lower() for f in bin_dir.glob('*.dll')}
        assert {p for p in names if p.endswith('.dll')}==orig|{'bin/benchmarkviews.dll'}
        assert {'/'+p for p in names if p.endswith('.cshtml')}==expected
        for name in z.namelist():
            if name.lower().endswith('.cshtml'):
                stub=z.read(name)
                assert len(stub)<250 and b'@' not in stub
            if not name.lower().endswith('.compiled'):
                continue
            filespec=XML.fromstring(z.read(name)).attrib
            key=filespec['virtualPath'].lower()
            assert filespec['assembly'].split(',')[0]=='BenchmarkViews'
            assert name.startswith('bin/')
            filenames.append(name[4:].lower())
            if key=='/global.asax':
                assert filespec['resultType']=='8' and filespec['type']=='ASP.global_asax'
                continue
            assert key in expected and key not in table and filespec['resultType']=='2'
            assert filespec['type'].startswith('ASP._Page_')
            table[key]=filespec['type']
    assert set(table)==expected and len(set(table.values()))==count and len(filenames)==count+1
    (work/'types.json').write_text(json.dumps(table,sort_keys=True),encoding='utf-8')
    (work/'groups.json').write_text(json.dumps([sorted(table)]),encoding='utf-8')
    (work/'archive-files.json').write_text(json.dumps(sorted(filenames)),encoding='utf-8')
    print('VERIFIED_ARCHIVE',len(table),'views, Global.asax and one generated assembly',flush=True)
