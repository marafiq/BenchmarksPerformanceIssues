"""Build the .NET 10 tool, invoke it and check the complete deployment archive."""
from pathlib import Path
import json
import os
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

def invoke(tools,app,path,negative=None):
    compiler,refs=tool_files(tools)
    r=subprocess.run(['dotnet',str(compiler),str(app),str(path),str(refs)],
                     capture_output=True,text=True,errors='replace',timeout=600)
    text=r.stdout+r.stderr
    print(text[:2200],flush=True)
    if negative:
        assert r.returncode and negative in text and not path.exists(),text[:1200]
        print('REJECTED C',negative,flush=True)
        return
    r.check_returncode()
    parsed=re.search(r'SOURCE_MERGE views=(\d+) groups=(\d+) units=(\d+) emits=1 bytes=(\d+)',text)
    assert parsed and path.exists()
    return dict(zip(['views','groups','units','imageBytes'],map(int,parsed.groups())))

def check_archive(path,app,work,count,stats):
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
            assert filespec['assembly']=='BenchmarkViews'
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
