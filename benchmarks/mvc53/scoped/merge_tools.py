"""SDK merge setup, invocation and checks for the generated non-updatable MVC fixture."""
import ctypes
import hashlib
import json
import os
from pathlib import Path
import shutil
import struct
import subprocess
import time
import xml.etree.ElementTree as XML

NAME='BenchmarkViews'

def sha(path):
    with open(path,'rb') as stream:
        return hashlib.file_digest(stream,'sha256').hexdigest()

def header(tool):
    data=tool.read_bytes()
    offset=struct.unpack_from('<I',data,0x3c)[0]
    assert data[offset:offset+4]==b'PE\0\0'
    machine=struct.unpack_from('<H',data,offset+4)[0]
    flags=struct.unpack_from('<H',data,offset+22)[0]
    return machine,flags

def prepare(tools,msbuild):
    sdk=Path(os.environ['ProgramFiles(x86)'])/'Microsoft SDKs/Windows'
    available=[p for p in sdk.rglob('aspnet_merge.exe') if '4.8' in str(p)]
    if not available:
        raise FileNotFoundError('The .NET Framework 4.8 SDK merge tool is required')
    original=max(available,key=lambda p:(header(p)[0]==0x8664,'x64' in str(p).lower(),str(p)))
    folder=tools/'merge'
    folder.mkdir()
    source_hash=sha(original)
    machine,flags=header(original)
    merger=original
    address_change=False
    if machine==0x14c and not flags & 0x20:
        editbins=sorted((msbuild.parents[4]/'VC/Tools/MSVC').glob('*/bin/Hostx64/x64/editbin.exe'))
        if not editbins:
            raise FileNotFoundError('Install the Visual Studio x64 C++ build tools for EDITBIN')
        editor=editbins[-1]
        merger=folder/original.name
        shutil.copyfile(original,merger)
        config=original.with_suffix('.exe.config')
        if config.exists():
            shutil.copyfile(config,folder/config.name)
        env=dict(os.environ,PATH=str(editor.parent)+os.pathsep+os.environ['PATH'])
        subprocess.run([str(editor),'/NOLOGO','/LARGEADDRESSAWARE',str(merger)],cwd=folder,env=env,check=True)
        assert header(merger)[1] & 0x20
        address_change=True
    assert sha(original)==source_hash
    details=dict(installed=str(original),installedHash=source_hash,tool=str(merger),toolHash=sha(merger),
                 largeAddressCopy=address_change,assembly=NAME)
    print('MERGE_TOOL',json.dumps(details),flush=True)
    (folder/'tool.json').write_text(json.dumps(details))

def prepare_catalog(out,cache=None):
    original=out.parent/'before-merge-bin'
    binary=out/'bin'
    binary.rename(original)
    binary.mkdir()
    representatives={}
    deferred=[]
    folders={}
    available={p.name.lower() for p in original.glob("*.dll") if p.is_file()} if cache is not None else None
    for f in sorted(original.iterdir()):
        if f.is_dir():
            shutil.copytree(f,binary/f.name)
            continue
        if f.suffix.lower()=='.compiled':
            if cache is None:
                data=f.read_bytes()
                info=XML.fromstring(data).attrib
            else:
                data=cache[f.name]
                info=data.attrib
            path=info.get('virtualPath','').lower()
            if path.endswith('.cshtml'):
                name=info['assembly']
                key=name.lower()
                assert key.startswith('app_web_')
                assert (key+'.dll' in available if cache is not None else (original/(name+'.dll')).is_file())
                folders.setdefault(key,set()).add(path.rsplit('/',1)[0])
                if key in representatives:
                    deferred.append((f.name,key,data))
                    continue
                representatives[key]=(f.name,info['virtualPath'],info['type'])
        shutil.copyfile(f,binary/f.name)
    assert set(representatives)=={f.stem.lower() for f in binary.glob('App_Web_*.dll')}
    assert len(representatives)>0
    print('MERGE_CATALOG',len(representatives),'distinct view DLLs',len(deferred),'additional mappings',
          sum(len(v)>1 for v in folders.values()),'DLLs spanning several folders',flush=True)
    return representatives,deferred

def sdk_names(out,representatives):
    binary=out/'bin'
    merged={}
    for key,(filename,path,typename) in representatives.items():
        info=XML.parse(binary/filename).getroot().attrib
        assert info['virtualPath']==path and info['type']==typename
        assert info['assembly'].split(',')[0].lower()==NAME.lower()
        merged[key]=info['assembly']
    return merged

def write_catalog(binary,deferred,merged):
    for filename,key,data in deferred:
        tree=XML.fromstring(data) if isinstance(data,bytes) else data
        assert tree.get('assembly').lower()==key
        old=tree.get('assembly')
        tree.set('assembly',merged[key])
        try:
            with (binary/filename).open('xb') as stream:
                XML.ElementTree(tree).write(stream,encoding='utf-8',xml_declaration=True)
        finally:
            tree.set('assembly',old)

def check_files(out):
    assert {f.name for f in (out/'bin').glob('*.compiled')}=={f.name for f in (out.parent/'before-merge-bin').glob('*.compiled')}

def finish_catalog(out,representatives,deferred):
    write_catalog(out/'bin',deferred,sdk_names(out,representatives))
    check_files(out)

def overlap_catalog(out,representatives,deferred,invoke):
    from concurrent.futures import ThreadPoolExecutor
    staging=out.parent/'pending-mappings'
    staging.mkdir()
    predicted={key:NAME for key in representatives}
    with ThreadPoolExecutor(max_workers=1) as executor:
        task=executor.submit(write_catalog,staging,deferred,predicted)
        result=invoke()
        task.result()
    actual=sdk_names(out,representatives)
    if actual!=predicted:
        shutil.rmtree(staging)
        write_catalog(out/'bin',deferred,actual)
    else:
        for item in list((out/'bin').iterdir()):
            assert not (staging/item.name).exists()
            item.rename(staging/item.name)
        (out/'bin').rmdir()
        staging.rename(out/'bin')
    check_files(out)
    result['overlappedMappings']=len(deferred) if actual==predicted else 0
    return result

def run(tools,out,cache=None):
    start=time.perf_counter()
    representatives,deferred=prepare_catalog(out,cache)
    if cache is None:
        result=invoke_sdk(tools,out)
        finish_catalog(out,representatives,deferred)
    else:
        result=overlap_catalog(out,representatives,deferred,lambda:invoke_sdk(tools,out))
    result['sdkSeconds']=result['seconds']
    result['seconds']=time.perf_counter()-start
    result['viewAssemblies']=len(representatives)
    result['viewMappings']=len(representatives)+len(deferred)
    print('MERGE_INCLUDING_CATALOG',json.dumps(result),flush=True)
    return result

def invoke_sdk(tools,out):
    details=json.loads((tools/'merge/tool.json').read_text())
    tool=Path(details['tool'])
    assert sha(tool)==details['toolHash']
    assert not (out/'bin'/(NAME+'.dll')).exists()
    command=[str(tool),str(out),'-o',NAME,'-nologo']
    print('MERGE_COMMAND',subprocess.list2cmdline(command),flush=True)
    t=time.perf_counter()
    with subprocess.Popen(command,stdout=subprocess.PIPE,stderr=subprocess.STDOUT,text=True,errors='replace') as proc:
        handle=ctypes.c_void_p(int(proc._handle))
        wow=ctypes.c_int()
        ok=ctypes.windll.kernel32.IsWow64Process(handle,ctypes.byref(wow))
        try:
            text,_=proc.communicate(timeout=780)
        except subprocess.TimeoutExpired:
            proc.kill()
            proc.communicate()
            raise
        elapsed=time.perf_counter()-t
        class Counters(ctypes.Structure):
            _fields_=[('cb',ctypes.c_uint32),('faults',ctypes.c_uint32)]+[(k,ctypes.c_size_t) for k in 'peakWS ws peakPaged paged peakNonPaged nonPaged pagefile peakPagefile'.split()]
        mem=Counters()
        mem.cb=ctypes.sizeof(mem)
        valid=ctypes.windll.psapi.GetProcessMemoryInfo(handle,ctypes.byref(mem),mem.cb)
    result=dict(seconds=elapsed,returncode=proc.returncode,bits=(32 if wow.value else 64) if ok else None,
                peakMiB=round(mem.peakWS/1048576,1) if valid else None,toolHash=details['toolHash'])
    print('MERGE_RESULT',json.dumps(result),text[-2400:],flush=True)
    if proc.returncode:
        raise subprocess.CalledProcessError(proc.returncode,command,text)
    assert (out/'bin'/(NAME+'.dll')).is_file(),'Missing SDK output'
    return result

def inspect_merged(out,expected,work,inputs):
    assert XML.parse(out/'PrecompiledApp.config').getroot().get('updatable')=='false'
    binpath=out/'bin'
    shipped={p.relative_to(out).as_posix().lower() for p in out.rglob('*') if p.is_file() and p.suffix.lower()=='.dll'}
    original={k.lower() for k in inputs if k.lower().endswith('.dll')}
    wanted=original|{'bin/'+NAME.lower()+'.dll'}
    assert shipped==wanted,('Extra or missing assemblies',sorted(shipped^wanted)[:8])
    old=json.loads((work/'types.json').read_text())
    table,rows,extra={},[],[]
    for f in binpath.glob('*.compiled'):
        m=XML.parse(f).getroot().attrib
        assembly=m.get('assembly','').split(',')[0]
        assert assembly.lower()==NAME.lower(),(f.name,assembly)
        k=m.get('virtualPath','').lower()
        if k.endswith('.cshtml'):
            assert k not in table and m['type'] and m['type']==old[k],k
            table[k]=m['type']
            rows.append('|'.join([m['virtualPath'],m['type'],assembly]))
        else:
            extra.append((f.name,k,m.get('type','')))
    assert table.keys()==expected and table==old
    assert len(extra)==1 and ('global.asax' in extra[0][0].lower() or extra[0][1].endswith('global.asax')),extra[:4]
    for f in out.rglob('*.cshtml'):
        assert f.stat().st_size < 250 and b'@' not in f.read_bytes()
    (work/'merged-catalog.txt').write_text('\n'.join(rows),encoding='utf-8')
    (work/'merged-types.json').write_text(json.dumps(table,sort_keys=True),encoding='utf-8')
    assembly=binpath/(NAME+'.dll')
    print('MERGED_PACKAGE',NAME,len(table),'views',extra,'generated DLLs',len(shipped-original),
          'input DLLs',len(original),'bytes',assembly.stat().st_size,'sha256',sha(assembly),flush=True)
    return len(shipped-original)
