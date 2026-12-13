"""Local structural tests. Requires the benchmark sources. Does not invoke a compiler."""
import runpy, ast, hashlib, json, os, tempfile, xml.etree.ElementTree as XML
from pathlib import Path

here=Path(__file__).resolve().parent
merging=False
sharing=False
rewrite=False
merger=runpy.run_path(str(here/'merge_tools.py'))
p=(here/'benchmark.py').read_text()
original=(here.parent/'systemweb/benchmark.py').read_text()
def funcs(text):
    return {n.name:n for n in ast.parse(text).body if isinstance(n,ast.FunctionDef)}
f=funcs(p)
canonical=p.replace('def check_build(out,expected,work,cache=None):','def check_build(out,expected,work):').replace(
    '        element = XML.parse(f).getroot()\n        if cache is not None:\n            cache[f.name]=element\n        m = element.attrib',
    '        m = XML.parse(f).getroot().attrib')
assert ast.dump(funcs(canonical)['check_build'])==ast.dump(funcs(original)['check_build'])
stage=f['restore_and_build']
assert ast.unparse(stage.args)=='work, stage_views=True'
branch=stage.body[1]
assert ast.unparse(branch.test)=='stage_views' and [ast.unparse(x) for x in branch.orelse]==['app.mkdir()']
stage.args=funcs(original)['restore_and_build'].args
stage.body[1:2]=branch.body
for name in ('generate','restore_and_build','digest','metadata'):
    assert ast.dump(f[name])==ast.dump(funcs(original)[name]),name
for name in ['put','digest','generate','check_build','compare']:
    exec(compile(ast.Module(body=[f[name]],type_ignores=[]),name,'exec'))
exec(p[p.index('viewconfig ='):p.index('import hashlib, sys')])
def emit(s):
    pass

def must_reject(call):
    try:
        call()
    except AssertionError:
        return
    raise RuntimeError('The fault was missed')

def between(text, a, b):
    return text.split(a,1)[1].split(b,1)[0]

for a,b in [('private sealed class Request','public int CompareAll'),('foreach (string token','throw new Exception("Model or view mismatch " + url);'),('public int Check(string catalog)','    runner = root')]:
    assert between(p,a,b)==between(original,a,b)
for cases in (2,13):
    controllers=10 if cases==13 else 1
    pages=10
    pergroup=4
    count=cases*pergroup*controllers*pages
    with tempfile.TemporaryDirectory() as temp:
        root=Path(temp)
        source=root/'web'
        libs=root/'libs'
        generate()
        views=['/'+f.relative_to(source).as_posix().lower() for f in source.rglob('*.cshtml')]
        assert len(views)==len(set(views))==count*2+cases*13+4
        assert len((root/'urls.txt').read_text().splitlines())==count
        assert len(list(source.rglob('Web.config')))==cases*5+2
        sizes={'/'+f.relative_to(source).as_posix().lower():f.stat().st_size for f in source.rglob('*.cshtml')}
        views_index={path:index for index,path in enumerate(views)}
        for label in 'AC':
            work=root/label
            out=work/'unpacked'
            dest=out/'bin'
            dest.mkdir(parents=True)
            put(out/'PrecompiledApp.config','<precompiledApp updatable="false"/>')
            groups={}
            for path in views:
                group=path.rsplit('/',1)[0] if label=='A' else path.split('/views/')[0]
                groups.setdefault(group,[]).append(path)
            assert len(groups)==(3+cases*(1+4*(controllers+2)) if label=='A' else cases*5+1)
            workers=[[] for _ in range(4)]
            loads=[0]*4
            for group,items in sorted(groups.items(),key=lambda g:(-sum(sizes[x] for x in g[1]),g[0])):
                i=min(range(4),key=lambda i:(loads[i],len(workers[i])))
                workers[i].extend(items)
                loads[i]+=sum(sizes[x] for x in items)
            assert sorted(sum(workers,[]))==sorted(views)
            print('Local inventory',label,count,len(views),len(groups),list(map(len,workers)),flush=True)
            i=0
            for k,items in enumerate(groups.values()):
                asm='App_Web_'+str(k)
                (dest/(asm+'.dll')).touch()
                for path in items:
                    put(dest/(str(i)+'.compiled'),f'<preserve virtualPath="{path}" assembly="{asm}" type="T{views_index[path]}"/>')
                    i+=1
            assert check_build(out,set(views),work)==len(groups)
            for name in ('static.json','inputs.json'):
                put(work/name,'{}')
            put(work/'responses.txt','sample\n'*count)
            put(work/'report.json',json.dumps(dict(dlls=len(groups),views=1,toZIP=2,total=3)))
            intact=(dest/'0.compiled').read_bytes()
            (dest/'0.compiled').unlink()
            must_reject(lambda:check_build(out,set(views),work))
            (dest/'0.compiled').write_bytes(intact)
            put(dest/'App_global.asax.compiled','<preserve virtualPath="/global.asax" assembly="App_global.asax" type="ASP.global_asax"/>')
            (dest/'Sample.dll').touch()
            (dest/'App_global.asax.dll').touch()
            cache={} if label=='C' else None
            assert check_build(out,set(views),work,cache)==len(groups)
            plan=merger['prepare_catalog'](out,cache)
            assert len(plan[0])==len(groups)
            assert len(plan[0])+len(plan[1])==len(views)
            native_inputs=list(dest.glob('*.compiled'))
            names=[XML.parse(f).getroot().get('assembly').lower() for f in native_inputs]
            assert len(names)==len(groups)+1==len(set(names))
            assert set(names)=={f.stem.lower() for f in dest.glob('App_*.dll')}
            sdk_name='BenchmarkViews, Version=0.0.0.0' if cases==2 and label=='C' else 'BenchmarkViews'
            def fake_merge():
                for file in list(dest.glob('App_*.dll')):
                    file.unlink()
                for file in native_inputs:
                    m=XML.parse(file).getroot()
                    m.set('assembly',sdk_name)
                    XML.ElementTree(m).write(file)
                (dest/'BenchmarkViews.dll').touch()
                return {}
            if cache is not None:
                result=merger['overlap_catalog'](out,*plan,fake_merge)
                assert result['overlappedMappings']==(len(plan[1]) if cases==13 else 0)
                assert not (work/'pending-mappings').exists()
            else:
                fake_merge()
                merger['finish_catalog'](out,*plan)
            for file in dest.glob('*.compiled'):
                orig=XML.parse(work/'before-merge-bin'/file.name).getroot()
                orig.set('assembly',sdk_name)
                assert orig.attrib==XML.parse(file).getroot().attrib
            def test_merge():
                return merger['inspect_merged'](out,set(views),work,{'bin/Sample.dll':'hash'})
            assert test_merge()==1
            (dest/'App_Web_remnant.dll').touch()
            must_reject(test_merge)
            (dest/'App_Web_remnant.dll').unlink()
            if cases==2:
                mapping=dest/'0.compiled'
                merged=mapping.read_bytes()
                mapping.write_bytes(intact)
                must_reject(test_merge)
                mapping.unlink()
                must_reject(test_merge)
                mapping.write_bytes(merged)
                bad=XML.parse(mapping).getroot()
                bad.set('type','WrongType')
                XML.ElementTree(bad).write(mapping)
                must_reject(test_merge)
                mapping.write_bytes(merged)
                assert test_merge()==1
            put(work/'report.json',json.dumps(dict(dlls=len(groups),views=1,toZIP=2,total=3,merge=1,mergeTool=dict(toolHash='test'),mergedDlls=1)))
        if cases==2:
            compare()
            merging=True
            compare()
            sharing=True
            must_reject(compare)
            for filename in ('report.json','groups.json'):
                (root/'A'/filename).write_bytes((root/'C'/filename).read_bytes())
            compare()
            manifest=root/'C/groups.json'
            parts=json.loads(manifest.read_text())
            parts[0][0],parts[1][0]=parts[1][0],parts[0][0]
            put(manifest,json.dumps(sorted(sorted(g) for g in parts)))
            must_reject(compare)
            sharing=merging=False
        else:
            must_reject(compare)
print('PASS. Local inventory and failure detection only.')
