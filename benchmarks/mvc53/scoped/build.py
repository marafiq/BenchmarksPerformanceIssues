"""Build both .NET Framework x64 tools from the adjacent sources."""
from pathlib import Path
import os
import shutil
import subprocess
import sys

def compile_tools(root, msbuild, csc, razor_libs=None):
    here = Path(__file__).resolve().parent
    source = here.parent/'aspnet_compiler'
    for mode in (('scopes',) if razor_libs else ('folders','scopes')):
        working = root/mode
        working.mkdir(parents=True)
        for name in ('aspnet_compiler.cs','CompilerResources.resx','DataAnnotationsResources.Designer.cs','Release.csproj','ParallelBuild.cs'):
            directory = here if mode=='scopes' and name=='ParallelBuild.cs' else source
            shutil.copyfile(directory/name,working/name)
        subprocess.run([str(msbuild),'Release.csproj','/t:Rebuild','/p:Configuration=Release','/p:UseSharedCompilation=false','/nr:false','/nologo','/v:minimal'],check=True,cwd=working)
    provider = here.parent/'systemweb/System.Web/Hosting/MapPathBasedVirtualPathProvider.cs'
    subprocess.run([str(csc),'/nologo','/target:library','/optimize+','/debug-','/define:MVC53_BATCH_HOST',
        '/reference:System.Web.dll','/out:MvcScope.dll',str(provider),str(here/'ScopeProvider.cs')],
        cwd=root/'scopes/bin/Release',check=True)
    if razor_libs:
        dest=root/'shared/bin/Release'
        shutil.copytree(root/'scopes/bin/Release',dest)
        refs=['/reference:'+str(razor_libs/('System.Web.'+name+'.dll'))
              for name in ('WebPages','Razor','WebPages.Razor')]
        subprocess.run([str(csc),'/nologo','/target:library','/optimize+','/debug-',
            '/define:MVC53_BATCH_HOST;MVC53_SHARED_WRITES','/reference:System.Web.dll',*refs,
            '/out:MvcScope.dll',str(provider),str(here/'ScopeProvider.cs'),str(here/'SharedWrites.cs')],
            cwd=dest,check=True)

if __name__=='__main__':
    if len(sys.argv)!=2 or os.name!='nt':
        raise SystemExit('In Developer PowerShell run py -3.12 build.py NEW_FOLDER')
    target=Path(sys.argv[1]).resolve()
    target.mkdir(parents=True)
    compile_tools(target, 'MSBuild.exe', Path(os.environ['SystemRoot'])/'Microsoft.NET/Framework64/v4.0.30319/csc.exe')
    print(target/'scopes/bin/Release/MvcCleanCompiler.exe')
