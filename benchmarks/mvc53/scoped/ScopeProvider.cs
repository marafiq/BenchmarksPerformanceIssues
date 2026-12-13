using System.Web.Hosting;

[assembly: System.Web.PreApplicationStartMethod(typeof(MvcScope.Startup), "Start")]

namespace MvcScope {
    public static class Startup {
        public static void Start() {
            HostingEnvironment.RegisterVirtualPathProvider(new MapPathBasedVirtualPathProvider());
#if MVC53_SHARED_WRITES
            SharedWrites.Install();
#endif
        }
    }
}
