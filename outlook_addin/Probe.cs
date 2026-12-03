// PDFQuickSign .NET / COM activation diagnostic; never creates Outlook or touches mail.
// Compile with .NET Framework 4.x csc; run /managed <dll> and /com in separate processes.
using System;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using Microsoft.Win32;

public class PDFQuickSignComProbe
{
    private const string ProgId = "PDFQuickSign.OutlookAddin.Connect";
    private const string ClassGuid = "9BF4B814-5C3D-4A65-8FB9-7C14EA986FE2";
    private const string ClassName = "PDFQuickSign.OutlookAddin.Connect";

    private static void ErrorDetails(Exception ex)
    {
        if (ex == null) return;
        Console.Error.WriteLine(ex.ToString());
        FileNotFoundException missing = ex as FileNotFoundException;
        if (missing != null)
        {
            Console.Error.WriteLine("MISSING_ASSEMBLY=" + (missing.FileName ?? "<unknown>"));
            if (!String.IsNullOrEmpty(missing.FusionLog))
                Console.Error.WriteLine("FUSION=" + missing.FusionLog);
        }
        FileLoadException loading = ex as FileLoadException;
        if (loading != null && !String.IsNullOrEmpty(loading.FusionLog))
            Console.Error.WriteLine("FUSION=" + loading.FusionLog);
        ReflectionTypeLoadException types = ex as ReflectionTypeLoadException;
        if (types != null)
            foreach (Exception child in types.LoaderExceptions) ErrorDetails(child);
        if (ex.InnerException != null) ErrorDetails(ex.InnerException);
    }

    private static string RegValue(RegistryKey key, string name)
    {
        if (key == null) return "<missing registry key>";
        object value = key.GetValue(name);
        return value == null ? "<missing>" : Convert.ToString(value);
    }

    private static void PrintEffectiveRegistration()
    {
        // HKCR is the merged registration view the COM runtime actually sees.
        using (RegistryKey key = Registry.ClassesRoot.OpenSubKey(
            @"CLSID\{" + ClassGuid + @"}\InprocServer32"))
        {
            Console.WriteLine("EFFECTIVE_REG_DLL=" + RegValue(key, ""));
            Console.WriteLine("EFFECTIVE_REG_ASSEMBLY=" + RegValue(key, "Assembly"));
            Console.WriteLine("EFFECTIVE_REG_CLASS=" + RegValue(key, "Class"));
            Console.WriteLine("EFFECTIVE_REG_CODEBASE=" + RegValue(key, "CodeBase"));
            Console.WriteLine("EFFECTIVE_REG_RUNTIME=" + RegValue(key, "RuntimeVersion"));
        }
        Console.WriteLine("PROCESS_BITNESS=" + (IntPtr.Size * 8).ToString());
        Console.WriteLine("CLR_RUNTIME=" + Environment.Version.ToString());
    }

    // Unlike LoadFrom(), this mimics ordinary CLR assembly-name probing.
    // A successful LoadFrom() alone does not prove COM activation can bind.
    private static int CheckByName(string path)
    {
        try
        {
            string full = Path.GetFullPath(path);
            AssemblyName identity = AssemblyName.GetAssemblyName(full);
            Console.WriteLine("BINDING_APP_BASE=" + AppDomain.CurrentDomain.BaseDirectory);
            Console.WriteLine("BINDING_ASSEMBLY=" + identity.FullName);
            Assembly loaded = Assembly.Load(identity);
            Console.WriteLine("BINDING_LOADED_FROM=" + loaded.Location);
            if (!String.Equals(Path.GetFullPath(loaded.Location), full, StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("Assembly.Load resolved a different DLL");
            Type type = loaded.GetType(ClassName, true);
            if (Activator.CreateInstance(type) == null)
                throw new InvalidOperationException("Managed instance creation returned null");
            Console.WriteLine("BINDING_BY_NAME_OK");
            return 0;
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("BINDING_BY_NAME_FAILED HRESULT 0x" + ex.HResult.ToString("X8"));
            ErrorDetails(ex);
            return 14;
        }
    }

    private static void OnAssemblyResolve(object sender, ResolveEventArgs args)
    {
        // Diagnostic only: never preload an assembly or change CLR resolution.
        Console.Error.WriteLine("FUSION_REQUEST=" + args.Name);
        Console.Error.WriteLine("FUSION_REQUESTED_BY=" +
            (args.RequestingAssembly == null ? "<unknown>" : args.RequestingAssembly.FullName));
    }

    private static int CheckIdentity(string path)
    {
        try
        {
            AssemblyName name = AssemblyName.GetAssemblyName(Path.GetFullPath(path));
            byte[] token = name.GetPublicKeyToken();
            if (token == null || token.Length != 8)
                throw new InvalidOperationException("DLL is not strong-name signed (PublicKeyToken=null)");
            Console.WriteLine("ASSEMBLY_IDENTITY=" + name.FullName);
            Console.WriteLine("ASSEMBLY_PUBLIC_KEY_TOKEN=" + BitConverter.ToString(token).Replace("-", "").ToLowerInvariant());
            return 0;
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("ASSEMBLY_IDENTITY_FAILED HRESULT 0x" + ex.HResult.ToString("X8"));
            ErrorDetails(ex);
            return 15;
        }
    }

    private static int CheckManaged(string path)
    {
        try
        {
            string full = Path.GetFullPath(path);
            Console.WriteLine("MANAGED_FILE_EXISTS=" + File.Exists(full));
            if (!File.Exists(full)) throw new FileNotFoundException("COM DLL absent", full);
            AssemblyName name = AssemblyName.GetAssemblyName(full);
            Console.WriteLine("MANAGED_ASSEMBLY_IDENTITY=" + name.FullName);
            if (!String.Equals(name.Name, "PDFQuickSign.OutlookAddin", StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("Unexpected assembly identity");
            Assembly assembly = Assembly.LoadFrom(full);
            Type type = assembly.GetType(ClassName, true);
            if (!String.Equals(type.GUID.ToString("D"), ClassGuid, StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("COM GUID does not match DLL");
            object instance = Activator.CreateInstance(type);
            if (instance == null) throw new InvalidOperationException("Managed constructor returned null");
            Console.WriteLine("MANAGED_LOAD_OK " + name.FullName);
            return 0;
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("MANAGED_LOAD_FAILED HRESULT 0x" + ex.HResult.ToString("X8"));
            ErrorDetails(ex);
            return 13;
        }
    }

    private static int CheckCom()
    {
        object instance = null;
        IntPtr unknown = IntPtr.Zero;
        IntPtr connection = IntPtr.Zero;
        try
        {
            PrintEffectiveRegistration();
            ResolveEventHandler handler = delegate(object sender, ResolveEventArgs args) {
                OnAssemblyResolve(sender, args);
                return null;
            };
            AppDomain.CurrentDomain.AssemblyResolve += handler;
            Type t = Type.GetTypeFromProgID(ProgId, false);
            if (t == null)
                throw new COMException("ProgID not registered in this COM view", unchecked((int)0x80040154));
            instance = Activator.CreateInstance(t);
            unknown = Marshal.GetIUnknownForObject(instance);
            Guid iid = new Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744");
            int hr = Marshal.QueryInterface(unknown, ref iid, out connection);
            if (hr < 0) Marshal.ThrowExceptionForHR(hr);
            Console.WriteLine("COM_ACTIVATION_OK " + (IntPtr.Size * 8).ToString() +
                              "bit; IDTExtensibility2 available");
            return 0;
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("COM_ACTIVATION_FAILED " + (IntPtr.Size * 8).ToString() +
                                    "bit HRESULT 0x" + ex.HResult.ToString("X8"));
            ErrorDetails(ex);
            return 12;
        }
        finally
        {
            if (connection != IntPtr.Zero) Marshal.Release(connection);
            if (unknown != IntPtr.Zero) Marshal.Release(unknown);
            if (instance != null && Marshal.IsComObject(instance)) Marshal.ReleaseComObject(instance);
        }
    }

    [STAThread]
    public static int Main(string[] args)
    {
        if (args.Length == 2 && args[0] == "/identity") return CheckIdentity(args[1]);
        if (args.Length == 2 && args[0] == "/managed") return CheckManaged(args[1]);
        if (args.Length == 2 && args[0] == "/name") return CheckByName(args[1]);
        if (args.Length == 0 || (args.Length == 1 && args[0] == "/com")) return CheckCom();
        Console.Error.WriteLine("Usage: probe.exe /managed <dll> OR /name <dll> OR /com");
        return 2;
    }
}
