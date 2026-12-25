using System;
using System.Runtime.InteropServices;

[assembly: System.Reflection.AssemblyVersion("1.1.0.0")]
[assembly: System.Reflection.AssemblyFileVersion("1.1.0.0")]
[assembly: System.Reflection.AssemblyInformationalVersion("1.1.0")]
[assembly: System.Reflection.AssemblyProduct("Excelink")]

namespace Excelink.Word
{
    internal static class ComIdentity
    {
        internal const string ConnectClsid = "A74F61DC-F399-4E89-8A51-6A8C0BBCB78F";
        internal const string TaskPaneClsid = "05D3806F-79B7-4DBE-BD13-B63855F0C063";
        internal const string ProgId = "Excelink.Word.Connect";
        internal const string TaskPaneProgId = "Excelink.Word.TaskPane";
    }

    [ComVisible(true)]
    [Guid("000C0396-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IRibbonExtensibilityContract
    {
        string GetCustomUI(string ribbonId);
    }
}
