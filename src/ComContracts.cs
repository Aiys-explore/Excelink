using System;
using System.Runtime.InteropServices;

[assembly: System.Reflection.AssemblyProduct(Excelink.Word.ComIdentity.Title)]

namespace Excelink.Word
{
    internal static class ComIdentity
    {
#if EXCELINK_RELEASE
        internal const string Title = "Excelink";
        internal const string Prefix = "EXCELINK";
        internal const string ConnectClsid = "A74F61DC-F399-4E89-8A51-6A8C0BBCB78F";
        internal const string TaskPaneClsid = "05D3806F-79B7-4DBE-BD13-B63855F0C063";
        internal const string ProgId = "Excelink.Word.Connect";
        internal const string TaskPaneProgId = "Excelink.Word.TaskPane";
#else
        internal const string Title = "Excelink DEV";
        internal const string Prefix = "EXCELINKDEV";
        internal const string ConnectClsid = "7612729A-19E0-48CB-947B-338EC6563DE5";
        internal const string TaskPaneClsid = "FFBEDEB5-47E5-4185-B78A-94D196996127";
        internal const string ProgId = "ExcelinkDev.Word.Connect";
        internal const string TaskPaneProgId = "ExcelinkDev.Word.TaskPane";
#endif
    }

    [ComVisible(true)]
    [Guid("000C0396-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IRibbonExtensibilityContract
    {
        string GetCustomUI(string ribbonId);
    }
}
