using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;
using WordAddIn1;

namespace EasyWriteClient.Desktop
{
    /// <summary>
    /// WebView2 把拖放交给页面时，File 没有磁盘路径。
    /// 在控件及其子窗口上注册 OLE 拖放，直接读取资源管理器给出的路径。
    /// </summary>
    internal sealed class DesktopFileDrop : IDropTarget
    {
        private const uint CfHdrop = 15;
        private const uint TymedHglobal = 1;
        private const uint DvaspectContent = 1;
        private const uint DropEffectCopy = 1;

        private readonly Action<string> _onFile;
        private readonly Action<bool, int, int> _onHover;
        private readonly List<IntPtr> _registered = new List<IntPtr>();
        private bool _fileDrag;

        public DesktopFileDrop(Action<string> onFile, Action<bool, int, int> onHover)
        {
            _onFile = onFile ?? (_ => { });
            _onHover = onHover ?? ((_, __, ___) => { });
        }

        public void Attach(IntPtr root)
        {
            if (root == IntPtr.Zero)
            {
                return;
            }

            Register(root);
            EnumChildWindows(root, (hwnd, _) =>
            {
                Register(hwnd);
                return true;
            }, IntPtr.Zero);
        }

        public void Detach()
        {
            foreach (IntPtr hwnd in _registered)
            {
                try
                {
                    RevokeDragDrop(hwnd);
                }
                catch
                {
                    /* 窗口已销毁 */
                }
            }

            _registered.Clear();
        }

        private void Register(IntPtr hwnd)
        {
            if (hwnd == IntPtr.Zero || _registered.Contains(hwnd))
            {
                return;
            }

            RevokeDragDrop(hwnd);
            int hr = RegisterDragDrop(hwnd, this);
            var className = new StringBuilder(128);
            GetClassName(hwnd, className, className.Capacity);
            EasyWriteDiagnostics.Log(
                DebugCategory.Host,
                "[DesktopFileDrop] RegisterDragDrop hwnd=" + hwnd.ToInt64().ToString("X")
                + " class=" + className
                + " hr=" + hr.ToString("X8"));
            if (hr == 0)
            {
                _registered.Add(hwnd);
            }
        }

        public int DragEnter(IntPtr pDataObj, uint grfKeyState, POINTL pt, ref uint pdwEffect)
        {
            _fileDrag = HasFileDrop(pDataObj);
            pdwEffect = _fileDrag ? DropEffectCopy : 0;
            if (_fileDrag)
            {
                _onHover(true, pt.x, pt.y);
            }

            return 0;
        }

        public int DragOver(uint grfKeyState, POINTL pt, ref uint pdwEffect)
        {
            pdwEffect = _fileDrag ? DropEffectCopy : 0;
            if (_fileDrag)
            {
                _onHover(true, pt.x, pt.y);
            }

            return 0;
        }

        public int DragLeave()
        {
            if (_fileDrag)
            {
                _onHover(false, 0, 0);
            }

            _fileDrag = false;
            return 0;
        }

        public int Drop(IntPtr pDataObj, uint grfKeyState, POINTL pt, ref uint pdwEffect)
        {
            pdwEffect = DropEffectCopy;
            if (_fileDrag)
            {
                _onHover(false, 0, 0);
            }

            _fileDrag = false;
            string[] paths = ReadFilePaths(pDataObj);
            EasyWriteDiagnostics.Log(
                DebugCategory.Host,
                "[DesktopFileDrop] Drop count=" + (paths == null ? 0 : paths.Length));
            if (paths == null)
            {
                return 0;
            }

            foreach (string path in paths)
            {
                if (!string.IsNullOrEmpty(path))
                {
                    EasyWriteDiagnostics.Log(DebugCategory.Host, "[DesktopFileDrop] path=" + path);
                    _onFile(path);
                }
            }

            return 0;
        }

        private static bool HasFileDrop(IntPtr pDataObj)
        {
            return ReadFilePaths(pDataObj) != null;
        }

        private static string[] ReadFilePaths(IntPtr pDataObj)
        {
            if (pDataObj == IntPtr.Zero)
            {
                return null;
            }

            var data = (IOleDataObject)Marshal.GetObjectForIUnknown(pDataObj);
            var format = new FORMATETC
            {
                cfFormat = (ushort)CfHdrop,
                dwAspect = DvaspectContent,
                lindex = -1,
                tymed = TymedHglobal
            };
            var medium = new STGMEDIUM();
            int hr = data.GetData(ref format, ref medium);
            if (hr != 0 || medium.unionmember == IntPtr.Zero)
            {
                return null;
            }

            try
            {
                uint count = DragQueryFile(medium.unionmember, 0xFFFFFFFF, null, 0);
                if (count == 0)
                {
                    return null;
                }

                var paths = new string[count];
                for (uint i = 0; i < count; i++)
                {
                    var sb = new StringBuilder(1024);
                    DragQueryFile(medium.unionmember, i, sb, sb.Capacity);
                    paths[i] = sb.ToString();
                }

                return paths;
            }
            finally
            {
                ReleaseStgMedium(ref medium);
            }
        }

        private delegate bool EnumChildProc(IntPtr hwnd, IntPtr lparam);

        [DllImport("user32.dll")]
        private static extern bool EnumChildWindows(IntPtr hwnd, EnumChildProc lpEnumFunc, IntPtr lparam);

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern int GetClassName(IntPtr hWnd, StringBuilder lpClassName, int nMaxCount);

        [DllImport("ole32.dll")]
        private static extern int RegisterDragDrop(IntPtr hwnd, IDropTarget target);

        [DllImport("ole32.dll")]
        private static extern int RevokeDragDrop(IntPtr hwnd);

        [DllImport("shell32.dll", CharSet = CharSet.Unicode)]
        private static extern uint DragQueryFile(IntPtr hDrop, uint iFile, StringBuilder lpszFile, int cch);

        [DllImport("ole32.dll")]
        private static extern void ReleaseStgMedium(ref STGMEDIUM medium);
    }

    [ComImport]
    [Guid("00000122-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    internal interface IDropTarget
    {
        [PreserveSig]
        int DragEnter(IntPtr pDataObj, uint grfKeyState, POINTL pt, ref uint pdwEffect);

        [PreserveSig]
        int DragOver(uint grfKeyState, POINTL pt, ref uint pdwEffect);

        [PreserveSig]
        int DragLeave();

        [PreserveSig]
        int Drop(IntPtr pDataObj, uint grfKeyState, POINTL pt, ref uint pdwEffect);
    }

    [StructLayout(LayoutKind.Sequential)]
    internal struct POINTL
    {
        public int x;
        public int y;
    }

    [ComImport]
    [Guid("0000010e-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    internal interface IOleDataObject
    {
        [PreserveSig]
        int GetData(ref FORMATETC pformatetcIn, ref STGMEDIUM pmedium);

        [PreserveSig]
        int GetDataHere(ref FORMATETC pformatetc, ref STGMEDIUM pmedium);

        [PreserveSig]
        int QueryGetData(ref FORMATETC pformatetc);

        [PreserveSig]
        int GetCanonicalFormatEtc(ref FORMATETC pformatetcIn, out FORMATETC pformatetcOut);

        [PreserveSig]
        int SetData(ref FORMATETC pformatetc, ref STGMEDIUM pmedium, bool fRelease);

        [PreserveSig]
        int EnumFormatEtc(uint dwDirection, out IntPtr ppenumFormatEtc);

        [PreserveSig]
        int DAdvise(ref FORMATETC pformatetc, uint advf, IntPtr pAdvSink, out uint pdwConnection);

        [PreserveSig]
        int DUnadvise(uint dwConnection);

        [PreserveSig]
        int EnumDAdvise(out IntPtr ppenumAdvise);
    }

    [StructLayout(LayoutKind.Sequential)]
    internal struct FORMATETC
    {
        public ushort cfFormat;
        public IntPtr ptd;
        public uint dwAspect;
        public int lindex;
        public uint tymed;
    }

    [StructLayout(LayoutKind.Sequential)]
    internal struct STGMEDIUM
    {
        public uint tymed;
        public IntPtr unionmember;
        public IntPtr pUnkForRelease;
    }
}
