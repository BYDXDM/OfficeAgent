// 删除到回收站（SECURITY-AUDIT P2-5）：原来 delete_file 用 File.Delete 物理删除，
// agent 误删用户文件后无从找回。这里改走 shell 的 FO_DELETE + FOF_ALLOWUNDO。
// 关键取舍：回收站不可用时**不**降级成物理删除，而是把错误交回调用方 —— 宁可删不掉，也不要悄悄删干净。
using System;
using System.Runtime.InteropServices;

namespace OfficeAgent.Host
{
    public static class RecycleBin
    {
        const uint FO_DELETE = 3;
        const ushort FOF_SILENT = 0x0004;
        const ushort FOF_NOCONFIRMATION = 0x0010;
        const ushort FOF_ALLOWUNDO = 0x0040;
        const ushort FOF_NOERRORUI = 0x0400;

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        struct SHFILEOPSTRUCT
        {
            public IntPtr hwnd;
            public uint wFunc;
            [MarshalAs(UnmanagedType.LPWStr)] public string pFrom;
            [MarshalAs(UnmanagedType.LPWStr)] public string pTo;
            public ushort fFlags;
            [MarshalAs(UnmanagedType.Bool)] public bool fAnyOperationsAborted;
            public IntPtr hNameMappings;
            [MarshalAs(UnmanagedType.LPWStr)] public string lpszProgressTitle;
        }

        [DllImport("shell32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        static extern int SHFileOperation(ref SHFILEOPSTRUCT lpFileOp);

        // 返回 null = 已移入回收站；否则为错误描述（调用方应据此报错，不要改成物理删除）。
        public static string MoveToRecycleBin(string path)
        {
            if (path == null || path.Length == 0) return "路径为空";
            // shell 的路径缓冲上限 259 字符，超了会直接失败，先给个明确说法。
            if (path.Length > 250) return "路径过长（超过 250 字符），无法移入回收站";
            try
            {
                SHFILEOPSTRUCT op = new SHFILEOPSTRUCT();
                op.hwnd = IntPtr.Zero;
                op.wFunc = FO_DELETE;
                op.pFrom = path + "\0\0";   // shell 要求双 null 结尾
                op.pTo = null;
                op.fFlags = (ushort)(FOF_ALLOWUNDO | FOF_NOCONFIRMATION | FOF_SILENT | FOF_NOERRORUI);
                int rc = SHFileOperation(ref op);
                if (rc != 0) return "回收站操作失败（错误码 0x" + rc.ToString("x8") + "）";
                if (op.fAnyOperationsAborted) return "回收站操作被中止";
                return null;
            }
            catch (Exception ex) { return "回收站操作异常: " + ex.Message; }
        }
    }
}