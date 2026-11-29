// 下载落盘的安全判定（SECURITY-AUDIT P2-2）：危险扩展名识别 + SHA256 校验。
// 独立成类是为了能进无头自测 —— 留在 AgentTools 的私有 helper 里测不到。
using System;
using System.IO;
using System.Security.Cryptography;
using System.Text;

namespace OfficeAgent.Host
{
    public static class DownloadSafety
    {
        // 可执行/脚本类：落地后一律加 .download，避免用户双击卡片直接跑起来。
        static readonly string[] DangerousExts = new string[] {
            ".exe", ".msi", ".msp", ".msix", ".appx", ".bat", ".cmd", ".com", ".scr", ".pif",
            ".vbs", ".vbe", ".js", ".jse", ".wsf", ".wsh", ".hta", ".lnk", ".ps1", ".ps2",
            ".jar", ".reg", ".dll", ".cpl", ".scf"
        };

        public static bool IsDangerousExt(string path)
        {
            if (path == null) return false;
            string ext = Path.GetExtension(path);
            if (ext == null || ext.Length == 0) return false;
            ext = ext.ToLowerInvariant();
            for (int i = 0; i < DangerousExts.Length; i++) if (DangerousExts[i] == ext) return true;
            return false;
        }

        // 返回 null = 通过（want 为空表示不校验）；否则为拒绝原因。
        public static string VerifySha256(string path, string want)
        {
            if (want == null || want.Trim().Length == 0) return null;
            string w = want.Trim().ToLowerInvariant();
            string got = HashFileHex(path);
            if (got.Length == 0) return "SHA256 校验失败：无法读取 " + path;
            if (!string.Equals(got, w, StringComparison.Ordinal))
                return "SHA256 校验失败：期望 " + w + "，实际 " + got + "。文件已删除，未落盘";
            return null;
        }

        public static string HashFileHex(string path)
        {
            try
            {
                using (SHA256 sha = SHA256.Create())
                using (FileStream fs = File.OpenRead(path))
                {
                    byte[] h = sha.ComputeHash(fs);
                    StringBuilder sb = new StringBuilder(h.Length * 2);
                    for (int i = 0; i < h.Length; i++) sb.Append(h[i].ToString("x2"));
                    return sb.ToString();
                }
            }
            catch { return ""; }
        }
    }
}