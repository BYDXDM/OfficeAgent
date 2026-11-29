// AdminVerify —— 提权前对 OfficeAgentBootAdmin.exe 的自证校验。
//
// 为什么需要：安装目录是 per-user 可写（{localappdata}\OfficeAgent），同用户的任意进程
// 都能静默替换提权变体。用户看到的是熟悉的「OfficeAgent 要装组件」UAC 弹窗，批准即以
// 管理员身份运行替换后的代码——这正是 SECURITY-AUDIT P1-3 描述的本地提权面。
//
// 未签名阶段的过渡手段：随包记录 admin.exe 的 SHA256。boot\build.ps1 在编出该 exe 后把
// 哈希写进 build\gen\AdminHash.g.cs，boot 与 host 编译时都嵌入这个常量，启动前重算比对。
// 它挡住「只换 admin.exe、不动 boot.exe/host」这条最省事的路径；同时替换 boot.exe 仍能
// 绕过——根治只能靠 Authenticode 签名，证书到位后把这里换成签名者校验。
using System;
using System.IO;
using System.Security.Cryptography;
using System.Text;

namespace OfficeAgent.Core
{
    public static class AdminVerify
    {
        // 返回 null = 通过；非 null = 拒绝原因（直接展示给用户）。
        public static string Check(string exe)
        {
            string expect = AdminHash.Sha256;
            if (expect == null || expect.Length != 64)
            {
                // 只有开发机单编（没跑过 boot\build.ps1）才会走到这里；出包一律走 build-all.ps1。
                return null;
            }
            string actual;
            try { actual = HashFile(exe); }
            catch (Exception ex) { return "提权引导器无法读取，已拒绝提权: " + ex.Message; }
            if (string.Equals(actual, expect, StringComparison.OrdinalIgnoreCase)) return null;
            return "提权引导器 OfficeAgentBootAdmin.exe 与随包记录不一致（可能已被替换），已拒绝提权。" +
                   "请重新安装 OfficeAgent 后再试。";
        }

        static string HashFile(string path)
        {
            using (FileStream fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read))
            {
                using (SHA256 sha = new SHA256Managed())
                {
                    byte[] h = sha.ComputeHash(fs);
                    StringBuilder sb = new StringBuilder(64);
                    for (int i = 0; i < h.Length; i++) sb.Append(h[i].ToString("x2"));
                    return sb.ToString();
                }
            }
        }
    }
}
