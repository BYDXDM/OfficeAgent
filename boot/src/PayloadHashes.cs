// 解压类载荷的 SHA256 权威表（P1-2）。
// 背景：msu/exe 类载荷一直走 CheckPayload 校验，但 python / LibreOffice / wheel 三个
// 解压入口此前只判断"文件存在"就直接解压，被替换的载荷会静默落盘（SECURITY-AUDIT P1-2）。
// 哈希与 store\components.ini 一致；wheel 表随 payload 更新同步维护，未登记的 wheel 拒绝解压。
using System;

namespace OfficeAgent.Boot
{
    public static class PayloadHashes
    {
        public const string Py38Amd64 = "abbe314e9b41603dde0a823b76f5bbbe17b3de3e5ac4ef06b759da5466711271";
        public const string Py38Win32 = "760dc79bcb434ee80b1001a30bb6f798287881851bac6d8137867894d40ef1fc";
        // lo76 按精确文件名取包，避免目录里混入其他 zip 时按未定义顺序挑错
        public const string Lo76File = "LibreOffice_7.6.7_Win_x86-64.zip";

        public const string Lo76 = "055342891c968ee006cfbbf10ad4c36ab1208ddd24724a2485d9cec46604b83b";

        // [0] 文件名，[1] SHA256。按文件名查表，未命中即拒绝。
        static readonly string[,] Wheels = new string[,] {
            { "cffi-1.17.1-cp38-cp38-win_amd64.whl", "78122be759c3f8a014ce010908ae03364d00a1f81ab5c7f4a7a5120607ea56e1" },
            { "cffi-1.17.1-cp38-cp38-win32.whl", "7596d6620d3fa590f677e9ee430df2958d2d6d6de2feeae5b20e82c00b76fbf8" },
            { "charset_normalizer-3.3.2-cp38-cp38-win_amd64.whl", "eb8821e09e916165e160797a6c17edda0679379a4be5c716c260e836e122f54b" },
            { "charset_normalizer-3.3.2-cp38-cp38-win32.whl", "6ef1d82a3af9d3eecdba2321dc1b3c238245d890843e040e41e470ffa64c3e25" },
            { "cryptography-47.0.0-cp38-abi3-win_amd64.whl", "835d2d7f47cdc53b3224e90810fb1d36ca94ea29cc1801fb4c1bc43876735769" },
            { "cryptography-47.0.0-cp38-abi3-win32.whl", "ed67ea4e0cfb5faa5bc7ecb6e2b8838f3807a03758eec239d6c21c8769355310" },
            { "et_xmlfile-2.0.0-py3-none-any.whl", "7a91720bc756843502c3b7504c77b8fe44217c85c537d85037f0f536151b2caa" },
            { "lxml-4.9.3-cp38-cp38-win_amd64.whl", "92af161ecbdb2883c4593d5ed4815ea71b31fafd7fd05789b23100d081ecac96" },
            { "lxml-4.9.3-cp38-cp38-win32.whl", "57aba1bbdf450b726d58b2aea5fe47c7875f5afb2c4a23784ed78f19a0462574" },
            { "openpyxl-3.1.2-py2.py3-none-any.whl", "f91456ead12ab3c6c2e9491cf33ba6d08357d802192379bb482f1033ade496f5" },
            { "pdfminer.six-20221105-py3-none-any.whl", "1eaddd712d5b2732f8ac8486824533514f8ba12a0787b3d5fe1e686cd826532d" },
            { "pdfplumber-0.9.0-py3-none-any.whl", "b396f2919670eb863124f649a907dc846c8653bbb6ba8024fe274952de121077" },
            { "Pillow-9.5.0-cp38-cp38-win_amd64.whl", "e49eb4e95ff6fd7c0c402508894b1ef0e01b99a44320ba7d8ecbabefddcc5569" },
            { "Pillow-9.5.0-cp38-cp38-win32.whl", "6608ff3bf781eee0cd14d0901a2b9cc3d3834516532e3bd673a0a204dc8615fc" },
            { "pip-24.3.1-py3-none-any.whl", "3790624780082365f47549d032f3770eeb2b1e8bd1f7b2e02dace1afa361b4ed" },
            { "pycparser-2.23-py3-none-any.whl", "e5c6e8d3fbad53479cab09ac03729e0a9faf2bee3db8208a550daf5af81a5934" },
            { "pypdf-3.17.4-py3-none-any.whl", "6aa0f61b33779b64486de3f42835d3668badd48dac4a536aeb87da187a5eacd2" },
            { "python_docx-1.1.2-py3-none-any.whl", "08c20d6058916fb19853fcf080f7f42b6270d89eac9fa5f8c15f691c0017fabe" },
            { "python_pptx-0.6.23-py3-none-any.whl", "dd0527194627a2b7cc05f3ba23ecaa2d9a0d5ac9b6193a28ed1b7a716f4217d4" },
            { "typing_extensions-4.13.2-py3-none-any.whl", "a439e7c04b49fec3e5d3e2beaa21755cadbbdc391694e28ccdd36ca4a1408f8c" },
            { "wand-0.7.2-py3-none-any.whl", "7db97c5e51862fdd5e58866dbf34e2dcae295245511147367690a3e17f459984" },
            { "xlsxwriter-3.2.9-py3-none-any.whl", "9a5db42bc5dff014806c58a20b9eae7322a134abb6fce3c92c181bfb275ec5b3" }
        };

        public static string WheelHash(string fileName)
        {
            for (int i = 0; i < Wheels.GetLength(0); i++)
            {
                if (string.Equals(Wheels[i, 0], fileName, StringComparison.OrdinalIgnoreCase)) return Wheels[i, 1];
            }
            return null;
        }
    }
}
