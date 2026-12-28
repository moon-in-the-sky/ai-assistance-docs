using System;
using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Text;

namespace OfficeAI.Core
{
    public interface IKeyStore
    {
        /// <summary>저장된 키가 없으면 null을 돌려준다.</summary>
        string Read(string name);
    }

    /// <summary>키 등록 화면에서 쓰는 저장소</summary>
    public interface IKeyVault : IKeyStore
    {
        void Write(string name, string key);
        void Delete(string name);
    }

    /// <summary>개인 키를 현재 Windows 사용자의 자격 증명 관리자에 보관한다.</summary>
    public sealed class WindowsKeyStore : IKeyVault
    {
        const int Generic = 1, LocalMachine = 2, NotFound = 1168, MaxBytes = 2560;

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        struct Credential
        {
            public int Flags;
            public int Type;
            public string TargetName;
            public string Comment;
            public System.Runtime.InteropServices.ComTypes.FILETIME LastWritten;
            public int BlobSize;
            public IntPtr Blob;
            public int Persist;
            public int AttributeCount;
            public IntPtr Attributes;
            public string TargetAlias;
            public string UserName;
        }

        [DllImport("advapi32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        static extern bool CredReadW(string target, int type, int flags, out IntPtr credential);
        [DllImport("advapi32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        static extern bool CredWriteW(ref Credential credential, int flags);
        [DllImport("advapi32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        static extern bool CredDeleteW(string target, int type, int flags);
        [DllImport("advapi32.dll")]
        static extern void CredFree(IntPtr credential);

        public string Read(string name)
        {
            IntPtr handle;
            if (!CredReadW(name, Generic, 0, out handle))
            {
                int error = Marshal.GetLastWin32Error();
                if (error == NotFound) return null;
                throw new Win32Exception(error);
            }
            try
            {
                var found = (Credential)Marshal.PtrToStructure(handle, typeof(Credential));
                return found.BlobSize == 0 ? null : Marshal.PtrToStringUni(found.Blob, found.BlobSize / 2);
            }
            finally { CredFree(handle); }
        }

        public void Write(string name, string key)
        {
            if (string.IsNullOrWhiteSpace(key)) throw new ArgumentException("키가 비어 있습니다.");
            var bytes = Encoding.Unicode.GetBytes(key.Trim());
            if (bytes.Length > MaxBytes) throw new ArgumentException("키가 너무 깁니다.");
            var blob = Marshal.AllocHGlobal(bytes.Length);
            try
            {
                Marshal.Copy(bytes, 0, blob, bytes.Length);
                var item = new Credential
                {
                    Type = Generic, TargetName = name, Persist = LocalMachine,
                    Blob = blob, BlobSize = bytes.Length, UserName = Environment.UserName
                };
                if (!CredWriteW(ref item, 0)) throw new Win32Exception(Marshal.GetLastWin32Error());
            }
            finally
            {
                Array.Clear(bytes, 0, bytes.Length);
                Marshal.Copy(bytes, 0, blob, bytes.Length);
                Marshal.FreeHGlobal(blob);
            }
        }

        public void Delete(string name)
        {
            if (CredDeleteW(name, Generic, 0)) return;
            int error = Marshal.GetLastWin32Error();
            if (error != NotFound) throw new Win32Exception(error);
        }
    }
}
