using System;
using System.IO;
using System.Runtime.Serialization.Json;

namespace OfficeAI.Core
{
    static class Json
    {
        internal static byte[] Write<T>(T value)
        {
            using (var buffer = new MemoryStream())
            {
                new DataContractJsonSerializer(typeof(T)).WriteObject(buffer, value);
                return buffer.ToArray();
            }
        }

        // 예외 메시지에 응답 일부가 들어갈 수 있으므로 밖으로 내보내지 않는다.
        internal static bool TryRead<T>(byte[] data, out T value) where T : class
        {
            value = null;
            try
            {
                using (var input = new MemoryStream(data))
                    value = new DataContractJsonSerializer(typeof(T)).ReadObject(input) as T;
            }
            catch (Exception) { return false; }
            return value != null;
        }
    }
}
