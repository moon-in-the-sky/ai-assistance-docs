using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.Serialization;
using System.Text;

namespace OfficeAI.Core
{
    /// <summary>설정에서 검사를 통과한 모델 연결 정보. Settings만 만들 수 있어 승인되지 않은 주소는 담기지 않는다.</summary>
    public sealed class ModelProfile
    {
        internal ModelProfile(string name, Uri baseUrl, string model)
        {
            Name = name;
            Model = model;
            Endpoint = new Uri(baseUrl.AbsoluteUri.TrimEnd('/') + "/chat/completions");
        }

        public string Name { get; private set; }
        public string Model { get; private set; }
        public Uri Endpoint { get; private set; }

        /// <summary>키를 서버 주소별로 보관한다. 설정의 주소가 바뀌면 이전 키를 새 서버로 보내지 않는다.</summary>
        public string KeyName { get { return "OfficeAI:" + Endpoint.Authority; } }
    }

    public sealed class SettingsException : Exception
    {
        public SettingsException(string message) : base(message) { }
    }

    /// <summary>관리자가 배포하는 설정. 승인한 서버와 모델 프로필을 담고 키는 담지 않는다.</summary>
    public sealed class Settings
    {
        [DataContract]
        sealed class Data
        {
            [DataMember(Name = "approved_hosts")] public string[] ApprovedHosts = null;
            [DataMember(Name = "timeout_seconds")] public int? TimeoutSeconds = null;
            [DataMember(Name = "profiles")] public ProfileData[] Profiles = null;
        }

        [DataContract]
        sealed class ProfileData
        {
            [DataMember(Name = "name")] public string Name = null;
            [DataMember(Name = "base_url")] public string BaseUrl = null;
            [DataMember(Name = "model")] public string Model = null;
        }

        Settings(IReadOnlyList<ModelProfile> profiles, TimeSpan timeout)
        {
            Profiles = profiles;
            Timeout = timeout;
        }

        public IReadOnlyList<ModelProfile> Profiles { get; private set; }
        public TimeSpan Timeout { get; private set; }

        public static Settings Load(string path) { return Parse(File.ReadAllText(path, Encoding.UTF8)); }

        public static Settings Parse(string json)
        {
            Data data;
            if (!Json.TryRead(Encoding.UTF8.GetBytes(json), out data))
                throw new SettingsException("설정 파일의 JSON 형식이 잘못됐습니다.");
            if (data.ApprovedHosts == null || data.Profiles == null || data.Profiles.Length == 0)
                throw new SettingsException("approved_hosts와 profiles가 필요합니다.");
            int seconds = data.TimeoutSeconds ?? 60;
            if (seconds < 5 || seconds > 600)
                throw new SettingsException("timeout_seconds는 5~600이어야 합니다.");

            var approved = new HashSet<string>(data.ApprovedHosts.Where(h => h != null), StringComparer.OrdinalIgnoreCase);
            var names = new HashSet<string>(StringComparer.Ordinal);
            var profiles = new List<ModelProfile>();
            foreach (var p in data.Profiles)
            {
                if (p == null || string.IsNullOrWhiteSpace(p.Name) || string.IsNullOrWhiteSpace(p.Model) || !names.Add(p.Name))
                    throw new SettingsException("프로필마다 서로 다른 name과 model이 필요합니다.");
                Uri url;
                if (!Uri.TryCreate(p.BaseUrl, UriKind.Absolute, out url) || url.Scheme != "https" ||
                    url.UserInfo != "" || url.Query != "" || url.Fragment != "")
                    throw new SettingsException("프로필 '" + p.Name + "'의 base_url은 계정·쿼리가 없는 HTTPS 주소여야 합니다.");
                if (!approved.Contains(url.Authority))
                    throw new SettingsException("프로필 '" + p.Name + "'의 서버가 approved_hosts에 없습니다.");
                profiles.Add(new ModelProfile(p.Name, url, p.Model));
            }
            return new Settings(profiles.AsReadOnly(), TimeSpan.FromSeconds(seconds));
        }
    }
}
