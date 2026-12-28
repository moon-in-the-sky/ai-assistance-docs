using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using OfficeAI.Core;

namespace OfficeAI.UI
{
    /// <summary>개인 API 키를 등록하고 지운다. 저장된 키는 화면에 다시 보여 주지 않는다.</summary>
    public partial class KeyDialog : Window
    {
        const int MaxLength = 1280;
        readonly IReadOnlyList<ModelProfile> profiles;
        readonly IKeyVault vault;

        public KeyDialog(IReadOnlyList<ModelProfile> profiles, IKeyVault vault)
        {
            this.profiles = profiles.GroupBy(p => p.KeyName).Select(g => g.First()).ToList();
            this.vault = vault;
            InitializeComponent();
            Servers.ItemsSource = this.profiles.Select(p => p.Endpoint.Authority).ToList();
            Servers.SelectedIndex = 0;
        }

        string KeyName { get { return profiles[Servers.SelectedIndex].KeyName; } }

        void OnServerChanged(object sender, SelectionChangedEventArgs e)
        {
            // 입력하던 키가 다른 서버의 키로 저장되지 않게 한다.
            KeyBox.Clear();
            ErrorText.Visibility = Visibility.Collapsed;
            bool saved = false;
            Try(() => saved = vault.Read(KeyName) != null);
            StateText.Text = saved ? "저장된 키가 있습니다. 새로 저장하면 바뀝니다." : "저장된 키가 없습니다.";
            DeleteButton.Visibility = saved ? Visibility.Visible : Visibility.Collapsed;
        }

        void OnSave(object sender, RoutedEventArgs e)
        {
            var key = KeyBox.Password.Trim();
            if (key == "") Fail("API 키를 입력하세요.");
            else if (key.Length > MaxLength || key.Any(c => c <= ' ' || c > '~')) Fail("키에 쓸 수 없는 문자가 있거나 너무 깁니다. 다시 복사해 붙여 넣으세요.");
            else if (Try(() => vault.Write(KeyName, key))) Close();
        }

        void OnDelete(object sender, RoutedEventArgs e)
        {
            if (Try(() => vault.Delete(KeyName))) Close();
        }

        void OnCancel(object sender, RoutedEventArgs e) { Close(); }

        bool Try(Action action)
        {
            try { action(); return true; }
            catch (Exception)
            {
                Fail("Windows 자격 증명 관리자를 사용할 수 없습니다. 관리자에게 문의하세요.");
                return false;
            }
        }

        void Fail(string message)
        {
            ErrorText.Text = message;
            ErrorText.Visibility = Visibility.Visible;
            KeyBox.Focus();
        }
    }
}
