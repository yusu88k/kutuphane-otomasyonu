using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Shapes;
using System.Windows.Media.Animation;
using System.Data.SQLite;
using System.Data.Common;
using KÜTÜPHANE_WPF.Data;
using ExcelDataReader;
using System.Data;

namespace KÜTÜPHANE_WPF
{
    public static class DbExtensions
    {
        public static void AddWithValue(this DbCommand cmd, string name, object value)
        {
            var param = cmd.CreateParameter();
            param.ParameterName = name;
            param.Value = value ?? DBNull.Value;
            cmd.Parameters.Add(param);
        }

        public static DbCommand CreateCommand(this DbConnection conn, string query)
        {
            var cmd = conn.CreateCommand();
            cmd.CommandText = query;
            return cmd;
        }
    }

    public class SistemLog
    {
        public DateTime Tarih { get; set; }
        public string Kullanici { get; set; }
        public string Islem { get; set; }
        public string LogRenk { get; set; }
        public string IconKind { get; set; }
    }

    public class Uye
    {
        public int Id { get; set; }
        public string Barkod { get; set; }
        public string OkulNo { get; set; }
        public string AdSoyad { get; set; }
        public string Sinif { get; set; }
        public string Telefon { get; set; }
        public string Eposta { get; set; }
        public DateTime KayitTarihi { get; set; }
    }

    public partial class MainWindow : Window
    {
        // Ayar dosyasının yolu (exe yanına kaydeder)
        private static readonly string ConfigDosyasi =
            System.IO.Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "db_config.txt");

        private bool isSifreGirildi = false;
        private bool isIlkGirisYapildi = false;
        private bool isDbConnected = false;
        private Button bekleyenMenuButonu = null;
        private bool isGecikenlerFiltresiAktif = false;
        private string adminSifre = "admin";
        public static string dbTuru = "MySQL"; // "MySQL" veya "SQLite"

        public MainWindow()
        {
            InitializeComponent();
            KarTaneleriOlustur2();
            this.KeyDown += Window_KeyDown;

            // API bağlantı sorunlarını önle (bir kere ayarla)
            System.Net.ServicePointManager.SecurityProtocol |= System.Net.SecurityProtocolType.Tls12 | System.Net.SecurityProtocolType.Tls11;
            System.Net.ServicePointManager.DefaultConnectionLimit = 100;
            System.Net.ServicePointManager.Expect100Continue = false;
        }

        private void Window_KeyDown(object sender, System.Windows.Input.KeyEventArgs e)
        {
            if (e.Key == System.Windows.Input.Key.Enter)
            {
                if (modalGiris != null && modalGiris.Visibility == Visibility.Visible)
                {
                    GirisYap_Click(null, null);
                    e.Handled = true;
                }
                else if (modalKategori != null && modalKategori.Visibility == Visibility.Visible)
                {
                    KategoriKaydet_Click(null, null);
                    e.Handled = true;
                }
                else if (modalKitap != null && modalKitap.Visibility == Visibility.Visible)
                {
                    KitapKaydet_Click(null, null);
                    e.Handled = true;
                }
                else if (modalUye != null && modalUye.Visibility == Visibility.Visible)
                {
                    UyeKaydet_Click(null, null);
                    e.Handled = true;
                }
                else if (modalOduncVer != null && modalOduncVer.Visibility == Visibility.Visible)
                {
                    OduncKaydet_Click(null, null);
                    e.Handled = true;
                }
                else if (modalTeslimAl != null && modalTeslimAl.Visibility == Visibility.Visible)
                {
                    TeslimAlKaydet_Click(null, null);
                    e.Handled = true;
                }
                else if (modalOduncDuzenle != null && modalOduncDuzenle.Visibility == Visibility.Visible)
                {
                    OduncDuzenleKaydet_Click(null, null);
                    e.Handled = true;
                }
                else if (txtBarkod != null && txtBarkod.IsFocused)
                {
                    BarkodOkuyucu_Click(null, null);
                    e.Handled = true;
                }
            }
        }

        // Kar efekti kodla
        private void KarTaneleriOlustur2()
        {
            Random rnd = new Random();
            for (int i = 0; i < 150; i++)
            {
                Ellipse kar = new Ellipse();
                kar.Width = rnd.Next(2, 6);
                kar.Height = kar.Width;
                kar.Fill = Brushes.White;
                kar.Opacity = rnd.NextDouble() * 0.7 + 0.3;

                Canvas.SetLeft(kar, rnd.Next(0, 1400));
                Canvas.SetTop(kar, -20);

                DoubleAnimation dusme = new DoubleAnimation(-20, 800, new Duration(TimeSpan.FromSeconds(rnd.Next(3, 8))));
                dusme.RepeatBehavior = RepeatBehavior.Forever;
                dusme.BeginTime = TimeSpan.FromSeconds(rnd.NextDouble() * 5);

                kar.BeginAnimation(Canvas.TopProperty, dusme);
                canvasKar.Children.Add(kar);
            }
        }

        // Açılışta imleci kutuya koy ve kaydedilmiş ayarları yükle
        private void Window_Loaded(object sender, RoutedEventArgs e)
        {
            if (txtBarkod != null) txtBarkod.Focus();

            bool isFirstRun = !File.Exists(ConfigDosyasi);
            AyarlariYukle();
            AdminModunuAyarla(false);

            if (isFirstRun)
            {
                MessageBoxResult result = MessageBox.Show("Veritabanı türünü seçin:\n\nEvet: MySQL (XAMPP vb. gerektirir)\nHayır: Dahili Veritabanı (Kurulum Gerektirmez, Tavsiye Edilen)", "Veritabanı Seçimi", MessageBoxButton.YesNo, MessageBoxImage.Question);
                if (result == MessageBoxResult.No)
                {
                    dbTuru = "SQLite";
                    if (cmbDbTuru != null)
                    {
                        foreach (ComboBoxItem item in cmbDbTuru.Items)
                        {
                            if (item.Content.ToString().StartsWith("SQLite"))
                            {
                                cmbDbTuru.SelectedItem = item;
                                break;
                            }
                        }
                    }
                    txtVeritabaniAdi.Text = "Kutuphane";
                    AyarlariKaydet_Click(null, null);
                }
            }

            OtomatikBaglantiTesti();

            if (chkYedekleme.IsChecked == true)
            {
                MessageBox.Show("Hatırlatma: Lütfen veritabanı yedeğinizi almayı unutmayın!", "Yedekleme Hatırlatıcısı", MessageBoxButton.OK, MessageBoxImage.Information);
            }

            this.Closing += MainWindow_Closing;
        }

        private void OtomatikBaglantiTesti()
        {
            try
            {
                using (MySqlConnection conn = new MySqlConnection(BaglantiStringiOlustur()))
                {
                    conn.Open();
                    isDbConnected = true;
                    BaglantiDurumGuncelle(true, "Bağlantı Başarılı");
                    VeritabaniniHazirla(conn);
                    SistemLoguEkle("Sistem", "Uygulama başlatıldı ve veritabanına bağlanıldı.");
                    AdminOturumKontrol(conn);

                    // Bağlantı başarılıysa ana sayfadaki verileri yükle
                    Dispatcher.Invoke(() => DashboardVerileriYukle());
                }
            }
            catch (Exception)
            {
                isDbConnected = false;
                BaglantiDurumGuncelle(false, "Bağlantı Hatası");
                MessageBox.Show("Veritabanı bağlantısı kurulamadı! Lütfen ayarları yapılandırın.", "Bağlantı Hatası", MessageBoxButton.OK, MessageBoxImage.Warning);

                // Ayarlar sayfasına zorla yönlendir
                viewAyarlar.Visibility = Visibility.Visible;
                viewKitapYonetimi.Visibility = Visibility.Collapsed;
                if (viewDashboard != null) viewDashboard.Visibility = Visibility.Collapsed;
                if (viewRaporlar != null) viewRaporlar.Visibility = Visibility.Collapsed;
                if (panelOduncTop != null) panelOduncTop.Visibility = Visibility.Collapsed;
                if (cardOduncBottom != null) cardOduncBottom.Visibility = Visibility.Collapsed;

                MenuButonlariniSifirla();
                btnMenuAyarlar.Background = (SolidColorBrush)new BrushConverter().ConvertFrom("#E0F7FA");
                btnMenuAyarlar.Foreground = (SolidColorBrush)new BrushConverter().ConvertFrom("#00ACC1");
                txtSayfaBaslik.Text = "Ayarlar";
            }
        }

        private void AdminOturumKontrol(MySqlConnection conn)
        {
            try
            {
                string query = "SELECT SonGirisTarihi FROM AdminOturum WHERE Id = 1";
                using (MySqlCommand cmd = new MySqlCommand(query, conn))
                {
                    object result = cmd.ExecuteScalar();
                    if (result != null && result != DBNull.Value)
                    {
                        DateTime sonGiris = Convert.ToDateTime(result);
                        if ((DateTime.Now - sonGiris).TotalHours < 12)
                        {
                            isSifreGirildi = true;
                        }
                    }
                }
            }
            catch { }

            Dispatcher.Invoke(() => AdminModunuAyarla(isSifreGirildi));
        }

        private void AdminModunuAyarla(bool isAdmin)
        {
            isSifreGirildi = isAdmin;

            // Menü butonlarının görünürlüğü
            if (btnMenuKitap != null) btnMenuKitap.Visibility = (isAdmin || (chkPersonelKitapErisim.IsChecked == true)) ? Visibility.Visible : Visibility.Collapsed;
            if (btnMenuUye != null) btnMenuUye.Visibility = (isAdmin || (chkPersonelUyeErisim.IsChecked == true)) ? Visibility.Visible : Visibility.Collapsed;
            if (btnMenuRapor != null) btnMenuRapor.Visibility = (isAdmin || (chkPersonelRaporErisim.IsChecked == true)) ? Visibility.Visible : Visibility.Collapsed;
            if (btnMenuAyarlar != null) btnMenuAyarlar.Visibility = isAdmin ? Visibility.Visible : Visibility.Collapsed;

            // Diğer admin butonları
            if (btnTumUyeleriSil != null) btnTumUyeleriSil.Visibility = isAdmin ? Visibility.Visible : Visibility.Collapsed;
            if (btnTumLoglariSil != null) btnTumLoglariSil.Visibility = isAdmin ? Visibility.Visible : Visibility.Collapsed;
            if (btnTopluSil != null) btnTopluSil.Visibility = isAdmin ? Visibility.Visible : Visibility.Collapsed;

            if (txtAdminGirisMetni != null) txtAdminGirisMetni.Text = isAdmin ? "Yönetici Çıkışı" : "Yönetici Girişi";
            if (txtKullaniciRolu != null) txtKullaniciRolu.Text = isAdmin ? "Yönetici" : "Personel";

            if (isAdmin && !isIlkGirisYapildi)
            {
                isIlkGirisYapildi = true;
                VerileriYukle();
            }

            // Eğer admin değilse ve yetkisi olmayan bir sayfadaysa ana sayfaya at
            if (!isAdmin && txtSayfaBaslik != null)
            {
                if (txtSayfaBaslik.Text == "Kitap Yönetimi" && chkPersonelKitapErisim.IsChecked != true) Menu_Click(btnMenuOdunc, null);
                else if (txtSayfaBaslik.Text == "Üye Yönetimi" && chkPersonelUyeErisim.IsChecked != true) Menu_Click(btnMenuOdunc, null);
                else if (txtSayfaBaslik.Text == "Kayıt Defteri" && chkPersonelRaporErisim.IsChecked != true) Menu_Click(btnMenuOdunc, null);
                else if (txtSayfaBaslik.Text == "Ayarlar") Menu_Click(btnMenuOdunc, null);
            }
        }

        private void AdminGiris_Click(object sender, RoutedEventArgs e)
        {
            if (isSifreGirildi)
            {
                OturumKapat_Click(null, null);
            }
            else
            {
                gridModalOverlay.Visibility = Visibility.Visible;
                modalGiris.Visibility = Visibility.Visible;
                pwdGiris.Password = "";
                pwdGiris.Focus();
            }
        }

        private void AdminGirisKaydet()
        {
            try
            {
                using (MySqlConnection conn = new MySqlConnection(BaglantiStringiOlustur()))
                {
                    conn.Open();
                    string query = "INSERT INTO AdminOturum (Id, SonGirisTarihi) VALUES (1, @tarih) ON DUPLICATE KEY UPDATE SonGirisTarihi = @tarih";
                    using (MySqlCommand cmd = new MySqlCommand(query, conn))
                    {
                        cmd.Parameters.AddWithValue("@tarih", DateTime.Now);
                        cmd.ExecuteNonQuery();
                    }
                    SistemLoguEkle("Admin", "Yönetici girişi yapıldı.");
                }
            }
            catch { }
        }

        private void SistemLoguEkle(string kullanici, string islem)
        {
            try
            {
                using (MySqlConnection conn = new MySqlConnection(BaglantiStringiOlustur()))
                {
                    conn.Open();
                    string query = "INSERT INTO SistemLoglari (Tarih, Kullanici, Islem) VALUES (@tarih, @kullanici, @islem)";
                    using (MySqlCommand cmd = new MySqlCommand(query, conn))
                    {
                        cmd.Parameters.AddWithValue("@tarih", DateTime.Now);
                        cmd.Parameters.AddWithValue("@kullanici", kullanici);
                        cmd.Parameters.AddWithValue("@islem", islem);
                        cmd.ExecuteNonQuery();
                    }
                }
            }
            catch { }
        }

        private void MainWindow_Closing(object sender, System.ComponentModel.CancelEventArgs e)
        {
            if (chkYedekleme.IsChecked == true)
            {
                try
                {
                    string backupFolder = System.IO.Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Yedekler");
                    if (!System.IO.Directory.Exists(backupFolder))
                    {
                        System.IO.Directory.CreateDirectory(backupFolder);
                    }

                    string backupFile = System.IO.Path.Combine(backupFolder, $"kutuphane_yedek_{DateTime.Now:yyyyMMdd_HHmmss}.sql");

                    if (dbTuru == "SQLite")
                    {
                        string dbPath = System.IO.Path.Combine(AppDomain.CurrentDomain.BaseDirectory, txtVeritabaniAdi.Text.Trim() + ".db");
                        if (File.Exists(dbPath))
                        {
                            string sqliteBackup = backupFile.Replace(".sql", ".db");
                            File.Copy(dbPath, sqliteBackup, true);
                            MessageBox.Show($"Otomatik yedekleme tamamlandı.\nDosya: {sqliteBackup}", "Yedekleme Başarılı", MessageBoxButton.OK, MessageBoxImage.Information);
                        }
                        return;
                    }

                    string mysqlDumpPath = @"C:\xampp\mysql\bin\mysqldump.exe";
                    if (System.IO.File.Exists(mysqlDumpPath))
                    {
                        string args = $"-u {txtKullaniciAdi.Text} ";
                        if (!string.IsNullOrEmpty(pwdSifre.Password))
                        {
                            args += $"-p{pwdSifre.Password} ";
                        }
                        args += $"-h {txtHost.Text} -P {txtPort.Text} {txtVeritabaniAdi.Text} -r \"{backupFile}\"";

                        System.Diagnostics.ProcessStartInfo psi = new System.Diagnostics.ProcessStartInfo
                        {
                            FileName = mysqlDumpPath,
                            Arguments = args,
                            UseShellExecute = false,
                            CreateNoWindow = true
                        };

                        using (System.Diagnostics.Process process = System.Diagnostics.Process.Start(psi))
                        {
                            process.WaitForExit();
                            if (process.ExitCode == 0)
                            {
                                MessageBox.Show($"Otomatik yedekleme tamamlandı.\nDosya: {backupFile}", "Yedekleme Başarılı", MessageBoxButton.OK, MessageBoxImage.Information);
                            }
                            else
                            {
                                MessageBox.Show("Yedekleme işlemi başarısız oldu.", "Yedekleme Hatası", MessageBoxButton.OK, MessageBoxImage.Warning);
                            }
                        }
                    }
                    else
                    {
                        MessageBox.Show($"Otomatik yedekleme için mysqldump bulunamadı.\nLütfen veritabanınızı manuel olarak yedekleyin.", "Yedekleme Hatırlatıcısı", MessageBoxButton.OK, MessageBoxImage.Information);
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Otomatik yedekleme alınırken hata oluştu: " + ex.Message, "Yedekleme Hatası", MessageBoxButton.OK, MessageBoxImage.Warning);
                }
            }
        }

        private void GirisYap_Click(object sender, RoutedEventArgs e)
        {
            if (pwdGiris.Password == adminSifre)
            {
                modalGiris.Visibility = Visibility.Collapsed;
                gridModalOverlay.Visibility = Visibility.Collapsed;
                AdminModunuAyarla(true);
                AdminGirisKaydet();

                if (bekleyenMenuButonu != null)
                {
                    Menu_Click(bekleyenMenuButonu, null);
                    bekleyenMenuButonu = null;
                }
            }
            else
            {
                SistemLoguEkle("Bilinmeyen", "Hatalı yönetici girişi denemesi yapıldı.");
                MessageBox.Show("Hatalı şifre!", "Hata", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void GirisIptal_Click(object sender, RoutedEventArgs e)
        {
            modalGiris.Visibility = Visibility.Collapsed;
            gridModalOverlay.Visibility = Visibility.Collapsed;
            bekleyenMenuButonu = null;
        }

        private void AdminSifreDegistir_Click(object sender, RoutedEventArgs e)
        {
            if (pwdEskiAdminSifre.Password != adminSifre)
            {
                MessageBox.Show("Mevcut şifre yanlış!", "Hata", MessageBoxButton.OK, MessageBoxImage.Error);
                return;
            }

            if (string.IsNullOrWhiteSpace(pwdYeniAdminSifre.Password))
            {
                MessageBox.Show("Yeni şifre boş olamaz!", "Uyarı", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            if (pwdYeniAdminSifre.Password != pwdYeniAdminSifreTekrar.Password)
            {
                MessageBox.Show("Yeni şifreler uyuşmuyor!", "Hata", MessageBoxButton.OK, MessageBoxImage.Error);
                return;
            }

            adminSifre = pwdYeniAdminSifre.Password;
            AyarlariKaydet_Click(null, null); // Save to config

            pwdEskiAdminSifre.Password = "";
            pwdYeniAdminSifre.Password = "";
            pwdYeniAdminSifreTekrar.Password = "";

            MessageBox.Show("Yönetici şifresi başarıyla değiştirildi.", "Başarılı", MessageBoxButton.OK, MessageBoxImage.Information);
            SistemLoguEkle("Admin", "Yönetici şifresi değiştirildi.");
        }

        // Kaydedilmiş bağlantı ayarlarını dosyadan oku
        private void AyarlariYukle()
        {
            try
            {
                if (!File.Exists(ConfigDosyasi)) return;
                string[] satirlar = File.ReadAllLines(ConfigDosyasi, System.Text.Encoding.UTF8);
                if (satirlar.Length >= 5)
                {
                    txtHost.Text          = satirlar[0];
                    txtPort.Text          = satirlar[1];
                    txtVeritabaniAdi.Text = satirlar[2];
                    txtKullaniciAdi.Text  = satirlar[3];
                    pwdSifre.Password     = satirlar[4];
                }
                if (satirlar.Length >= 8)
                {
                    chkSifreSor.IsChecked = bool.Parse(satirlar[5]);
                    chkOnayIste.IsChecked = bool.Parse(satirlar[6]);
                    chkYedekleme.IsChecked = bool.Parse(satirlar[7]);
                }
                if (satirlar.Length >= 9)
                {
                    adminSifre = satirlar[8];
                }
                if (satirlar.Length >= 10)
                {
                    dbTuru = satirlar[9];
                    if (cmbDbTuru != null)
                    {
                        foreach (ComboBoxItem item in cmbDbTuru.Items)
                        {
                            if (item.Content.ToString().StartsWith(dbTuru))
                            {
                                cmbDbTuru.SelectedItem = item;
                                break;
                            }
                        }
                    }
                }
                if (satirlar.Length >= 13)
                {
                    chkPersonelKitapErisim.IsChecked = bool.Parse(satirlar[10]);
                    chkPersonelUyeErisim.IsChecked = bool.Parse(satirlar[11]);
                    chkPersonelRaporErisim.IsChecked = bool.Parse(satirlar[12]);
                }
                if (satirlar.Length >= 15)
                {
                    txtOkulAdi.Text = satirlar[13];
                    txtLogoUrl.Text = satirlar[14];

                    if (!string.IsNullOrWhiteSpace(txtOkulAdi.Text))
                    {
                        txtSolMenuOkulAdi.Text = txtOkulAdi.Text;
                    }
                    if (!string.IsNullOrWhiteSpace(txtLogoUrl.Text))
                    {
                        try
                        {
                            var bitmap = new System.Windows.Media.Imaging.BitmapImage();
                            bitmap.BeginInit();
                            bitmap.CacheOption = System.Windows.Media.Imaging.BitmapCacheOption.OnLoad;
                            bitmap.UriSource = new Uri(txtLogoUrl.Text, File.Exists(txtLogoUrl.Text) ? UriKind.Absolute : UriKind.RelativeOrAbsolute);
                            bitmap.EndInit();
                            imgSolMenuLogo.Source = bitmap;
                            imgArkaPlanLogo.Source = bitmap;
                        }
                        catch { }
                    }
                }
                if (satirlar.Length >= 16)
                {
                    string seciliTema = satirlar[15];
                    if (cmbTema != null)
                    {
                        foreach (ComboBoxItem item in cmbTema.Items)
                        {
                            if (item.Content.ToString() == seciliTema)
                            {
                                cmbTema.SelectedItem = item;
                                break;
                            }
                        }
                    }
                    TemaUygula(seciliTema);
                }
                else 
                {
                    TemaUygula("Kış (Mavi)"); // varsayılan
                }

                if (satirlar.Length >= 19)
                {
                    txtExcelOkulNoSutun.Text = satirlar[16];
                    txtExcelAdSoyadSutun.Text = satirlar[17];
                    txtExcelSinifSutun.Text = satirlar[18];
                }
                else
                {
                    txtExcelOkulNoSutun.Text = "2";
                    txtExcelAdSoyadSutun.Text = "3";
                    txtExcelSinifSutun.Text = "7";
                }

                if (satirlar.Length >= 24)
                {
                    txtExcelKitapBarkodSutun.Text = satirlar[19];
                    txtExcelKitapAdiSutun.Text = satirlar[20];
                    txtExcelKitapYazarSutun.Text = satirlar[21];
                    txtExcelKitapKategoriSutun.Text = satirlar[22];
                    txtExcelKitapStokSutun.Text = satirlar[23];
                }
                else
                {
                    txtExcelKitapBarkodSutun.Text = "1";
                    txtExcelKitapAdiSutun.Text = "2";
                    txtExcelKitapYazarSutun.Text = "3";
                    txtExcelKitapKategoriSutun.Text = "4";
                    txtExcelKitapStokSutun.Text = "5";
                }

                if (satirlar.Length >= 26)
                {
                    txtExcelSoyadSutun.Text = satirlar[24];
                    txtExcelBaslangicSatiri.Text = satirlar[25];
                }
                else
                {
                    txtExcelSoyadSutun.Text = "4";
                    txtExcelBaslangicSatiri.Text = "12";
                }
            }
            catch { }
        }

        private void LogoDosyasindan_Click(object sender, RoutedEventArgs e)
        {
            var dialog = new Microsoft.Win32.OpenFileDialog();
            dialog.Title = "Logo Resmi Seç";
            dialog.Filter = "Resim Dosyaları|*.png;*.jpg;*.jpeg;*.bmp;*.gif|Tüm Dosyalar|*.*";
            if (dialog.ShowDialog() == true)
            {
                try
                {
                    string kaynakDosya = dialog.FileName;
                    string hedefKlasor = System.IO.Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Logolar");
                    if (!Directory.Exists(hedefKlasor))
                        Directory.CreateDirectory(hedefKlasor);

                    string dosyaAdi = "okul_logo" + System.IO.Path.GetExtension(kaynakDosya);
                    string hedefDosya = System.IO.Path.Combine(hedefKlasor, dosyaAdi);

                    File.Copy(kaynakDosya, hedefDosya, true);

                    txtLogoUrl.Text = hedefDosya;

                    var bitmap = new System.Windows.Media.Imaging.BitmapImage();
                    bitmap.BeginInit();
                    bitmap.CacheOption = System.Windows.Media.Imaging.BitmapCacheOption.OnLoad;
                    bitmap.UriSource = new Uri(hedefDosya);
                    bitmap.EndInit();
                    imgSolMenuLogo.Source = bitmap;
                    imgArkaPlanLogo.Source = bitmap;
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Logo yüklenirken hata oluştu: " + ex.Message, "Hata", MessageBoxButton.OK, MessageBoxImage.Error);
                }
            }
        }

        private void cmbDbTuru_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (cmbDbTuru.SelectedItem is ComboBoxItem item)
            {
                string secim = item.Content.ToString();
                if (secim.StartsWith("SQLite"))
                {
                    dbTuru = "SQLite";
                    if (panelMySqlAyarlari != null) panelMySqlAyarlari.Visibility = Visibility.Collapsed;
                    if (borderXamppBilgi != null) borderXamppBilgi.Visibility = Visibility.Collapsed;
                }
                else
                {
                    dbTuru = "MySQL";
                    if (panelMySqlAyarlari != null) panelMySqlAyarlari.Visibility = Visibility.Visible;
                    if (borderXamppBilgi != null) borderXamppBilgi.Visibility = Visibility.Visible;
                }
            }
        }

        private void TemaUygula(string temaAdi)
        {
            if (gsArkaPlan1 == null || gsArkaPlan2 == null || gsArkaPlan3 == null) return;

            if (temaAdi == "Bahar (Yeşil)")
            {
                gsArkaPlan1.Color = (Color)ColorConverter.ConvertFromString("#C8E6C9");
                gsArkaPlan2.Color = (Color)ColorConverter.ConvertFromString("#66BB6A");
                gsArkaPlan3.Color = (Color)ColorConverter.ConvertFromString("#2E7D32");
                if (gridKisDekorlari != null) gridKisDekorlari.Visibility = Visibility.Collapsed;
            }
            else if (temaAdi == "Sade (Gri)")
            {
                gsArkaPlan1.Color = (Color)ColorConverter.ConvertFromString("#F5F5F5");
                gsArkaPlan2.Color = (Color)ColorConverter.ConvertFromString("#BDBDBD");
                gsArkaPlan3.Color = (Color)ColorConverter.ConvertFromString("#616161");
                if (gridKisDekorlari != null) gridKisDekorlari.Visibility = Visibility.Collapsed;
            }
            else // Kış (Mavi) Varsayılan
            {
                gsArkaPlan1.Color = (Color)ColorConverter.ConvertFromString("#B2EBF2");
                gsArkaPlan2.Color = (Color)ColorConverter.ConvertFromString("#26C6DA");
                gsArkaPlan3.Color = (Color)ColorConverter.ConvertFromString("#006064");
                if (gridKisDekorlari != null) gridKisDekorlari.Visibility = Visibility.Visible;
            }
        }

        private void KitapExcelSablon_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                Microsoft.Win32.SaveFileDialog saveFileDialog = new Microsoft.Win32.SaveFileDialog();
                saveFileDialog.Filter = "CSV Dosyası (*.csv)|*.csv";
                saveFileDialog.FileName = "KitapEklemeSablonu.csv";
                if (saveFileDialog.ShowDialog() == true)
                {
                    string headers = "Barkod;KitapAdi;Yazar;Kategori;Stok\n978000000000;Örnek Kitap Adı;Yazar Adı;Roman;5";
                    File.WriteAllText(saveFileDialog.FileName, headers, System.Text.Encoding.UTF8);
                    MessageBox.Show("Örnek şablon başarıyla kaydedildi!\nBu CSV dosyasını Excel ile açıp daktilo edebilirsiniz (Sütun sırasını bozmayın).", "Şablon İndirildi", MessageBoxButton.OK, MessageBoxImage.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Şablon kaydedilirken hata oluştu: " + ex.Message, "Hata", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void KitaplariExceleAktar_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                List<Kitap> kitaplar = new List<Kitap>();
                using (MySqlConnection conn = new MySqlConnection(BaglantiStringiOlustur()))
                {
                    conn.Open();
                    using (MySqlCommand cmd = new MySqlCommand("SELECT * FROM Kitaplar ORDER BY KitapAdi", conn))
                    using (MySqlDataReader reader = cmd.ExecuteReader())
                    {
                        while (reader.Read())
                        {
                            kitaplar.Add(new Kitap
                            {
                                Id = Convert.ToInt32(reader["Id"]),
                                Barkod = reader["Barkod"].ToString(),
                                KitapAdi = reader["KitapAdi"].ToString(),
                                Yazar = reader["Yazar"].ToString(),
                                Kategori = reader["Kategori"].ToString(),
                                Stok = Convert.ToInt32(reader["Stok"])
                            });
                        }
                    }
                }

                if (kitaplar.Count == 0)
                {
                    MessageBox.Show("Dışa aktarılacak kitap bulunamadı.", "Bilgi", MessageBoxButton.OK, MessageBoxImage.Information);
                    return;
                }

                Microsoft.Win32.SaveFileDialog saveFileDialog = new Microsoft.Win32.SaveFileDialog();
                saveFileDialog.Filter = "CSV Dosyası (*.csv)|*.csv";
                saveFileDialog.FileName = "Kitaplar_" + DateTime.Now.ToString("yyyyMMdd") + ".csv";
                saveFileDialog.Title = "Kitapları Dışa Aktar";

                if (saveFileDialog.ShowDialog() == true)
                {
                    var sb = new System.Text.StringBuilder();
                    sb.AppendLine("Barkod;KitapAdi;Yazar;Kategori;Stok");
                    foreach (var k in kitaplar)
                    {
                        // Değerlerdeki noktalı virgülleri temizle
                        string barkod = (k.Barkod ?? "").Replace(";", ",");
                        string ad = (k.KitapAdi ?? "").Replace(";", ",");
                        string yazar = (k.Yazar ?? "").Replace(";", ",");
                        string kategori = (k.Kategori ?? "").Replace(";", ",");
                        sb.AppendLine($"=\"{barkod}\";{ad};{yazar};{kategori};{k.Stok}");
                    }
                    File.WriteAllText(saveFileDialog.FileName, sb.ToString(), System.Text.Encoding.UTF8);
                    SistemLoguEkle(isSifreGirildi ? "Admin" : "Personel", $"{kitaplar.Count} kitap Excel'e aktarıldı.");
                    MessageBox.Show($"{kitaplar.Count} kitap başarıyla dışa aktarıldı!\nDosya: {saveFileDialog.FileName}", "Başarılı", MessageBoxButton.OK, MessageBoxImage.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Kitaplar dışa aktarılırken hata oluştu: " + ex.Message, "Hata", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void VeritabaniIndir_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                Microsoft.Win32.SaveFileDialog saveFileDialog = new Microsoft.Win32.SaveFileDialog();
                saveFileDialog.Filter = "SQLite Veritabanı (*.db)|*.db";
                saveFileDialog.FileName = "kutuphane_yedek_" + DateTime.Now.ToString("yyyyMMdd_HHmmss") + ".db";
                saveFileDialog.Title = "Veritabanını İndir";

                if (saveFileDialog.ShowDialog() != true) return;

                string hedefDosya = saveFileDialog.FileName;

                // Eğer hedef dosya zaten varsa sil
                if (File.Exists(hedefDosya)) File.Delete(hedefDosya);

                int kitapSayisi = 0;
                int uyeSayisi = 0;
                int oduncSayisi = 0;
                int logSayisi = 0;

                using (var sqliteConn = new System.Data.SQLite.SQLiteConnection($"Data Source={hedefDosya};Version=3;"))
                {
                    sqliteConn.Open();

                    // Tabloları oluştur
                    string createTables = @"
                        CREATE TABLE IF NOT EXISTS Kitaplar (
                            Id INTEGER PRIMARY KEY AUTOINCREMENT,
                            Barkod TEXT,
                            KitapAdi TEXT,
                            Yazar TEXT,
                            Kategori TEXT,
                            Stok INTEGER
                        );
                        CREATE TABLE IF NOT EXISTS Uyeler (
                            Id INTEGER PRIMARY KEY AUTOINCREMENT,
                            Barkod TEXT,
                            OkulNo TEXT,
                            AdSoyad TEXT,
                            Sinif TEXT,
                            Telefon TEXT,
                            Eposta TEXT,
                            KayitTarihi TEXT
                        );
                        CREATE TABLE IF NOT EXISTS OduncIslemleri (
                            Id INTEGER PRIMARY KEY AUTOINCREMENT,
                            KitapId INTEGER,
                            UyeAdi TEXT,
                            Sinif TEXT,
                            VerilisTarihi TEXT,
                            TeslimTarihi TEXT,
                            Durum TEXT
                        );
                        CREATE TABLE IF NOT EXISTS SistemLoglari (
                            Id INTEGER PRIMARY KEY AUTOINCREMENT,
                            Tarih TEXT,
                            Kullanici TEXT,
                            Islem TEXT
                        );";
                    using (var cmd = new System.Data.SQLite.SQLiteCommand(createTables, sqliteConn))
                    {
                        cmd.ExecuteNonQuery();
                    }

                    // Kaynak veritabanından verileri oku ve SQLite'a yaz
                    using (MySqlConnection kaynakConn = new MySqlConnection(BaglantiStringiOlustur()))
                    {
                        kaynakConn.Open();

                        // Kitaplar
                        try
                        {
                            using (MySqlCommand readCmd = new MySqlCommand("SELECT Barkod, KitapAdi, Yazar, Kategori, Stok FROM Kitaplar", kaynakConn))
                            using (MySqlDataReader reader = readCmd.ExecuteReader())
                            {
                                while (reader.Read())
                                {
                                    using (var insertCmd = new System.Data.SQLite.SQLiteCommand("INSERT INTO Kitaplar (Barkod, KitapAdi, Yazar, Kategori, Stok) VALUES (@Barkod, @KitapAdi, @Yazar, @Kategori, @Stok)", sqliteConn))
                                    {
                                        insertCmd.Parameters.AddWithValue("@Barkod", reader["Barkod"]?.ToString() ?? "");
                                        insertCmd.Parameters.AddWithValue("@KitapAdi", reader["KitapAdi"]?.ToString() ?? "");
                                        insertCmd.Parameters.AddWithValue("@Yazar", reader["Yazar"]?.ToString() ?? "");
                                        insertCmd.Parameters.AddWithValue("@Kategori", reader["Kategori"]?.ToString() ?? "");
                                        insertCmd.Parameters.AddWithValue("@Stok", reader["Stok"] != DBNull.Value ? Convert.ToInt32(reader["Stok"]) : 0);
                                        insertCmd.ExecuteNonQuery();
                                        kitapSayisi++;
                                    }
                                }
                            }
                        }
                        catch { }

                        // Uyeler
                        try
                        {
                            using (MySqlCommand readCmd = new MySqlCommand("SELECT Barkod, OkulNo, AdSoyad, Sinif, Telefon, Eposta, KayitTarihi FROM Uyeler", kaynakConn))
                            using (MySqlDataReader reader = readCmd.ExecuteReader())
                            {
                                while (reader.Read())
                                {
                                    using (var insertCmd = new System.Data.SQLite.SQLiteCommand("INSERT INTO Uyeler (Barkod, OkulNo, AdSoyad, Sinif, Telefon, Eposta, KayitTarihi) VALUES (@Barkod, @OkulNo, @AdSoyad, @Sinif, @Telefon, @Eposta, @KayitTarihi)", sqliteConn))
                                    {
                                        insertCmd.Parameters.AddWithValue("@Barkod", reader["Barkod"] != DBNull.Value ? reader["Barkod"].ToString() : "");
                                        insertCmd.Parameters.AddWithValue("@OkulNo", reader["OkulNo"]?.ToString() ?? "");
                                        insertCmd.Parameters.AddWithValue("@AdSoyad", reader["AdSoyad"]?.ToString() ?? "");
                                        insertCmd.Parameters.AddWithValue("@Sinif", reader["Sinif"]?.ToString() ?? "");
                                        insertCmd.Parameters.AddWithValue("@Telefon", reader["Telefon"]?.ToString() ?? "");
                                        insertCmd.Parameters.AddWithValue("@Eposta", reader["Eposta"]?.ToString() ?? "");
                                        insertCmd.Parameters.AddWithValue("@KayitTarihi", reader["KayitTarihi"] != DBNull.Value ? Convert.ToDateTime(reader["KayitTarihi"]).ToString("yyyy-MM-dd HH:mm:ss") : "");
                                        insertCmd.ExecuteNonQuery();
                                        uyeSayisi++;
                                    }
                                }
                            }
                        }
                        catch { }

                        // OduncIslemleri
                        try
                        {
                            using (MySqlCommand readCmd = new MySqlCommand("SELECT KitapId, UyeAdi, Sinif, VerilisTarihi, TeslimTarihi, Durum FROM OduncIslemleri", kaynakConn))
                            using (MySqlDataReader reader = readCmd.ExecuteReader())
                            {
                                while (reader.Read())
                                {
                                    using (var insertCmd = new System.Data.SQLite.SQLiteCommand("INSERT INTO OduncIslemleri (KitapId, UyeAdi, Sinif, VerilisTarihi, TeslimTarihi, Durum) VALUES (@KitapId, @UyeAdi, @Sinif, @VerilisTarihi, @TeslimTarihi, @Durum)", sqliteConn))
                                    {
                                        insertCmd.Parameters.AddWithValue("@KitapId", reader["KitapId"] != DBNull.Value ? Convert.ToInt32(reader["KitapId"]) : 0);
                                        insertCmd.Parameters.AddWithValue("@UyeAdi", reader["UyeAdi"]?.ToString() ?? "");
                                        insertCmd.Parameters.AddWithValue("@Sinif", reader["Sinif"]?.ToString() ?? "");
                                        insertCmd.Parameters.AddWithValue("@VerilisTarihi", reader["VerilisTarihi"] != DBNull.Value ? Convert.ToDateTime(reader["VerilisTarihi"]).ToString("yyyy-MM-dd HH:mm:ss") : "");
                                        insertCmd.Parameters.AddWithValue("@TeslimTarihi", reader["TeslimTarihi"] != DBNull.Value ? Convert.ToDateTime(reader["TeslimTarihi"]).ToString("yyyy-MM-dd HH:mm:ss") : "");
                                        insertCmd.Parameters.AddWithValue("@Durum", reader["Durum"]?.ToString() ?? "");
                                        insertCmd.ExecuteNonQuery();
                                        oduncSayisi++;
                                    }
                                }
                            }
                        }
                        catch { }

                        // SistemLoglari
                        try
                        {
                            using (MySqlCommand readCmd = new MySqlCommand("SELECT Tarih, Kullanici, Islem FROM SistemLoglari", kaynakConn))
                            using (MySqlDataReader reader = readCmd.ExecuteReader())
                            {
                                while (reader.Read())
                                {
                                    using (var insertCmd = new System.Data.SQLite.SQLiteCommand("INSERT INTO SistemLoglari (Tarih, Kullanici, Islem) VALUES (@Tarih, @Kullanici, @Islem)", sqliteConn))
                                    {
                                        insertCmd.Parameters.AddWithValue("@Tarih", reader["Tarih"] != DBNull.Value ? Convert.ToDateTime(reader["Tarih"]).ToString("yyyy-MM-dd HH:mm:ss") : "");
                                        insertCmd.Parameters.AddWithValue("@Kullanici", reader["Kullanici"]?.ToString() ?? "");
                                        insertCmd.Parameters.AddWithValue("@Islem", reader["Islem"]?.ToString() ?? "");
                                        insertCmd.ExecuteNonQuery();
                                        logSayisi++;
                                    }
                                }
                            }
                        }
                        catch { }
                    }
                }

                SistemLoguEkle(isSifreGirildi ? "Admin" : "Personel", "Veritabanı dosyası olarak indirildi.");
                MessageBox.Show(
                    $"Veritabanı başarıyla indirildi!\n\n" +
                    $"📚 Kitaplar: {kitapSayisi}\n" +
                    $"👥 Üyeler: {uyeSayisi}\n" +
                    $"📤 Ödünç İşlemleri: {oduncSayisi}\n" +
                    $"📋 Sistem Logları: {logSayisi}\n\n" +
                    $"Dosya: {hedefDosya}",
                    "Başarılı", MessageBoxButton.OK, MessageBoxImage.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Veritabanı indirilirken hata oluştu: " + ex.Message, "Hata", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        // Dashboard istatistiklerini veritabanından yükler
        private void DashboardVerileriYukle()
        {
            try
            {
                using (MySqlConnection conn = new MySqlConnection(BaglantiStringiOlustur()))
                {
                    conn.Open();

                    // Toplam Kitap
                    using (MySqlCommand cmd = new MySqlCommand("SELECT COUNT(*) FROM Kitaplar", conn))
                    {
                        object result = cmd.ExecuteScalar();
                        txtDashToplamKitap.Text = Convert.ToInt32(result).ToString();
                    }

                    // Toplam Stok
                    using (MySqlCommand cmd = new MySqlCommand("SELECT COALESCE(SUM(Stok),0) FROM Kitaplar", conn))
                    {
                        object result = cmd.ExecuteScalar();
                        txtDashToplamStok.Text = "Stok: " + Convert.ToInt32(result).ToString();
                    }

                    // Toplam Üye
                    using (MySqlCommand cmd = new MySqlCommand("SELECT COUNT(*) FROM Uyeler", conn))
                    {
                        object result = cmd.ExecuteScalar();
                        txtDashToplamUye.Text = Convert.ToInt32(result).ToString();
                    }

                    // Aktif Ödünç
                    using (MySqlCommand cmd = new MySqlCommand("SELECT COUNT(*) FROM OduncIslemleri WHERE Durum='Ödünçte' OR Durum='Gecikmiş'", conn))
                    {
                        object result = cmd.ExecuteScalar();
                        txtDashAktifOdunc.Text = Convert.ToInt32(result).ToString();
                    }

                    // Geciken
                    using (MySqlCommand cmd = new MySqlCommand("SELECT COUNT(*) FROM OduncIslemleri WHERE (Durum='Ödünçte' OR Durum='Gecikmiş') AND TeslimTarihi < @simdi", conn))
                    {
                        cmd.Parameters.AddWithValue("@simdi", DateTime.Now);
                        object result = cmd.ExecuteScalar();
                        txtDashGeciken.Text = Convert.ToInt32(result).ToString();
                    }

                    // En Çok Okunan 5 Kitap
                    var enCokKitaplar = new List<DashKitapIstatistik>();
                    string kitapQuery = "SELECT k.KitapAdi, COUNT(o.Id) AS OduncSayisi FROM OduncIslemleri o INNER JOIN Kitaplar k ON o.KitapId = k.Id GROUP BY k.KitapAdi ORDER BY OduncSayisi DESC LIMIT 5";
                    using (MySqlCommand cmd = new MySqlCommand(kitapQuery, conn))
                    using (MySqlDataReader r = cmd.ExecuteReader())
                    {
                        while (r.Read())
                        {
                            enCokKitaplar.Add(new DashKitapIstatistik
                            {
                                KitapAdi = r["KitapAdi"].ToString(),
                                OduncSayisi = Convert.ToInt32(r["OduncSayisi"])
                            });
                        }
                    }
                    dgDashEnCokKitap.ItemsSource = enCokKitaplar;
                    var elKitapBos = FindName("txtDashKitapBos") as TextBlock;
                    if (enCokKitaplar.Count == 0)
                    {
                        dgDashEnCokKitap.Visibility = Visibility.Collapsed;
                        if (elKitapBos != null) elKitapBos.Visibility = Visibility.Visible;
                    }
                    else
                    {
                        dgDashEnCokKitap.Visibility = Visibility.Visible;
                        if (elKitapBos != null) elKitapBos.Visibility = Visibility.Collapsed;
                    }

                    // En Aktif 5 Üye
                    var enAktifUyeler = new List<DashUyeIstatistik>();
                    string uyeQuery = "SELECT o.UyeAdi, o.Sinif, COUNT(o.Id) AS OduncSayisi FROM OduncIslemleri o GROUP BY o.UyeAdi, o.Sinif ORDER BY OduncSayisi DESC LIMIT 5";
                    using (MySqlCommand cmd = new MySqlCommand(uyeQuery, conn))
                    using (MySqlDataReader r = cmd.ExecuteReader())
                    {
                        while (r.Read())
                        {
                            enAktifUyeler.Add(new DashUyeIstatistik
                            {
                                UyeAdi = r["UyeAdi"].ToString(),
                                Sinif = r["Sinif"].ToString(),
                                OduncSayisi = Convert.ToInt32(r["OduncSayisi"])
                            });
                        }
                    }
                    dgDashEnAktifUye.ItemsSource = enAktifUyeler;
                    var elUyeBos = FindName("txtDashUyeBos") as TextBlock;
                    if (enAktifUyeler.Count == 0)
                    {
                        dgDashEnAktifUye.Visibility = Visibility.Collapsed;
                        if (elUyeBos != null) elUyeBos.Visibility = Visibility.Visible;
                    }
                    else
                    {
                        dgDashEnAktifUye.Visibility = Visibility.Visible;
                        if (elUyeBos != null) elUyeBos.Visibility = Visibility.Collapsed;
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("Dashboard yükleme hatası: " + ex.Message);
            }
        }

        // Ödünç işlemlerini CSV olarak dışa aktar
        private void OduncIslemleriniExceleAktar_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                var islemler = new List<KitapIslem>();
                using (MySqlConnection conn = new MySqlConnection(BaglantiStringiOlustur()))
                {
                    conn.Open();
                    string query = "SELECT o.Id, o.VerilisTarihi, o.TeslimTarihi, k.Barkod, k.KitapAdi, o.UyeAdi, o.Sinif, o.Durum FROM OduncIslemleri o INNER JOIN Kitaplar k ON o.KitapId = k.Id ORDER BY o.VerilisTarihi DESC";
                    using (MySqlCommand cmd = new MySqlCommand(query, conn))
                    using (MySqlDataReader reader = cmd.ExecuteReader())
                    {
                        while (reader.Read())
                        {
                            islemler.Add(new KitapIslem
                            {
                                Id = Convert.ToInt32(reader["Id"]),
                                IslemTarihi = Convert.ToDateTime(reader["VerilisTarihi"]).ToString("dd.MM.yyyy"),
                                TeslimTarihi = Convert.ToDateTime(reader["TeslimTarihi"]).ToString("dd.MM.yyyy"),
                                Barkod = reader["Barkod"].ToString(),
                                KitapAdi = reader["KitapAdi"].ToString(),
                                UyeAdi = reader["UyeAdi"].ToString(),
                                Sinif = reader["Sinif"].ToString(),
                                Durum = reader["Durum"].ToString()
                            });
                        }
                    }
                }

                if (islemler.Count == 0)
                {
                    MessageBox.Show("Dışa aktarılacak ödünç kaydı bulunamadı.", "Bilgi", MessageBoxButton.OK, MessageBoxImage.Information);
                    return;
                }

                var dlg = new Microsoft.Win32.SaveFileDialog
                {
                    Filter = "CSV Dosyası (*.csv)|*.csv",
                    FileName = "OduncIslemleri_" + DateTime.Now.ToString("yyyyMMdd") + ".csv",
                    Title = "Ödünç İşlemlerini Dışa Aktar"
                };

                if (dlg.ShowDialog() == true)
                {
                    var sb = new System.Text.StringBuilder();
                    sb.AppendLine("İşlemTarihi;TeslimTarihi;Barkod;KitapAdı;ÜyeAdı;Sınıf;Durum");
                    foreach (var i in islemler)
                    {
                        sb.AppendLine($"=\"{i.IslemTarihi}\";=\"{i.TeslimTarihi}\";=\"{(i.Barkod ?? "").Replace(";", ",")}\";{(i.KitapAdi ?? "").Replace(";", ",")};{(i.UyeAdi ?? "").Replace(";", ",")};{(i.Sinif ?? "").Replace(";", ",")};{i.Durum}");
                    }
                    File.WriteAllText(dlg.FileName, sb.ToString(), System.Text.Encoding.UTF8);
                    SistemLoguEkle(isSifreGirildi ? "Admin" : "Personel", $"{islemler.Count} ödünç kaydı Excel'e aktarıldı.");
                    MessageBox.Show($"{islemler.Count} ödünç kaydı başarıyla dışa aktarıldı!\nDosya: {dlg.FileName}", "Başarılı", MessageBoxButton.OK, MessageBoxImage.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ödünç işlemleri dışa aktarılırken hata oluştu: " + ex.Message, "Hata", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        // Geciken kitapların raporunu CSV olarak indir
        private void GecikenlerRaporuAktar_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                var gecikenler = new List<KitapIslem>();
                using (MySqlConnection conn = new MySqlConnection(BaglantiStringiOlustur()))
                {
                    conn.Open();
                    string query = "SELECT o.Id, o.VerilisTarihi, o.TeslimTarihi, k.Barkod, k.KitapAdi, o.UyeAdi, o.Sinif, o.Durum FROM OduncIslemleri o INNER JOIN Kitaplar k ON o.KitapId = k.Id WHERE (o.Durum='Ödünçte' OR o.Durum='Gecikmiş') AND o.TeslimTarihi < @simdi ORDER BY o.TeslimTarihi ASC";
                    using (MySqlCommand cmd = new MySqlCommand(query, conn))
                    {
                        cmd.Parameters.AddWithValue("@simdi", DateTime.Now);
                        using (MySqlDataReader reader = cmd.ExecuteReader())
                        {
                            while (reader.Read())
                            {
                                gecikenler.Add(new KitapIslem
                                {
                                    Id = Convert.ToInt32(reader["Id"]),
                                    IslemTarihi = Convert.ToDateTime(reader["VerilisTarihi"]).ToString("dd.MM.yyyy"),
                                    TeslimTarihi = Convert.ToDateTime(reader["TeslimTarihi"]).ToString("dd.MM.yyyy"),
                                    Barkod = reader["Barkod"].ToString(),
                                    KitapAdi = reader["KitapAdi"].ToString(),
                                    UyeAdi = reader["UyeAdi"].ToString(),
                                    Sinif = reader["Sinif"].ToString(),
                                    Durum = reader["Durum"].ToString()
                                });
                            }
                        }
                    }
                }

                if (gecikenler.Count == 0)
                {
                    MessageBox.Show("Geciken kitap kaydı bulunamadı.", "Bilgi", MessageBoxButton.OK, MessageBoxImage.Information);
                    return;
                }

                var dlg = new Microsoft.Win32.SaveFileDialog
                {
                    Filter = "CSV Dosyası (*.csv)|*.csv",
                    FileName = "GecikenKitaplar_" + DateTime.Now.ToString("yyyyMMdd") + ".csv",
                    Title = "Geciken Kitaplar Raporu"
                };

                if (dlg.ShowDialog() == true)
                {
                    var sb = new System.Text.StringBuilder();
                    sb.AppendLine("İşlemTarihi;TeslimTarihi;GecikmeGünü;Barkod;KitapAdı;ÜyeAdı;Sınıf");
                    foreach (var g in gecikenler)
                    {
                        DateTime teslim;
                        DateTime.TryParseExact(g.TeslimTarihi, "dd.MM.yyyy", null, System.Globalization.DateTimeStyles.None, out teslim);
                        int gecikmeGun = (DateTime.Now - teslim).Days;
                        sb.AppendLine($"=\"{g.IslemTarihi}\";=\"{g.TeslimTarihi}\";{gecikmeGun};=\"{(g.Barkod ?? "").Replace(";", ",")}\";{(g.KitapAdi ?? "").Replace(";", ",")};{(g.UyeAdi ?? "").Replace(";", ",")};{(g.Sinif ?? "").Replace(";", ",")}");
                    }
                    File.WriteAllText(dlg.FileName, sb.ToString(), System.Text.Encoding.UTF8);
                    SistemLoguEkle(isSifreGirildi ? "Admin" : "Personel", $"{gecikenler.Count} geciken kitap raporu aktarıldı.");
                    MessageBox.Show($"{gecikenler.Count} geciken kitap raporu başarıyla oluşturuldu!\nDosya: {dlg.FileName}", "Başarılı", MessageBoxButton.OK, MessageBoxImage.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Geciken raporu oluşturulurken hata oluştu: " + ex.Message, "Hata", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        // Üyeleri CSV olarak dışa aktar
        private void UyeleriExceleAktar_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                var uyeler = new List<Uye>();
                using (MySqlConnection conn = new MySqlConnection(BaglantiStringiOlustur()))
                {
                    conn.Open();
                    using (MySqlCommand cmd = new MySqlCommand("SELECT * FROM Uyeler ORDER BY AdSoyad", conn))
                    using (MySqlDataReader reader = cmd.ExecuteReader())
                    {
                        while (reader.Read())
                        {
                            uyeler.Add(new Uye
                            {
                                Id = Convert.ToInt32(reader["Id"]),
                                Barkod = reader["Barkod"]?.ToString() ?? "",
                                OkulNo = reader["OkulNo"].ToString(),
                                AdSoyad = reader["AdSoyad"].ToString(),
                                Sinif = reader["Sinif"].ToString(),
                                Telefon = reader["Telefon"]?.ToString() ?? "",
                                Eposta = reader["Eposta"]?.ToString() ?? "",
                                KayitTarihi = Convert.ToDateTime(reader["KayitTarihi"])
                            });
                        }
                    }
                }

                if (uyeler.Count == 0)
                {
                    MessageBox.Show("Dışa aktarılacak üye bulunamadı.", "Bilgi", MessageBoxButton.OK, MessageBoxImage.Information);
                    return;
                }

                var dlg = new Microsoft.Win32.SaveFileDialog
                {
                    Filter = "CSV Dosyası (*.csv)|*.csv",
                    FileName = "Uyeler_" + DateTime.Now.ToString("yyyyMMdd") + ".csv",
                    Title = "Üyeleri Dışa Aktar"
                };

                if (dlg.ShowDialog() == true)
                {
                    var sb = new System.Text.StringBuilder();
                    sb.AppendLine("Barkod;OkulNo;AdSoyad;Sinif;Telefon;Eposta;KayitTarihi");
                    foreach (var u in uyeler)
                    {
                        sb.AppendLine($"{(u.Barkod ?? "").Replace(";", ",")};{(u.OkulNo ?? "").Replace(";", ",")};{(u.AdSoyad ?? "").Replace(";", ",")};{(u.Sinif ?? "").Replace(";", ",")};{(u.Telefon ?? "").Replace(";", ",")};{(u.Eposta ?? "").Replace(";", ",")};=\"{u.KayitTarihi:dd.MM.yyyy}\"");
                    }
                    File.WriteAllText(dlg.FileName, sb.ToString(), System.Text.Encoding.UTF8);
                    SistemLoguEkle(isSifreGirildi ? "Admin" : "Personel", $"{uyeler.Count} üye Excel'e aktarıldı.");
                    MessageBox.Show($"{uyeler.Count} üye başarıyla dışa aktarıldı!\nDosya: {dlg.FileName}", "Başarılı", MessageBoxButton.OK, MessageBoxImage.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Üyeler dışa aktarılırken hata oluştu: " + ex.Message, "Hata", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        // Üye ödünç geçmişini göster
        private void UyeOduncGecmisi_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                Button btn = sender as Button;
                var dataItem = btn.DataContext as Uye;
                if (dataItem == null) return;

                string uyeAdi = dataItem.AdSoyad;
                var gecmis = new List<string>();

                using (MySqlConnection conn = new MySqlConnection(BaglantiStringiOlustur()))
                {
                    conn.Open();
                    string query = "SELECT o.VerilisTarihi, o.TeslimTarihi, k.KitapAdi, o.Durum FROM OduncIslemleri o INNER JOIN Kitaplar k ON o.KitapId = k.Id WHERE o.UyeAdi = @UyeAdi ORDER BY o.VerilisTarihi DESC";
                    using (MySqlCommand cmd = new MySqlCommand(query, conn))
                    {
                        cmd.Parameters.AddWithValue("@UyeAdi", uyeAdi);
                        using (MySqlDataReader reader = cmd.ExecuteReader())
                        {
                            while (reader.Read())
                            {
                                string kitapAdi = reader["KitapAdi"].ToString();
                                string verilis = Convert.ToDateTime(reader["VerilisTarihi"]).ToString("dd.MM.yyyy");
                                string teslim = Convert.ToDateTime(reader["TeslimTarihi"]).ToString("dd.MM.yyyy");
                                string durum = reader["Durum"].ToString();
                                gecmis.Add($"• {kitapAdi}\n   Veriliş: {verilis} | Teslim: {teslim} | Durum: {durum}");
                            }
                        }
                    }
                }

                if (gecmis.Count == 0)
                {
                    MessageBox.Show($"{uyeAdi} adlı üyenin ödünç geçmişi bulunmuyor.", "Ödünç Geçmişi", MessageBoxButton.OK, MessageBoxImage.Information);
                }
                else
                {
                    string mesaj = $"{uyeAdi} - Ödünç Geçmişi ({gecmis.Count} kayıt):\n\n" + string.Join("\n\n", gecmis);
                    MessageBox.Show(mesaj, "Ödünç Geçmişi", MessageBoxButton.OK, MessageBoxImage.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ödünç geçmişi yüklenirken hata oluştu: " + ex.Message, "Hata", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void KitapExcelAktar_Click(object sender, RoutedEventArgs e)
        {
            Microsoft.Win32.OpenFileDialog openFileDialog = new Microsoft.Win32.OpenFileDialog();
            openFileDialog.Filter = "Excel Dosyaları (*.xls;*.xlsx;*.csv)|*.xls;*.xlsx;*.csv|Tüm Dosyalar (*.*)|*.*";
            openFileDialog.Title = "Kitap Excel/CSV Dosyasını Seçin";

            if (openFileDialog.ShowDialog() != true) return;

            string dosyaYolu = openFileDialog.FileName;
            int eklenenSayisi = 0;
            int atlananSayisi = 0;

            try
            {
                int colBarkod = 0, colAd = 1, colYazar = 2, colKategori = 3, colStok = 4;
                int.TryParse(txtExcelKitapBarkodSutun.Text, out colBarkod); colBarkod = Math.Max(0, colBarkod - 1);
                int.TryParse(txtExcelKitapAdiSutun.Text, out colAd); colAd = Math.Max(0, colAd - 1);
                int.TryParse(txtExcelKitapYazarSutun.Text, out colYazar); colYazar = Math.Max(0, colYazar - 1);
                int.TryParse(txtExcelKitapKategoriSutun.Text, out colKategori); colKategori = Math.Max(0, colKategori - 1);
                int.TryParse(txtExcelKitapStokSutun.Text, out colStok); colStok = Math.Max(0, colStok - 1);

                int maxCol = Math.Max(Math.Max(Math.Max(Math.Max(colBarkod, colAd), colYazar), colKategori), colStok);

                using (MySqlConnection myConn = new MySqlConnection(BaglantiStringiOlustur()))
                {
                    myConn.Open();

                    if (dosyaYolu.EndsWith(".csv", StringComparison.OrdinalIgnoreCase))
                    {
                        string[] asatir = File.ReadAllLines(dosyaYolu, System.Text.Encoding.UTF8);
                        for (int i = 1; i < asatir.Length; i++)
                        {
                            string[] cols = asatir[i].Split(';');
                            if (cols.Length > maxCol)
                            {
                                string barkod = cols[colBarkod].Trim();
                                string kitapAdi = cols[colAd].Trim();
                                string yazar = cols[colYazar].Trim();
                                string kategori = cols[colKategori].Trim();
                                int stok = 0;
                                int.TryParse(cols[colStok].Trim(), out stok);

                                if (string.IsNullOrWhiteSpace(barkod) || string.IsNullOrWhiteSpace(kitapAdi)) continue;

                                string checkQuery = "SELECT COUNT(*) FROM Kitaplar WHERE Barkod = @Barkod";
                                using (MySqlCommand checkCmd = new MySqlCommand(checkQuery, myConn))
                                {
                                    checkCmd.Parameters.AddWithValue("@Barkod", barkod);
                                    if (Convert.ToInt32(checkCmd.ExecuteScalar()) > 0)
                                    {
                                        atlananSayisi++;
                                        continue;
                                    }
                                }

                                string query = "INSERT INTO Kitaplar (Barkod, KitapAdi, Yazar, Kategori, Stok) VALUES (@Barkod, @KitapAdi, @Yazar, @Kategori, @Stok)";
                                using (MySqlCommand insertCmd = new MySqlCommand(query, myConn))
                                {
                                    insertCmd.Parameters.AddWithValue("@Barkod", barkod);
                                    insertCmd.Parameters.AddWithValue("@KitapAdi", kitapAdi);
                                    insertCmd.Parameters.AddWithValue("@Yazar", yazar);
                                    insertCmd.Parameters.AddWithValue("@Kategori", kategori);
                                    insertCmd.Parameters.AddWithValue("@Stok", stok);
                                    insertCmd.ExecuteNonQuery();
                                    eklenenSayisi++;
                                    EklenenKategoriyiKontrolEtVeEkle(kategori);
                                }
                            }
                        }
                    }
                    else
                    {
                        using (var stream = File.Open(dosyaYolu, FileMode.Open, FileAccess.Read))
                        {
                            using (var reader = ExcelReaderFactory.CreateReader(stream))
                            {
                                System.Data.DataTable dt = new System.Data.DataTable();
                                bool isFirstRow = true;

                                while (reader.Read())
                                {
                                    if (isFirstRow)
                                    {
                                        for (int i = 0; i < reader.FieldCount; i++) dt.Columns.Add("Column" + i);
                                        isFirstRow = false;
                                        continue; // Sütun başlıklarını atla
                                    }

                                    System.Data.DataRow row = dt.NewRow();
                                    for (int i = 0; i < reader.FieldCount; i++) row[i] = reader.GetValue(i);
                                    dt.Rows.Add(row);
                                }

                                for (int i = 0; i < dt.Rows.Count; i++)
                                {
                                    System.Data.DataRow r = dt.Rows[i];
                                    if (dt.Columns.Count > maxCol)
                                    {
                                        string barkod = r[colBarkod]?.ToString().Trim();
                                        string kitapAdi = r[colAd]?.ToString().Trim();
                                        string yazar = r[colYazar]?.ToString().Trim();
                                        string kategori = r[colKategori]?.ToString().Trim();
                                        int stok = 0;
                                        int.TryParse(r[colStok]?.ToString().Trim(), out stok);

                                        if (string.IsNullOrWhiteSpace(barkod) || string.IsNullOrWhiteSpace(kitapAdi)) continue;

                                        string checkQuery = "SELECT COUNT(*) FROM Kitaplar WHERE Barkod = @Barkod";
                                        using (MySqlCommand checkCmd = new MySqlCommand(checkQuery, myConn))
                                        {
                                            checkCmd.Parameters.AddWithValue("@Barkod", barkod);
                                            if (Convert.ToInt32(checkCmd.ExecuteScalar()) > 0)
                                            {
                                                atlananSayisi++;
                                                continue;
                                            }
                                        }

                                        string query = "INSERT INTO Kitaplar (Barkod, KitapAdi, Yazar, Kategori, Stok) VALUES (@Barkod, @KitapAdi, @Yazar, @Kategori, @Stok)";
                                        using (MySqlCommand insertCmd = new MySqlCommand(query, myConn))
                                        {
                                            insertCmd.Parameters.AddWithValue("@Barkod", barkod);
                                            insertCmd.Parameters.AddWithValue("@KitapAdi", kitapAdi);
                                            insertCmd.Parameters.AddWithValue("@Yazar", yazar);
                                            insertCmd.Parameters.AddWithValue("@Kategori", kategori);
                                            insertCmd.Parameters.AddWithValue("@Stok", stok);
                                            insertCmd.ExecuteNonQuery();
                                            eklenenSayisi++;
                                            EklenenKategoriyiKontrolEtVeEkle(kategori);
                                        }
                                    }
                                }
                            }
                        }
                    }
                    SistemLoguEkle("Admin", $"Excel/CSV'den {eklenenSayisi} kitap içe aktarıldı.");
                    MessageBox.Show($"{eklenenSayisi} kitap başarıyla eklendi!\n{atlananSayisi} kitap zaten kayıtlı olduğu için atlandı.", "Başarılı", MessageBoxButton.OK, MessageBoxImage.Information);
                    KitaplariYukle();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Dosya okunurken hata oluştu: " + ex.Message, "Hata", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void DatabaseIceriAktar_Click(object sender, RoutedEventArgs e)
        {
            Microsoft.Win32.OpenFileDialog openFileDialog = new Microsoft.Win32.OpenFileDialog();
            openFileDialog.Filter = "SQLite Veritabanı (*.db)|*.db|Tüm Dosyalar (*.*)|*.*";
            openFileDialog.Title = "İçe Aktarılacak Veritabanı Dosyasını Seçin";

            if (openFileDialog.ShowDialog() != true) return;

            string kaynakDosya = openFileDialog.FileName;
            int kitapEklenen = 0, kitapAtlanan = 0;
            int uyeEklenen = 0, uyeAtlanan = 0;

            try
            {
                using (var kaynakConn = new System.Data.SQLite.SQLiteConnection($"Data Source={kaynakDosya};Version=3;"))
                {
                    kaynakConn.Open();

                    using (MySqlConnection hedefConn = new MySqlConnection(BaglantiStringiOlustur()))
                    {
                        hedefConn.Open();

                        // Kitaplar tablosunu aktar
                        try
                        {
                            using (var kitapCmd = kaynakConn.CreateCommand())
                            {
                                kitapCmd.CommandText = "SELECT Barkod, KitapAdi, Yazar, Kategori, Stok FROM Kitaplar";
                                using (var reader = kitapCmd.ExecuteReader())
                                {
                                    while (reader.Read())
                                    {
                                        string barkod = reader["Barkod"]?.ToString().Trim();
                                        string kitapAdi = reader["KitapAdi"]?.ToString().Trim();
                                        if (string.IsNullOrWhiteSpace(barkod) || string.IsNullOrWhiteSpace(kitapAdi)) continue;

                                        string checkQ = "SELECT COUNT(*) FROM Kitaplar WHERE Barkod = @Barkod";
                                        using (MySqlCommand checkCmd = new MySqlCommand(checkQ, hedefConn))
                                        {
                                            checkCmd.Parameters.AddWithValue("@Barkod", barkod);
                                            if (Convert.ToInt32(checkCmd.ExecuteScalar()) > 0)
                                            {
                                                kitapAtlanan++;
                                                continue;
                                            }
                                        }

                                        string insertQ = "INSERT INTO Kitaplar (Barkod, KitapAdi, Yazar, Kategori, Stok) VALUES (@Barkod, @KitapAdi, @Yazar, @Kategori, @Stok)";
                                        using (MySqlCommand insertCmd = new MySqlCommand(insertQ, hedefConn))
                                        {
                                            insertCmd.Parameters.AddWithValue("@Barkod", barkod);
                                            insertCmd.Parameters.AddWithValue("@KitapAdi", kitapAdi);
                                            insertCmd.Parameters.AddWithValue("@Yazar", reader["Yazar"]?.ToString().Trim() ?? "");
                                            insertCmd.Parameters.AddWithValue("@Kategori", reader["Kategori"]?.ToString().Trim() ?? "");
                                            int stok = 0;
                                            int.TryParse(reader["Stok"]?.ToString(), out stok);
                                            insertCmd.Parameters.AddWithValue("@Stok", stok);
                                            insertCmd.ExecuteNonQuery();
                                            kitapEklenen++;
                                        }
                                    }
                                }
                            }
                        }
                        catch { /* Kitaplar tablosu yoksa atla */ }

                        // Üyeler tablosunu aktar
                        try
                        {
                            using (var uyeCmd = kaynakConn.CreateCommand())
                            {
                                uyeCmd.CommandText = "SELECT Barkod, OkulNo, AdSoyad, Sinif, Telefon, Eposta, KayitTarihi FROM Uyeler";
                                using (var reader = uyeCmd.ExecuteReader())
                                {
                                    while (reader.Read())
                                    {
                                        string okulNo = reader["OkulNo"]?.ToString().Trim();
                                        string adSoyad = reader["AdSoyad"]?.ToString().Trim();
                                        if (string.IsNullOrWhiteSpace(adSoyad)) continue;

                                        if (!string.IsNullOrWhiteSpace(okulNo))
                                        {
                                            string checkQ = "SELECT COUNT(*) FROM Uyeler WHERE OkulNo = @OkulNo";
                                            using (MySqlCommand checkCmd = new MySqlCommand(checkQ, hedefConn))
                                            {
                                                checkCmd.Parameters.AddWithValue("@OkulNo", okulNo);
                                                if (Convert.ToInt32(checkCmd.ExecuteScalar()) > 0)
                                                {
                                                    uyeAtlanan++;
                                                    continue;
                                                }
                                            }
                                        }

                                        string insertQ = "INSERT INTO Uyeler (Barkod, OkulNo, AdSoyad, Sinif, Telefon, Eposta, KayitTarihi) VALUES (@Barkod, @OkulNo, @AdSoyad, @Sinif, @Telefon, @Eposta, @KayitTarihi)";
                                        using (MySqlCommand insertCmd = new MySqlCommand(insertQ, hedefConn))
                                        {
                                            insertCmd.Parameters.AddWithValue("@Barkod", reader["Barkod"] != DBNull.Value ? reader["Barkod"] : (object)DBNull.Value);
                                            insertCmd.Parameters.AddWithValue("@OkulNo", okulNo ?? "");
                                            insertCmd.Parameters.AddWithValue("@AdSoyad", adSoyad);
                                            insertCmd.Parameters.AddWithValue("@Sinif", reader["Sinif"]?.ToString() ?? "");
                                            insertCmd.Parameters.AddWithValue("@Telefon", reader["Telefon"]?.ToString() ?? "");
                                            insertCmd.Parameters.AddWithValue("@Eposta", reader["Eposta"]?.ToString() ?? "");
                                            object kayitTarih = reader["KayitTarihi"];
                                            insertCmd.Parameters.AddWithValue("@KayitTarihi", kayitTarih != DBNull.Value ? kayitTarih : DateTime.Now);
                                            insertCmd.ExecuteNonQuery();
                                            uyeEklenen++;
                                        }
                                    }
                                }
                            }
                        }
                        catch { /* Üyeler tablosu yoksa atla */ }
                    }
                }

                SistemLoguEkle("Admin", $"DB dosyasından {kitapEklenen} kitap ve {uyeEklenen} üye içe aktarıldı.");
                MessageBox.Show(
                    $"İçe aktarma tamamlandı!\n\n" +
                    $"Kitap: {kitapEklenen} eklendi, {kitapAtlanan} atlandı (zaten kayıtlı)\n" +
                    $"Üye: {uyeEklenen} eklendi, {uyeAtlanan} atlandı (zaten kayıtlı)",
                    "Başarılı", MessageBoxButton.OK, MessageBoxImage.Information);
                KitaplariYukle();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Veritabanı dosyası okunurken hata oluştu: " + ex.Message, "Hata", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void EklenenKategoriyiKontrolEtVeEkle(string kategori)
        {
            if (string.IsNullOrWhiteSpace(kategori)) return;

            bool exists = false;
            foreach (ComboBoxItem item in cmbYeniKategori.Items)
            {
                if (item.Content?.ToString().Equals(kategori, StringComparison.OrdinalIgnoreCase) == true)
                {
                    exists = true;
                    break;
                }
            }

            if (!exists)
            {
                cmbYeniKategori.Items.Add(new ComboBoxItem { Content = kategori });
                cmbKategoriFiltre.Items.Add(new ComboBoxItem { Content = kategori });
            }
        }

        // MySql bağlantı stringini oluştur
        private string BaglantiStringiOlustur()
        {
            return string.Format(
                "Server={0};Port={1};Database={2};Uid={3};Pwd={4};" +
                "Connection Timeout=5;AllowPublicKeyRetrieval=true;SslMode=none;",
                txtHost.Text.Trim(),
                txtPort.Text.Trim(),
                txtVeritabaniAdi.Text.Trim(),
                txtKullaniciAdi.Text.Trim(),
                pwdSifre.Password);
        }

        // Bağlantı durumu rozetini güncelle
        private void BaglantiDurumGuncelle(bool basarili, string mesaj)
        {
            string noktaRenk = basarili ? "#4CAF50" : "#E53935";
            string arkaRenk  = basarili ? "#E8F5E9" : "#FFEBEE";
            string yaziRenk  = basarili ? "#2E7D32" : "#C62828";

            elBaglantiRenk.Fill           = (SolidColorBrush)new BrushConverter().ConvertFrom(noktaRenk);
            txtBaglantiDurum.Text         = mesaj;
            borderBaglantiDurum.Background = (SolidColorBrush)new BrushConverter().ConvertFrom(arkaRenk);
            txtBaglantiDurum.Foreground   = (SolidColorBrush)new BrushConverter().ConvertFrom(yaziRenk);
        }

        // Bağlantı Test Butonu
        private void BaglantiTest_Click(object sender, RoutedEventArgs e)
        {
            btnBaglantiTest.IsEnabled = false;
            txtBtnTest.Text = "Test ediliyor...";

            try
            {
                using (MySqlConnection conn = new MySqlConnection(BaglantiStringiOlustur()))
                {
                    conn.Open();
                    isDbConnected = true;
                    BaglantiDurumGuncelle(true, "Bağlantı Başarılı");
                    VeritabaniniHazirla(conn);
                    MessageBox.Show(
                        string.Format(
                            "{3} bağlantısı başarıyla kuruldu!\nSunucu : {0}:{1}\nVeritabanı: {2}",
                            txtHost.Text, txtPort.Text, txtVeritabaniAdi.Text, dbTuru),
                        "Bağlantı Başarılı", MessageBoxButton.OK, MessageBoxImage.Information);
                }
            }
            catch (Exception ex)
            {
                isDbConnected = false;
                BaglantiDurumGuncelle(false, "Bağlantı Hatası");
                MessageBox.Show(
                    "Bağlantı kurulamadı!\n\nHata: " + ex.Message +
                    "\n\nXAMPP'ı açın ve MySQL servisini Start edin.",
                    "Bağlantı Hatası", MessageBoxButton.OK, MessageBoxImage.Error);
            }
            finally
            {
                btnBaglantiTest.IsEnabled = true;
                txtBtnTest.Text = "Bağlantıyı Test Et";
            }
        }

        private void VeritabaniniHazirla(MySqlConnection conn)
        {
            try
            {
                string query = @"
                    CREATE TABLE IF NOT EXISTS Kitaplar (
                        Id INT AUTO_INCREMENT PRIMARY KEY,
                        Barkod VARCHAR(50) UNIQUE,
                        KitapAdi VARCHAR(255),
                        Yazar VARCHAR(255),
                        Kategori VARCHAR(100),
                        Stok INT
                    );

                    CREATE TABLE IF NOT EXISTS Uyeler (
                        Id INT AUTO_INCREMENT PRIMARY KEY,
                        Barkod VARCHAR(50) UNIQUE,
                        OkulNo VARCHAR(50),
                        AdSoyad VARCHAR(255),
                        Sinif VARCHAR(50),
                        Telefon VARCHAR(20),
                        Eposta VARCHAR(100),
                        KayitTarihi DATETIME
                    );

                    CREATE TABLE IF NOT EXISTS OduncIslemleri (
                        Id INT AUTO_INCREMENT PRIMARY KEY,
                        KitapId INT,
                        UyeAdi VARCHAR(255),
                        Sinif VARCHAR(50),
                        VerilisTarihi DATETIME,
                        TeslimTarihi DATETIME,
                        Durum VARCHAR(50),
                        FOREIGN KEY (KitapId) REFERENCES Kitaplar(Id)
                    );

                    CREATE TABLE IF NOT EXISTS AdminOturum (
                        Id INT PRIMARY KEY,
                        SonGirisTarihi DATETIME
                    );

                    CREATE TABLE IF NOT EXISTS SistemLoglari (
                        Id INT AUTO_INCREMENT PRIMARY KEY,
                        Tarih DATETIME,
                        Kullanici VARCHAR(100),
                        Islem VARCHAR(255)
                    );";
                using (MySqlCommand cmd = new MySqlCommand(query, conn))
                {
                    cmd.ExecuteNonQuery();
                }

                // Eski veritabanı varsa OkulNo ve Barkod kolonunu ekle
                try
                {
                    using (MySqlCommand cmdAlter = new MySqlCommand("ALTER TABLE Uyeler ADD COLUMN OkulNo VARCHAR(50) AFTER Id;", conn))
                    {
                        cmdAlter.ExecuteNonQuery();
                    }
                }
                catch { /* Kolon zaten varsa hata verir, yoksay */ }

                try
                {
                    using (MySqlCommand cmdAlter = new MySqlCommand("ALTER TABLE Uyeler ADD COLUMN Barkod VARCHAR(50) AFTER Id;", conn))
                    {
                        cmdAlter.ExecuteNonQuery();
                    }
                }
                catch { /* Kolon zaten varsa hata verir, yoksay */ }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Tablolar oluşturulurken hata oluştu: " + ex.Message, "Hata", MessageBoxButton.OK, MessageBoxImage.Warning);
            }
        }

        // Ayarları Kaydet Butonu
        private void AyarlariKaydet_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                string[] satirlar =
                {
                    txtHost.Text.Trim(),
                    txtPort.Text.Trim(),
                    txtVeritabaniAdi.Text.Trim(),
                    txtKullaniciAdi.Text.Trim(),
                    pwdSifre.Password,
                    (chkSifreSor.IsChecked ?? false).ToString(),
                    (chkOnayIste.IsChecked ?? false).ToString(),
                    (chkYedekleme.IsChecked ?? false).ToString(),
                    adminSifre,
                    dbTuru,
                    (chkPersonelKitapErisim.IsChecked ?? false).ToString(),
                    (chkPersonelUyeErisim.IsChecked ?? false).ToString(),
                    (chkPersonelRaporErisim.IsChecked ?? false).ToString(),
                    txtOkulAdi.Text.Trim(),
                    txtLogoUrl.Text.Trim(),
                    (cmbTema?.SelectedItem as ComboBoxItem)?.Content.ToString() ?? "Kış (Mavi)",
                    string.IsNullOrWhiteSpace(txtExcelOkulNoSutun.Text) ? "2" : txtExcelOkulNoSutun.Text,
                    string.IsNullOrWhiteSpace(txtExcelAdSoyadSutun.Text) ? "3" : txtExcelAdSoyadSutun.Text,
                    string.IsNullOrWhiteSpace(txtExcelSinifSutun.Text) ? "7" : txtExcelSinifSutun.Text,
                    string.IsNullOrWhiteSpace(txtExcelKitapBarkodSutun.Text) ? "1" : txtExcelKitapBarkodSutun.Text,
                    string.IsNullOrWhiteSpace(txtExcelKitapAdiSutun.Text) ? "2" : txtExcelKitapAdiSutun.Text,
                    string.IsNullOrWhiteSpace(txtExcelKitapYazarSutun.Text) ? "3" : txtExcelKitapYazarSutun.Text,
                    string.IsNullOrWhiteSpace(txtExcelKitapKategoriSutun.Text) ? "4" : txtExcelKitapKategoriSutun.Text,
                    string.IsNullOrWhiteSpace(txtExcelKitapStokSutun.Text) ? "5" : txtExcelKitapStokSutun.Text,
                    string.IsNullOrWhiteSpace(txtExcelSoyadSutun.Text) ? "4" : txtExcelSoyadSutun.Text,
                    string.IsNullOrWhiteSpace(txtExcelBaslangicSatiri.Text) ? "12" : txtExcelBaslangicSatiri.Text
                };
                File.WriteAllLines(ConfigDosyasi, satirlar, System.Text.Encoding.UTF8);

                // Görünümü anında güncelle
                if (!string.IsNullOrWhiteSpace(txtOkulAdi.Text))
                {
                    txtSolMenuOkulAdi.Text = txtOkulAdi.Text;
                }
                if (!string.IsNullOrWhiteSpace(txtLogoUrl.Text))
                {
                    try
                    {
                        var bitmap = new System.Windows.Media.Imaging.BitmapImage();
                        bitmap.BeginInit();
                        bitmap.CacheOption = System.Windows.Media.Imaging.BitmapCacheOption.OnLoad;
                        bitmap.UriSource = new Uri(txtLogoUrl.Text, File.Exists(txtLogoUrl.Text) ? UriKind.Absolute : UriKind.RelativeOrAbsolute);
                        bitmap.EndInit();
                        imgSolMenuLogo.Source = bitmap;
                        imgArkaPlanLogo.Source = bitmap;
                    }
                    catch { }
                }

                TemaUygula((cmbTema?.SelectedItem as ComboBoxItem)?.Content.ToString());

                if (sender != null)
                {
                    MessageBox.Show(
                        "Ayarlar başarıyla kaydedildi!\nDosya: " + ConfigDosyasi,
                        "Kaydedildi", MessageBoxButton.OK, MessageBoxImage.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ayarlar kaydedilemedi: " + ex.Message,
                    "Hata", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void OturumKapat_Click(object sender, RoutedEventArgs e)
        {
            AdminModunuAyarla(false);
            try
            {
                using (MySqlConnection conn = new MySqlConnection(BaglantiStringiOlustur()))
                {
                    conn.Open();
                    string query = "UPDATE AdminOturum SET SonGirisTarihi = '2000-01-01 00:00:00' WHERE Id = 1";
                    using (MySqlCommand cmd = new MySqlCommand(query, conn))
                    {
                        cmd.ExecuteNonQuery();
                    }
                    SistemLoguEkle("Admin", "Yönetici oturumu kapatıldı.");
                }
            }
            catch { }
            MessageBox.Show("Yönetici oturumu kapatıldı. Artık işlem yaparken şifre sorulacak.", "Bilgi", MessageBoxButton.OK, MessageBoxImage.Information);
            Menu_Click(btnMenuOdunc, null); // Ana sayfaya dön
        }

        // Bu kod cikis yap butonuna calistirir kapatir
        // Çıkış Butonu
        private void CikisYap_Click(object sender, RoutedEventArgs e)
        {
            MessageBoxResult cevap = MessageBox.Show("Programdan çıkmak istiyor musunuz?", "Çıkış", MessageBoxButton.YesNo, MessageBoxImage.Question);
            if (cevap == MessageBoxResult.Yes)
            {
                Application.Current.Shutdown();
            }
        }

        // Bu kod soldaki menu butonlari icin calisir sayfa degisir
        // Sol Menü Tıklamaları
        private void MenuButonlariniSifirla()
        {
            Button[] menuButonlari = { btnMenuDashboard, btnMenuOdunc, btnMenuKitap, btnMenuUye, btnMenuRapor, btnMenuAyarlar };

            foreach (var btn in menuButonlari)
            {
                btn.Background = Brushes.Transparent;
                btn.Foreground = (SolidColorBrush)new BrushConverter().ConvertFrom("#666");

                if (btn.Content is StackPanel sp)
                {
                    foreach (var child in sp.Children)
                    {
                        if (child is TextBlock tb)
                        {
                            tb.FontWeight = FontWeights.Normal;
                        }
                    }
                }
            }
        }

        private void Menu_Click(object sender, RoutedEventArgs e)
        {
            // Hangi butona tıklandığını bul
            Button tiklananButon = sender as Button;
            string menuAdi = tiklananButon.Tag.ToString();

            if (!isDbConnected && menuAdi != "Ayarlar")
            {
                MessageBox.Show("Lütfen önce veritabanı bağlantısını sağlayın!", "Uyarı", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            MenuButonlariniSifirla();
            tiklananButon.Background = (SolidColorBrush)new BrushConverter().ConvertFrom("#E0F7FA");
            tiklananButon.Foreground = (SolidColorBrush)new BrushConverter().ConvertFrom("#00ACC1");
            if (tiklananButon.Content is StackPanel sp)
                foreach (var child in sp.Children)
                    if (child is TextBlock tb) tb.FontWeight = FontWeights.SemiBold;

            txtSayfaBaslik.Text = menuAdi;

            // Tüm görünümleri gizle
            viewAyarlar.Visibility = Visibility.Collapsed;
            viewKitapYonetimi.Visibility = Visibility.Collapsed;
            if (viewDashboard != null) viewDashboard.Visibility = Visibility.Collapsed;
            if (viewUyeYonetimi != null) viewUyeYonetimi.Visibility = Visibility.Collapsed;
            if (viewRaporlar != null) viewRaporlar.Visibility = Visibility.Collapsed;
            if (panelOduncTop != null) panelOduncTop.Visibility = Visibility.Collapsed;
            if (cardOduncBottom != null) cardOduncBottom.Visibility = Visibility.Collapsed;

            if (menuAdi == "Ana Sayfa")
            {
                if (viewDashboard != null) viewDashboard.Visibility = Visibility.Visible;
                DashboardVerileriYukle();
            }
            else if (menuAdi == "Ayarlar")
            {
                viewAyarlar.Visibility = Visibility.Visible;
            }
            else if (menuAdi == "Kitap Yönetimi")
            {
                viewKitapYonetimi.Visibility = Visibility.Visible;
                KitaplariYukle();
            }
            else if (menuAdi == "Üye Yönetimi")
            {
                if (viewUyeYonetimi != null) viewUyeYonetimi.Visibility = Visibility.Visible;
                UyeleriYukle();
            }
            else if (menuAdi == "Ödünç İşlemleri")
            {
                if (panelOduncTop != null) panelOduncTop.Visibility = Visibility.Visible;
                if (cardOduncBottom != null) cardOduncBottom.Visibility = Visibility.Visible;
                VerileriYukle();
            }
            else if (menuAdi == "Raporlar")
            {
                if (viewRaporlar != null) viewRaporlar.Visibility = Visibility.Visible;
                LoglariYukle();
            }
        }

        private void LoglariYukle()
        {
            try
            {
                List<SistemLog> loglar = new List<SistemLog>();
                using (MySqlConnection conn = new MySqlConnection(BaglantiStringiOlustur()))
                {
                    conn.Open();
                    string query = "SELECT Tarih, Kullanici, Islem FROM SistemLoglari WHERE 1=1";

                    if (dpLogBaslangic != null && dpLogBaslangic.SelectedDate.HasValue)
                        query += " AND Tarih >= @baslangic";
                    if (dpLogBitis != null && dpLogBitis.SelectedDate.HasValue)
                        query += " AND Tarih <= @bitis";
                    if (txtLogAra != null && !string.IsNullOrWhiteSpace(txtLogAra.Text))
                        query += " AND (Kullanici LIKE @ara OR Islem LIKE @ara)";

                    if (cmbLogTuru != null && cmbLogTuru.SelectedItem is ComboBoxItem item && item.Content.ToString() != "Tümü")
                    {
                        string tur = item.Content.ToString();
                        if (tur == "Ödünç İşlemleri") query += " AND (Islem LIKE '%ödünç%' OR Islem LIKE '%teslim%')";
                        else if (tur == "Üye İşlemleri") query += " AND Islem LIKE '%üye%'";
                        else if (tur == "Kitap İşlemleri") query += " AND Islem LIKE '%kitap%'";
                        else if (tur == "Sistem") query += " AND (Islem LIKE '%girişi%' OR Islem LIKE '%kapatıldı%' OR Islem LIKE '%başlatıldı%' OR Islem LIKE '%şifresi%')";
                    }
                    query += " ORDER BY Tarih DESC";

                    using (MySqlCommand cmd = new MySqlCommand(query, conn))
                    {
                        if (dpLogBaslangic != null && dpLogBaslangic.SelectedDate.HasValue) cmd.Parameters.AddWithValue("@baslangic", dpLogBaslangic.SelectedDate.Value.Date);
                        if (dpLogBitis != null && dpLogBitis.SelectedDate.HasValue) cmd.Parameters.AddWithValue("@bitis", dpLogBitis.SelectedDate.Value.Date.AddDays(1).AddTicks(-1));
                        if (txtLogAra != null && !string.IsNullOrWhiteSpace(txtLogAra.Text)) cmd.Parameters.AddWithValue("@ara", "%" + txtLogAra.Text + "%");

                        using (MySqlDataReader reader = cmd.ExecuteReader())
                        {
                            while (reader.Read())
                            {
                                string islem = reader["Islem"].ToString();
                                string renk = "#757575";
                                string icon = "Information";

                                if (islem.Contains("silindi") || islem.Contains("Hatalı") || islem.Contains("temizlendi")) { renk = "#E53935"; icon = "AlertCircle"; }
                                else if (islem.Contains("eklendi") || islem.Contains("başarıyla") || islem.Contains("aktarıldı")) { renk = "#4CAF50"; icon = "CheckCircle"; }
                                else if (islem.Contains("güncellendi") || islem.Contains("ödünç verildi") || islem.Contains("teslim alındı")) { renk = "#2196F3"; icon = "PencilCircle"; }
                                else if (islem.Contains("girişi") || islem.Contains("kapatıldı")) { renk = "#FF9800"; icon = "AccountCircle"; }

                                loglar.Add(new SistemLog
                                {
                                    Tarih = Convert.ToDateTime(reader["Tarih"]),
                                    Kullanici = reader["Kullanici"].ToString(),
                                    Islem = islem,
                                    LogRenk = renk,
                                    IconKind = icon
                                });
                            }
                        }
                    }
                }
                if (dgLoglar != null)
                    dgLoglar.ItemsSource = loglar;
            }
            catch (Exception)
            {
                // Hata durumunda sessiz kalabiliriz veya loglayabiliriz
            }
        }

        private void LogFiltrele_Changed(object sender, EventArgs e)
        {
            LoglariYukle();
        }

        private void LogFiltreTemizle_Click(object sender, RoutedEventArgs e)
        {
            txtLogAra.Text = "";
            dpLogBaslangic.SelectedDate = null;
            dpLogBitis.SelectedDate = null;
            if (cmbLogTuru != null) cmbLogTuru.SelectedIndex = 0;
            LoglariYukle();
        }

        private void TumLoglariSil_Click(object sender, RoutedEventArgs e)
        {
            if (chkOnayIste.IsChecked == true)
            {
                MessageBoxResult cevap = MessageBox.Show("Tüm log kayıtlarını silmek istediğinize emin misiniz? Bu işlem geri alınamaz.", "Silme Onayı", MessageBoxButton.YesNo, MessageBoxImage.Warning);
                if (cevap != MessageBoxResult.Yes) return;
            }

            try
            {
                using (MySqlConnection conn = new MySqlConnection(BaglantiStringiOlustur()))
                {
                    conn.Open();
                    string query = "DELETE FROM SistemLoglari";
                    using (MySqlCommand cmd = new MySqlCommand(query, conn))
                    {
                        cmd.ExecuteNonQuery();
                    }
                    SistemLoguEkle("Admin", "Tüm sistem logları temizlendi.");
                }
                MessageBox.Show("Tüm loglar başarıyla silindi.", "Başarılı", MessageBoxButton.OK, MessageBoxImage.Information);
                LoglariYukle();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Loglar silinirken hata oluştu: " + ex.Message, "Hata", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        // Bu kod kar yagdir butonuna aittir basinca kar yagar
        // kar yagdir butonu icin kod
        private void KarEfekt_Click(object sender, RoutedEventArgs e)
        {
            // kar varsa gizle yoksa goster
            if (canvasKar.Visibility == Visibility.Visible)
            {
                canvasKar.Visibility = Visibility.Collapsed;
            }
            else
            {
                canvasKar.Visibility = Visibility.Visible;
            }
        }

        // Bu kod ustteki buyuk hizli butonlar icindir
        // Üstteki Büyük Hızlı Butonlar
        private void HizliButon_Click(object sender, RoutedEventArgs e)
        {
            Button tiklanan = sender as Button;
            MessageBox.Show(tiklanan.Tag + " özelliği henüz eklenmedi ama buton çalışıyor!", "Bilgi");
        }

        private void Gecikenler_Click(object sender, RoutedEventArgs e)
        {
            isGecikenlerFiltresiAktif = !isGecikenlerFiltresiAktif;
            Button btn = sender as Button;

            if (isGecikenlerFiltresiAktif)
            {
                btn.Background = (SolidColorBrush)new BrushConverter().ConvertFrom("#FFEBEE");
                btn.BorderThickness = new Thickness(2);
                btn.BorderBrush = (SolidColorBrush)new BrushConverter().ConvertFrom("#E53935");
            }
            else
            {
                btn.Background = Brushes.White;
                btn.BorderThickness = new Thickness(0);
            }

            try
            {
                using (MySqlConnection conn = new MySqlConnection(BaglantiStringiOlustur()))
                {
                    conn.Open();
                    // Update status of overdue books
                    string updateQuery = "UPDATE OduncIslemleri SET Durum = 'Gecikmiş' WHERE Durum = 'Ödünçte' AND TeslimTarihi < @Now";
                    using (MySqlCommand cmd = new MySqlCommand(updateQuery, conn))
                    {
                        cmd.Parameters.AddWithValue("@Now", DateTime.Now);
                        cmd.ExecuteNonQuery();
                    }
                }
                VerileriYukle();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Gecikenler kontrol edilirken hata oluştu: " + ex.Message, "Hata", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void BarkodOkuyucu_Click(object sender, RoutedEventArgs e)
        {
            if (string.IsNullOrWhiteSpace(txtBarkod.Text))
            {
                MessageBox.Show("Lütfen önce barkod okutun veya yazın.", "Uyarı", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            try
            {
                using (MySqlConnection conn = new MySqlConnection(BaglantiStringiOlustur()))
                {
                    conn.Open();

                    // Check if book exists
                    string query = "SELECT KitapAdi FROM Kitaplar WHERE Barkod = @Barkod";
                    using (MySqlCommand cmd = new MySqlCommand(query, conn))
                    {
                        cmd.Parameters.AddWithValue("@Barkod", txtBarkod.Text);
                        object result = cmd.ExecuteScalar();

                        if (result != null)
                        {
                            MessageBox.Show($"Okunan Kitap: {result.ToString()}", "Barkod Okundu", MessageBoxButton.OK, MessageBoxImage.Information);

                            // Open OduncVer modal with this barcode
                            gridModalOverlay.Visibility = Visibility.Visible;
                            modalOduncVer.Visibility = Visibility.Visible;
                            txtOduncBarkod.Text = txtBarkod.Text;
                            txtOduncUyeBarkod.Clear();
                            txtOduncUyeOkulNo.Clear();
                            dpTeslimTarihi.DisplayDateStart = DateTime.Today;
                            dpTeslimTarihi.SelectedDate = DateTime.Now.AddDays(15);
                            txtBarkod.Clear();
                        }
                        else
                        {
                            MessageBox.Show("Bu barkoda ait kitap bulunamadı.", "Uyarı", MessageBoxButton.OK, MessageBoxImage.Warning);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Barkod sorgulanırken hata oluştu: " + ex.Message, "Hata", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void ModalKapat_Click(object sender, RoutedEventArgs e)
        {
            gridModalOverlay.Visibility = Visibility.Collapsed;
            modalOduncVer.Visibility = Visibility.Collapsed;
            if (modalOduncDuzenle != null) modalOduncDuzenle.Visibility = Visibility.Collapsed;
            modalKitap.Visibility = Visibility.Collapsed;
            modalKategori.Visibility = Visibility.Collapsed;
            modalTeslimAl.Visibility = Visibility.Collapsed;
            if (modalUye != null) modalUye.Visibility = Visibility.Collapsed;
            if (modalTopluSil != null) modalTopluSil.Visibility = Visibility.Collapsed;
        }

        private void ModalKategoriKapat_Click(object sender, RoutedEventArgs e)
        {
            modalKategori.Visibility = Visibility.Collapsed;
            modalKitap.Visibility = Visibility.Visible;
        }

        private void OduncVer_Click(object sender, RoutedEventArgs e)
        {
            gridModalOverlay.Visibility = Visibility.Visible;
            modalOduncVer.Visibility = Visibility.Visible;
            txtOduncBarkod.Clear();
            txtOduncBarkod.IsEnabled = true;
            txtOduncUyeBarkod.Clear();
            txtOduncUyeOkulNo.Clear();
            dpTeslimTarihi.DisplayDateStart = DateTime.Today;
            dpTeslimTarihi.SelectedDate = DateTime.Now.AddDays(15);
            if (btnOduncKaydet != null) btnOduncKaydet.Tag = null;
        }

        private void TeslimAl_Click(object sender, RoutedEventArgs e)
        {
            gridModalOverlay.Visibility = Visibility.Visible;
            modalTeslimAl.Visibility = Visibility.Visible;
            txtTeslimBarkod.Clear();
            if (txtTeslimUyeBarkod != null) txtTeslimUyeBarkod.Clear();
            if (txtTeslimUyeOkulNo != null) txtTeslimUyeOkulNo.Clear();
        }

        private void OduncKaydet_Click(object sender, RoutedEventArgs e)
        {
            if (string.IsNullOrWhiteSpace(txtOduncBarkod.Text) || (string.IsNullOrWhiteSpace(txtOduncUyeBarkod.Text) && string.IsNullOrWhiteSpace(txtOduncUyeOkulNo.Text)))
            {
                MessageBox.Show("Lütfen Kitap Barkodu ve Öğrenci Barkodu veya Okul No alanlarından birini doldurun.", "Uyarı", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            try
            {
                using (MySqlConnection conn = new MySqlConnection(BaglantiStringiOlustur()))
                {
                    conn.Open();

                    // Önce kitabı bul
                    int kitapId = 0;
                    string kitapAdi = "";
                    string findKitapQuery = "SELECT Id, KitapAdi, Stok FROM Kitaplar WHERE Barkod = @Barkod";
                    using (MySqlCommand cmd = new MySqlCommand(findKitapQuery, conn))
                    {
                        cmd.Parameters.AddWithValue("@Barkod", txtOduncBarkod.Text.Trim());
                        using (MySqlDataReader reader = cmd.ExecuteReader())
                        {
                            if (reader.Read())
                            {
                                kitapId = Convert.ToInt32(reader["Id"]);
                                kitapAdi = reader["KitapAdi"].ToString();
                                int stok = Convert.ToInt32(reader["Stok"]);
                                if (stok <= 0)
                                {
                                    MessageBox.Show("Bu kitaptan stokta kalmamış.", "Uyarı", MessageBoxButton.OK, MessageBoxImage.Warning);
                                    return;
                                }
                            }
                            else
                            {
                                MessageBox.Show("Bu barkoda ait kitap bulunamadı.", "Uyarı", MessageBoxButton.OK, MessageBoxImage.Warning);
                                return;
                            }
                        }
                    }

                    // Öğrenciyi bul
                    string uyeAdi = "";
                    string sinif = "";
                    string findUyeQuery = "SELECT AdSoyad, Sinif FROM Uyeler WHERE 1=0";

                    if (!string.IsNullOrWhiteSpace(txtOduncUyeBarkod.Text))
                    {
                        findUyeQuery = "SELECT AdSoyad, Sinif FROM Uyeler WHERE Barkod = @UyeBarkod";
                    }
                    else if (!string.IsNullOrWhiteSpace(txtOduncUyeOkulNo.Text))
                    {
                        findUyeQuery = "SELECT AdSoyad, Sinif FROM Uyeler WHERE OkulNo = @UyeOkulNo";
                    }

                    using (MySqlCommand cmd = new MySqlCommand(findUyeQuery, conn))
                    {
                        if (!string.IsNullOrWhiteSpace(txtOduncUyeBarkod.Text))
                        {
                            cmd.Parameters.AddWithValue("@UyeBarkod", txtOduncUyeBarkod.Text.Trim());
                        }
                        else if (!string.IsNullOrWhiteSpace(txtOduncUyeOkulNo.Text))
                        {
                            cmd.Parameters.AddWithValue("@UyeOkulNo", txtOduncUyeOkulNo.Text.Trim());
                        }

                        using (MySqlDataReader reader = cmd.ExecuteReader())
                        {
                            if (reader.Read())
                            {
                                uyeAdi = reader["AdSoyad"].ToString();
                                sinif = reader["Sinif"].ToString();
                            }
                            else
                            {
                                MessageBox.Show("Bu barkoda veya okul numarasına ait öğrenci bulunamadı.", "Uyarı", MessageBoxButton.OK, MessageBoxImage.Warning);
                                return;
                            }
                        }
                    }

                    // Onay iste
                    MessageBoxResult onay = MessageBox.Show($"Kitap: {kitapAdi}\nÖğrenci: {uyeAdi} ({sinif})\n\nBu kitabı ödünç vermek istiyor musunuz?", "Ödünç Verme Onayı", MessageBoxButton.YesNo, MessageBoxImage.Question);
                    if (onay != MessageBoxResult.Yes)
                    {
                        return;
                    }

                    // Insert
                    string insertQuery = "INSERT INTO OduncIslemleri (KitapId, UyeAdi, Sinif, VerilisTarihi, TeslimTarihi, Durum) VALUES (@KitapId, @UyeAdi, @Sinif, @VerilisTarihi, @TeslimTarihi, 'Ödünçte')";
                    using (MySqlCommand cmd = new MySqlCommand(insertQuery, conn))
                    {
                        cmd.Parameters.AddWithValue("@KitapId", kitapId);
                        cmd.Parameters.AddWithValue("@UyeAdi", uyeAdi);
                        cmd.Parameters.AddWithValue("@Sinif", sinif);
                        cmd.Parameters.AddWithValue("@VerilisTarihi", DateTime.Now);

                        DateTime teslimTarihi = dpTeslimTarihi.SelectedDate ?? DateTime.Now.AddDays(15);
                        if (dpTeslimTarihi.SelectedDate.HasValue)
                        {
                            teslimTarihi = teslimTarihi.Date.AddHours(23).AddMinutes(59).AddSeconds(59);
                        }
                        cmd.Parameters.AddWithValue("@TeslimTarihi", teslimTarihi);

                        cmd.ExecuteNonQuery();
                    }

                    // Stok düş
                    string updateStokQuery = "UPDATE Kitaplar SET Stok = Stok - 1 WHERE Id = @KitapId";
                    using (MySqlCommand cmd = new MySqlCommand(updateStokQuery, conn))
                    {
                        cmd.Parameters.AddWithValue("@KitapId", kitapId);
                        cmd.ExecuteNonQuery();
                    }
                    SistemLoguEkle("Admin", $"'{txtOduncBarkod.Text}' barkodlu kitap '{uyeAdi}' adlı üyeye ödünç verildi.");
                    MessageBox.Show("Kitap başarıyla ödünç verildi.", "Başarılı", MessageBoxButton.OK, MessageBoxImage.Information);
                }
                ModalKapat_Click(null, null);
                VerileriYukle();
            }
            catch (Exception ex)
            {
                MessageBox.Show("İşlem sırasında hata oluştu: " + ex.Message, "Hata", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void OduncDetay_Click(object sender, RoutedEventArgs e)
        {
            Button btn = sender as Button;
            KitapIslem secilenKayit = btn?.DataContext as KitapIslem;
            if (secilenKayit != null)
            {
                MessageBox.Show($"Kitap Adı: {secilenKayit.KitapAdi}\nÜye Adı: {secilenKayit.UyeAdi}\nSınıf: {secilenKayit.Sinif}\nİşlem Tarihi: {secilenKayit.IslemTarihi}\nDurum: {secilenKayit.Durum}", "Ödünç Detayı", MessageBoxButton.OK, MessageBoxImage.Information);
            }
        }

        private void OduncDuzenle_Click(object sender, RoutedEventArgs e)
        {
            Button btn = sender as Button;
            KitapIslem secilenKayit = btn?.DataContext as KitapIslem;
            if (secilenKayit != null)
            {
                gridModalOverlay.Visibility = Visibility.Visible;
                modalOduncDuzenle.Visibility = Visibility.Visible;

                txtDuzenleBarkod.Text = secilenKayit.Barkod;
                txtDuzenleUyeAdi.Text = secilenKayit.UyeAdi;
                txtDuzenleSinif.Text = secilenKayit.Sinif;

                try
                {
                    using (MySqlConnection conn = new MySqlConnection(BaglantiStringiOlustur()))
                    {
                        conn.Open();
                        string query = "SELECT TeslimTarihi, Durum FROM OduncIslemleri WHERE Id = @Id";
                        using (MySqlCommand cmd = new MySqlCommand(query, conn))
                        {
                            cmd.Parameters.AddWithValue("@Id", secilenKayit.Id);
                            using (MySqlDataReader reader = cmd.ExecuteReader())
                            {
                                if (reader.Read())
                                {
                                    if (reader["TeslimTarihi"] != DBNull.Value)
                                        dpDuzenleTeslimTarihi.SelectedDate = Convert.ToDateTime(reader["TeslimTarihi"]);

                                    string durum = reader["Durum"].ToString();
                                    foreach (ComboBoxItem item in cmbDuzenleDurum.Items)
                                    {
                                        if (item.Content.ToString() == durum)
                                        {
                                            cmbDuzenleDurum.SelectedItem = item;
                                            break;
                                        }
                                    }
                                }
                            }
                        }
                    }
                }
                catch { }

                if (btnDuzenleKaydet != null) btnDuzenleKaydet.Tag = secilenKayit.Id;
            }
        }

        private void OduncDuzenleKaydet_Click(object sender, RoutedEventArgs e)
        {
            if (btnDuzenleKaydet.Tag == null) return;

            int id = Convert.ToInt32(btnDuzenleKaydet.Tag);
            string yeniDurum = (cmbDuzenleDurum.SelectedItem as ComboBoxItem)?.Content.ToString();

            try
            {
                using (MySqlConnection conn = new MySqlConnection(BaglantiStringiOlustur()))
                {
                    conn.Open();

                    // Get old status to check if we need to update stock
                    string oldDurum = "";
                    int kitapId = 0;
                    string getOldQuery = "SELECT Durum, KitapId FROM OduncIslemleri WHERE Id = @Id";
                    using (MySqlCommand cmd = new MySqlCommand(getOldQuery, conn))
                    {
                        cmd.Parameters.AddWithValue("@Id", id);
                        using (MySqlDataReader reader = cmd.ExecuteReader())
                        {
                            if (reader.Read())
                            {
                                oldDurum = reader["Durum"].ToString();
                                kitapId = Convert.ToInt32(reader["KitapId"]);
                            }
                        }
                    }

                    string updateQuery = "UPDATE OduncIslemleri SET UyeAdi=@UyeAdi, Sinif=@Sinif, TeslimTarihi=@TeslimTarihi, Durum=@Durum WHERE Id=@Id";
                    using (MySqlCommand cmd = new MySqlCommand(updateQuery, conn))
                    {
                        cmd.Parameters.AddWithValue("@Id", id);
                        cmd.Parameters.AddWithValue("@UyeAdi", txtDuzenleUyeAdi.Text);
                        cmd.Parameters.AddWithValue("@Sinif", txtDuzenleSinif.Text);

                        DateTime teslimTarihi = dpDuzenleTeslimTarihi.SelectedDate ?? DateTime.Now.AddDays(15);
                        if (dpDuzenleTeslimTarihi.SelectedDate.HasValue)
                        {
                            teslimTarihi = teslimTarihi.Date.AddHours(23).AddMinutes(59).AddSeconds(59);
                        }
                        cmd.Parameters.AddWithValue("@TeslimTarihi", teslimTarihi);

                        cmd.Parameters.AddWithValue("@Durum", yeniDurum);
                        cmd.ExecuteNonQuery();
                    }

                    // Handle stock changes if status changed to/from 'Teslim Edildi'
                    if (oldDurum != "Teslim Edildi" && yeniDurum == "Teslim Edildi")
                    {
                        // Increase stock
                        string updateStokQuery = "UPDATE Kitaplar SET Stok = Stok + 1 WHERE Id = @KitapId";
                        using (MySqlCommand cmd = new MySqlCommand(updateStokQuery, conn))
                        {
                            cmd.Parameters.AddWithValue("@KitapId", kitapId);
                            cmd.ExecuteNonQuery();
                        }
                    }
                    else if (oldDurum == "Teslim Edildi" && yeniDurum != "Teslim Edildi")
                    {
                        // Decrease stock
                        string updateStokQuery = "UPDATE Kitaplar SET Stok = Stok - 1 WHERE Id = @KitapId";
                        using (MySqlCommand cmd = new MySqlCommand(updateStokQuery, conn))
                        {
                            cmd.Parameters.AddWithValue("@KitapId", kitapId);
                            cmd.ExecuteNonQuery();
                        }
                    }

                    SistemLoguEkle("Admin", $"ID: {id} olan ödünç işlemi güncellendi. Yeni Durum: {yeniDurum}");
                    MessageBox.Show("Ödünç işlemi başarıyla güncellendi.", "Başarılı", MessageBoxButton.OK, MessageBoxImage.Information);
                }
                ModalKapat_Click(null, null);
                VerileriYukle();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Güncelleme sırasında hata oluştu: " + ex.Message, "Hata", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void cmbDuzenleDurum_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (cmbDuzenleDurum.SelectedItem is ComboBoxItem selectedItem && dpDuzenleTeslimTarihi != null)
            {
                string durum = selectedItem.Content.ToString();
                if (durum == "Teslim Edildi")
                {
                    MaterialDesignThemes.Wpf.HintAssist.SetHint(dpDuzenleTeslimTarihi, "Teslim Edildiği Tarih");
                }
                else
                {
                    MaterialDesignThemes.Wpf.HintAssist.SetHint(dpDuzenleTeslimTarihi, "Teslim Edilmesi Gereken Tarih");
                }
            }
        }

        private void OduncDuzenleKaldir_Click(object sender, RoutedEventArgs e)
        {
            if (btnDuzenleKaydet.Tag == null) return;

            if (chkOnayIste.IsChecked == true)
            {
                MessageBoxResult cevap = MessageBox.Show("Bu ödünç işlemini silmek istediğinize emin misiniz?", "Silme Onayı", MessageBoxButton.YesNo, MessageBoxImage.Warning);
                if (cevap != MessageBoxResult.Yes) return;
            }

            int id = Convert.ToInt32(btnDuzenleKaydet.Tag);
            try
            {
                using (MySqlConnection conn = new MySqlConnection(BaglantiStringiOlustur()))
                {
                    conn.Open();

                    // Get old status and barcode to check if we need to update stock
                    string oldDurum = "";
                    int kitapId = 0;
                    string getOldQuery = "SELECT Durum, KitapId FROM OduncIslemleri WHERE Id = @Id";
                    using (MySqlCommand cmd = new MySqlCommand(getOldQuery, conn))
                    {
                        cmd.Parameters.AddWithValue("@Id", id);
                        using (MySqlDataReader reader = cmd.ExecuteReader())
                        {
                            if (reader.Read())
                            {
                                oldDurum = reader["Durum"].ToString();
                                kitapId = Convert.ToInt32(reader["KitapId"]);
                            }
                        }
                    }

                    // If the book was not returned, we need to add it back to stock
                    if (oldDurum != "Teslim Edildi")
                    {
                        string updateStokQuery = "UPDATE Kitaplar SET Stok = Stok + 1 WHERE Id = @KitapId";
                        using (MySqlCommand cmd = new MySqlCommand(updateStokQuery, conn))
                        {
                            cmd.Parameters.AddWithValue("@KitapId", kitapId);
                            cmd.ExecuteNonQuery();
                        }
                    }

                    string query = "DELETE FROM OduncIslemleri WHERE Id = @Id";
                    using (MySqlCommand cmd = new MySqlCommand(query, conn))
                    {
                        cmd.Parameters.AddWithValue("@Id", id);
                        cmd.ExecuteNonQuery();
                    }
                    SistemLoguEkle("Admin", $"ID: {id} olan ödünç işlemi silindi.");
                }
                MessageBox.Show("Kayıt başarıyla silindi.", "Başarılı", MessageBoxButton.OK, MessageBoxImage.Information);
                ModalKapat_Click(null, null);
                VerileriYukle();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Silme hatası: " + ex.Message, "Hata", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void TeslimAl_Direct_Click(object sender, RoutedEventArgs e)
        {
            Button btn = sender as Button;
            KitapIslem secilenKayit = btn?.DataContext as KitapIslem;
            if (secilenKayit != null)
            {
                try
                {
                    using (MySqlConnection conn = new MySqlConnection(BaglantiStringiOlustur()))
                    {
                        conn.Open();
                        string updateQuery = "UPDATE OduncIslemleri SET Durum = 'Teslim Edildi', TeslimTarihi = @TeslimTarihi WHERE Id = @Id";
                        using (MySqlCommand cmd = new MySqlCommand(updateQuery, conn))
                        {
                            cmd.Parameters.AddWithValue("@Id", secilenKayit.Id);
                            cmd.Parameters.AddWithValue("@TeslimTarihi", DateTime.Now);
                            cmd.ExecuteNonQuery();
                        }

                        string updateStokQuery = "UPDATE Kitaplar SET Stok = Stok + 1 WHERE Barkod = @Barkod";
                        using (MySqlCommand cmd = new MySqlCommand(updateStokQuery, conn))
                        {
                            cmd.Parameters.AddWithValue("@Barkod", secilenKayit.Barkod);
                            cmd.ExecuteNonQuery();
                        }
                        SistemLoguEkle("Admin", $"'{secilenKayit.Barkod}' barkodlu kitap teslim alındı.");
                    }
                    MessageBox.Show(secilenKayit.KitapAdi + " başarıyla teslim alındı.", "İşlem Başarılı", MessageBoxButton.OK, MessageBoxImage.Information);
                    VerileriYukle();
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Teslim alınırken hata oluştu: " + ex.Message, "Hata", MessageBoxButton.OK, MessageBoxImage.Error);
                }
            }
        }

        private void Uzat_Direct_Click(object sender, RoutedEventArgs e)
        {
            Button btn = sender as Button;
            KitapIslem secilenKayit = btn?.DataContext as KitapIslem;
            if (secilenKayit != null)
            {
                try
                {
                    using (MySqlConnection conn = new MySqlConnection(BaglantiStringiOlustur()))
                    {
                        conn.Open();
                        string updateQuery = "UPDATE OduncIslemleri SET TeslimTarihi = DATE_ADD(TeslimTarihi, INTERVAL 15 DAY) WHERE Id = @Id";
                        using (MySqlCommand cmd = new MySqlCommand(updateQuery, conn))
                        {
                            cmd.Parameters.AddWithValue("@Id", secilenKayit.Id);
                            cmd.ExecuteNonQuery();
                        }
                    }
                    MessageBox.Show(secilenKayit.KitapAdi + " için süre 15 gün uzatıldı.", "İşlem Başarılı", MessageBoxButton.OK, MessageBoxImage.Information);
                    VerileriYukle();
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Süre uzatılırken hata oluştu: " + ex.Message, "Hata", MessageBoxButton.OK, MessageBoxImage.Error);
                }
            }
        }

        private void TeslimAlKaydet_Click(object sender, RoutedEventArgs e)
        {
            if (string.IsNullOrWhiteSpace(txtTeslimBarkod.Text) || (string.IsNullOrWhiteSpace(txtTeslimUyeBarkod.Text) && string.IsNullOrWhiteSpace(txtTeslimUyeOkulNo.Text)))
            {
                MessageBox.Show("Lütfen Kitap Barkodu ve Öğrenci Barkodu veya Okul No alanlarından birini doldurun.", "Uyarı", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            try
            {
                using (MySqlConnection conn = new MySqlConnection(BaglantiStringiOlustur()))
                {
                    conn.Open();

                    // Find active loan
                    int oduncId = 0;
                    int kitapId = 0;
                    string uyeAdi = "";

                    string findQuery = "SELECT o.Id, o.KitapId, o.UyeAdi FROM OduncIslemleri o JOIN Kitaplar k ON o.KitapId = k.Id WHERE o.Durum != 'Teslim Edildi' AND k.Barkod = @Barkod";

                    // Eğer öğrenci bilgisi girildiyse sorguyu daralt
                    if (txtTeslimUyeBarkod != null && txtTeslimUyeOkulNo != null && (!string.IsNullOrWhiteSpace(txtTeslimUyeBarkod.Text) || !string.IsNullOrWhiteSpace(txtTeslimUyeOkulNo.Text)))
                    {
                        findQuery += " AND o.UyeAdi IN (SELECT AdSoyad FROM Uyeler WHERE ";
                        if (!string.IsNullOrWhiteSpace(txtTeslimUyeBarkod.Text))
                        {
                            findQuery += "Barkod = @UyeBarkod)";
                        }
                        else
                        {
                            findQuery += "OkulNo = @UyeOkulNo)";
                        }
                    }

                    findQuery += " LIMIT 1";

                    using (MySqlCommand cmd = new MySqlCommand(findQuery, conn))
                    {
                        cmd.Parameters.AddWithValue("@Barkod", txtTeslimBarkod.Text.Trim());
                        if (txtTeslimUyeBarkod != null && !string.IsNullOrWhiteSpace(txtTeslimUyeBarkod.Text))
                        {
                            cmd.Parameters.AddWithValue("@UyeBarkod", txtTeslimUyeBarkod.Text.Trim());
                        }
                        else if (txtTeslimUyeOkulNo != null && !string.IsNullOrWhiteSpace(txtTeslimUyeOkulNo.Text))
                        {
                            cmd.Parameters.AddWithValue("@UyeOkulNo", txtTeslimUyeOkulNo.Text.Trim());
                        }

                        using (MySqlDataReader reader = cmd.ExecuteReader())
                        {
                            if (reader.Read())
                            {
                                oduncId = Convert.ToInt32(reader["Id"]);
                                kitapId = Convert.ToInt32(reader["KitapId"]);
                                uyeAdi = reader["UyeAdi"].ToString();
                            }
                        }
                    }

                    if (oduncId == 0)
                    {
                        MessageBox.Show("Bu bilgilere ait aktif bir ödünç işlemi bulunamadı.", "Uyarı", MessageBoxButton.OK, MessageBoxImage.Warning);
                        return;
                    }

                    // Update loan
                    string updateQuery = "UPDATE OduncIslemleri SET Durum = 'Teslim Edildi', TeslimTarihi = @TeslimTarihi WHERE Id = @Id";
                    using (MySqlCommand cmd = new MySqlCommand(updateQuery, conn))
                    {
                        cmd.Parameters.AddWithValue("@Id", oduncId);
                        cmd.Parameters.AddWithValue("@TeslimTarihi", DateTime.Now);
                        cmd.ExecuteNonQuery();
                    }

                    // Update stock
                    string updateStokQuery = "UPDATE Kitaplar SET Stok = Stok + 1 WHERE Id = @KitapId";
                    using (MySqlCommand cmd = new MySqlCommand(updateStokQuery, conn))
                    {
                        cmd.Parameters.AddWithValue("@KitapId", kitapId);
                        cmd.ExecuteNonQuery();
                    }
                    SistemLoguEkle("Admin", $"'{txtTeslimBarkod.Text.Trim()}' barkodlu kitap '{uyeAdi}' adlı üyeden teslim alındı.");
                }
                MessageBox.Show("Kitap başarıyla teslim alındı.", "Başarılı", MessageBoxButton.OK, MessageBoxImage.Information);
                ModalKapat_Click(null, null);
                VerileriYukle();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Teslim alınırken hata oluştu: " + ex.Message, "Hata", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void OduncFiltrele_Click(object sender, RoutedEventArgs e)
        {
            VerileriYukle();
        }

        private void OduncFiltrele_Changed(object sender, EventArgs e)
        {
            VerileriYukle();
        }

        private void VerileriYukle()
        {
            if (!isSifreGirildi && !isIlkGirisYapildi)
            {
                if (dgIslemler != null) dgIslemler.ItemsSource = null;
                return;
            }

            List<KitapIslem> islemler = new List<KitapIslem>();
            try
            {
                using (MySqlConnection conn = new MySqlConnection(BaglantiStringiOlustur()))
                {
                    conn.Open();

                    // Tarihi geçmiş ödünçleri otomatik olarak 'Gecikmiş' yap
                    string updateGecikQuery = "UPDATE OduncIslemleri SET Durum = 'Gecikmiş' WHERE Durum = 'Ödünçte' AND TeslimTarihi < @Now";
                    using (MySqlCommand updateGecikCmd = new MySqlCommand(updateGecikQuery, conn))
                    {
                        updateGecikCmd.Parameters.AddWithValue("@Now", DateTime.Now);
                        updateGecikCmd.ExecuteNonQuery();
                    }

                    string query = @"
                        SELECT o.Id, o.VerilisTarihi, o.TeslimTarihi, k.Barkod, k.KitapAdi, o.UyeAdi, u.OkulNo, o.Sinif, o.Durum 
                        FROM OduncIslemleri o 
                        JOIN Kitaplar k ON o.KitapId = k.Id 
                        LEFT JOIN Uyeler u ON o.UyeAdi = u.AdSoyad WHERE 1=1";

                    if (isGecikenlerFiltresiAktif)
                    {
                        query += " AND o.Durum = 'Gecikmiş'";
                    }

                    if (txtOduncKitapAra != null && !string.IsNullOrWhiteSpace(txtOduncKitapAra.Text))
                    {
                        query += " AND k.KitapAdi LIKE @kitapAra";
                    }
                    if (txtOduncUyeAra != null && !string.IsNullOrWhiteSpace(txtOduncUyeAra.Text))
                    {
                        query += " AND o.UyeAdi LIKE @uyeAra";
                    }
                    if (dpOduncIslemTarihi != null && dpOduncIslemTarihi.SelectedDate.HasValue)
                    {
                        query += " AND o.VerilisTarihi >= @islemTarihiBas AND o.VerilisTarihi <= @islemTarihiBit";
                    }

                    using (MySqlCommand cmd = new MySqlCommand(query, conn))
                    {
                        if (txtOduncKitapAra != null && !string.IsNullOrWhiteSpace(txtOduncKitapAra.Text))
                        {
                            cmd.Parameters.AddWithValue("@kitapAra", "%" + txtOduncKitapAra.Text + "%");
                        }
                        if (txtOduncUyeAra != null && !string.IsNullOrWhiteSpace(txtOduncUyeAra.Text))
                        {
                            cmd.Parameters.AddWithValue("@uyeAra", "%" + txtOduncUyeAra.Text + "%");
                        }
                        if (dpOduncIslemTarihi != null && dpOduncIslemTarihi.SelectedDate.HasValue)
                        {
                            cmd.Parameters.AddWithValue("@islemTarihiBas", dpOduncIslemTarihi.SelectedDate.Value.Date);
                            cmd.Parameters.AddWithValue("@islemTarihiBit", dpOduncIslemTarihi.SelectedDate.Value.Date.AddDays(1).AddTicks(-1));
                        }

                        using (MySqlDataReader reader = cmd.ExecuteReader())
                        {
                            while (reader.Read())
                            {
                                string durum = reader["Durum"].ToString();
                                string renkKod = "#4CAF50";
                                string aksiyon = "Teslim Al";

                                if (durum == "Ödünçte") { renkKod = "#2196F3"; aksiyon = "Uzat"; }
                                else if (durum == "Gecikmiş") { renkKod = "#E53935"; aksiyon = "İşlem Yap"; }
                                else if (durum == "Kayıp Bildirildi") { renkKod = "#FF9800"; aksiyon = "Onayla"; }

                                islemler.Add(new KitapIslem
                                {
                                    Id = Convert.ToInt32(reader["Id"]),
                                    IslemTarihi = Convert.ToDateTime(reader["VerilisTarihi"]).ToString("dd.MM.yyyy HH:mm"),
                                    TeslimTarihi = reader["TeslimTarihi"] != DBNull.Value ? Convert.ToDateTime(reader["TeslimTarihi"]).ToString("dd.MM.yyyy HH:mm") : "-",
                                    Barkod = reader["Barkod"].ToString(),
                                    KitapAdi = reader["KitapAdi"].ToString(),
                                    UyeAdi = reader["UyeAdi"].ToString(),
                                    OkulNo = reader["OkulNo"] != DBNull.Value ? reader["OkulNo"].ToString() : "",
                                    Sinif = reader["Sinif"].ToString(),
                                    Durum = durum,
                                    DurumRenkKod = renkKod,
                                    AksiyonMetni = aksiyon
                                });
                            }
                        }
                    }
                }
            }
            catch (Exception)
            {
                // Veritabanı bağlantısı yoksa liste boş kalır
            }

            if (dgIslemler != null)
            {
                dgIslemler.ItemsSource = islemler;
            }
            if (txtToplamOdunc != null)
            {
                txtToplamOdunc.Text = islemler.Count.ToString();
            }
        }

        // Bu kod listeden silme islemi yapan butondur kaldir der
        // Tablodaki Silme Islemi
        public void Sil_Click(object sender, RoutedEventArgs e)
        {
            // Silinecek elemani bul
            Button btn = sender as Button;
            if (btn == null) return;

            KitapIslem secilenKayit = btn.DataContext as KitapIslem;

            if (secilenKayit != null)
            {
                if (chkOnayIste.IsChecked == true)
                {
                    MessageBoxResult cevap = MessageBox.Show($"{secilenKayit.KitapAdi} adlı kitabın ödünç işlemini silmek istediğinize emin misiniz?", "Silme Onayı", MessageBoxButton.YesNo, MessageBoxImage.Warning);
                    if (cevap != MessageBoxResult.Yes) return;
                }

                try
                {
                    using (MySqlConnection conn = new MySqlConnection(BaglantiStringiOlustur()))
                    {
                        conn.Open();

                        // If the book was not returned, we need to add it back to stock
                        if (secilenKayit.Durum != "Teslim Edildi")
                        {
                            string updateStokQuery = "UPDATE Kitaplar SET Stok = Stok + 1 WHERE Barkod = @Barkod";
                            using (MySqlCommand cmd = new MySqlCommand(updateStokQuery, conn))
                            {
                                cmd.Parameters.AddWithValue("@Barkod", secilenKayit.Barkod);
                                cmd.ExecuteNonQuery();
                            }
                        }

                        string query = "DELETE FROM OduncIslemleri WHERE Id = @Id";
                        using (MySqlCommand cmd = new MySqlCommand(query, conn))
                        {
                            cmd.Parameters.AddWithValue("@Id", secilenKayit.Id);
                            cmd.ExecuteNonQuery();
                        }
                        SistemLoguEkle("Admin", $"ID: {secilenKayit.Id} olan ödünç işlemi silindi.");
                    }
                    MessageBox.Show("Kayıt başarıyla silindi.", "Başarılı", MessageBoxButton.OK, MessageBoxImage.Information);
                    VerileriYukle();
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Silme hatası: " + ex.Message, "Hata", MessageBoxButton.OK, MessageBoxImage.Error);
                }
            }
        }

        private void TopluSil_Click(object sender, RoutedEventArgs e)
        {
            gridModalOverlay.Visibility = Visibility.Visible;
            if (modalTopluSil != null) modalTopluSil.Visibility = Visibility.Visible;
        }

        private void TopluSilOnayla_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                using (MySqlConnection conn = new MySqlConnection(BaglantiStringiOlustur()))
                {
                    conn.Open();
                    string query = "";
                    string logMesaji = "";

                    if (rbSadeceTeslimEdilenler != null && rbSadeceTeslimEdilenler.IsChecked == true)
                    {
                        query = "DELETE FROM OduncIslemleri WHERE Durum = 'Teslim Edildi'";
                        logMesaji = "Teslim edilmiş tüm ödünç kayıtları topluca silindi.";
                    }
                    else if (rbTumKayitlar != null && rbTumKayitlar.IsChecked == true)
                    {
                        // Tüm kayıtları silmeden önce teslim edilmemiş kitapların stoklarını geri ekle
                        string stokQuery = "SELECT KitapId FROM OduncIslemleri WHERE Durum != 'Teslim Edildi'";
                        using (MySqlCommand stokCmd = new MySqlCommand(stokQuery, conn))
                        {
                            using (MySqlDataReader reader = stokCmd.ExecuteReader())
                            {
                                List<int> kitapIds = new List<int>();
                                while (reader.Read())
                                {
                                    kitapIds.Add(Convert.ToInt32(reader["KitapId"]));
                                }
                                reader.Dispose(); // Reader'ı kapat ki yeni komut çalıştırabilelim

                                foreach (int kId in kitapIds)
                                {
                                    string updateStok = "UPDATE Kitaplar SET Stok = Stok + 1 WHERE Id = @KId";
                                    using (MySqlCommand updateCmd = new MySqlCommand(updateStok, conn))
                                    {
                                        updateCmd.Parameters.AddWithValue("@KId", kId);
                                        updateCmd.ExecuteNonQuery();
                                    }
                                }
                            }
                        }

                        query = "DELETE FROM OduncIslemleri";
                        logMesaji = "Tüm ödünç kayıtları topluca silindi.";
                    }

                    if (!string.IsNullOrEmpty(query))
                    {
                        using (MySqlCommand cmd = new MySqlCommand(query, conn))
                        {
                            int silinenSayisi = cmd.ExecuteNonQuery();
                            SistemLoguEkle("Admin", logMesaji);
                            MessageBox.Show($"{silinenSayisi} adet kayıt başarıyla silindi.", "İşlem Başarılı", MessageBoxButton.OK, MessageBoxImage.Information);
                        }
                    }
                }
                ModalKapat_Click(null, null);
                VerileriYukle();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Toplu silme işlemi sırasında hata oluştu: " + ex.Message, "Hata", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void dgIslemler_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {

        }

        // Kitap Yönetimi Event Handlers
        private void YeniKitapEkle_Click(object sender, RoutedEventArgs e)
        {
            gridModalOverlay.Visibility = Visibility.Visible;
            modalKitap.Visibility = Visibility.Visible;
            txtModalKitapBaslik.Text = "Yeni Kitap Ekle";
            btnKitapKaydet.Tag = "Ekle";
            txtYeniBarkod.Clear();
            txtYeniKitapAdi.Clear();
            txtYeniYazar.Clear();
            cmbYeniKategori.SelectedIndex = -1;
            txtYeniStok.Clear();
        }

        private void YeniKategoriEkle_Click(object sender, RoutedEventArgs e)
        {
            modalKitap.Visibility = Visibility.Collapsed;
            modalKategori.Visibility = Visibility.Visible;
            txtYeniKategoriAdi.Clear();
        }

        private void KategoriKaydet_Click(object sender, RoutedEventArgs e)
        {
            if (!string.IsNullOrWhiteSpace(txtYeniKategoriAdi.Text))
            {
                ComboBoxItem newItem = new ComboBoxItem { Content = txtYeniKategoriAdi.Text };
                cmbYeniKategori.Items.Add(newItem);
                cmbKategoriFiltre.Items.Add(new ComboBoxItem { Content = txtYeniKategoriAdi.Text });
                cmbYeniKategori.SelectedItem = newItem;
            }
            modalKategori.Visibility = Visibility.Collapsed;
            modalKitap.Visibility = Visibility.Visible;
        }

        private void KategoriSil_Click(object sender, RoutedEventArgs e)
        {
            if (cmbYeniKategori.SelectedItem is ComboBoxItem selectedItem)
            {
                var result = MessageBox.Show($"'{selectedItem.Content}' kategorisini silmek istediğinize emin misiniz?", "Kategori Sil", MessageBoxButton.YesNo, MessageBoxImage.Question);
                if (result == MessageBoxResult.Yes)
                {
                    string categoryContent = selectedItem.Content.ToString();

                    // cmbYeniKategori'den kaldır
                    cmbYeniKategori.Items.Remove(selectedItem);

                    // cmbKategoriFiltre'den kaldır
                    ComboBoxItem itemToRemoveFilter = null;
                    foreach (ComboBoxItem item in cmbKategoriFiltre.Items)
                    {
                        if (item.Content.ToString() == categoryContent)
                        {
                            itemToRemoveFilter = item;
                            break;
                        }
                    }

                    if (itemToRemoveFilter != null)
                    {
                        cmbKategoriFiltre.Items.Remove(itemToRemoveFilter);
                    }

                    cmbYeniKategori.SelectedIndex = -1;
                }
            }
            else
            {
                MessageBox.Show("Lütfen silmek istediğiniz kategoriyi seçiniz.", "Uyarı", MessageBoxButton.OK, MessageBoxImage.Warning);
            }
        }

        private void txtYeniBarkod_KeyDown(object sender, System.Windows.Input.KeyEventArgs e)
        {
            if (e.Key == System.Windows.Input.Key.Enter)
            {
                if (!string.IsNullOrWhiteSpace(txtYeniKitapAdi.Text))
                {
                    KitapKaydet_Click(sender, new RoutedEventArgs());
                }
                else
                {
                    InternettenKitapBul_Click(sender, new RoutedEventArgs());
                }
                e.Handled = true;
            }
        }

        private void SadeceSayi_PreviewTextInput(object sender, System.Windows.Input.TextCompositionEventArgs e)
        {
            e.Handled = !int.TryParse(e.Text, out _);
        }

        private async void InternettenKitapBul_Click(object sender, RoutedEventArgs e)
        {
            string isbn = txtYeniBarkod.Text.Trim();
            if (string.IsNullOrEmpty(isbn))
            {
                MessageBox.Show("Lütfen önce barkod (ISBN) veya kitap adı giriniz.", "Uyarı", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            Button btn = sender as Button;
            if (btn != null) btn.IsEnabled = false;

            try
            {
                // .NET Framework 4.7.2'de TLS 1.2 varsayılan değil — modern siteler TLS 1.2 gerektirir
                System.Net.ServicePointManager.SecurityProtocol =
                    System.Net.SecurityProtocolType.Tls12 | System.Net.SecurityProtocolType.Tls11 | System.Net.SecurityProtocolType.Tls;

                bool found = false;
                string title = null, author = null, category = null;
                string bulunanIsbn = null;
                var hatalar = new System.Collections.Generic.List<string>();

                // ISBN mi yoksa kitap adı mı girilmiş kontrol et
                string temiz = isbn.Replace("-", "").Replace(" ", "");
                bool isIsbn = temiz.Length >= 10 && temiz.Length <= 13 && temiz.All(c => char.IsDigit(c));

                // 1) KitapYurdu Autocomplete API (JS gerektirmez, JSON döner)
                if (!found)
                {
                    try
                    {
                        string kyAutoTerm = isIsbn ? temiz : Uri.EscapeDataString(isbn);
                        string[] kyAutoUrls = new string[]
                        {
                            "https://www.kitapyurdu.com/index.php?route=product/product/autocomplete&filter_name=" + kyAutoTerm,
                            "https://www.kitapyurdu.com/index.php?route=journal3/search/autocomplete&search=" + kyAutoTerm,
                        };
                        foreach (string kyAutoUrl in kyAutoUrls)
                        {
                            if (found) break;
                            try
                            {
                                var kyReqAuto = (System.Net.HttpWebRequest)System.Net.WebRequest.Create(kyAutoUrl);
                                kyReqAuto.Method = "GET";
                                kyReqAuto.UserAgent = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36";
                                kyReqAuto.Accept = "application/json, text/javascript, */*; q=0.01";
                                kyReqAuto.Headers.Add("Accept-Language", "tr-TR,tr;q=0.9,en-US;q=0.8,en;q=0.7");
                                kyReqAuto.Headers.Add("X-Requested-With", "XMLHttpRequest");
                                kyReqAuto.AutomaticDecompression = System.Net.DecompressionMethods.GZip | System.Net.DecompressionMethods.Deflate;
                                kyReqAuto.Referer = "https://www.kitapyurdu.com/";
                                kyReqAuto.Timeout = 10000;

                                string kyAutoResp;
                                using (var resp = (System.Net.HttpWebResponse)await kyReqAuto.GetResponseAsync())
                                using (var reader = new StreamReader(resp.GetResponseStream(), System.Text.Encoding.UTF8))
                                    kyAutoResp = await reader.ReadToEndAsync();

                                if (!string.IsNullOrEmpty(kyAutoResp) && (kyAutoResp.TrimStart().StartsWith("[") || kyAutoResp.TrimStart().StartsWith("{")))
                                {
                                    kyAutoResp = System.Text.RegularExpressions.Regex.Replace(kyAutoResp, @"\\u([0-9a-fA-F]{4})",
                                        m => ((char)int.Parse(m.Groups[1].Value, System.Globalization.NumberStyles.HexNumber)).ToString());

                                    var kyNameMatch = System.Text.RegularExpressions.Regex.Match(kyAutoResp, @"""name""\s*:\s*""([^""]+)""");
                                    if (kyNameMatch.Success)
                                    {
                                        string rawName = System.Net.WebUtility.HtmlDecode(kyNameMatch.Groups[1].Value).Trim();
                                        rawName = System.Text.RegularExpressions.Regex.Replace(rawName, @"<[^>]+>", "").Trim();
                                        if (rawName.Length > 2)
                                        {
                                            title = rawName;
                                            found = true;
                                            var kyHrefMatch = System.Text.RegularExpressions.Regex.Match(kyAutoResp, @"""(?:href|url|link)""\s*:\s*""([^""]+kitapyurdu[^""]+)""");
                                            if (kyHrefMatch.Success && author == null)
                                            {
                                                try
                                                {
                                                    string detUrl = kyHrefMatch.Groups[1].Value.Replace("\\/", "/");
                                                    var kyReqDet = (System.Net.HttpWebRequest)System.Net.WebRequest.Create(detUrl);
                                                    kyReqDet.UserAgent = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36";
                                                    kyReqDet.AutomaticDecompression = System.Net.DecompressionMethods.GZip | System.Net.DecompressionMethods.Deflate;
                                                    kyReqDet.Timeout = 15000;
                                                    using (var dResp = (System.Net.HttpWebResponse)await kyReqDet.GetResponseAsync())
                                                    using (var dReader = new StreamReader(dResp.GetResponseStream(), System.Text.Encoding.UTF8))
                                                    {
                                                        string dHtml = await dReader.ReadToEndAsync();
                                                        var kyA = System.Text.RegularExpressions.Regex.Match(dHtml, @"pr_producers__manufacturer.*?<a[^>]*>\s*([^<]+)", System.Text.RegularExpressions.RegexOptions.Singleline);
                                                        if (!kyA.Success)
                                                            kyA = System.Text.RegularExpressions.Regex.Match(dHtml, @"""author""[^}]*?""name""\s*:\s*""([^""]+)""", System.Text.RegularExpressions.RegexOptions.Singleline);
                                                        if (kyA.Success)
                                                            author = System.Net.WebUtility.HtmlDecode(kyA.Groups[1].Value).Trim();
                                                    }
                                                }
                                                catch { }
                                            }
                                        }
                                    }
                                }
                            }
                            catch { }
                        }
                        if (!found)
                            hatalar.Add("KitapYurdu API: Autocomplete'te sonuç bulunamadı.");
                    }
                    catch (Exception exKyAuto) { hatalar.Add("KitapYurdu API: " + exKyAuto.Message); }
                }

                // 2) KitapYurdu Arama Sayfası (fallback)
                if (!found)
                {
                    try
                    {
                        string kySearchTerm = isIsbn ? temiz : Uri.EscapeDataString(isbn);
                        string kyUrl = "https://www.kitapyurdu.com/index.php?route=product/search&filter_name=" + kySearchTerm;
                        var kyCookies = new System.Net.CookieContainer();

                        // Googlebot UA: e-ticaret siteleri SEO icin sunucu tarafinda HTML render eder
                        var kyReq = (System.Net.HttpWebRequest)System.Net.WebRequest.Create(kyUrl);
                        kyReq.Method = "GET";
                        kyReq.UserAgent = "Mozilla/5.0 (compatible; Googlebot/2.1; +http://www.google.com/bot.html)";
                        kyReq.Accept = "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8";
                        kyReq.AutomaticDecompression = System.Net.DecompressionMethods.GZip | System.Net.DecompressionMethods.Deflate;
                        kyReq.AllowAutoRedirect = true;
                        kyReq.MaximumAutomaticRedirections = 10;
                        kyReq.CookieContainer = kyCookies;
                        kyReq.Timeout = 15000;

                        string kyHtml;
                        string kyFinalUrl;
                        using (var kyResp = (System.Net.HttpWebResponse)await kyReq.GetResponseAsync())
                        {
                            kyFinalUrl = kyResp.ResponseUri.ToString();
                            using (var kyReader = new StreamReader(kyResp.GetResponseStream(), System.Text.Encoding.UTF8))
                                kyHtml = await kyReader.ReadToEndAsync();
                        }

                        // Ürün detay sayfasına yönlendirildiyse direkt oku
                        bool kyIsProductPage = kyFinalUrl.Contains("/kitap/") || kyFinalUrl.Contains("product/product");

                        // Arama sayfasındaysa ilk ürün linkini bul ve takip et
                        if (!kyIsProductPage)
                        {
                            // KitapYurdu arama sonuçlarında ürün linkleri (geniş arama - JS render sorununa karşı)
                            System.Text.RegularExpressions.Match kyProductLink = System.Text.RegularExpressions.Match.Empty;
                            string[] kyLinkPatterns = new string[]
                            {
                                @"href=""(https?://www\.kitapyurdu\.com/kitap/[^""]+)""",
                                @"href=""(/kitap/[^""]+)""",
                                @"data-url=""(/kitap/[^""]+)""",
                                @"data-url=""(https?://www\.kitapyurdu\.com/kitap/[^""]+)""",
                                @"class=""pr-img-link""[^>]*href=""([^""]+)""",
                                @"href=""([^""]*-p-\d+[^""]*)""",
                                @"""(/kitap/[^""]+\.html)""",
                                @"'(/kitap/[^']+\.html)'",
                            };
                            foreach (string kyPat in kyLinkPatterns)
                            {
                                kyProductLink = System.Text.RegularExpressions.Regex.Match(kyHtml, kyPat, System.Text.RegularExpressions.RegexOptions.IgnoreCase);
                                if (kyProductLink.Success) break;
                            }

                            if (kyProductLink.Success)
                            {
                                string productUrl = kyProductLink.Groups[1].Value;
                                if (productUrl.StartsWith("/"))
                                    productUrl = "https://www.kitapyurdu.com" + productUrl;

                                var kyReq2 = (System.Net.HttpWebRequest)System.Net.WebRequest.Create(productUrl);
                                kyReq2.Method = "GET";
                                kyReq2.UserAgent = "Mozilla/5.0 (compatible; Googlebot/2.1; +http://www.google.com/bot.html)";
                                kyReq2.Accept = "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8";
                                kyReq2.AutomaticDecompression = System.Net.DecompressionMethods.GZip | System.Net.DecompressionMethods.Deflate;
                                kyReq2.AllowAutoRedirect = true;
                                kyReq2.CookieContainer = kyCookies;
                                kyReq2.Timeout = 15000;

                                using (var kyResp2 = (System.Net.HttpWebResponse)await kyReq2.GetResponseAsync())
                                using (var kyReader2 = new StreamReader(kyResp2.GetResponseStream(), System.Text.Encoding.UTF8))
                                {
                                    kyHtml = await kyReader2.ReadToEndAsync();
                                    kyIsProductPage = true;
                                }
                            }
                            else
                            {
                                // Ürün linki bulunamadı - HTML'den ürün verisi dogrudan ara
                                string[] kyNamePatterns = new string[]
                                {
                                    @"class=""[^""]*(?:product[_-]?name|pr[_-]?name|name)[^""]*""[^>]*>\s*<a[^>]*>\s*([^<]+)",
                                    @"<a[^>]+href=""[^""]*(?:/kitap/|product_id)[^""]*""[^>]*title=""([^""]+)""",
                                    @"itemprop=""name""[^>]*content=""([^""]+)""",
                                    @"itemprop=""name""[^>]*>\s*([^<]+)",
                                    @"data-name=""([^""]{3,})""",
                                    @"<h[2-4][^>]*>\s*<a[^>]+href=""[^""]*(?:kitap|product)[^""]*""[^>]*>\s*([^<]+)",
                                    @"class=""[^""]*pr[_-]?(?:header|title|heading)[^""]*""[^>]*>\s*([^<]+)",
                                    @"<img[^>]+alt=""([^""]{5,})""[^>]+src=""[^""]*kitapyurdu\.com/userfiles",
                                };
                                foreach (string kyNp in kyNamePatterns)
                                {
                                    if (found) break;
                                    try
                                    {
                                        var kyNm = System.Text.RegularExpressions.Regex.Match(kyHtml, kyNp,
                                            System.Text.RegularExpressions.RegexOptions.Singleline | System.Text.RegularExpressions.RegexOptions.IgnoreCase);
                                        if (kyNm.Success)
                                        {
                                            string rawName = System.Net.WebUtility.HtmlDecode(kyNm.Groups[1].Value).Trim();
                                            rawName = System.Text.RegularExpressions.Regex.Replace(rawName, @"<[^>]+>", "").Trim();
                                            if (rawName.Length > 2
                                                && rawName.IndexOf("kitapyurdu", StringComparison.OrdinalIgnoreCase) < 0
                                                && !rawName.StartsWith("Ara", StringComparison.OrdinalIgnoreCase)
                                                && rawName.IndexOf("Arama Sonuç", StringComparison.OrdinalIgnoreCase) < 0)
                                            {
                                                title = rawName;
                                                found = true;
                                            }
                                        }
                                    }
                                    catch { }
                                }

                                // Inline script'lerde ürün verisi ara
                                if (!found)
                                {
                                    var kyScriptBlocks = System.Text.RegularExpressions.Regex.Matches(kyHtml,
                                        @"<script[^>]*>([\s\S]*?)</script>",
                                        System.Text.RegularExpressions.RegexOptions.IgnoreCase);
                                    foreach (System.Text.RegularExpressions.Match sb in kyScriptBlocks)
                                    {
                                        string sc = sb.Groups[1].Value;
                                        if (sc.IndexOf(temiz, StringComparison.Ordinal) >= 0
                                            || sc.IndexOf("product", StringComparison.OrdinalIgnoreCase) >= 0)
                                        {
                                            var pname = System.Text.RegularExpressions.Regex.Match(sc, @"['""](?:name|title)['""]\s*:\s*['""]([^'""]{3,})['""]");
                                            if (pname.Success)
                                            {
                                                string rawName = System.Net.WebUtility.HtmlDecode(pname.Groups[1].Value).Trim();
                                                rawName = System.Text.RegularExpressions.Regex.Replace(rawName, @"<[^>]+>", "").Trim();
                                                if (rawName.Length > 2
                                                    && rawName.IndexOf("kitapyurdu", StringComparison.OrdinalIgnoreCase) < 0
                                                    && !rawName.StartsWith("Ara", StringComparison.OrdinalIgnoreCase)
                                                    && rawName.IndexOf("Arama", StringComparison.OrdinalIgnoreCase) < 0)
                                                {
                                                    title = rawName;
                                                    found = true;
                                                    break;
                                                }
                                            }
                                        }
                                    }
                                }

                                if (!found)
                                    hatalar.Add("KitapYurdu Arama: Ürün verisi bulunamadı (HTML:" + kyHtml.Length + " chr)");
                            }
                        }

                        // Ürün detay sayfasından bilgileri çek
                        if (kyIsProductPage)
                        {
                            // JSON-LD'den Product/Book verisini al
                            var jsonLdMatches = System.Text.RegularExpressions.Regex.Matches(kyHtml,
                                @"<script[^>]*type\s*=\s*[""']application/ld\+json[""'][^>]*>\s*(\{.*?\})\s*</script>",
                                System.Text.RegularExpressions.RegexOptions.Singleline);
                            foreach (System.Text.RegularExpressions.Match jsonLd in jsonLdMatches)
                            {
                                string ld = jsonLd.Groups[1].Value;
                                if (System.Text.RegularExpressions.Regex.IsMatch(ld, @"""@type""\s*:\s*""(Product|Book)"""))
                                {
                                    var ldName = System.Text.RegularExpressions.Regex.Match(ld, @"""name""\s*:\s*""([^""]+)""");
                                    if (ldName.Success)
                                    {
                                        title = System.Net.WebUtility.HtmlDecode(ldName.Groups[1].Value).Trim();
                                        found = true;
                                    }
                                    var ldAuthor = System.Text.RegularExpressions.Regex.Match(ld, @"""author""[^}]*?""name""\s*:\s*""([^""]+)""", System.Text.RegularExpressions.RegexOptions.Singleline);
                                    if (ldAuthor.Success && author == null)
                                        author = System.Net.WebUtility.HtmlDecode(ldAuthor.Groups[1].Value).Trim();
                                    if (found) break;
                                }
                            }
                        }

                        // Fallback: HTML'den <title> tag'ı ve meta verileri
                        if (!found)
                        {
                            // <title>Kitap Adı - kitapyurdu.com</title>
                            var kyPageTitle = System.Text.RegularExpressions.Regex.Match(kyHtml,
                                @"<title>\s*(.+?)\s*[-–|]",
                                System.Text.RegularExpressions.RegexOptions.Singleline);
                            if (!kyPageTitle.Success)
                                kyPageTitle = System.Text.RegularExpressions.Regex.Match(kyHtml,
                                    @"<title>\s*(.+?)\s*</title>",
                                    System.Text.RegularExpressions.RegexOptions.Singleline);

                            // og:title meta tag
                            if (!kyPageTitle.Success)
                                kyPageTitle = System.Text.RegularExpressions.Regex.Match(kyHtml,
                                    @"property=""og:title""[^>]*content=""([^""]+)""",
                                    System.Text.RegularExpressions.RegexOptions.IgnoreCase);

                            // <h1> başlık
                            if (!kyPageTitle.Success)
                                kyPageTitle = System.Text.RegularExpressions.Regex.Match(kyHtml,
                                    @"<h1[^>]*>\s*(.+?)\s*</h1>",
                                    System.Text.RegularExpressions.RegexOptions.Singleline);

                            if (kyPageTitle.Success)
                            {
                                string rawTitle = System.Net.WebUtility.HtmlDecode(kyPageTitle.Groups[1].Value).Trim();
                                rawTitle = System.Text.RegularExpressions.Regex.Replace(rawTitle, @"<[^>]+>", "").Trim();
                                // "Ara" veya "Arama" gibi sayfaları atla
                                if (!string.IsNullOrEmpty(rawTitle) && rawTitle.Length > 2
                                    && !rawTitle.StartsWith("Ara", StringComparison.OrdinalIgnoreCase)
                                    && rawTitle.IndexOf("kitapyurdu", StringComparison.OrdinalIgnoreCase) < 0)
                                {
                                    title = rawTitle;
                                    found = true;
                                }
                            }

                            // Yazar: pr_producers veya author class
                            if (author == null)
                            {
                                var kyAuthor = System.Text.RegularExpressions.Regex.Match(kyHtml,
                                    @"pr_producers__manufacturer.*?<a[^>]*>\s*([^<]+)",
                                    System.Text.RegularExpressions.RegexOptions.Singleline);
                                if (!kyAuthor.Success)
                                    kyAuthor = System.Text.RegularExpressions.Regex.Match(kyHtml,
                                        @"class=""[^""]*author[^""]*""[^>]*>.*?<a[^>]*>\s*([^<]+)",
                                        System.Text.RegularExpressions.RegexOptions.Singleline);
                                if (kyAuthor.Success)
                                    author = System.Net.WebUtility.HtmlDecode(kyAuthor.Groups[1].Value).Trim();
                            }
                        }
                    }
                    catch (Exception ex4) { hatalar.Add("KitapYurdu: " + ex4.Message); }
                }

                // 3) bkmkitap.com - 2 aşamalı: arama → ürün detay sayfası
                if (!found)
                {
                    try
                    {
                        string bkmTerm = isIsbn ? temiz : Uri.EscapeDataString(isbn);
                        string bkmUrl = "https://www.bkmkitap.com/arama?q=" + bkmTerm;
                        var bkmCookies = new System.Net.CookieContainer();

                        var bkmReq = (System.Net.HttpWebRequest)System.Net.WebRequest.Create(bkmUrl);
                        bkmReq.Method = "GET";
                        bkmReq.UserAgent = "Mozilla/5.0 (compatible; Googlebot/2.1; +http://www.google.com/bot.html)";
                        bkmReq.Accept = "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8";
                        bkmReq.AutomaticDecompression = System.Net.DecompressionMethods.GZip | System.Net.DecompressionMethods.Deflate;
                        bkmReq.AllowAutoRedirect = true;
                        bkmReq.CookieContainer = bkmCookies;
                        bkmReq.Timeout = 15000;

                        string bkmHtml;
                        using (var bkmResp = (System.Net.HttpWebResponse)await bkmReq.GetResponseAsync())
                        using (var bkmReader = new StreamReader(bkmResp.GetResponseStream(), System.Text.Encoding.UTF8))
                            bkmHtml = await bkmReader.ReadToEndAsync();

                        // JSON-LD'den Product/Book tipini al
                        var bkmLdMatches = System.Text.RegularExpressions.Regex.Matches(bkmHtml,
                            @"<script[^>]*type\s*=\s*[""']application/ld\+json[""'][^>]*>\s*(\{.*?\})\s*</script>",
                            System.Text.RegularExpressions.RegexOptions.Singleline);
                        foreach (System.Text.RegularExpressions.Match bkmLd in bkmLdMatches)
                        {
                            string ld = bkmLd.Groups[1].Value;
                            if (System.Text.RegularExpressions.Regex.IsMatch(ld, @"""@type""\s*:\s*""(Product|Book)"""))
                            {
                                var ldName = System.Text.RegularExpressions.Regex.Match(ld, @"""name""\s*:\s*""([^""]+)""");
                                if (ldName.Success)
                                {
                                    title = System.Net.WebUtility.HtmlDecode(ldName.Groups[1].Value).Trim();
                                    found = true;
                                }
                                var ldAuth = System.Text.RegularExpressions.Regex.Match(ld, @"""author""[^}]*?""name""\s*:\s*""([^""]+)""", System.Text.RegularExpressions.RegexOptions.Singleline);
                                if (ldAuth.Success && author == null)
                                    author = System.Net.WebUtility.HtmlDecode(ldAuth.Groups[1].Value).Trim();
                                if (found) break;
                            }
                        }

                        // Fallback: HTML title ve og:title
                        if (!found)
                        {
                            var bkmPageTitle = System.Text.RegularExpressions.Regex.Match(bkmHtml,
                                @"property=""og:title""[^>]*content=""([^""]+)""",
                                System.Text.RegularExpressions.RegexOptions.IgnoreCase);
                            if (!bkmPageTitle.Success)
                                bkmPageTitle = System.Text.RegularExpressions.Regex.Match(bkmHtml,
                                    @"<title>\s*(.+?)\s*[-–|]",
                                    System.Text.RegularExpressions.RegexOptions.Singleline);
                            if (!bkmPageTitle.Success)
                                bkmPageTitle = System.Text.RegularExpressions.Regex.Match(bkmHtml,
                                    @"<h1[^>]*>\s*(.+?)\s*</h1>",
                                    System.Text.RegularExpressions.RegexOptions.Singleline);

                            if (bkmPageTitle.Success)
                            {
                                string rawTitle = System.Net.WebUtility.HtmlDecode(bkmPageTitle.Groups[1].Value).Trim();
                                rawTitle = System.Text.RegularExpressions.Regex.Replace(rawTitle, @"<[^>]+>", "").Trim();
                                if (!string.IsNullOrEmpty(rawTitle) && rawTitle.Length > 2
                                    && !rawTitle.StartsWith("Ara", StringComparison.OrdinalIgnoreCase)
                                    && rawTitle.IndexOf("bkmkitap", StringComparison.OrdinalIgnoreCase) < 0)
                                {
                                    title = rawTitle;
                                    found = true;
                                }
                            }

                            if (author == null)
                            {
                                var bkmAuthor = System.Text.RegularExpressions.Regex.Match(bkmHtml,
                                    @"class=""[^""]*author[^""]*""[^>]*>.*?<a[^>]*>\s*([^<]+)",
                                    System.Text.RegularExpressions.RegexOptions.Singleline);
                                if (bkmAuthor.Success)
                                    author = System.Net.WebUtility.HtmlDecode(bkmAuthor.Groups[1].Value).Trim();
                            }
                        }
                        if (!found)
                            hatalar.Add("bkmkitap: Sonuç bulunamadı.");
                    }
                    catch (Exception ex5) { hatalar.Add("bkmkitap: " + ex5.Message); }
                }

                // 4) D&R (dr.com.tr)
                if (!found)
                {
                    try
                    {
                        string drTerm = isIsbn ? temiz : Uri.EscapeDataString(isbn);
                        string drUrl = "https://www.dr.com.tr/search?q=" + drTerm;

                        var drReq = (System.Net.HttpWebRequest)System.Net.WebRequest.Create(drUrl);
                        drReq.Method = "GET";
                        drReq.UserAgent = "Mozilla/5.0 (compatible; Googlebot/2.1; +http://www.google.com/bot.html)";
                        drReq.Accept = "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8";
                        drReq.AutomaticDecompression = System.Net.DecompressionMethods.GZip | System.Net.DecompressionMethods.Deflate;
                        drReq.AllowAutoRedirect = true;
                        drReq.Timeout = 12000;

                        string drHtml;
                        using (var drResp = (System.Net.HttpWebResponse)await drReq.GetResponseAsync())
                        using (var drReader = new StreamReader(drResp.GetResponseStream(), System.Text.Encoding.UTF8))
                            drHtml = await drReader.ReadToEndAsync();

                        // JSON-LD Product/Book
                        var drLdMatches = System.Text.RegularExpressions.Regex.Matches(drHtml,
                            @"<script[^>]*type\s*=\s*[""']application/ld\+json[""'][^>]*>\s*(\{.*?\})\s*</script>",
                            System.Text.RegularExpressions.RegexOptions.Singleline);
                        foreach (System.Text.RegularExpressions.Match drLd in drLdMatches)
                        {
                            string ld = drLd.Groups[1].Value;
                            if (System.Text.RegularExpressions.Regex.IsMatch(ld, @"""@type""\s*:\s*""(Product|Book)"""))
                            {
                                var ldName = System.Text.RegularExpressions.Regex.Match(ld, @"""name""\s*:\s*""([^""]+)""");
                                if (ldName.Success)
                                {
                                    title = System.Net.WebUtility.HtmlDecode(ldName.Groups[1].Value).Trim();
                                    found = true;
                                }
                                var ldAuth = System.Text.RegularExpressions.Regex.Match(ld, @"""author""[^}]*?""name""\s*:\s*""([^""]+)""", System.Text.RegularExpressions.RegexOptions.Singleline);
                                if (ldAuth.Success && author == null)
                                    author = System.Net.WebUtility.HtmlDecode(ldAuth.Groups[1].Value).Trim();
                                if (found) break;
                            }
                        }

                        // Fallback: og:title, title, product name
                        if (!found)
                        {
                            var drTitle = System.Text.RegularExpressions.Regex.Match(drHtml,
                                @"property=""og:title""[^>]*content=""([^""]+)""",
                                System.Text.RegularExpressions.RegexOptions.IgnoreCase);
                            if (!drTitle.Success)
                                drTitle = System.Text.RegularExpressions.Regex.Match(drHtml,
                                    @"<title>\s*(.+?)\s*[-\u2013|]",
                                    System.Text.RegularExpressions.RegexOptions.Singleline);
                            if (!drTitle.Success)
                                drTitle = System.Text.RegularExpressions.Regex.Match(drHtml,
                                    @"class=""[^""]*product[^""]*name[^""]*""[^>]*>\s*<a[^>]*>\s*([^<]+)",
                                    System.Text.RegularExpressions.RegexOptions.Singleline | System.Text.RegularExpressions.RegexOptions.IgnoreCase);
                            if (!drTitle.Success)
                                drTitle = System.Text.RegularExpressions.Regex.Match(drHtml,
                                    @"<a[^>]+href=""[^""]*(?:/kitap/|/book/)[^""]*""[^>]*title=""([^""]+)""",
                                    System.Text.RegularExpressions.RegexOptions.IgnoreCase);
                            if (drTitle.Success)
                            {
                                string rawTitle = System.Net.WebUtility.HtmlDecode(drTitle.Groups[1].Value).Trim();
                                rawTitle = System.Text.RegularExpressions.Regex.Replace(rawTitle, @"<[^>]+>", "").Trim();
                                if (rawTitle.Length > 2 && !rawTitle.StartsWith("Ara", StringComparison.OrdinalIgnoreCase)
                                    && rawTitle.IndexOf("D&R", StringComparison.OrdinalIgnoreCase) < 0
                                    && rawTitle.IndexOf("dr.com", StringComparison.OrdinalIgnoreCase) < 0)
                                {
                                    title = rawTitle;
                                    found = true;
                                }
                            }
                        }

                        if (author == null && !string.IsNullOrEmpty(drHtml))
                        {
                            var drAuth = System.Text.RegularExpressions.Regex.Match(drHtml,
                                @"class=""[^""]*author[^""]*""[^>]*>.*?<a[^>]*>\s*([^<]+)",
                                System.Text.RegularExpressions.RegexOptions.Singleline);
                            if (drAuth.Success)
                                author = System.Net.WebUtility.HtmlDecode(drAuth.Groups[1].Value).Trim();
                        }

                        if (!found)
                            hatalar.Add("D&R: Sonuç bulunamadı.");
                    }
                    catch (Exception exDr) { hatalar.Add("D&R: " + exDr.Message); }
                }

                // 5) Pandora.com.tr
                if (!found)
                {
                    try
                    {
                        string pandoraTerm = isIsbn ? temiz : Uri.EscapeDataString(isbn);
                        string pandoraUrl = "https://www.pandora.com.tr/arama?q=" + pandoraTerm;

                        var pandoraReq = (System.Net.HttpWebRequest)System.Net.WebRequest.Create(pandoraUrl);
                        pandoraReq.Method = "GET";
                        pandoraReq.UserAgent = "Mozilla/5.0 (compatible; Googlebot/2.1; +http://www.google.com/bot.html)";
                        pandoraReq.Accept = "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8";
                        pandoraReq.AutomaticDecompression = System.Net.DecompressionMethods.GZip | System.Net.DecompressionMethods.Deflate;
                        pandoraReq.AllowAutoRedirect = true;
                        pandoraReq.Timeout = 12000;

                        string pandoraHtml;
                        using (var pandoraResp = (System.Net.HttpWebResponse)await pandoraReq.GetResponseAsync())
                        using (var pandoraReader = new StreamReader(pandoraResp.GetResponseStream(), System.Text.Encoding.UTF8))
                            pandoraHtml = await pandoraReader.ReadToEndAsync();

                        // JSON-LD Product/Book
                        var pandoraLdMatches = System.Text.RegularExpressions.Regex.Matches(pandoraHtml,
                            @"<script[^>]*type\s*=\s*[""']application/ld\+json[""'][^>]*>\s*(\{.*?\})\s*</script>",
                            System.Text.RegularExpressions.RegexOptions.Singleline);
                        foreach (System.Text.RegularExpressions.Match pLd in pandoraLdMatches)
                        {
                            string ld = pLd.Groups[1].Value;
                            if (System.Text.RegularExpressions.Regex.IsMatch(ld, @"""@type""\s*:\s*""(Product|Book)"""))
                            {
                                var ldName = System.Text.RegularExpressions.Regex.Match(ld, @"""name""\s*:\s*""([^""]+)""");
                                if (ldName.Success)
                                {
                                    title = System.Net.WebUtility.HtmlDecode(ldName.Groups[1].Value).Trim();
                                    found = true;
                                }
                                var ldAuth = System.Text.RegularExpressions.Regex.Match(ld, @"""author""[^}]*?""name""\s*:\s*""([^""]+)""", System.Text.RegularExpressions.RegexOptions.Singleline);
                                if (ldAuth.Success && author == null)
                                    author = System.Net.WebUtility.HtmlDecode(ldAuth.Groups[1].Value).Trim();
                                if (found) break;
                            }
                        }

                        // Fallback: og:title, <title>, <h1>
                        if (!found)
                        {
                            var pandoraTitle = System.Text.RegularExpressions.Regex.Match(pandoraHtml,
                                @"property=""og:title""[^>]*content=""([^""]+)""",
                                System.Text.RegularExpressions.RegexOptions.IgnoreCase);
                            if (!pandoraTitle.Success)
                                pandoraTitle = System.Text.RegularExpressions.Regex.Match(pandoraHtml,
                                    @"<title>\s*(.+?)\s*[-–|]",
                                    System.Text.RegularExpressions.RegexOptions.Singleline);
                            if (!pandoraTitle.Success)
                                pandoraTitle = System.Text.RegularExpressions.Regex.Match(pandoraHtml,
                                    @"<h1[^>]*>\s*(.+?)\s*</h1>",
                                    System.Text.RegularExpressions.RegexOptions.Singleline);
                            if (pandoraTitle.Success)
                            {
                                string rawTitle = System.Net.WebUtility.HtmlDecode(pandoraTitle.Groups[1].Value).Trim();
                                rawTitle = System.Text.RegularExpressions.Regex.Replace(rawTitle, @"<[^>]+>", "").Trim();
                                if (rawTitle.Length > 2
                                    && rawTitle.IndexOf("pandora", StringComparison.OrdinalIgnoreCase) < 0
                                    && !rawTitle.StartsWith("Ara", StringComparison.OrdinalIgnoreCase))
                                {
                                    title = rawTitle;
                                    found = true;
                                }
                            }
                        }

                        if (author == null && !string.IsNullOrEmpty(pandoraHtml))
                        {
                            var pandoraAuth = System.Text.RegularExpressions.Regex.Match(pandoraHtml,
                                @"class=""[^""]*author[^""]*""[^>]*>.*?<a[^>]*>\s*([^<]+)",
                                System.Text.RegularExpressions.RegexOptions.Singleline);
                            if (pandoraAuth.Success)
                                author = System.Net.WebUtility.HtmlDecode(pandoraAuth.Groups[1].Value).Trim();
                        }

                        if (!found)
                            hatalar.Add("Pandora: Sonuç bulunamadı.");
                    }
                    catch (Exception exPandora) { hatalar.Add("Pandora: " + exPandora.Message); }
                }

                // 6) İdefix (Hepsiburada Kitap)
                if (!found)
                {
                    try
                    {
                        string idefixTerm = isIsbn ? temiz : Uri.EscapeDataString(isbn);
                        string idefixUrl = "https://www.idefix.com/search?q=" + idefixTerm + "&cat=kitap";

                        var idefixReq = (System.Net.HttpWebRequest)System.Net.WebRequest.Create(idefixUrl);
                        idefixReq.Method = "GET";
                        idefixReq.UserAgent = "Mozilla/5.0 (compatible; Googlebot/2.1; +http://www.google.com/bot.html)";
                        idefixReq.Accept = "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8";
                        idefixReq.AutomaticDecompression = System.Net.DecompressionMethods.GZip | System.Net.DecompressionMethods.Deflate;
                        idefixReq.AllowAutoRedirect = true;
                        idefixReq.Timeout = 12000;

                        string idefixHtml;
                        using (var idefixResp = (System.Net.HttpWebResponse)await idefixReq.GetResponseAsync())
                        using (var idefixReader = new StreamReader(idefixResp.GetResponseStream(), System.Text.Encoding.UTF8))
                            idefixHtml = await idefixReader.ReadToEndAsync();

                        // JSON-LD Product/Book
                        var idefixLdMatches = System.Text.RegularExpressions.Regex.Matches(idefixHtml,
                            @"<script[^>]*type\s*=\s*[""']application/ld\+json[""'][^>]*>\s*(\{.*?\})\s*</script>",
                            System.Text.RegularExpressions.RegexOptions.Singleline);
                        foreach (System.Text.RegularExpressions.Match iLd in idefixLdMatches)
                        {
                            string ld = iLd.Groups[1].Value;
                            if (System.Text.RegularExpressions.Regex.IsMatch(ld, @"""@type""\s*:\s*""(Product|Book)"""))
                            {
                                var ldName = System.Text.RegularExpressions.Regex.Match(ld, @"""name""\s*:\s*""([^""]+)""");
                                if (ldName.Success)
                                {
                                    title = System.Net.WebUtility.HtmlDecode(ldName.Groups[1].Value).Trim();
                                    found = true;
                                }
                                var ldAuth = System.Text.RegularExpressions.Regex.Match(ld, @"""author""[^}]*?""name""\s*:\s*""([^""]+)""", System.Text.RegularExpressions.RegexOptions.Singleline);
                                if (ldAuth.Success && author == null)
                                    author = System.Net.WebUtility.HtmlDecode(ldAuth.Groups[1].Value).Trim();
                                if (found) break;
                            }
                        }

                        // Fallback: og:title, <title>
                        if (!found)
                        {
                            var idefixTitle = System.Text.RegularExpressions.Regex.Match(idefixHtml,
                                @"property=""og:title""[^>]*content=""([^""]+)""",
                                System.Text.RegularExpressions.RegexOptions.IgnoreCase);
                            if (!idefixTitle.Success)
                                idefixTitle = System.Text.RegularExpressions.Regex.Match(idefixHtml,
                                    @"<title>\s*(.+?)\s*[-–|]",
                                    System.Text.RegularExpressions.RegexOptions.Singleline);
                            if (idefixTitle.Success)
                            {
                                string rawTitle = System.Net.WebUtility.HtmlDecode(idefixTitle.Groups[1].Value).Trim();
                                rawTitle = System.Text.RegularExpressions.Regex.Replace(rawTitle, @"<[^>]+>", "").Trim();
                                if (rawTitle.Length > 2
                                    && rawTitle.IndexOf("idefix", StringComparison.OrdinalIgnoreCase) < 0
                                    && rawTitle.IndexOf("hepsiburada", StringComparison.OrdinalIgnoreCase) < 0
                                    && !rawTitle.StartsWith("Ara", StringComparison.OrdinalIgnoreCase))
                                {
                                    title = rawTitle;
                                    found = true;
                                }
                            }
                        }

                        if (author == null && !string.IsNullOrEmpty(idefixHtml))
                        {
                            var idefixAuth = System.Text.RegularExpressions.Regex.Match(idefixHtml,
                                @"class=""[^""]*author[^""]*""[^>]*>.*?<a[^>]*>\s*([^<]+)",
                                System.Text.RegularExpressions.RegexOptions.Singleline);
                            if (idefixAuth.Success)
                                author = System.Net.WebUtility.HtmlDecode(idefixAuth.Groups[1].Value).Trim();
                        }

                        if (!found)
                            hatalar.Add("İdefix: Sonuç bulunamadı.");
                    }
                    catch (Exception exIdefix) { hatalar.Add("İdefix: " + exIdefix.Message); }
                }

                // 7) TBMM Kütüphanesi (Koha)
                if (!found)
                {
                    try
                    {
                        using (System.Net.WebClient client = new System.Net.WebClient())
                        {
                            client.Encoding = System.Text.Encoding.UTF8;
                            client.Headers.Add("User-Agent", "Mozilla/5.0 (Windows NT 10.0; Win64; x64)");
                            string tbmmUrl = isIsbn
                                ? "https://kutuphane.tbmm.gov.tr/cgi-bin/koha/opac-search.pl?idx=isbn&q=" + isbn
                                : "https://kutuphane.tbmm.gov.tr/cgi-bin/koha/opac-search.pl?idx=ti&q=" + Uri.EscapeDataString(isbn);
                            string tbmmHtml = await client.DownloadStringTaskAsync(new Uri(tbmmUrl));

                            tbmmHtml = System.Text.RegularExpressions.Regex.Replace(tbmmHtml,
                                @"<script[^>]*>[\s\S]*?</script>", "",
                                System.Text.RegularExpressions.RegexOptions.IgnoreCase);

                            // TBMM MARC format: "Kitap Adı / Yazar" — son " / " ayırıcısından önceki kısım başlık
                            var tbmmTitleMatch = System.Text.RegularExpressions.Regex.Match(tbmmHtml,
                                @"class=""title""[^>]*>\s*([^<]+)",
                                System.Text.RegularExpressions.RegexOptions.None);
                            if (!tbmmTitleMatch.Success)
                            {
                                tbmmTitleMatch = System.Text.RegularExpressions.Regex.Match(tbmmHtml,
                                    @"<h1[^>]*>\s*([^<]+)",
                                    System.Text.RegularExpressions.RegexOptions.None);
                            }

                            var tbmmAuthorMatch = System.Text.RegularExpressions.Regex.Match(tbmmHtml,
                                @"author\s+resource_list.*?<a[^>]*>\s*([^<]+)",
                                System.Text.RegularExpressions.RegexOptions.Singleline);
                            if (!tbmmAuthorMatch.Success)
                            {
                                tbmmAuthorMatch = System.Text.RegularExpressions.Regex.Match(tbmmHtml,
                                    @"byAuthor.*?property=""name""[^>]*>\s*([^<]+)",
                                    System.Text.RegularExpressions.RegexOptions.Singleline);
                            }

                            var tbmmSubjectMatch = System.Text.RegularExpressions.Regex.Match(tbmmHtml,
                                @"class=""subject""[^>]*>\s*([^<]+)",
                                System.Text.RegularExpressions.RegexOptions.None);
                            if (!tbmmSubjectMatch.Success)
                            {
                                tbmmSubjectMatch = System.Text.RegularExpressions.Regex.Match(tbmmHtml,
                                    @"limit=subject[^""]*""[^>]*title=""([^""]+)""",
                                    System.Text.RegularExpressions.RegexOptions.None);
                            }

                            if (tbmmTitleMatch.Success)
                            {
                                string rawTbmmTitle = System.Net.WebUtility.HtmlDecode(tbmmTitleMatch.Groups[1].Value).Trim();
                                // Giriş sayfası kontrolü - TBMM Koha bulamadığında login sayfası döner
                                string tbmmCheck = rawTbmmTitle.ToLowerInvariant();
                                if (tbmmCheck.Contains("log in") || tbmmCheck.Contains("giriş") || tbmmCheck.Contains("account") || tbmmCheck.Contains("oturum") || tbmmCheck.Contains("login"))
                                {
                                    hatalar.Add("TBMM Kütüphanesi: Giriş sayfasına yönlendirildi, sonuç bulunamadı.");
                                }
                                else
                                {
                                    // MARC format: son " / " ayırıcısından önceki kısım başlık, sonrası yazar
                                    int lastSlash = rawTbmmTitle.LastIndexOf(" / ");
                                    if (lastSlash > 0)
                                        rawTbmmTitle = rawTbmmTitle.Substring(0, lastSlash).Trim();
                                    // Sondaki noktalama (. , : ;) kaldır
                                    rawTbmmTitle = rawTbmmTitle.TrimEnd('.', ',', ':', ';', ' ');
                                    title = rawTbmmTitle;
                                    found = true;
                                }
                            }
                            if (tbmmAuthorMatch.Success)
                            {
                                string rawAuthor = System.Net.WebUtility.HtmlDecode(tbmmAuthorMatch.Groups[1].Value).Trim();
                                rawAuthor = System.Text.RegularExpressions.Regex.Replace(rawAuthor, @",?\s*\d{4}\s*-\s*\d{4}\s*$", "").Trim();
                                if (rawAuthor.Contains(","))
                                {
                                    string[] parts = rawAuthor.Split(new[] { ',' }, 2);
                                    author = parts[1].Trim() + " " + parts[0].Trim();
                                }
                                else
                                {
                                    author = rawAuthor;
                                }
                            }
                            if (tbmmSubjectMatch.Success && category == null)
                            {
                                category = System.Net.WebUtility.HtmlDecode(tbmmSubjectMatch.Groups[1].Value).Trim();
                            }
                            if (!found)
                                hatalar.Add("TBMM Kütüphanesi: Sonuç bulunamadı.");
                        }
                    }
                    catch (Exception ex2) { hatalar.Add("TBMM: " + ex2.Message); }
                }

                // 8) OpenLibrary - Doğrudan ISBN endpoint
                if (!found && isIsbn)
                {
                    try
                    {
                        var olReq = (System.Net.HttpWebRequest)System.Net.WebRequest.Create("https://openlibrary.org/isbn/" + temiz + ".json");
                        olReq.UserAgent = "Mozilla/5.0 (Windows NT 10.0; Win64; x64)";
                        olReq.AllowAutoRedirect = true;
                        olReq.Timeout = 10000;

                        using (var olResp = (System.Net.HttpWebResponse)await olReq.GetResponseAsync())
                        using (var olReader = new StreamReader(olResp.GetResponseStream(), System.Text.Encoding.UTF8))
                        {
                            string olJson = await olReader.ReadToEndAsync();
                            var olTitle = System.Text.RegularExpressions.Regex.Match(olJson, @"""title""\s*:\s*""([^""]+)""");
                            if (olTitle.Success)
                            {
                                title = olTitle.Groups[1].Value;
                                found = true;
                            }
                        }
                    }
                    catch (Exception ex3) { hatalar.Add("OpenLibrary ISBN: " + ex3.Message); }
                }

                // 9) OpenLibrary API
                if (!found)
                {
                    try
                    {
                        using (System.Net.WebClient client = new System.Net.WebClient())
                        {
                            client.Encoding = System.Text.Encoding.UTF8;
                            string olUrl = isIsbn
                                ? "https://openlibrary.org/api/books?bibkeys=ISBN:" + isbn + "&format=json&jscmd=data"
                                : "https://openlibrary.org/search.json?title=" + Uri.EscapeDataString(isbn) + "&limit=1";
                            string olJson = await client.DownloadStringTaskAsync(new Uri(olUrl));

                            var olTitle = System.Text.RegularExpressions.Regex.Match(olJson, "\"title\"\\s*:\\s*\"([^\"]+)\"");
                            var olAuthors = System.Text.RegularExpressions.Regex.Match(olJson, "\"authors\"\\s*:\\s*\\[[^\\]]*\"name\"\\s*:\\s*\"([^\"]+)\"");
                            if (!olAuthors.Success)
                                olAuthors = System.Text.RegularExpressions.Regex.Match(olJson, "\"author_name\"\\s*:\\s*\\[\\s*\"([^\"]+)\"");
                            var olSubjects = System.Text.RegularExpressions.Regex.Match(olJson, "\"subjects\"\\s*:\\s*\\[[^\\]]*\"name\"\\s*:\\s*\"([^\"]+)\"");

                            if (!isIsbn && bulunanIsbn == null)
                            {
                                var olIsbn = System.Text.RegularExpressions.Regex.Match(olJson, "\"isbn\"\\s*:\\s*\\[\\s*\"(\\d{10,13})\"");
                                if (olIsbn.Success) bulunanIsbn = olIsbn.Groups[1].Value;
                            }

                            if (olTitle.Success) title = olTitle.Groups[1].Value;
                            if (olAuthors.Success) author = olAuthors.Groups[1].Value;
                            if (olSubjects.Success && category == null) category = olSubjects.Groups[1].Value;

                            if (title != null) found = true;
                            else hatalar.Add("OpenLibrary API: Sonuç bulunamadı.");
                        }
                    }
                    catch (Exception ex3b) { hatalar.Add("OpenLibrary API: " + ex3b.Message); }
                }

                // 10) TÜBİTAK Yayınları
                if (!found)
                {
                    try
                    {
                        string tubSearchTerm = isIsbn ? temiz : Uri.EscapeDataString(isbn);
                        var tubReq = (System.Net.HttpWebRequest)System.Net.WebRequest.Create(
                            "https://www.tubitak.gov.tr/tr/yayinlar?search=" + tubSearchTerm);
                        tubReq.UserAgent = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36";
                        tubReq.AutomaticDecompression = System.Net.DecompressionMethods.GZip | System.Net.DecompressionMethods.Deflate;
                        tubReq.Timeout = 10000;

                        using (var tubResp = (System.Net.HttpWebResponse)await tubReq.GetResponseAsync())
                        using (var tubReader = new StreamReader(tubResp.GetResponseStream(), System.Text.Encoding.UTF8))
                        {
                            string tubHtml = await tubReader.ReadToEndAsync();

                            var tubTitle = System.Text.RegularExpressions.Regex.Match(tubHtml,
                                @"<h\d[^>]*>\s*<a[^>]*>\s*([^<]+)</a>",
                                System.Text.RegularExpressions.RegexOptions.Singleline);

                            if (tubTitle.Success)
                            {
                                title = System.Net.WebUtility.HtmlDecode(tubTitle.Groups[1].Value).Trim();
                                found = true;
                                if (category == null) category = "500 - Bilim";
                            }
                            else
                            {
                                hatalar.Add("TÜBİTAK: Sonuç bulunamadı.");
                            }
                        }
                    }
                    catch (Exception ex6) { hatalar.Add("TÜBİTAK: " + ex6.Message); }
                }

                if (found)
                {
                    // Başlık temizleme - sitelerden gelen yaygın hatalı ekleri kaldır
                    if (title != null)
                    {
                        // HTML tag kalıntılarını temizle
                        title = System.Text.RegularExpressions.Regex.Replace(title, @"<[^>]+>", "").Trim();
                        // Cilt/kapak bilgisi parantezlerini kaldır
                        title = System.Text.RegularExpressions.Regex.Replace(title,
                            @"\s*\(\s*(?:Ciltli|Ciltsiz|Karton\s*Kapak|İnce\s*Kapak|Sert\s*Kapak|Cep\s*Boy|Büyük\s*Boy|Bez\s*Cilt|Lüks\s*Cilt)\s*\)\s*$", "",
                            System.Text.RegularExpressions.RegexOptions.IgnoreCase).Trim();
                        // "kitap fiyatı", "fiyatları", "satın al" gibi ekleri kaldır
                        title = System.Text.RegularExpressions.Regex.Replace(title,
                            @"\s*[-–]\s*(?:kitap\s*fiyat[ıi]|fiyat[ıi]|sat[ıi]n\s*al|hepsiburada|trendyol|n11)\s*$", "",
                            System.Text.RegularExpressions.RegexOptions.IgnoreCase).Trim();
                        // Site isimlerini kaldır
                        title = System.Text.RegularExpressions.Regex.Replace(title,
                            @"\s*[-–|]\s*(?:kitapyurdu|bkmkitap|D&R|dr\.com|idefix|pandora|amazon|hepsiburada|trendyol|n11)[^""]*$", "",
                            System.Text.RegularExpressions.RegexOptions.IgnoreCase).Trim();
                        // Sondaki " - " veya " | " ile yazar/yayınevi kalmışsa kaldır
                        // (Sadece çok kısa parçalarsa - ör. "Kitap Adı - YKY" gibi yayınevi)
                        var trailMatch = System.Text.RegularExpressions.Regex.Match(title, @"^(.{5,}?)\s*[-–|]\s*(.+)$");
                        if (trailMatch.Success)
                        {
                            string sonParca = trailMatch.Groups[2].Value.Trim();
                            // Eğer son parça yazar adıyla aynıysa veya çok kısa (yayınevi) ise kaldır
                            if (author != null && sonParca.IndexOf(author, StringComparison.OrdinalIgnoreCase) >= 0)
                                title = trailMatch.Groups[1].Value.Trim();
                        }
                        // Çoklu boşlukları teke indir
                        title = System.Text.RegularExpressions.Regex.Replace(title, @"\s{2,}", " ").Trim();
                        // Sondaki noktalama temizliği
                        title = title.TrimEnd(' ', '-', '–', '|', ':');
                    }

                    // Yazar temizleme
                    if (author != null)
                    {
                        author = System.Text.RegularExpressions.Regex.Replace(author, @"<[^>]+>", "").Trim();
                        author = System.Text.RegularExpressions.Regex.Replace(author, @"\s{2,}", " ").Trim();
                    }

                    if (title != null) txtYeniKitapAdi.Text = title;
                    if (author != null) txtYeniYazar.Text = author;
                    if (category != null) KategoriyiOtomatikSec(category);
                    if (string.IsNullOrWhiteSpace(txtYeniStok.Text)) txtYeniStok.Text = "1";

                    // Kitap adıyla arandıysa bulunan ISBN'i barkod alanına yaz
                    if (!isIsbn && bulunanIsbn != null)
                    {
                        txtYeniBarkod.Text = bulunanIsbn;
                    }

                    MessageBox.Show("Kitap bilgileri başarıyla getirildi!", "Başarılı", MessageBoxButton.OK, MessageBoxImage.Information);
                }
                else
                {
                    string hataDetay = hatalar.Count > 0 ? "\n\nKaynak hataları:\n" + string.Join("\n", hatalar) : "";
                    MessageBox.Show("Bu ISBN/kitap adı ile kitap bulunamadı.\nLütfen bilgileri manuel olarak giriniz." + hataDetay, "Bilgi", MessageBoxButton.OK, MessageBoxImage.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("İnternetten bilgi getirilirken hata oluştu: " + ex.Message, "Hata", MessageBoxButton.OK, MessageBoxImage.Error);
            }
            finally
            {
                if (btn != null) btn.IsEnabled = true;
            }
        }

        private void KategoriyiOtomatikSec(string konu)
        {
            if (string.IsNullOrWhiteSpace(konu)) return;

            // "Rus Edebiyatı -- Roman" gibi alt konuları da ayrı ayrı kontrol et
            string[] konuParcalari = konu.Split(new[] { " -- ", "--", " - ", ",", ";" }, StringSplitOptions.RemoveEmptyEntries);
            string tumKonular = konu.ToLowerInvariant();
            foreach (string parca in konuParcalari)
            {
                tumKonular += " " + parca.Trim().ToLowerInvariant();
            }

            string[][] kategoriEslestirme = new string[][]
            {
                new[] { "000", "bilgisayar", "computer", "programlama", "programming", "yazılım", "software", "informatik", "enformatik" },
                new[] { "100", "felsefe", "philosophy", "psikoloji", "psychology", "mantık", "etik" },
                new[] { "200", "din", "religion", "islam", "kuran", "teoloji", "ilahiyat" },
                new[] { "300", "sosyal", "social", "siyaset", "politic", "ekonomi", "eğitim", "education", "hukuk", "law", "toplum" },
                new[] { "400", "dil", "language", "dilbilim", "linguistic", "gramer", "grammar", "sözlük" },
                new[] { "500", "bilim", "science", "matematik", "math", "fizik", "physics", "kimya", "chemistry", "biyoloji", "biology" },
                new[] { "600", "teknoloji", "technology", "mühendislik", "engineering", "tıp", "medicine", "tarım" },
                new[] { "700", "sanat", "art", "müzik", "music", "spor", "sport", "mimari", "architecture", "resim", "painting" },
                new[] { "800", "edebiyat", "literature", "roman", "fiction", "şiir", "poetry", "hikaye", "story", "novel" },
                new[] { "900", "tarih", "history", "coğrafya", "geography", "biyografi", "biography" }
            };

            foreach (var kategori in kategoriEslestirme)
            {
                string kod = kategori[0];
                for (int i = 1; i < kategori.Length; i++)
                {
                    if (tumKonular.Contains(kategori[i]))
                    {
                        foreach (ComboBoxItem item in cmbYeniKategori.Items)
                        {
                            if (item.Content.ToString().StartsWith(kod))
                            {
                                cmbYeniKategori.SelectedItem = item;
                                return;
                            }
                        }
                    }
                }
            }
        }

        private void KitapKaydet_Click(object sender, RoutedEventArgs e)
        {
            if (string.IsNullOrWhiteSpace(txtYeniBarkod.Text) || string.IsNullOrWhiteSpace(txtYeniKitapAdi.Text) || string.IsNullOrWhiteSpace(txtYeniStok.Text))
            {
                MessageBox.Show("Lütfen zorunlu alanları doldurun (Barkod, Kitap Adı, Stok).", "Uyarı", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            try
            {
                using (MySqlConnection conn = new MySqlConnection(BaglantiStringiOlustur()))
                {
                    conn.Open();

                    if (btnKitapKaydet.Tag != null && btnKitapKaydet.Tag.ToString() == "Ekle")
                    {
                        // Aynı barkod var mı kontrol et
                        string checkQuery = "SELECT Id, KitapAdi, Stok FROM Kitaplar WHERE Barkod = @Barkod";
                        using (MySqlCommand checkCmd = new MySqlCommand(checkQuery, conn))
                        {
                            checkCmd.Parameters.AddWithValue("@Barkod", txtYeniBarkod.Text.Trim());
                            using (MySqlDataReader checkReader = checkCmd.ExecuteReader())
                            {
                                if (checkReader.Read())
                                {
                                    string mevcutKitapAdi = checkReader["KitapAdi"].ToString();
                                    int mevcutStok = Convert.ToInt32(checkReader["Stok"]);
                                    int mevcutId = Convert.ToInt32(checkReader["Id"]);
                                    int yeniStok = Convert.ToInt32(txtYeniStok.Text);
                                    checkReader.Dispose();

                                    MessageBoxResult cevap = MessageBox.Show(
                                        $"Bu barkoda sahip '{mevcutKitapAdi}' adlı kitap zaten kayıtlı! (Mevcut Stok: {mevcutStok})\n\nStoğa {yeniStok} adet eklemek ister misiniz?",
                                        "Kitap Zaten Kayıtlı", MessageBoxButton.YesNo, MessageBoxImage.Question);

                                    if (cevap == MessageBoxResult.Yes)
                                    {
                                        string updateStok = "UPDATE Kitaplar SET Stok = Stok + @EkStok WHERE Id = @Id";
                                        using (MySqlCommand updateCmd = new MySqlCommand(updateStok, conn))
                                        {
                                            updateCmd.Parameters.AddWithValue("@EkStok", yeniStok);
                                            updateCmd.Parameters.AddWithValue("@Id", mevcutId);
                                            updateCmd.ExecuteNonQuery();
                                        }
                                        SistemLoguEkle("Admin", $"'{mevcutKitapAdi}' kitabına {yeniStok} adet stok eklendi. Yeni stok: {mevcutStok + yeniStok}");
                                        MessageBox.Show($"Stoğa {yeniStok} adet eklendi! Yeni stok: {mevcutStok + yeniStok}", "Başarılı", MessageBoxButton.OK, MessageBoxImage.Information);
                                        ModalKapat_Click(null, null);
                                        KitaplariYukle();
                                        return;
                                    }
                                    else
                                    {
                                        return;
                                    }
                                }
                            }
                        }

                        // Insert
                        string query = "INSERT INTO Kitaplar (Barkod, KitapAdi, Yazar, Kategori, Stok) VALUES (@Barkod, @KitapAdi, @Yazar, @Kategori, @Stok)";
                        using (MySqlCommand cmd = new MySqlCommand(query, conn))
                        {
                            cmd.Parameters.AddWithValue("@Barkod", txtYeniBarkod.Text);
                            cmd.Parameters.AddWithValue("@KitapAdi", txtYeniKitapAdi.Text);
                            cmd.Parameters.AddWithValue("@Yazar", txtYeniYazar.Text);
                            cmd.Parameters.AddWithValue("@Kategori", cmbYeniKategori.Text);
                            cmd.Parameters.AddWithValue("@Stok", Convert.ToInt32(txtYeniStok.Text));
                            cmd.ExecuteNonQuery();
                        }
                        SistemLoguEkle("Admin", $"'{txtYeniKitapAdi.Text}' adlı kitap eklendi.");
                        MessageBox.Show("Kitap başarıyla eklendi.", "Başarılı", MessageBoxButton.OK, MessageBoxImage.Information);
                    }
                    else
                    {
                        // Update
                        int id = Convert.ToInt32(btnKitapKaydet.Tag);
                        string query = "UPDATE Kitaplar SET Barkod=@Barkod, KitapAdi=@KitapAdi, Yazar=@Yazar, Kategori=@Kategori, Stok=@Stok WHERE Id=@Id";
                        using (MySqlCommand cmd = new MySqlCommand(query, conn))
                        {
                            cmd.Parameters.AddWithValue("@Id", id);
                            cmd.Parameters.AddWithValue("@Barkod", txtYeniBarkod.Text);
                            cmd.Parameters.AddWithValue("@KitapAdi", txtYeniKitapAdi.Text);
                            cmd.Parameters.AddWithValue("@Yazar", txtYeniYazar.Text);
                            cmd.Parameters.AddWithValue("@Kategori", cmbYeniKategori.Text);
                            cmd.Parameters.AddWithValue("@Stok", Convert.ToInt32(txtYeniStok.Text));
                            cmd.ExecuteNonQuery();
                        }
                        SistemLoguEkle("Admin", $"'{txtYeniKitapAdi.Text}' adlı kitap güncellendi.");
                        MessageBox.Show("Kitap başarıyla güncellendi.", "Başarılı", MessageBoxButton.OK, MessageBoxImage.Information);
                    }
                }
                ModalKapat_Click(null, null);
                KitaplariYukle();
            }
            catch (Exception ex)
            {
                MessageBox.Show("İşlem sırasında hata oluştu: " + ex.Message, "Hata", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void txtKitapAra_TextChanged(object sender, TextChangedEventArgs e)
        {
            KitaplariYukle(txtKitapAra.Text, cmbKategoriFiltre.Text);
        }

        private void cmbKategoriFiltre_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (cmbKategoriFiltre.SelectedItem is ComboBoxItem item)
            {
                string kategori = item.Content.ToString();
                KitaplariYukle(txtKitapAra?.Text, kategori);
            }
        }

        private void KitapDuzenle_Click(object sender, RoutedEventArgs e)
        {
            Button btn = sender as Button;
            Kitap secilenKitap = btn?.DataContext as Kitap;
            if (secilenKitap != null)
            {
                gridModalOverlay.Visibility = Visibility.Visible;
                modalKitap.Visibility = Visibility.Visible;
                txtModalKitapBaslik.Text = "Kitap Düzenle";
                btnKitapKaydet.Tag = secilenKitap.Id;

                txtYeniBarkod.Text = secilenKitap.Barkod;
                txtYeniKitapAdi.Text = secilenKitap.KitapAdi;
                txtYeniYazar.Text = secilenKitap.Yazar;
                cmbYeniKategori.Text = secilenKitap.Kategori;
                txtYeniStok.Text = secilenKitap.Stok.ToString();
            }
        }

        private void TumKitaplariSil_Click(object sender, RoutedEventArgs e)
        {
            if (chkOnayIste.IsChecked == true)
            {
                MessageBoxResult cevap = MessageBox.Show("Tüm kitapları silmek istediğinize emin misiniz? Bu işlem geri alınamaz.", "Silme Onayı", MessageBoxButton.YesNo, MessageBoxImage.Warning);
                if (cevap != MessageBoxResult.Yes) return;
            }

            try
            {
                using (MySqlConnection conn = new MySqlConnection(BaglantiStringiOlustur()))
                {
                    conn.Open();
                    string query = dbTuru == "SQLite" ? "DELETE FROM Kitaplar" : "DELETE FROM Kitaplar";
                    using (MySqlCommand cmd = new MySqlCommand(query, conn))
                    {
                        cmd.ExecuteNonQuery();
                    }
                    try
                    {
                        string resetQuery = dbTuru == "SQLite" 
                            ? "DELETE FROM sqlite_sequence WHERE name='Kitaplar'" 
                            : "ALTER TABLE Kitaplar AUTO_INCREMENT = 1";
                        using (MySqlCommand resetCmd = new MySqlCommand(resetQuery, conn))
                        {
                            resetCmd.ExecuteNonQuery();
                        }
                    }
                    catch { }
                    SistemLoguEkle("Admin", "Tüm kitaplar silindi.");
                }
                MessageBox.Show("Tüm kitaplar başarıyla silindi.", "Başarılı", MessageBoxButton.OK, MessageBoxImage.Information);
                KitaplariYukle();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Kitaplar silinirken hata oluştu: " + ex.Message, "Hata", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void KitapSil_Click(object sender, RoutedEventArgs e)
        {
            Button btn = sender as Button;
            Kitap secilenKitap = btn?.DataContext as Kitap;
            if (secilenKitap != null)
            {
                if (chkOnayIste.IsChecked == true)
                {
                    MessageBoxResult cevap = MessageBox.Show($"{secilenKitap.KitapAdi} kitabını silmek istediğinize emin misiniz?", "Silme Onayı", MessageBoxButton.YesNo, MessageBoxImage.Warning);
                    if (cevap != MessageBoxResult.Yes) return;
                }

                try
                {
                    using (MySqlConnection conn = new MySqlConnection(BaglantiStringiOlustur()))
                    {
                        conn.Open();
                        string query = "DELETE FROM Kitaplar WHERE Id = @Id";
                        using (MySqlCommand cmd = new MySqlCommand(query, conn))
                        {
                            cmd.Parameters.AddWithValue("@Id", secilenKitap.Id);
                            cmd.ExecuteNonQuery();
                        }
                        SistemLoguEkle("Admin", $"'{secilenKitap.KitapAdi}' adlı kitap silindi.");
                    }
                    KitaplariYukle();
                    MessageBox.Show("Kitap başarıyla silindi.", "Başarılı", MessageBoxButton.OK, MessageBoxImage.Information);
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Silme hatası: " + ex.Message, "Hata", MessageBoxButton.OK, MessageBoxImage.Error);
                }
            }
        }

        private void KitaplariYukle(string arama = "", string kategori = "Tümü")
        {
            List<Kitap> kitaplar = new List<Kitap>();
            try
            {
                using (MySqlConnection conn = new MySqlConnection(BaglantiStringiOlustur()))
                {
                    conn.Open();
                    string query = "SELECT * FROM Kitaplar WHERE 1=1";
                    if (!string.IsNullOrEmpty(arama))
                    {
                        query += " AND (KitapAdi LIKE @arama OR Yazar LIKE @arama)";
                    }
                    if (!string.IsNullOrEmpty(kategori) && kategori != "Tümü" && kategori != "System.Windows.Controls.ComboBoxItem: Tümü")
                    {
                        query += " AND Kategori = @kategori";
                    }

                    using (MySqlCommand cmd = new MySqlCommand(query, conn))
                    {
                        if (!string.IsNullOrEmpty(arama))
                        {
                            cmd.Parameters.AddWithValue("@arama", "%" + arama + "%");
                        }
                        if (!string.IsNullOrEmpty(kategori) && kategori != "Tümü" && kategori != "System.Windows.Controls.ComboBoxItem: Tümü")
                        {
                            // Clean up ComboBoxItem string if needed
                            string cleanKategori = kategori.Replace("System.Windows.Controls.ComboBoxItem: ", "");
                            cmd.Parameters.AddWithValue("@kategori", cleanKategori);
                        }

                        using (MySqlDataReader reader = cmd.ExecuteReader())
                        {
                            while (reader.Read())
                            {
                                kitaplar.Add(new Kitap
                                {
                                    Id = Convert.ToInt32(reader["Id"]),
                                    Barkod = reader["Barkod"].ToString(),
                                    KitapAdi = reader["KitapAdi"].ToString(),
                                    Yazar = reader["Yazar"].ToString(),
                                    Kategori = reader["Kategori"].ToString(),
                                    Stok = Convert.ToInt32(reader["Stok"])
                                });
                            }
                        }
                    }
                }
            }
            catch (Exception)
            {
                // Veritabanı bağlantısı yoksa veya tablo yoksa liste boş kalır
            }

            if (dgKitaplar != null)
            {
                dgKitaplar.ItemsSource = kitaplar;
            }

            var tbKitap = FindName("txtToplamKitap") as System.Windows.Controls.TextBlock;
            var tbStok = FindName("txtToplamStok") as System.Windows.Controls.TextBlock;
            if (tbKitap != null)
                tbKitap.Text = kitaplar.Count.ToString();
            if (tbStok != null)
                tbStok.Text = kitaplar.Sum(k => k.Stok).ToString();
        }

        // Üye Yönetimi Event Handlers
        private void UyeleriYukle(string adSoyadAra = "", string okulNoAra = "", string sinifAra = "", string barkodAra = "", string telefonAra = "", string epostaAra = "")
        {
            List<Uye> uyeler = new List<Uye>();
            try
            {
                using (MySqlConnection conn = new MySqlConnection(BaglantiStringiOlustur()))
                {
                    conn.Open();
                    string query = "SELECT * FROM Uyeler WHERE 1=1";
                    if (!string.IsNullOrEmpty(adSoyadAra)) query += " AND AdSoyad LIKE @adSoyadAra";
                    if (!string.IsNullOrEmpty(okulNoAra)) query += " AND OkulNo LIKE @okulNoAra";
                    if (!string.IsNullOrEmpty(sinifAra)) query += " AND Sinif LIKE @sinifAra";
                    if (!string.IsNullOrEmpty(barkodAra)) query += " AND Barkod LIKE @barkodAra";
                    if (!string.IsNullOrEmpty(telefonAra)) query += " AND Telefon LIKE @telefonAra";
                    if (!string.IsNullOrEmpty(epostaAra)) query += " AND Eposta LIKE @epostaAra";

                    query += " ORDER BY AdSoyad ASC";

                    using (MySqlCommand cmd = new MySqlCommand(query, conn))
                    {
                        if (!string.IsNullOrEmpty(adSoyadAra)) cmd.Parameters.AddWithValue("@adSoyadAra", "%" + adSoyadAra + "%");
                        if (!string.IsNullOrEmpty(okulNoAra)) cmd.Parameters.AddWithValue("@okulNoAra", "%" + okulNoAra + "%");
                        if (!string.IsNullOrEmpty(sinifAra)) cmd.Parameters.AddWithValue("@sinifAra", "%" + sinifAra + "%");
                        if (!string.IsNullOrEmpty(barkodAra)) cmd.Parameters.AddWithValue("@barkodAra", "%" + barkodAra + "%");
                        if (!string.IsNullOrEmpty(telefonAra)) cmd.Parameters.AddWithValue("@telefonAra", "%" + telefonAra + "%");
                        if (!string.IsNullOrEmpty(epostaAra)) cmd.Parameters.AddWithValue("@epostaAra", "%" + epostaAra + "%");

                        using (MySqlDataReader reader = cmd.ExecuteReader())
                        {
                            while (reader.Read())
                            {
                                uyeler.Add(new Uye
                                {
                                    Id = Convert.ToInt32(reader["Id"]),
                                    Barkod = reader["Barkod"] != DBNull.Value ? reader["Barkod"].ToString() : "",
                                    OkulNo = reader["OkulNo"].ToString(),
                                    AdSoyad = reader["AdSoyad"].ToString(),
                                    Sinif = reader["Sinif"].ToString(),
                                    Telefon = reader["Telefon"].ToString(),
                                    Eposta = reader["Eposta"].ToString(),
                                    KayitTarihi = Convert.ToDateTime(reader["KayitTarihi"])
                                });
                            }
                        }
                    }
                }
            }
            catch (Exception)
            {
                // Veritabanı bağlantısı yoksa liste boş kalır
            }

            if (dgUyeler != null)
            {
                dgUyeler.ItemsSource = uyeler;
            }
            if (txtToplamUye != null)
            {
                txtToplamUye.Text = uyeler.Count.ToString();
            }
        }

        private void UyeFiltre_Changed(object sender, TextChangedEventArgs e)
        {
            if (txtUyeAra != null && txtUyeNoAra != null && txtUyeSinifAra != null)
            {
                UyeleriYukle(
                    txtUyeAra.Text, 
                    txtUyeNoAra.Text, 
                    txtUyeSinifAra.Text,
                    txtUyeBarkodAra?.Text ?? "",
                    txtUyeTelefonAra?.Text ?? "",
                    txtUyeEpostaAra?.Text ?? ""
                );
            }
        }

        private void TumUyeleriSil_Click(object sender, RoutedEventArgs e)
        {
            if (chkOnayIste.IsChecked == true)
            {
                MessageBoxResult cevap = MessageBox.Show("Tüm üyeleri silmek istediğinize emin misiniz? Bu işlem geri alınamaz.", "Silme Onayı", MessageBoxButton.YesNo, MessageBoxImage.Warning);
                if (cevap != MessageBoxResult.Yes) return;
            }

            try
            {
                using (MySqlConnection conn = new MySqlConnection(BaglantiStringiOlustur()))
                {
                    conn.Open();
                    string query = dbTuru == "SQLite" ? "DELETE FROM Uyeler" : "DELETE FROM Uyeler";
                    using (MySqlCommand cmd = new MySqlCommand(query, conn))
                    {
                        cmd.ExecuteNonQuery();
                    }
                    // Auto-increment sıfırla
                    try
                    {
                        string resetQuery = dbTuru == "SQLite" 
                            ? "DELETE FROM sqlite_sequence WHERE name='Uyeler'" 
                            : "ALTER TABLE Uyeler AUTO_INCREMENT = 1";
                        using (MySqlCommand resetCmd = new MySqlCommand(resetQuery, conn))
                        {
                            resetCmd.ExecuteNonQuery();
                        }
                    }
                    catch { }
                    SistemLoguEkle("Admin", "Tüm üyeler silindi.");
                }
                MessageBox.Show("Tüm üyeler başarıyla silindi.", "Başarılı", MessageBoxButton.OK, MessageBoxImage.Information);
                UyeleriYukle();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Üyeler silinirken hata oluştu: " + ex.Message, "Hata", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void YeniUyeEkle_Click(object sender, RoutedEventArgs e)
        {
            gridModalOverlay.Visibility = Visibility.Visible;
            modalUye.Visibility = Visibility.Visible;
            txtModalUyeBaslik.Text = "Yeni Üye Ekle";
            btnUyeKaydet.Tag = "Ekle";
            txtYeniUyeBarkod.Clear();
            txtYeniUyeOkulNo.Clear();
            txtYeniUyeAdSoyad.Clear();
            txtYeniUyeSinif.Clear();
            txtYeniUyeTelefon.Clear();
            txtYeniUyeEposta.Clear();
        }

        private void UyeKaydet_Click(object sender, RoutedEventArgs e)
        {
            if (string.IsNullOrWhiteSpace(txtYeniUyeAdSoyad.Text))
            {
                MessageBox.Show("Lütfen Ad Soyad alanını doldurun.", "Uyarı", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            try
            {
                using (MySqlConnection conn = new MySqlConnection(BaglantiStringiOlustur()))
                {
                    conn.Open();

                    if (btnUyeKaydet.Tag != null && btnUyeKaydet.Tag.ToString() == "Ekle")
                    {
                        string query = "INSERT INTO Uyeler (Barkod, OkulNo, AdSoyad, Sinif, Telefon, Eposta, KayitTarihi) VALUES (@Barkod, @OkulNo, @AdSoyad, @Sinif, @Telefon, @Eposta, @KayitTarihi)";
                        using (MySqlCommand cmd = new MySqlCommand(query, conn))
                        {
                            cmd.Parameters.AddWithValue("@Barkod", string.IsNullOrWhiteSpace(txtYeniUyeBarkod.Text) ? (object)DBNull.Value : txtYeniUyeBarkod.Text);
                            cmd.Parameters.AddWithValue("@OkulNo", txtYeniUyeOkulNo.Text);
                            cmd.Parameters.AddWithValue("@AdSoyad", txtYeniUyeAdSoyad.Text);
                            cmd.Parameters.AddWithValue("@Sinif", txtYeniUyeSinif.Text);
                            cmd.Parameters.AddWithValue("@Telefon", txtYeniUyeTelefon.Text);
                            cmd.Parameters.AddWithValue("@Eposta", txtYeniUyeEposta.Text);
                            cmd.Parameters.AddWithValue("@KayitTarihi", DateTime.Now);
                            cmd.ExecuteNonQuery();
                        }
                        SistemLoguEkle("Admin", $"'{txtYeniUyeAdSoyad.Text}' adlı üye eklendi.");
                        MessageBox.Show("Üye başarıyla eklendi.", "Başarılı", MessageBoxButton.OK, MessageBoxImage.Information);
                    }
                    else
                    {
                        int id = Convert.ToInt32(btnUyeKaydet.Tag);
                        string query = "UPDATE Uyeler SET Barkod=@Barkod, OkulNo=@OkulNo, AdSoyad=@AdSoyad, Sinif=@Sinif, Telefon=@Telefon, Eposta=@Eposta WHERE Id=@Id";
                        using (MySqlCommand cmd = new MySqlCommand(query, conn))
                        {
                            cmd.Parameters.AddWithValue("@Id", id);
                            cmd.Parameters.AddWithValue("@Barkod", string.IsNullOrWhiteSpace(txtYeniUyeBarkod.Text) ? (object)DBNull.Value : txtYeniUyeBarkod.Text);
                            cmd.Parameters.AddWithValue("@OkulNo", txtYeniUyeOkulNo.Text);
                            cmd.Parameters.AddWithValue("@AdSoyad", txtYeniUyeAdSoyad.Text);
                            cmd.Parameters.AddWithValue("@Sinif", txtYeniUyeSinif.Text);
                            cmd.Parameters.AddWithValue("@Telefon", txtYeniUyeTelefon.Text);
                            cmd.Parameters.AddWithValue("@Eposta", txtYeniUyeEposta.Text);
                            cmd.ExecuteNonQuery();
                        }
                        SistemLoguEkle("Admin", $"'{txtYeniUyeAdSoyad.Text}' adlı üye güncellendi.");
                        MessageBox.Show("Üye başarıyla güncellendi.", "Başarılı", MessageBoxButton.OK, MessageBoxImage.Information);
                    }
                }
                ModalKapat_Click(null, null);
                UyeleriYukle();
            }
            catch (Exception ex)
            {
                MessageBox.Show("İşlem sırasında hata oluştu: " + ex.Message, "Hata", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void UyeDuzenle_Click(object sender, RoutedEventArgs e)
        {
            Button btn = sender as Button;
            Uye secilenUye = btn?.DataContext as Uye;
            if (secilenUye != null)
            {
                gridModalOverlay.Visibility = Visibility.Visible;
                modalUye.Visibility = Visibility.Visible;
                txtModalUyeBaslik.Text = "Üye Düzenle";
                btnUyeKaydet.Tag = secilenUye.Id;

                txtYeniUyeBarkod.Text = secilenUye.Barkod;
                txtYeniUyeOkulNo.Text = secilenUye.OkulNo;
                txtYeniUyeAdSoyad.Text = secilenUye.AdSoyad;
                txtYeniUyeSinif.Text = secilenUye.Sinif;
                txtYeniUyeTelefon.Text = secilenUye.Telefon;
                txtYeniUyeEposta.Text = secilenUye.Eposta;
            }
        }

        private void UyeSil_Click(object sender, RoutedEventArgs e)
        {
            Button btn = sender as Button;
            Uye secilenUye = btn?.DataContext as Uye;
            if (secilenUye != null)
            {
                if (chkOnayIste.IsChecked == true)
                {
                    MessageBoxResult cevap = MessageBox.Show($"{secilenUye.AdSoyad} adlı üyeyi silmek istediğinize emin misiniz?", "Silme Onayı", MessageBoxButton.YesNo, MessageBoxImage.Warning);
                    if (cevap != MessageBoxResult.Yes) return;
                }

                try
                {
                    using (MySqlConnection conn = new MySqlConnection(BaglantiStringiOlustur()))
                    {
                        conn.Open();
                        string query = "DELETE FROM Uyeler WHERE Id = @Id";
                        using (MySqlCommand cmd = new MySqlCommand(query, conn))
                        {
                            cmd.Parameters.AddWithValue("@Id", secilenUye.Id);
                            cmd.ExecuteNonQuery();
                        }
                        SistemLoguEkle("Admin", $"'{secilenUye.AdSoyad}' adlı üye silindi.");
                    }
                    UyeleriYukle();
                    MessageBox.Show("Üye başarıyla silindi.", "Başarılı", MessageBoxButton.OK, MessageBoxImage.Information);
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Silme hatası: " + ex.Message, "Hata", MessageBoxButton.OK, MessageBoxImage.Error);
                }
            }
        }

        private void ExceldenIceriAktar_Click(object sender, RoutedEventArgs e)
        {
            Microsoft.Win32.OpenFileDialog openFileDialog = new Microsoft.Win32.OpenFileDialog();
            openFileDialog.Filter = "Excel Dosyaları (*.xls;*.xlsx)|*.xls;*.xlsx|Tüm Dosyalar (*.*)|*.*";
            openFileDialog.Title = "E-Okul Excel Dosyasını Seçin";

            if (openFileDialog.ShowDialog() != true)
            {
                return; // Kullanıcı dosya seçmekten vazgeçti
            }

            string dosyaYolu = openFileDialog.FileName;

            try
            {
                int eklenenSayisi = 0;
                int atlananSayisi = 0;
                string sinifAdi = "";

                // E-Okul XLS dosyaları genelde HTML formatındadır. Önce HTML mi diye kontrol edelim.
                string icerik = "";
                try 
                {
                    icerik = File.ReadAllText(dosyaYolu, System.Text.Encoding.Default);
                } 
                catch { }

                if (!string.IsNullOrEmpty(icerik) && (icerik.IndexOf("<table", StringComparison.OrdinalIgnoreCase) >= 0 || 
                    icerik.IndexOf("<html", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    icerik.IndexOf("<Workbook", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    icerik.IndexOf("ss:Workbook", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    icerik.IndexOf("mso-application", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    icerik.IndexOf("<tr", StringComparison.OrdinalIgnoreCase) >= 0))
                {
                    using (MySqlConnection myConn = new MySqlConnection(BaglantiStringiOlustur()))
                    {
                        myConn.Open();

                        // Sınıf adını bul (Örn: "AMP - 9. Sınıf / B Şubesi...")
                        // Şimdilik sınıf adını boş bırakıyoruz (kullanıcı isteği)
                        sinifAdi = "";

                        // Ayarlardan sütun numaralarını oku (HTML parser için de aynı ayarları kullan)
                        int colNo = 0, colAd = 1, colSoyad = -1, colSinif = 2;
                        int baslangicSatiri = 0;
                        int.TryParse(txtExcelOkulNoSutun.Text, out colNo); colNo = Math.Max(0, colNo - 1);
                        int.TryParse(txtExcelAdSoyadSutun.Text, out colAd); colAd = Math.Max(0, colAd - 1);
                        int.TryParse(txtExcelSinifSutun.Text, out colSinif); colSinif = Math.Max(0, colSinif - 1);
                        int soyadVal = 0;
                        int.TryParse(txtExcelSoyadSutun.Text, out soyadVal);
                        if (soyadVal > 0) colSoyad = soyadVal - 1;
                        int.TryParse(txtExcelBaslangicSatiri.Text, out baslangicSatiri);
                        baslangicSatiri = Math.Max(0, baslangicSatiri - 1);

                        System.Text.RegularExpressions.MatchCollection rows = System.Text.RegularExpressions.Regex.Matches(icerik, @"<(?:tr|Row)\b[^>]*>(.*?)</(?:tr|Row)>", System.Text.RegularExpressions.RegexOptions.Singleline | System.Text.RegularExpressions.RegexOptions.IgnoreCase);
                        int satirSayaci = 0;
                        foreach (System.Text.RegularExpressions.Match row in rows)
                        {
                            // SpreadsheetML Row ss:Index desteği — gerçek satır numarasını takip et
                            var rowIdxMatch = System.Text.RegularExpressions.Regex.Match(row.Value, @"ss:Index=""(\d+)""", System.Text.RegularExpressions.RegexOptions.IgnoreCase);
                            if (rowIdxMatch.Success)
                                satirSayaci = int.Parse(rowIdxMatch.Groups[1].Value) - 1;

                            if (satirSayaci < baslangicSatiri) { satirSayaci++; continue; }
                            satirSayaci++;

                            System.Text.RegularExpressions.MatchCollection cols = System.Text.RegularExpressions.Regex.Matches(row.Groups[1].Value, @"<(?:td|Cell)[^>]*>(.*?)</(?:td|Cell)>", System.Text.RegularExpressions.RegexOptions.Singleline | System.Text.RegularExpressions.RegexOptions.IgnoreCase);

                            // Tüm hücreleri pozisyon bilgisiyle oku (SpreadsheetML ss:Index desteği)
                            List<string> tumHucreler = new List<string>();
                            int currentIndex = 0;
                            foreach (System.Text.RegularExpressions.Match col in cols)
                            {
                                var idxMatch = System.Text.RegularExpressions.Regex.Match(col.Value, @"ss:Index=""(\d+)""", System.Text.RegularExpressions.RegexOptions.IgnoreCase);
                                if (idxMatch.Success)
                                    currentIndex = int.Parse(idxMatch.Groups[1].Value) - 1;

                                while (tumHucreler.Count <= currentIndex)
                                    tumHucreler.Add("");

                                string text = System.Text.RegularExpressions.Regex.Replace(col.Groups[1].Value, "<.*?>", "").Replace("&nbsp;", " ").Trim();
                                tumHucreler[currentIndex] = text;
                                currentIndex++;
                            }

                            // Ayarlardaki sütunlardan veri oku
                            string okulNo = tumHucreler.Count > colNo ? tumHucreler[colNo].Trim() : "";
                            if (string.IsNullOrWhiteSpace(okulNo)) continue;
                            // Sayısal olmayan satırları atla (başlık satırları, "Kız Öğren" gibi çöp veriler)
                            long _okulNoCheck;
                            if (!long.TryParse(okulNo, out _okulNoCheck)) continue;

                            string adSoyad = tumHucreler.Count > colAd ? tumHucreler[colAd].Trim() : "";
                            if (colSoyad >= 0 && tumHucreler.Count > colSoyad)
                            {
                                string soyad = tumHucreler[colSoyad].Trim();
                                if (!string.IsNullOrWhiteSpace(soyad))
                                    adSoyad = adSoyad + " " + soyad;
                            }
                            if (string.IsNullOrWhiteSpace(adSoyad)) continue;

                            string ogrenciSinif = tumHucreler.Count > colSinif ? tumHucreler[colSinif].Trim() : "";

                            // Aynı okul numarası var mı kontrol et
                            string checkQuery = "SELECT COUNT(*) FROM Uyeler WHERE OkulNo = @OkulNo";
                            using (MySqlCommand checkCmd = new MySqlCommand(checkQuery, myConn))
                            {
                                checkCmd.Parameters.AddWithValue("@OkulNo", okulNo);
                                if (Convert.ToInt32(checkCmd.ExecuteScalar()) > 0) 
                                {
                                    atlananSayisi++;
                                    continue;
                                }
                            }

                            string query = "INSERT INTO Uyeler (Barkod, OkulNo, AdSoyad, Sinif, Telefon, Eposta, KayitTarihi) VALUES (NULL, @OkulNo, @AdSoyad, @Sinif, '', '', @KayitTarihi)";
                            using (MySqlCommand insertCmd = new MySqlCommand(query, myConn))
                            {
                                insertCmd.Parameters.AddWithValue("@OkulNo", okulNo);
                                insertCmd.Parameters.AddWithValue("@AdSoyad", adSoyad);
                                insertCmd.Parameters.AddWithValue("@Sinif", ogrenciSinif);
                                insertCmd.Parameters.AddWithValue("@KayitTarihi", DateTime.Now);
                                insertCmd.ExecuteNonQuery();
                                eklenenSayisi++;
                            }
                        }
                    }
                    SistemLoguEkle("Admin", $"E-Okul Excel'inden {eklenenSayisi} üye içe aktarıldı.");
                    if (eklenenSayisi == 0 && atlananSayisi == 0)
                    {
                        MessageBox.Show($"Hiç üye bulunamadı!\n\n[HTML Parser ile okundu]\nSütun ayarları:\n  Okul No sütunu: {txtExcelOkulNoSutun.Text}\n  Ad sütunu: {txtExcelAdSoyadSutun.Text}\n  Sınıf sütunu: {txtExcelSinifSutun.Text}\n  Soyad sütunu: {txtExcelSoyadSutun.Text}\n  Başlangıç satırı: {txtExcelBaslangicSatiri.Text}\n\nAyarlar sayfasından 'Öğrenci Excel Sütun Ayarları' bölümünü kontrol edin.", "Uyarı", MessageBoxButton.OK, MessageBoxImage.Warning);
                    }
                    else
                    {
                        MessageBox.Show($"{eklenenSayisi} üye başarıyla eklendi!\n{atlananSayisi} üye zaten kayıtlı olduğu için atlandı.", "Başarılı", MessageBoxButton.OK, MessageBoxImage.Information);
                    }
                    UyeleriYukle();
                    return;
                }

                // Eğer gerçek Excel ise ExcelDataReader ile dene
                try
                {
                    using (var stream = File.Open(dosyaYolu, FileMode.Open, FileAccess.Read))
                    {
                        using (var reader = ExcelReaderFactory.CreateReader(stream))
                        {
                            System.Data.DataTable dt = new System.Data.DataTable();
                            bool isFirstRow = true;

                            while (reader.Read())
                            {
                                if (isFirstRow)
                                {
                                    for (int i = 0; i < reader.FieldCount; i++)
                                    {
                                        dt.Columns.Add("Column" + i);
                                    }
                                    isFirstRow = false;
                                }

                                System.Data.DataRow row = dt.NewRow();
                                for (int i = 0; i < reader.FieldCount; i++)
                                {
                                    row[i] = reader.GetValue(i);
                                }
                                dt.Rows.Add(row);
                            }

                            if (dt.Rows.Count > 0)
                            {
                                using (MySqlConnection myConn = new MySqlConnection(BaglantiStringiOlustur()))
                                {
                                    myConn.Open();

                                    int colNo = 0, colAd = 1, colSoyad = -1, colSinif = 2;
                                    int.TryParse(txtExcelOkulNoSutun.Text, out colNo); colNo = Math.Max(0, colNo - 1);
                                    int.TryParse(txtExcelAdSoyadSutun.Text, out colAd); colAd = Math.Max(0, colAd - 1);
                                    int.TryParse(txtExcelSinifSutun.Text, out colSinif); colSinif = Math.Max(0, colSinif - 1);
                                    int soyadVal = 0;
                                    int.TryParse(txtExcelSoyadSutun.Text, out soyadVal);
                                    if (soyadVal > 0) colSoyad = soyadVal - 1;

                                    // Başlık satırını otomatik bul ("Öğrenci No", "Adı" gibi sütun başlıklarını ara)
                                    int startRow = 0;
                                    for (int sr = 0; sr < Math.Min(100, dt.Rows.Count); sr++)
                                    {
                                        bool baslikBulundu = false;
                                        for (int c = 0; c < dt.Columns.Count; c++)
                                        {
                                            string cellText = (dt.Rows[sr][c]?.ToString() ?? "").Trim();
                                            string cellLower = cellText.ToLowerInvariant();
                                            if (cellLower.Contains("öğrenci no") || cellLower == "okul no")
                                            {
                                                colNo = c;
                                                baslikBulundu = true;
                                            }
                                            else if (cellLower == "adı" || cellLower == "adi" || cellLower == "ad")
                                                colAd = c;
                                            else if (cellLower == "soyadı" || cellLower == "soyadi" || cellLower == "soyad")
                                                colSoyad = c;
                                            else if (cellLower == "sınıf" || cellLower == "sinif" || cellLower == "sınıfı")
                                                colSinif = c;
                                        }
                                        if (baslikBulundu)
                                        {
                                            startRow = sr + 1;
                                            break;
                                        }
                                    }

                                    for (int i = startRow; i < dt.Rows.Count; i++)
                                    {
                                        System.Data.DataRow row = dt.Rows[i];

                                        if (row.ItemArray.Length > colNo && row.ItemArray.Length > colAd)
                                        {
                                            string okulNo = row[colNo]?.ToString().Trim();
                                            string adSoyad = row[colAd]?.ToString().Trim();
                                            if (colSoyad >= 0 && row.ItemArray.Length > colSoyad)
                                            {
                                                string soyad = row[colSoyad]?.ToString().Trim();
                                                if (!string.IsNullOrWhiteSpace(soyad))
                                                    adSoyad = adSoyad + " " + soyad;
                                            }
                                            string ogrenciSinif = "";
                                            if (row.ItemArray.Length > colSinif)
                                                ogrenciSinif = row[colSinif]?.ToString().Trim();

                                            if (string.IsNullOrWhiteSpace(okulNo) || string.IsNullOrWhiteSpace(adSoyad))
                                                continue;
                                            // Sayısal olmayan satırları atla (başlık satırları)
                                            long _okulNoCheck;
                                            if (!long.TryParse(okulNo, out _okulNoCheck)) continue;

                                            string checkQuery = "SELECT COUNT(*) FROM Uyeler WHERE OkulNo = @OkulNo";
                                            using (MySqlCommand checkCmd = new MySqlCommand(checkQuery, myConn))
                                            {
                                                checkCmd.Parameters.AddWithValue("@OkulNo", okulNo);
                                                if (Convert.ToInt32(checkCmd.ExecuteScalar()) > 0) 
                                                {
                                                    atlananSayisi++;
                                                    continue;
                                                }
                                            }

                                            string query = "INSERT INTO Uyeler (Barkod, OkulNo, AdSoyad, Sinif, Telefon, Eposta, KayitTarihi) VALUES (NULL, @OkulNo, @AdSoyad, @Sinif, '', '', @KayitTarihi)";
                                            using (MySqlCommand insertCmd = new MySqlCommand(query, myConn))
                                            {
                                                insertCmd.Parameters.AddWithValue("@OkulNo", okulNo);
                                                insertCmd.Parameters.AddWithValue("@AdSoyad", adSoyad);
                                                insertCmd.Parameters.AddWithValue("@Sinif", ogrenciSinif);
                                                insertCmd.Parameters.AddWithValue("@KayitTarihi", DateTime.Now);
                                                insertCmd.ExecuteNonQuery();
                                                eklenenSayisi++;
                                            }
                                        }
                                    }
                                    SistemLoguEkle("Admin", $"Excel'den {eklenenSayisi} üye içe aktarıldı.");
                                    if (eklenenSayisi == 0 && atlananSayisi == 0)
                                    {
                                        string ilkSatir = "";
                                        if (dt.Rows.Count > 0)
                                        {
                                            var parcalar = new List<string>();
                                            for (int c = 0; c < Math.Min(6, dt.Rows[0].ItemArray.Length); c++)
                                                parcalar.Add($"[{c + 1}]=\"{dt.Rows[0][c]}\"");
                                            ilkSatir = string.Join(", ", parcalar);
                                        }
                                        MessageBox.Show($"Hiç üye bulunamadı!\n\n[ExcelDataReader ile okundu]\nToplam satır: {dt.Rows.Count}, Sütun: {dt.Columns.Count}\nSütun ayarları:\n  Okul No sütunu: {colNo + 1}\n  Ad sütunu: {colAd + 1}\n  Sınıf sütunu: {colSinif + 1}\n  Soyad sütunu: {(colSoyad >= 0 ? (colSoyad + 1).ToString() : "Yok")}\nİlk satır verisi: {ilkSatir}\n\nAyarlar sayfasından 'Öğrenci Excel Sütun Ayarları' bölümünü kontrol edin.", "Uyarı", MessageBoxButton.OK, MessageBoxImage.Warning);
                                    }
                                    else
                                    {
                                        MessageBox.Show($"{eklenenSayisi} üye Excel'den başarıyla çekildi!\n{atlananSayisi} üye zaten kayıtlı olduğu için atlandı.", "Başarılı", MessageBoxButton.OK, MessageBoxImage.Information);
                                    }
                                }
                            }
                        }
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Excel okunurken hata oluştu: " + ex.Message + "\n\nNot: Dosyayı açıp 'Farklı Kaydet' diyerek CSV olarak kaydedip manuel eklemeyi deneyebilirsiniz.", "Hata", MessageBoxButton.OK, MessageBoxImage.Error);
                }
                UyeleriYukle();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Excel okunurken hata oluştu: " + ex.Message + "\n\nNot: Dosyayı açıp 'Farklı Kaydet' diyerek CSV olarak kaydedip manuel eklemeyi deneyebilirsiniz.", "Hata", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
    }

    public class Kitap
    {
        public int Id { get; set; }
        public string Barkod { get; set; }
        public string KitapAdi { get; set; }
        public string Yazar { get; set; }
        public string Kategori { get; set; }
        public int Stok { get; set; }
    }

    public class KitapIslem
    {
        public int Id { get; set; }
        public string IslemTarihi { get; set; }
        public string TeslimTarihi { get; set; }
        public string Barkod { get; set; }
        public string KitapAdi { get; set; }
        public string UyeAdi { get; set; }
        public string OkulNo { get; set; }
        public string Sinif { get; set; }
        public string AksiyonMetni { get; set; }
        public string Durum { get; set; }
        public string DurumRenkKod { get; set; }

        public SolidColorBrush DurumRenk
        {
            get
            {
                try
                {
                    return (SolidColorBrush)new BrushConverter().ConvertFrom(DurumRenkKod);
                }
                catch
                {
                    return Brushes.Gray;
                }
            }
        }
    }

    public class DashKitapIstatistik
    {
        public string KitapAdi { get; set; }
        public int OduncSayisi { get; set; }
    }

    public class DashUyeIstatistik
    {
        public string UyeAdi { get; set; }
        public string Sinif { get; set; }
        public int OduncSayisi { get; set; }
    }
}

namespace KÜTÜPHANE_WPF.Data
{
    // Bu sınıflar mevcut MySQL kodlarını hiç değiştirmeden arka planda SQLite'a çevirir
    public class MySqlConnection : IDisposable
    {
        public DbConnection ActualConnection { get; }
        public MySqlConnection(string connectionString)
        {
            if (MainWindow.dbTuru == "SQLite")
            {
                string dbName = "Kutuphane";
                var match = System.Text.RegularExpressions.Regex.Match(connectionString, @"Database=([^;]+)");
                if (match.Success) dbName = match.Groups[1].Value;

                string dbPath = System.IO.Path.Combine(AppDomain.CurrentDomain.BaseDirectory, dbName + ".db");
                ActualConnection = new System.Data.SQLite.SQLiteConnection($"Data Source={dbPath};Version=3;");
            }
            else
            {
                ActualConnection = new MySql.Data.MySqlClient.MySqlConnection(connectionString);
            }
        }
        public void Open() => ActualConnection.Open();
        public void Dispose() => ActualConnection.Dispose();
    }

    public class MySqlCommand : IDisposable
    {
        public DbCommand ActualCommand { get; }
        public MySqlCommand(string query, MySqlConnection conn)
        {
            ActualCommand = conn.ActualConnection.CreateCommand();

            if (MainWindow.dbTuru == "SQLite")
            {
                // MySQL sorgularını anında SQLite formatına çevirir
                query = query.Replace("INT AUTO_INCREMENT PRIMARY KEY", "INTEGER PRIMARY KEY AUTOINCREMENT");
                query = query.Replace("ON DUPLICATE KEY UPDATE SonGirisTarihi = @tarih", "");
                if (query.TrimStart().StartsWith("INSERT INTO AdminOturum"))
                    query = query.Replace("INSERT INTO", "INSERT OR REPLACE INTO");
                query = query.Replace("DATE_ADD(TeslimTarihi, INTERVAL 15 DAY)", "datetime(TeslimTarihi, '+15 days')");
                query = query.Replace("AFTER Id", "");
            }

            ActualCommand.CommandText = query;
        }
        public MySqlParameterCollection Parameters => new MySqlParameterCollection(ActualCommand);
        public object ExecuteScalar() => ActualCommand.ExecuteScalar();
        public int ExecuteNonQuery() => ActualCommand.ExecuteNonQuery();
        public MySqlDataReader ExecuteReader() => new MySqlDataReader(ActualCommand.ExecuteReader());
        public void Dispose() => ActualCommand.Dispose();
    }

    public class MySqlParameterCollection
    {
        private DbCommand _cmd;
        public MySqlParameterCollection(DbCommand cmd) { _cmd = cmd; }
        public void AddWithValue(string name, object value)
        {
            var param = _cmd.CreateParameter();
            param.ParameterName = name;
            param.Value = value ?? DBNull.Value;
            _cmd.Parameters.Add(param);
        }
    }

    public class MySqlDataReader : IDisposable
    {
        private DbDataReader _reader;
        public MySqlDataReader(DbDataReader reader) { _reader = reader; }
        public bool Read() => _reader.Read();
        public object this[string name] => _reader[name];
        public void Dispose() => _reader.Dispose();
    }
}
