using Microsoft.Data.SqlClient;
using System.Data;
using System.Globalization;
using System.Text;
using ClosedXML.Excel;
using Newtonsoft.Json;

namespace BakiyeDenetimBotu
{
    // API'den gelen veriyi karşılamak için model sınıfı
    public class HarcamaModel
    {
        public int KartID { get; set; }
        public decimal HarcananTutar { get; set; }
        public string PersonelAd { get; set; }
    }

    class Program
    {
        
        static string connectionString = "Server=.;Database=FİRMA2;Trusted_Connection=True;TrustServerCertificate=True;";

        static async Task Main(string[] args)
        {
            Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);

            while (true)
            {
                Console.Clear();
                Console.ForegroundColor = ConsoleColor.Cyan;
               
                Console.ResetColor();
                Console.WriteLine("1. Yeni Kart Tanımla");
                Console.WriteLine("2. Bakiye Yükle (Para Yatır)");
                Console.WriteLine("3. Harcama Yap (Manuel)");
                Console.WriteLine("4. İşlem İptal / İade Yap");
                Console.WriteLine("5. Harcama Geçmişini Gör");
                Console.WriteLine("6. SİSTEMİ DENETLE (Otomatik Bot)");
                Console.WriteLine("7. DENETİM RAPORU OLUŞTUR (Excel)");
                Console.WriteLine("8. API'DEN TEKİL VERİ ÇEK VE İŞLE");
                Console.WriteLine("9. CANLI İZLEME MODUNU BAŞLAT (Oto-Pilot)");
                Console.WriteLine("10. Çıkış");
                Console.Write("\nSeçiminiz: ");

                string secim = Console.ReadLine();

                switch (secim)
                {
                    case "1": KartTanimla(); break;
                    case "2": BakiyeYukle(); break;
                    case "3": HarcamaYap(); break;
                    case "4": IslemIptalVeIade(); break;
                    case "5": HarcamaGecmisiListele(); break;
                    case "6": BakiyeKontrolEt(); break;
                    case "7": DenetimRaporuExcelOlustur(); break;
                    case "8": await ApiGuncellemeYap(); break;
                    case "9": await CanliIzlemeModu(); break;
                    case "10": return;
                    default: Console.WriteLine("Geçersiz seçim!"); break;
                }
                Console.WriteLine("\nDevam etmek için bir tuşa basın...");
                Console.ReadKey();
            }
        }

        
        static async Task CanliIzlemeModu()
        {
            Console.Clear();
            Console.ForegroundColor = ConsoleColor.Magenta;
            Console.WriteLine(">>> AuditGuard Canlı İzleme Modu Aktif");
            Console.WriteLine(">>> Durdurmak için 'ESC' tuşuna basın...\n");
            Console.ResetColor();

            while (true)
            {
                if (Console.KeyAvailable && Console.ReadKey(true).Key == ConsoleKey.Escape) break;

                await ApiGuncellemeYap(); 
                BakiyeKontrolEt();        

                Console.WriteLine($"\n[SİSTEM] Bekleniyor... {DateTime.Now:HH:mm:ss}");
                await Task.Delay(5000); // 5 saniyede bir tekrarla
            }
        }

        
        static void HarcamaYap(int apiId = 0, decimal apiTutar = 0)
        {
            try
            {
                int id = apiId != 0 ? apiId : 0;
                decimal tutar = apiTutar != 0 ? apiTutar : 0;

                if (apiId == 0)
                {
                    Console.Write("Kart ID: "); id = int.Parse(Console.ReadLine());
                    Console.Write("Tutar: "); tutar = decimal.Parse(Console.ReadLine());
                }

                using (SqlConnection conn = new SqlConnection(connectionString))
                {
                    conn.Open();

                    
                    SqlCommand fraudCmd = new SqlCommand("SELECT COUNT(*) FROM Harcamalar WHERE KartID = @id AND IslemTarihi > DATEADD(minute, -1, GETDATE())", conn);
                    fraudCmd.Parameters.AddWithValue("@id", id);
                    if ((int)fraudCmd.ExecuteScalar() >= 3)
                    {
                        Console.ForegroundColor = ConsoleColor.Red;
                        Console.WriteLine("\n[GÜVENLİK] Şüpheli işlem yoğunluğu! İşlem engellendi.");
                        Console.ResetColor();
                        return;
                    }

                    SqlCommand checkCmd = new SqlCommand("SELECT MevcutBakiye, PersonelAd FROM Kartlar WHERE ID = @id", conn);
                    checkCmd.Parameters.AddWithValue("@id", id);
                    using (SqlDataReader reader = checkCmd.ExecuteReader())
                    {
                        if (reader.Read())
                        {
                            decimal suAnkiBakiye = reader.GetDecimal(0);
                            string personel = reader.GetString(1);
                            reader.Close();

                            if (tutar > suAnkiBakiye)
                            {
                                Console.WriteLine($"[RED] Yetersiz Bakiye! {personel}");
                                return;
                            }

                            
                            new SqlCommand($"INSERT INTO Harcamalar (KartID, HarcananTutar, IslemTarihi) VALUES ({id}, {tutar.ToString(CultureInfo.InvariantCulture)}, GETDATE())", conn).ExecuteNonQuery();
                            new SqlCommand($"UPDATE Kartlar SET OncekiBakiye = MevcutBakiye, MevcutBakiye = MevcutBakiye - {tutar.ToString(CultureInfo.InvariantCulture)} WHERE ID = {id}", conn).ExecuteNonQuery();

                            Console.ForegroundColor = ConsoleColor.Green;
                            Console.WriteLine($"[ONAY] {personel} | Tutar: {tutar} TL | İşlem Kaydedildi.");
                            Console.ResetColor();
                        }
                    }
                }
            }
            catch (Exception ex) { Console.WriteLine("Hata: " + ex.Message); }
        }

        
        static async Task ApiGuncellemeYap()
        {
            using (HttpClient client = new HttpClient())
            {
                try
                {
                    string url = "https://localhost:7226/api/Audit/son-islem";
                    var response = await client.GetStringAsync(url);
                    var islem = Newtonsoft.Json.JsonConvert.DeserializeObject<HarcamaModel>(response);

                    if (islem != null)
                    {
                        Console.WriteLine($"\n[API] Veri Yakalandı: {islem.PersonelAd}");
                        HarcamaYap(islem.KartID, islem.HarcananTutar);
                    }
                }
                catch (Exception ex) { Console.WriteLine("[API HATASI] " + ex.Message); }
            }
        }

        
        static void DenetimRaporuExcelOlustur()
        {
            try
            {
                using (SqlConnection conn = new SqlConnection(connectionString))
                {
                    conn.Open();
                    string sql = @"SELECT h.ID, k.PersonelAd, h.HarcananTutar, h.HataMesaji, h.DenetimTarihi 
                                   FROM Harcamalar h JOIN Kartlar k ON h.KartID = k.ID WHERE h.IslemDurumu = 0";
                    SqlDataAdapter da = new SqlDataAdapter(sql, conn);
                    DataTable dt = new DataTable();
                    da.Fill(dt);

                    using (var workbook = new XLWorkbook())
                    {
                        workbook.Worksheets.Add(dt, "Denetim Raporu");
                        string path = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Desktop), $"AuditGuard_{DateTime.Now:yyyyMMdd}.xlsx");
                        workbook.SaveAs(path);
                        Console.WriteLine($"\n[BAŞARILI] Rapor Masaüstüne kaydedildi: {path}");
                    }
                }
            }
            catch (Exception ex) { Console.WriteLine("Excel Hatası: " + ex.Message); }
        }

       
        static void BakiyeKontrolEt()
        {
            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                conn.Open();
                string sql = "SELECT h.ID, h.HarcananTutar, k.OncekiBakiye, k.MevcutBakiye, k.PersonelAd FROM Harcamalar h JOIN Kartlar k ON h.KartID = k.ID WHERE h.IslemDurumu IS NULL";
                SqlCommand cmd = new SqlCommand(sql, conn);
                using (SqlDataReader reader = cmd.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        int id = reader.GetInt32(0);
                        decimal harcanan = reader.GetDecimal(1);
                        decimal onceki = reader.GetDecimal(2);
                        decimal mevcut = reader.GetDecimal(3);
                        bool ok = (onceki - harcanan == mevcut);
                        string msg = ok ? "Doğrulandı" : "Hata: Bakiye Uyuşmazlığı";

                        GuncelleDurum(id, ok, msg);
                        Console.WriteLine(ok ? $"[OK] İşlem {id} doğrulandı." : $"[HATA] İşlem {id} hatalı!");
                    }
                }
            }
        }

        static void GuncelleDurum(int id, bool durum, string mesaj)
        {
            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                conn.Open();
                string sql = "UPDATE Harcamalar SET IslemDurumu = @durum, HataMesaji = @mesaj, DenetimTarihi = GETDATE() WHERE ID = @id";
                SqlCommand cmd = new SqlCommand(sql, conn);
                cmd.Parameters.AddWithValue("@durum", durum);
                cmd.Parameters.AddWithValue("@mesaj", mesaj);
                cmd.Parameters.AddWithValue("@id", id);
                cmd.ExecuteNonQuery();
            }
        }

        static void KartTanimla()
        {
            Console.Write("Ad Soyad: "); string ad = Console.ReadLine();
            Console.Write("Kart No: "); string no = Console.ReadLine();
            Console.Write("Bakiye: "); decimal bakiye = decimal.Parse(Console.ReadLine());
            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                conn.Open();
                SqlCommand cmd = new SqlCommand("INSERT INTO Kartlar (PersonelAd, KartNo, OncekiBakiye, MevcutBakiye) VALUES (@ad, @no, 0, @bakiye)", conn);
                cmd.Parameters.AddWithValue("@ad", ad); cmd.Parameters.AddWithValue("@no", no); cmd.Parameters.AddWithValue("@bakiye", bakiye);
                cmd.ExecuteNonQuery();
                Console.WriteLine("Kart oluşturuldu.");
            }
        }

        static void BakiyeYukle()
        {
            Console.Write("Kart ID: "); int id = int.Parse(Console.ReadLine());
            Console.Write("Tutar: "); decimal tutar = decimal.Parse(Console.ReadLine());
            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                conn.Open();
                new SqlCommand($"UPDATE Kartlar SET OncekiBakiye = MevcutBakiye, MevcutBakiye = MevcutBakiye + {tutar.ToString(CultureInfo.InvariantCulture)} WHERE ID = {id}", conn).ExecuteNonQuery();
                Console.WriteLine("Bakiye yüklendi.");
            }
        }

        static void IslemIptalVeIade()
        {
            Console.Write("İptal Edilecek ID: "); int islemId = int.Parse(Console.ReadLine());
            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                conn.Open();
                SqlTransaction t = conn.BeginTransaction();
                try
                {
                    SqlCommand cmd = new SqlCommand("SELECT KartID, HarcananTutar FROM Harcamalar WHERE ID = @id", conn, t);
                    cmd.Parameters.AddWithValue("@id", islemId);
                    SqlDataReader r = cmd.ExecuteReader();
                    if (r.Read())
                    {
                        int kId = r.GetInt32(0); decimal tutar = r.GetDecimal(1); r.Close();
                        new SqlCommand($"UPDATE Kartlar SET OncekiBakiye = MevcutBakiye, MevcutBakiye = MevcutBakiye + {tutar.ToString(CultureInfo.InvariantCulture)} WHERE ID = {kId}", conn, t).ExecuteNonQuery();
                        new SqlCommand($"UPDATE Harcamalar SET IslemDurumu = 1, HataMesaji = 'IPTAL' WHERE ID = {islemId}", conn, t).ExecuteNonQuery();
                        t.Commit(); Console.WriteLine("İade yapıldı.");
                    }
                }
                catch { t.Rollback(); }
            }
        }

        static void HarcamaGecmisiListele()
        {
            Console.Write("Kart ID: "); int id = int.Parse(Console.ReadLine());
            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                conn.Open();
                SqlDataReader r = new SqlCommand($"SELECT TOP 10 ID, HarcananTutar FROM Harcamalar WHERE KartID = {id} ORDER BY ID DESC", conn).ExecuteReader();
                while (r.Read()) Console.WriteLine($"ID: {r[0]} | Tutar: {r[1]} TL");
            }
        }

        //static void TeamsBildirimGonder(string p, string m) => Console.WriteLine($"[TEAMS] {p}: {m}");
    }
}