using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Windows.Forms;

namespace BesiTakip
{
    
    public class OdemeForm : Form
    {
        readonly string adres;   
        readonly int yil;        
        readonly Color koyuYesil = Color.FromArgb(27, 67, 50);
        readonly Color kirmizi = Color.FromArgb(176, 42, 55);

      
        DataGridView liste, gecmis;
     

        TextBox ara, elden, iban, aciklama;
        DateTimePicker tarih;
        Label secili, lblToplam, lblOdenen, lblKalan, lblDetay, lblHisse, lblHesap, bilgi;

        int musteriId;      
        string musteriAd;
        decimal? kalan;     
                            
        int? seciliHayvanId;
        
        int? duzenlenenOdemeId = null;
        public OdemeForm(string adres, int yil)
        {
            this.adres = adres;
            this.yil = yil;
            EkraniKur();                  
            Shown += (s, e) => Sifirla(); 
        }

       
        void EkraniKur()
        {
            Text = "Hesap Al";
            
            Size = new Size(
                (int)(Screen.PrimaryScreen.WorkingArea.Width * 0.80),
                (int)(Screen.PrimaryScreen.WorkingArea.Height * 0.80)
            );

            StartPosition = FormStartPosition.CenterScreen;
            WindowState = FormWindowState.Normal;
            FormBorderStyle = FormBorderStyle.Sizable;
            MaximizeBox = true;
            MinimizeBox = true;
            
            var anaPanel = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 6,
                BackColor = Color.White
            };

           
            anaPanel.ColumnStyles.Add(
                new ColumnStyle(SizeType.Percent, 100)
            );

            
            anaPanel.RowStyles.Add(new RowStyle(SizeType.Absolute, 55));  
            anaPanel.RowStyles.Add(new RowStyle(SizeType.Absolute, 250)); 
            anaPanel.RowStyles.Add(new RowStyle(SizeType.Absolute, 165)); 

            anaPanel.RowStyles.Add(new RowStyle(SizeType.Absolute, 135)); 
            anaPanel.RowStyles.Add(new RowStyle(SizeType.Percent, 100));  
            anaPanel.RowStyles.Add(new RowStyle(SizeType.Absolute, 48));  
            Font = new Font("Segoe UI", 10);
            Font = new Font("Segoe UI", 10);
            BackColor = Color.White;

           
            var ust = new Panel { Dock = DockStyle.Top, Height = 55 };
            ust.Controls.Add(new Label { Text = "Ara:", Location = new Point(15, 15), AutoSize = true, Font = new Font("Segoe UI", 12) });
            ara = new TextBox { Location = new Point(65, 12), Width = 330, Font = new Font("Segoe UI", 13) };
            ara.TextChanged += (s, e) => { KisiyiBirak(); Listele(); };  // yazdıkça süz
            ara.KeyDown += AramaTusu;
            bilgi = new Label { Location = new Point(410, 8), Size = new Size(475, 42), ForeColor = Color.Green, TextAlign = ContentAlignment.MiddleLeft };
            ust.Controls.Add(ara);
            ust.Controls.Add(bilgi);

            

            liste = TabloYap();
            liste.Dock = DockStyle.Fill;

            
            liste.Height = 250;

           
            liste.RowTemplate.Height = 38;
            liste.ColumnHeadersHeight = 42;

            
            liste.DefaultCellStyle.Font = new Font("Segoe UI", 11);
            liste.ColumnHeadersDefaultCellStyle.Font =
                new Font("Segoe UI", 11, FontStyle.Bold);

            
            liste.AlternatingRowsDefaultCellStyle.BackColor =
                Color.FromArgb(242, 246, 243);

            liste.DefaultCellStyle.ForeColor =
                Color.FromArgb(40, 40, 40);

            
            liste.DefaultCellStyle.SelectionBackColor =
                Color.FromArgb(82, 121, 111);

            liste.DefaultCellStyle.SelectionForeColor = Color.White;

           
            liste.CellClick += (s, e) =>
            {
                if (e.RowIndex >= 0)
                    Sec();
            };


            
            var ozet = new Panel { Dock = DockStyle.Fill, Height = 165, BackColor = Color.FromArgb(244, 246, 244) };
            secili = new Label { Location = new Point(15, 5), Size = new Size(870, 28), Font = new Font("Segoe UI", 13, FontStyle.Bold) };
            ozet.Controls.Add(secili);
            lblToplam = Kutu(ozet, "TOPLAM", 15, Color.Black);
            lblOdenen = Kutu(ozet, "ÖDENEN", 310, koyuYesil);
            lblKalan = Kutu(ozet, "KALAN", 605, kirmizi);
            lblDetay = new Label { Location = new Point(310, 102), Size = new Size(290, 22) };
            lblHisse = new Label { Location = new Point(15, 132), Size = new Size(870, 28) };
            ozet.Controls.Add(lblDetay);
            ozet.Controls.Add(lblHisse);

            
            
            
            var islem = new Panel { Dock = DockStyle.Fill, Height = 135 };
            islem.Controls.Add(new Label { Text = "ELDEN (₺)", Location = new Point(15, 8), AutoSize = true });
            islem.Controls.Add(new Label { Text = "IBAN (₺)", Location = new Point(260, 8), AutoSize = true });
            islem.Controls.Add(new Label { Text = "Tarih", Location = new Point(505, 8), AutoSize = true });
            islem.Controls.Add(new Label { Text = "Not", Location = new Point(645, 8), AutoSize = true });

            lblHesap = new Label { Location = new Point(15, 75), Size = new Size(480, 50), Font = new Font("Segoe UI", 12, FontStyle.Bold), TextAlign = ContentAlignment.MiddleLeft };
            elden = ParaKutusu(15);
            iban = ParaKutusu(260);
            tarih = new DateTimePicker { Location = new Point(505, 34), Width = 125, Format = DateTimePickerFormat.Short };
            aciklama = new TextBox { Location = new Point(645, 34), Width = 240, MaxLength = 200 };

            islem.Controls.Add(elden);
            islem.Controls.Add(iban);
            islem.Controls.Add(tarih);
            islem.Controls.Add(aciklama);
            islem.Controls.Add(lblHesap);
          
            islem.Controls.Add(Buton("Kalan", 160, 30, 75, 34, Color.DimGray, (s, e) => KalaniYaz(elden, iban)));
            islem.Controls.Add(Buton("Kalan", 405, 30, 75, 34, Color.DimGray, (s, e) => KalaniYaz(iban, elden)));
            islem.Controls.Add(Buton("KAYDET", 505, 75, 380, 50, koyuYesil, (s, e) => Kaydet()));

            
       
            gecmis = TabloYap();

            
            var silPanel = new Panel { Dock = DockStyle.Fill, Height = 48 };

            silPanel.Controls.Add(
                Buton("Ödemeyi Sil", 740, 6, 145, 35, kirmizi, OdemeSil)
            );
            
            silPanel.Controls.Add(
                Buton("Ödemeyi Düzenle", 570, 6, 160, 35, koyuYesil, OdemeDuzenle)
            );
            
            anaPanel.Controls.Add(ust, 0, 0);
            anaPanel.Controls.Add(liste, 0, 1);
            anaPanel.Controls.Add(ozet, 0, 2);

            anaPanel.Controls.Add(islem, 0, 3);
            anaPanel.Controls.Add(gecmis, 0, 4);
            anaPanel.Controls.Add(silPanel, 0, 5);

            
            Controls.Add(anaPanel);
        }

       
        TextBox ParaKutusu(int x)
        {
            var kutu = new TextBox { Location = new Point(x, 32), Width = 140, Font = new Font("Segoe UI", 14) };
            kutu.TextChanged += (s, e) => Hesapla();   
            kutu.KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; Kaydet(); }
            };
            return kutu;
        }

       
        Label Kutu(Panel panel, string baslik, int x, Color renk)
        {
            panel.Controls.Add(new Label { Text = baslik, Location = new Point(x, 38), AutoSize = true });
            var deger = new Label { Location = new Point(x, 58), Size = new Size(285, 42), Font = new Font("Segoe UI", 22, FontStyle.Bold), ForeColor = renk };
            panel.Controls.Add(deger);
            return deger;
        }

        
        DataGridView TabloYap()
        {
            var g = new DataGridView
            {
                Dock = DockStyle.Fill,
                ReadOnly = true,
                AllowUserToAddRows = false,
                AllowUserToResizeRows = false,
                RowHeadersVisible = false,
                MultiSelect = false,
                BackgroundColor = Color.White,
                BorderStyle = BorderStyle.None,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                EnableHeadersVisualStyles = false,
                ColumnHeadersHeight = 32,
                ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing
            };
            g.RowTemplate.Height = 28;
            g.ColumnHeadersDefaultCellStyle.BackColor = koyuYesil;
            g.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
            g.ColumnHeadersDefaultCellStyle.SelectionBackColor = koyuYesil;
            g.DefaultCellStyle.SelectionBackColor = Color.FromArgb(82, 121, 111);
            return g;
        }

        
        Button Buton(string yazi, int x, int y, int en, int boy, Color renk, EventHandler tiklaninca)
        {
            var b = new Button
            {
                Text = yazi,
                Location = new Point(x, y),
                Size = new Size(en, boy),
                BackColor = renk,
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 11, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            b.Click += tiklaninca;
            return b;
        }

        
        DataTable Sorgu(string sql, params object[] p)
        {
            using (var baglanti = new SqlConnection(adres))
            using (var komut = new SqlCommand(sql, baglanti))
            {
                for (int i = 0; i < p.Length; i += 2)
                    komut.Parameters.AddWithValue((string)p[i], p[i + 1]);
                var tablo = new DataTable();
                new SqlDataAdapter(komut).Fill(tablo);
                return tablo;
            }
        }

        
        void Sifirla()
        {
            ara.Clear();
            KisiyiBirak();
            Listele();
            ara.Focus();
        }

        

        void KisiyiBirak()
        {
          
            musteriId = 0;
            musteriAd = "";
            seciliHayvanId = null;

            elden.Clear();
            iban.Clear();
            aciklama.Clear();

          
            tarih.Value = DateTime.Today;

          

            
            OzetDoldur();
        }

       
        void Listele()
        {
            liste.DataSource = Sorgu(@"
        WITH HayvanMusterileri AS
        (
            SELECT
    h.HayvanNo,
    h.HayvanId,
    MIN(s.HisseNo) AS IlkHisseNo,
    s.MusteriId,
                COUNT(*) AS HisseAdedi,
                m.AdSoyad,
                m.Telefon
            FROM Hisseler s
            INNER JOIN Hayvanlar h ON h.HayvanId = s.HayvanId
            INNER JOIN Musteriler m ON m.MusteriId = s.MusteriId
            WHERE h.Yil = @yil
           GROUP BY
    h.HayvanNo,
    h.HayvanId,
    s.MusteriId,
    m.AdSoyad,
    m.Telefon
        ),
        SadeceOdemeYapanlar AS
        (
           
                SELECT
    NULL AS HayvanNo,
    NULL AS HayvanId,
    NULL AS IlkHisseNo,
    m.MusteriId,
                0 AS HisseAdedi,
                m.AdSoyad,
                m.Telefon
            FROM Musteriler m
            WHERE EXISTS
            (
                SELECT 1
                FROM Odemeler o
                WHERE o.MusteriId = m.MusteriId
                  AND o.Yil = @yil
            )
            AND NOT EXISTS
            (
                SELECT 1
                FROM Hisseler s
                INNER JOIN Hayvanlar h ON h.HayvanId = s.HayvanId
                WHERE s.MusteriId = m.MusteriId
                  AND h.Yil = @yil
            )
        ),
        TumMusteriler AS
        (
            SELECT * FROM HayvanMusterileri
            UNION ALL
            SELECT * FROM SadeceOdemeYapanlar
        )
        SELECT
            ROW_NUMBER() OVER
            (
                ORDER BY
                    CASE WHEN HayvanNo IS NULL THEN 1 ELSE 0 END,
                    HayvanNo,
                    IlkHisseNo,
                    AdSoyad
            ) AS SiraNo,
            HayvanNo,
            HayvanId,
            MusteriId,
            AdSoyad AS [Ad Soyad],
            Telefon,
            HisseAdedi
        FROM TumMusteriler
        WHERE AdSoyad LIKE @ara
           OR Telefon LIKE @ara
        ORDER BY SiraNo",
                "@yil", yil,
                "@ara", "%" + ara.Text.Trim() + "%");

            liste.Columns["MusteriId"].Visible = false;
            liste.Columns["HayvanId"].Visible = false;
            liste.Columns["SiraNo"].HeaderText = "No";
            liste.Columns["SiraNo"].FillWeight = 10;

            liste.Columns["HayvanNo"].HeaderText = "Hayvan No";
            liste.Columns["HayvanNo"].FillWeight = 15;

            liste.Columns["Ad Soyad"].HeaderText = "Müşteri Adı Soyadı";
            liste.Columns["Ad Soyad"].FillWeight = 40;

            liste.Columns["Telefon"].HeaderText = "Telefon";
            liste.Columns["Telefon"].FillWeight = 20;

            liste.Columns["HisseAdedi"].HeaderText = "Hisse Adedi";
            liste.Columns["HisseAdedi"].FillWeight = 15;
        }


       
        void AramaTusu(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Enter && e.KeyCode != Keys.Up && e.KeyCode != Keys.Down) return;
            e.SuppressKeyPress = true;
            if (liste.CurrentRow == null) return;

            if (e.KeyCode == Keys.Enter) { Sec(); return; }

            int sira = liste.CurrentRow.Index + (e.KeyCode == Keys.Down ? 1 : -1);
            if (sira >= 0 && sira < liste.Rows.Count)
                liste.CurrentCell = liste.Rows[sira].Cells["Ad Soyad"];
        }

        
        void Sec()
        {
            if (liste.CurrentRow == null) return;

            KisiyiBirak();

            musteriId = Convert.ToInt32(
                liste.CurrentRow.Cells["MusteriId"].Value
            );

            musteriAd = liste.CurrentRow.Cells["Ad Soyad"].Value.ToString();

           
            object hayvanDegeri = liste.CurrentRow.Cells["HayvanId"].Value;

            seciliHayvanId = hayvanDegeri == DBNull.Value || hayvanDegeri == null
                ? (int?)null
                : Convert.ToInt32(hayvanDegeri);

            bilgi.Text = "";
            OzetDoldur();
            elden.Focus();
        }
        
     
      
        int? SeciliHayvanId()
        {
            return seciliHayvanId;
        }
        

        void OzetDoldur()
        {
            kalan = null;

            if (musteriId == 0)
            {
                secili.Text = "Kişi seç (adını yaz, Enter'a bas)";
                lblToplam.Text = lblOdenen.Text = lblKalan.Text = "-";
                lblDetay.Text = lblHisse.Text = "";
                gecmis.DataSource = null;
                Hesapla();
                return;
            }

           
            int? seciliHayvan = SeciliHayvanId();

            
            string hayvanKosulu = seciliHayvan.HasValue
                ? " AND s.HayvanId = @hayvanId "
                : "";

            string odemeKosulu = seciliHayvan.HasValue
                ? " AND HayvanId = @hayvanId "
                : "";

            
            DataRow r = Sorgu(@"
        SELECT
          (
            SELECT SUM(h.HisseFiyati)
            FROM Hisseler s
            JOIN Hayvanlar h ON h.HayvanId = s.HayvanId
            WHERE s.MusteriId = @id
              AND h.Yil = @yil " + hayvanKosulu + @"
          ) AS Borc,

          (
            SELECT COUNT(*)
            FROM Hisseler s
            JOIN Hayvanlar h ON h.HayvanId = s.HayvanId
            WHERE s.MusteriId = @id
              AND h.Yil = @yil
              AND h.HisseFiyati IS NULL " + hayvanKosulu + @"
          ) AS Eksik,

          (
            SELECT ISNULL(SUM(Tutar), 0)
            FROM Odemeler
            WHERE MusteriId = @id
              AND Yil = @yil
              AND OdemeSekli = N'Elden' " + odemeKosulu + @"
          ) AS Elden,

          (
            SELECT ISNULL(SUM(Tutar), 0)
            FROM Odemeler
            WHERE MusteriId = @id
              AND Yil = @yil
              AND OdemeSekli = N'IBAN' " + odemeKosulu + @"
          ) AS Iban",
                "@id", musteriId,
                "@yil", yil,
                "@hayvanId", seciliHayvan.HasValue ? (object)seciliHayvan.Value : DBNull.Value
            ).Rows[0];

            decimal borc = r["Borc"] == DBNull.Value ? 0 : Convert.ToDecimal(r["Borc"]);
            decimal eldenToplam = Convert.ToDecimal(r["Elden"]);
            decimal ibanToplam = Convert.ToDecimal(r["Iban"]);
            decimal odenen = eldenToplam + ibanToplam;

            if (Convert.ToInt32(r["Eksik"]) == 0)
                kalan = borc - odenen;

            
            secili.Text = musteriAd;

            lblToplam.Text = kalan.HasValue
                ? borc.ToString("N0") + " ₺"
                : "Belli değil";

            lblOdenen.Text = odenen.ToString("N0") + " ₺";

            lblKalan.Text = kalan.HasValue
                ? kalan.Value.ToString("N0") + " ₺"
                : "-";

            lblDetay.Text =
                "Elden: " + eldenToplam.ToString("N0") +
                "    IBAN: " + ibanToplam.ToString("N0");

            
            var hisseler = new List<string>();

            foreach (DataRow h in Sorgu(@"
        SELECT h.HayvanNo, COUNT(*) AS Adet
        FROM Hisseler s
        JOIN Hayvanlar h ON h.HayvanId = s.HayvanId
        WHERE s.MusteriId = @id
          AND h.Yil = @yil
        GROUP BY h.HayvanNo
        ORDER BY h.HayvanNo",
                "@id", musteriId,
                "@yil", yil).Rows)
            {
                hisseler.Add(
                    "Hayvan " + h["HayvanNo"] +
                    " (" + h["Adet"] + " hisse)"
                );
            }

            string not = Sorgu(
                "SELECT Notlar FROM Musteriler WHERE MusteriId = @id",
                "@id", musteriId
            ).Rows[0][0].ToString();

            lblHisse.Text =
                string.Join(", ", hisseler) +
                (not == "" ? "" : "   |   Not: " + not);

            
            gecmis.DataSource = Sorgu(@"
        SELECT OdemeId, Tarih, Tutar,
               OdemeSekli AS [Şekli],
               Aciklama AS [Not]
        FROM Odemeler
        WHERE MusteriId = @id
          AND Yil = @yil " + odemeKosulu + @"
        ORDER BY Tarih DESC, OdemeId DESC",
                "@id", musteriId,
                "@yil", yil,
                "@hayvanId", seciliHayvan.HasValue ? (object)seciliHayvan.Value : DBNull.Value
            );

            if (gecmis.Columns["OdemeId"] != null)
            {
                gecmis.Columns["OdemeId"].Visible = false;
                gecmis.Columns["Tutar"].DefaultCellStyle.Format = "N2";
            }

            Hesapla();
        }

      
        bool Oku(TextBox kutu, out decimal sayi)
        {
            sayi = 0;
            if (kutu.Text.Trim() == "") return true;
            return decimal.TryParse(kutu.Text, out sayi) && sayi >= 0;
        }

        
        void Hesapla()
        {
            decimal e, i;
            if (!Oku(elden, out e) || !Oku(iban, out i)) { lblHesap.Text = "Sadece rakam yaz"; return; }
            if (e + i == 0) { lblHesap.Text = ""; return; }

            lblHesap.Text = "Alınan: " + (e + i).ToString("N0") + " ₺";
            if (kalan.HasValue)
                lblHesap.Text += "     Kalan: " + (kalan.Value - e - i).ToString("N0") + " ₺";
        }

       
        void KalaniYaz(TextBox hedef, TextBox diger)
        {
            if (musteriId == 0) { MessageBox.Show("Önce kişiyi seç."); return; }
            if (!kalan.HasValue) { MessageBox.Show("Hisse fiyatı belli değil."); return; }

            decimal digerTutar;
            if (!Oku(diger, out digerTutar)) return;

            decimal sonuc = kalan.Value - digerTutar;
            hedef.Text = sonuc > 0 ? sonuc.ToString("0.##") : "";
        }

      



        void Kaydet()
        {
            if (musteriId == 0)
            {
                MessageBox.Show("Önce kişiyi seç.");
                return;
            }

            int? hayvanId = SeciliHayvanId();

            if (!hayvanId.HasValue)
            {
                MessageBox.Show("Ödeme kaydetmek için önce bir hayvan seç.");
                return;
            }

            decimal e, i;

            if (!Oku(elden, out e) || !Oku(iban, out i))
            {
                MessageBox.Show("Geçerli bir tutar gir.");
                return;
            }

            
            if (duzenlenenOdemeId.HasValue)
            {
                bool eldenMi = e > 0;
                bool ibanMi = i > 0;

                if (eldenMi == ibanMi)
                {
                    MessageBox.Show(
                        "Bir ödeme kaydını düzenlerken yalnızca ilgili ödeme türüne tutar gir."
                    );
                    return;
                }

                decimal tutar = eldenMi ? e : i;
                string sekil = eldenMi ? "Elden" : "IBAN";

                if (MessageBox.Show(
                    "Ödeme bilgileri güncellensin mi?",
                    "Güncelleme Onayı",
                    MessageBoxButtons.YesNo) != DialogResult.Yes)
                    return;

                try
                {
                    Sorgu(@"
                UPDATE Odemeler
                SET Tutar = @tutar,
                    OdemeSekli = @sekil,
                    Tarih = @tarih,
                    Aciklama = @not
                WHERE OdemeId = @id
                  AND MusteriId = @musteri
                  AND Yil = @yil
                  AND HayvanId = @hayvanId",
                        "@tutar", tutar,
                        "@sekil", sekil,
                        "@tarih", tarih.Value.Date,
                        "@not", aciklama.Text.Trim(),
                        "@id", duzenlenenOdemeId.Value,
                        "@musteri", musteriId,
                        "@yil", yil,
                        "@hayvanId", hayvanId.Value);

                    duzenlenenOdemeId = null;

                    elden.Clear();
                    iban.Clear();
                    aciklama.Clear();

                    OzetDoldur();

                    bilgi.Text = "Ödeme başarıyla güncellendi.";
                }
                catch (Exception hata)
                {
                    MessageBox.Show(hata.Message);
                }

                return;
            }

            
            if (e + i <= 0)
            {
                MessageBox.Show("En az bir ödeme tutarı gir.");
                return;
            }

            string soru = musteriAd +
                "\nElden: " + e.ToString("N2") +
                " ₺\nIBAN: " + i.ToString("N2") +
                " ₺\nToplam: " + (e + i).ToString("N2") +
                " ₺\n\nKaydedilsin mi?";

            if (kalan.HasValue && e + i > kalan.Value)
                soru = "DİKKAT: Kalan borçtan fazla!\n\n" + soru;

            if (MessageBox.Show(soru, "Onay",
                MessageBoxButtons.YesNo) != DialogResult.Yes)
                return;

            try
            {
                Sorgu(@"
            SET XACT_ABORT ON;
            BEGIN TRAN;

            IF @elden > 0
                INSERT INTO Odemeler
                (MusteriId, Yil, Tutar, OdemeSekli, Tarih, Aciklama, HayvanId)
                VALUES
                (@id, @yil, @elden, N'Elden', @tarih, @not, @hayvanId);

            IF @iban > 0
                INSERT INTO Odemeler
                (MusteriId, Yil, Tutar, OdemeSekli, Tarih, Aciklama, HayvanId)
                VALUES
                (@id, @yil, @iban, N'IBAN', @tarih, @not, @hayvanId);

            COMMIT;",
                    "@id", musteriId,
                    "@yil", yil,
                    "@elden", e,
                    "@iban", i,
                    "@tarih", tarih.Value.Date,
                    "@not", aciklama.Text.Trim(),
                    "@hayvanId", hayvanId.Value);

              
                elden.Clear();
                iban.Clear();
                aciklama.Clear();

              
                OzetDoldur();

                
                bilgi.Text = "Ödeme başarıyla kaydedildi.";
            }
            catch (Exception hata)
            {
                MessageBox.Show(hata.Message);
            }
        }


        
        void OdemeDuzenle(object sender, EventArgs e)
        {
            if (musteriId == 0 || gecmis.CurrentRow == null)
            {
                MessageBox.Show("Önce düzenlenecek ödemeyi seç.");
                return;
            }

        
            duzenlenenOdemeId = Convert.ToInt32(
                gecmis.CurrentRow.Cells["OdemeId"].Value
            );

          
            decimal tutar = Convert.ToDecimal(
                gecmis.CurrentRow.Cells["Tutar"].Value
            );

            string sekil = gecmis.CurrentRow.Cells["Şekli"].Value.ToString();

            elden.Text = sekil == "Elden" ? tutar.ToString("0.##") : "";
            iban.Text = sekil == "IBAN" ? tutar.ToString("0.##") : "";

            tarih.Value = Convert.ToDateTime(
                gecmis.CurrentRow.Cells["Tarih"].Value
            );

            aciklama.Text =
                gecmis.CurrentRow.Cells["Not"].Value == DBNull.Value
                ? ""
                : gecmis.CurrentRow.Cells["Not"].Value.ToString();

            bilgi.Text = "Düzenleme modundasın. Bilgileri değiştir.";
        }
        void OdemeSil(object sender, EventArgs e)
        {
            if (musteriId == 0 || gecmis.CurrentRow == null) { MessageBox.Show("Silinecek ödemeyi seç."); return; }

            DataGridViewRow satir = gecmis.CurrentRow;
            string soru = musteriAd + "\n" + Convert.ToDecimal(satir.Cells["Tutar"].Value).ToString("N2") + " ₺ ödeme silinsin mi?";
            if (MessageBox.Show(soru, "Onay", MessageBoxButtons.YesNo) != DialogResult.Yes) return;

            Sorgu("delete from Odemeler where OdemeId = @id", "@id", satir.Cells["OdemeId"].Value);
            OzetDoldur();
        }
    }
}