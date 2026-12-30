
using System;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Windows.Forms;
using System.IO;

namespace BesiTakip
{
    
    public class RaporlarForm : Form
    {
        
        readonly string adres;

        
        readonly int yil;

        
        readonly Color koyuYesil = Color.FromArgb(27, 67, 50);
        readonly Color zemin = Color.FromArgb(244, 246, 244);

       
        Label lblHayvan;
        Label lblMusteri;
        Label lblTahsilat;
        Label lblAlacak;
        
        ToolTip ipucu;
        DataGridView liste;

        
        public RaporlarForm(string veritabaniAdresi, int secilenYil)
        {
            adres = veritabaniAdresi;
            yil = secilenYil;

           
            EkraniKur();

           
            Load += (s, e) =>
            {
                RaporlariGetir();
                MusteriListesiniGetir();
            };
        }

       
        void EkraniKur()
        {
            
            Text = "BesiTakip - Raporlar";
            ClientSize = new Size(950, 580);
            StartPosition = FormStartPosition.CenterParent;
            BackColor = zemin;
            Font = new Font("Segoe UI", 10);

           
            Label baslik = new Label
            {
                Text = "GENEL RAPORLAR",
                Dock = DockStyle.Top,
                Height = 75,
                Font = new Font("Segoe UI", 20, FontStyle.Bold),
                ForeColor = koyuYesil,
                TextAlign = ContentAlignment.MiddleCenter
            };

           
            TableLayoutPanel kutular = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                Height = 190,
                ColumnCount = 2,
                RowCount = 2,
                Padding = new Padding(15)
            };

            
            kutular.ColumnStyles.Add(
                new ColumnStyle(SizeType.Percent, 50));

            kutular.ColumnStyles.Add(
                new ColumnStyle(SizeType.Percent, 50));

           
            kutular.RowStyles.Add(
                new RowStyle(SizeType.Percent, 50));

            kutular.RowStyles.Add(
                new RowStyle(SizeType.Percent, 50));

            
            lblHayvan = KutuEkle(
                kutular, "Toplam Hayvan", 0, 0);

          
            lblMusteri = KutuEkle(
                kutular, "Toplam Müşteri", 1, 0);

           
            lblTahsilat = KutuEkle(
                kutular, "Toplam Tahsilat", 0, 1);

          
            lblAlacak = KutuEkle(
                kutular, "Kalan Alacak", 1, 1);


            
            liste = new DataGridView
            {
                Dock = DockStyle.Fill,
                BackgroundColor = Color.White,
                BorderStyle = BorderStyle.None,
                ReadOnly = true,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                MultiSelect = false,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                RowHeadersVisible = false,
                Font = new Font("Segoe UI", 10),
                RowTemplate = { Height = 32 }
            };
            
            Controls.Add(liste);
            Controls.Add(kutular);
            Controls.Add(baslik);
            
            Button btnExcel = new Button
            {
                Text = "Excel'e Aktar",
                Width = 150,
                Height = 40,
                Location = new Point(ClientSize.Width - 175, 18),
                Anchor = AnchorStyles.Top | AnchorStyles.Right,
                BackColor = Color.FromArgb(27, 67, 50),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Cursor = Cursors.Hand
            };

            btnExcel.FlatAppearance.BorderSize = 0;
            btnExcel.Click += (s, e) => ExcelAktar();

            Controls.Add(btnExcel);
            btnExcel.BringToFront();
        }

        
        Label KutuEkle(
            TableLayoutPanel panel,
            string baslik,
            int sutun,
            int satir)
        {
            
            Panel kutu = new Panel
            {
                Dock = DockStyle.Fill,
                BackColor = Color.White,
                Margin = new Padding(8)
            };

            
            Label isim = new Label
            {
                Text = baslik,
                Dock = DockStyle.Top,
                Height = 32,
                Font = new Font("Segoe UI", 10),
                TextAlign = ContentAlignment.MiddleCenter,
                ForeColor = Color.DimGray
            };

            
            Label deger = new Label
            {
                Text = "0",
                Dock = DockStyle.Fill,
                Font = new Font("Segoe UI", 21, FontStyle.Bold),
                ForeColor = koyuYesil,
                TextAlign = ContentAlignment.MiddleCenter
            };

            
            kutu.Controls.Add(deger);
            kutu.Controls.Add(isim);

            
            panel.Controls.Add(kutu, sutun, satir);

            
            return deger;
        }

        


       
        void RaporlariGetir()
        {
            try
            {
                
                if (ipucu == null)
                    ipucu = new ToolTip();

                
                using (SqlConnection baglanti = new SqlConnection(adres))
                {
                  
                    string sorgu = @"
                SELECT
                (SELECT COUNT(*) FROM Hayvanlar WHERE Yil = @yil) AS ToplamHayvan,

                (SELECT COUNT(DISTINCT s.MusteriId)
 FROM Hisseler s
 INNER JOIN Hayvanlar h ON h.HayvanId = s.HayvanId
 WHERE h.Yil = @yil) AS ToplamMusteri,

                (SELECT ISNULL(SUM(Tutar), 0)
                 FROM Odemeler WHERE Yil = @yil) AS ToplamTahsilat,

                (SELECT ISNULL(SUM(
                    CASE
                        WHEN b.Borc > ISNULL(o.Odenen, 0)
                        THEN b.Borc - ISNULL(o.Odenen, 0)
                        ELSE 0
                    END
                ), 0)
                FROM
                (
                    SELECT s.MusteriId,
                           SUM(ISNULL(h.HisseFiyati, 0)) AS Borc
                    FROM Hisseler s
                    INNER JOIN Hayvanlar h ON h.HayvanId = s.HayvanId
                    WHERE h.Yil = @yil
                    GROUP BY s.MusteriId
                ) b
                LEFT JOIN
                (
                    SELECT MusteriId, SUM(Tutar) AS Odenen
                    FROM Odemeler
                    WHERE Yil = @yil
                    GROUP BY MusteriId
                ) o ON o.MusteriId = b.MusteriId
                ) AS KalanAlacak,

                (SELECT COUNT(*)
                 FROM Hisseler s
                 INNER JOIN Hayvanlar h ON h.HayvanId = s.HayvanId
                 WHERE h.Yil = @yil
                 AND h.HisseFiyati IS NULL) AS EksikFiyat
            ";

                    using (SqlCommand komut = new SqlCommand(sorgu, baglanti))
                    {
                       
                        komut.Parameters.AddWithValue("@yil", yil);

                        baglanti.Open();

                        using (SqlDataReader okuyucu = komut.ExecuteReader())
                        {
                            if (okuyucu.Read())
                            {
                                
                                lblHayvan.Text =
                                    Convert.ToInt32(okuyucu["ToplamHayvan"]).ToString();

                               
                                lblMusteri.Text =
                                    Convert.ToInt32(okuyucu["ToplamMusteri"]).ToString();

                               
                                decimal tahsilat =
                                    Convert.ToDecimal(okuyucu["ToplamTahsilat"]);

                                lblTahsilat.Text = tahsilat.ToString("N0") + " ₺";

                               
                                decimal alacak =
                                    Convert.ToDecimal(okuyucu["KalanAlacak"]);

                                lblAlacak.Text = alacak.ToString("N0") + " ₺";

                                
                                int eksikFiyat =
                                    Convert.ToInt32(okuyucu["EksikFiyat"]);

                                
                                if (eksikFiyat > 0)
                                {
                                    ipucu.SetToolTip(
                                        lblAlacak,
                                        "Dikkat! " + eksikFiyat +
                                        " hissenin fiyatı belli değil. " +
                                        "Gösterilen alacak tutarı bu hisseleri içermez."
                                    );
                                }
                                else
                                {
                                    ipucu.SetToolTip(
                                        lblAlacak,
                                        "Bütün hisse fiyatları belirlenmiş."
                                    );
                                }
                            }
                        }
                    }
                }
            }
            catch (Exception hata)
            {
                
                MessageBox.Show(
                    "Raporlar alınırken hata oluştu:\n\n" + hata.Message,
                    "Rapor Hatası",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error
                );
            }
        }


       
        void MusteriListesiniGetir()
        {
            try
            {
                using (SqlConnection baglanti = new SqlConnection(adres))
                {
                    string sorgu = @"
SELECT
    h.HayvanNo AS [Hayvan No],
    m.AdSoyad AS [Müşteri Adı],

    SUM(ISNULL(h.HisseFiyati, 0)) AS [Toplam Borç],

    ISNULL(o.Odenen, 0) AS [Ödenen],

    CASE
        WHEN SUM(ISNULL(h.HisseFiyati, 0)) > ISNULL(o.Odenen, 0)
        THEN SUM(ISNULL(h.HisseFiyati, 0)) - ISNULL(o.Odenen, 0)
        ELSE 0
    END AS [Kalan Borç],

    CASE
        WHEN ISNULL(o.Odenen, 0) = 0
            THEN 'Ödeme Yapmamış'
        WHEN SUM(ISNULL(h.HisseFiyati, 0)) > ISNULL(o.Odenen, 0)
            THEN 'Eksik Ödemiş'
        ELSE 'Borcu Kapanmış'
    END AS [Ödeme Durumu],

    ISNULL(o.Notlar, '') AS [Not]

FROM Hisseler s

INNER JOIN Hayvanlar h
    ON h.HayvanId = s.HayvanId

INNER JOIN Musteriler m
    ON m.MusteriId = s.MusteriId

LEFT JOIN
(
    SELECT
        o1.MusteriId,
        o1.HayvanId,
        SUM(o1.Tutar) AS Odenen,

        STUFF((
            SELECT N' | ' + LTRIM(RTRIM(o2.Aciklama))
            FROM Odemeler o2
            WHERE o2.MusteriId = o1.MusteriId
              AND o2.HayvanId = o1.HayvanId
              AND o2.Yil = @yil
              AND NULLIF(LTRIM(RTRIM(o2.Aciklama)), '') IS NOT NULL
            FOR XML PATH(''), TYPE
        ).value('.', 'NVARCHAR(MAX)'), 1, 3, '') AS Notlar

    FROM Odemeler o1
    WHERE o1.Yil = @yil
    GROUP BY o1.MusteriId, o1.HayvanId
) o
    ON o.MusteriId = s.MusteriId
   AND o.HayvanId = h.HayvanId

WHERE h.Yil = @yil

GROUP BY
    h.HayvanNo,
    h.HayvanId,
    m.AdSoyad,
    s.MusteriId,
    o.Odenen,
    o.Notlar

ORDER BY
    
    h.HayvanNo,
    s.MusteriId;
";

                    using (SqlCommand komut = new SqlCommand(sorgu, baglanti))
                    {
                        komut.Parameters.AddWithValue("@yil", yil);

                        DataTable tablo = new DataTable();

                        using (SqlDataAdapter adapter = new SqlDataAdapter(komut))
                        {
                            adapter.Fill(tablo);
                        }

                        liste.DataSource = tablo;
                        liste.Columns["Hayvan No"].DisplayIndex = 0;
                        liste.Columns["Müşteri Adı"].DisplayIndex = 1;
                        liste.Columns["Toplam Borç"].DisplayIndex = 2;
                        liste.Columns["Ödenen"].DisplayIndex = 3;
                        liste.Columns["Kalan Borç"].DisplayIndex = 4;
                        liste.Columns["Ödeme Durumu"].DisplayIndex = 5;
                        liste.Columns["Not"].DisplayIndex = 6;
                    }
                }
            }
            catch (Exception hata)
            {
                MessageBox.Show("Müşteri raporu alınamadı:\n" + hata.Message);
            }
        }
        
        void ExcelAktar()
        {
            if (liste.Rows.Count == 0)
            {
                MessageBox.Show("Aktarılacak rapor bulunamadı.");
                return;
            }

            using (SaveFileDialog kaydet = new SaveFileDialog())
            {
                kaydet.Title = "Raporu Excel'e Aktar";
                kaydet.Filter = "CSV Dosyası (*.csv)|*.csv";
                kaydet.FileName = "BesiTakip_Rapor_" + yil + ".csv";
                kaydet.DefaultExt = "csv";

                if (kaydet.ShowDialog() != DialogResult.OK)
                    return;

                try
                {
                    using (StreamWriter yazici = new StreamWriter(
                        kaydet.FileName, false,
                        new System.Text.UTF8Encoding(true)))
                    {
                        
                        for (int i = 0; i < liste.Columns.Count; i++)
                        {
                            foreach (DataGridViewColumn sutun in liste.Columns)
                            {
                                if (sutun.DisplayIndex == i)
                                {
                                    yazici.Write("\"" + sutun.HeaderText.Replace("\"", "\"\"") + "\"");
                                    if (i < liste.Columns.Count - 1)
                                        yazici.Write(";");
                                }
                            }
                        }

                        yazici.WriteLine();

                        
                        foreach (DataGridViewRow satir in liste.Rows)
                        {
                            if (satir.IsNewRow)
                                continue;

                            for (int i = 0; i < liste.Columns.Count; i++)
                            {
                                foreach (DataGridViewColumn sutun in liste.Columns)
                                {
                                    if (sutun.DisplayIndex == i)
                                    {
                                        string deger = Convert.ToString(
                                            satir.Cells[sutun.Index].Value);

                                        deger = deger.Replace("\"", "\"\"");

                                        yazici.Write("\"" + deger + "\"");

                                        if (i < liste.Columns.Count - 1)
                                            yazici.Write(";");
                                    }
                                }
                            }

                            yazici.WriteLine();
                        }
                    }

                    MessageBox.Show("Rapor başarıyla kaydedildi. Excel ile açabilirsin.");
                }
                catch (Exception hata)
                {
                    MessageBox.Show("Excel aktarımı sırasında hata oluştu:\n" + hata.Message);
                }
            }
        }
    }

}
