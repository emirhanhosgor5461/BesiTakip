using System;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Windows.Forms;

namespace BesiTakip
{
   
    public class HisseForm : Form
    {
        readonly string adres;
        readonly int yil;
        int hayvanId;
        readonly Color koyuYesil = Color.FromArgb(27, 67, 50);

        DataGridView liste;
        TextBox fiyat, kisi, telefon, notlar;
       
        NumericUpDown hisseSayisi;
        public HisseForm(string adres, int yil, int hayvanNo)
        {
            this.adres = adres;
            this.yil = yil;
            EkraniKur(hayvanNo);

            Shown += (s, e) =>
            {
                DataRow h = Sorgu(
                    "select HayvanId, HisseFiyati from Hayvanlar where Yil = @yil and HayvanNo = @no",
                    "@yil", yil, "@no", hayvanNo).Rows[0];

                hayvanId = (int)h["HayvanId"];

                if (h["HisseFiyati"] != DBNull.Value)
                    fiyat.Text = ((decimal)h["HisseFiyati"]).ToString("N0");

                Doldur();
            };
        }

        void EkraniKur(int hayvanNo)
        {
            Text = "Hayvan No: " + hayvanNo;
            ClientSize = new Size(820, 500);
            StartPosition = FormStartPosition.CenterParent;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            Font = new Font("Segoe UI", 10);

            liste = new DataGridView
            {
                Dock = DockStyle.Fill,
                ReadOnly = true,
                AllowUserToAddRows = false,
                AllowUserToResizeRows = false,
                RowHeadersVisible = false,
                MultiSelect = true,
                BackgroundColor = Color.White,
                BorderStyle = BorderStyle.None,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                EnableHeadersVisualStyles = false,
                ColumnHeadersHeight = 38,
                ColumnHeadersHeightSizeMode =
                    DataGridViewColumnHeadersHeightSizeMode.DisableResizing
            };

            liste.RowTemplate.Height = 34;
           

           
            liste.ColumnHeadersDefaultCellStyle.BackColor = koyuYesil;
            liste.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
            liste.ColumnHeadersDefaultCellStyle.SelectionBackColor = koyuYesil;
            liste.DefaultCellStyle.SelectionBackColor =
                Color.FromArgb(82, 121, 111);

            
            var ust = new Panel
            {
                Dock = DockStyle.Top,
                Height = 60
            };

            ust.Controls.Add(new Label
            {
                Text = "Hisse Fiyatı (₺):",
                Location = new Point(15, 20),
                AutoSize = true
            });

            fiyat = new TextBox
            {
                Location = new Point(140, 17),
                Width = 150
            };

            ust.Controls.Add(fiyat);
            ust.Controls.Add(Buton("Fiyatı Kaydet", 305, 12, FiyatKaydet));

            
            var alt = new Panel
            {
                Dock = DockStyle.Bottom,
                Height = 135
            };

            alt.Controls.Add(new Label
            {
                Text = "Ad Soyad",
                Location = new Point(15, 10),
                AutoSize = true
            });

            alt.Controls.Add(new Label
            {
                Text = "Telefon",
                Location = new Point(280, 10),
                AutoSize = true
            });

            alt.Controls.Add(new Label
            {
                Text = "Not",
                Location = new Point(445, 10),
                AutoSize = true
            });


            kisi = new TextBox
            {
                Location = new Point(15, 35),
                Width = 250,
                MaxLength = 100
            };

            telefon = new TextBox
            {
                Location = new Point(280, 35),
                Width = 150,
                MaxLength = 20
            };

            notlar = new TextBox
            {
                Location = new Point(445, 35),
                Width = 360,
                MaxLength = 500
            };

            alt.Controls.Add(kisi);
            alt.Controls.Add(telefon);
            alt.Controls.Add(notlar);
           
            alt.Controls.Add(new Label
            {
                Text = "Hisse Sayısı",
                Location = new Point(15, 80),
                AutoSize = true
            });

            hisseSayisi = new NumericUpDown
            {
                Location = new Point(120, 77),
                Width = 80,
                Minimum = 1,
                Maximum = 7,
                Value = 1
            };

            alt.Controls.Add(hisseSayisi);


            alt.Controls.Add(Buton("Hisseyi Boşalt", 475, 80, Bosalt));
            alt.Controls.Add(Buton("Hisseye Yaz", 645, 80, HisseyeYaz));

            Controls.Add(liste);
            Controls.Add(alt);
            Controls.Add(ust);
        }

       
        Button Buton(string yazi, int x, int y, EventHandler tiklaninca)
        {
            var b = new Button
            {
                Text = yazi,
                Location = new Point(x, y),
                Size = new Size(160, 36),
                BackColor = koyuYesil,
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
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
                    komut.Parameters.AddWithValue(
                        (string)p[i], p[i + 1]);

                var tablo = new DataTable();
                new SqlDataAdapter(komut).Fill(tablo);

                return tablo;
            }
        }

       
        void Doldur()
        {
            liste.DataSource = Sorgu(@"
                select n.No as [Hisse],
                       isnull(m.AdSoyad, N'(boş)') as [Ad Soyad],
                       m.Telefon,
                       m.Notlar as [Not],
                       s.HisseId
                from (values (1),(2),(3),(4),(5),(6),(7)) n(No)
                left join Hisseler s
                    on s.HayvanId = @h and s.HisseNo = n.No
                left join Musteriler m
                    on m.MusteriId = s.MusteriId
                order by n.No",
                "@h", hayvanId);

            liste.Columns["HisseId"].Visible = false;
            liste.Columns["Hisse"].FillWeight = 35;
           
            foreach (DataGridViewRow satir in liste.Rows)
            {
                if (satir.Cells["HisseId"].Value == DBNull.Value)
                {
                    
                    satir.DefaultCellStyle.BackColor =
                        Color.FromArgb(240, 240, 240);
                }
                else
                {
                    
                    satir.DefaultCellStyle.BackColor =
                        Color.FromArgb(220, 240, 225);
                }
            }

        
            foreach (DataGridViewRow satir in liste.Rows)
            {
                if (satir.Cells["HisseId"].Value == DBNull.Value)
                {
                    liste.CurrentCell = satir.Cells["Hisse"];
                    break;
                }
            }

            
            kisi.Clear();
            telefon.Clear();
            notlar.Clear();
        }

       
        void HisseyeYaz(object sender, EventArgs e)
        {
            if (liste.CurrentRow == null)
                return;

           
            if (liste.CurrentRow.Cells["HisseId"].Value != DBNull.Value)
            {
                MessageBox.Show("Dolu bir hisse seçtin. Boş bir hisse seç.");
                return;
            }

            string ad = kisi.Text.Trim();

            if (ad == "")
            {
                MessageBox.Show("Ad soyad yaz.");
                return;
            }

           
            int adet = (int)hisseSayisi.Value;

           
            int baslangicNo = Convert.ToInt32(
                liste.CurrentRow.Cells["Hisse"].Value);

            var bosHisseler = new System.Collections.Generic.List<int>();

            foreach (DataGridViewRow satir in liste.Rows)
            {
                int hisseNo = Convert.ToInt32(satir.Cells["Hisse"].Value);

                if (hisseNo >= baslangicNo &&
                    satir.Cells["HisseId"].Value == DBNull.Value)
                {
                    bosHisseler.Add(hisseNo);
                }
            }

           
            if (bosHisseler.Count < adet)
            {
                MessageBox.Show(
                    "Bu noktadan itibaren yalnızca " +
                    bosHisseler.Count + " boş hisse var.");
                return;
            }

            try
            {
                using (var baglanti = new SqlConnection(adres))
                {
                    baglanti.Open();

                    using (var tran = baglanti.BeginTransaction())
                    {
                        try
                        {
                            int musteriId;

                          
                            using (var komut = new SqlCommand(@"
                        INSERT INTO Musteriler
                            (AdSoyad, Telefon, Notlar)
                        VALUES
                            (@ad, @tel, @not);

                        SELECT CAST(SCOPE_IDENTITY() AS int);",
                                baglanti, tran))
                            {
                                komut.Parameters.AddWithValue("@ad", ad);
                                komut.Parameters.AddWithValue(
                                    "@tel", telefon.Text.Trim());
                                komut.Parameters.AddWithValue(
                                    "@not", notlar.Text.Trim());

                                musteriId = Convert.ToInt32(
                                    komut.ExecuteScalar());
                            }

                           
                            foreach (int no in bosHisseler.GetRange(0, adet))
                            {
                                using (var komut = new SqlCommand(@"
                            INSERT INTO Hisseler
                                (HayvanId, HisseNo, MusteriId)
                            VALUES
                                (@h, @no, @musteri);",
                                    baglanti, tran))
                                {
                                    komut.Parameters.AddWithValue("@h", hayvanId);
                                    komut.Parameters.AddWithValue("@no", no);
                                    komut.Parameters.AddWithValue(
                                        "@musteri", musteriId);

                                    komut.ExecuteNonQuery();
                                }
                            }

                            tran.Commit();
                        }
                        catch
                        {
                            tran.Rollback();
                            throw;
                        }
                    }
                }

                Doldur();

               
                hisseSayisi.Value = 1;

                MessageBox.Show(
                    adet + " hisse tek müşteri kaydına başarıyla eklendi.");
            }
            catch (Exception hata)
            {
                MessageBox.Show("Kayıt başarısız:\n" + hata.Message);
            }
        }

        
        void Bosalt(object sender, EventArgs e)
{
    var silinecekler = new System.Collections.Generic.List<int>();

  
    foreach (DataGridViewRow satir in liste.SelectedRows)
    {
        if (satir.Cells["HisseId"].Value != DBNull.Value)
        {
            silinecekler.Add(
                Convert.ToInt32(satir.Cells["HisseId"].Value));
        }
    }

    if (silinecekler.Count == 0)
    {
        MessageBox.Show("Önce boşaltmak istediğin hisseleri seç.");
        return;
    }

    if (MessageBox.Show(
        silinecekler.Count + " adet hisse ve ilgili ödeme kayıtları silinecek. Emin misin?",
        "Onay",
        MessageBoxButtons.YesNo,
        MessageBoxIcon.Warning) != DialogResult.Yes)
        return;

    try
    {
        using (var baglanti = new SqlConnection(adres))
        {
            baglanti.Open();

            using (var tran = baglanti.BeginTransaction())
            {
                try
                {
                    foreach (int hisseId in silinecekler)
                    {
                        int musteriId = 0;

                        
                        using (var komut = new SqlCommand(@"
                            SELECT MusteriId
                            FROM Hisseler
                            WHERE HisseId = @id
                              AND HayvanId = @h;", baglanti, tran))
                        {
                            komut.Parameters.AddWithValue("@id", hisseId);
                            komut.Parameters.AddWithValue("@h", hayvanId);

                            object sonuc = komut.ExecuteScalar();

                            if (sonuc == null || sonuc == DBNull.Value)
                                continue;

                            musteriId = Convert.ToInt32(sonuc);
                        }

                        
                        using (var komut = new SqlCommand(@"
                            DELETE FROM Hisseler
                            WHERE HisseId = @id
                              AND HayvanId = @h;", baglanti, tran))
                        {
                            komut.Parameters.AddWithValue("@id", hisseId);
                            komut.Parameters.AddWithValue("@h", hayvanId);
                            komut.ExecuteNonQuery();
                        }

                        
                        using (var komut = new SqlCommand(@"
                            IF NOT EXISTS
                            (
                                SELECT 1
                                FROM Hisseler
                                WHERE MusteriId = @musteri
                                  AND HayvanId = @h
                            )
                            BEGIN
                                DELETE FROM Odemeler
                                WHERE MusteriId = @musteri
                                  AND HayvanId = @h
                                  AND Yil = @yil;
                            END;", baglanti, tran))
                        {
                            komut.Parameters.AddWithValue("@musteri", musteriId);
                            komut.Parameters.AddWithValue("@h", hayvanId);
                            komut.Parameters.AddWithValue("@yil", yil);
                            komut.ExecuteNonQuery();
                        }
                    }

                    tran.Commit();
                }
                catch
                {
                    tran.Rollback();
                    throw;
                }
            }
        }

        Doldur();

        MessageBox.Show("Seçilen hisseler ve ilgili ödeme kayıtları silindi.");
    }
    catch (Exception hata)
    {
        MessageBox.Show("Silme işlemi başarısız:\n" + hata.Message);
    }
}


      
        void FiyatKaydet(object sender, EventArgs e)
        {
            object deger = DBNull.Value;

            if (fiyat.Text.Trim() != "")
            {
                decimal sayi;

                if (!decimal.TryParse(fiyat.Text, out sayi) || sayi <= 0)
                {
                    MessageBox.Show("Fiyatı rakamla yaz. Örnek: 25000");
                    return;
                }

                deger = sayi;
            }

            Sorgu(
                "update Hayvanlar set HisseFiyati = @f where HayvanId = @h",
                "@f", deger,
                "@h", hayvanId);

            MessageBox.Show("Fiyat kaydedildi.");
        }
    }

    
    public partial class Form1
    {
        protected override void OnLoad(EventArgs e)
        {
            base.OnLoad(e);

            liste.CellDoubleClick += (s, a) =>
            {
                if (a.RowIndex < 0)
                    return;

                int no = Convert.ToInt32(
                    liste.Rows[a.RowIndex].Cells["Hayvan No"].Value);

                using (var ekran = new HisseForm(Adres, Yil, no))
                    ekran.ShowDialog(this);

                Yenile();
            };
        }
    }
}