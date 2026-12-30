
using System;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Windows.Forms;

namespace BesiTakip
{
    
    public class MusterilerForm : Form
    {
       
        readonly string adres;

        
        readonly int yil;

       
        readonly Color koyuYesil = Color.FromArgb(27, 67, 50);

        
        DataGridView liste;
        TextBox txtAra, txtAdSoyad, txtTelefon, txtNotlar;

        
        int seciliId = 0;

        
        public MusterilerForm(string baglantiAdresi, int yil)
        {
            adres = baglantiAdresi;
            this.yil = yil;
            
            StartPosition = FormStartPosition.CenterScreen;
            WindowState = FormWindowState.Normal;
            EkraniKur();
            Listele();
        }

       
        void EkraniKur()
        {
            Text = "Müşteriler - Çukuroğulları";
           
            Size = new Size(
                (int)(Screen.PrimaryScreen.WorkingArea.Width * 0.80),
                (int)(Screen.PrimaryScreen.WorkingArea.Height * 0.80)
            );
            StartPosition = FormStartPosition.CenterScreen;
            BackColor = Color.FromArgb(244, 246, 244);
            Font = new Font("Segoe UI", 10);

          
            Panel ust = new Panel
            {
                Dock = DockStyle.Top,
                Height = 205,
                BackColor = Color.White,
                Padding = new Padding(15)
            };

           
            Label baslik = new Label
            {
                Text = "MÜŞTERİ YÖNETİMİ",
                Font = new Font("Segoe UI", 16, FontStyle.Bold),
                ForeColor = koyuYesil,
                Location = new Point(15, 10),
                AutoSize = true
            };
            ust.Controls.Add(baslik);

         
            ust.Controls.Add(new Label
            {
                Text = "Müşteri Ara:",
                Location = new Point(20, 58),
                AutoSize = true
            });

            txtAra = new TextBox
            {
                Location = new Point(125, 55),
                Width = 300
            };

           
            txtAra.TextChanged += (s, e) => Listele();
            ust.Controls.Add(txtAra);

           
            ust.Controls.Add(new Label
            {
                Text = "Ad Soyad:",
                Location = new Point(20, 105),
                AutoSize = true
            });

            txtAdSoyad = new TextBox
            {
                Location = new Point(125, 102),
                Width = 260
            };
            ust.Controls.Add(txtAdSoyad);

            
            ust.Controls.Add(new Label
            {
                Text = "Telefon:",
                Location = new Point(420, 105),
                AutoSize = true
            });

            txtTelefon = new TextBox
            {
                Location = new Point(500, 102),
                Width = 220
            };
            ust.Controls.Add(txtTelefon);

            
            ust.Controls.Add(new Label
            {
                Text = "Notlar:",
                Location = new Point(20, 150),
                AutoSize = true
            });

            txtNotlar = new TextBox
            {
                Location = new Point(125, 147),
                Width = 595,
                Height = 40,
                Multiline = true
            };
            ust.Controls.Add(txtNotlar);

            
            FlowLayoutPanel alt = new FlowLayoutPanel
            {
                Dock = DockStyle.Bottom,
                Height = 65,
                FlowDirection = FlowDirection.RightToLeft,
                Padding = new Padding(10),
                BackColor = Color.White
            };

            
            Button btnTemizle = Buton("Temizle", Color.Gray);
            btnTemizle.Click += (s, e) => Temizle();

            
            Button btnKaydet = Buton("Güncelle", koyuYesil);
            btnKaydet.Click += MusteriKaydet;

            alt.Controls.Add(btnTemizle);
            alt.Controls.Add(btnKaydet);

            
            liste = new DataGridView
            {
                Dock = DockStyle.Fill,
                ReadOnly = true,
                AllowUserToAddRows = false,
                AllowUserToResizeRows = false,
                RowHeadersVisible = false,
                BackgroundColor = Color.White,
                BorderStyle = BorderStyle.None,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                MultiSelect = false,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                EnableHeadersVisualStyles = false
            };

          
            liste.ColumnHeadersHeight = 40;
            liste.ColumnHeadersDefaultCellStyle.BackColor = koyuYesil;
            liste.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
            liste.ColumnHeadersDefaultCellStyle.Font =
                new Font("Segoe UI", 10, FontStyle.Bold);

            liste.RowTemplate.Height = 34;

          
            liste.CellClick += MusteriSec;

            
            Controls.Add(liste);
            Controls.Add(alt);
            Controls.Add(ust);
        }

       
        Button Buton(string yazi, Color renk)
        {
            return new Button
            {
                Text = yazi,
                Width = 145,
                Height = 38,
                BackColor = renk,
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Cursor = Cursors.Hand,
                Margin = new Padding(8, 3, 8, 3)
            };
        }

      

        void Listele()
        {
            try
            {
                using (SqlConnection baglanti = new SqlConnection(adres))
                using (SqlCommand komut = new SqlCommand(@"
            WITH AktifMusteriler AS
            (
                -- Önce bütün aktif müşterileri numaralandır
                SELECT
                    ROW_NUMBER() OVER (ORDER BY m.MusteriId ASC) AS SiraNo,
                    m.MusteriId,
                    m.AdSoyad,
                    m.Telefon,
                    m.Notlar
                FROM Musteriler m
                WHERE EXISTS
                (
                    SELECT 1
                    FROM Hisseler s
                    INNER JOIN Hayvanlar h ON h.HayvanId = s.HayvanId
                    WHERE s.MusteriId = m.MusteriId
                      AND h.Yil = @yil
                )
            )

            -- Numaralandırma bittikten sonra arama yap
            SELECT *
            FROM AktifMusteriler
            WHERE AdSoyad LIKE @ara
               OR Telefon LIKE @ara
            ORDER BY MusteriId ASC", baglanti))
                {
                    
                    komut.Parameters.AddWithValue("@yil", yil);
                    komut.Parameters.AddWithValue(
                        "@ara", "%" + txtAra.Text.Trim() + "%");

                    DataTable tablo = new DataTable();
                    new SqlDataAdapter(komut).Fill(tablo);

                   
                    liste.DataSource = tablo;

                   
                    if (liste.Columns["SiraNo"] != null)
                    {
                        liste.Columns["SiraNo"].HeaderText = "Sıra No";
                        liste.Columns["SiraNo"].DisplayIndex = 0;
                    }

                   
                    if (liste.Columns["MusteriId"] != null)
                        liste.Columns["MusteriId"].Visible = false;

                    
                    if (liste.Columns["AdSoyad"] != null)
                        liste.Columns["AdSoyad"].HeaderText = "Ad Soyad";

                    if (liste.Columns["Telefon"] != null)
                        liste.Columns["Telefon"].HeaderText = "Telefon";

                    if (liste.Columns["Notlar"] != null)
                        liste.Columns["Notlar"].HeaderText = "Notlar";

                    
                    liste.ClearSelection();
                }
            }
            catch (Exception hata)
            {
                MessageBox.Show(
                    "Müşteriler yüklenemedi: " + hata.Message);
            }
        }


       
        void MusteriSec(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0) return;

            DataGridViewRow satir = liste.Rows[e.RowIndex];

          
            seciliId = Convert.ToInt32(satir.Cells["MusteriId"].Value);

            
            txtAdSoyad.Text = Convert.ToString(satir.Cells["AdSoyad"].Value);
            txtTelefon.Text = Convert.ToString(satir.Cells["Telefon"].Value);
            txtNotlar.Text = Convert.ToString(satir.Cells["Notlar"].Value);
        }

      
        void MusteriKaydet(object sender, EventArgs e)
        {
            
            if (seciliId == 0)
            {
                MessageBox.Show(
                    "Yeni müşteri kaydı bu ekrandan yapılamaz.\n\n" +
                    "Müşteri, hisse satışı sırasında oluşturulur.",
                    "Bilgilendirme",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
                return;
            }

            
            if (string.IsNullOrWhiteSpace(txtAdSoyad.Text))
            {
                MessageBox.Show("Lütfen müşteri adını gir.");
                txtAdSoyad.Focus();
                return;
            }

            try
            {
                using (SqlConnection baglanti = new SqlConnection(adres))
                {
                    baglanti.Open();

                    
                    string sorgu = @"
                        UPDATE Musteriler
                        SET AdSoyad = @ad,
                            Telefon = @telefon,
                            Notlar = @notlar
                        WHERE MusteriId = @id";

                    using (SqlCommand komut = new SqlCommand(sorgu, baglanti))
                    {
                        
                        komut.Parameters.AddWithValue("@ad", txtAdSoyad.Text.Trim());
                        komut.Parameters.AddWithValue("@telefon", txtTelefon.Text.Trim());
                        komut.Parameters.AddWithValue("@notlar", txtNotlar.Text.Trim());
                        komut.Parameters.AddWithValue("@id", seciliId);

                        int sonuc = komut.ExecuteNonQuery();

                        if (sonuc == 0)
                        {
                            MessageBox.Show("Müşteri kaydı bulunamadı.");
                            return;
                        }
                    }
                }

                MessageBox.Show("Müşteri bilgileri güncellendi.");

               
                Temizle();
                Listele();
            }
            catch (Exception hata)
            {
                MessageBox.Show(
                    "Güncelleme işlemi başarısız: " + hata.Message);
            }
        }

       
        void Temizle()
        {
            
            seciliId = 0;

            
            txtAdSoyad.Clear();
            txtTelefon.Clear();
            txtNotlar.Clear();

           
            liste.ClearSelection();

            
            txtAdSoyad.Focus();
        }
    }
}
