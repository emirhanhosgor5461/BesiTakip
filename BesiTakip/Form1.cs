using System;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.IO;
using System.Windows.Forms;

namespace BesiTakip
{
    public partial class Form1 : Form
    {
        const string Adres = @"Server=emirhan54\SQLEXPRESS;Database=besi;Integrated Security=True";
        const int Yil = 2027;   

        readonly Color koyuYesil = Color.FromArgb(27, 67, 50);
        readonly Color zemin = Color.FromArgb(244, 246, 244);

        DataGridView liste;
        Label lblHayvan, lblBos, lblAlacak;
        NumericUpDown adet;
        Panel icerikPanel;
        Panel anaSayfaPanel;
        public Form1()
        {
            InitializeComponent();

            
            WindowState = FormWindowState.Maximized;
            StartPosition = FormStartPosition.CenterScreen;
         

            EkraniKur();

            Load += (s, e) => Yenile();   
        }

       
        void EkraniKur()
        {

            Text = "Çukuroğulları - Kurban Satış Sistemi";
            ClientSize = new Size(1080, 620);
            StartPosition = FormStartPosition.CenterScreen;
            Font = new Font("Segoe UI", 10);
            BackColor = zemin;
            
            icerikPanel = new Panel
            {
                Dock = DockStyle.Fill,
                BackColor = zemin
            };
            
            liste = new DataGridView
            {
                Dock = DockStyle.Fill,
                ReadOnly = true,
                AllowUserToAddRows = false,
                AllowUserToResizeRows = false,
                RowHeadersVisible = false,
                BorderStyle = BorderStyle.None,
                BackgroundColor = Color.White,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                EnableHeadersVisualStyles = false,
                ColumnHeadersHeight = 40,
                ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing,
                CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal,
                ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.None
            };
            liste.MultiSelect = true;
            liste.RowTemplate.Height = 34;
            liste.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            liste.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            liste.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI", 10, FontStyle.Bold);
            liste.ColumnHeadersDefaultCellStyle.BackColor = koyuYesil;
            liste.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
            liste.ColumnHeadersDefaultCellStyle.SelectionBackColor = koyuYesil;
            liste.CellFormatting += SatirRenklendir;
            liste.DataBindingComplete += (s, e) =>
            {
                var fiyat = liste.Columns["Hisse Fiyatı"];
                if (fiyat != null)
                {
                    fiyat.DefaultCellStyle.Format = "N0";
                    fiyat.DefaultCellStyle.NullValue = "Belli değil";
                }
                liste.ClearSelection();   
            };

           
            var alt = new FlowLayoutPanel
            {
                Dock = DockStyle.Bottom,
                Height = 60,
                FlowDirection = FlowDirection.RightToLeft,
                Padding = new Padding(10)
            };
            var ekle = new Button
            {
                Text = "+ Hayvan Ekle",
                Width = 160,
                Height = 38,
                BackColor = koyuYesil,
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Cursor = Cursors.Hand
            };
            ekle.Click += HayvanEkle;
            adet = new NumericUpDown { Minimum = 1, Maximum = 200, Width = 80, Margin = new Padding(3, 8, 10, 3) };
            alt.Controls.Add(ekle);
            alt.Controls.Add(adet);
           
            var sil = new Button
            {
                Text = "Seçilenleri Sil",
                Width = 150,
                Height = 38,
                BackColor = Color.FromArgb(176, 42, 55),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Cursor = Cursors.Hand
            };

            sil.Click += HayvanlariSil;
            alt.Controls.Add(sil);

            
            var ust = new TableLayoutPanel { Dock = DockStyle.Top, Height = 120, ColumnCount = 3, Padding = new Padding(8) };
            for (int i = 0; i < 3; i++)
                ust.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 33.33f));
            lblHayvan = KutuEkle(ust, "Hayvan Sayısı", 0);
            lblBos = KutuEkle(ust, "Boş Hisse", 1);
            lblAlacak = KutuEkle(ust, "Kalan Alacak", 2);

            
            var menu = new Panel { Dock = DockStyle.Left, Width = 230, BackColor = koyuYesil };
            string[] basliklar = { "Hayvanlar", "Müşteriler", "Ödemeler", "Genel Ödeme Takip", "Raporlar" };
            for (int i = basliklar.Length - 1; i >= 0; i--)
            {
                var b = new Button
                {
                    Text = basliklar[i],
                    Dock = DockStyle.Top,
                    Height = 48,
                    FlatStyle = FlatStyle.Flat,
                    ForeColor = Color.White,
                    TextAlign = ContentAlignment.MiddleLeft,
                    Padding = new Padding(20, 0, 0, 0),
                    Cursor = Cursors.Hand
                };
                b.FlatAppearance.BorderSize = 0;
                b.FlatAppearance.MouseOverBackColor = Color.FromArgb(45, 106, 79);
              
                if (i == 0)
                    b.Click += (s, e) =>
                    {
                        if (aktifEkran != null)
                        {
                            icerikPanel.Controls.Remove(aktifEkran);
                            aktifEkran.Close();
                            aktifEkran.Dispose();
                            aktifEkran = null;
                        }

                        anaSayfaPanel.Visible = true;
                        Yenile();
                    };
                if (i == 2)
                    b.Click += (s, e) =>
                    {
                        EkranAc(new OdemeForm(Adres, Yil));
                    };
                
                else if (i == 3)
                    b.Click += (s, e) =>
                    {
                        EkranAc(new OdemeTakipForm(Adres, Yil));
                    };
               
                else if (i == 1)
                    b.Click += (s, e) =>
                    {
                        EkranAc(new MusterilerForm(Adres, Yil));
                    };


                
                else if (i == 4)
                    b.Click += (s, e) =>
                    {
                        EkranAc(new RaporlarForm(Adres, Yil));
                    };



                menu.Controls.Add(b);
            }



            string logoYolu = Path.Combine(Application.StartupPath, "bayrak.png");

            if (File.Exists(logoYolu))
            {
                
                Panel logoPanel = new Panel
                {
                    Dock = DockStyle.Top,
                    Height = 210,
                    BackColor = koyuYesil
                };

                
                PictureBox bayrak = new PictureBox
                {
                    Image = Image.FromFile(logoYolu),
                    SizeMode = PictureBoxSizeMode.Zoom,
                    Dock = DockStyle.Top,
                    Height = 160
                };

               
                Label firmaAdi = new Label
                {
                    Text = "ÇUKUROĞULLARI",
                    Dock = DockStyle.Bottom,
                    Height = 45,
                    ForeColor = Color.White,
                    BackColor = koyuYesil,
                    Font = new Font("Segoe UI", 14, FontStyle.Bold),
                    TextAlign = ContentAlignment.MiddleCenter
                };

                logoPanel.Controls.Add(bayrak);
                logoPanel.Controls.Add(firmaAdi);

                menu.Controls.Add(logoPanel);
            }


            anaSayfaPanel = new Panel
                {
                    Dock = DockStyle.Fill,
                    BackColor = zemin
                };

                anaSayfaPanel.Controls.Add(liste);
                anaSayfaPanel.Controls.Add(alt);
                anaSayfaPanel.Controls.Add(ust);

                icerikPanel.Controls.Add(anaSayfaPanel);

                
                Controls.Add(icerikPanel);
                Controls.Add(menu);

            }
          
            void EkranAc(Form yeniEkran)
            {
                if (aktifEkran != null)
                {
                    icerikPanel.Controls.Remove(aktifEkran);
                    aktifEkran.Close();
                    aktifEkran.Dispose();
                }

                anaSayfaPanel.Visible = false;

                aktifEkran = yeniEkran;
                aktifEkran.TopLevel = false;
                aktifEkran.FormBorderStyle = FormBorderStyle.None;
                aktifEkran.Dock = DockStyle.Fill;

                icerikPanel.Controls.Add(aktifEkran);
                aktifEkran.Show();
            }
            
            Form aktifEkran;

            Label KutuEkle(TableLayoutPanel ust, string baslik, int sutun)
            {
                var kutu = new Panel { Dock = DockStyle.Fill, BackColor = Color.White, Margin = new Padding(6) };
                var sayi = new Label
                {
                    Text = "0",
                    Dock = DockStyle.Fill,
                    Font = new Font("Segoe UI", 20, FontStyle.Bold),
                    ForeColor = koyuYesil,
                    TextAlign = ContentAlignment.MiddleCenter
                };
                kutu.Controls.Add(sayi);
                kutu.Controls.Add(new Label { Text = baslik, Dock = DockStyle.Top, Height = 30, TextAlign = ContentAlignment.BottomCenter });
                ust.Controls.Add(kutu, sutun, 0);
                return sayi;
            }

          
            void SatirRenklendir(object sender, DataGridViewCellFormattingEventArgs e)
            {
                int bos = Convert.ToInt32(liste.Rows[e.RowIndex].Cells["Boş"].Value);
                e.CellStyle.BackColor = bos == 0 ? Color.FromArgb(250, 218, 214) : Color.FromArgb(226, 242, 228);
                e.CellStyle.SelectionBackColor = Color.FromArgb(82, 121, 111);
            }

            
            DataTable Getir(string sorgu)
            {
                using (var baglanti = new SqlConnection(Adres))
                using (var komut = new SqlCommand(sorgu, baglanti))
                {
                    komut.Parameters.AddWithValue("@yil", Yil);
                    var tablo = new DataTable();
                    new SqlDataAdapter(komut).Fill(tablo);
                    return tablo;
                }
            }


            void Yenile()
            {
                try
                {
                    liste.DataSource = Getir(@"
                    select h.HayvanNo as [Hayvan No],
                           count(s.HisseId) as [Dolu],
                           7 - count(s.HisseId) as [Boş],
                           h.HisseFiyati as [Hisse Fiyatı]
                    from Hayvanlar h
                    left join Hisseler s on s.HayvanId = h.HayvanId
                    where h.Yil = @yil
                    group by h.HayvanNo, h.HisseFiyati
                    order by h.HayvanNo");

                    var ozet = Getir(@"
                    select
                      (select count(*) from Hayvanlar where Yil = @yil),
                      (select count(*) * 7 from Hayvanlar where Yil = @yil)
                      - (select count(*) from Hisseler s
                         join Hayvanlar h on h.HayvanId = s.HayvanId where h.Yil = @yil),
                      (select isnull(sum(case when b.Borc > isnull(o.Odenen, 0)
                                              then b.Borc - isnull(o.Odenen, 0) else 0 end), 0)
                       from (select s.MusteriId, sum(isnull(h.HisseFiyati, 0)) as Borc
                             from Hisseler s join Hayvanlar h on h.HayvanId = s.HayvanId
                             where h.Yil = @yil group by s.MusteriId) b
                       left join (select MusteriId, sum(Tutar) as Odenen from Odemeler
                                  where Yil = @yil group by MusteriId) o
                         on o.MusteriId = b.MusteriId)").Rows[0];

                    lblHayvan.Text = ozet[0].ToString();
                    lblBos.Text = ozet[1].ToString();
                    lblAlacak.Text = Convert.ToDecimal(ozet[2]).ToString("N0") + " ₺";
                }
                catch (Exception hata)
                {
                    MessageBox.Show(hata.Message);
                }
            }
            void HayvanlariSil(object sender, EventArgs e)
            {
                if (liste.SelectedRows.Count == 0)
                {
                    MessageBox.Show("Lütfen silmek için hayvan seçin.");
                    return;
                }

                if (MessageBox.Show(
                    "Seçilen hayvanlar silinsin mi?",
                    "Silme Onayı",
                    MessageBoxButtons.YesNo,
                    MessageBoxIcon.Warning) != DialogResult.Yes)
                    return;

                try
                {
                    using (var baglanti = new SqlConnection(Adres))
                    {
                        baglanti.Open();

                        foreach (DataGridViewRow satir in liste.SelectedRows)
                        {
                            int hayvanNo = Convert.ToInt32(satir.Cells["Hayvan No"].Value);

                            using (var komut = new SqlCommand(@"
                    delete from Hisseler
                    where HayvanId in
                    (select HayvanId from Hayvanlar
                     where Yil = @yil and HayvanNo = @no);

                    delete from Hayvanlar
                    where Yil = @yil and HayvanNo = @no;", baglanti))
                            {
                                komut.Parameters.AddWithValue("@yil", Yil);
                                komut.Parameters.AddWithValue("@no", hayvanNo);
                                komut.ExecuteNonQuery();
                            }
                        }
                    }

                    Yenile();
                    MessageBox.Show("Seçilen hayvanlar silindi.");
                }
                catch (Exception hata)
                {
                    MessageBox.Show(hata.Message);
                }
            }
            void HayvanEkle(object sender, EventArgs e)
            {
                var cevap = MessageBox.Show(adet.Value + " hayvan eklensin mi?", "Onay", MessageBoxButtons.YesNo);
                if (cevap != DialogResult.Yes) return;

                try
                {
                    using (var baglanti = new SqlConnection(Adres))
                    using (var komut = new SqlCommand(@"
                    declare @son int = (select isnull(max(HayvanNo), 0) from Hayvanlar where Yil = @yil);
                    declare @i int = 1;
                    while @i <= @adet
                    begin
                        insert into Hayvanlar (Yil, HayvanNo) values (@yil, @son + @i);
                        set @i = @i + 1;
                    end", baglanti))
                    {
                        komut.Parameters.AddWithValue("@yil", Yil);
                        komut.Parameters.AddWithValue("@adet", (int)adet.Value);
                        baglanti.Open();
                        komut.ExecuteNonQuery();
                    }
                    Yenile();
                }
                catch (Exception hata)
                {
                    MessageBox.Show(hata.Message);
                }
            }
        }
    }

