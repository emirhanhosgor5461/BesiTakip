
using System;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Windows.Forms;

namespace BesiTakip
{
    public class OdemeTakipForm : Form
    {
        readonly string adres;
        readonly int yil;

        readonly Color koyuYesil = Color.FromArgb(27, 67, 50);
        readonly Color acikGri = Color.FromArgb(244, 246, 244);

        DataGridView hayvanListe;
        DataGridView musteriListe;

        Label lblBaslik;
        Label lblGenelBorc;
        Label lblGenelOdenen;
        Label lblGenelKalan;

        public OdemeTakipForm(string adres, int yil)
        {
            this.adres = adres;
            this.yil = yil;

            EkraniKur();
            HayvanlariListele();
        }

        void EkraniKur()
        {
            Text = "Genel Ödeme Takip";
            WindowState = FormWindowState.Maximized;
            StartPosition = FormStartPosition.CenterScreen;
            FormBorderStyle = FormBorderStyle.Sizable;
            MaximizeBox = true;
            MinimizeBox = true;

            Font = new Font("Segoe UI", 10);
            BackColor = Color.White;

            lblBaslik = new Label
            {
                Text = "GENEL ÖDEME TAKİP",
                Dock = DockStyle.Top,
                Height = 55,
                BackColor = koyuYesil,
                ForeColor = Color.White,
                Font = new Font("Segoe UI", 17, FontStyle.Bold),
                TextAlign = ContentAlignment.MiddleCenter
            };

            var ozet = new Panel
            {
                Dock = DockStyle.Top,
                Height = 110,
                BackColor = acikGri
            };

            lblGenelBorc = OzetEtiketi("TOPLAM BORÇ", 20, Color.Black);
            lblGenelOdenen = OzetEtiketi("TOPLAM ÖDENEN", 330, koyuYesil);
            lblGenelKalan = OzetEtiketi("TOPLAM KALAN", 640, Color.Firebrick);

            ozet.Controls.Add(lblGenelBorc);
            ozet.Controls.Add(lblGenelOdenen);
            ozet.Controls.Add(lblGenelKalan);

            hayvanListe = TabloYap();
            hayvanListe.Dock = DockStyle.Top;
            hayvanListe.Height = 260;
            hayvanListe.CellClick += HayvanSec;

            var hayvanBaslik = new Label
            {
                Text = "HAYVANLARIN ÖDEME DURUMU",
                Dock = DockStyle.Top,
                Height = 38,
                BackColor = Color.FromArgb(232, 239, 234),
                ForeColor = koyuYesil,
                Font = new Font("Segoe UI", 11, FontStyle.Bold),
                TextAlign = ContentAlignment.MiddleLeft
            };

            musteriListe = TabloYap();
            musteriListe.Dock = DockStyle.Fill;

            var musteriBaslik = new Label
            {
                Text = "SEÇİLEN HAYVANIN MÜŞTERİLERİ",
                Dock = DockStyle.Top,
                Height = 38,
                BackColor = Color.FromArgb(232, 239, 234),
                ForeColor = koyuYesil,
                Font = new Font("Segoe UI", 11, FontStyle.Bold),
                TextAlign = ContentAlignment.MiddleLeft
            };

            Controls.Add(musteriListe);
            Controls.Add(musteriBaslik);
            Controls.Add(hayvanListe);
            Controls.Add(hayvanBaslik);
            Controls.Add(ozet);
            Controls.Add(lblBaslik);
        }

        Label OzetEtiketi(string baslik, int x, Color renk)
        {
            return new Label
            {
                Text = baslik + "\nHenüz hesaplanmadı",
                Location = new Point(x, 20),
                Size = new Size(280, 75),
                Font = new Font("Segoe UI", 14, FontStyle.Bold),
                ForeColor = renk,
                TextAlign = ContentAlignment.MiddleCenter
            };
        }

        DataGridView TabloYap()
        {
            var g = new DataGridView
            {
                ReadOnly = true,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                AllowUserToResizeRows = false,
                RowHeadersVisible = false,
                MultiSelect = false,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                BackgroundColor = Color.White,
                BorderStyle = BorderStyle.None,
                EnableHeadersVisualStyles = false,
                ColumnHeadersHeight = 38
            };

            g.RowTemplate.Height = 34;
            g.ColumnHeadersDefaultCellStyle.BackColor = koyuYesil;
            g.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
            g.ColumnHeadersDefaultCellStyle.Font =
                new Font("Segoe UI", 10, FontStyle.Bold);

            g.DefaultCellStyle.SelectionBackColor =
                Color.FromArgb(82, 121, 111);

            g.AlternatingRowsDefaultCellStyle.BackColor = acikGri;

            return g;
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

        void HayvanlariListele()
        {
            DataTable tablo = Sorgu(@"
        SELECT
            h.HayvanId,
            h.HayvanNo,
            h.HisseFiyati,
            h.HisseFiyati * 7 AS GenelSatisBedeli,
            COUNT(s.HisseId) AS SatilanHisseAdedi,
            h.HisseFiyati * COUNT(s.HisseId) AS SatilanHisseBorcu,

            ISNULL(
                (
                    SELECT SUM(o.Tutar)
                    FROM Odemeler o
                    WHERE o.HayvanId = h.HayvanId
                      AND o.Yil = h.Yil
                ), 0
            ) AS Odenen,

            h.HisseFiyati * COUNT(s.HisseId) -
            ISNULL(
                (
                    SELECT SUM(o.Tutar)
                    FROM Odemeler o
                    WHERE o.HayvanId = h.HayvanId
                      AND o.Yil = h.Yil
                ), 0
            ) AS Kalan

        FROM Hayvanlar h
        LEFT JOIN Hisseler s ON s.HayvanId = h.HayvanId
        WHERE h.Yil = @yil
        GROUP BY h.HayvanId, h.HayvanNo, h.HisseFiyati, h.Yil
        ORDER BY h.HayvanNo",
                "@yil", yil);

            hayvanListe.DataSource = tablo;

            hayvanListe.Columns["HayvanId"].Visible = false;

            hayvanListe.Columns["HayvanNo"].HeaderText = "Hayvan No";
            hayvanListe.Columns["HisseFiyati"].HeaderText = "Hisse Fiyatı";
            hayvanListe.Columns["GenelSatisBedeli"].HeaderText = "7 Hissenin Genel Bedeli";
            hayvanListe.Columns["SatilanHisseAdedi"].HeaderText = "Satılan Hisse";
            hayvanListe.Columns["SatilanHisseBorcu"].HeaderText = "Satılan Hisselerin Borcu";
            hayvanListe.Columns["Odenen"].HeaderText = "Ödenen";
            hayvanListe.Columns["Kalan"].HeaderText = "Kalan";

            hayvanListe.Columns["HisseFiyati"].DefaultCellStyle.Format = "N2";
            hayvanListe.Columns["GenelSatisBedeli"].DefaultCellStyle.Format = "N2";
            hayvanListe.Columns["SatilanHisseBorcu"].DefaultCellStyle.Format = "N2";
            hayvanListe.Columns["Odenen"].DefaultCellStyle.Format = "N2";
            hayvanListe.Columns["Kalan"].DefaultCellStyle.Format = "N2";
        }

        void HayvanSec(object sender, DataGridViewCellEventArgs e)
        {
            
        }
    }
}
