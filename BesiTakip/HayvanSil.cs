using System;
using System.Collections.Generic;
using System.Data.SqlClient;
using System.Drawing;
using System.Windows.Forms;

namespace BesiTakip
{
    public partial class Form1
    {
        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            liste.MultiSelect = true;   

            var sil = new Button
            {
                Text = "Seçilenleri Sil",
                Width = 150,
                Height = 38,
                BackColor = Color.FromArgb(176, 42, 55),   
                FlatStyle = FlatStyle.Flat,
                Cursor = Cursors.Hand
            };
            sil.Click += HayvanSil;

            foreach (Control c in Controls)
                if (c is FlowLayoutPanel) c.Controls.Add(sil);
        }

        void HayvanSil(object sender, EventArgs e)
        {
           
            var numaralar = new List<int>();
            foreach (DataGridViewRow satir in liste.SelectedRows)
                numaralar.Add(Convert.ToInt32(satir.Cells["Hayvan No"].Value));
            numaralar.Sort();

            if (numaralar.Count == 0)
            {
                MessageBox.Show("Önce listeden hayvan seç.");
                return;
            }

            if (MessageBox.Show("Şu hayvanlar silinsin mi?\n" + string.Join(", ", numaralar),
                    "Onay", MessageBoxButtons.YesNo) != DialogResult.Yes) return;

            var silinemeyen = new List<int>();   

            try
            {
                using (var baglanti = new SqlConnection(Adres))
                {
                    baglanti.Open();
                    foreach (int no in numaralar)
                    {
                        using (var komut = new SqlCommand(@"
                            delete from Hayvanlar
                            where Yil = @yil and HayvanNo = @no
                              and not exists (select 1 from Hisseler s
                                              where s.HayvanId = Hayvanlar.HayvanId)", baglanti))
                        {
                            komut.Parameters.AddWithValue("@yil", Yil);
                            komut.Parameters.AddWithValue("@no", no);
                            if (komut.ExecuteNonQuery() == 0) silinemeyen.Add(no);
                        }
                    }
                }

                if (silinemeyen.Count > 0)
                    MessageBox.Show("Müşterisi olduğu için silinmeyenler: " + string.Join(", ", silinemeyen));
            }
            catch (Exception hata)
            {
                MessageBox.Show(hata.Message);
            }

            Yenile();
        }
    }
}