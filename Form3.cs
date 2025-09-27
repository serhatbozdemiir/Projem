using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Data.OleDb;


namespace kurstakip
{
    public partial class Form3 : Form
    {
        public Form3()
        {
            InitializeComponent();
        }

        private void label5_Click(object sender, EventArgs e)
        {

        }

        OleDbConnection baglantim = new OleDbConnection("Provider=Microsoft.ACE.OLEDB.12.0; DATA Source=personel.accdb");

        private void personelleri_goster()
        {
            try
            {
                baglantim.Open();
                OleDbDataAdapter personelleri_listele = new OleDbDataAdapter("select tcno as[TC KİMLİK NO],ad as[ADI],soyad as[SOYADI],cinsiyet as[CİNSİYETİ],mezuniyet as[MEZUNİYETİ],dogumtarihi as[DOĞUM TARİHİ],gorevi as[GÖREVİ],gorevyeri as[GÖREV YERİ],maasi as [MAAŞI] FROM personeller ORDER BY ad ASC", baglantim);
                DataSet dshafiza = new DataSet();
                personelleri_listele.Fill(dshafiza);
                dataGridView1.DataSource = dshafiza.Tables[0];
                baglantim.Close();
            }
            catch (Exception hatamsj)
            {
                MessageBox.Show(hatamsj.Message, "Kurs Takip Programı", MessageBoxButtons.OK, MessageBoxIcon.Error);
                baglantim.Close();
            }
        }      
              //sınıf clası burada
              kurs ma = new kurs();
        private void Form3_Load(object sender, EventArgs e)
        {
            //kurs klasının kodları burada
            string sql = "select * from hocalarindersleri order by kurs";
            ma.lblistele(sql, lbKurs);
            ma.lblistele2(dgvlistele);

            personelleri_goster();
            this.Text="KULLANICI İŞLEMLERİ";
            label19.Text = Form1.adi + " " + Form1.soyadi;
            label28.Text = Form1.adi + " " + Form1.soyadi;
            pictureBox1.Height = 150;pictureBox1.Width = 150;
            pictureBox1.SizeMode = PictureBoxSizeMode.StretchImage;
            pictureBox1.BorderStyle = BorderStyle.Fixed3D;

            pictureBox2.Height = 150; pictureBox2.Width = 150;
            pictureBox2.SizeMode = PictureBoxSizeMode.StretchImage;
            pictureBox2.BorderStyle = BorderStyle.Fixed3D;

            pictureBox3.Height = 150; pictureBox2.Width = 150;
            pictureBox3.SizeMode = PictureBoxSizeMode.StretchImage;
            pictureBox3.BorderStyle = BorderStyle.Fixed3D;
            try
            {
                pictureBox2.Image = Image.FromFile(Application.StartupPath + "\\kullaniciresimler\\" + Form1.tcno + ".jpg");
            }
            catch
            {
                pictureBox2.Image = Image.FromFile(Application.StartupPath + "\\kullaniciresimler\\resimyok.jpg");
            }
            try
            {
                pictureBox3.Image = Image.FromFile(Application.StartupPath + "\\kullaniciresimler\\" + Form1.tcno + ".jpg");
            }
            catch
            {
                pictureBox3.Image = Image.FromFile(Application.StartupPath + "\\kullaniciresimler\\resimyok.jpg");
            }
            maskedTextBox1.Mask = "00000000000";
            tbTC.Mask = "00000000000";
        }

        private void button1_Click(object sender, EventArgs e)
        {
            bool kayit_arama_durumu = false;
            if(maskedTextBox1.Text.Length==11)
            {
                baglantim.Open();
                OleDbCommand selectsorgu = new OleDbCommand("select * from personeller where tcno='" + maskedTextBox1.Text + "'", baglantim);
                OleDbDataReader kayitokuma = selectsorgu.ExecuteReader();
                while(kayitokuma.Read())
                {
                    kayit_arama_durumu = true;
                    try
                    {
                        pictureBox1.Image = Image.FromFile(Application.StartupPath + "\\personelresimler\\" + kayitokuma.GetValue(0) + ".jpg");
                    }
                    catch
                    {
                        pictureBox1.Image = Image.FromFile(Application.StartupPath + "\\personelresimler\\resimyok.jpg");
                    }
                    label10.Text = kayitokuma.GetValue(1).ToString();
                    label11.Text = kayitokuma.GetValue(2).ToString();
                    if (kayitokuma.GetValue(3).ToString() == "Bay")
                        label12.Text = "Bay";
                    else
                        label12.Text = "Bayan";
                    label13.Text = kayitokuma.GetValue(4).ToString();
                    label14.Text = kayitokuma.GetValue(5).ToString();
                    label15.Text = kayitokuma.GetValue(6).ToString();
                    label16.Text = kayitokuma.GetValue(7).ToString();
                    label17.Text = kayitokuma.GetValue(8).ToString();
                    break;
                }
                if (kayit_arama_durumu == false)
                    MessageBox.Show("Aranan Kayıt Bulunamadı!", "Kurs Takip Programı",MessageBoxButtons.OK, MessageBoxIcon.Error);
                baglantim.Close();
            }
            else
            {
                MessageBox.Show("Lütfen 11 Haneli Bir TC Kimlik No Girin!", "Kurs Takip Programı", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void lbKurs_MouseClick(object sender, MouseEventArgs e)
        {
            if (lbKurs.SelectedIndex >= 0)
            {
                string sql = "select * from kurshocalari where kursid=" + lbKurs.SelectedValue.ToString();
                ma.lblistele(sql, lbÖgretmen);
            }
        }

        private void dtTarih_ValueChanged(object sender, EventArgs e)
        {
            if (lbÖgretmen.SelectedIndex >= 0)
            {
                string doktorno, tarih;
                doktorno = lbÖgretmen.SelectedValue.ToString();
                tarih = dtTarih.Value.ToShortDateString();
                string sql = "select * from saatler where saatno " + "not in (select saatno from randevular " + "where ogretmenid=" + doktorno + " and " + "tarih='" + tarih + "')";
                ma.lblistele(sql, lbSaat);
            }
        }

        private void btnDers_Click(object sender, EventArgs e)
        {
            if (tbkursiyer.Text.Length < 10 || tbkursiyer.Text == "")
                label23.ForeColor = Color.Red;
            else
                label23.ForeColor = Color.Black;

            if (tbTC.Text.Length < 11 || tbTC.Text == "")
                label24.ForeColor = Color.Red;
            else
                label24.ForeColor = Color.Black;

            if (tbTC.Text.Length == 11)
            {
                ma.randevu_al(tbkursiyer.Text, tbTC.Text, lbÖgretmen.SelectedValue.ToString(), dtTarih.Value.ToShortDateString(), lbSaat.SelectedValue.ToString());
                ma.lblistele2(dgvlistele);
            }
            else
            {
                MessageBox.Show("Lütfen Kırmızı Alanları Kontrol Edin!", "Kurs Takip Programı", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }

            
        }

        private void btnCikis_Click(object sender, EventArgs e)
        {
            DialogResult cevap = MessageBox.Show("Emin Misiniz ?", "Proğram Kapatılıyor", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2);
            if (cevap == DialogResult.Yes)
                Application.Exit();
        }

        private void button2_Click(object sender, EventArgs e)
        {
            DialogResult cevap = MessageBox.Show("Emin Misiniz ?", "Proğram Kapatılıyor", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2);
            if (cevap == DialogResult.Yes)
                Application.Exit();
        }
    }
}
