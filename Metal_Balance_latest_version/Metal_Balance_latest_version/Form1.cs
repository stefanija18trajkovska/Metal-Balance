namespace Metal_Balance_latest_version
{
    public partial class Form1 : Form
    {
        public static int godina;
        public static int broj_denovi_mesec;
        public static int mesec;
        public Form1()
        {
            InitializeComponent();
            InitializeMyComponents();
        }
        private void InitializeMyComponents()
        {
            int currentYear = DateTime.Now.Year;
            this.textBox1.Text = Convert.ToString(currentYear);
        }
        private void Form1_Load(object sender, EventArgs e)
        {

        }

        private void MonthRadioButton_CheckedChanged(object sender, EventArgs e)
        {
           

        }

        private void label1_Click(object sender, EventArgs e)
        {

        }

        private void textBox1_TextChanged(object sender, EventArgs e)
        {
            godina = Convert.ToInt16(textBox1.Text);
        }

        private void button1_Click(object sender, EventArgs e)
        {
            broj_denovi_mesec = 0;

            if (radioButtonJanuari.Checked)
            {
                broj_denovi_mesec = 31;
                mesec = 1;
            }
            else if (radioButtonFevruari.Checked)
            {
                string tekstGodina = textBox1.Text;
                DateTime godina = new DateTime(int.Parse(tekstGodina), 1, 1);
                int year = godina.Year;
                broj_denovi_mesec = DateTime.IsLeapYear(year) ? 29 : 28;
                mesec = 2;
            }
            else if (radioButtonMart.Checked)
            {
                broj_denovi_mesec = 31;
                mesec = 3;
            }
            else if (radioButtonApril.Checked)
            {
                broj_denovi_mesec = 30;
                mesec = 4;
            }

            else if (radioButtonMaj.Checked)
            {
                broj_denovi_mesec = 31;
                mesec = 5;
            }
            else if (radioButtonJuni.Checked)
            {
                broj_denovi_mesec = 30;
                mesec = 6;
            }
            else if (radioButtonJuli.Checked)
            {
                broj_denovi_mesec = 31;
                mesec = 7;
            }
            else if (radioButtonAvgust.Checked)
            {
                broj_denovi_mesec = 31;
                mesec = 8;
            }
            else if (radioButtonSeptemvri.Checked)
            {
                broj_denovi_mesec = 30;
                mesec = 9;
            }
            else if (radioButtonOktomvri.Checked)
            {
                broj_denovi_mesec = 31;
                mesec = 10;
            }
            else if (radioButtonNoemvri.Checked)
            {
                broj_denovi_mesec = 30;
                mesec = 11;
            }
            else if (radioButtonDekemvri.Checked)
            {
                broj_denovi_mesec = 31;
                mesec = 12;
            }
            this.Close();
        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {
           
        }
    }
}
