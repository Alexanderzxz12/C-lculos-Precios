using System;
using System.Windows.Forms;

namespace CalculosPrecios.Modulos
{
    public partial class PantallaInicio : Form
    {
        int contadorInicio;

        public PantallaInicio()
        {
            InitializeComponent();
        }

        private void PantallaInicio_Load(object sender, EventArgs e)
        {
            Inicio();
        }

        private void timer_Tick(object sender, EventArgs e)
        {
            contadorInicio = contadorInicio - 1;
            if (contadorInicio == 0)
            {
                this.timer.Enabled = false;
                Modulos.Menu menu = new Modulos.Menu();

                this.Hide();
                menu.ShowDialog();
            }
        }

        public void Inicio()
        {
            contadorInicio = 20;
            this.lblContadorInicio.Text = Convert.ToInt32(contadorInicio).ToString();
            this.timer.Enabled = true;
        }
    }
}
