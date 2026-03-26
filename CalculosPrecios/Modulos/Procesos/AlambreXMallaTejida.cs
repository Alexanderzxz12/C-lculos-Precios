using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace CalculosPrecios.Modulos
{
    public partial class AlambreXMallaTejida : Form
    {
        //VARIABLES DE RESULTADO
        double resultadoPesoTotalAcero = 0;
        double resultado1 = 0;
        double resultado2 = 0;
        double resultado3 = 0;
        decimal resultado4 = 0;
        double resultado5 = 0;
        double resultado6 = 0;

        //VARIABLES DE CAPTURA DE DATOS
        double spa = 0;
        double fll = 0;
        double largo = 0;
        double ancho = 0;
        double diametroAlambre = 0;
        double pesoAlambre = 0;
        double Cantidad = 0;

        public AlambreXMallaTejida()
        {
            InitializeComponent();
        }

        //Drag Form
        [DllImport("user32.DLL", EntryPoint = "ReleaseCapture")]
        private extern static void ReleaseCapture();

        [DllImport("user32.DLL", EntryPoint = "SendMessage")]
        private extern static void SendMessage(System.IntPtr hWnd, int wMsg, int wParam, int LParam);

        private void AlambreXMallaTejida_Load(object sender, EventArgs e)
        {
            Calcular5();
        }

        private void btnCerrar_Click(object sender, EventArgs e)
        {
            this.Close();
        }

        private void btnMinimizar_Click(object sender, EventArgs e)
        {
            WindowState = FormWindowState.Minimized;
        }

        private void panelMovimientoFrm_MouseDown(object sender, MouseEventArgs e)
        {
            ReleaseCapture();
            SendMessage(this.Handle, 0x112, 0xf012, 0);
        }

        private void btnCalcular_Click(object sender, EventArgs e)
        {
            Calcular1();
            Calcular2();
            Calcular3();
            Calcular5();
            Calcular6();
        }

        //CALCULO NUMERO 1 / PESO MOLECULAR X CANTIDAD--------------------------------------------------------------
        private void txtPesoAlambre_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar) && (e.KeyChar != '.'))
            {
                e.Handled = true;
            }

            // only allow one decimal point
            if ((e.KeyChar == '.') && ((sender as TextBox).Text.IndexOf('.') > -1))
            {
                e.Handled = true;
            }

            if ((int)e.KeyChar == (int)Keys.Enter)
            {
                Calcular1();

                Calcular6();
            }
        }

        private void txtCantidad_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar) && (e.KeyChar != '.'))
            {
                e.Handled = true;
            }

            // only allow one decimal point
            if ((e.KeyChar == '.') && ((sender as TextBox).Text.IndexOf('.') > -1))
            {
                e.Handled = true;
            }

            if ((int)e.KeyChar == (int)Keys.Enter)
            {
                Calcular1();

                Calcular6();
            }
        }

        public void Calcular1()
        {
            if(txtPesoAlambre.Text == "" || txtPesoAlambre == null) {txtPesoAlambre.Text = "0";}
            if (txtCantidad.Text == "" || txtCantidad == null) { txtCantidad.Text = "0"; }

            pesoAlambre = Convert.ToDouble(txtPesoAlambre.Text);
            Cantidad = Convert.ToDouble(txtCantidad.Text);

            resultadoPesoTotalAcero = pesoAlambre * Cantidad;
            txtPesoTotalAcero.Text = Convert.ToString(resultadoPesoTotalAcero);
        }
        //---FIN --------------------------------------------------------------------------------------

        //CALCULO NUMERO 2 / LARGO, ANCHO, DIAMETRO DEL ALAMBRE------------------------------------------------------
        private void txtLargo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar) && (e.KeyChar != '.'))
            {
                e.Handled = true;
            }

            // only allow one decimal point
            if ((e.KeyChar == '.') && ((sender as TextBox).Text.IndexOf('.') > -1))
            {
                e.Handled = true;
            }

            if ((int)e.KeyChar == (int)Keys.Enter)
            {
                Calcular2();

                Calcular6();
            }
        }

        private void txtAncho_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar) && (e.KeyChar != '.'))
            {
                e.Handled = true;
            }

            // only allow one decimal point
            if ((e.KeyChar == '.') && ((sender as TextBox).Text.IndexOf('.') > -1))
            {
                e.Handled = true;
            }

            if ((int)e.KeyChar == (int)Keys.Enter)
            {
                Calcular2();

                Calcular6();
            }
        }

        private void txtDiametroAlambre_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar) && (e.KeyChar != '.'))
            {
                e.Handled = true;
            }

            // only allow one decimal point
            if ((e.KeyChar == '.') && ((sender as TextBox).Text.IndexOf('.') > -1))
            {
                e.Handled = true;
            }

            if ((int)e.KeyChar == (int)Keys.Enter)
            {
                Calcular2();

                Calcular6();
            }
        }

        public void Calcular2()
        {
            if (txtLargo.Text == "" || txtLargo == null) { txtLargo.Text = "0"; }
            if (txtAncho.Text == "" || txtAncho == null) { txtAncho.Text = "0"; }
            if (txtDiametroAlambre.Text == "" || txtDiametroAlambre == null) { txtDiametroAlambre.Text = "0"; }

            ancho = Convert.ToDouble(txtLargo.Text);
            largo = Convert.ToDouble(txtAncho.Text);
            diametroAlambre = Convert.ToDouble(txtDiametroAlambre.Text);

            resultado1 = (largo * ancho) /((largo + diametroAlambre)*(ancho + diametroAlambre))*100;
            string resultado1S = Convert.ToString(resultado1);

            if (resultado1S.Length > 12)
            {
                lblResultadoDato1.Text = string.Format("{0}", resultado1S.Substring(0, 12));
            }
            else
            {
                lblResultadoDato1.Text = Convert.ToString(resultado1);
            }
        }
        //---FIN --------------------------------------------------------------------------------------

        //CALCULO NUMERO 2 / SPA, FL, DATO1, DIAMETRO DEL ALAMBRE Y VARIABLES FIJAS-------------------------------------
        private void txtSpa_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar) && (e.KeyChar != '.'))
            {
                e.Handled = true;
            }

            // only allow one decimal point
            if ((e.KeyChar == '.') && ((sender as TextBox).Text.IndexOf('.') > -1))
            {
                e.Handled = true;
            }

            if ((int)e.KeyChar == (int)Keys.Enter)
            {
                Calcular3();

                Calcular6();
            }
        }

        private void txtFlL_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar) && (e.KeyChar != '.'))
            {
                e.Handled = true;
            }

            // only allow one decimal point
            if ((e.KeyChar == '.') && ((sender as TextBox).Text.IndexOf('.') > -1))
            {
                e.Handled = true;
            }

            if ((int)e.KeyChar == (int)Keys.Enter)
            {
                Calcular3();

                Calcular6();
            }
        }

        public void Calcular3()
        {
            if (txtSpa.Text == "" || txtSpa == null) { txtSpa.Text = "0"; }
            if (txtFlL.Text == "" || txtFlL == null) { txtFlL.Text = "0"; }
            if (txtDiametroAlambre.Text == "" || txtDiametroAlambre == null) { txtDiametroAlambre.Text = "0"; }
            if (lblResultadoDato1.Text == "**" || lblResultadoDato1 == null) { lblResultadoDato1.Text = "0"; }

            spa = Convert.ToDouble(txtSpa.Text);
            fll = Convert.ToDouble(txtFlL.Text);
            diametroAlambre = Convert.ToDouble(txtDiametroAlambre.Text);
            resultado1 = Convert.ToDouble(lblResultadoDato1.Text);

            resultado2 = (spa + 80) * fll * (1 - resultado1/100) * diametroAlambre * 1.2;
            string resultado2S = Convert.ToString(resultado2);

            if (resultado2S.Length > 12)
            {
                lblResultadoDato2.Text = string.Format("{0}", resultado2S.Substring(0, 12));
            }
            else
            {
                lblResultadoDato2.Text = Convert.ToString(resultado2);
            }
        }
        //---FIN --------------------------------------------------------------------------------------

        //CALCULO NUMERO 4 / DATO 3 Y UN NUEMRO FIJOS-------------------------------------
        public void Calcular5()
        {
            if (lblResultadoDato3.Text == "**" || lblResultadoDato3 == null) { lblResultadoDato3.Text = "0"; }

            resultado3 = Convert.ToDouble(lblResultadoDato3.Text);

            resultado4 = Convert.ToDecimal(resultado3) / 1000000000;
            string resultado4V = Convert.ToString(resultado4);

            if (resultado4V.Length > 10002)
            {
                lblResultadoDato4.Text = string.Format("{0}", resultado4V.Substring(0, 120000));
            }
            else
            {
                lblResultadoDato4.Text = Convert.ToString(resultado4);
            }
        }
        //---FIN --------------------------------------------------------------------------------------

        //CALCULO NUMERO 5 / DATO 2 Y DATO 4-------------------------------------
        public void Calcular6()
        {
            if (lblResultadoDato2.Text == "**" || lblResultadoDato2 == null) { lblResultadoDato2.Text = "0"; }
            if (lblResultadoDato4.Text == "" || lblResultadoDato4 == null) { lblResultadoDato4.Text = "0"; }

            resultado2 = Convert.ToDouble(lblResultadoDato2.Text);
            resultado4 = Convert.ToDecimal(lblResultadoDato4.Text);

            resultado5 = Convert.ToDouble(resultado4) * resultado2;
            string resultado5V = Convert.ToString(resultado5);

            if (resultado5V.Length > 12)
            {
                lblResultadoDato5.Text = string.Format("{0}", resultado5V.Substring(0, 12));
                txtPesoAlambre.Text = string.Format("{0}", resultado5V.Substring(0, 5));
            }
            else
            {
                lblResultadoDato5.Text = Convert.ToString(resultado5);
            }
        }
        //---FIN --------------------------------------------------------------------------------------

        private void ckDato6_CheckedChanged(object sender, EventArgs e)
        {
            if (ckDato6.Checked == true)
            {
                lblLeyendaDato6.Text = "SI";
                lblResultadoDato6.Text = "14";
            }
            else
            {
                lblLeyendaDato6.Text = "NO";
                lblResultadoDato6.Text = "0";
            }
        }






        private void txtPesoTotalAcero_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar) && (e.KeyChar != '.'))
            {
                e.Handled = true;
            }

            // only allow one decimal point
            if ((e.KeyChar == '.') && ((sender as TextBox).Text.IndexOf('.') > -1))
            {
                e.Handled = true;
            }
        }

        private void btnLimpiar_Click(object sender, EventArgs e)
        {
            txtSpa.Text = "";
            txtFlL.Text = "";
            txtLargo.Text = "";
            txtAncho.Text = "";
            txtDiametroAlambre.Text = "";
            txtPesoAlambre.Text = "";
            txtCantidad.Text = "";
            txtPesoTotalAcero.Text = "";
        }
    }
}
