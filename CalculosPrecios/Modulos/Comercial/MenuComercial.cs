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
    public partial class MenuComercial : Form
    {
        public MenuComercial()
        {
            InitializeComponent();
        }

        //Drag Form
        [DllImport("user32.DLL", EntryPoint = "ReleaseCapture")]
        private extern static void ReleaseCapture();

        [DllImport("user32.DLL", EntryPoint = "SendMessage")]
        private extern static void SendMessage(System.IntPtr hWnd, int wMsg, int wParam, int LParam);

        private void panelMovimientoFrm_MouseDown(object sender, MouseEventArgs e)
        {
            ReleaseCapture();
            SendMessage(this.Handle, 0x112, 0xf012, 0);
        }

        public void AbrirFormularios(object formFormulario)
        {
            Form frm = formFormulario as Form;
            frm.TopLevel = false;
            frm.Dock = DockStyle.Fill;
            this.panelPantallas.Controls.Add(frm);
            this.panelPantallas.Tag = frm;
            frm.Show();
        }

        //private void valorAdicionalPesoDeAceroToolStripMenuItem_Click(object sender, EventArgs e)
        //{

        //}

        //private void valorDensidadAceroToolStripMenuItem_Click(object sender, EventArgs e)
        //{

        //}

        //private void valorPlieguesToolStripMenuItem_Click(object sender, EventArgs e)
        //{

        //}

        //private void valorPorcentajePorMermaToolStripMenuItem_Click(object sender, EventArgs e)
        //{

        //}

        //private void litstaDeValoresDiametroAlambreToolStripMenuItem_Click(object sender, EventArgs e)
        //{

        //}

        //private void valoeCostoAdministraticoToolStripMenuItem_Click(object sender, EventArgs e)
        //{

        //}

        //private void valorCostoDelDiscoToolStripMenuItem_Click(object sender, EventArgs e)
        //{

        //}

        //private void valorCostoHoraHombreToolStripMenuItem_Click(object sender, EventArgs e)
        //{

        //}

        //private void valorToolStripMenuItem_Click(object sender, EventArgs e)
        //{

        //}

        //private void valorRatioToolStripMenuItem_Click(object sender, EventArgs e)
        //{

        //}

        //private void valorRangoPreciosToolStripMenuItem1_Click(object sender, EventArgs e)
        //{

        //}

        //private void valorCantidadDePersonalToolStripMenuItem_Click(object sender, EventArgs e)
        //{

        //}

        private void cDeMallasDeAceroToolStripMenuItem_Click(object sender, EventArgs e)
        {

        }

        private void cDeMallasAutoLimpiantesÁreaLibreToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count == 1)
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios(new CálculosPrecios.Modulos.Comercial.MallasAutoLimpiantesAreaLibreComercial());
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios(new CálculosPrecios.Modulos.Comercial.MallasAutoLimpiantesAreaLibreComercial());
            }

            this.BackColor = System.Drawing.Color.White;
        }

        private void btnCerrar_Click(object sender, EventArgs e)
        {
            this.Close();
        }

        private void btnMinimizar_Click(object sender, EventArgs e)
        {
            WindowState = FormWindowState.Minimized;
        }

        private void conGanchoToolStripMenuItem_Click(object sender, EventArgs e)
        {

        }

        private void sinGanchoToolStripMenuItem_Click(object sender, EventArgs e)
        {

        }

        private void conGanchoToolStripMenuItem1_Click(object sender, EventArgs e)
        {

        }

        private void sinGanchoToolStripMenuItem1_Click(object sender, EventArgs e)
        {

        }

        private void conTraslapeToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count == 1)
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios(new CálculosPrecios.Modulos.Comercial.MallasVflexTraslapeComercial());
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios(new CálculosPrecios.Modulos.Comercial.MallasVflexTraslapeComercial());
            }

            this.BackColor = System.Drawing.Color.White;
        }

        private void sinTraslapeToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count == 1)
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios(new CálculosPrecios.Modulos.Comercial.MallasVflexSinTraslapeComercial());
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios(new CálculosPrecios.Modulos.Comercial.MallasVflexSinTraslapeComercial());
            }

            this.BackColor = System.Drawing.Color.White;
        }

        private void fundidosConPernosToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count == 1)
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios(new CálculosPrecios.Modulos.Comercial.ModuloCeramicoFundido());
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios(new CálculosPrecios.Modulos.Comercial.ModuloCeramicoFundido());
            }

            this.BackColor = System.Drawing.Color.White;
        }

        private void cDeMallasDeAceroConVarillaToolStripMenuItem_Click(object sender, EventArgs e)
        {

        }

        private void cDeMallasDeAceroToolStripMenuItem1_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count == 1)
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios(new CálculosPrecios.Modulos.Comercial.MallasAceroComercial());
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios(new CálculosPrecios.Modulos.Comercial.MallasAceroComercial());
            }

            this.BackColor = System.Drawing.Color.White;
        }

        private void cDeMallasDeAceroConVarillasToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count == 1)
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios(new CálculosPrecios.Modulos.Comercial.MallasAceroConVarillaComercial());
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios(new CálculosPrecios.Modulos.Comercial.MallasAceroConVarillaComercial());
            }

            this.BackColor = System.Drawing.Color.White;
        }

        private void conGanchoToolStripMenuItem2_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count == 1)
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios(new CálculosPrecios.Modulos.Comercial.MallasHflexPliegueComercila());
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios(new CálculosPrecios.Modulos.Comercial.MallasHflexPliegueComercila());
            }

            this.BackColor = System.Drawing.Color.White;
        }

        private void sinGanchoToolStripMenuItem2_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count == 1)
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios(new CálculosPrecios.Modulos.Comercial.MallasHflexSinPliegueComercial());
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios(new CálculosPrecios.Modulos.Comercial.MallasHflexSinPliegueComercial());
            }

            this.BackColor = System.Drawing.Color.White;

        }

        private void conGanchoToolStripMenuItem3_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count == 1)
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios(new CálculosPrecios.Modulos.Comercial.MallasSflexPliegue_CostoComercial());
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios(new CálculosPrecios.Modulos.Comercial.MallasSflexPliegue_CostoComercial());
            }

            this.BackColor = System.Drawing.Color.White;
        }

        private void sinGanchoToolStripMenuItem3_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count == 1)
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios(new CálculosPrecios.Modulos.Comercial.MallasSflexSinPliegue_CostoComercial());
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios(new CálculosPrecios.Modulos.Comercial.MallasSflexSinPliegue_CostoComercial());
            }

            this.BackColor = System.Drawing.Color.White;

        }
    }
}
