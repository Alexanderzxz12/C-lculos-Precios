using CálculosPrecios.Modulos.Procesos;
using CálculosPrecios.Modulos.Procesos.Mantenimientos;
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
    public partial class MenuProcesos : Form
    {
        public MenuProcesos()
        {
            InitializeComponent();
        }

        //Drag Form
        [DllImport("user32.DLL", EntryPoint = "ReleaseCapture")]
        private extern static void ReleaseCapture();

        [DllImport("user32.DLL", EntryPoint = "SendMessage")]
        private extern static void SendMessage(System.IntPtr hWnd, int wMsg, int wParam, int LParam);

        public void AbrirFormularios(object formFormulario)
        {
            Form frm = formFormulario as Form;
            frm.TopLevel = false;
            frm.Dock = DockStyle.Fill;
            this.panelPantallas.Controls.Add(frm);
            this.panelPantallas.Tag = frm;
            frm.Show();
        }

        public void AbrirFormularios2(object formFormulario)
        {
            Form frm = formFormulario as Form;
            frm.TopLevel = false;
            frm.Dock = DockStyle.Fill;
            this.panelPantallas.Controls.Add(frm);
            this.panelPantallas.Tag = frm;
            //frm.StartPosition = FormStartPosition.CenterScreen;
            frm.Show();
        }

        private void btnMinimizar_Click(object sender, EventArgs e)
        {
            WindowState = FormWindowState.Minimized;
        }

        private void btnCerrar_Click(object sender, EventArgs e)
        {
            this.Close();
        }

        private void panelMovimientoFrm_MouseDown(object sender, MouseEventArgs e)
        {
            ReleaseCapture();
            SendMessage(this.Handle, 0x112, 0xf012, 0);
        }

        private void MenuProcesos_Load(object sender, EventArgs e)
        {

        }

        private void subMenu1ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            //Modulos.AlambreXMallaTejida mantenimiento = new Modulos.AlambreXMallaTejida();
            //mantenimiento.Show();

            //if (panelPantallas.Controls.Count == 1)
            //{
            //    panelPantallas.Controls.Clear();
            //    AbrirFormularios(new Procesos.AlambreXMallaTejida());
            //}
            //else
            //{
            //    panelPantallas.Controls.Clear();
            //    AbrirFormularios(new Procesos.AlambreXMallaTejida());
            //}
        }

        private void subMenuToolStripMenuItem_Click(object sender, EventArgs e)
        {

        }

        private void valorAdicionalPesoDeAceroToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new Procesos.Mantenimientos.frmValorAdicional());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new Procesos.Mantenimientos.frmValorAdicional());
            }
            //Procesos.Mantenimientos.frmValorAdicional mantenimiento = new Procesos.Mantenimientos.frmValorAdicional();
            //mantenimiento.ShowDialog();
        }

        private void valorDensidadAceroToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new Procesos.Mantenimientos.frmValorDensidadAcero());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new Procesos.Mantenimientos.frmValorDensidadAcero());
            }
            //Procesos.Mantenimientos.frmValorDensidadAcero mantenimiento = new Procesos.Mantenimientos.frmValorDensidadAcero();
            //mantenimiento.Show();
        }

        private void valorPlieguesToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new Procesos.Mantenimientos.frmValorPliegue());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new Procesos.Mantenimientos.frmValorPliegue());
            }
            //Procesos.Mantenimientos.frmValorPliegue mantenimiento = new Procesos.Mantenimientos.frmValorPliegue();
            //mantenimiento.Show();
        }

        private void valorPorcentajePorMermaToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new Procesos.Mantenimientos.frmValorCantidadProMerma());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new Procesos.Mantenimientos.frmValorCantidadProMerma());
            }

            //Procesos.Mantenimientos.frmValorCantidadProMerma mantenimiento = new Procesos.Mantenimientos.frmValorCantidadProMerma();
            //mantenimiento.Show();
        }

        private void litstaDeValoresDiametroAlambreToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new Procesos.Mantenimientos.frmValorDiametroAlambre());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new Procesos.Mantenimientos.frmValorDiametroAlambre());
            }
            //Procesos.Mantenimientos.frmValorDiametroAlambre mantenimiento = new Procesos.Mantenimientos.frmValorDiametroAlambre();
            //mantenimiento.Show();
        }

        private void valoeCostoAdministraticoToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new Procesos.Mantenimientos.frmValorCostoAdministrativoSuma());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new Procesos.Mantenimientos.frmValorCostoAdministrativoSuma());
            }
            //Procesos.Mantenimientos.frmValorCostoAdministrativoSuma mantenimiento = new Procesos.Mantenimientos.frmValorCostoAdministrativoSuma();
            //mantenimiento.Show();
        }

        private void valorCostoDelDiscoToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new Procesos.Mantenimientos.frmValorCostoDiscoAcero());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new Procesos.Mantenimientos.frmValorCostoDiscoAcero());
            }
            //Procesos.Mantenimientos.frmValorCostoDiscoAcero mantenimiento = new Procesos.Mantenimientos.frmValorCostoDiscoAcero();
            //mantenimiento.Show();
        }

        private void valorCostoHoraHombreToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new Procesos.Mantenimientos.frmValorCostoHoraHombre());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new Procesos.Mantenimientos.frmValorCostoHoraHombre());
            }
            //Procesos.Mantenimientos.frmValorCostoHoraHombre mantenimiento = new Procesos.Mantenimientos.frmValorCostoHoraHombre();
            //mantenimiento.Show();
        }

        private void valorToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new Procesos.Mantenimientos.frmValorCostoDiscoAceroSuma());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new Procesos.Mantenimientos.frmValorCostoDiscoAceroSuma());
            }
            //Procesos.Mantenimientos.frmValorCostoDiscoAceroSuma mantenimiento = new Procesos.Mantenimientos.frmValorCostoDiscoAceroSuma();
            //mantenimiento.Show();
        }

        private void valorRatioToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new Procesos.Mantenimientos.frmValorRatioDisco());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new Procesos.Mantenimientos.frmValorRatioDisco());
            }
            //Procesos.Mantenimientos.frmValorRatioDisco mantenimiento = new Procesos.Mantenimientos.frmValorRatioDisco();
            //mantenimiento.Show();
        }

        private void valorRangoPreciosToolStripMenuItem1_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new Procesos.Mantenimientos.frmValoreRangoFlPrecios());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new Procesos.Mantenimientos.frmValoreRangoFlPrecios());
            }
            //Procesos.Mantenimientos.frmValoreRangoFlPrecios mantenimiento = new Procesos.Mantenimientos.frmValoreRangoFlPrecios();
            //mantenimiento.Show();
        }

        private void valorCantidadDePersonalToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.Mantenimientos.frmValorCantidadPersonal());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.Mantenimientos.frmValorCantidadPersonal());
            }
        }

        private void cMallasAutoLimpiantesToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios(new MallasAutoLimpiantesAreaLibre());
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios(new MallasAutoLimpiantesAreaLibre());
            }

            this.BackColor = System.Drawing.Color.White;
        }

        private void áreaCuerdasToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.Mantenimientos.frmValorAreaCuerdas());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.Mantenimientos.frmValorAreaCuerdas());
            }
            //Procesos.Mantenimientos.frmValorAdicional mantenimiento = new Procesos.Mantenimientos.frmValorAdicional();
            //mantenimiento.ShowDialog();
        }

        //MANTENIMIENTOS DE MLLAS TERMOFUNDIDAS HFLEX----------------------------------------------
        private void cantidadChapasToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.Mantenimientos_Hlex_Pliegues.frmValorCantidadChapas());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.Mantenimientos_Hlex_Pliegues.frmValorCantidadChapas());
            }
        }

        private void cantidadDiscosToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.Mantenimientos_Hlex_Pliegues.frmValorCantidadDiscos());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.Mantenimientos_Hlex_Pliegues.frmValorCantidadDiscos());
            }
        }

        private void costoDeCintillosBlancosToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.Mantenimientos_Hlex_Pliegues.frmValorCostoCintillosBlanco());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.Mantenimientos_Hlex_Pliegues.frmValorCostoCintillosBlanco());
            }
        }

        private void costoDeDiscosToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.Mantenimientos_Hlex_Pliegues.frmValorCostoDisco());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.Mantenimientos_Hlex_Pliegues.frmValorCostoDisco());
            }
        }

        private void costoDePoliuretanoToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.Mantenimientos_Hlex_Pliegues.frmValorCostoPoliuretano86());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.Mantenimientos_Hlex_Pliegues.frmValorCostoPoliuretano86());
            }
        }

        private void costoDeTuboDiametro38x7ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.Mantenimientos_Hlex_Pliegues.frmValorCostoTuboDiametro38x7());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.Mantenimientos_Hlex_Pliegues.frmValorCostoTuboDiametro38x7());
            }
        }

        private void costoDeVarilla26ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.Mantenimientos_Hlex_Pliegues.frmValorCostoVarilla26etc());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.Mantenimientos_Hlex_Pliegues.frmValorCostoVarilla26etc());
            }
        }

        private void valoresDiametroDeAlambreToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.Mantenimientos_Hlex_Pliegues.frmValoresDiametroAlambre());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.Mantenimientos_Hlex_Pliegues.frmValoresDiametroAlambre());
            }
        }

        private void fLValorDeQuiebreToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosHlexPliegues.fmrValorFlNumeroQuiebre());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosHlexPliegues.fmrValorFlNumeroQuiebre());
            }
        }

        private void nCuerdasFundiciónYLimpiezaToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosHlexPliegues.frmValoresCuerdasFundicionLimpieza());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosHlexPliegues.frmValoresCuerdasFundicionLimpieza());
            }
        }

        private void pesoAlambreToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosHlexPliegues.frmValorPesoAlambre());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosHlexPliegues.frmValorPesoAlambre());
            }
        }

        private void pesoPoliuretanoToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosHlexPliegues.frmValorPesoPoliuretano());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosHlexPliegues.frmValorPesoPoliuretano());
            }
        }

        private void costoSFLEXToolStripMenuItem_Click(object sender, EventArgs e)
        {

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

        private void costoDeRecursosToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.Mantenimientos.frmValoresCostoRecursos());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.Mantenimientos.frmValoresCostoRecursos());
            }
        }

        private void recursosDelDiámetroToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosHlexPliegues.frmValoresRecursosDiametro());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosHlexPliegues.frmValoresRecursosDiametro());
            }
        }

        private void aberturasToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosSHflex.frmValorAberturas());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosSHflex.frmValorAberturas());
            }
        }

        private void cantidadDeDiscosToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosSHflex.frmValorCharDiscos());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosSHflex.frmValorCharDiscos());
            }
        }

        private void costoDeCintillosToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosSHflex.frmValorCostoCintillos());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosSHflex.frmValorCostoCintillos());
            }
        }

        private void costoDeDiscosToolStripMenuItem1_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosSHflex.frmValorCostoDisco());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosSHflex.frmValorCostoDisco());
            }
        }

        private void costosIndirectosToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosSHflex.frmValorCostoIndirecto());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosSHflex.frmValorCostoIndirecto());
            }
        }

        private void costoDePoliuretanoToolStripMenuItem1_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosSHflex.frmValorCostoPoliuretano());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosSHflex.frmValorCostoPoliuretano());
            }
        }

        private void costoDePoliuretanoTrasToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosSHflex.frmValorCostoPoliuretanoTraslape());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosSHflex.frmValorCostoPoliuretanoTraslape());
            }
        }

        private void diámetrosDeAlambreToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosSHflex.frmValoresDiametroAlambre());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosSHflex.frmValoresDiametroAlambre());
            }
        }

        private void valoresDePlieguesToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosSHflex.frmValorPliegue());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosSHflex.frmValorPliegue());
            }
        }

        private void costoDePoliuretanoTraslapeToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosHlexPliegues.frmValorCostoPoliuretanoTraslape());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosHlexPliegues.frmValorCostoPoliuretanoTraslape());
            }
        }

        private void aberturasSinPlieguesToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosSHflex.frmValorAberturasS());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosSHflex.frmValorAberturasS());
            }
        }

        private void conTraslapeToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios(new MallasVflexTraslape());
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios(new MallasVflexTraslape());
            }

            this.BackColor = System.Drawing.Color.White;
        }

        private void sinTraslapeToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios(new MallasVflexSinTraslape());
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios(new MallasVflexSinTraslape());
            }

            this.BackColor = System.Drawing.Color.White;
        }

        private void descripcionesEspecíficasToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.Mantenimientos.frmDescripcionEspecifica());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.Mantenimientos.frmDescripcionEspecifica());
            }
        }

        private void descripciónEspecíficaToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosHlexPliegues.frmDescripcionEspecifica());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosHlexPliegues.frmDescripcionEspecifica());
            }
        }

        //---------------V - FLEX-----------------------------------------------------------------
        private void aberturasToolStripMenuItem1_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosVflex.frmAberturas());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosVflex.frmAberturas());
            }
        }

        private void costoDeDiscosToolStripMenuItem2_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosVflex.frmCostoDiscos());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosVflex.frmCostoDiscos());
            }
        }

        private void costosIndirectosDeFabricaciónToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosVflex.frmCostosIndirectos());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosVflex.frmCostosIndirectos());
            }
        }

        private void costosIndirectosDeFabricaciónSinTraslapeToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosVflex.frmCostosIndirectosSinTraslapes());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosVflex.frmCostosIndirectosSinTraslapes());
            }
        }

        private void costoDeTraslapeToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosVflex.frmCostoTraslape());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosVflex.frmCostoTraslape());
            }
        }

        private void cuerdasXTiempoHHToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosVflex.frmCuerdasXTiempoHH());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosVflex.frmCuerdasXTiempoHH());
            }
        }

        private void descripcionEsecíficaToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosVflex.frmDescripcionEspecifica());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosVflex.frmDescripcionEspecifica());
            }
        }

        private void diametrosDeAlambreToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosVflex.frmDiametroAlambre());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosVflex.frmDiametroAlambre());
            }
        }

        private void númeroDeDiscosToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosVflex.frmDiscos());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosVflex.frmDiscos());
            }
        }

        private void númeroDeChapasToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosVflex.frmValorChapas());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosVflex.frmValorChapas());
            }
        }

        private void descripcionEspecíficaToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosSHflex.fmrDescripcionEspecifica());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosSHflex.fmrDescripcionEspecifica());
            }
        }

        private void cálculosCostosHHToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosHlexPliegues.frmTablaCalculosDiametros());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosHlexPliegues.frmTablaCalculosDiametros());
            }
        }

        private void cáclculosCostosHHSinPlieguesToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosHlexPliegues.frmTablaCalculosDiametroSinPliegue());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosHlexPliegues.frmTablaCalculosDiametroSinPliegue());
            }
        }

        private void diámetrosDeVarillaEnRelaciónConElDiámetroAlambreToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosVflex.frmDiametroVarilla());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosVflex.frmDiametroVarilla());
            }
        }

        private void recursosDeLosDiámetrosVarillaToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosVflex.frmRecurosDiametroVarillas());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosVflex.frmRecurosDiametroVarillas());
            }
        }

        private void fundidoConPernosToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios(new ModuloCeramicoFundido());
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios(new ModuloCeramicoFundido());
            }

            this.BackColor = System.Drawing.Color.White;
        }

        //MANTENIMIENTO DE MODULO CERAMICO FUNDIDO PERNOS ------------------------------------------------
        private void MantenimientoCeramico_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abir otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosMdouloCeramicoFundido.frmValoresCeramicos());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosMdouloCeramicoFundido.frmValoresCeramicos());
            }
        }

        private void MantenimeintoDensidadACero_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abir otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosMdouloCeramicoFundido.frmDensidadAcero());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosMdouloCeramicoFundido.frmDensidadAcero());
            }
        }

        private void aSDToolStripMenuItem1_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abir otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosMdouloCeramicoFundido.frmDensidadPoliuretano());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosMdouloCeramicoFundido.frmDensidadPoliuretano());
            }
        }

        private void pernosToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abir otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosMdouloCeramicoFundido.frmPernos());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosMdouloCeramicoFundido.frmPernos());
            }
        }

        private void diseñoDelMóduloToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abir otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosMdouloCeramicoFundido.frmDiseñoModulo());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosMdouloCeramicoFundido.frmDiseñoModulo());
            }
        }

        private void espesorCerámicosToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abir otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosMdouloCeramicoFundido.frmEspesorCeramico());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosMdouloCeramicoFundido.frmEspesorCeramico());
            }
        }

        private void espesorPlanchaA36ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abir otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosMdouloCeramicoFundido.frmEspesorPlanchaA36());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosMdouloCeramicoFundido.frmEspesorPlanchaA36());
            }
        }

        private void aSDToolStripMenuItem2_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abir otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosMdouloCeramicoFundido.frmValorNumeroCeramicos());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosMdouloCeramicoFundido.frmValorNumeroCeramicos());
            }
        }

        private void espesorPlatinaToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abir otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosMdouloCeramicoFundido.frmEspesorPlatina());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosMdouloCeramicoFundido.frmEspesorPlatina());
            }
        }

        private void aSDToolStripMenuItem3_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abir otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosMdouloCeramicoFundido.frmRangoConversion());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosMdouloCeramicoFundido.frmRangoConversion());
            }
        }

        private void rangoDePlatinaToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abir otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosMdouloCeramicoFundido.frmRangoPlatina());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosMdouloCeramicoFundido.frmRangoPlatina());
            }
        }

        private void rendimientoDePinturaToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abir otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosMdouloCeramicoFundido.frmRendimientoPintura());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosMdouloCeramicoFundido.frmRendimientoPintura());
            }
        }

        private void tuercaToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abir otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosMdouloCeramicoFundido.frmTuerca());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosMdouloCeramicoFundido.frmTuerca());
            }
        }

        private void manoDeObraIndirectaToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abir otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosMdouloCeramicoFundido.frmManoObraDirecta());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosMdouloCeramicoFundido.frmManoObraDirecta());
            }
        }

        private void valoresEstructuraMetálicasToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abir otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosMdouloCeramicoFundido.frmCalculoEstructuraMetalicas());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosMdouloCeramicoFundido.frmCalculoEstructuraMetalicas());
            }
        }

        private void valoresCostosMateriasPrimasDirectoToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abir otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosMdouloCeramicoFundido.frmCalculoCostoMateriasPrimasDirecto());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosMdouloCeramicoFundido.frmCalculoCostoMateriasPrimasDirecto());
            }
        }

        private void porcentajeIndirectoDeFabricaciónToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abir otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosHlexPliegues.frmValorCostoIndirectoFabricacion());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosHlexPliegues.frmValorCostoIndirectoFabricacion());
            }
        }

        private void recursosDelDiámetroToolStripMenuItem1_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abir otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new frmValoresRecursosDiametro());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new frmValoresRecursosDiametro());
            }
            //Procesos.Mantenimientos.frmValorDiametroAlambre mantenimiento = new Procesos.Mantenimientos.frmValorDiametroAlambre();
            //mantenimiento.Show();
        }

        private void cMallasDeAceroConVarillasToolStripMenuItem_Click(object sender, EventArgs e)
        {

        }

        private void diámetroDeVarillaToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abir otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosMallasAceroConVarillas.frmDiaVarilla());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosMallasAceroConVarillas.frmDiaVarilla());
            }
        }

        private void costosIndirectosToolStripMenuItem1_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abir otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosMallasAceroConVarillas.frmCostosIndirectos());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosMallasAceroConVarillas.frmCostosIndirectos());
            }
        }

        private void costoDePlanchaToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abir otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosMallasAceroConVarillas.frmCostoPlancha());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosMallasAceroConVarillas.frmCostoPlancha());
            }
        }

        private void costoDeSoldaduraToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abir otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosMallasAceroConVarillas.frmCostoSoldadura());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosMallasAceroConVarillas.frmCostoSoldadura());
            }
        }

        private void dToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abir otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosMallasAceroConVarillas.frmDensidadAcero());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosMallasAceroConVarillas.frmDensidadAcero());
            }
        }

        private void espesorDePlanchaToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abir otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosMallasAceroConVarillas.frmEspesorPlancha());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosMallasAceroConVarillas.frmEspesorPlancha());
            }
        }

        private void largoDeColaToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abir otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosMallasAceroConVarillas.frmLargoCola());
                    this.BackColor = System.Drawing.SystemColors.ButtonFace;
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios2(new CálculosPrecios.Modulos.Procesos.MantenimientosMallasAceroConVarillas.frmLargoCola());
            }
        }

        private void cMallasDeAceroToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios(new Procesos.MallasAcero());
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios(new Procesos.MallasAcero());
            }

            this.BackColor = System.Drawing.Color.White;
        }

        private void cMAllasDeAceroConVarillasToolStripMenuItem1_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios(new CálculosPrecios.Modulos.Procesos.MallasAceroConVarilla());
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios(new CálculosPrecios.Modulos.Procesos.MallasAceroConVarilla());
            }

            this.BackColor = System.Drawing.Color.White;
        }

        private void conGanchoToolStripMenuItem1_Click_1(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios(new dataListadoPliegues());
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios(new dataListadoPliegues());
            }

            this.BackColor = System.Drawing.Color.White;
        }

        private void sinGanchoToolStripMenuItem1_Click_1(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios(new MallasHflexSinPliegues());
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios(new MallasHflexSinPliegues());
            }

            this.BackColor = System.Drawing.Color.White;
        }

        private void conGanchoToolStripMenuItem2_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios(new MallasSflexPliegue_Costos());
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios(new MallasSflexPliegue_Costos());
            }

            this.BackColor = System.Drawing.Color.White;
        }

        private void sinGanchoToolStripMenuItem2_Click(object sender, EventArgs e)
        {
            if (panelPantallas.Controls.Count >= 1)
            {
                DialogResult boton = MessageBox.Show("Debe cerrar la ventana antes de abiri otra, ¿Desea continuar?", "Abrir Mantenimiento", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    panelPantallas.Controls.Clear();
                    panelFondo.Visible = false;
                    AbrirFormularios(new MallaSflexSinPliegue_Costo());
                }
            }
            else
            {
                panelPantallas.Controls.Clear();
                panelFondo.Visible = false;
                AbrirFormularios(new MallaSflexSinPliegue_Costo());
            }

            this.BackColor = System.Drawing.Color.White;
        }
    }
}






