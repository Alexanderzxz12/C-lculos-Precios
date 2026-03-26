using CalculosPrecios;
using CalculosPrecios.Conexión;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace CálculosPrecios.Modulos.Procesos.MantenimientosMdouloCeramicoFundido
{
    public partial class frmCalculoEstructuraMetalicas : Form
    {
        public frmCalculoEstructuraMetalicas()
        {
            InitializeComponent();
        }

        //Drag Form
        [DllImport("user32.DLL", EntryPoint = "ReleaseCapture")]
        private extern static void ReleaseCapture();

        [DllImport("user32.DLL", EntryPoint = "SendMessage")]
        private extern static void SendMessage(System.IntPtr hWnd, int wMsg, int wParam, int LParam);

        private void btnCerrar_Click(object sender, EventArgs e)
        {
            this.Close();
        }

        private void panel23_MouseDown(object sender, MouseEventArgs e)
        {
            ReleaseCapture();
            SendMessage(this.Handle, 0x112, 0xf012, 0);
        }

        private void frmCalculoEstructuraMetalicas_Load(object sender, EventArgs e)
        {
            CargarDatos();
        }

        public void CargarDatos()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdTablaCalculoEstructuraMetalica AS [CÓDIGO], TiempoCortePlanchaEntera AS [T. CORTE PLATINA ENTERA], CapacidadMaxima AS [CAPACIDAD MÁXIMA], TiempoCOrteMetro AS [T. DE CORTE X METRO], TiempoMaquinadoPaquete AS [T. DE MAQUIINADO PAQUETE], CantidadPaquete AS [CANTIDAD PAQUETE], TiempoArmado AS [TIEMPO ARMADO], AreaReferenciaArmadi AS [ÁREA REFE. DE ARMADO], TiempoSoldadura AS [T. DE SOLDADURA], AreaReferenciaSoldadura [ÁREA REFE. SOLDADIRA], TiempoEsmerilladoM2 AS [T. ESMARILLADO M2], TiempoMarcadoM2 AS [T. MARCADO M2], TiempoEnderezadoM2 AS [T. ENDEREZADO M2] FROM ModuloCeramicoFundidoPernos_TablaCalculosEstrudturaMetalica WHERE Estado = 1", con);
            da.Fill(dt);
            datalistado.DataSource = dt;
            con.Close();

            datalistado.Columns[0].Width = 90;
            datalistado.Columns[1].Width = 90;
            datalistado.Columns[2].Width = 90;
            datalistado.Columns[3].Width = 90;
            datalistado.Columns[4].Width = 90;
            datalistado.Columns[5].Width = 90;
            datalistado.Columns[6].Width = 90;
            datalistado.Columns[7].Width = 90;
            datalistado.Columns[8].Width = 90;
            datalistado.Columns[9].Width = 90;
            datalistado.Columns[10].Width = 90;
            datalistado.Columns[11].Width = 90;
            datalistado.Columns[12].Width = 90;
        }

        private void datalistado_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            txtCodigo.Text = datalistado.SelectedCells[0].Value.ToString();
            txtTiempoCortePlanchaEntera.Text = datalistado.SelectedCells[1].Value.ToString();
            txtCapacidadMaxima.Text = datalistado.SelectedCells[2].Value.ToString();
            txtTiempoCorteXMetro.Text = datalistado.SelectedCells[3].Value.ToString();
            txtTiempoMaquinadoPquete.Text = datalistado.SelectedCells[4].Value.ToString();
            txtCantidadPaquete.Text = datalistado.SelectedCells[5].Value.ToString();
            txtTiempoArmado.Text = datalistado.SelectedCells[6].Value.ToString();
            txtAreaReferencialArmada.Text = datalistado.SelectedCells[7].Value.ToString();
            txtTiempoSoldadura.Text = datalistado.SelectedCells[8].Value.ToString();
            txtAreaReferencialSoldadira.Text = datalistado.SelectedCells[9].Value.ToString();
            txtTiempoEsmerallado.Text = datalistado.SelectedCells[10].Value.ToString();
            txtTiempoMarcado.Text = datalistado.SelectedCells[11].Value.ToString();
            txtTiempoEnderezado.Text = datalistado.SelectedCells[12].Value.ToString();

            txtTiempoCortePlanchaEntera.ReadOnly = true;
            txtTiempoCortePlanchaEntera.Enabled = false;
            txtCapacidadMaxima.ReadOnly = true;
            txtCapacidadMaxima.Enabled = false;
            txtTiempoCorteXMetro.ReadOnly = true;
            txtTiempoCorteXMetro.Enabled = false;
            txtTiempoMaquinadoPquete.ReadOnly = true;
            txtTiempoMaquinadoPquete.Enabled = false;
            txtCantidadPaquete.ReadOnly = true;
            txtCantidadPaquete.Enabled = false;
            txtTiempoArmado.ReadOnly = true;
            txtTiempoArmado.Enabled = false;
            txtAreaReferencialArmada.ReadOnly = true;
            txtAreaReferencialArmada.Enabled = false;
            txtTiempoSoldadura.ReadOnly = true;
            txtTiempoSoldadura.Enabled = false;
            txtAreaReferencialSoldadira.ReadOnly = true;
            txtAreaReferencialSoldadira.Enabled = false;
            txtTiempoEsmerallado.ReadOnly = true;
            txtTiempoEsmerallado.Enabled = false;
            txtTiempoMarcado.ReadOnly = true;
            txtTiempoMarcado.Enabled = false;
            txtTiempoEnderezado.ReadOnly = true;
            txtTiempoEnderezado.Enabled = false;

            btnRegresar.Text = "HABILITAR";
            txtTiempoCortePlanchaEntera.Text = "";
            txtCapacidadMaxima.Text = "";
            txtTiempoCorteXMetro.Text = "";
            txtTiempoMaquinadoPquete.Text = "";
            txtCantidadPaquete.Text = "";
            txtTiempoArmado.Text = "";
            txtAreaReferencialArmada.Text = "";
            txtTiempoSoldadura.Text = "";
            txtAreaReferencialSoldadira.Text = "";
            txtTiempoEsmerallado.Text = "";
            txtTiempoMarcado.Text = "";
            txtTiempoEnderezado.Text = "";
            txtCodigo.Text = "";

            btnModificar.Visible = false;
        }

        private void btnRegresar_Click(object sender, EventArgs e)
        {
            if (btnRegresar.Text == "HABILITAR")
            {
                txtTiempoCortePlanchaEntera.ReadOnly = false;
                txtTiempoCortePlanchaEntera.Enabled = true;
                txtCapacidadMaxima.ReadOnly = false;
                txtCapacidadMaxima.Enabled = true;
                txtTiempoCorteXMetro.ReadOnly = false;
                txtTiempoCorteXMetro.Enabled = true;
                txtTiempoMaquinadoPquete.ReadOnly = false;
                txtTiempoMaquinadoPquete.Enabled = true;
                txtCantidadPaquete.ReadOnly = false;
                txtCantidadPaquete.Enabled = true;
                txtTiempoArmado.ReadOnly = false;
                txtTiempoArmado.Enabled = true;
                txtAreaReferencialArmada.ReadOnly = false;
                txtAreaReferencialArmada.Enabled = true;
                txtTiempoSoldadura.ReadOnly = false;
                txtTiempoSoldadura.Enabled = true;
                txtAreaReferencialSoldadira.ReadOnly = false;
                txtAreaReferencialSoldadira.Enabled = true;
                txtTiempoEsmerallado.ReadOnly = false;
                txtTiempoEsmerallado.Enabled = true;
                txtTiempoMarcado.ReadOnly = false;
                txtTiempoMarcado.Enabled = true;
                txtTiempoEnderezado.ReadOnly = false;
                txtTiempoEnderezado.Enabled = true;

                if (txtCodigo.Text == "")
                {

                }
                else
                {
                    btnModificar.Visible = true;
                }

                btnRegresar.Text = "DESHABILITAR";
            }
            else
            {
                txtTiempoCortePlanchaEntera.ReadOnly = true;
                txtTiempoCortePlanchaEntera.Enabled = false;
                txtCapacidadMaxima.ReadOnly = true;
                txtCapacidadMaxima.Enabled = false;
                txtTiempoCorteXMetro.ReadOnly = true;
                txtTiempoCorteXMetro.Enabled = false;
                txtTiempoMaquinadoPquete.ReadOnly = true;
                txtTiempoMaquinadoPquete.Enabled = false;
                txtCantidadPaquete.ReadOnly = true;
                txtCantidadPaquete.Enabled = false;
                txtTiempoArmado.ReadOnly = true;
                txtTiempoArmado.Enabled = false;
                txtAreaReferencialArmada.ReadOnly = true;
                txtAreaReferencialArmada.Enabled = false;
                txtTiempoSoldadura.ReadOnly = true;
                txtTiempoSoldadura.Enabled = false;
                txtAreaReferencialSoldadira.ReadOnly = true;
                txtAreaReferencialSoldadira.Enabled = false;
                txtTiempoEsmerallado.ReadOnly = true;
                txtTiempoEsmerallado.Enabled = false;
                txtTiempoMarcado.ReadOnly = true;
                txtTiempoMarcado.Enabled = false;
                txtTiempoEnderezado.ReadOnly = true;
                txtTiempoEnderezado.Enabled = false;

                btnRegresar.Text = "HABILITAR";
                txtTiempoCortePlanchaEntera.Text = "";
                txtCapacidadMaxima.Text = "";
                txtTiempoCorteXMetro.Text = "";
                txtTiempoMaquinadoPquete.Text = "";
                txtCantidadPaquete.Text = "";
                txtTiempoArmado.Text = "";
                txtAreaReferencialArmada.Text = "";
                txtTiempoSoldadura.Text = "";
                txtAreaReferencialSoldadira.Text = "";
                txtTiempoEsmerallado.Text = "";
                txtTiempoMarcado.Text = "";
                txtTiempoEnderezado.Text = "";
                txtCodigo.Text = "";

                btnModificar.Visible = false;
            }
        }

        private void btnModificar_Click(object sender, EventArgs e)
        {
            try
            {
                DialogResult boton = MessageBox.Show("¿Realmente desea editar este dato?", "Editar Dato", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    if (txtCodigo.Text != "" && txtTiempoCortePlanchaEntera.Text != "" && txtCapacidadMaxima.Text != "" && txtTiempoCorteXMetro.Text != "" 
                        && txtTiempoMaquinadoPquete.Text != "" && txtCantidadPaquete.Text != "" && txtTiempoArmado.Text != "" && txtAreaReferencialArmada.Text != "" 
                        && txtTiempoSoldadura.Text != "" && txtAreaReferencialSoldadira.Text != "" && txtTiempoEsmerallado.Text != "" && txtTiempoMarcado.Text != ""
                        && txtTiempoEnderezado.Text != "")
                    {
                        SqlConnection con = new SqlConnection();
                        con.ConnectionString = Conexion.conexion;
                        con.Open();
                        SqlCommand cmd = new SqlCommand();
                        cmd = new SqlCommand("EditarCalculoEstructuraMetalica_ModuloCeramicoFundidoPernos", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@idcalculosEstructuraMetalicas", txtCodigo.Text);
                        cmd.Parameters.AddWithValue("@tiempoCortePlanchaEntera", txtTiempoCortePlanchaEntera.Text);
                        cmd.Parameters.AddWithValue("@capacidadMaxima", txtCapacidadMaxima.Text);
                        cmd.Parameters.AddWithValue("@tiempoCorteXMetro", txtTiempoCorteXMetro.Text);
                        cmd.Parameters.AddWithValue("@tiempoMaquinadoPaquete", txtTiempoMaquinadoPquete.Text);
                        cmd.Parameters.AddWithValue("@cantidadPaquete", txtCantidadPaquete.Text);
                        cmd.Parameters.AddWithValue("@tiempoArmado", txtTiempoArmado.Text);
                        cmd.Parameters.AddWithValue("@areaReferencialArmada", txtAreaReferencialArmada.Text);
                        cmd.Parameters.AddWithValue("@tiempoSoldadura", txtTiempoSoldadura.Text);
                        cmd.Parameters.AddWithValue("@areaReferecialSoldadura", txtAreaReferencialSoldadira.Text);
                        cmd.Parameters.AddWithValue("@tiempoEsmarillado", txtTiempoEsmerallado.Text);
                        cmd.Parameters.AddWithValue("@tiempoMarcado", txtTiempoMarcado.Text);
                        cmd.Parameters.AddWithValue("@tiempoEnderezado", txtTiempoEnderezado.Text);
                        cmd.ExecuteNonQuery();
                        con.Close();

                        MessageBox.Show("Dato editado con exito", "Editar Valor", MessageBoxButtons.OK);
                        CargarDatos();

                        con.Open();
                        cmd = new SqlCommand("InsertarDatosTablaAuditora", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@idusuario", Program.IdUsuario);
                        cmd.Parameters.AddWithValue("@mantenimiento", "frmCalculoEstructuraMetalicas - Modulo Cerámico Fundido Pernos");
                        cmd.Parameters.AddWithValue("@accion", "Edición de un registro número --> " + txtCodigo.Text);
                        cmd.Parameters.AddWithValue("@maquina", Environment.MachineName);
                        cmd.Parameters.AddWithValue("@nameusuario", Environment.UserName);
                        cmd.Parameters.AddWithValue("@fecha", DateTime.Now);
                        cmd.ExecuteNonQuery();
                        con.Close();

                        txtTiempoCortePlanchaEntera.ReadOnly = true;
                        txtTiempoCortePlanchaEntera.Enabled = false;
                        txtCapacidadMaxima.ReadOnly = true;
                        txtCapacidadMaxima.Enabled = false;
                        txtTiempoCorteXMetro.ReadOnly = true;
                        txtTiempoCorteXMetro.Enabled = false;
                        txtTiempoMaquinadoPquete.ReadOnly = true;
                        txtTiempoMaquinadoPquete.Enabled = false;
                        txtCantidadPaquete.ReadOnly = true;
                        txtCantidadPaquete.Enabled = false;
                        txtTiempoArmado.ReadOnly = true;
                        txtTiempoArmado.Enabled = false;
                        txtAreaReferencialArmada.ReadOnly = true;
                        txtAreaReferencialArmada.Enabled = false;
                        txtTiempoSoldadura.ReadOnly = true;
                        txtTiempoSoldadura.Enabled = false;
                        txtAreaReferencialSoldadira.ReadOnly = true;
                        txtAreaReferencialSoldadira.Enabled = false;
                        txtTiempoEsmerallado.ReadOnly = true;
                        txtTiempoEsmerallado.Enabled = false;
                        txtTiempoMarcado.ReadOnly = true;
                        txtTiempoMarcado.Enabled = false;
                        txtTiempoEnderezado.ReadOnly = true;
                        txtTiempoEnderezado.Enabled = false;

                        btnRegresar.Text = "HABILITAR";
                        txtTiempoCortePlanchaEntera.Text = "";
                        txtCapacidadMaxima.Text = "";
                        txtTiempoCorteXMetro.Text = "";
                        txtTiempoMaquinadoPquete.Text = "";
                        txtCantidadPaquete.Text = "";
                        txtTiempoArmado.Text = "";
                        txtAreaReferencialArmada.Text = "";
                        txtTiempoSoldadura.Text = "";
                        txtAreaReferencialSoldadira.Text = "";
                        txtTiempoEsmerallado.Text = "";
                        txtTiempoMarcado.Text = "";
                        txtTiempoEnderezado.Text = "";
                        txtCodigo.Text = "";

                        btnModificar.Visible = false;
                    }
                    else
                    {
                        MessageBox.Show("Por favor, ingrese un dato válido para poder editar", "Editar Valor", MessageBoxButtons.OK);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }
    }
}
