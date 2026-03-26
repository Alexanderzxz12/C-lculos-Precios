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

namespace CálculosPrecios.Modulos.Procesos.MantenimientosMallasAceroConVarillas
{
    public partial class frmCostosIndirectos : Form
    {
        public frmCostosIndirectos()
        {
            InitializeComponent();
        }

        //Drag Form
        [DllImport("user32.DLL", EntryPoint = "ReleaseCapture")]
        private extern static void ReleaseCapture();

        [DllImport("user32.DLL", EntryPoint = "SendMessage")]
        private extern static void SendMessage(System.IntPtr hWnd, int wMsg, int wParam, int LParam);

        private void panel23_MouseMove(object sender, MouseEventArgs e)
        {
            ReleaseCapture();
            SendMessage(this.Handle, 0x112, 0xf012, 0);
        }

        private void frmCostosIndirectos_Load(object sender, EventArgs e)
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
            da = new SqlDataAdapter("SELECT IdCostoIndirecto AS [CÓDIGO], Valor AS [VALOR], FechaRegistrada AS [FECHA DE INGRESO] FROM MallasAceroConVarilla_CostoIndirectos WHERE Estado = 1", con);
            da.Fill(dt);
            datalistado.DataSource = dt;
            con.Close();

            datalistado.Columns[0].Width = 100;
            datalistado.Columns[1].Width = 100;
            datalistado.Columns[2].Width = 120;
        }

        private void datalistado_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            txtCodigo.Text = datalistado.SelectedCells[0].Value.ToString();
            txtValor.Text = datalistado.SelectedCells[1].Value.ToString();
        }

        private void btnRegresar_Click(object sender, EventArgs e)
        {
            if (btnRegresar.Text == "HABILITAR")
            {
                txtValor.ReadOnly = false;
                txtValor.Enabled = true;

                if (txtCodigo.Text == "")
                {
                    btnGuardar.Visible = true;
                }

                btnRegresar.Text = "DESHABILITAR";
            }
            else
            {
                txtValor.ReadOnly = true;
                txtValor.Enabled = false;

                btnGuardar.Visible = false;
                txtValor.Text = "";
                txtCodigo.Text = "";

                btnRegresar.Text = "HABILITAR";
            }
        }

        private void btnGuardar_Click(object sender, EventArgs e)
        {
            try
            {
                DialogResult boton = MessageBox.Show("¿Realmente desea agregar este dato?", "Agregar Dato", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    if (txtValor.Text != "")
                    {
                        SqlConnection con = new SqlConnection();
                        con.ConnectionString = Conexion.conexion;
                        con.Open();
                        SqlCommand cmd = new SqlCommand();
                        cmd = new SqlCommand("InsertarValorCostoIndirectos_MallasAceroConVarilla", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@valor", txtValor.Text);
                        cmd.Parameters.AddWithValue("@maquina", Environment.MachineName);
                        cmd.Parameters.AddWithValue("@accion", "Nuevo costo indirecto");
                        cmd.ExecuteNonQuery();
                        con.Close();

                        MessageBox.Show("Dato ingresado con exito", "Agregar Dato", MessageBoxButtons.OK);
                        CargarDatos();

                        txtValor.ReadOnly = true;
                        txtValor.Enabled = false;
                        btnRegresar.Text = "HABILITAR";
                        btnGuardar.Visible = false;
                        txtValor.Text = "";
                        txtCodigo.Text = "";
                    }
                    else
                    {
                        MessageBox.Show("Por favor ingrese un dato válido para poder registrar", "Agregar Dato", MessageBoxButtons.OK);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        private void txtValor_KeyPress(object sender, KeyPressEventArgs e)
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
    }
}
