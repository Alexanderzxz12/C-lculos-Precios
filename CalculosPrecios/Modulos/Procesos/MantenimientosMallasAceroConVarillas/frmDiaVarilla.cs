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
    public partial class frmDiaVarilla : Form
    {
        public frmDiaVarilla()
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

        private void frmDiaVarilla_Load(object sender, EventArgs e)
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
            da = new SqlDataAdapter("SELECT IdDiametroVarilla AS [CÓDIGO], Valor AS [VALOR], DescripcionEspecifica AS [DESCRIPCIÓN], Unidad AS [UNIDAD],Precio AS [PRECIO], Kgm AS [KGM], FechaRegistro AS [FECHA DE INGRESO] FROM MallasAceroConVarilla_DiaVarilla WHERE Estado = 1", con);
            da.Fill(dt);
            datalistado.DataSource = dt;
            con.Close();

            datalistado.Columns[0].Width = 76;
            datalistado.Columns[1].Width = 76;
            datalistado.Columns[2].Width = 220;
            datalistado.Columns[3].Width = 76;
            datalistado.Columns[4].Width = 76;
            datalistado.Columns[5].Width = 76;
        }

        private void datalistado_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            txtCodigo.Text = datalistado.SelectedCells[0].Value.ToString();
            txtValor.Text = datalistado.SelectedCells[1].Value.ToString();
            txtDescripcion.Text = datalistado.SelectedCells[2].Value.ToString();
            txtUnidad.Text = datalistado.SelectedCells[3].Value.ToString();
            txtPrecio.Text = datalistado.SelectedCells[4].Value.ToString();
            txtgm.Text = datalistado.SelectedCells[5].Value.ToString();
        }

        private void btnRegresar_Click(object sender, EventArgs e)
        {
            if (btnRegresar.Text == "HABILITAR")
            {
                txtValor.ReadOnly = false;
                txtValor.Enabled = true;
                txtgm.ReadOnly = false;
                txtgm.Enabled = true;
                txtPrecio.ReadOnly = false;
                txtPrecio.Enabled = true;
                txtDescripcion.ReadOnly = false;
                txtDescripcion.Enabled = true;
                txtUnidad.ReadOnly = false;
                txtUnidad.Enabled = true;

                if (txtCodigo.Text == "")
                {
                    btnGuardar.Visible = true;
                }
                else
                {
                    btnModificar.Visible = true;
                }

                btnRegresar.Text = "DESHABILITAR";
            }
            else
            {
                txtValor.ReadOnly = true;
                txtValor.Enabled = false;
                txtgm.ReadOnly = true;
                txtgm.Enabled = false;
                txtPrecio.ReadOnly = true;
                txtPrecio.Enabled = false;
                txtDescripcion.ReadOnly = true;
                txtDescripcion.Enabled = false;
                txtUnidad.ReadOnly = true;
                txtUnidad.Enabled = false;

                btnGuardar.Visible = false;
                btnModificar.Visible = false;
                txtgm.Text = "";
                txtPrecio.Text = "";
                txtValor.Text = "";
                txtCodigo.Text = "";
                txtDescripcion.Text = "";
                txtUnidad.Text = "";

                btnRegresar.Text = "HABILITAR";
            }
        }

        private void btnModificar_Click(object sender, EventArgs e)
        {
            try
            {
                DialogResult boton = MessageBox.Show("¿Realmente desea reemplazar este dato?", "Editar Dato", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    if (txtCodigo.Text != "")
                    {
                        SqlConnection con = new SqlConnection();
                        con.ConnectionString = Conexion.conexion;
                        con.Open();
                        SqlCommand cmd = new SqlCommand();
                        cmd = new SqlCommand("EditarValorDiametroVarilla_MallasAceroConVarilla", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@id", txtCodigo.Text);
                        cmd.Parameters.AddWithValue("@valor", txtValor.Text);
                        cmd.Parameters.AddWithValue("@descripcion", txtDescripcion.Text);
                        cmd.Parameters.AddWithValue("@precio", txtPrecio.Text);
                        cmd.Parameters.AddWithValue("@unidad", txtUnidad.Text);
                        cmd.Parameters.AddWithValue("@kgm", txtgm.Text);
                        cmd.Parameters.AddWithValue("@maquina", Environment.MachineName);
                        cmd.Parameters.AddWithValue("@accion", "Editar Registro");
                        cmd.ExecuteNonQuery();
                        con.Close();

                        MessageBox.Show("Dato Editado con exito", "Editar Valor", MessageBoxButtons.OK);
                        CargarDatos();

                        txtValor.ReadOnly = true;
                        txtValor.Enabled = false;
                        txtgm.ReadOnly = true;
                        txtgm.Enabled = false;
                        txtPrecio.ReadOnly = true;
                        txtPrecio.Enabled = false;
                        txtDescripcion.ReadOnly = true;
                        txtDescripcion.Enabled = false;
                        txtUnidad.ReadOnly = true;
                        txtUnidad.Enabled = false;

                        btnGuardar.Visible = false;
                        btnModificar.Visible = false;
                        txtgm.Text = "";
                        txtPrecio.Text = "";
                        txtValor.Text = "";
                        txtCodigo.Text = "";
                        txtDescripcion.Text = "";
                        txtUnidad.Text = "";

                        btnRegresar.Text = "HABILITAR";
                    }
                    else
                    {
                        MessageBox.Show("Por favor seleccione un registro válido para poder Editarlo", "Editar Dato", MessageBoxButtons.OK);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        private void btnGuardar_Click(object sender, EventArgs e)
        {
            MessageBox.Show("Función no habilitada", "Validación del sistema", MessageBoxButtons.OK);
        }

        private void btnEliminar_Click(object sender, EventArgs e)
        {
            MessageBox.Show("Función no habilitada", "Validación del sistema", MessageBoxButtons.OK);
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

        private void txtPrecio_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtgm_KeyPress(object sender, KeyPressEventArgs e)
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
