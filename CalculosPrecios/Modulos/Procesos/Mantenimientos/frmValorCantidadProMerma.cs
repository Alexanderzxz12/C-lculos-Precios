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

namespace CalculosPrecios.Modulos.Procesos.Mantenimientos
{
    public partial class frmValorCantidadProMerma : Form
    {
        bool DetalleRepetidocod = false;

        public frmValorCantidadProMerma()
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

        private void frmValorCantidadProMerma_Load(object sender, EventArgs e)
        {
            CargarDatos();
        }

        public void CargarDatos()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexión.Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdCantidadProcentajeMerma AS CODIGO, Cantidad AS CANTIDAD, Porentaje AS [%],FechaRegistro AS FECHA FROM MallasAcero_CantidadProcentajeMerma WHERE Estado = 1", con);
            da.Fill(dt);
            datalistado.DataSource = dt;
            con.Close();

            datalistado.Columns[0].Width = 64;
            datalistado.Columns[1].Width = 110;
            datalistado.Columns[2].Width = 110;
            datalistado.Columns[3].Width = 105;
        }

        public void ColorCodigo()
        {
            foreach (DataGridViewRow datorecuperado in datalistado.Rows)
            {
                String codigoDatoRecuperado = datorecuperado.Index.ToString();
                string codigo = Convert.ToString(datorecuperado.Cells["Cantidad"].Value);
                if (codigo == txtCantidad.Text)
                {
                    txtCantidad.ForeColor = Color.Red;
                    DetalleRepetidocod = true;
                    return;
                }
                else
                {
                    txtCantidad.ForeColor = Color.Green;
                    DetalleRepetidocod = false;
                }
            }
            return;
        }

        private void datalistado_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            txtCodigo.Text = datalistado.SelectedCells[0].Value.ToString();
            txtCantidad.Text = datalistado.SelectedCells[1].Value.ToString();
            txtValor.Text = datalistado.SelectedCells[2].Value.ToString();
        }

        private void btnRegresar_Click(object sender, EventArgs e)
        {
            if (btnRegresar.Text == "HABILITAR")
            {
                txtCantidad.ReadOnly = false;
                txtCantidad.Enabled = true;
                txtValor.ReadOnly = false;
                txtValor.Enabled = true;
                btnRegresar.Text = "DESHABILITAR";

                if(txtCodigo.Text == "")
                {
                    btnGuardar.Visible = true;
                }
                else
                {
                    btnModificar.Visible = true;
                }

            }
            else
            {
                txtCantidad.ReadOnly = true;
                txtCantidad.Enabled = false;
                txtValor.ReadOnly = true;
                txtValor.Enabled = false;
                btnRegresar.Text = "HABILITAR";
                btnGuardar.Visible = false;
                btnModificar.Visible = false;
                txtCantidad.Text = "";
                txtValor.Text = "";
                txtCodigo.Text = "";
            }
        }

        private void btnGuardar_Click_1(object sender, EventArgs e)
        {
            try
            {
                DialogResult boton = MessageBox.Show("¿Realmente desea agregar este dato?", "Agregar Dato", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    if (txtValor.Text == "" || txtCantidad.Text == "" || DetalleRepetidocod == true)
                    {
                        MessageBox.Show("Porfavor ingrese un dato valido para poder registrar", "Agregar Dato", MessageBoxButtons.OK);

                    }
                    else
                    {
                        SqlConnection con = new SqlConnection();
                        con.ConnectionString = Conexión.Conexion.conexion;
                        con.Open();
                        SqlCommand cmd = new SqlCommand();
                        cmd = new SqlCommand("InsertarValorCantidadPorMerma", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@cantidad", txtCantidad.Text);
                        cmd.Parameters.AddWithValue("@valorpor", txtValor.Text);
                        cmd.Parameters.AddWithValue("@idusuario", Program.IdUsuario);
                        cmd.Parameters.AddWithValue("@fecha", DateTime.Now);
                        cmd.Parameters.AddWithValue("@maquina", Environment.MachineName);
                        cmd.Parameters.AddWithValue("@accion", "Nuevo Registro");
                        cmd.ExecuteNonQuery();
                        con.Close();

                        MessageBox.Show("Dato ingresado con exito", "Agregar Dato", MessageBoxButtons.OK);
                        CargarDatos();

                        con.Open();
                        cmd = new SqlCommand("InsertarDatosTablaAuditora", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@idusuario", Program.IdUsuario);
                        cmd.Parameters.AddWithValue("@mantenimiento", "frmValorCantidadPorMerma");
                        cmd.Parameters.AddWithValue("@accion", "Nuevo Registro");
                        cmd.Parameters.AddWithValue("@maquina", Environment.MachineName);
                        cmd.Parameters.AddWithValue("@nameusuario", Environment.UserName);
                        cmd.Parameters.AddWithValue("@fecha", DateTime.Now);
                        cmd.ExecuteNonQuery();
                        con.Close();

                        txtCantidad.ReadOnly = true;
                        txtCantidad.Enabled = false;
                        txtValor.ReadOnly = true;
                        txtValor.Enabled = false;
                        btnRegresar.Text = "HABILITAR";
                        btnGuardar.Visible = false;
                        btnModificar.Visible = false;
                        txtCantidad.Text = "";
                        txtValor.Text = "";
                        txtCodigo.Text = "";
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        private void btnModificar_Click(object sender, EventArgs e)
        {
            try
            {
                DialogResult boton = MessageBox.Show("¿Realmente deseae Reemplazar este dato?", "Editar Dato", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    if (txtCantidad.Text != "" || txtValor.Text != "")
                    {
                        SqlConnection con = new SqlConnection();
                        con.ConnectionString = Conexión.Conexion.conexion;
                        con.Open();
                        SqlCommand cmd = new SqlCommand();
                        cmd = new SqlCommand("EditarValorCantidadProMerma", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@id", txtCodigo.Text);
                        cmd.Parameters.AddWithValue("@cantidad", txtCantidad.Text);
                        cmd.Parameters.AddWithValue("@porcentaje", txtValor.Text);
                        cmd.Parameters.AddWithValue("@idusuario", Program.IdUsuario);
                        cmd.Parameters.AddWithValue("@fecha", DateTime.Now);
                        cmd.Parameters.AddWithValue("@maquina", Environment.MachineName);
                        cmd.Parameters.AddWithValue("@accion", "Editar Registro");
                        cmd.ExecuteNonQuery();
                        con.Close();

                        MessageBox.Show("Dato ingresado con exito", "Agregar Valor", MessageBoxButtons.OK);
                        CargarDatos();

                        con.Open();
                        cmd = new SqlCommand("InsertarDatosTablaAuditora", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@idusuario", Program.IdUsuario);
                        cmd.Parameters.AddWithValue("@mantenimiento", "frmValorCantidadPorMerma");
                        cmd.Parameters.AddWithValue("@accion", "Editar Registro");
                        cmd.Parameters.AddWithValue("@maquina", Environment.MachineName);
                        cmd.Parameters.AddWithValue("@nameusuario", Environment.UserName);
                        cmd.Parameters.AddWithValue("@fecha", DateTime.Now);
                        cmd.ExecuteNonQuery();
                        con.Close();

                        txtCantidad.ReadOnly = true;
                        txtCantidad.Enabled = false;
                        txtValor.ReadOnly = true;
                        txtValor.Enabled = false;
                        btnRegresar.Text = "HABILITAR";
                        btnGuardar.Visible = false;
                        btnModificar.Visible = false;
                        txtCantidad.Text = "";
                        txtValor.Text = "";
                        txtCodigo.Text = "";
                    }
                    else
                    {
                        MessageBox.Show("Porfavor seleccione un dato valido para poder editarlo", "Editar Dato", MessageBoxButtons.OK);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        private void btnEliminar_Click(object sender, EventArgs e)
        {
            try
            {
                DialogResult boton = MessageBox.Show("¿Realmente desea Eliminar este dato?", "Eliminar Dato", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    if (txtCantidad.Text != "" || txtValor.Text != "")
                    {
                        SqlConnection con = new SqlConnection();
                        con.ConnectionString = Conexión.Conexion.conexion;
                        con.Open();
                        SqlCommand cmd = new SqlCommand();
                        cmd = new SqlCommand("EliminarValorCantidadPorMerma", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@id", txtCodigo.Text);
                        cmd.Parameters.AddWithValue("@idusuario", Program.IdUsuario);
                        cmd.Parameters.AddWithValue("@fecha", DateTime.Now);
                        cmd.Parameters.AddWithValue("@maquina", Environment.MachineName);
                        cmd.Parameters.AddWithValue("@accion", "Eliminar Registro");
                        cmd.ExecuteNonQuery();
                        con.Close();

                        MessageBox.Show("Dato Eliminado con exito", "Agregar Valor", MessageBoxButtons.OK);
                        CargarDatos();

                        con.Open();
                        cmd = new SqlCommand("InsertarDatosTablaAuditora", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@idusuario", Program.IdUsuario);
                        cmd.Parameters.AddWithValue("@mantenimiento", "frmValorCantidadPorMerma");
                        cmd.Parameters.AddWithValue("@accion", "Eliminar Registro");
                        cmd.Parameters.AddWithValue("@maquina", Environment.MachineName);
                        cmd.Parameters.AddWithValue("@nameusuario", Environment.UserName);
                        cmd.Parameters.AddWithValue("@fecha", DateTime.Now);
                        cmd.ExecuteNonQuery();
                        con.Close();
                    }
                    else
                    {
                        MessageBox.Show("Porfavor seleccione un dato valido para poder Eliminarlo", "Eliminar Dato", MessageBoxButtons.OK);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        private void txtCantidad_TextChanged(object sender, EventArgs e)
        {
            ColorCodigo();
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
