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
    public partial class frmValorDiametroAlambre : Form
    {
        public frmValorDiametroAlambre()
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

        private void frmValorDiametroAlambre_Load(object sender, EventArgs e)
        {
            CargarDescripcionEspecifica();
            CargarDatos();
        }

        public void CargarDescripcionEspecifica()
        {
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexión.Conexion.conexion;
            con.Open();
            SqlCommand comando = new SqlCommand("SELECT IdDescripcionEs, Descripcion FROM MallasAcero_DescripcionEs WHERE Estado = 1", con);
            SqlDataAdapter data = new SqlDataAdapter(comando);
            DataTable dt = new DataTable();
            data.Fill(dt);
            cboDescripcionEspecifica.DisplayMember = "Descripcion";
            cboDescripcionEspecifica.ValueMember = "IdDescripcionEs";
            cboDescripcionEspecifica.DataSource = dt;
        }

        public void CargarDatos()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexión.Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdDiametrosAlambre AS [CÓDIGO], Descripcion AS [VALOR], DescripcionEspecifica AS [DESCRIPCIÓN], Precio AS [PRECIO], Ratio AS [RATIO], Area AS [ÁREA],FechaRegistro AS [FECHA DE INGRESO] FROM MallasAcero_DiametroAlambre WHERE Estado = 1", con);
            da.Fill(dt);
            datalistado.DataSource = dt;
            con.Close();

            datalistado.Columns[0].Width = 76;
            datalistado.Columns[1].Width = 76;
            datalistado.Columns[2].Width = 200;
            datalistado.Columns[3].Width = 76;
            datalistado.Columns[4].Width = 76;
            datalistado.Columns[5].Width = 76;
            datalistado.Columns[6].Width = 90;
        }

        private void datalistado_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            txtCodigo.Text = datalistado.SelectedCells[0].Value.ToString();
            txtDescripcion.Text = datalistado.SelectedCells[1].Value.ToString();
            cboDescripcionEspecifica.Text = datalistado.SelectedCells[2].Value.ToString();
            txtPrecio.Text = datalistado.SelectedCells[3].Value.ToString();
            txtRatio.Text = datalistado.SelectedCells[4].Value.ToString();
            txtArea.Text = datalistado.SelectedCells[5].Value.ToString();
        }

        private void btnRegresar_Click(object sender, EventArgs e)
        {
            if (btnRegresar.Text == "HABILITAR")
            {
                txtDescripcion.ReadOnly = false;
                txtDescripcion.Enabled = true;
                txtRatio.ReadOnly = false;
                txtRatio.Enabled = true;
                txtPrecio.ReadOnly = false;
                txtPrecio.Enabled = true;
                txtArea.ReadOnly = false;
                txtArea.Enabled = true;

                if(txtCodigo.Text == "")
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
                txtDescripcion.ReadOnly = true;
                txtDescripcion.Enabled = false;
                txtRatio.ReadOnly = true;
                txtRatio.Enabled = false;
                txtPrecio.ReadOnly = true;
                txtPrecio.Enabled = false;
                txtArea.ReadOnly = true;
                txtArea.Enabled = false;
                btnGuardar.Visible = false;
                btnModificar.Visible = false;
                txtDescripcion.Text = "";
                txtRatio.Text = "";
                txtPrecio.Text = "";
                txtArea.Text = "";
                txtCodigo.Text = "";

                btnRegresar.Text = "HABILITAR";
            }
        }

        private void btnEliminar_Click(object sender, EventArgs e)
        {
            try
            {
                DialogResult boton = MessageBox.Show("¿Realmente deseae Eliminar este dato?", "Eliminar Dato", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    if (txtDescripcion.Text != "" || cboDescripcionEspecifica.Text != "" || txtRatio.Text != ""|| txtPrecio.Text != "" || txtArea.Text != "")
                    {
                        SqlConnection con = new SqlConnection();
                        con.ConnectionString = Conexión.Conexion.conexion;
                        con.Open();
                        SqlCommand cmd = new SqlCommand();
                        cmd = new SqlCommand("EliminarValorDiametroAlambre", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@id", txtCodigo.Text);
                        cmd.Parameters.AddWithValue("@idusuario", Program.IdUsuario);
                        cmd.Parameters.AddWithValue("@fecha", DateTime.Now);
                        cmd.Parameters.AddWithValue("@maquina", Environment.MachineName);
                        cmd.Parameters.AddWithValue("@accion", "Eliminar Registro");
                        cmd.ExecuteNonQuery();
                        con.Close();

                        MessageBox.Show("Dato Eliminado con exito", "Eliminación Valor", MessageBoxButtons.OK);
                        CargarDatos();

                        con.Open();
                        cmd = new SqlCommand("InsertarDatosTablaAuditora", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@idusuario", Program.IdUsuario);
                        cmd.Parameters.AddWithValue("@mantenimiento", "frmValorDiametroAlambre");
                        cmd.Parameters.AddWithValue("@accion", "Eliminar Registro");
                        cmd.Parameters.AddWithValue("@maquina", Environment.MachineName);
                        cmd.Parameters.AddWithValue("@nameusuario", Environment.UserName);
                        cmd.Parameters.AddWithValue("@fecha", DateTime.Now);
                        cmd.ExecuteNonQuery();
                        con.Close();

                        txtDescripcion.ReadOnly = true;
                        txtDescripcion.Enabled = false;
                        txtRatio.ReadOnly = true;
                        txtRatio.Enabled = false;
                        txtPrecio.ReadOnly = true;
                        txtPrecio.Enabled = false;
                        txtArea.ReadOnly = true;
                        txtArea.Enabled = false;
                        btnGuardar.Visible = false;
                        btnModificar.Visible = false;
                        txtDescripcion.Text = "";
                        txtRatio.Text = "";
                        txtPrecio.Text = "";
                        txtArea.Text = "";
                        txtCodigo.Text = "";

                        btnRegresar.Text = "HABILITAR";
                    }
                    else
                    {
                        MessageBox.Show("Porfavor seleccione un dato valido para poder Eliminarlo", "Eliminar Valor", MessageBoxButtons.OK);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        private void btnGuardar_Click_1(object sender, EventArgs e)
        {
            try
            {
                DialogResult boton = MessageBox.Show("¿Realmente deseae Guardar este dato?", "Agregar Dato", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    if (txtCodigo.Text == "")
                    {
                        SqlConnection con = new SqlConnection();
                        con.ConnectionString = Conexión.Conexion.conexion;
                        con.Open();
                        SqlCommand cmd = new SqlCommand();
                        cmd = new SqlCommand("InsertarValorDiametroAlambre", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@descripcion", txtDescripcion.Text);
                        cmd.Parameters.AddWithValue("@descripcionEspecifica", cboDescripcionEspecifica.Text);
                        cmd.Parameters.AddWithValue("@precio", txtPrecio.Text);
                        cmd.Parameters.AddWithValue("@ratio", txtRatio.Text);
                        cmd.Parameters.AddWithValue("@area", txtArea.Text);
                        cmd.Parameters.AddWithValue("@idusuario", Program.IdUsuario);
                        cmd.Parameters.AddWithValue("@fecha", DateTime.Now);
                        cmd.Parameters.AddWithValue("@maquina", Environment.MachineName);
                        cmd.Parameters.AddWithValue("@accion", "Nuevo Registro");
                        cmd.ExecuteNonQuery();
                        con.Close();

                        MessageBox.Show("Dato ingresado con exito", "Agregar Valor", MessageBoxButtons.OK);
                        CargarDatos();

                        con.Open();
                        cmd = new SqlCommand("InsertarDatosTablaAuditora", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@idusuario", Program.IdUsuario);
                        cmd.Parameters.AddWithValue("@mantenimiento", "frmValorDiametroAlambre");
                        cmd.Parameters.AddWithValue("@accion", "Nuevo Registro");
                        cmd.Parameters.AddWithValue("@maquina", Environment.MachineName);
                        cmd.Parameters.AddWithValue("@nameusuario", Environment.UserName);
                        cmd.Parameters.AddWithValue("@fecha", DateTime.Now);
                        cmd.ExecuteNonQuery();
                        con.Close();

                        txtDescripcion.ReadOnly = true;
                        txtDescripcion.Enabled = false;
                        txtRatio.ReadOnly = true;
                        txtRatio.Enabled = false;
                        txtPrecio.ReadOnly = true;
                        txtPrecio.Enabled = false;
                        txtArea.ReadOnly = true;
                        txtArea.Enabled = false;
                        btnGuardar.Visible = false;
                        btnModificar.Visible = false;
                        txtDescripcion.Text = "";
                        txtRatio.Text = "";
                        txtPrecio.Text = "";
                        txtArea.Text = "";
                        txtCodigo.Text = "";

                        btnRegresar.Text = "HABILITAR";
                    }
                    else
                    {
                        MessageBox.Show("Porfavor ingrese un dato valido para poder registrar", "Agregar Valor", MessageBoxButtons.OK);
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
                    if (txtCodigo.Text != "")
                    {
                        SqlConnection con = new SqlConnection();
                        con.ConnectionString = Conexión.Conexion.conexion;
                        con.Open();
                        SqlCommand cmd = new SqlCommand();
                        cmd = new SqlCommand("EditarValorDiametroAlambre", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@iddiametroalambre", txtCodigo.Text);
                        cmd.Parameters.AddWithValue("@descripcion", txtDescripcion.Text);
                        cmd.Parameters.AddWithValue("@descripcionespecifica", cboDescripcionEspecifica.Text);
                        cmd.Parameters.AddWithValue("@precio", txtPrecio.Text);
                        cmd.Parameters.AddWithValue("@ratio", txtRatio.Text);
                        cmd.Parameters.AddWithValue("@area", txtArea.Text);
                        cmd.Parameters.AddWithValue("@idusuario", Program.IdUsuario);
                        cmd.Parameters.AddWithValue("@fecha", DateTime.Now);
                        cmd.Parameters.AddWithValue("@maquina", Environment.MachineName);
                        cmd.Parameters.AddWithValue("@accion", "Editar Registro");
                        cmd.ExecuteNonQuery();
                        con.Close();

                        MessageBox.Show("Dato Editado con exito", "Editar Valor", MessageBoxButtons.OK);
                        CargarDatos();

                        con.Open();
                        cmd = new SqlCommand("InsertarDatosTablaAuditora", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@idusuario", Program.IdUsuario);
                        cmd.Parameters.AddWithValue("@mantenimiento", "frmValorDiametroAlambre");
                        cmd.Parameters.AddWithValue("@accion", "Editar Registro");
                        cmd.Parameters.AddWithValue("@maquina", Environment.MachineName);
                        cmd.Parameters.AddWithValue("@nameusuario", Environment.UserName);
                        cmd.Parameters.AddWithValue("@fecha", DateTime.Now);
                        cmd.ExecuteNonQuery();
                        con.Close();

                        txtDescripcion.ReadOnly = true;
                        txtDescripcion.Enabled = false;
                        txtRatio.ReadOnly = true;
                        txtRatio.Enabled = false;
                        txtPrecio.ReadOnly = true;
                        txtPrecio.Enabled = false;
                        txtArea.ReadOnly = true;
                        txtArea.Enabled = false;
                        btnGuardar.Visible = false;
                        btnModificar.Visible = false;
                        txtDescripcion.Text = "";
                        txtRatio.Text = "";
                        txtPrecio.Text = "";
                        txtArea.Text = "";
                        txtCodigo.Text = "";

                        btnRegresar.Text = "HABILITAR";
                    }
                    else
                    {
                        MessageBox.Show("Porfavor seleccione un registro valido para poder Editarlo", "Editar Dato", MessageBoxButtons.OK);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        private void txtDescripcion_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtRatio_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtValorHH1_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtValorHH2_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtArea_KeyPress(object sender, KeyPressEventArgs e)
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
