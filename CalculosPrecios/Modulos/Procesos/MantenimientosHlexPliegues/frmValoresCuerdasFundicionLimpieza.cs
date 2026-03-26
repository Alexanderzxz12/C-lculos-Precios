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

namespace CálculosPrecios.Modulos.Procesos.MantenimientosHlexPliegues
{
    public partial class frmValoresCuerdasFundicionLimpieza : Form
    {
        public frmValoresCuerdasFundicionLimpieza()
        {
            InitializeComponent();
        }

        //Drag Form
        [DllImport("user32.DLL", EntryPoint = "ReleaseCapture")]
        private extern static void ReleaseCapture();

        [DllImport("user32.DLL", EntryPoint = "SendMessage")]
        private extern static void SendMessage(System.IntPtr hWnd, int wMsg, int wParam, int LParam);

        private void panel23_MouseDown(object sender, MouseEventArgs e)
        {
            ReleaseCapture();
            SendMessage(this.Handle, 0x112, 0xf012, 0);
        }

        private void frmValoresCuerdasFundicionLimpieza_Load(object sender, EventArgs e)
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
            da = new SqlDataAdapter("SELECT IdNumeroCuerdasFundacionLimpieza AS CODIGO,NumeroCuerdas AS [N.CUERDAS],Fundacion AS [FUNDICIÓN],Limpieza AS LIMPIEZA,FechaIngreso AS FECHA FROM MallasTermofundidasHflex_NCuerdasFundacionLimpieza WHERE Estado = 1", con);
            da.Fill(dt);
            datalistado.DataSource = dt;
            con.Close();
        }

        private void datalistado_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            txtCodigo.Text = datalistado.SelectedCells[0].Value.ToString();
            txtNumeroCuerdas.Text = datalistado.SelectedCells[1].Value.ToString();
            txtFundicion.Text = datalistado.SelectedCells[2].Value.ToString();
            txtLimpieza.Text = datalistado.SelectedCells[3].Value.ToString();
        }

        private void btnRegresar_Click(object sender, EventArgs e)
        {
            if (btnRegresar.Text == "HABILITAR")
            {
                txtNumeroCuerdas.ReadOnly = false;
                txtNumeroCuerdas.Enabled = true;
                txtFundicion.ReadOnly = false;
                txtFundicion.Enabled = true;
                txtLimpieza.ReadOnly = false;
                txtLimpieza.Enabled = true;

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
                txtNumeroCuerdas.ReadOnly = true;
                txtNumeroCuerdas.Enabled = false;
                txtFundicion.ReadOnly = true;
                txtFundicion.Enabled = false;
                txtLimpieza.ReadOnly = true;
                txtLimpieza.Enabled = false;
                btnRegresar.Text = "HABILITAR";
                btnGuardar.Visible = false;
                txtNumeroCuerdas.Text = "";
                txtFundicion.Text = "";
                txtLimpieza.Text = "";
                txtCodigo.Text = "";
            }
        }

        private void btnGuardar_Click(object sender, EventArgs e)
        {
            try
            {
                DialogResult boton = MessageBox.Show("¿Realmente deseae Guardar este dato?", "Agregar Dato", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    if (txtNumeroCuerdas.Text != "" || txtFundicion.Text != "" || txtLimpieza.Text != "")
                    {
                        SqlConnection con = new SqlConnection();
                        con.ConnectionString = Conexion.conexion;
                        con.Open();
                        SqlCommand cmd = new SqlCommand();
                        cmd = new SqlCommand("InsertarValoresFundicionLimpiezaSegunCuerdas_HflexPliegue", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@ncuerdas", txtNumeroCuerdas.Text);
                        cmd.Parameters.AddWithValue("@fundicion", txtFundicion.Text);
                        cmd.Parameters.AddWithValue("@limpieza", txtLimpieza.Text);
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
                        cmd.Parameters.AddWithValue("@mantenimiento", "frmValoresCurdasFundicionLimpieza");
                        cmd.Parameters.AddWithValue("@accion", "Nuevo Registro");
                        cmd.Parameters.AddWithValue("@maquina", Environment.MachineName);
                        cmd.Parameters.AddWithValue("@nameusuario", Environment.UserName);
                        cmd.Parameters.AddWithValue("@fecha", DateTime.Now);
                        cmd.ExecuteNonQuery();
                        con.Close();

                        txtNumeroCuerdas.ReadOnly = true;
                        txtNumeroCuerdas.Enabled = false;
                        txtFundicion.ReadOnly = true;
                        txtFundicion.Enabled = false;
                        txtLimpieza.ReadOnly = true;
                        txtLimpieza.Enabled = false;
                        btnRegresar.Text = "HABILITAR";
                        btnGuardar.Visible = false;
                        txtNumeroCuerdas.Text = "";
                        txtFundicion.Text = "";
                        txtLimpieza.Text = "";
                        txtCodigo.Text = "";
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
                    if (txtNumeroCuerdas.Text != "" || txtFundicion.Text != "" || txtLimpieza.Text != "")
                    {
                        SqlConnection con = new SqlConnection();
                        con.ConnectionString = Conexion.conexion;
                        con.Open();
                        SqlCommand cmd = new SqlCommand();
                        cmd = new SqlCommand("EditarValoresFundicionLimpiezaSegunCuerdas_HflexPliegue", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@id", txtCodigo.Text);
                        cmd.Parameters.AddWithValue("@ncuerdas", txtNumeroCuerdas.Text);
                        cmd.Parameters.AddWithValue("@fundicion", txtFundicion.Text);
                        cmd.Parameters.AddWithValue("@limpieza", txtLimpieza.Text);
                        cmd.Parameters.AddWithValue("@idusuario", Program.IdUsuario);
                        cmd.Parameters.AddWithValue("@fecha", DateTime.Now);
                        cmd.Parameters.AddWithValue("@maquina", Environment.MachineName);
                        cmd.Parameters.AddWithValue("@accion", "Editar Registro");
                        cmd.ExecuteNonQuery();
                        con.Close();

                        MessageBox.Show("Dato modificado con exito", "Editar Valor", MessageBoxButtons.OK);
                        CargarDatos();

                        con.Open();
                        cmd = new SqlCommand("InsertarDatosTablaAuditora", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@idusuario", Program.IdUsuario);
                        cmd.Parameters.AddWithValue("@mantenimiento", "frmValoresCurdasFundicionLimpieza");
                        cmd.Parameters.AddWithValue("@accion", "Editar Registro");
                        cmd.Parameters.AddWithValue("@maquina", Environment.MachineName);
                        cmd.Parameters.AddWithValue("@nameusuario", Environment.UserName);
                        cmd.Parameters.AddWithValue("@fecha", DateTime.Now);
                        cmd.ExecuteNonQuery();
                        con.Close();

                        txtNumeroCuerdas.ReadOnly = true;
                        txtNumeroCuerdas.Enabled = false;
                        txtFundicion.ReadOnly = true;
                        txtFundicion.Enabled = false;
                        txtLimpieza.ReadOnly = true;
                        txtLimpieza.Enabled = false;
                        btnRegresar.Text = "HABILITAR";
                        btnGuardar.Visible = false;
                        txtNumeroCuerdas.Text = "";
                        txtFundicion.Text = "";
                        txtLimpieza.Text = "";
                        txtCodigo.Text = "";
                    }
                    else
                    {
                        MessageBox.Show("Porfavor seleccione un dato valido para poder Editarlo", "Editar Valor", MessageBoxButtons.OK);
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
                DialogResult boton = MessageBox.Show("¿Realmente deseae Eliminar este dato?", "Eliminar Dato", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    if (txtNumeroCuerdas.Text != "" || txtFundicion.Text != "" || txtLimpieza.Text != "")
                    {
                        SqlConnection con = new SqlConnection();
                        con.ConnectionString = Conexion.conexion;
                        con.Open();
                        SqlCommand cmd = new SqlCommand();
                        cmd = new SqlCommand("EliminarValoresFundicionLimpiezaSegunCuerdas_HflexPliegue", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@id", txtCodigo.Text);
                        cmd.Parameters.AddWithValue("@idusuario", Program.IdUsuario);
                        cmd.Parameters.AddWithValue("@fecha", DateTime.Now);
                        cmd.Parameters.AddWithValue("@maquina", Environment.MachineName);
                        cmd.Parameters.AddWithValue("@accion", "Eliminar Registro");
                        cmd.ExecuteNonQuery();
                        con.Close();

                        MessageBox.Show("Dato Eliminado con exito", "Eliminar Dato", MessageBoxButtons.OK);
                        CargarDatos();

                        con.Open();
                        cmd = new SqlCommand("InsertarDatosTablaAuditora", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@idusuario", Program.IdUsuario);
                        cmd.Parameters.AddWithValue("@mantenimiento", "frmValoresCurdasFundicionLimpieza");
                        cmd.Parameters.AddWithValue("@accion", "Eliminar Registro");
                        cmd.Parameters.AddWithValue("@maquina", Environment.MachineName);
                        cmd.Parameters.AddWithValue("@nameusuario", Environment.UserName);
                        cmd.Parameters.AddWithValue("@fecha", DateTime.Now);
                        cmd.ExecuteNonQuery();
                        con.Close();

                        txtNumeroCuerdas.ReadOnly = true;
                        txtNumeroCuerdas.Enabled = false;
                        txtFundicion.ReadOnly = true;
                        txtFundicion.Enabled = false;
                        txtLimpieza.ReadOnly = true;
                        txtLimpieza.Enabled = false;
                        btnRegresar.Text = "HABILITAR";
                        btnGuardar.Visible = false;
                        txtNumeroCuerdas.Text = "";
                        txtFundicion.Text = "";
                        txtLimpieza.Text = "";
                        txtCodigo.Text = "";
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

        private void txtNumeroCuerdas_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtFundicion_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtLimpieza_KeyPress(object sender, KeyPressEventArgs e)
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
