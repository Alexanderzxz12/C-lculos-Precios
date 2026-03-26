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
    public partial class frmRangoConversion : Form
    {
        public frmRangoConversion()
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

        private void frmRangoConversion_Load(object sender, EventArgs e)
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
            da = new SqlDataAdapter("SELECT IdMCFPRangoConversion AS [CÓDIGO], RangoInicial AS [RANGO INICIAL], RangoFinal AS [RANGO FINAL], Valor AS [VALOR PRE.] FROM ModuloCeramicoFundidoPernos_RangoConversion WHERE Estado = 1", con);
            da.Fill(dt);
            datalistado.DataSource = dt;
            con.Close();

            datalistado.Columns[0].Width = 65;
            datalistado.Columns[1].Width = 110;
            datalistado.Columns[2].Width = 110;
            datalistado.Columns[3].Width = 100;
        }

        private void datalistado_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            txtCodigo.Text = datalistado.SelectedCells[0].Value.ToString();
            txtRangoInicial.Text = datalistado.SelectedCells[1].Value.ToString();
            txtRangoFinal.Text = datalistado.SelectedCells[2].Value.ToString();
            txtValor.Text = datalistado.SelectedCells[3].Value.ToString();

            txtRangoInicial.ReadOnly = true;
            txtRangoInicial.Enabled = false;
            txtRangoFinal.ReadOnly = true;
            txtRangoFinal.Enabled = false;
            txtValor.ReadOnly = true;
            txtValor.Enabled = false;
            btnRegresar.Text = "HABILITAR";

            btnGuardar.Visible = false;
            btnModificar.Visible = false;
        }

        private void btnRegresar_Click(object sender, EventArgs e)
        {
            if (btnRegresar.Text == "HABILITAR")
            {
                txtRangoInicial.ReadOnly = false;
                txtRangoInicial.Enabled = true;
                txtRangoFinal.ReadOnly = false;
                txtRangoFinal.Enabled = true;
                txtValor.ReadOnly = false;
                txtValor.Enabled = true;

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
                txtRangoInicial.ReadOnly = true;
                txtRangoInicial.Enabled = false;
                txtRangoFinal.ReadOnly = true;
                txtRangoFinal.Enabled = false;
                txtValor.ReadOnly = true;
                txtValor.Enabled = false;
                btnRegresar.Text = "HABILITAR";
                txtRangoInicial.Text = "";
                txtRangoFinal.Text = "";
                txtValor.Text = "";
                txtCodigo.Text = "";

                btnGuardar.Visible = false;
                btnModificar.Visible = false;
            }
        }

        private void btnGuardar_Click(object sender, EventArgs e)
        {
            try
            {
                DialogResult boton = MessageBox.Show("¿Realmente desea guardar este dato?", "Agregar Dato", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    if (txtCodigo.Text == "" && txtRangoInicial.Text != "" && txtRangoFinal.Text != "" && txtValor.Text != "")
                    {
                        SqlConnection con = new SqlConnection();
                        con.ConnectionString = Conexion.conexion;
                        con.Open();
                        SqlCommand cmd = new SqlCommand();
                        cmd = new SqlCommand("InsertarRangoConversion_ModuloCeramicoFundidoPernos", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@rangoInidial", txtRangoInicial.Text);
                        cmd.Parameters.AddWithValue("@rangoFinal", txtRangoFinal.Text);
                        cmd.Parameters.AddWithValue("@valor", txtValor.Text);
                        cmd.ExecuteNonQuery();
                        con.Close();

                        MessageBox.Show("Dato ingresado con exito", "Agregar Valor", MessageBoxButtons.OK);
                        CargarDatos();

                        con.Open();
                        cmd = new SqlCommand("InsertarDatosTablaAuditora", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@idusuario", Program.IdUsuario);
                        cmd.Parameters.AddWithValue("@mantenimiento", "frmRangoCOmversion - Modulo Cerámico Fundido Pernos");
                        cmd.Parameters.AddWithValue("@accion", "Nuevo registro ingresado con el rango inicial --> " + txtRangoInicial.Text + " y con el rango final --> " + txtRangoFinal.Text);
                        cmd.Parameters.AddWithValue("@maquina", Environment.MachineName);
                        cmd.Parameters.AddWithValue("@nameusuario", Environment.UserName);
                        cmd.Parameters.AddWithValue("@fecha", DateTime.Now);
                        cmd.ExecuteNonQuery();
                        con.Close();

                        txtRangoInicial.ReadOnly = true;
                        txtRangoInicial.Enabled = false;
                        txtRangoFinal.ReadOnly = true;
                        txtRangoFinal.Enabled = false;
                        txtValor.ReadOnly = true;
                        txtValor.Enabled = false;

                        btnRegresar.Text = "HABILITAR";
                        txtRangoInicial.Text = "";
                        txtRangoFinal.Text = "";
                        txtValor.Text = "";
                        txtCodigo.Text = "";

                        btnGuardar.Visible = false;
                        btnModificar.Visible = false;
                    }
                    else
                    {
                        MessageBox.Show("Por favor, ingrese un dato válido para poder registrar", "Agregar Valor", MessageBoxButtons.OK);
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
                DialogResult boton = MessageBox.Show("¿Realmente desea editar este dato?", "Editar Dato", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    if (txtCodigo.Text != "" && txtRangoInicial.Text != "" && txtRangoFinal.Text != "" && txtValor.Text != "")
                    {
                        SqlConnection con = new SqlConnection();
                        con.ConnectionString = Conexion.conexion;
                        con.Open();
                        SqlCommand cmd = new SqlCommand();
                        cmd = new SqlCommand("EditarRangoConversion_ModuloCeramicoFundidoPernos", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@idrangoConversion", txtCodigo.Text);
                        cmd.Parameters.AddWithValue("@rangoInidial", txtRangoInicial.Text);
                        cmd.Parameters.AddWithValue("@rangoFinal", txtRangoFinal.Text);
                        cmd.Parameters.AddWithValue("@valor", txtValor.Text);
                        cmd.ExecuteNonQuery();
                        con.Close();

                        MessageBox.Show("Dato editado con exito", "Editar Valor", MessageBoxButtons.OK);
                        CargarDatos();

                        con.Open();
                        cmd = new SqlCommand("InsertarDatosTablaAuditora", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@idusuario", Program.IdUsuario);
                        cmd.Parameters.AddWithValue("@mantenimiento", "frmRangoCOmversion - Modulo Cerámico Fundido Pernos");
                        cmd.Parameters.AddWithValue("@accion", "Edición de un registro número --> " + txtCodigo.Text);
                        cmd.Parameters.AddWithValue("@maquina", Environment.MachineName);
                        cmd.Parameters.AddWithValue("@nameusuario", Environment.UserName);
                        cmd.Parameters.AddWithValue("@fecha", DateTime.Now);
                        cmd.ExecuteNonQuery();
                        con.Close();

                        txtRangoInicial.ReadOnly = true;
                        txtRangoInicial.Enabled = false;
                        txtRangoFinal.ReadOnly = true;
                        txtRangoFinal.Enabled = false;
                        txtValor.ReadOnly = true;
                        txtValor.Enabled = false;
                        btnRegresar.Text = "HABILITAR";
                        txtRangoInicial.Text = "";
                        txtRangoFinal.Text = "";
                        txtValor.Text = "";
                        txtCodigo.Text = "";

                        btnGuardar.Visible = false;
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

        private void btnEliminar_Click(object sender, EventArgs e)
        {
            try
            {
                DialogResult boton = MessageBox.Show("¿Realmente desea eliminar este dato?", "Eliminar Dato", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    if (txtCodigo.Text != "")
                    {
                        SqlConnection con = new SqlConnection();
                        con.ConnectionString = Conexion.conexion;
                        con.Open();
                        SqlCommand cmd = new SqlCommand();
                        cmd = new SqlCommand("EliminarRangoConversion_ModuloCeramicoFundidoPernos", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@idrangoConversion", txtCodigo.Text);

                        cmd.ExecuteNonQuery();
                        con.Close();

                        MessageBox.Show("Dato eliminado con exito", "Eliminación Valor", MessageBoxButtons.OK);
                        CargarDatos();

                        con.Open();
                        cmd = new SqlCommand("InsertarDatosTablaAuditora", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@idusuario", Program.IdUsuario);
                        cmd.Parameters.AddWithValue("@mantenimiento", "frmRangoCOmversion - Modulo Cerámico Fundido Pernos");
                        cmd.Parameters.AddWithValue("@accion", "Eliminación del registro número --> " + txtCodigo.Text);
                        cmd.Parameters.AddWithValue("@maquina", Environment.MachineName);
                        cmd.Parameters.AddWithValue("@nameusuario", Environment.UserName);
                        cmd.Parameters.AddWithValue("@fecha", DateTime.Now);
                        cmd.ExecuteNonQuery();
                        con.Close();
                    }
                    else
                    {
                        MessageBox.Show("Por favor, seleccione un registro para poder eliminarlo", "Eliminar Valor", MessageBoxButtons.OK);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        private void txtRangoInicial_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtRangoFinal_KeyPress(object sender, KeyPressEventArgs e)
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
