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
    public partial class frmEspesorPlanchaA36 : Form
    {
        public frmEspesorPlanchaA36()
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

        private void frmEspesorPlanchaA36_Load(object sender, EventArgs e)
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
            da = new SqlDataAdapter("SELECT IdMCFPEspesorPlanchaA36 AS [CÓDIGO], Descripcion AS [DISEÑO], Codigo AS [CÓDIGO PROD.], Material AS [MATERIAL], Unidad AS [UNIDAD], Precio AS [PRECIO] FROM ModuloCeramicoFundidoPernos_EspesorPlanchaA36 WHERE Estado = 1", con);
            da.Fill(dt);
            datalistado.DataSource = dt;
            con.Close();

            datalistado.Columns[0].Width = 76;
            datalistado.Columns[1].Width = 80;
            datalistado.Columns[2].Width = 100;
            datalistado.Columns[3].Width = 300;
            datalistado.Columns[4].Width = 90;
            datalistado.Columns[5].Width = 90;
        }

        private void datalistado_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            txtCodigo.Text = datalistado.SelectedCells[0].Value.ToString();
            txtDescripcion.Text = datalistado.SelectedCells[1].Value.ToString();
            txtCodigoProducto.Text = datalistado.SelectedCells[2].Value.ToString();
            txtMaterial.Text = datalistado.SelectedCells[3].Value.ToString();
            txtUnidad.Text = datalistado.SelectedCells[4].Value.ToString();
            txtPrecio.Text = datalistado.SelectedCells[5].Value.ToString();

            txtDescripcion.ReadOnly = true;
            txtDescripcion.Enabled = false;
            txtUnidad.ReadOnly = true;
            txtUnidad.Enabled = false;
            txtCodigoProducto.ReadOnly = true;
            txtCodigoProducto.Enabled = false;
            txtPrecio.ReadOnly = true;
            txtPrecio.Enabled = false;
            txtMaterial.ReadOnly = true;
            txtMaterial.Enabled = false;
            btnRegresar.Text = "HABILITAR";

            btnGuardar.Visible = false;
            btnModificar.Visible = false;
        }

        private void btnRegresar_Click(object sender, EventArgs e)
        {
            if (btnRegresar.Text == "HABILITAR")
            {
                txtDescripcion.ReadOnly = false;
                txtDescripcion.Enabled = true;
                txtCodigoProducto.ReadOnly = false;
                txtCodigoProducto.Enabled = true;
                txtMaterial.ReadOnly = false;
                txtMaterial.Enabled = true;
                txtUnidad.ReadOnly = false;
                txtUnidad.Enabled = true;
                txtPrecio.ReadOnly = false;
                txtPrecio.Enabled = true;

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
                txtDescripcion.ReadOnly = true;
                txtDescripcion.Enabled = false;
                txtCodigoProducto.ReadOnly = true;
                txtCodigoProducto.Enabled = false;
                txtMaterial.ReadOnly = true;
                txtMaterial.Enabled = false;
                txtUnidad.ReadOnly = true;
                txtUnidad.Enabled = false;
                txtPrecio.ReadOnly = true;
                txtPrecio.Enabled = false;
                btnRegresar.Text = "HABILITAR";
                txtDescripcion.Text = "";
                txtCodigoProducto.Text = "";
                txtMaterial.Text = "";
                txtUnidad.Text = "";
                txtPrecio.Text = "";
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
                    if (txtCodigo.Text == "" && txtDescripcion.Text != "" && txtUnidad.Text != "" && txtCodigoProducto.Text != "" && txtPrecio.Text != "" && txtMaterial.Text != "")
                    {
                        SqlConnection con = new SqlConnection();
                        con.ConnectionString = Conexion.conexion;
                        con.Open();
                        SqlCommand cmd = new SqlCommand();
                        cmd = new SqlCommand("InsertarEspesorPlanchaA36_ModuloCeramicoFundidoPernos", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@descripcion", txtDescripcion.Text);
                        cmd.Parameters.AddWithValue("@unidad", txtUnidad.Text);
                        cmd.Parameters.AddWithValue("@codigoProducto", txtCodigoProducto.Text);
                        cmd.Parameters.AddWithValue("@precio", txtPrecio.Text);
                        cmd.Parameters.AddWithValue("@material", txtMaterial.Text);
                        cmd.ExecuteNonQuery();
                        con.Close();

                        MessageBox.Show("Dato ingresado con exito", "Agregar Valor", MessageBoxButtons.OK);
                        CargarDatos();

                        con.Open();
                        cmd = new SqlCommand("InsertarDatosTablaAuditora", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@idusuario", Program.IdUsuario);
                        cmd.Parameters.AddWithValue("@mantenimiento", "frmEspesorPlancha - Modulo Cerámico Fundido Pernos");
                        cmd.Parameters.AddWithValue("@accion", "Nuevo registro ingresado con la descripción --> " + txtDescripcion.Text);
                        cmd.Parameters.AddWithValue("@maquina", Environment.MachineName);
                        cmd.Parameters.AddWithValue("@nameusuario", Environment.UserName);
                        cmd.Parameters.AddWithValue("@fecha", DateTime.Now);
                        cmd.ExecuteNonQuery();
                        con.Close();

                        txtDescripcion.ReadOnly = true;
                        txtDescripcion.Enabled = false;
                        txtUnidad.ReadOnly = true;
                        txtUnidad.Enabled = false;
                        txtCodigoProducto.ReadOnly = true;
                        txtCodigoProducto.Enabled = false;
                        txtPrecio.ReadOnly = true;
                        txtPrecio.Enabled = false;
                        txtMaterial.ReadOnly = true;
                        txtMaterial.Enabled = false;

                        btnRegresar.Text = "HABILITAR";
                        txtDescripcion.Text = "";
                        txtUnidad.Text = "";
                        txtCodigoProducto.Text = "";
                        txtPrecio.Text = "";
                        txtMaterial.Text = "";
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
                    if (txtCodigo.Text != "" && txtDescripcion.Text != "" && txtUnidad.Text != "" && txtCodigoProducto.Text != "" && txtPrecio.Text != "" && txtMaterial.Text != "")
                    {
                        SqlConnection con = new SqlConnection();
                        con.ConnectionString = Conexion.conexion;
                        con.Open();
                        SqlCommand cmd = new SqlCommand();
                        cmd = new SqlCommand("EditarEspesorPlanchaA36_ModuloCeramicoFundidoPernos", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@idespesorPlanchaA36", txtCodigo.Text);
                        cmd.Parameters.AddWithValue("@descripcion", txtDescripcion.Text);
                        cmd.Parameters.AddWithValue("@unidad", txtUnidad.Text);
                        cmd.Parameters.AddWithValue("@codigoProducto", txtCodigoProducto.Text);
                        cmd.Parameters.AddWithValue("@precio", txtPrecio.Text);
                        cmd.Parameters.AddWithValue("@material", txtMaterial.Text);
                        cmd.ExecuteNonQuery();
                        con.Close();

                        MessageBox.Show("Dato editado con exito", "Editar Valor", MessageBoxButtons.OK);
                        CargarDatos();

                        con.Open();
                        cmd = new SqlCommand("InsertarDatosTablaAuditora", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@idusuario", Program.IdUsuario);
                        cmd.Parameters.AddWithValue("@mantenimiento", "frmEspesorPlanchaA36 - Modulo Cerámico Fundido Pernos");
                        cmd.Parameters.AddWithValue("@accion", "Edición de un registro número --> " + txtCodigo.Text);
                        cmd.Parameters.AddWithValue("@maquina", Environment.MachineName);
                        cmd.Parameters.AddWithValue("@nameusuario", Environment.UserName);
                        cmd.Parameters.AddWithValue("@fecha", DateTime.Now);
                        cmd.ExecuteNonQuery();
                        con.Close();

                        txtDescripcion.ReadOnly = true;
                        txtDescripcion.Enabled = false;
                        txtUnidad.ReadOnly = true;
                        txtUnidad.Enabled = false;
                        txtCodigoProducto.ReadOnly = true;
                        txtCodigoProducto.Enabled = false;
                        txtPrecio.ReadOnly = true;
                        txtPrecio.Enabled = false;
                        txtMaterial.ReadOnly = true;
                        txtMaterial.Enabled = false;
                        btnRegresar.Text = "HABILITAR";
                        txtDescripcion.Text = "";
                        txtUnidad.Text = "";
                        txtCodigoProducto.Text = "";
                        txtPrecio.Text = "";
                        txtMaterial.Text = "";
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
                        cmd = new SqlCommand("EliminarEspesorPlanchaA36_ModuloCeramicoFundidoPernos", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@idespesorPlanchaA36", txtCodigo.Text);

                        cmd.ExecuteNonQuery();
                        con.Close();

                        MessageBox.Show("Dato eliminado con exito", "Eliminación Valor", MessageBoxButtons.OK);
                        CargarDatos();

                        con.Open();
                        cmd = new SqlCommand("InsertarDatosTablaAuditora", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@idusuario", Program.IdUsuario);
                        cmd.Parameters.AddWithValue("@mantenimiento", "frmEspesorPlanchaA36 - Modulo Cerámico Fundido Pernos");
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
    }
}
