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
    public partial class frmValoresCeramicos : Form
    {
        public frmValoresCeramicos()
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

        private void frmValoresCeramicos_Load(object sender, EventArgs e)
        {
            CargarEspesorCeramico();
            CargarDatos();
        }

        public void CargarEspesorCeramico()
        {
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand comando = new SqlCommand("SELECT IdMCFPEspesorCeramico, Descripcion FROM ModuloCeramicoFundidoPernos_EspesorCeramico WHERE Estado = 1", con);
            SqlDataAdapter data = new SqlDataAdapter(comando);
            DataTable dt = new DataTable();
            data.Fill(dt);
            cbboEspesorCeramico.DisplayMember = "Descripcion";
            cbboEspesorCeramico.ValueMember = "IdMCFPEspesorCeramico";
            cbboEspesorCeramico.DataSource = dt;
        }

        public void CargarDatos()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT C.IdMCFPCeramico AS [CÓDIGO], C.Descripcion AS [CERÁMICO], C.Largo AS [LARGO], C.Ancho AS [ANCHO], C.Magnitid AS [MAGNITUD], C.Precio AS [PRECIO], EC.Descripcion AS [ESPESOR CERÁMICO], C.IdEspesorCeramico FROM ModuloCeramicoFundidoPernos_Ceramico C INNER JOIN ModuloCeramicoFundidoPernos_EspesorCeramico EC ON EC.IdMCFPEspesorCeramico = C.IdEspesorCeramico WHERE C.Estado = 1", con);
            da.Fill(dt);
            datalistado.DataSource = dt;
            con.Close();

            datalistado.Columns[0].Width = 76;
            datalistado.Columns[1].Width = 350;
            datalistado.Columns[2].Width = 76;
            datalistado.Columns[3].Width = 76;
            datalistado.Columns[4].Width = 76;
            datalistado.Columns[5].Width = 76;
            datalistado.Columns[6].Width = 100;
            datalistado.Columns[7].Visible = false;
        }

        private void datalistado_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            txtCodigo.Text = datalistado.SelectedCells[0].Value.ToString();
            txtDescripcion.Text = datalistado.SelectedCells[1].Value.ToString();
            txtLargo.Text = datalistado.SelectedCells[2].Value.ToString();
            txtAncho.Text = datalistado.SelectedCells[3].Value.ToString();
            txtMagnitud.Text = datalistado.SelectedCells[4].Value.ToString();
            txtPrecio.Text = datalistado.SelectedCells[5].Value.ToString();
            cbboEspesorCeramico.SelectedValue = datalistado.SelectedCells[7].Value.ToString();

            txtDescripcion.ReadOnly = true;
            txtDescripcion.Enabled = false;
            txtLargo.ReadOnly = true;
            txtLargo.Enabled = false;
            txtAncho.ReadOnly = true;
            txtAncho.Enabled = false;
            txtMagnitud.ReadOnly = true;
            txtMagnitud.Enabled = false;
            txtPrecio.ReadOnly = true;
            txtPrecio.Enabled = false;
            btnRegresar.Text = "HABILITAR";
        }

        private void btnRegresar_Click(object sender, EventArgs e)
        {
            if (btnRegresar.Text == "HABILITAR")
            {
                txtDescripcion.ReadOnly = false;
                txtDescripcion.Enabled = true;
                txtLargo.ReadOnly = false;
                txtLargo.Enabled = true;
                txtAncho.ReadOnly = false;
                txtAncho.Enabled = true;
                txtMagnitud.ReadOnly = false;
                txtMagnitud.Enabled = true;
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
                txtLargo.ReadOnly = true;
                txtLargo.Enabled = false;
                txtAncho.ReadOnly = true;
                txtAncho.Enabled = false;
                txtMagnitud.ReadOnly = true;
                txtMagnitud.Enabled = false;
                txtPrecio.ReadOnly = true;
                txtPrecio.Enabled = false;
                btnRegresar.Text = "HABILITAR";
                txtMagnitud.Text = "";
                txtDescripcion.Text = "";
                txtLargo.Text = "";
                txtPrecio.Text = "";
                txtAncho.Text = "";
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
                    if (txtCodigo.Text == "" && txtDescripcion.Text != "" && txtLargo.Text == "" && txtAncho.Text != "" && txtMagnitud.Text != "" && txtPrecio.Text != "")
                    {
                        SqlConnection con = new SqlConnection();
                        con.ConnectionString = Conexion.conexion;
                        con.Open();
                        SqlCommand cmd = new SqlCommand();
                        cmd = new SqlCommand("InsertarValorCeramico_ModuloCeramicoFundidoPernos", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@descripcion", txtDescripcion.Text);
                        cmd.Parameters.AddWithValue("@largo", txtLargo.Text);
                        cmd.Parameters.AddWithValue("@ancho", txtAncho.Text);
                        cmd.Parameters.AddWithValue("@magnitud", txtMagnitud.Text);
                        cmd.Parameters.AddWithValue("@precio", txtPrecio.Text);
                        cmd.Parameters.AddWithValue("@idespesorceramico", cbboEspesorCeramico.SelectedValue.ToString());
                        cmd.ExecuteNonQuery();
                        con.Close();

                        MessageBox.Show("Dato ingresado con exito", "Agregar Valor", MessageBoxButtons.OK);
                        CargarDatos();

                        con.Open();
                        cmd = new SqlCommand("InsertarDatosTablaAuditora", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@idusuario", Program.IdUsuario);
                        cmd.Parameters.AddWithValue("@mantenimiento", "frmValoresCeramicos - Modulo Cerámico Fundido Pernos");
                        cmd.Parameters.AddWithValue("@accion", "Nuevo registro con la descripción --> " + txtDescripcion.Text);
                        cmd.Parameters.AddWithValue("@maquina", Environment.MachineName);
                        cmd.Parameters.AddWithValue("@nameusuario", Environment.UserName);
                        cmd.Parameters.AddWithValue("@fecha", DateTime.Now);
                        cmd.ExecuteNonQuery();
                        con.Close();

                        txtDescripcion.ReadOnly = true;
                        txtDescripcion.Enabled = false;
                        txtLargo.ReadOnly = true;
                        txtLargo.Enabled = false;
                        txtAncho.ReadOnly = true;
                        txtAncho.Enabled = false;
                        txtMagnitud.ReadOnly = true;
                        txtMagnitud.Enabled = false;
                        txtPrecio.ReadOnly = true;
                        txtPrecio.Enabled = false;
                        btnRegresar.Text = "HABILITAR";
                        txtDescripcion.Text = "";
                        txtLargo.Text = "";
                        txtAncho.Text = "";
                        txtMagnitud.Text = "";
                        txtPrecio.Text = "";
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
                    if (txtCodigo.Text != "" && txtDescripcion.Text != "" && txtLargo.Text == "" && txtAncho.Text != "" && txtMagnitud.Text != "" && txtPrecio.Text != "")
                    {
                        SqlConnection con = new SqlConnection();
                        con.ConnectionString = Conexion.conexion;
                        con.Open();
                        SqlCommand cmd = new SqlCommand();
                        cmd = new SqlCommand("EditarValorCeramico_ModuloCeramicoFundidoPernos", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@idceramico", txtCodigo.Text);
                        cmd.Parameters.AddWithValue("descripcion", txtDescripcion.Text);
                        cmd.Parameters.AddWithValue("@largo", txtLargo.Text);
                        cmd.Parameters.AddWithValue("@ancho", txtAncho.Text);
                        cmd.Parameters.AddWithValue("@magnitud", txtMagnitud.Text);
                        cmd.Parameters.AddWithValue("@precio", txtPrecio.Text);
                        cmd.Parameters.AddWithValue("@idespesorceramico", cbboEspesorCeramico.SelectedValue.ToString());
                        cmd.ExecuteNonQuery();
                        con.Close();

                        MessageBox.Show("Dato editado con exito", "Editar Valor", MessageBoxButtons.OK);
                        CargarDatos();

                        con.Open();
                        cmd = new SqlCommand("InsertarDatosTablaAuditora", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@idusuario", Program.IdUsuario);
                        cmd.Parameters.AddWithValue("@mantenimiento", "frmValoresCeramicos - Modulo Cerámico Fundido Pernos");
                        cmd.Parameters.AddWithValue("@accion", "Edición de un registro número --> " + txtCodigo.Text);
                        cmd.Parameters.AddWithValue("@maquina", Environment.MachineName);
                        cmd.Parameters.AddWithValue("@nameusuario", Environment.UserName);
                        cmd.Parameters.AddWithValue("@fecha", DateTime.Now);
                        cmd.ExecuteNonQuery();
                        con.Close();

                        txtDescripcion.ReadOnly = true;
                        txtDescripcion.Enabled = false;
                        txtLargo.ReadOnly = true;
                        txtLargo.Enabled = false;
                        txtAncho.ReadOnly = true;
                        txtAncho.Enabled = false;
                        txtMagnitud.ReadOnly = true;
                        txtMagnitud.Enabled = false;
                        txtPrecio.ReadOnly = true;
                        txtPrecio.Enabled = false;
                        btnRegresar.Text = "HABILITAR";
                        txtDescripcion.Text = "";
                        txtLargo.Text = "";
                        txtAncho.Text = "";
                        txtMagnitud.Text = "";
                        txtPrecio.Text = "";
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
                        cmd = new SqlCommand("EliminarValorCeramico_ModuloCeramicoFundidoPernos", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@idceramico", txtCodigo.Text);

                        cmd.ExecuteNonQuery();
                        con.Close();

                        MessageBox.Show("Dato eliminado con exito", "Eliminación Valor", MessageBoxButtons.OK);
                        CargarDatos();

                        con.Open();
                        cmd = new SqlCommand("InsertarDatosTablaAuditora", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@idusuario", Program.IdUsuario);
                        cmd.Parameters.AddWithValue("@mantenimiento", "frmValoresCeramicos - Modulo Cerámico Fundido Pernos");
                        cmd.Parameters.AddWithValue("@accion", "Eliminación de un registro número --> " + txtCodigo.Text);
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
    }
}
