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

namespace CálculosPrecios.Modulos.Procesos.MantenimientosSHflex
{
    public partial class frmValoresDiametroAlambre : Form
    {
        public frmValoresDiametroAlambre()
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

        private void frmValoresDiametroAlambre_Load(object sender, EventArgs e)
        {
            CargarDescripcionEspecifica();
            CargarDatos();
        }

        public void CargarDescripcionEspecifica()
        {
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand comando = new SqlCommand("SELECT IdDescripcionEspecifica, Descripcion FROM MallasCostoSflex_DescripcionEspecifica WHERE Estado = 1", con);
            SqlDataAdapter data = new SqlDataAdapter(comando);
            DataTable dt = new DataTable();
            data.Fill(dt);
            cboDescripcionEspecifica.DisplayMember = "Descripcion";
            cboDescripcionEspecifica.ValueMember = "IdDescripcionEspecifica";
            cboDescripcionEspecifica.DataSource = dt;
        }

        public void CargarDatos()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdDiametroAlambre AS CODIGO, Descripcion AS VALOR, DescripcionEs AS DESCRIPCIÓNN,Peso AS PESO, Costo AS COSTO,FechaRegistro AS [FECHA DE INGRESO] FROM MallasCostoSflex_DiametroAlambre WHERE Estado = 1", con);
            da.Fill(dt);
            datalistado.DataSource = dt;
            con.Close();

            datalistado.Columns[0].Width = 76;
            datalistado.Columns[1].Width = 76;
            datalistado.Columns[2].Width = 220;
            datalistado.Columns[3].Width = 76;
            datalistado.Columns[4].Width = 76;
        }

        private void datalistado_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            txtCodigo.Text = datalistado.SelectedCells[0].Value.ToString();
            txtValor.Text = datalistado.SelectedCells[1].Value.ToString();
            cboDescripcionEspecifica.Text = datalistado.SelectedCells[2].Value.ToString();
            txtPeso.Text = datalistado.SelectedCells[3].Value.ToString();
            txtPrecio.Text = datalistado.SelectedCells[4].Value.ToString();
        }

        private void btnRegresar_Click(object sender, EventArgs e)
        {
            if (btnRegresar.Text == "HABILITAR")
            {
                txtValor.ReadOnly = false;
                txtValor.Enabled = true;
                txtPeso.ReadOnly = false;
                txtPeso.Enabled = true;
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
                txtValor.ReadOnly = true;
                txtValor.Enabled = false;
                txtPeso.ReadOnly = true;
                txtPeso.Enabled = false;
                txtPrecio.ReadOnly = true;
                txtPrecio.Enabled = false;

                btnGuardar.Visible = false;
                btnModificar.Visible = false;
                txtPeso.Text = "";
                txtPrecio.Text = "";
                txtValor.Text = "";
                txtCodigo.Text = "";

                btnRegresar.Text = "HABILITAR";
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
                        con.ConnectionString = Conexion.conexion;
                        con.Open();
                        SqlCommand cmd = new SqlCommand();
                        cmd = new SqlCommand("EditarValorDiametroAlambre_SFlex", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@id", txtCodigo.Text);
                        cmd.Parameters.AddWithValue("@valor", txtValor.Text);
                        cmd.Parameters.AddWithValue("@peso", txtPeso.Text);
                        cmd.Parameters.AddWithValue("@precio", txtPrecio.Text);
                        cmd.Parameters.AddWithValue("@descripcion", cboDescripcionEspecifica.Text);
                        cmd.Parameters.AddWithValue("@accion", "Editar Registro");
                        cmd.ExecuteNonQuery();
                        con.Close();

                        MessageBox.Show("Dato Editado con exito", "Editar Valor", MessageBoxButtons.OK);
                        CargarDatos();

                        con.Open();
                        cmd = new SqlCommand("InsertarDatosTablaAuditora", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@idusuario", Program.IdUsuario);
                        cmd.Parameters.AddWithValue("@mantenimiento", "frmValoresDiametroAlambre");
                        cmd.Parameters.AddWithValue("@accion", "Editar Registro");
                        cmd.Parameters.AddWithValue("@maquina", Environment.MachineName);
                        cmd.Parameters.AddWithValue("@nameusuario", Environment.UserName);
                        cmd.Parameters.AddWithValue("@fecha", DateTime.Now);
                        cmd.ExecuteNonQuery();
                        con.Close();

                        txtValor.ReadOnly = true;
                        txtValor.Enabled = false;
                        txtPeso.ReadOnly = true;
                        txtPeso.Enabled = false;
                        txtPrecio.ReadOnly = true;
                        txtPrecio.Enabled = false;

                        btnGuardar.Visible = false;
                        btnModificar.Visible = false;
                        txtPeso.Text = "";
                        txtPrecio.Text = "";
                        txtValor.Text = "";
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

        private void btnGuardar_Click(object sender, EventArgs e)
        {

        }
    }
}
