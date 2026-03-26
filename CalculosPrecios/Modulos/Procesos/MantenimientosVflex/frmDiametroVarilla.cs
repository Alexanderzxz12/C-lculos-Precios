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

namespace CálculosPrecios.Modulos.Procesos.MantenimientosVflex
{
    public partial class frmDiametroVarilla : Form
    {
        public frmDiametroVarilla()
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

        private void frmDiametroVarilla_Load(object sender, EventArgs e)
        {
            CargarDiametro();
            CargarDatos();
        }

        public void CargarDiametro()
        {
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand comando = new SqlCommand("SELECT IdDiametroAlambre, Descripcion FROM MallasTermofundidosVflex_DiametroAlambre WHERE Estado = 1", con);
            SqlDataAdapter data = new SqlDataAdapter(comando);
            DataTable dt = new DataTable();
            data.Fill(dt);
            cboDiametroAlambre.DisplayMember = "Descripcion";
            cboDiametroAlambre.ValueMember = "IdDiametroAlambre";
            cboDiametroAlambre.DataSource = dt;
        }

        public void CargarDatos()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdDiametroVarilla AS [CÓDIGO], DA.IdDiametroAlambre, DA.Descripcion AS [DIÁMETRO ALAMBRE], DiametroVarilla AS [DIÁMETRO VARILLA], DiametroCueda AS [DIÁMETRO CUERDA], CostoCuerdas AS [COSTO CUERDA P.]  FROM MallasTermofundidosVflex_DiametroVarillas DV INNER JOIN MallasTermofundidosVflex_DiametroAlambre DA ON DA.IdDiametroAlambre = DV.IdDiametroAlambre WHERE DV.Estado = 1", con);
            da.Fill(dt);
            datalistado.DataSource = dt;
            con.Close();

            datalistado.Columns[0].Width = 80;
            datalistado.Columns[1].Visible = false;
            datalistado.Columns[2].Width = 130;
            datalistado.Columns[3].Width = 130;
            datalistado.Columns[4].Width = 130;
            datalistado.Columns[5].Width = 130;
        }

        private void datalistado_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            txtCodigo.Text = datalistado.SelectedCells[0].Value.ToString();
            cboDiametroAlambre.SelectedValue = datalistado.SelectedCells[1].Value.ToString();
            txtDiametroVarilla.Text = datalistado.SelectedCells[3].Value.ToString();
            txtDiametrouerdas.Text = datalistado.SelectedCells[4].Value.ToString();
            txtCostoCuerdaPoliuretano.Text = datalistado.SelectedCells[5].Value.ToString();
        }

        private void btnRegresar_Click(object sender, EventArgs e)
        {
            if (btnRegresar.Text == "HABILITAR")
            {
                txtDiametroVarilla.ReadOnly = false;
                txtDiametroVarilla.Enabled = true;
                txtDiametrouerdas.ReadOnly = false;
                txtDiametrouerdas.Enabled = true;
                txtCostoCuerdaPoliuretano.ReadOnly = false;
                txtCostoCuerdaPoliuretano.Enabled = true;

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
                txtDiametroVarilla.ReadOnly = true;
                txtDiametroVarilla.Enabled = false;
                txtDiametrouerdas.ReadOnly = true;
                txtDiametrouerdas.Enabled = false;
                txtCostoCuerdaPoliuretano.ReadOnly = true;
                txtCostoCuerdaPoliuretano.Enabled = false;
                btnGuardar.Visible = false;
                btnModificar.Visible = false;
                txtDiametroVarilla.Text = "";
                txtDiametrouerdas.Text = "";
                txtCostoCuerdaPoliuretano.Text = "";
                txtCodigo.Text = "";

                btnRegresar.Text = "HABILITAR";
            }
        }

        private void btnGuardar_Click(object sender, EventArgs e)
        {
            try
            {
                DialogResult boton = MessageBox.Show("¿Realmente deseae Guardar este dato?", "Agregar Dato", MessageBoxButtons.OKCancel);
                if (boton == DialogResult.OK)
                {
                    if (txtCodigo.Text == "")
                    {
                        SqlConnection con = new SqlConnection();
                        con.ConnectionString = Conexion.conexion;
                        con.Open();
                        SqlCommand cmd = new SqlCommand();
                        cmd = new SqlCommand("InsertarDiametroVarilla_Vflex", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@iddiametro", cboDiametroAlambre.SelectedValue.ToString());
                        cmd.Parameters.AddWithValue("@varilla", txtDiametroVarilla.Text);
                        cmd.Parameters.AddWithValue("@diametrocuerda", txtDiametrouerdas.Text);
                        cmd.Parameters.AddWithValue("@costocuerdapoliuretano", txtCostoCuerdaPoliuretano.Text);
                        cmd.ExecuteNonQuery();
                        con.Close();

                        MessageBox.Show("Dato ingresado con exito", "Agregar Valor", MessageBoxButtons.OK);
                        CargarDatos();

                        con.Open();
                        cmd = new SqlCommand("InsertarDatosTablaAuditora", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@idusuario", Program.IdUsuario);
                        cmd.Parameters.AddWithValue("@mantenimiento", "frmDiametroVarilla");
                        cmd.Parameters.AddWithValue("@accion", "Nuevo Registro");
                        cmd.Parameters.AddWithValue("@maquina", Environment.MachineName);
                        cmd.Parameters.AddWithValue("@nameusuario", Environment.UserName);
                        cmd.Parameters.AddWithValue("@fecha", DateTime.Now);
                        cmd.ExecuteNonQuery();
                        con.Close();

                        txtDiametroVarilla.ReadOnly = true;
                        txtDiametroVarilla.Enabled = false;
                        txtDiametrouerdas.ReadOnly = true;
                        txtDiametrouerdas.Enabled = false;
                        txtCostoCuerdaPoliuretano.ReadOnly = true;
                        txtCostoCuerdaPoliuretano.Enabled = false;
                        btnGuardar.Visible = false;
                        btnModificar.Visible = false;
                        txtDiametroVarilla.Text = "";
                        txtDiametrouerdas.Text = "";
                        txtCostoCuerdaPoliuretano.Text = "";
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
                        con.ConnectionString = Conexion.conexion;
                        con.Open();
                        SqlCommand cmd = new SqlCommand();
                        cmd = new SqlCommand("EditarDiametroVarilla_Vflex", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@id", txtCodigo.Text);
                        cmd.Parameters.AddWithValue("@iddiametro", cboDiametroAlambre.SelectedValue.ToString());
                        cmd.Parameters.AddWithValue("@varilla", txtDiametroVarilla.Text);
                        cmd.Parameters.AddWithValue("@diametrocuerda", txtDiametrouerdas.Text);
                        cmd.Parameters.AddWithValue("@costocuerdapoliuretano", txtCostoCuerdaPoliuretano.Text);
                        cmd.ExecuteNonQuery();
                        con.Close();

                        MessageBox.Show("Dato Editado con exito", "Editar Valor", MessageBoxButtons.OK);
                        CargarDatos();

                        con.Open();
                        cmd = new SqlCommand("InsertarDatosTablaAuditora", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@idusuario", Program.IdUsuario);
                        cmd.Parameters.AddWithValue("@mantenimiento", "frmDiametroVarilla");
                        cmd.Parameters.AddWithValue("@accion", "Editar Registro");
                        cmd.Parameters.AddWithValue("@maquina", Environment.MachineName);
                        cmd.Parameters.AddWithValue("@nameusuario", Environment.UserName);
                        cmd.Parameters.AddWithValue("@fecha", DateTime.Now);
                        cmd.ExecuteNonQuery();
                        con.Close();

                        txtDiametroVarilla.ReadOnly = true;
                        txtDiametroVarilla.Enabled = false;
                        txtDiametrouerdas.ReadOnly = true;
                        txtDiametrouerdas.Enabled = false;
                        txtCostoCuerdaPoliuretano.ReadOnly = true;
                        txtCostoCuerdaPoliuretano.Enabled = false;
                        btnGuardar.Visible = false;
                        btnModificar.Visible = false;
                        txtDiametroVarilla.Text = "";
                        txtDiametrouerdas.Text = "";
                        txtCostoCuerdaPoliuretano.Text = "";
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

        private void txtDiametroVarilla_KeyPress(object sender, KeyPressEventArgs e)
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
