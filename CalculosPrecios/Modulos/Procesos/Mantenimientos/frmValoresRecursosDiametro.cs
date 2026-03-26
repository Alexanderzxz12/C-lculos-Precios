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

namespace CálculosPrecios.Modulos.Procesos.Mantenimientos
{
    public partial class frmValoresRecursosDiametro : Form
    {
        public frmValoresRecursosDiametro()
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

        private void frmValoresRecursosDiametro_Load(object sender, EventArgs e)
        {
            CargarDiametros();
            CargarDatos();
        }

        public void CargarDiametros()
        {
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand comando = new SqlCommand("SELECT IdDiametrosAlambre, Descripcion, DescripcionEspecifica FROM MallasAcero_DiametroAlambre WHERE Estado = 1", con);
            SqlDataAdapter data = new SqlDataAdapter(comando);
            DataTable dt = new DataTable();
            data.Fill(dt);
            cboDiametro.DisplayMember = "Descripcion";
            cboDiametro.ValueMember = "IdDiametrosAlambre";
            DataRow row = dt.Rows[0];
            lblDescripcionDiametro.Text = System.Convert.ToString(row["DescripcionEspecifica"]);
            cboDiametro.DataSource = dt;
        }

        private void cboDiametro_SelectionChangeCommitted(object sender, EventArgs e)
        {
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand comando = new SqlCommand("SELECT IdDiametrosAlambre, Descripcion, DescripcionEspecifica FROM MallasAcero_DiametroAlambre WHERE Estado = 1 AND IdDiametrosAlambre = @id  ORDER BY ValorOrden", con);
            comando.Parameters.AddWithValue("@id", System.Convert.ToString(cboDiametro.SelectedValue));
            SqlDataAdapter data = new SqlDataAdapter(comando);
            DataTable dt = new DataTable();
            data.Fill(dt);

            if (dt.Rows.Count > 0)
            {
                DataRow row = dt.Rows[0];
                lblDescripcionDiametro.Text = System.Convert.ToString(row["DescripcionEspecifica"]);
            }
        }

        public void CargarDatos()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdRecursosDiametro AS [CÓDIGO], D.IdDiametrosAlambre, D.Descripcion AS [DIÁMETRO], RD.CampoM2 AS [CAMPO M2], RD.CampoLargoDeformado AS [LARGO DEFORMADO], RD.CampoFactorDeformacion AS [FACTOR DEFORMACIÓN], RD.CampoSetUpTejido AS[SetUp Tejido], RD.CampoM2TejidoXHoraTrabajo AS[M2 TEJIDO X HORA TRABAJO] FROM MallasAcero_RecursosDiametro RD INNER JOIN MallasAcero_DiametroAlambre D ON D.IdDiametrosAlambre = RD.IdDiametro WHERE RD.Estado = 1", con);
            da.Fill(dt);
            datalistado.DataSource = dt;
            con.Close();

            datalistado.Columns[0].Width = 76;
            datalistado.Columns[1].Visible = false;
            datalistado.Columns[2].Width = 76;
            datalistado.Columns[3].Width = 80;
            datalistado.Columns[4].Width = 100;
            datalistado.Columns[5].Width = 110;
            datalistado.Columns[6].Width = 100;
            datalistado.Columns[7].Width = 110;
        }

        private void datalistado_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            txtCodigo.Text = datalistado.SelectedCells[0].Value.ToString();
            cboDiametro.SelectedValue = datalistado.SelectedCells[1].Value.ToString();
            txtCampoM2.Text = datalistado.SelectedCells[3].Value.ToString();
            txtLargoDeformado.Text = datalistado.SelectedCells[4].Value.ToString();
            txtFactorDeformacion.Text = datalistado.SelectedCells[5].Value.ToString();
            txtSetupTejido.Text = datalistado.SelectedCells[6].Value.ToString();
            txtM2TejidoHoraHombre.Text = datalistado.SelectedCells[7].Value.ToString();
        }

        private void btnRegresar_Click(object sender, EventArgs e)
        {
            if (btnRegresar.Text == "HABILITAR")
            {
                txtFactorDeformacion.ReadOnly = false;
                txtFactorDeformacion.Enabled = true;
                txtCampoM2.ReadOnly = false;
                txtCampoM2.Enabled = true;
                txtLargoDeformado.ReadOnly = false;
                txtLargoDeformado.Enabled = true;
                txtSetupTejido.ReadOnly = false;
                txtSetupTejido.Enabled = true;
                txtM2TejidoHoraHombre.ReadOnly = false;
                txtM2TejidoHoraHombre.Enabled = true;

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
                txtFactorDeformacion.ReadOnly = true;
                txtFactorDeformacion.Enabled = false;
                txtCampoM2.ReadOnly = true;
                txtCampoM2.Enabled = false;
                txtLargoDeformado.ReadOnly = true;
                txtLargoDeformado.Enabled = false;
                txtSetupTejido.ReadOnly = true;
                txtSetupTejido.Enabled = false;
                txtM2TejidoHoraHombre.ReadOnly = true;
                txtM2TejidoHoraHombre.Enabled = false;
                btnGuardar.Visible = false;
                btnModificar.Visible = false;
                txtFactorDeformacion.Text = "";
                txtCampoM2.Text = "";
                txtLargoDeformado.Text = "";
                txtSetupTejido.Text = "";
                txtM2TejidoHoraHombre.Text = "";
                txtCodigo.Text = "";

                btnRegresar.Text = "HABILITAR";
            }
        }

        private void btnGuardar_Click(object sender, EventArgs e)
        {
            //try
            //{
            //    DialogResult boton = MessageBox.Show("¿Realmente desea guardar este dato?", "Agregar Dato", MessageBoxButtons.OKCancel);
            //    if (boton == DialogResult.OK)
            //    {
            //        if (txtCodigo.Text == "")
            //        {
            //            SqlConnection con = new SqlConnection();
            //            con.ConnectionString = Conexion.conexion;
            //            con.Open();
            //            SqlCommand cmd = new SqlCommand();
            //            cmd = new SqlCommand("InsertarValorRecursosDiametroAlambre", con);
            //            cmd.CommandType = CommandType.StoredProcedure;

            //            cmd.Parameters.AddWithValue("@descripcion", txtDescripcion.Text);
            //            cmd.Parameters.AddWithValue("@descripcionEspecifica", cboDescripcionEspecifica.Text);
            //            cmd.Parameters.AddWithValue("@precio", txtPrecio.Text);
            //            cmd.Parameters.AddWithValue("@ratio", txtRatio.Text);
            //            cmd.Parameters.AddWithValue("@area", txtArea.Text);
            //            cmd.Parameters.AddWithValue("@idusuario", Program.IdUsuario);
            //            cmd.Parameters.AddWithValue("@fecha", DateTime.Now);
            //            cmd.Parameters.AddWithValue("@maquina", Environment.MachineName);
            //            cmd.Parameters.AddWithValue("@accion", "Nuevo Registro");
            //            cmd.ExecuteNonQuery();
            //            con.Close();

            //            MessageBox.Show("Dato ingresado con exito", "Agregar Valor", MessageBoxButtons.OK);
            //            CargarDatos();

            //            con.Open();
            //            cmd = new SqlCommand("InsertarDatosTablaAuditora", con);
            //            cmd.CommandType = CommandType.StoredProcedure;

            //            cmd.Parameters.AddWithValue("@idusuario", Program.IdUsuario);
            //            cmd.Parameters.AddWithValue("@mantenimiento", "frmValorDiametroAlambre");
            //            cmd.Parameters.AddWithValue("@accion", "Nuevo Registro");
            //            cmd.Parameters.AddWithValue("@maquina", Environment.MachineName);
            //            cmd.Parameters.AddWithValue("@nameusuario", Environment.UserName);
            //            cmd.Parameters.AddWithValue("@fecha", DateTime.Now);
            //            cmd.ExecuteNonQuery();
            //            con.Close();

            //            txtFactorDeformacion.ReadOnly = true;
            //            txtFactorDeformacion.Enabled = false;
            //            txtCampoM2.ReadOnly = true;
            //            txtCampoM2.Enabled = false;
            //            txtLargoDeformado.ReadOnly = true;
            //            txtLargoDeformado.Enabled = false;
            //            txtSetupTejido.ReadOnly = true;
            //            txtSetupTejido.Enabled = false;
            //            txtM2TejidoHoraHombre.ReadOnly = true;
            //            txtM2TejidoHoraHombre.Enabled = false;
            //            btnGuardar.Visible = false;
            //            btnModificar.Visible = false;
            //            txtFactorDeformacion.Text = "";
            //            txtCampoM2.Text = "";
            //            txtLargoDeformado.Text = "";
            //            txtSetupTejido.Text = "";
            //            txtM2TejidoHoraHombre.Text = "";
            //            txtCodigo.Text = "";

            //            btnRegresar.Text = "HABILITAR";
            //        }
            //        else
            //        {
            //            MessageBox.Show("Porfavor ingrese un dato valido para poder registrar", "Agregar Valor", MessageBoxButtons.OK);
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message);
            //}
        }
    }
}
