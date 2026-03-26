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
    public partial class frmTablaCalculosDiametroSinPliegue : Form
    {
        public frmTablaCalculosDiametroSinPliegue()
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

        private void frmTablaCalculosDiametroSinPliegue_Load(object sender, EventArgs e)
        {
            CargarDiametros();
            CargarDatos();
        }

        public void CargarDiametros()
        {
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand comando = new SqlCommand("SELECT IdDiametroAlambre, Descripcion FROM MallasTermofundidasHflex_DiametroAlambre WHERE Estado = 1", con);
            SqlDataAdapter data = new SqlDataAdapter(comando);
            DataTable dt = new DataTable();
            data.Fill(dt);
            cboDiametro.DisplayMember = "Descripcion";
            cboDiametro.ValueMember = "IdDiametroAlambre";
            cboDiametro.DataSource = dt;
        }

        public void CargarDatos()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdTablaCalculosHorasHombre AS [CÓDIGO], DIA.Descripcion AS [VALOR], DIA.IdDiametroAlambre, CalibrarEncabezadora AS [CALIBRAR ENCABEZADO], Encabezado AS [ENCABEZADO], CorteVarilla AS [CORTE VARILLA], Fundicion AS [FUNDICIÓN], Limpieza AS [LIMPIEZA] FROM MallasTermofundidasHflex_TablaCalculoHoraHombresSinPliegues TABLA INNER JOIN MallasTermofundidasHflex_DiametroAlambre DIA ON DIA.IdDiametroAlambre = TABLA.IdDiametro", con);
            da.Fill(dt);
            datalistado.DataSource = dt;
            con.Close();

            datalistado.Columns[0].Width = 76;
            datalistado.Columns[1].Width = 90;
            datalistado.Columns[2].Visible = false;
            datalistado.Columns[3].Width = 120;
            datalistado.Columns[4].Width = 100;
            datalistado.Columns[5].Width = 110;
            datalistado.Columns[6].Width = 110;
            datalistado.Columns[7].Width = 110;
        }

        private void datalistado_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            txtCodigo.Text = datalistado.SelectedCells[0].Value.ToString();
            cboDiametro.SelectedValue = datalistado.SelectedCells[2].Value.ToString();
            txtCaliEncabezado.Text = datalistado.SelectedCells[3].Value.ToString();
            txtEncabezado.Text = datalistado.SelectedCells[4].Value.ToString();
            txtCortevarilla.Text = datalistado.SelectedCells[5].Value.ToString();
        }

        private void btnRegresar_Click(object sender, EventArgs e)
        {
            if (btnRegresar.Text == "HABILITAR")
            {
                txtCaliEncabezado.ReadOnly = false;
                txtCaliEncabezado.Enabled = true;
                txtEncabezado.ReadOnly = false;
                txtEncabezado.Enabled = true;
                txtCortevarilla.ReadOnly = false;
                txtCortevarilla.Enabled = true;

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
                txtCaliEncabezado.ReadOnly = true;
                txtCaliEncabezado.Enabled = false;
                txtEncabezado.ReadOnly = true;
                txtEncabezado.Enabled = false;
                txtCortevarilla.ReadOnly = true;
                txtCortevarilla.Enabled = false;
                btnRegresar.Text = "HABILITAR";
                txtCaliEncabezado.Text = "";
                txtEncabezado.Text = "";
                txtCortevarilla.Text = "";
                txtCodigo.Text = "";

                btnGuardar.Visible = false;
                btnModificar.Visible = false;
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
                        cmd = new SqlCommand("InsertarValorTablaCalculosHH_HflexSinPliegue", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("iddiametro", cboDiametro.SelectedValue.ToString());

                        if (txtCaliEncabezado.Text == "")
                        {
                            cmd.Parameters.AddWithValue("@calibrarencabezado", "NO");
                        }
                        else
                        {
                            cmd.Parameters.AddWithValue("@calibrarencabezado", txtCaliEncabezado.Text);
                        }

                        if (txtCaliEncabezado.Text == "")
                        {
                            cmd.Parameters.AddWithValue("@pencabezado", "NO");
                        }
                        else
                        {
                            cmd.Parameters.AddWithValue("@pencabezado", txtEncabezado.Text);
                        }

                        cmd.Parameters.AddWithValue("@cortevarilla", txtCortevarilla.Text);
                        cmd.Parameters.AddWithValue("@fundicion", "NO");
                        cmd.Parameters.AddWithValue("@limpieza", "NO");

                        cmd.Parameters.AddWithValue("@idusuario", Program.IdUsuario);
                        cmd.Parameters.AddWithValue("@fecha", DateTime.Now);
                        cmd.Parameters.AddWithValue("@maquina", Environment.MachineName);
                        cmd.Parameters.AddWithValue("@accion", "NUEVO REGISTRO");

                        cmd.ExecuteNonQuery();
                        con.Close();

                        MessageBox.Show("Dato ingresado con exito", "Agregar Valor", MessageBoxButtons.OK);
                        CargarDatos();

                        con.Open();
                        cmd = new SqlCommand("InsertarDatosTablaAuditora", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("@idusuario", Program.IdUsuario);
                        cmd.Parameters.AddWithValue("@mantenimiento", "frmTablaCalculosDiametrosSinPliegues");
                        cmd.Parameters.AddWithValue("@accion", "Nuevo Registro");
                        cmd.Parameters.AddWithValue("@maquina", Environment.MachineName);
                        cmd.Parameters.AddWithValue("@nameusuario", Environment.UserName);
                        cmd.Parameters.AddWithValue("@fecha", DateTime.Now);
                        cmd.ExecuteNonQuery();
                        con.Close();

                        txtCaliEncabezado.ReadOnly = true;
                        txtCaliEncabezado.Enabled = false;
                        txtEncabezado.ReadOnly = true;
                        txtEncabezado.Enabled = false;
                        txtCortevarilla.ReadOnly = true;
                        txtCortevarilla.Enabled = false;
                        btnRegresar.Text = "HABILITAR";
                        txtCaliEncabezado.Text = "";
                        txtEncabezado.Text = "";
                        txtCortevarilla.Text = "";
                        txtCodigo.Text = "";

                        btnGuardar.Visible = false;
                        btnModificar.Visible = false;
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
    }
}
