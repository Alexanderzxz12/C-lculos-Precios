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
    public partial class frmTablaCalculosDiametros : Form
    {
        public frmTablaCalculosDiametros()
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

        private void frmTablaCalculosDiametros_Load(object sender, EventArgs e)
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
            da = new SqlDataAdapter("SELECT IdTablaCalculosHorasHombre AS [CÓDIGO], DIA.Descripcion AS [VALOR], DIA.IdDiametroAlambre, CalibrarEncabezadora AS [CALIBRAR ENCABEZADO], Encabezado AS [ENCABEZADO], CorteVarilla AS [CORTE VARILLA], PrensadoBocina AS [PRENSADO BOCINA], Fundicion AS [FUNDICIÓN], CorteMalla AS [CORTE MALLA], FundicionTraslape AS [FUNDICIÓN TRASLAPE], Plegado AS [PLEGADO], Limpieza AS [LIMPIEZA], SegundosMetrosEncabezado AS [S. METRO ENCABEZADO] FROM MallasTermofundidasHflex_TablaCalculoHorasHombre TABLA INNER JOIN MallasTermofundidasHflex_DiametroAlambre DIA ON DIA.IdDiametroAlambre = TABLA.IdDiametro", con);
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
            datalistado.Columns[8].Width = 110;
            datalistado.Columns[9].Width = 110;
            datalistado.Columns[10].Width = 110;
            datalistado.Columns[11].Width = 110;
            datalistado.Columns[12].Width = 110;
        }

        private void datalistado_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            txtCodigo.Text = datalistado.SelectedCells[0].Value.ToString();
            cboDiametro.SelectedValue = datalistado.SelectedCells[2].Value.ToString();
            txtCaliEncabezado.Text = datalistado.SelectedCells[3].Value.ToString();
            txtEncabezado.Text = datalistado.SelectedCells[4].Value.ToString();
            txtCortevarilla.Text = datalistado.SelectedCells[5].Value.ToString();
            txtCorteMalla.Text = datalistado.SelectedCells[8].Value.ToString();
            txtFundicionTraslae.Text = datalistado.SelectedCells[9].Value.ToString();
            txtPlegado.Text = datalistado.SelectedCells[10].Value.ToString();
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
                txtCorteMalla.ReadOnly = false;
                txtCorteMalla.Enabled = true;
                txtFundicionTraslae.ReadOnly = false;
                txtFundicionTraslae.Enabled = true;
                txtPlegado.ReadOnly = false;
                txtPlegado.Enabled = true;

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
                txtCorteMalla.ReadOnly = true;
                txtCorteMalla.Enabled = false;
                txtFundicionTraslae.ReadOnly = true;
                txtFundicionTraslae.Enabled = false;
                txtPlegado.ReadOnly = true;
                txtPlegado.Enabled = false;
                btnRegresar.Text = "HABILITAR";
                txtCaliEncabezado.Text = "";
                txtEncabezado.Text = "";
                txtCortevarilla.Text = "";
                txtCorteMalla.Text = "";
                txtFundicionTraslae.Text = "";
                txtPlegado.Text = "";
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
                        cmd = new SqlCommand("InsertarValorTablaCalculosHH_HflexPliegue", con);
                        cmd.CommandType = CommandType.StoredProcedure;

                        cmd.Parameters.AddWithValue("iddiametro", cboDiametro.SelectedValue.ToString());

                        if(txtCaliEncabezado.Text == "")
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
                        cmd.Parameters.AddWithValue("@prensadobocina", "1");
                        cmd.Parameters.AddWithValue("@fundicion", "NO");
                        cmd.Parameters.AddWithValue("@cortemalla", txtCorteMalla.Text);
                        cmd.Parameters.AddWithValue("@fundiciontraslape", txtFundicionTraslae.Text);
                        cmd.Parameters.AddWithValue("@plegado", txtPlegado.Text);
                        cmd.Parameters.AddWithValue("@limpieza", "NO");
                        cmd.Parameters.AddWithValue("@segundometrosencabezado", "NO");
                        cmd.Parameters.AddWithValue("@resultadofinal", "NO");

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
                        cmd.Parameters.AddWithValue("@mantenimiento", "frmTablaCalculosDiametros");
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
                        txtCorteMalla.ReadOnly = true;
                        txtCorteMalla.Enabled = false;
                        txtFundicionTraslae.ReadOnly = true;
                        txtFundicionTraslae.Enabled = false;
                        txtPlegado.ReadOnly = true;
                        txtPlegado.Enabled = false;
                        btnRegresar.Text = "HABILITAR";
                        txtCaliEncabezado.Text = "";
                        txtEncabezado.Text = "";
                        txtCortevarilla.Text = "";
                        txtCorteMalla.Text = "";
                        txtFundicionTraslae.Text = "";
                        txtPlegado.Text = "";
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

        private void btnModificar_Click(object sender, EventArgs e)
        {
            //try
            //{
            //    DialogResult boton = MessageBox.Show("¿Realmente deseae Reemplazar este dato?", "Editar Dato", MessageBoxButtons.OKCancel);
            //    if (boton == DialogResult.OK)
            //    {
            //        if (txtCortevarilla.Text != "" || txtCorteMalla.Text != "" || txtFundicionTraslae.Text != "")
            //        {
            //            SqlConnection con = new SqlConnection();
            //            con.ConnectionString = Conexion.conexion;
            //            con.Open();
            //            SqlCommand cmd = new SqlCommand();
            //            cmd = new SqlCommand("EditarValorTablaCalculosHH_HflexPliegue", con);
            //            cmd.CommandType = CommandType.StoredProcedure;

            //            cmd.Parameters.AddWithValue("idtabla", txtCodigo.Text);
            //            cmd.Parameters.AddWithValue("iddiametro", cboDiametro.SelectedValue.ToString());

            //            if (txtCaliEncabezado.Text == "")
            //            {
            //                cmd.Parameters.AddWithValue("@calibrarencabezado", "NO");
            //            }
            //            else
            //            {
            //                cmd.Parameters.AddWithValue("@calibrarencabezado", txtCaliEncabezado.Text);
            //            }

            //            if (txtCaliEncabezado.Text == "")
            //            {
            //                cmd.Parameters.AddWithValue("@pencabezado", "NO");
            //            }
            //            else
            //            {
            //                cmd.Parameters.AddWithValue("@pencabezado", txtEncabezado.Text);
            //            }

            //            cmd.Parameters.AddWithValue("@cortevarilla", txtCortevarilla.Text);
            //            cmd.Parameters.AddWithValue("@prensadobocina", "1");
            //            cmd.Parameters.AddWithValue("@fundicion", "NO");
            //            cmd.Parameters.AddWithValue("@cortemalla", txtCorteMalla.Text);
            //            cmd.Parameters.AddWithValue("@fundiciontraslape", txtFundicionTraslae.Text);
            //            cmd.Parameters.AddWithValue("@plegado", txtPlegado.Text);
            //            cmd.Parameters.AddWithValue("@limpieza", "NO");
            //            cmd.Parameters.AddWithValue("@segundometrosencabezado", "NO");
            //            cmd.Parameters.AddWithValue("@resultadofinal", "NO");

            //            cmd.Parameters.AddWithValue("@idusuario", Program.IdUsuario);
            //            cmd.Parameters.AddWithValue("@fecha", DateTime.Now);
            //            cmd.Parameters.AddWithValue("@maquina", Environment.MachineName);
            //            cmd.Parameters.AddWithValue("@accion", "Editar Registro");
            //            cmd.ExecuteNonQuery();
            //            con.Close();

            //            MessageBox.Show("Dato Editado con exito", "Editar Valor", MessageBoxButtons.OK);
            //            CargarDatos();

            //            con.Open();
            //            cmd = new SqlCommand("InsertarDatosTablaAuditora", con);
            //            cmd.CommandType = CommandType.StoredProcedure;

            //            cmd.Parameters.AddWithValue("@idusuario", Program.IdUsuario);
            //            cmd.Parameters.AddWithValue("@mantenimiento", "frmValoresRecursosDiametro");
            //            cmd.Parameters.AddWithValue("@accion", "Editar Registro");
            //            cmd.Parameters.AddWithValue("@maquina", Environment.MachineName);
            //            cmd.Parameters.AddWithValue("@nameusuario", Environment.UserName);
            //            cmd.Parameters.AddWithValue("@fecha", DateTime.Now);
            //            cmd.ExecuteNonQuery();
            //            con.Close();

            //            txtCaliEncabezado.ReadOnly = true;
            //            txtCaliEncabezado.Enabled = false;
            //            txtEncabezado.ReadOnly = true;
            //            txtEncabezado.Enabled = false;
            //            txtCortevarilla.ReadOnly = true;
            //            txtCortevarilla.Enabled = false;
            //            txtCorteMalla.ReadOnly = true;
            //            txtCorteMalla.Enabled = false;
            //            txtFundicionTraslae.ReadOnly = true;
            //            txtFundicionTraslae.Enabled = false;
            //            txtPlegado.ReadOnly = true;
            //            txtPlegado.Enabled = false;
            //            btnRegresar.Text = "HABILITAR";
            //            txtCaliEncabezado.Text = "";
            //            txtEncabezado.Text = "";
            //            txtCortevarilla.Text = "";
            //            txtCorteMalla.Text = "";
            //            txtFundicionTraslae.Text = "";
            //            txtPlegado.Text = "";
            //            txtCodigo.Text = "";

            //            btnGuardar.Visible = false;
            //            btnModificar.Visible = false;
            //        }
            //        else
            //        {
            //            MessageBox.Show("Porfavor seleccione un registro valido para poder Editarlo", "Editar Dato", MessageBoxButtons.OK);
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
