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

namespace CálculosPrecios.Modulos.Procesos
{
    public partial class ModuloCeramicoFundidoDetalles : Form
    {
        public ModuloCeramicoFundidoDetalles()
        {
            InitializeComponent();
        }

        //ACCIONES DE MOVIMEINTO Y OTROS DETALLES DEL FORMULATIO--------------------------------------------
        //Drag Form
        [DllImport("user32.DLL", EntryPoint = "ReleaseCapture")]
        private extern static void ReleaseCapture();

        [DllImport("user32.DLL", EntryPoint = "SendMessage")]
        private extern static void SendMessage(System.IntPtr hWnd, int wMsg, int wParam, int LParam);

        private void panelMovimientoFrm_MouseDown(object sender, MouseEventArgs e)
        {
            ReleaseCapture();
            SendMessage(this.Handle, 0x112, 0xf012, 0);
        }

        private void btnCerrarDetalles_Click(object sender, EventArgs e)
        {
            Close();
        }
        //--------------------------------------------------------------------------------------------------

        //CARGA INICIAL Y PRINCIPAL DEL FORMUALTIO----------------------------------------------------------
        private void ModuloCeramicoFundidoDetalles_Load(object sender, EventArgs e)
        {
            if(lblTituloIdentificador.Text == "H.H. CORTE CERÁMICO:")
            {
                CargarTablaCorteCeramico();
            }
            else if (lblTituloIdentificador.Text == "H.H. LIMPIEZA CERÁMICO:")
            {
                CargarTablaLimpiezaCeramico();
            }
            else if (lblTituloIdentificador.Text == "H.H. ACABADO:")
            {
                CargarTablaAcabados();
            }
        }
        //------------------------------------------------------------------------------------------------


        public void CargarTablaCorteCeramico()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT Descripcion AS [ESPESOR], LargoCeramico AS [LARGO], TiempoHr AS [TIEMPO (Hr)] FROM ModuloCeramicoFundidoPernos_EspesorCeramico WHERE Estado = 1", con);
            da.Fill(dt);
            datalistadoDetallesDiscoCorteCeramico.DataSource = dt;
            con.Close();

            datalistadoDetallesDiscoCorteCeramico.Columns[0].Width = 204;
            datalistadoDetallesDiscoCorteCeramico.Columns[1].Width = 204;
            datalistadoDetallesDiscoCorteCeramico.Columns[2].Width = 204;
        }

        public void CargarTablaLimpiezaCeramico()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT Descripcion AS [ESPESOR], Medidas AS [MEDIDAS], TiempoHrLimpieaza AS [TIEMPO (Hr)] FROM ModuloCeramicoFundidoPernos_EspesorCeramico WHERE Estado = 1", con);
            da.Fill(dt);
            datalistadoDetalleLimpiezaCeramico.DataSource = dt;
            con.Close();

            datalistadoDetalleLimpiezaCeramico.Columns[0].Width = 204;
            datalistadoDetalleLimpiezaCeramico.Columns[1].Width = 204;
            datalistadoDetalleLimpiezaCeramico.Columns[2].Width = 204;
        }

        public void CargarTablaAcabados()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT Descripcion AS [ESPESOR], Area AS [ÁREA], TiempoHrAcabado AS [TIEMPO (Hr)] FROM ModuloCeramicoFundidoPernos_EspesorCeramico WHERE Estado = 1", con);
            da.Fill(dt);
            dataistadoDetalleAcabado.DataSource = dt;
            con.Close();

            dataistadoDetalleAcabado.Columns[0].Width = 204;
            dataistadoDetalleAcabado.Columns[1].Width = 204;
            dataistadoDetalleAcabado.Columns[2].Width = 204;
        }
    }
}
