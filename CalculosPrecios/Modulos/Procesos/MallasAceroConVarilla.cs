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
    public partial class MallasAceroConVarilla : Form
    {
        //VARIABLES RESULTANTES DEL PROCESO
        double resultadoAdicionalPliegue = 0;
        double resultadoLargoFinalVarilla = 0;
        double resultadoParteXVarilla = 0;
        double resultadoLargoVarilla = 0;
        double resultadoParteXVarilla2 = 0;
        double resultadoSobrante = 0;
        double resultadoTotalTransversalesSobranteLargeros = 0;
        double resultadoNumeroLrgeros = 0;
        double resultadoNumeroVarillasLargeros = 0;
        double resultadoTotalTransversales = 0;
        double resultadoNumeroTransversales = 0;
        double resultadoNumeroVarillasTransversales = 0;
        double resultadoTotalVarillas = 0;
        double resultadoPlanchaEstructural = 0;
        double resultadoLongitudSoldada = 0;
        double resultadoSoldadura = 0;
        double resultadoAreaVarilla = 0;
        double resultadoAreaCortada = 0;
        double resultadoNumeroDiscos = 0;
        double resultadoCostoMateriaPrima = 0;
        double resultadoCostoManoObraDirecta = 0;
        double resultadoCostoInidrectos = 0;
        double resultadoCostoTotal = 0;
        double resultadoPorcentaje = 0;
        //VARIABLES RESULTANTES DEL SUBPROCESO
        double subResultadoNumeroLargeroCortar = 0;
        double subResultadoNumeroTransversalesCortar = 0;

        public MallasAceroConVarilla()
        {
            InitializeComponent();
        }

        //LÍNEAS ENCARGADAS DE DARLE MOVIMEINTO AL FORMULARIO
        //Drag Form
        [DllImport("user32.DLL", EntryPoint = "ReleaseCapture")]
        private extern static void ReleaseCapture();

        [DllImport("user32.DLL", EntryPoint = "SendMessage")]
        private extern static void SendMessage(System.IntPtr hWnd, int wMsg, int wParam, int LParam);

        //BOTÓN PARA SALIR DEL MANTENIMIENTO
        private void btnSalir_Click(object sender, EventArgs e)
        {
            this.Close();
        }

        //EVENTO INICIAL DEL FORMULARIO
        private void MallasAceroConVarilla_Load(object sender, EventArgs e)
        {
            //CARGAS DE INICIO
            CargarAberturas();
            CargarCkPliegues();
            CargarValorLargoCola();
            CargarValorLargoVarilla();
            CargarValorLargoMerma();
            CargarValorAnchoGancho();
            CargarValorEspesorPlancha();
            CargarValorDensidadAcero();
            CargarValorPorcentajeMerma();
            CargarValorLongitudCordon();
            CargarValorCantidadChapas();
            CargarRangoChapas();
            CargarValorRatioChapas();
            CargarValorCostosIndirectos();
            CargarValorCostosHoraHombreMallas();
            CargarValorCostoDisco();
            CargarValorCostoPlancha();
            CargarValorCostoSoldadura();

            //ACCIONES DE INICIO
            cboAplicaPliegues.SelectedIndex = 0;

            //AL MOMENTO DE CARGAR MI LISTADO DE PLIEGUES, DEPENDIENDO EL SELECIOANDO SE CARGA EL VALOR
            if (cboAplicaPliegues.Text == "SI")
            {
                lblValorPliegues.Text = datalistadoMallasAceroPliegues.SelectedCells[1].Value.ToString();
            }
            else
            {
                lblValorPliegues.Text = datalistadoMallasAceroPliegues.SelectedCells[2].Value.ToString();
            }

            //OCULTAR LOS SUBPROCESOS YA QUE NO HAN SIDO CONVOCADOS
            panelGanchoConPlanchaSoldada.Visible = false;
            panelGanchoChapas.Visible = false;
            panelConVarillaPlegada.Visible = false;
            lblLeyendaCargaRecursosTipoGancho.Visible = true;
        }

        //CARGAR COMBOS - PRINCIPALES-----------------------------------------------------------------------------------
        //MÉTODO PARA CARGAR MIS VARILLAS REGISTRADAS
        public void CargarAberturas()
        {
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand comando = new SqlCommand("SELECT IdAberturas, Valor FROM MallasAceroConVarilla_Aberturas WHERE Estado = 1 ORDER BY (CASE WHEN ISNUMERIC(Valor) = 1 THEN CAST(Valor AS DECIMAL) END)", con);
            SqlDataAdapter data = new SqlDataAdapter(comando);
            DataTable dt = new DataTable();
            data.Fill(dt);
            cboAberturaAlambre.DisplayMember = "Valor";
            cboAberturaAlambre.ValueMember = "IdAberturas";
            cboAberturaAlambre.DataSource = dt;
        }

        //MÉTODO PARA RECARGAR LOS VALORES DE MIS VARILLAS REGISTRADAS
        private void cboDiaVarilla_SelectionChangeCommitted(object sender, EventArgs e)
        {
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand comando = new SqlCommand("SELECT IdDiametroVarilla, Valor, DescripcionEspecifica, Precio, Kgm, Unidad FROM MallasAceroConVarilla_DiaVarilla WHERE Estado = 1 AND IdDiametroVarilla = @id ORDER BY (CASE WHEN ISNUMERIC(Valor) = 1 THEN CAST(Valor AS DECIMAL) END)", con);
            comando.Parameters.AddWithValue("@id", System.Convert.ToString(cboDiaVarilla.SelectedValue));
            SqlDataAdapter data = new SqlDataAdapter(comando);
            DataTable dt = new DataTable();
            data.Fill(dt);

            if (dt.Rows.Count > 0)
            {
                DataRow row = dt.Rows[0];
                //lblPrecioDiaVarilla.Text = System.Convert.ToString(row["Precio"]);
                //txtDescripcionDiaVarilla.Text = System.Convert.ToString(row["DescripcionEspecifica"]);
                //lblKgm.Text = System.Convert.ToString(row["Kgm"]);
                //lblUnidadVarilla.Text = System.Convert.ToString(row["Unidad"]);
            }
        }

        //MÉTODO PARA RECARGAR LOS VALORES DE MIS VARILLAS REGISTRADAS (PRODUCTOS HA ELEGIR)
        private void cboDescripcionDiaVarilla_SelectionChangeCommitted(object sender, EventArgs e)
        {
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand comando = new SqlCommand("SELECT MACVDP.IdDiaVarillaProduc, MACVDP.DescripcionEspecifica, MACVDP.Precio, MACVDP.Unidad, MACVDP.Kgm, MACVDP.TiempoHH FROM MallasAceroConVarilla_DiaVarillaProduc MACVDP WHERE MACVDP.Estado = 1 AND IdDiaVarillaProduc = @id", con);
            comando.Parameters.AddWithValue("@id", System.Convert.ToString(cboDescripcionDiaVarilla.SelectedValue));
            SqlDataAdapter data = new SqlDataAdapter(comando);
            DataTable dt = new DataTable();
            data.Fill(dt);

            if (dt.Rows.Count > 0)
            {
                DataRow row = dt.Rows[0];
                lblPrecioDiaVarilla.Text = System.Convert.ToString(row["Precio"]);
                txtDescripcionDiaVarilla.Text = System.Convert.ToString(row["DescripcionEspecifica"]);
                lblKgm.Text = System.Convert.ToString(row["Kgm"]);
                lblUnidadVarilla.Text = System.Convert.ToString(row["Unidad"]);
            }
        }

        //MÉTODO PARA CARGAR MIS ABERTURAS SEGÚN EL DIÁMETRO DE VARILLA ELEGIDA
        public void CargarAberturasSegunDiaVarillas(int idAbertura)
        {
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand comando = new SqlCommand("SELECT MACVAXV.IdDiaVarilla, MACVV.Valor, MACVV.Precio, MACVV.Kgm, MACVV.DescripcionEspecifica, Unidad FROM MallasAceroConVarilla_AberturaXDiaVarilla MACVAXV INNER JOIN MallasAceroConVarilla_DiaVarilla MACVV ON MACVV.IdDiametroVarilla = MACVAXV.IdDiaVarilla WHERE MACVAXV.Estado = 1 AND IdAbertura = @idAbertura ORDER BY(CASE WHEN ISNUMERIC(Valor) = 1 THEN CAST(Valor AS DECIMAL) END)", con);
            comando.Parameters.AddWithValue("@idAbertura", idAbertura);
            SqlDataAdapter data = new SqlDataAdapter(comando);
            DataTable dt = new DataTable();
            data.Fill(dt);
            cboDiaVarilla.DisplayMember = "Valor";
            cboDiaVarilla.ValueMember = "IdDiaVarilla";
            //DataRow row = dt.Rows[0];
            //txtDescripcionDiaVarilla.Text = System.Convert.ToString(row["DescripcionEspecifica"]);
            //lblPrecioDiaVarilla.Text = System.Convert.ToString(row["Precio"]);
            //lblKgm.Text = System.Convert.ToString(row["Kgm"]);
            //lblUnidadVarilla.Text = System.Convert.ToString(row["Unidad"]);
            cboDiaVarilla.DataSource = dt;
        }

        //MÉTODO PARA CARGAR MIS TIPOS DE GANCHOS SEGÚN EL DIÁMETRO DE VARILLA ELEGIDA
        public void CargarTiposGanchosSegunDiaVarillas(int idDiaVarilla)
        {
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand comando = new SqlCommand("SELECT MACVVXG.IdVarillaXTipoGancho, MACVTG.Descripcion FROM MallasAceroConVarilla_DiaVarillaXTipoGancho MACVVXG INNER JOIN MallasAceroConVarilla_TipoGancho MACVTG ON MACVTG.IdTipoGancho = MACVVXG.IdTipoGancho WHERE MACVVXG.Estado = 1 AND IdDiaVarilla = @idDiaVarilla ORDER BY MACVVXG.IdTipoGancho", con);
            comando.Parameters.AddWithValue("@idDiaVarilla", idDiaVarilla);
            SqlDataAdapter data = new SqlDataAdapter(comando);
            DataTable dt = new DataTable();
            data.Fill(dt);
            cboTipoGancho.DisplayMember = "Descripcion";
            cboTipoGancho.ValueMember = "IdVarillaXTipoGancho";
            cboTipoGancho.DataSource = dt;
        }

        //MÉTODO PARA CARGAR MIS TIPOS DE PRODUCTOS SEGÚN EL DIÁMETRO DE VARILLA ELEGIDA
        public void CargarTiposDiaVarillaProduc(int idDiaVarilla)
        {
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand comando = new SqlCommand("SELECT MACVDP.IdDiaVarillaProduc, MACVDP.DescripcionEspecifica, MACVDP.Precio, MACVDP.Unidad, MACVDP.Kgm, MACVDP.TiempoHH FROM MallasAceroConVarilla_DiaVarillaProduc MACVDP WHERE MACVDP.Estado = 1 AND IdDiaVarilla = @idDiaVarilla", con);
            comando.Parameters.AddWithValue("@idDiaVarilla", idDiaVarilla);
            SqlDataAdapter data = new SqlDataAdapter(comando);
            DataTable dt = new DataTable();
            data.Fill(dt);
            cboDescripcionDiaVarilla.DisplayMember = "DescripcionEspecifica";
            cboDescripcionDiaVarilla.ValueMember = "IdDiaVarillaProduc";
            DataRow row = dt.Rows[0];
            txtDescripcionDiaVarilla.Text = System.Convert.ToString(row["DescripcionEspecifica"]);
            lblPrecioDiaVarilla.Text = System.Convert.ToString(row["Precio"]);
            lblKgm.Text = System.Convert.ToString(row["Kgm"]);
            lblUnidadVarilla.Text = System.Convert.ToString(row["Unidad"]);
            cboDescripcionDiaVarilla.DataSource = dt;
        }
        //-------------------------------------------------------------------------------

        //CAGAR LISTADOS-------------------------------------------------------------------
        //MÉTODO PARA CARGAR Y TRAER MIS VALORES DE SI Y NO - PLIEGUEES
        public void CargarCkPliegues()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdPliegue, SiValor, NoValor FROM MallasAceroConVarilla_Pliegue WHERE Estado = 1 AND IdPliegue = (SELECT MAX(IdPliegue) FROM MallasAceroConVarilla_Pliegue)", con);
            da.Fill(dt);
            datalistadoMallasAceroPliegues.DataSource = dt;
            con.Close();
        }

        //MÉTODO PARA CARGAR Y TRAER MI VALOR PREDEFINIDO - LARGO COLA
        public void CargarValorLargoCola()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdLargoCola, Valor FROM MallasAceroConVarilla_LargoCola WHERE Estado = 1 AND IdLargoCola = (SELECT MAX(IdLargoCola) FROM MallasAceroConVarilla_LargoCola)", con);
            da.Fill(dt);
            datalistadoMallasAceroConVarillaLargoCola.DataSource = dt;
            con.Close();

            txtLargoCola.Text = datalistadoMallasAceroConVarillaLargoCola.SelectedCells[1].Value.ToString();
        }

        //MÉTODO PARA CARGAR Y TRAER MI VALOR PREDEFINIDO - LARGO DE VARILLA
        public void CargarValorLargoVarilla()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdLargoVarilla, Valor FROM MallasAceroConVarilla_LargoVarilla WHERE Estado = 1 AND IdLargoVarilla = (SELECT MAX(IdLargoVarilla) FROM MallasAceroConVarilla_LargoVarilla)", con);
            da.Fill(dt);
            datalistadoMallasAceroConVarillaLargoVarilla.DataSource = dt;
            con.Close();

            lblLargoVarilla.Text = datalistadoMallasAceroConVarillaLargoVarilla.SelectedCells[1].Value.ToString();
        }

        //MÉTODO PARA CARGAR Y TRAER MI VALOR PREDEFINIDO - LARGO MERMA
        public void CargarValorLargoMerma()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdLargoMerma, Valor FROM MallasAceroConVarilla_LargoMerma WHERE Estado = 1 AND IdLargoMerma = (SELECT MAX(IdLargoMerma) FROM MallasAceroConVarilla_LargoMerma)", con);
            da.Fill(dt);
            datalistadoMallasAceroConVarillaLargoMerma.DataSource = dt;
            con.Close();

            txtLargoMerma.Text = datalistadoMallasAceroConVarillaLargoMerma.SelectedCells[1].Value.ToString();
        }

        //MÉTODO PARA CARGAR Y TRAER MI VALOR PREDEFINIDO - ANCHO DEL GANCHO
        public void CargarValorAnchoGancho()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdAnchoGancho, Valor FROM MallasAceroConVarilla_AnchoGancho WHERE Estado = 1 AND IdAnchoGancho = (SELECT MAX(IdAnchoGancho) FROM MallasAceroConVarilla_AnchoGancho)", con);
            da.Fill(dt);
            datalistadoAnchoGancho.DataSource = dt;
            con.Close();

            lblAnchoGancho.Text = datalistadoAnchoGancho.SelectedCells[1].Value.ToString();
        }

        //MÉTODO PARA CARGAR Y TRAER MI VALOR PREDEFINIDO - ESPESOR DE PLANCHA
        public void CargarValorEspesorPlancha()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdEspesorPlancha, Valor FROM MallasAceroConVarilla_EspesorPlancha WHERE Estado = 1 AND IdEspesorPlancha = (SELECT MAX(IdEspesorPlancha) FROM MallasAceroConVarilla_EspesorPlancha)", con);
            da.Fill(dt);
            datalistadoEspesorPlancha.DataSource = dt;
            con.Close();

            lblEspesorPlancha.Text = datalistadoEspesorPlancha.SelectedCells[1].Value.ToString();
        }

        //MÉTODO PARA CARGAR Y TRAER MI VALOR PREDEFINIDO - DENSIDAD ACERO
        public void CargarValorDensidadAcero()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdDensidadAcero, Valor FROM MallasAceroConVarilla_DensidadAcero WHERE Estado = 1 AND IdDensidadAcero = (SELECT MAX(IdDensidadAcero) FROM MallasAceroConVarilla_DensidadAcero)", con);
            da.Fill(dt);
            datalistadoDensidadAcero.DataSource = dt;
            con.Close();

            lblDensidaAcero.Text = datalistadoDensidadAcero.SelectedCells[1].Value.ToString();
        }

        //MÉTODO PARA CARGAR Y TRAER MI VALOR PREDEFINIDO - PORCENTAJE MERMA
        public void CargarValorPorcentajeMerma()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdPorcentajeMerma, Valor FROM MallasAceroConVarilla_PorcentajeMerma WHERE Estado = 1 AND IdPorcentajeMerma = (SELECT MAX(IdPorcentajeMerma) FROM MallasAceroConVarilla_PorcentajeMerma)", con);
            da.Fill(dt);
            datalistadoPorcentajeMerma.DataSource = dt;
            con.Close();

            lblPorcentajeMerma.Text = datalistadoPorcentajeMerma.SelectedCells[1].Value.ToString();
        }

        //MÉTODO PARA CARGAR Y TRAER MI VALOR PREDEFINIDO - LONGITUD DE CORDON
        public void CargarValorLongitudCordon()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdLongitudCordon, Valor FROM MallasAceroConVarilla_LongitudCordon WHERE Estado = 1 AND IdLongitudCordon = (SELECT MAX(IdLongitudCordon) FROM MallasAceroConVarilla_LongitudCordon)", con);
            da.Fill(dt);
            datalistadoLongitudCordon.DataSource = dt;
            con.Close();

            lblLongitudCordon.Text = datalistadoLongitudCordon.SelectedCells[1].Value.ToString();
        }

        //MÉTODO PARA CARGAR Y TRAER MI VALOR PREDEFINIDO - CANTIDAD CHAPAS
        public void CargarValorCantidadChapas()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdCantidadChapas, Valor FROM MallasAceroConVarilla_CantidadChapas WHERE Estado = 1 AND IdCantidadChapas = (SELECT MAX(IdCantidadChapas) FROM MallasAceroConVarilla_CantidadChapas)", con);
            da.Fill(dt);
            datalistadoCantidadChapas.DataSource = dt;
            con.Close();

            txtCantidadChapas.Text = datalistadoCantidadChapas.SelectedCells[1].Value.ToString();
        }

        //MÉTODO PARA CARGAR Y TRAER MI VALOR PREDEFINIDO - RANGO DE CHAPAS
        public void CargarRangoChapas()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdRangoFlChapas, RangoIncial, RangoFinal, CodigoChapas, DescripcionChapas, Precio FROM MallasAceroConVarilla_RangoFlChapas WHERE Estado = 1", con);
            da.Fill(dt);
            datalistadoRangoChapas.DataSource = dt;
            con.Close();
        }

        //MÉTODO PARA CARGAR Y TRAER MI VALOR PREDEFINIDO - RATIO CHAPAS
        public void CargarValorRatioChapas()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdRatio, Valor FROM MallasAceroConVarilla_Ratio WHERE Estado = 1 AND IdRatio = (SELECT MAX(IdRatio) FROM MallasAceroConVarilla_Ratio)", con);
            da.Fill(dt);
            datalistadoRatioChapas.DataSource = dt;
            con.Close();

            lblRatio.Text = datalistadoRatioChapas.SelectedCells[1].Value.ToString();
        }

        //MÉTODO PARA CARGAR Y TRAER MI VALOR PREDEFINIDO - COSTOS INDIRECTOS
        public void CargarValorCostosIndirectos()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdCostoIndirecto, Valor FROM MallasAceroConVarilla_CostoIndirectos WHERE Estado = 1 AND IdCostoIndirecto = (SELECT MAX(IdCostoIndirecto) FROM MallasAceroConVarilla_CostoIndirectos)", con);
            da.Fill(dt);
            datalistadoCostosIndirectos.DataSource = dt;
            con.Close();

            lblCostosIndirectos.Text = datalistadoCostosIndirectos.SelectedCells[1].Value.ToString();
        }

        //MÉTODO PARA CARGAR Y TRAER MI VALOR PREDEFINIDO - COSTOS INDIRECTOS
        public void CargarValorCostosHoraHombreMallas()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdCostoHoraHombre, Valor FROM MallasAceroConVarilla_CostoHoraHombre WHERE Estado = 1 AND IdCostoHoraHombre = (SELECT MAX(IdCostoHoraHombre) FROM MallasAceroConVarilla_CostoHoraHombre)", con);
            da.Fill(dt);
            datalistadoCostoHoraHOmbre.DataSource = dt;
            con.Close();

            lblCostoHoraHOmbreMallas.Text = datalistadoCostoHoraHOmbre.SelectedCells[1].Value.ToString();
        }

        //MÉTODO PARA CARGAR Y TRAER MI VALOR PREDEFINIDO - PRECIO DISCO
        public void CargarValorCostoDisco()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdPrecioDisco, Valor FROM MallasAceroConVarilla_PrecioDisco WHERE Estado = 1 AND IdPrecioDisco = (SELECT MAX(IdPrecioDisco) FROM MallasAceroConVarilla_PrecioDisco)", con);
            da.Fill(dt);
            datalistadoCostoDisco.DataSource = dt;
            con.Close();

            lblPrecioDisco.Text = datalistadoCostoDisco.SelectedCells[1].Value.ToString();
        }

        //MÉTODO PARA CARGAR Y TRAER MI VALOR PREDEFINIDO - COSTO PLANMCHA
        public void CargarValorCostoPlancha()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdCostoPlancha, Valor FROM MallasAceroConVarilla_CostoPlancha WHERE Estado = 1 AND IdCostoPlancha = (SELECT MAX(IdCostoPlancha) FROM MallasAceroConVarilla_CostoPlancha)", con);
            da.Fill(dt);
            datalistadoCostoPlancha.DataSource = dt;
            con.Close();

            lblCostoPlancha.Text = datalistadoCostoPlancha.SelectedCells[1].Value.ToString();
        }

        //MÉTODO PARA CARGAR Y TRAER MI VALOR PREDEFINIDO - COSTO SOLDADURA
        public void CargarValorCostoSoldadura()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdCostoSoldadura, Valor FROM MallasAceroConVarilla_CostoSoldadura WHERE Estado = 1 AND IdCostoSoldadura = (SELECT MAX(IdCostoSoldadura) FROM MallasAceroConVarilla_CostoSoldadura)", con);
            da.Fill(dt);
            datalistadoCostoSoldadura.DataSource = dt;
            con.Close();

            lblCostoSOldadura.Text = datalistadoCostoSoldadura.SelectedCells[1].Value.ToString();
        }

        public void CargarRecursosHoraHombre()
        {
            DataTable dt = new DataTable();
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand cmd = new SqlCommand();
            cmd = new SqlCommand("BuscarRecursosHorasHombre_MallasAceroConVarilla", con);
            cmd.CommandType = CommandType.StoredProcedure;
            SqlDataAdapter da = new SqlDataAdapter(cmd);
            da.Fill(dt);
            datalistadoRecursosHoraHombre.DataSource = dt;
            con.Close();

            datalistadoRecursosHoraHombreVisible.Rows.Clear();
            datalistadoRecurosHoraHombreMuestreo.Rows.Clear();

            foreach (DataGridViewRow row in datalistadoRecursosHoraHombre.Rows)
            {
                string tiempoSetUp = row.Cells[1].Value.ToString();
                string tiempoDeformacionVarilla = row.Cells[2].Value.ToString();
                string numeroVarillas = txtTotalVarillas.Text;
                string tiempoArmadoLargeros = row.Cells[4].Value.ToString();
                string numeroLargeros = txtNumerosLargeros.Text;
                string spa = txtSpa.Text;
                string numeroMallasTendibles = "";
                string tiempoTejidoVarilla = row.Cells[8].Value.ToString();
                string numeroTransversales = txtNumerosTransversales.Text;
                string numeroLargeros2 = txtNumerosLargeros.Text;
                string tiempoPlegadoLargeros = row.Cells[11].Value.ToString();
                string tiempoSoldadura = row.Cells[12].Value.ToString();
                string longitudSoldada = lblLongitudSoldada.Text;

                if (Convert.ToDouble(txtSpa.Text) >= 0 && Convert.ToDouble(txtSpa.Text) <= 1740)
                {
                    numeroMallasTendibles = "3";
                }
                else if (Convert.ToDouble(txtSpa.Text) >= 1741 && Convert.ToDouble(txtSpa.Text) <= 2650)
                {
                    numeroMallasTendibles = "2";
                }
                else if (Convert.ToDouble(txtSpa.Text) >= 2651 && Convert.ToDouble(txtSpa.Text) <= 5000)
                {
                    numeroMallasTendibles = "1";
                }

                datalistadoRecursosHoraHombreVisible.Rows.Add(new[] { tiempoSetUp, tiempoDeformacionVarilla, numeroVarillas,
                    tiempoArmadoLargeros, numeroLargeros, spa, numeroMallasTendibles, tiempoTejidoVarilla, numeroTransversales, numeroLargeros2,
                tiempoPlegadoLargeros, tiempoSoldadura, longitudSoldada});

                datalistadoRecurosHoraHombreMuestreo.Rows.Add(new[] { tiempoSetUp, tiempoDeformacionVarilla, numeroVarillas,
                    tiempoArmadoLargeros, numeroLargeros, spa, numeroMallasTendibles, tiempoTejidoVarilla, numeroTransversales, numeroLargeros2,
                tiempoPlegadoLargeros, tiempoSoldadura, longitudSoldada});
            }
        }

        public void CargarCaulculosHoraHombre()
        {
            DataTable dt = new DataTable();
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand cmd = new SqlCommand();
            cmd = new SqlCommand("BuscarCalculosHorasHombre_MallasAceroConVarilla", con);
            cmd.CommandType = CommandType.StoredProcedure;
            SqlDataAdapter da = new SqlDataAdapter(cmd);
            da.Fill(dt);
            datalistadoCalculosHoraHombre.DataSource = dt;
            con.Close();

            datalistadoCalculosHoraHombreVisible.Rows.Clear();
            datalistadoCalculosHoraHombreMuestreo.Rows.Clear();

            foreach (DataGridViewRow row in datalistadoCalculosHoraHombre.Rows)
            {
                string concepto = row.Cells[1].Value.ToString();
                string horaProceso = row.Cells[2].Value.ToString();
                string personal = row.Cells[3].Value.ToString();
                string totalHoras = row.Cells[4].Value.ToString();
                string unidad = row.Cells[5].Value.ToString();

                //PRIMER PROCESO
                if (concepto == "Set Up Deformación")
                {
                    double RRecursotiempoSetUp = Convert.ToDouble(datalistadoRecursosHoraHombreVisible.SelectedCells[0].Value.ToString());
                    double RcantidadIngresada = Convert.ToDouble(txtCantidad.Text);

                    horaProceso = Convert.ToString(RRecursotiempoSetUp / RcantidadIngresada);

                    totalHoras = Convert.ToString(Convert.ToDouble(horaProceso) * Convert.ToDouble(personal));
                }

                //SEGUNDO PROCESO
                if (concepto == "Deformación")
                {
                    double RtiempoDeformacionVarillas = Convert.ToDouble(datalistadoRecursosHoraHombreVisible.SelectedCells[1].Value.ToString());
                    double RnuemroVarillas = Convert.ToDouble(datalistadoRecursosHoraHombreVisible.SelectedCells[2].Value.ToString());

                    horaProceso = Convert.ToString(RtiempoDeformacionVarillas * RnuemroVarillas);

                    totalHoras = Convert.ToString(Convert.ToDouble(horaProceso) * Convert.ToDouble(personal));
                }

                //TERCER PROCESO
                if (concepto == "Set Up Tejido")
                {
                    double RtiempoAmarreLargeros = Convert.ToDouble(datalistadoRecursosHoraHombreVisible.SelectedCells[3].Value.ToString());
                    double RnuemroLargeros = Convert.ToDouble(datalistadoRecursosHoraHombreVisible.SelectedCells[4].Value.ToString());
                    double RnumeroMllasTendida = Convert.ToDouble(datalistadoRecursosHoraHombreVisible.SelectedCells[6].Value.ToString());

                    horaProceso = Convert.ToString((RtiempoAmarreLargeros * RnuemroLargeros) / RnumeroMllasTendida);

                    totalHoras = Convert.ToString(Convert.ToDouble(horaProceso) * Convert.ToDouble(personal));
                }

                //CUARTO PROCESO
                if (concepto == "Tejido")
                {
                    double RtiempoTejidoVarilla = Convert.ToDouble(datalistadoRecursosHoraHombreVisible.SelectedCells[7].Value.ToString());
                    double RnumeroTransversales = Convert.ToDouble(datalistadoRecursosHoraHombreVisible.SelectedCells[8].Value.ToString());

                    horaProceso = Convert.ToString(RtiempoTejidoVarilla * RnumeroTransversales);

                    totalHoras = Convert.ToString(Convert.ToDouble(horaProceso) * Convert.ToDouble(personal));
                }

                //QUINTO PROCESO
                if (concepto == "Corte Malla")
                {
                    horaProceso = lblTiempoHH.Text;

                    totalHoras = Convert.ToString(Convert.ToDouble(horaProceso) * Convert.ToDouble(personal));
                }

                //SEXTO PROCESO
                if (concepto == "Plegado")
                {
                    double RnumeroLargeros = Convert.ToDouble(datalistadoRecursosHoraHombreVisible.SelectedCells[9].Value.ToString());
                    double RtiempoplegadoLargeros = Convert.ToDouble(datalistadoRecursosHoraHombreVisible.SelectedCells[10].Value.ToString());

                    horaProceso = Convert.ToString(RnumeroLargeros * RtiempoplegadoLargeros);

                    totalHoras = Convert.ToString(Convert.ToDouble(horaProceso) * Convert.ToDouble(personal));
                }

                //SÉTIMO PROCESO
                if (concepto == "Soldadura de Gancho")
                {
                    if (cboTipoGancho.Text == "CON PLANCHA SOLDADA" && cboAplicaPliegues.Text == "SI")
                    {
                        double RtiempoSoldadura = Convert.ToDouble(datalistadoRecursosHoraHombreVisible.SelectedCells[11].Value.ToString());
                        double RlongitudSoldada = Convert.ToDouble(datalistadoRecursosHoraHombreVisible.SelectedCells[12].Value.ToString());

                        horaProceso = Convert.ToString(RtiempoSoldadura * RlongitudSoldada);

                        totalHoras = Convert.ToString(Convert.ToDouble(horaProceso) * Convert.ToDouble(personal));
                    }
                    else
                    {
                        horaProceso = "0";
                        totalHoras = "0";
                    }
                }

                datalistadoCalculosHoraHombreVisible.Rows.Add(new[] { concepto, horaProceso, personal, totalHoras, unidad });
                datalistadoCalculosHoraHombreMuestreo.Rows.Add(new[] { concepto, horaProceso, personal, totalHoras, unidad });
            }

            double Total = 0;
            double Total2 = 0;

            for (int i = 0; i <= datalistadoCalculosHoraHombreVisible.Rows.Count - 1; i++)
            {
                double Valor = Convert.ToDouble(datalistadoCalculosHoraHombreVisible.Rows[i].Cells[1].Value.ToString());
                double Valor2 = Convert.ToDouble(datalistadoCalculosHoraHombreVisible.Rows[i].Cells[3].Value.ToString());

                Total = Total + Valor;
                Total = Math.Round(Total, 1);

                Total2 = Total2 + Valor2;
                Total2 = Math.Round(Total2, 1);
            }

            lblTotalHorasProceso.Text = Convert.ToString(Total);
            lblTotalHoras.Text = Convert.ToString(Total2);
        }
        //------------------------------------------------------------------------------------

        //ACCIONES Y VALIDACIONES DE LOS TXT Y OTROS-----------------------------------------
        //INGRESO DEL SPA CON VALIDACIÓN - NO PUEDE SER MAYOR A 5000
        private void txtSpa_TextChanged(object sender, EventArgs e)
        {
            //CAPTURA DEL DATO INGRESADO O ASIGNACIÓN DEL DATO
            if (txtSpa.Text == "" || txtSpa == null) { txtSpa.Text = "0"; }

            //DECLARACIÓN DE VARIABLE PARA CAPTURAR EL DATO DE LA CAJA
            double datospa = Convert.ToDouble(txtSpa.Text);

            //SI EL VALOR A INGRESAR ES MAYOR A 5000
            if (datospa > 5000)
            {
                MessageBox.Show("El valor no puede ser mayor a 5000mm, por favor ingrese una cantidad menor", "Validación del sistema", MessageBoxButtons.OK);
                txtSpa.Text = "0";
            }
        }

        //INGRESO DEL FL CON VALIDACIÓN - NO PUEDE SER MÁS DE 2100mm YA QUE LA MÁQUINA SOLO ADMITE ESA CANTIDAD
        private void txtFl_TextChanged(object sender, EventArgs e)
        {
            //CAPTURA DEL DATO INGRESADO O ASIGNACIÓN DEL DATO
            if (txtFl.Text == "" || txtFl == null) { txtFl.Text = "0"; }

            //DECLARACIÓN DE VARIABLE PARA CAPTURAR EL DATO DE LA CAJA
            double datofl = Convert.ToDouble(txtFl.Text);

            //SI EL VALOR A INGRESAR ES MAYOR A 2100
            if (datofl > 2100)
            {
                MessageBox.Show("El máximo pliegue que permite la máquina es de 2100mm, por favor ingrese una cantidad menor", "Validación del sistema", MessageBoxButtons.OK);
                txtFl.Text = "0";
            }

            foreach (DataGridViewRow row in datalistadoRangoChapas.Rows)
            {
                double fl = Convert.ToDouble(txtFl.Text);

                double flinicial = Convert.ToDouble(row.Cells[1].Value.ToString());
                double flfinal = Convert.ToDouble(row.Cells[2].Value.ToString());
                string codigo = row.Cells[3].Value.ToString();
                string descripcion = row.Cells[4].Value.ToString();
                string precio = row.Cells[5].Value.ToString();

                if (fl >= flinicial && fl <= flfinal)
                {
                    txtChapas.Text = Convert.ToString(codigo);
                    txtDescripcionChapas.Text = Convert.ToString(descripcion);
                    txtPrecioChapas.Text = Convert.ToString(precio);
                }
            }
        }

        //SELECCIÓN DEL ESTADO DEL GANCHO
        private void cboAplicaPliegues_SelectedIndexChanged(object sender, EventArgs e)
        {
            //CAPTURA DEL DATO INGRESADO O ASIGNACIÓN DEL DATO
            if (txtFl.Text == "" || txtFl == null) { txtFl.Text = "0"; }

            //ACCIÓN PARA MOSTRAR Y PODER SELECCIOANR EL TPO DE GANCHO
            if (cboAplicaPliegues.Text == "SI")
            {
                lblValorPliegues.Text = datalistadoMallasAceroPliegues.SelectedCells[1].Value.ToString();

                lblTipoGancho.Visible = true;
                cboTipoGancho.Visible = true;
                lblNoAplicaTipoGancho.Visible = false;

                if (cboDiaVarilla.SelectedValue != null)
                {
                    int idDiaVarilla = Convert.ToInt32(cboDiaVarilla.SelectedValue.ToString());
                    CargarTiposGanchosSegunDiaVarillas(idDiaVarilla);
                }
            }
            else
            {
                lblValorPliegues.Text = datalistadoMallasAceroPliegues.SelectedCells[2].Value.ToString();

                lblTipoGancho.Visible = false;
                cboTipoGancho.Visible = false;
                lblNoAplicaTipoGancho.Visible = true;

                lblLeyendaCargaRecursosTipoGancho.Visible = true;

                panelGanchoConPlanchaSoldada.Visible = false;
                panelGanchoChapas.Visible = false;
                panelConVarillaPlegada.Visible = false;
            }
            //-----------------------------------------------------------

            //DECLARACIÓN DE VARIABLE PARA CAPTURAR EL DATO DE LA CAJA
            double datofl = Convert.ToDouble(txtFl.Text);

            //SI EL VALOR A INGRESAR ES MAYOR A 2100
            if (datofl > 2100 && cboAplicaPliegues.Text == "SI")
            {
                MessageBox.Show("El máximo pliegue que permite la máquina es de 2100mm", "Validación del sistema", MessageBoxButtons.OK);
                txtFl.Text = "0";
            }
        }

        //CARGAR LAS VARILAS SEGÚN LAS ABERTURAS SELECIONADAS
        private void cboAberturaAlambre_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (cboAberturaAlambre.SelectedValue != null)
            {
                int idAbertura = Convert.ToInt32(cboAberturaAlambre.SelectedValue.ToString());
                CargarAberturasSegunDiaVarillas(idAbertura);
            }
        }

        //CARGAR LOS TIPOS DE VARILLA SEGUN EL DIÁMETRO DE VARILLA SELECCIONADA
        private void cboDiaVarilla_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (cboDiaVarilla.SelectedValue != null)
            {
                int idDiaVarilla = Convert.ToInt32(cboDiaVarilla.SelectedValue.ToString());

                if (cboAplicaPliegues.Text == "SI")
                {
                    CargarTiposGanchosSegunDiaVarillas(idDiaVarilla);

                    lblAbertura.Text = cboAberturaAlambre.Text;
                }

                CargarTiposDiaVarillaProduc(idDiaVarilla);
            }
        }

        //CARGAR LOS DATOS DE Y CÁLCULOS DEPENDIENDO EL TIPO DE GANCHO SELECCIONADO
        private void cboTipoGancho_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (cboTipoGancho.Text == "CON PLANCHA SOLDADA" && cboAplicaPliegues.Text == "SI")
            {
                panelGanchoConPlanchaSoldada.Visible = true;
                panelGanchoChapas.Visible = false;
                panelConVarillaPlegada.Visible = false;
                lblLeyendaCargaRecursosTipoGancho.Visible = false;
            }
            else if (cboTipoGancho.Text == "CON CHAPA" && cboAplicaPliegues.Text == "SI")
            {
                panelGanchoConPlanchaSoldada.Visible = false;
                panelGanchoChapas.Visible = true;
                panelConVarillaPlegada.Visible = false;
                lblLeyendaCargaRecursosTipoGancho.Visible = false;
            }
            else if (cboTipoGancho.Text == "SOLO VARILLA PLEGADA" && cboAplicaPliegues.Text == "SI")
            {
                panelGanchoConPlanchaSoldada.Visible = false;
                panelGanchoChapas.Visible = false;
                panelConVarillaPlegada.Visible = true;
                lblLeyendaCargaRecursosTipoGancho.Visible = false;
            }
        }

        //MOSTRAR LOS DATAGRIDVIEW CON LOS DATOS QUE CALCULA PARA HACER UN CONTROL
        private void btnMostrarRecursosCalculosHoraHOmbre_Click(object sender, EventArgs e)
        {
            if (datalistadoRecurosHoraHombreMuestreo.Visible == false)
            {
                datalistadoCalculosHoraHombreMuestreo.Visible = true;
                datalistadoRecurosHoraHombreMuestreo.Visible = true;
            }
            else
            {
                datalistadoCalculosHoraHombreMuestreo.Visible = false;
                datalistadoRecurosHoraHombreMuestreo.Visible = false;
            }
        }

        //MOSTRAR LOS DATAGRIDVIEW CON LOS DATOS QUE CALCULA PARA HACER UN CONTROL
        private void btnDetallesCostos_Click(object sender, EventArgs e)
        {
            if (panelDetallesCsotos.Visible == false)
            {
                panelDetallesCsotos.Visible = true;

                //CARGAR Y CALCULAR PRIMERA PARTE
                txtCodigoVarilla.Text = txtDescripcionDiaVarilla.Text;
                txtDescripcionVarilla.Text = txtDescripcionDiaVarilla.Text;
                txtUnidadVarilla.Text = lblUnidadVarilla.Text;
                txtPrecioVarilla.Text = lblPrecioDiaVarilla.Text;
                txtCabntidadVarilla.Text = txtTotalVarillas.Text;

                txtTotalVarilla.Text = Convert.ToString(Convert.ToDouble(txtPrecioVarilla.Text) * Convert.ToDouble(txtCabntidadVarilla.Text));

                //CARGAR Y CALCULAR SEGUNDA PARTE
                txtPrecioDisco.Text = lblPrecioDisco.Text;
                txtCantidadDiscos.Text = txtNumeroDiscos.Text;

                txtTotalDiscos.Text = Convert.ToString(Convert.ToDouble(txtPrecioDisco.Text) * Convert.ToDouble(txtCantidadDiscos.Text));

                //CARGAR Y CALCULAR TERCERA PARTE
                if (cboTipoGancho.Text == "CON PLANCHA SOLDADA" && cboAplicaPliegues.Text == "SI")
                {
                    txtCantidadPlancha.Text = txtPlanchaEstructural.Text;
                    txtPrecioPlancha.Text = lblCostoPlancha.Text;
                }
                else
                {
                    txtCantidadPlancha.Text = "0";
                    txtPrecioPlancha.Text = lblCostoPlancha.Text;
                }

                txtTotalPlancha.Text = Convert.ToString(Convert.ToDouble(txtCantidadPlancha.Text) * Convert.ToDouble(txtPrecioPlancha.Text));

                //CARGAR Y CALCULAR CUARTA PARTE
                if (cboTipoGancho.Text == "CON PLANCHA SOLDADA" && cboAplicaPliegues.Text == "SI")
                {
                    txtCantidadSoldadura.Text = txtSldadura.Text;
                    txtPrecioSoldadura.Text = lblCostoSOldadura.Text;
                }
                else
                {
                    txtCantidadSoldadura.Text = "0";
                    txtPrecioSoldadura.Text = lblCostoPlancha.Text;
                }

                txtTotalSoldadura.Text = Convert.ToString(Convert.ToDouble(txtCantidadSoldadura.Text) * Convert.ToDouble(txtPrecioSoldadura.Text));

                //CARGAR Y CALCULAR QUINTA PARTE

                if (cboTipoGancho.Text == "CON CHAPA" && cboAplicaPliegues.Text == "SI")
                {
                    txtCodigoChapasC.Text = txtChapas.Text;
                    txtDescripcionChapasC.Text = txtDescripcionChapas.Text;
                    txtCantidadChapasC.Text = txtCantidadChapas.Text;
                    txtPrecioChapasC.Text = txtPrecioChapas.Text;
                }
                else
                {
                    txtCantidadChapasC.Text = "0";
                    txtPrecioChapasC.Text = "0";
                }

                txtTotalChapasC.Text = Convert.ToString(Convert.ToDouble(txtCantidadChapasC.Text) * Convert.ToDouble(txtPrecioChapasC.Text));
            }
            else
            {
                panelDetallesCsotos.Visible = false;
            }
        }

        //MOSTRAR LOS DATAGRIDVIEW CON LOS DATOS QUE CALCULA PARA HACER UN CONTROL
        private void btnCerrarDetallesCostos_Click(object sender, EventArgs e)
        {
            panelDetallesCsotos.Visible = false;
        }

        //EVENTO QUE LLAMA A OTROS EVENTOS PARA CALCULAR LOS RESULTADOS
        private void btnCalcular_Click(object sender, EventArgs e)
        {
            if (txtCantidad.Text == "")
            {
                MessageBox.Show("Falto ingresar la cantidad", "Validación del sistema", MessageBoxButtons.OK);
            }
            else if (txtSpa.Text == "")
            {
                MessageBox.Show("Falto ingresar el SPA", "Validación del sistema", MessageBoxButtons.OK);
            }
            else if (txtFl.Text == "")
            {
                MessageBox.Show("Falto ingresar el FL", "Validación del sistema", MessageBoxButtons.OK);
            }
            else if (cboTipoGancho.Text == "" && cboAplicaPliegues.Text == "SI")
            {
                MessageBox.Show("Debe seleccionar un tipo de gancho", "Validación del sistema", MessageBoxButtons.OK);
            }
            else
            {
                //CARGAR CADA FUNCIÓN PARA CALCULAR
                Calcular1_AdicionalPliegue();
                Calcular2_LargoFinalVarilla();
                Calcular3_ParteXVarilla();
                Calcular4_LargoVarilla();
                Calcular5_ParteXVarilla2();
                Calcular6_Sobrante();
                Calcular7_TotalTransversalesSobranteLargeros();

                lblAbertura.Text = cboAberturaAlambre.Text;

                Calcular8_NumeroLargeros();
                Calcular9_NumeroVarillasLargeros();
                Calcular10_TotalTransversales();
                Calcular11_NumeroTransversales();
                Calcular12_NumeroVarillasTransversales();
                Calcular13_TotalVarillas();

                //SUBPROCESOS
                if (cboDiaVarilla.Text == "12.7")
                {
                    SubCalculo1_NumeroLargerosCortar();
                    SubCalculo2_NumeroTransversalesCortar();
                    SubCalculo3_TiempoHH();
                }
                else
                {
                    SubCalculo1_NumeroLargerosCortar();
                    SubCalculo2_NumeroTransversalesCortar();
                    SubCalculo4_TiempoHH();
                }
                //-----------

                Calcular14_PlanchaEstructural();
                Calcular15_LongitudSoldada();
                Calcular16_Soldadura();
                Calcular17_AreaVarilla();
                Calcular18_AreaCortada();
                Calcular19_NumeroDiscos();

                if (cboDiaVarilla.SelectedValue != null)
                {
                    CargarRecursosHoraHombre();
                    CargarCaulculosHoraHombre();
                }

                //////CARGAR Y CALCULAR PRIMERA PARTE
                txtCodigoVarilla.Text = txtDescripcionDiaVarilla.Text;
                txtDescripcionVarilla.Text = txtDescripcionDiaVarilla.Text;
                txtUnidadVarilla.Text = lblUnidadVarilla.Text;
                txtPrecioVarilla.Text = lblPrecioDiaVarilla.Text;
                txtCabntidadVarilla.Text = txtTotalVarillas.Text;

                txtTotalVarilla.Text = Convert.ToString(Convert.ToDouble(txtPrecioVarilla.Text) * Convert.ToDouble(txtCabntidadVarilla.Text));

                //CARGAR Y CALCULAR SEGUNDA PARTE
                txtPrecioDisco.Text = lblPrecioDisco.Text;
                txtCantidadDiscos.Text = txtNumeroDiscos.Text;

                txtTotalDiscos.Text = Convert.ToString(Convert.ToDouble(txtPrecioDisco.Text) * Convert.ToDouble(txtCantidadDiscos.Text));

                //CARGAR Y CALCULAR TERCERA PARTE
                if (cboTipoGancho.Text == "CON PLANCHA SOLDADA" && cboAplicaPliegues.Text == "SI")
                {
                    txtCantidadPlancha.Text = txtPlanchaEstructural.Text;
                    txtPrecioPlancha.Text = lblCostoPlancha.Text;
                }
                else
                {
                    txtCantidadPlancha.Text = "0";
                    txtPrecioPlancha.Text = lblCostoPlancha.Text;
                }

                txtTotalPlancha.Text = Convert.ToString(Convert.ToDouble(txtCantidadPlancha.Text) * Convert.ToDouble(txtPrecioPlancha.Text));

                //CARGAR Y CALCULAR CUARTA PARTE
                if (cboTipoGancho.Text == "CON PLANCHA SOLDADA" && cboAplicaPliegues.Text == "SI")
                {
                    txtCantidadSoldadura.Text = txtSldadura.Text;
                    txtPrecioSoldadura.Text = lblCostoSOldadura.Text;
                }
                else
                {
                    txtCantidadSoldadura.Text = "0";
                    txtPrecioSoldadura.Text = lblCostoPlancha.Text;
                }

                txtTotalSoldadura.Text = Convert.ToString(Convert.ToDouble(txtCantidadSoldadura.Text) * Convert.ToDouble(txtPrecioSoldadura.Text));

                //CARGAR Y CALCULAR QUINTA PARTE

                if (cboTipoGancho.Text == "CON CHAPA" && cboAplicaPliegues.Text == "SI")
                {
                    txtCodigoChapasC.Text = txtChapas.Text;
                    txtDescripcionChapasC.Text = txtDescripcionChapas.Text;
                    txtCantidadChapasC.Text = txtCantidadChapas.Text;
                    txtPrecioChapasC.Text = txtPrecioChapas.Text;
                }
                else
                {
                    txtCantidadChapasC.Text = "0";
                    txtPrecioChapasC.Text = "0";
                }

                txtTotalChapasC.Text = Convert.ToString(Convert.ToDouble(txtCantidadChapasC.Text) * Convert.ToDouble(txtPrecioChapasC.Text));
                ///

                Calcular20_CostoMateriaPrima();
                Calcular21_CostoManoObraDirecta();
                Calcular22_CostoIndirectos();
                Calcular23_Total();
                SubCalculo5_NumeroTotalVarillasPorCantidad();
                Calcular24_Porcentaje();
            }
        }
        //--------------------------------------------------------------------------------

        //CALCULOS--------------------------------------------------------------------
        public void Calcular1_AdicionalPliegue()
        {
            //VALIDO LAS CAJAS DE TEXTO PARA EVITAR ERRORES
            if (txtSpa.Text == "" || txtSpa == null) { txtSpa.Text = "0"; }
            if (lblValorPliegues.Text == "" || lblValorPliegues == null) { lblValorPliegues.Text = "0"; }

            //RECOJO TODOS LOS DATOS NECESARIOS PARA HALLAR MI FORMULA
            double valorPliegue = Convert.ToDouble(lblValorPliegues.Text);
            double spa = Convert.ToDouble(txtSpa.Text);

            //OPERAR CON LA FORMULA DADA
            resultadoAdicionalPliegue = valorPliegue + spa;
            resultadoAdicionalPliegue = Math.Round(resultadoAdicionalPliegue, 0);
            //CONVIERTO A CADENA PARA PODER TRABAJAR CON EL
            string resultadoAdicionalPliegueS = Convert.ToString(resultadoAdicionalPliegue);

            //VALIDO LA LONJITUD DEL RESULTADO
            if (resultadoAdicionalPliegueS.Length > 7)
            {
                txtAdicionalPliegue.Text = string.Format("{0}", resultadoAdicionalPliegueS.Substring(0, 7));
            }
            else
            {
                txtAdicionalPliegue.Text = Convert.ToString(resultadoAdicionalPliegueS);
            }
        }

        public void Calcular2_LargoFinalVarilla()
        {
            //VALIDO LAS CAJAS DE TEXTO PARA EVITAR ERRORES
            if (txtLargoCola.Text == "" || txtLargoCola == null) { txtLargoCola.Text = "0"; }
            if (lblLargoVarilla.Text == "" || lblLargoVarilla == null) { lblLargoVarilla.Text = "0"; }

            //RECOJO TODOS LOS DATOS NECESARIOS PARA HALLAR MI FORMULA
            double largoCola = Convert.ToDouble(txtLargoCola.Text);
            double largoVarilla = Convert.ToDouble(lblLargoVarilla.Text);

            //OPERAR CON LA FORMULA DADA
            resultadoLargoFinalVarilla = largoVarilla - largoCola;
            resultadoLargoFinalVarilla = Math.Round(resultadoLargoFinalVarilla, 0);
            //CONVIERTO A CADENA PARA PODER TRABAJAR CON EL
            string resultadoLargoFinalVarillaS = Convert.ToString(resultadoLargoFinalVarilla);

            //VALIDO LA LONJITUD DEL RESULTADO
            if (resultadoLargoFinalVarillaS.Length > 7)
            {
                txtLargoFinalVarilla.Text = string.Format("{0}", resultadoLargoFinalVarillaS.Substring(0, 7));
            }
            else
            {
                txtLargoFinalVarilla.Text = Convert.ToString(resultadoLargoFinalVarillaS);
            }
        }

        public void Calcular3_ParteXVarilla()
        {
            //VALIDO LAS CAJAS DE TEXTO PARA EVITAR ERRORES
            if (txtLargoFinalVarilla.Text == "" || txtLargoFinalVarilla == null) { txtLargoFinalVarilla.Text = "0"; }
            if (txtAdicionalPliegue.Text == "" || txtAdicionalPliegue == null) { txtAdicionalPliegue.Text = "0"; }

            //RECOJO TODOS LOS DATOS NECESARIOS PARA HALLAR MI FORMULA
            double largoFinalVarilla = Convert.ToDouble(txtLargoFinalVarilla.Text);
            double adicionalPliegue = Convert.ToDouble(txtAdicionalPliegue.Text);

            //OPERAR CON LA FORMULA DADA
            resultadoParteXVarilla = largoFinalVarilla / adicionalPliegue;
            resultadoParteXVarilla = Math.Floor(resultadoParteXVarilla);
            //CONVIERTO A CADENA PARA PODER TRABAJAR CON EL
            string resultadoParteXVarillaS = Convert.ToString(resultadoParteXVarilla);

            //VALIDO LA LONJITUD DEL RESULTADO
            if (resultadoParteXVarillaS.Length > 7)
            {
                txtParteVarilla.Text = string.Format("{0}", resultadoParteXVarillaS.Substring(0, 7));
            }
            else
            {
                txtParteVarilla.Text = Convert.ToString(resultadoParteXVarillaS);
            }
        }

        public void Calcular4_LargoVarilla()
        {
            //VALIDO LAS CAJAS DE TEXTO PARA EVITAR ERRORES
            if (lblLargoVarilla.Text == "" || lblLargoVarilla == null) { lblLargoVarilla.Text = "0"; }
            if (txtLargoMerma.Text == "" || txtLargoMerma == null) { txtLargoMerma.Text = "0"; }

            //RECOJO TODOS LOS DATOS NECESARIOS PARA HALLAR MI FORMULA
            double largoVarilla = Convert.ToDouble(lblLargoVarilla.Text);
            double largoMerma = Convert.ToDouble(txtLargoMerma.Text);

            //OPERAR CON LA FORMULA DADA
            resultadoLargoVarilla = largoVarilla - largoMerma;
            resultadoLargoVarilla = Math.Round(resultadoLargoVarilla);
            //CONVIERTO A CADENA PARA PODER TRABAJAR CON EL
            string resultadoLargoVarillaS = Convert.ToString(resultadoLargoVarilla);

            //VALIDO LA LONJITUD DEL RESULTADO
            if (resultadoLargoVarillaS.Length > 7)
            {
                txtLargoVvarilla.Text = string.Format("{0}", resultadoLargoVarillaS.Substring(0, 7));
            }
            else
            {
                txtLargoVvarilla.Text = Convert.ToString(resultadoLargoVarillaS);
            }
        }

        public void Calcular5_ParteXVarilla2()
        {
            //VALIDO LAS CAJAS DE TEXTO PARA EVITAR ERRORES
            if (lblLargoVarilla.Text == "" || lblLargoVarilla == null) { lblLargoVarilla.Text = "0"; }
            if (txtFl.Text == "" || txtFl == null) { txtFl.Text = "0"; }
            if (txtLargoMerma.Text == "" || txtLargoMerma == null) { txtLargoMerma.Text = "0"; }

            //RECOJO TODOS LOS DATOS NECESARIOS PARA HALLAR MI FORMULA
            double largoVarilla = Convert.ToDouble(lblLargoVarilla.Text);
            double fl = Convert.ToDouble(txtFl.Text);
            double largoMerma = Convert.ToDouble(txtLargoMerma.Text);

            //OPERAR CON LA FORMULA DADA
            resultadoParteXVarilla2 = largoVarilla / (fl + largoMerma);
            resultadoParteXVarilla2 = Math.Floor(resultadoParteXVarilla2);
            //CONVIERTO A CADENA PARA PODER TRABAJAR CON EL
            string resultadoParteXVarilla2S = Convert.ToString(resultadoParteXVarilla2);

            //VALIDO LA LONJITUD DEL RESULTADO
            if (resultadoParteXVarilla2S.Length > 7)
            {
                txtParteVarilla2.Text = string.Format("{0}", resultadoParteXVarilla2S.Substring(0, 7));
            }
            else
            {
                txtParteVarilla2.Text = Convert.ToString(resultadoParteXVarilla2S);
            }
        }

        public void Calcular6_Sobrante()
        {
            //VALIDO LAS CAJAS DE TEXTO PARA EVITAR ERRORES
            if (txtLargoFinalVarilla.Text == "" || txtLargoFinalVarilla == null) { txtLargoFinalVarilla.Text = "0"; }
            if (txtParteVarilla.Text == "" || txtParteVarilla == null) { txtParteVarilla.Text = "0"; }
            if (txtAdicionalPliegue.Text == "" || txtAdicionalPliegue == null) { txtAdicionalPliegue.Text = "0"; }

            //RECOJO TODOS LOS DATOS NECESARIOS PARA HALLAR MI FORMULA
            double largoFinalVarilla = Convert.ToDouble(txtLargoFinalVarilla.Text);
            double parteVarilla = Convert.ToDouble(txtParteVarilla.Text);
            double adicionalPliegue = Convert.ToDouble(txtAdicionalPliegue.Text);

            //OPERAR CON LA FORMULA DADA
            resultadoSobrante = largoFinalVarilla - (parteVarilla * adicionalPliegue);
            resultadoSobrante = Math.Round(resultadoSobrante);
            //CONVIERTO A CADENA PARA PODER TRABAJAR CON EL
            string resultadoSobranteS = Convert.ToString(resultadoSobrante);

            //VALIDO LA LONJITUD DEL RESULTADO
            if (resultadoSobranteS.Length > 7)
            {
                txtSobrante.Text = string.Format("{0}", resultadoSobranteS.Substring(0, 7));
            }
            else
            {
                txtSobrante.Text = Convert.ToString(resultadoSobranteS);
            }
        }

        public void Calcular7_TotalTransversalesSobranteLargeros()
        {
            //VALIDO LAS CAJAS DE TEXTO PARA EVITAR ERRORES
            if (txtSobrante.Text == "" || txtSobrante == null) { txtSobrante.Text = "0"; }
            if (txtFl.Text == "" || txtFl == null) { txtFl.Text = "0"; }
            if (txtLargoMerma.Text == "" || txtLargoMerma == null) { txtLargoMerma.Text = "0"; }

            //RECOJO TODOS LOS DATOS NECESARIOS PARA HALLAR MI FORMULA
            double sobrante = Convert.ToDouble(txtSobrante.Text);
            double fl = Convert.ToDouble(txtFl.Text);
            double largoMerma = Convert.ToDouble(txtLargoMerma.Text);

            //OPERAR CON LA FORMULA DADA
            resultadoTotalTransversalesSobranteLargeros = sobrante / (fl + largoMerma);
            resultadoTotalTransversalesSobranteLargeros = Math.Floor(resultadoTotalTransversalesSobranteLargeros);
            //CONVIERTO A CADENA PARA PODER TRABAJAR CON EL
            string resultadoTotalTransversalesSobranteLargerosS = Convert.ToString(resultadoTotalTransversalesSobranteLargeros);

            //VALIDO LA LONJITUD DEL RESULTADO
            if (resultadoTotalTransversalesSobranteLargerosS.Length > 7)
            {
                txtTotalTransversalesSobranteLargeros.Text = string.Format("{0}", resultadoTotalTransversalesSobranteLargerosS.Substring(0, 7));
            }
            else
            {
                txtTotalTransversalesSobranteLargeros.Text = Convert.ToString(resultadoTotalTransversalesSobranteLargerosS);
            }
        }

        public void Calcular8_NumeroLargeros()
        {
            //VALIDO LAS CAJAS DE TEXTO PARA EVITAR ERRORES
            if (txtFl.Text == "" || txtFl == null) { txtFl.Text = "0"; }
            if (lblAbertura.Text == "" || lblAbertura == null) { lblAbertura.Text = "0"; }
            if (cboDiaVarilla.Text == "" || cboDiaVarilla == null) { cboDiaVarilla.Text = "0"; }

            //RECOJO TODOS LOS DATOS NECESARIOS PARA HALLAR MI FORMULA
            double fl = Convert.ToDouble(txtFl.Text);
            double abertura1 = Convert.ToDouble(lblAbertura.Text);
            double diaVarilla = Convert.ToDouble(cboDiaVarilla.Text);

            //OPERAR CON LA FORMULA DADA
            resultadoNumeroLrgeros = fl / (abertura1 + diaVarilla);
            resultadoNumeroLrgeros = Math.Ceiling(resultadoNumeroLrgeros);
            //CONVIERTO A CADENA PARA PODER TRABAJAR CON EL
            string resultadoNumeroLrgerosS = Convert.ToString(resultadoNumeroLrgeros);

            //VALIDO LA LONJITUD DEL RESULTADO
            if (resultadoNumeroLrgerosS.Length > 7)
            {
                txtNumerosLargeros.Text = string.Format("{0}", resultadoNumeroLrgerosS.Substring(0, 7));
            }
            else
            {
                txtNumerosLargeros.Text = Convert.ToString(resultadoNumeroLrgerosS);
            }
        }

        public void Calcular9_NumeroVarillasLargeros()
        {
            //VALIDO LAS CAJAS DE TEXTO PARA EVITAR ERRORES
            if (txtNumerosLargeros.Text == "" || txtNumerosLargeros == null) { txtNumerosLargeros.Text = "0"; }
            if (txtParteVarilla.Text == "" || txtParteVarilla == null) { txtParteVarilla.Text = "0"; }

            //RECOJO TODOS LOS DATOS NECESARIOS PARA HALLAR MI FORMULA
            double numeroLargeros = Convert.ToDouble(txtNumerosLargeros.Text);
            double parteVarillas = Convert.ToDouble(txtParteVarilla.Text);

            //OPERAR CON LA FORMULA DADA
            resultadoNumeroVarillasLargeros = numeroLargeros / parteVarillas;
            resultadoNumeroVarillasLargeros = Math.Round(resultadoNumeroVarillasLargeros);
            //CONVIERTO A CADENA PARA PODER TRABAJAR CON EL
            string resultadoNumeroVarillasLargerosS = Convert.ToString(resultadoNumeroVarillasLargeros);

            //VALIDO LA LONJITUD DEL RESULTADO
            if (resultadoNumeroVarillasLargerosS.Length > 7)
            {
                txtNumeroVarillasLargeros.Text = string.Format("{0}", resultadoNumeroVarillasLargerosS.Substring(0, 7));
            }
            else
            {
                txtNumeroVarillasLargeros.Text = Convert.ToString(resultadoNumeroVarillasLargerosS);
            }
        }

        public void Calcular10_TotalTransversales()
        {
            //VALIDO LAS CAJAS DE TEXTO PARA EVITAR ERRORES
            if (txtTotalTransversalesSobranteLargeros.Text == "" || txtTotalTransversalesSobranteLargeros == null) { txtTotalTransversalesSobranteLargeros.Text = "0"; }
            if (txtNumeroVarillasLargeros.Text == "" || txtNumeroVarillasLargeros == null) { txtNumeroVarillasLargeros.Text = "0"; }

            //RECOJO TODOS LOS DATOS NECESARIOS PARA HALLAR MI FORMULA
            double totalTransversalesSobranteLargeros = Convert.ToDouble(txtTotalTransversalesSobranteLargeros.Text);
            double numeroVarillasLargeros = Convert.ToDouble(txtNumeroVarillasLargeros.Text);

            //OPERAR CON LA FORMULA DADA
            resultadoTotalTransversales = totalTransversalesSobranteLargeros * numeroVarillasLargeros;
            resultadoTotalTransversales = Math.Floor(resultadoTotalTransversales);
            //CONVIERTO A CADENA PARA PODER TRABAJAR CON EL
            string resultadoTotalTransversalesS = Convert.ToString(resultadoTotalTransversales);

            //VALIDO LA LONJITUD DEL RESULTADO
            if (resultadoTotalTransversalesS.Length > 7)
            {
                txtTotalTransversales.Text = string.Format("{0}", resultadoTotalTransversalesS.Substring(0, 7));
            }
            else
            {
                txtTotalTransversales.Text = Convert.ToString(resultadoTotalTransversalesS);
            }
        }

        public void Calcular11_NumeroTransversales()
        {
            //VALIDO LAS CAJAS DE TEXTO PARA EVITAR ERRORES
            if (txtSpa.Text == "" || txtSpa == null) { txtSpa.Text = "0"; }
            if (lblAbertura.Text == "" || lblAbertura == null) { lblAbertura.Text = "0"; }
            if (cboDiaVarilla.Text == "" || cboDiaVarilla == null) { cboDiaVarilla.Text = "0"; }
            if (txtTotalTransversales.Text == "" || txtTotalTransversales == null) { txtTotalTransversales.Text = "0"; }

            //RECOJO TODOS LOS DATOS NECESARIOS PARA HALLAR MI FORMULA
            double spa = Convert.ToDouble(txtSpa.Text);
            double abertura2 = Convert.ToDouble(lblAbertura.Text);
            double diaVarilla = Convert.ToDouble(cboDiaVarilla.Text);
            double totalTransversales = Convert.ToDouble(txtTotalTransversales.Text);

            //OPERAR CON LA FORMULA DADA
            resultadoNumeroTransversales = (spa / (abertura2 + diaVarilla)) - totalTransversales;
            resultadoNumeroTransversales = Math.Ceiling(resultadoNumeroTransversales);
            //CONVIERTO A CADENA PARA PODER TRABAJAR CON EL
            string resultadoNumeroTransversalesS = Convert.ToString(resultadoNumeroTransversales);

            //VALIDO LA LONJITUD DEL RESULTADO
            if (resultadoNumeroTransversalesS.Length > 7)
            {
                txtNumerosTransversales.Text = string.Format("{0}", resultadoNumeroTransversalesS.Substring(0, 7));
            }
            else
            {
                txtNumerosTransversales.Text = Convert.ToString(resultadoNumeroTransversalesS);
            }
        }

        public void Calcular12_NumeroVarillasTransversales()
        {
            //VALIDO LAS CAJAS DE TEXTO PARA EVITAR ERRORES
            if (txtNumerosTransversales.Text == "" || txtNumerosTransversales == null) { txtNumerosTransversales.Text = "0"; }
            if (txtParteVarilla2.Text == "" || txtParteVarilla2 == null) { txtParteVarilla2.Text = "0"; }

            //RECOJO TODOS LOS DATOS NECESARIOS PARA HALLAR MI FORMULA
            double numeroTransversales = Convert.ToDouble(txtNumerosTransversales.Text);
            double parteVarillas2 = Convert.ToDouble(txtParteVarilla2.Text);

            //OPERAR CON LA FORMULA DADA
            resultadoNumeroVarillasTransversales = numeroTransversales / parteVarillas2;
            resultadoNumeroVarillasTransversales = Math.Round(resultadoNumeroVarillasTransversales);
            //CONVIERTO A CADENA PARA PODER TRABAJAR CON EL
            string resultadoNumeroVarillasTransversalesS = Convert.ToString(resultadoNumeroVarillasTransversales);

            //VALIDO LA LONJITUD DEL RESULTADO
            if (resultadoNumeroVarillasTransversalesS.Length > 7)
            {
                txtNumeroVarillasTransversales.Text = string.Format("{0}", resultadoNumeroVarillasTransversalesS.Substring(0, 7));
            }
            else
            {
                txtNumeroVarillasTransversales.Text = Convert.ToString(resultadoNumeroVarillasTransversalesS);
            }
        }

        public void Calcular13_TotalVarillas()
        {
            //VALIDO LAS CAJAS DE TEXTO PARA EVITAR ERRORES
            if (txtNumeroVarillasLargeros.Text == "" || txtNumeroVarillasLargeros == null) { txtNumeroVarillasLargeros.Text = "0"; }
            if (txtNumeroVarillasTransversales.Text == "" || txtNumeroVarillasTransversales == null) { txtNumeroVarillasTransversales.Text = "0"; }

            //RECOJO TODOS LOS DATOS NECESARIOS PARA HALLAR MI FORMULA
            double numeroVarillasLargeros = Convert.ToDouble(txtNumeroVarillasLargeros.Text);
            double numeroVarillasTransvesales = Convert.ToDouble(txtNumeroVarillasTransversales.Text);

            //OPERAR CON LA FORMULA DADA
            resultadoTotalVarillas = numeroVarillasLargeros + numeroVarillasTransvesales;
            resultadoTotalVarillas = Math.Round(resultadoTotalVarillas);
            //CONVIERTO A CADENA PARA PODER TRABAJAR CON EL
            string resultadoTotalVarillasS = Convert.ToString(resultadoTotalVarillas);

            //VALIDO LA LONJITUD DEL RESULTADO
            if (resultadoTotalVarillasS.Length > 7)
            {
                txtTotalVarillas.Text = string.Format("{0}", resultadoTotalVarillasS.Substring(0, 7));
            }
            else
            {
                txtTotalVarillas.Text = Convert.ToString(resultadoTotalVarillasS);
            }
        }

        public void Calcular14_PlanchaEstructural()
        {
            //VALIDO LAS CAJAS DE TEXTO PARA EVITAR ERRORES
            if (txtFl.Text == "" || txtFl == null) { txtFl.Text = "0"; }
            if (lblAnchoGancho.Text == "" || lblAnchoGancho == null) { lblAnchoGancho.Text = "0"; }
            if (lblEspesorPlancha.Text == "" || lblEspesorPlancha == null) { lblEspesorPlancha.Text = "0"; }
            if (lblDensidaAcero.Text == "" || lblDensidaAcero == null) { lblDensidaAcero.Text = "0"; }
            if (lblPorcentajeMerma.Text == "" || lblPorcentajeMerma == null) { lblPorcentajeMerma.Text = "0"; }

            //RECOJO TODOS LOS DATOS NECESARIOS PARA HALLAR MI FORMULA
            double fl = Convert.ToDouble(txtFl.Text);
            double anchoGancho = Convert.ToDouble(lblAnchoGancho.Text);
            double espesorPlancha = Convert.ToDouble(lblEspesorPlancha.Text);
            double densidadAcero = Convert.ToDouble(lblDensidaAcero.Text);
            double porcentajeMerma = Convert.ToDouble(lblPorcentajeMerma.Text);

            //OPERAR CON LA FORMULA DADA
            resultadoPlanchaEstructural = (fl / 1000) * (anchoGancho / 1000) * (espesorPlancha / 1000) * densidadAcero * (1 + porcentajeMerma) * 2;
            resultadoPlanchaEstructural = Math.Round(resultadoPlanchaEstructural, 1);
            //CONVIERTO A CADENA PARA PODER TRABAJAR CON EL
            string resultadoPlanchaEstructuralS = Convert.ToString(resultadoPlanchaEstructural);

            //VALIDO LA LONJITUD DEL RESULTADO
            if (resultadoPlanchaEstructuralS.Length > 7)
            {
                txtPlanchaEstructural.Text = string.Format("{0}", resultadoPlanchaEstructuralS.Substring(0, 7));
            }
            else
            {
                txtPlanchaEstructural.Text = Convert.ToString(resultadoPlanchaEstructuralS);
            }
        }

        public void Calcular15_LongitudSoldada()
        {
            //VALIDO LAS CAJAS DE TEXTO PARA EVITAR ERRORES
            if (lblLongitudCordon.Text == "" || lblLongitudCordon == null) { lblLongitudCordon.Text = "0"; }
            if (txtNumerosLargeros.Text == "" || txtNumerosLargeros == null) { txtNumerosLargeros.Text = "0"; }

            //RECOJO TODOS LOS DATOS NECESARIOS PARA HALLAR MI FORMULA
            double longitudSoldado = Convert.ToDouble(lblLongitudCordon.Text);
            double numeroLargeros = Convert.ToDouble(txtNumerosLargeros.Text);

            //OPERAR CON LA FORMULA DADA
            resultadoLongitudSoldada = (longitudSoldado * numeroLargeros * 2 * 2) / 1000;
            //resultadoLongitudSoldada = Math.Round(resultadoLongitudSoldada);
            //CONVIERTO A CADENA PARA PODER TRABAJAR CON EL
            string resultadoLongitudSoldadaS = Convert.ToString(resultadoLongitudSoldada);

            //VALIDO LA LONJITUD DEL RESULTADO
            if (resultadoLongitudSoldadaS.Length > 7)
            {
                lblLongitudSoldada.Text = string.Format("{0}", resultadoLongitudSoldadaS.Substring(0, 7));
            }
            else
            {
                lblLongitudSoldada.Text = Convert.ToString(resultadoLongitudSoldadaS);
            }
        }

        public void Calcular16_Soldadura()
        {
            //VALIDO LAS CAJAS DE TEXTO PARA EVITAR ERRORES
            if (lblLongitudSoldada.Text == "" || lblLongitudSoldada == null) { lblLongitudSoldada.Text = "0"; }
            if (lblKgm.Text == "" || lblKgm == null) { lblKgm.Text = "0"; }

            //RECOJO TODOS LOS DATOS NECESARIOS PARA HALLAR MI FORMULA
            double longitudSoldado = Convert.ToDouble(lblLongitudSoldada.Text);
            double kgm = Convert.ToDouble(lblKgm.Text);

            //OPERAR CON LA FORMULA DADA
            resultadoSoldadura = longitudSoldado * kgm;
            resultadoSoldadura = Math.Round(resultadoSoldadura, 2);
            //CONVIERTO A CADENA PARA PODER TRABAJAR CON EL
            string resultadoSoldaduraS = Convert.ToString(resultadoSoldadura);

            //VALIDO LA LONJITUD DEL RESULTADO
            if (resultadoSoldaduraS.Length > 7)
            {
                txtSldadura.Text = string.Format("{0}", resultadoSoldaduraS.Substring(0, 7));
            }
            else
            {
                txtSldadura.Text = Convert.ToString(resultadoSoldaduraS);
            }
        }

        public void Calcular17_AreaVarilla()
        {
            //VALIDO LAS CAJAS DE TEXTO PARA EVITAR ERRORES
            if (cboDiaVarilla.Text == "" || cboDiaVarilla == null) { cboDiaVarilla.Text = "0"; }

            //RECOJO TODOS LOS DATOS NECESARIOS PARA HALLAR MI FORMULA
            double diametroVarilla = Convert.ToDouble(cboDiaVarilla.Text);

            //OPERAR CON LA FORMULA DADA
            resultadoAreaVarilla = 3.1416 * Math.Pow((diametroVarilla / 1000) / 2, 2);
            resultadoAreaVarilla = Math.Round(resultadoAreaVarilla, 5);
            //CONVIERTO A CADENA PARA PODER TRABAJAR CON EL
            string resultadoAreaVarillaS = Convert.ToString(resultadoAreaVarilla);

            //VALIDO LA LONJITUD DEL RESULTADO
            if (resultadoAreaVarillaS.Length > 7)
            {
                txtAreaVarilla.Text = string.Format("{0}", resultadoAreaVarillaS.Substring(0, 7));
            }
            else
            {
                txtAreaVarilla.Text = Convert.ToString(resultadoAreaVarillaS);
            }
        }

        public void Calcular18_AreaCortada()
        {
            //VALIDO LAS CAJAS DE TEXTO PARA EVITAR ERRORES
            if (txtNumerosLargeros.Text == "" || txtNumerosLargeros == null) { txtNumerosLargeros.Text = "0"; }
            if (txtAreaVarilla.Text == "" || txtAreaVarilla == null) { txtAreaVarilla.Text = "0"; }
            if (txtNumerosTransversales.Text == "" || txtNumerosTransversales == null) { txtNumerosTransversales.Text = "0"; }

            //RECOJO TODOS LOS DATOS NECESARIOS PARA HALLAR MI FORMULA
            double numerosLargeros = Convert.ToDouble(txtNumerosLargeros.Text);
            double areaVarilla = Convert.ToDouble(txtAreaVarilla.Text);
            double numeroTransversales = Convert.ToDouble(txtNumerosTransversales.Text);

            //OPERAR CON LA FORMULA DADA
            resultadoAreaCortada = numerosLargeros * 2 * areaVarilla + numeroTransversales * 2 * areaVarilla;
            resultadoAreaCortada = Math.Round(resultadoAreaCortada, 5);
            //CONVIERTO A CADENA PARA PODER TRABAJAR CON EL
            string resultadoAreaCortadaS = Convert.ToString(resultadoAreaCortada);

            //VALIDO LA LONJITUD DEL RESULTADO
            if (resultadoAreaCortadaS.Length > 7)
            {
                txtAreaCortada.Text = string.Format("{0}", resultadoAreaCortadaS.Substring(0, 7));
            }
            else
            {
                txtAreaCortada.Text = Convert.ToString(resultadoAreaCortadaS);
            }
        }

        public void Calcular19_NumeroDiscos()
        {
            //VALIDO LAS CAJAS DE TEXTO PARA EVITAR ERRORES
            if (txtAreaCortada.Text == "" || txtAreaCortada == null) { txtAreaCortada.Text = "0"; }
            if (lblRatio.Text == "" || lblRatio == null) { lblRatio.Text = "0"; }

            //RECOJO TODOS LOS DATOS NECESARIOS PARA HALLAR MI FORMULA
            double areaCortada = Convert.ToDouble(txtAreaCortada.Text);
            double ratio = Convert.ToDouble(lblRatio.Text);

            //OPERAR CON LA FORMULA DADA
            resultadoNumeroDiscos = areaCortada / ratio;
            resultadoNumeroDiscos = Math.Ceiling(resultadoNumeroDiscos);
            //CONVIERTO A CADENA PARA PODER TRABAJAR CON EL
            string resultadoNumeroDiscosS = Convert.ToString(resultadoNumeroDiscos);

            //VALIDO LA LONJITUD DEL RESULTADO
            if (resultadoNumeroDiscosS.Length > 7)
            {
                txtNumeroDiscos.Text = string.Format("{0}", resultadoNumeroDiscosS.Substring(0, 7));
            }
            else
            {
                txtNumeroDiscos.Text = Convert.ToString(resultadoNumeroDiscosS);
            }
        }

        public void Calcular20_CostoMateriaPrima()
        {
            //VALIDO LAS CAJAS DE TEXTO PARA EVITAR ERRORES
            if (txtTotalVarilla.Text == "" || txtTotalVarilla == null) { txtTotalVarilla.Text = "0"; }
            if (txtTotalDiscos.Text == "" || txtTotalDiscos == null) { txtTotalDiscos.Text = "0"; }
            if (txtTotalPlancha.Text == "" || txtTotalPlancha == null) { txtTotalPlancha.Text = "0"; }
            if (txtTotalSoldadura.Text == "" || txtTotalSoldadura == null) { txtTotalSoldadura.Text = "0"; }
            if (txtTotalChapasC.Text == "" || txtTotalChapasC == null) { txtTotalChapasC.Text = "0"; }

            //RECOJO TODOS LOS DATOS NECESARIOS PARA HALLAR MI FORMULA
            double totalVarilla = Convert.ToDouble(txtTotalVarilla.Text);
            double totalDiscos = Convert.ToDouble(txtTotalDiscos.Text);
            double totalPlancha = Convert.ToDouble(txtTotalPlancha.Text);
            double totalSoldadura = Convert.ToDouble(txtTotalSoldadura.Text);
            double totalChapas = Convert.ToDouble(txtTotalChapasC.Text);

            //OPERAR CON LA FORMULA DADA
            resultadoCostoMateriaPrima = totalVarilla + totalDiscos + totalPlancha + totalSoldadura + totalChapas;
            //CONVIERTO A CADENA PARA PODER TRABAJAR CON EL
            string resultadoCostoMateriaPrimaS = Convert.ToString(resultadoCostoMateriaPrima);

            //VALIDO LA LONJITUD DEL RESULTADO
            if (resultadoCostoMateriaPrimaS.Length > 7)
            {
                txtTotalMateriaPrima.Text = string.Format("{0}", resultadoCostoMateriaPrimaS.Substring(0, 7));
            }
            else
            {
                txtTotalMateriaPrima.Text = Convert.ToString(resultadoCostoMateriaPrimaS);
            }
        }

        public void Calcular21_CostoManoObraDirecta()
        {
            //VALIDO LAS CAJAS DE TEXTO PARA EVITAR ERRORES
            if (lblCostoHoraHOmbreMallas.Text == "" || lblCostoHoraHOmbreMallas == null) { lblCostoHoraHOmbreMallas.Text = "0"; }
            if (lblTotalHoras.Text == "" || lblTotalHoras == null) { lblTotalHoras.Text = "0"; }

            //RECOJO TODOS LOS DATOS NECESARIOS PARA HALLAR MI FORMULA
            double costoHoraHombreMallas = Convert.ToDouble(lblCostoHoraHOmbreMallas.Text);
            double totalHoras = Convert.ToDouble(lblTotalHoras.Text);

            //OPERAR CON LA FORMULA DADA
            resultadoCostoManoObraDirecta = costoHoraHombreMallas * totalHoras;
            //CONVIERTO A CADENA PARA PODER TRABAJAR CON EL
            string resultadoCostoManoObraDirectaS = Convert.ToString(resultadoCostoManoObraDirecta);

            //VALIDO LA LONJITUD DEL RESULTADO
            if (resultadoCostoManoObraDirectaS.Length > 7)
            {
                txtCostoManoObraDirecta.Text = string.Format("{0}", resultadoCostoManoObraDirectaS.Substring(0, 7));
            }
            else
            {
                txtCostoManoObraDirecta.Text = Convert.ToString(resultadoCostoManoObraDirectaS);
            }
        }

        public void Calcular22_CostoIndirectos()
        {
            //VALIDO LAS CAJAS DE TEXTO PARA EVITAR ERRORES
            if (lblCostosIndirectos.Text == "" || lblCostosIndirectos == null) { lblCostosIndirectos.Text = "0"; }
            if (lblTotalHoras.Text == "" || lblTotalHoras == null) { lblTotalHoras.Text = "0"; }

            //RECOJO TODOS LOS DATOS NECESARIOS PARA HALLAR MI FORMULA
            double costoIndirectos = Convert.ToDouble(lblCostosIndirectos.Text);
            double totalHoras = Convert.ToDouble(lblTotalHoras.Text);

            //OPERAR CON LA FORMULA DADA
            resultadoCostoInidrectos = costoIndirectos * totalHoras;
            //CONVIERTO A CADENA PARA PODER TRABAJAR CON EL
            string resultadoCostoInidrectosS = Convert.ToString(resultadoCostoInidrectos);

            //VALIDO LA LONJITUD DEL RESULTADO
            if (resultadoCostoInidrectosS.Length > 7)
            {
                txtCostoDirectosFabricacion.Text = string.Format("{0}", resultadoCostoInidrectosS.Substring(0, 7));
            }
            else
            {
                txtCostoDirectosFabricacion.Text = Convert.ToString(resultadoCostoInidrectosS);
            }
        }

        public void Calcular23_Total()
        {
            //VALIDO LAS CAJAS DE TEXTO PARA EVITAR ERRORES
            if (txtTotalMateriaPrima.Text == "" || txtTotalMateriaPrima == null) { txtTotalMateriaPrima.Text = "0"; }
            if (txtCostoManoObraDirecta.Text == "" || txtCostoManoObraDirecta == null) { txtCostoManoObraDirecta.Text = "0"; }
            if (txtCostoDirectosFabricacion.Text == "" || txtCostoDirectosFabricacion == null) { txtCostoDirectosFabricacion.Text = "0"; }

            //RECOJO TODOS LOS DATOS NECESARIOS PARA HALLAR MI FORMULA
            double totalMateriaPrima = Convert.ToDouble(txtTotalMateriaPrima.Text);
            double totalManoObraDirecta = Convert.ToDouble(txtCostoManoObraDirecta.Text);
            double totalCif = Convert.ToDouble(txtCostoDirectosFabricacion.Text);

            //OPERAR CON LA FORMULA DADA
            resultadoCostoTotal = totalMateriaPrima + totalManoObraDirecta + totalCif;
            //CONVIERTO A CADENA PARA PODER TRABAJAR CON EL
            string resultadoCostoTotalS = Convert.ToString(resultadoCostoTotal);

            //VALIDO LA LONJITUD DEL RESULTADO
            if (resultadoCostoTotalS.Length > 7)
            {
                txtCostoProduccionUnitario.Text = string.Format("{0}", resultadoCostoTotalS.Substring(0, 7));
            }
            else
            {
                txtCostoProduccionUnitario.Text = Convert.ToString(resultadoCostoTotalS);
            }
        }

        public void Calcular24_Porcentaje()
        {
            //VALIDO LAS CAJAS DE TEXTO PARA EVITAR ERRORES
            if (txtCostoDirectosFabricacion.Text == "" || txtCostoDirectosFabricacion == null) { txtCostoDirectosFabricacion.Text = "0"; }
            if (txtCostoProduccionUnitario.Text == "" || txtCostoProduccionUnitario == null) { txtCostoProduccionUnitario.Text = "0"; }

            //RECOJO TODOS LOS DATOS NECESARIOS PARA HALLAR MI FORMULA
            double costoIndirecto = Convert.ToDouble(txtCostoDirectosFabricacion.Text);
            double costoProduccionUnitario = Convert.ToDouble(txtCostoProduccionUnitario.Text);

            //OPERAR CON LA FORMULA DADA
            resultadoPorcentaje = costoIndirecto / costoProduccionUnitario * 100;
            //CONVIERTO A CADENA PARA PODER TRABAJAR CON EL
            string resultadoPorcentajeS = Convert.ToString(resultadoPorcentaje);

            //VALIDO LA LONJITUD DEL RESULTADO
            if (resultadoPorcentajeS.Length > 7)
            {
                lblPorcentajeCostosIndirectos.Text = string.Format("{0}", resultadoPorcentajeS.Substring(0, 7));
            }
            else
            {
                lblPorcentajeCostosIndirectos.Text = Convert.ToString(resultadoPorcentajeS);
            }
        }

        //SUBPROCESOS DE CÁLCULOS-----------------------------
        public void SubCalculo1_NumeroLargerosCortar()
        {
            //VALIDO LAS CAJAS DE TEXTO PARA EVITAR ERRORES
            if (txtNumerosLargeros.Text == "" || txtNumerosLargeros == null) { txtNumerosLargeros.Text = "0"; }

            //RECOJO TODOS LOS DATOS NECESARIOS PARA HALLAR MI FORMULA
            double numeroLargeros = Convert.ToDouble(txtNumerosLargeros.Text);

            //OPERAR CON LA FORMULA DADA
            subResultadoNumeroLargeroCortar = numeroLargeros * 2;
            //CONVIERTO A CADENA PARA PODER TRABAJAR CON EL
            string subResultadoNumeroLargeroCortarS = Convert.ToString(subResultadoNumeroLargeroCortar);

            //VALIDO LA LONJITUD DEL RESULTADO
            if (subResultadoNumeroLargeroCortarS.Length > 7)
            {
                lblNumeroLargerosCortar.Text = string.Format("{0}", subResultadoNumeroLargeroCortarS.Substring(0, 7));
            }
            else
            {
                lblNumeroLargerosCortar.Text = Convert.ToString(subResultadoNumeroLargeroCortarS);
            }
        }

        public void SubCalculo2_NumeroTransversalesCortar()
        {
            //VALIDO LAS CAJAS DE TEXTO PARA EVITAR ERRORES
            if (txtNumerosTransversales.Text == "" || txtNumerosTransversales == null) { txtNumerosTransversales.Text = "0"; }

            //RECOJO TODOS LOS DATOS NECESARIOS PARA HALLAR MI FORMULA
            double numeroTransversales = Convert.ToDouble(txtNumerosTransversales.Text);

            //OPERAR CON LA FORMULA DADA
            subResultadoNumeroTransversalesCortar = numeroTransversales * 2;
            //CONVIERTO A CADENA PARA PODER TRABAJAR CON EL
            string subResultadoNumeroTransversalesCortarS = Convert.ToString(subResultadoNumeroTransversalesCortar);

            //VALIDO LA LONJITUD DEL RESULTADO
            if (subResultadoNumeroTransversalesCortarS.Length > 7)
            {
                lblNumeroTransversalesCortar.Text = string.Format("{0}", subResultadoNumeroTransversalesCortarS.Substring(0, 7));
            }
            else
            {
                lblNumeroTransversalesCortar.Text = Convert.ToString(subResultadoNumeroTransversalesCortarS);
            }
        }

        public void SubCalculo3_TiempoHH()
        {
            //VALIDO LAS CAJAS DE TEXTO PARA EVITAR ERRORES
            if (lblNumeroLargerosCortar.Text == "" || lblNumeroLargerosCortar == null) { lblNumeroLargerosCortar.Text = "0"; }
            if (lblNumeroTransversalesCortar.Text == "" || lblNumeroTransversalesCortar == null) { lblNumeroTransversalesCortar.Text = "0"; }

            //RECOJO TODOS LOS DATOS NECESARIOS PARA HALLAR MI FORMULA
            double numeroLargerosCortar = Convert.ToDouble(lblNumeroLargerosCortar.Text);
            double numeroTransversalesCortar = Convert.ToDouble(lblNumeroTransversalesCortar.Text);
            double sumaTotalTransLarg = 0;
            double tiempoCorteVarilla = 0.001;
            double medicionMarcacionMalla = 0.07;
            double sumaTiempoCorteMalla = 0;
            double sumaTotal = 0;

            //OPERAR CON LA FORMULA DADA
            sumaTotalTransLarg = numeroLargerosCortar + numeroTransversalesCortar;
            sumaTiempoCorteMalla = sumaTotalTransLarg * tiempoCorteVarilla;
            sumaTotal = medicionMarcacionMalla + sumaTiempoCorteMalla;

            //CONVIERTO A CADENA PARA PODER TRABAJAR CON EL
            string subResultadoTiempoHHS = Convert.ToString(sumaTotal);

            //VALIDO LA LONJITUD DEL RESULTADO
            if (subResultadoTiempoHHS.Length > 7)
            {
                lblTiempoHH.Text = string.Format("{0}", subResultadoTiempoHHS.Substring(0, 7));
            }
            else
            {
                lblTiempoHH.Text = Convert.ToString(subResultadoTiempoHHS);
            }
        }

        public void SubCalculo4_TiempoHH()
        {
            //VALIDO LAS CAJAS DE TEXTO PARA EVITAR ERRORES
            if (lblNumeroLargerosCortar.Text == "" || lblNumeroLargerosCortar == null) { lblNumeroLargerosCortar.Text = "0"; }
            if (lblNumeroTransversalesCortar.Text == "" || lblNumeroTransversalesCortar == null) { lblNumeroTransversalesCortar.Text = "0"; }

            //RECOJO TODOS LOS DATOS NECESARIOS PARA HALLAR MI FORMULA
            double numeroLargerosCortar = Convert.ToDouble(lblNumeroLargerosCortar.Text);
            double numeroTransversalesCortar = Convert.ToDouble(lblNumeroTransversalesCortar.Text);
            double sumaTotalTransLarg = 0;
            double tiempoCorteVarilla = 0.002;
            double medicionMarcacionMalla = 0.065;
            double sumaTiempoCorteMalla = 0;
            double sumaTotal = 0;

            //OPERAR CON LA FORMULA DADA
            sumaTotalTransLarg = numeroLargerosCortar + numeroTransversalesCortar;
            sumaTiempoCorteMalla = sumaTotalTransLarg * tiempoCorteVarilla;
            sumaTotal = medicionMarcacionMalla + sumaTiempoCorteMalla;

            //CONVIERTO A CADENA PARA PODER TRABAJAR CON EL
            string subResultadoTiempoHHS = Convert.ToString(sumaTotal);

            //VALIDO LA LONJITUD DEL RESULTADO
            if (subResultadoTiempoHHS.Length > 7)
            {
                lblTiempoHH.Text = string.Format("{0}", subResultadoTiempoHHS.Substring(0, 7));
            }
            else
            {
                lblTiempoHH.Text = Convert.ToString(subResultadoTiempoHHS);
            }
        }

        public void SubCalculo5_NumeroTotalVarillasPorCantidad()
        {
            //VALIDO LAS CAJAS DE TEXTO PARA EVITAR ERRORES
            if (txtTotalVarillas.Text == "" || txtTotalVarillas == null) { txtTotalVarillas.Text = "0"; }
            if (txtCantidad.Text == "" || txtCantidad == null) { txtCantidad.Text = "0"; }

            //RECOJO TODOS LOS DATOS NECESARIOS PARA HALLAR MI FORMULA
            double cantidad = Convert.ToDouble(txtTotalVarillas.Text);
            double totalVarillas = Convert.ToDouble(txtCantidad.Text);
            double total = 0;

            //OPERAR CON LA FORMULA DADA
            total = cantidad * totalVarillas;

            //CONVIERTO A CADENA PARA PODER TRABAJAR CON EL
            string subResultado = Convert.ToString(total);

            //VALIDO LA LONJITUD DEL RESULTADO
            if (subResultado.Length > 7)
            {
                lblNumeroTotalVarillasPorCantidad.Text = string.Format("{0}", subResultado.Substring(0, 7));
            }
            else
            {
                lblNumeroTotalVarillasPorCantidad.Text = Convert.ToString(subResultado);
            }
        }
        //----------------------------------------------------------------------------------------------

        //VALIDACIÓN PARA SOLO NÚMEROS-----------------------------------------------------------------------------------------
        private void txtCantidad_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar))
            {
                e.Handled = true;
            }
        }

        private void txtSpa_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar))
            {
                e.Handled = true;
            }
        }

        private void txtFl_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar))
            {
                e.Handled = true;
            }
        }


    }
}
