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
    public partial class ModuloCeramicoFundido : Form
    {
        //VARIABLES GLOBALES
        double valorNumeroCeramicos = 0;

        //VARIABLES DE RESULTADOS
        double resultadoAreaModulo = 0;
        double resultadoNumeroCeramico = 0;
        double resultadoDiscoCorte = 0;
        double resultadoAdhesivos = 0;
        double resultadoEspesorPoliuretano = 0;
        double resultadoPoliuretano = 0;
        double resultadoPinturaGloss = 0;
        double resultadoEspesorPlancha = 0;
        double resultadoPlanchaEstructural = 0;
        double resultadoPlatina = 0;
        double resultadoSoldadura = 0;
        double resultadoPorcentajeCIF = 0;
        double resultadoCIFRecalculado = 0;

        public ModuloCeramicoFundido()
        {
            InitializeComponent();
        }

        //Drag Form
        [DllImport("user32.DLL", EntryPoint = "ReleaseCapture")]
        private extern static void ReleaseCapture();

        [DllImport("user32.DLL", EntryPoint = "SendMessage")]
        private extern static void SendMessage(System.IntPtr hWnd, int wMsg, int wParam, int LParam);

        private void btnSalir_Click(object sender, EventArgs e)
        {
            this.Close();
        }

        //INICIO DEL PROGRAMA - CARGA INCIAL DEL FORMUALRIO
        private void ModuloCeramicoFundido_Load(object sender, EventArgs e)
        {
            //CARGA DE COMBOS DE LOS DATOS DE INGRESO
            CargarTipoCeramico();
            CargarEspesorCeramico();
            CargarDiseñoModulo();
            CargarEspesorPlanchaA36();
            CargarTiposPernos();
            CargarPlatinaFijacion();
            CargarTiposTuercas();
            CargarDensidadPoliuretano();
            CargarValorNumeroCeramicos();
            CargarMerma();
            CargarRendimientoPintura();
            CargarDensidadAcero();
            CargarMerma2();
            CargarRangoConversión();
            CargarEspesorPlatina();
        }

        //CARGAR COMBOS - PRINCIPALES-----------------------------------------------------------------------------------
        //CARGA DE TIPOS DE CERAMICOS
        public void CargarTipoCeramico()
        {
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand comando = new SqlCommand("SELECT IdMCFPTipoCeramico, Descripcion   FROM ModuloCeramicoFundidoPernos_TipoCeramico WHERE Estado = 1", con);
            SqlDataAdapter data = new SqlDataAdapter(comando);
            DataTable dt = new DataTable();
            data.Fill(dt);
            cboTipoCeramico.DisplayMember = "Descripcion";
            cboTipoCeramico.ValueMember = "IdDiametrosAlambre";
            cboTipoCeramico.DataSource = dt;
        }

        //CARGA DE ESPESORES DEL CERAMICO
        public void CargarEspesorCeramico()
        {
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand comando = new SqlCommand("SELECT IdMCFPEspesorCeramico, Descripcion, NumeroCeramicoDisco, Combinacion, TiempoHr, TiempoHrLimpieaza, TiempoHrAcabado, TiempoHrAdhesivos FROM ModuloCeramicoFundidoPernos_EspesorCeramico WHERE Estado = 1 ORDER BY (CASE WHEN ISNUMERIC(Descripcion) = 1 THEN CAST (Descripcion AS INT) END)", con);
            SqlDataAdapter data = new SqlDataAdapter(comando);
            DataTable dt = new DataTable();
            data.Fill(dt);
            cboEspesorCeramico.DisplayMember = "Descripcion";
            cboEspesorCeramico.ValueMember = "IdMCFPEspesorCeramico";
            DataRow row = dt.Rows[0];
            txtNumeroCeramicoDiscos.Text = System.Convert.ToString(row["NumeroCeramicoDisco"]);
            txtConbinacion.Text = System.Convert.ToString(row["Combinacion"]);
            txtHHCorteCeramico.Text = System.Convert.ToString(row["TiempoHr"]);
            txtHHLimpiezaCeramico.Text = System.Convert.ToString(row["TiempoHrLimpieaza"]);
            txtHHAcabado.Text = System.Convert.ToString(row["TiempoHrAcabado"]);
            txtHHAdhesivos.Text = System.Convert.ToString(row["TiempoHrAdhesivos"]);
            cboEspesorCeramico.DataSource = dt;
        }

        //RECARGAR DE ESPESORES CERAMICOS AL MOMENTO DE SELECCIONAR OTRO
        private void cboEspesorCeramico_SelectionChangeCommitted(object sender, EventArgs e)
        {
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand comando = new SqlCommand("SELECT IdMCFPEspesorCeramico, Descripcion, NumeroCeramicoDisco, Combinacion, TiempoHr, TiempoHrLimpieaza, TiempoHrAcabado, TiempoHrAdhesivos FROM ModuloCeramicoFundidoPernos_EspesorCeramico WHERE Estado = 1 AND IdMCFPEspesorCeramico = @id ORDER BY (CASE WHEN ISNUMERIC(Descripcion) = 1 THEN CAST (Descripcion AS INT) END)", con);
            comando.Parameters.AddWithValue("@id", System.Convert.ToString(cboEspesorCeramico.SelectedValue));
            SqlDataAdapter data = new SqlDataAdapter(comando);
            DataTable dt = new DataTable();
            data.Fill(dt);

            if (dt.Rows.Count > 0)
            {
                DataRow row = dt.Rows[0];
                txtNumeroCeramicoDiscos.Text = System.Convert.ToString(row["NumeroCeramicoDisco"]);
                txtConbinacion.Text = System.Convert.ToString(row["Combinacion"]);
                txtHHCorteCeramico.Text = System.Convert.ToString(row["TiempoHr"]);
                txtHHLimpiezaCeramico.Text = System.Convert.ToString(row["TiempoHrLimpieaza"]);
                txtHHAcabado.Text = System.Convert.ToString(row["TiempoHrAcabado"]);
                txtHHAdhesivos.Text = System.Convert.ToString(row["TiempoHrAdhesivos"]);
            }
        }

        //CARGA DE CERAMICOS SEGUN ESPESOR
        public void CargarCeramico(int idespesor)
        {
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand comando = new SqlCommand("SELECT IdMCFPCeramico, Descripcion, Largo, Ancho, Precio FROM ModuloCeramicoFundidoPernos_Ceramico WHERE Estado = 1 AND IdEspesorCeramico = @idespesor", con);
            comando.Parameters.AddWithValue("@idespesor", idespesor);
            SqlDataAdapter data = new SqlDataAdapter(comando);
            DataTable dt = new DataTable();
            data.Fill(dt);
            cboCeramico.DisplayMember = "Descripcion";
            cboCeramico.ValueMember = "IdMCFPCeramico";
            DataRow row = dt.Rows[0];
            txtLargoCeramico.Text = System.Convert.ToString(row["Largo"]);
            txtAnchoCeramico.Text = System.Convert.ToString(row["Ancho"]);
            lblPrecioCeramicoSeleccionado.Text = System.Convert.ToString(row["Precio"]);
            cboCeramico.DataSource = dt;
        }

        //RECARGAR CERAMICOS AL MOMENTO DE SELECCIONAR OTRO
        private void cboCeramico_SelectionChangeCommitted(object sender, EventArgs e)
        {
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand comando = new SqlCommand("SELECT IdMCFPCeramico, Descripcion, Largo, Ancho, Precio FROM ModuloCeramicoFundidoPernos_Ceramico WHERE Estado = 1 AND IdMCFPCeramico = @id", con);
            comando.Parameters.AddWithValue("@id", System.Convert.ToString(cboCeramico.SelectedValue));
            SqlDataAdapter data = new SqlDataAdapter(comando);
            DataTable dt = new DataTable();
            data.Fill(dt);

            if (dt.Rows.Count > 0)
            {
                DataRow row = dt.Rows[0];
                txtLargoCeramico.Text = System.Convert.ToString(row["Largo"]);
                txtAnchoCeramico.Text = System.Convert.ToString(row["Ancho"]);
                lblPrecioCeramicoSeleccionado.Text = System.Convert.ToString(row["Precio"]);
            }
        }

        //CARGA DE DISEÑOS DE MODULO
        public void CargarDiseñoModulo()
        {
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand comando = new SqlCommand("SELECT IdMCFPDiseñoModulo, Descripcion FROM [dbo].ModuloCeramicoFundidoPernos_DiseñoModulo WHERE Estado = 1", con);
            SqlDataAdapter data = new SqlDataAdapter(comando);
            DataTable dt = new DataTable();
            data.Fill(dt);
            cboDiseñoModulo.DisplayMember = "Descripcion";
            cboDiseñoModulo.ValueMember = "IdMCFPDiseñoModulo";
            cboDiseñoModulo.DataSource = dt;
        }

        //CARGA DE ESPESOTR DE PLANCHA
        public void CargarEspesorPlanchaA36()
        {
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand comando = new SqlCommand("SELECT IdMCFPEspesorPlanchaA36, Descripcion, Material, Precio FROM [dbo].ModuloCeramicoFundidoPernos_EspesorPlanchaA36 WHERE Estado = 1", con);
            SqlDataAdapter data = new SqlDataAdapter(comando);
            DataTable dt = new DataTable();
            data.Fill(dt);
            cboEspesorPlancha.DisplayMember = "Descripcion";
            cboEspesorPlancha.ValueMember = "IdMCFPEspesorPlanchaA36";
            DataRow row = dt.Rows[0];
            lblMateiralEspesorPlanchaSeleccioanda.Text = System.Convert.ToString(row["Material"]);
            lblPrecioEspsorPlachaSeleccionada.Text = System.Convert.ToString(row["Precio"]);
            cboEspesorPlancha.DataSource = dt;
        }

        //RECARGAR ESPESOR PLANCHA AL MOMENTO DE SELECCIONAR OTRO
        private void cboEspesorPlancha_SelectionChangeCommitted(object sender, EventArgs e)
        {
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand comando = new SqlCommand("SELECT IdMCFPEspesorPlanchaA36, Descripcion, Material, Precio FROM [dbo].ModuloCeramicoFundidoPernos_EspesorPlanchaA36 WHERE Estado = 1 AND IdMCFPEspesorPlanchaA36 = @id", con);
            comando.Parameters.AddWithValue("@id", System.Convert.ToString(cboEspesorPlancha.SelectedValue));
            SqlDataAdapter data = new SqlDataAdapter(comando);
            DataTable dt = new DataTable();
            data.Fill(dt);

            if (dt.Rows.Count > 0)
            {
                DataRow row = dt.Rows[0];
                lblMateiralEspesorPlanchaSeleccioanda.Text = System.Convert.ToString(row["Material"]);
                lblPrecioEspsorPlachaSeleccionada.Text = System.Convert.ToString(row["Precio"]);
            }
        }

        //CARGA DE TIPOS DE PERNOS
        public void CargarTiposPernos()
        {
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand comando = new SqlCommand("SELECT IdMCFPTipoPerno, Descripcion FROM ModuloCeramicoFundidoPernos_TiposPernos WHERE Estado = 1", con);
            SqlDataAdapter data = new SqlDataAdapter(comando);
            DataTable dt = new DataTable();
            data.Fill(dt);
            cboTipoPerno.DisplayMember = "Descripcion";
            cboTipoPerno.ValueMember = "IdMCFPTipoPerno";
            cboTipoPerno.DataSource = dt;
        }

        //CARGA DE DESCRIPCIONES SEGUN TIPO DE PERNO
        public void CargarDescripcionSegunTipoPerno(int idTipoPerno)
        {
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand comando = new SqlCommand("SELECT IdMCFPDescripcion, Descripcion, Precio FROM ModuloCeramicoFundidoPernos_Descripcion WHERE Estado = 1 AND IdMCFPTipoPerno = @idTipoPerno", con);
            comando.Parameters.AddWithValue("@idTipoPerno", idTipoPerno);
            SqlDataAdapter data = new SqlDataAdapter(comando);
            DataTable dt = new DataTable();
            data.Fill(dt);
            cboDescripcion.DisplayMember = "Descripcion";
            cboDescripcion.ValueMember = "IdMCFPDescripcion";
            DataRow row = dt.Rows[0];
            lblPrecioTipoPernoSelecionado.Text = System.Convert.ToString(row["Precio"]);
            cboDescripcion.DataSource = dt;
        }

        //RECARGAR DESCRIPCIÓN AL MOMENTO DE SELECCIONAR OTRO
        private void cboDescripcion_SelectionChangeCommitted(object sender, EventArgs e)
        {
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand comando = new SqlCommand("SELECT IdMCFPDescripcion, Descripcion, Precio FROM ModuloCeramicoFundidoPernos_Descripcion WHERE Estado = 1  AND IdMCFPDescripcion = @id", con);
            comando.Parameters.AddWithValue("@id", System.Convert.ToString(cboDescripcion.SelectedValue));
            SqlDataAdapter data = new SqlDataAdapter(comando);
            DataTable dt = new DataTable();
            data.Fill(dt);

            if (dt.Rows.Count > 0)
            {
                DataRow row = dt.Rows[0];
                lblPrecioTipoPernoSelecionado.Text = System.Convert.ToString(row["Precio"]);
            }
        }

        //CARGA DE TIPOS DE TUERCA
        public void CargarTiposTuercas()
        {
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand comando = new SqlCommand("SELECT IdMCFPTipoTuerca, Descripcion, Precio FROM ModuloCeramicoFundidoPernos_TipoTuerca WHERE Estado = 1", con);
            SqlDataAdapter data = new SqlDataAdapter(comando);
            DataTable dt = new DataTable();
            data.Fill(dt);
            cboTipoTuerca.DisplayMember = "Descripcion";
            cboTipoTuerca.ValueMember = "IdMCFPTipoTuerca";
            DataRow row = dt.Rows[0];
            lblPrecioTipoTercaSeleccioanda.Text = System.Convert.ToString(row["Precio"]);
            cboTipoTuerca.DataSource = dt;
        }

        //RECARGAR TIPO DE TUERCA AL MOMENTO DE SELECCIONAR OTRO
        private void cboTipoTuerca_SelectionChangeCommitted(object sender, EventArgs e)
        {
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand comando = new SqlCommand("SELECT IdMCFPTipoTuerca, Descripcion, Precio FROM ModuloCeramicoFundidoPernos_TipoTuerca WHERE Estado = 1 AND IdMCFPTipoTuerca = @id", con);
            comando.Parameters.AddWithValue("@id", System.Convert.ToString(cboTipoTuerca.SelectedValue));
            SqlDataAdapter data = new SqlDataAdapter(comando);
            DataTable dt = new DataTable();
            data.Fill(dt);

            if (dt.Rows.Count > 0)
            {
                DataRow row = dt.Rows[0];
                lblPrecioTipoTercaSeleccioanda.Text = System.Convert.ToString(row["Precio"]);
            }
        }

        //CARGA DE PLATINA FIJACIÓN
        public void CargarPlatinaFijacion()
        {
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand comando = new SqlCommand("SELECT IdMCFPPlatinaFija, Descripcion FROM ModuloCeramicoFundidoPernos_PlatinaFija WHERE Estado = 1", con);
            SqlDataAdapter data = new SqlDataAdapter(comando);
            DataTable dt = new DataTable();
            data.Fill(dt);
            cboLlavePlatinaFija.DisplayMember = "Descripcion";
            cboLlavePlatinaFija.ValueMember = "IdMCFPPlatinaFija";
            cboLlavePlatinaFija.DataSource = dt;
        }

        //CARGA DEL VALOR SEMIFIJO DENSIDAD POLIURETANO
        public void CargarDensidadPoliuretano()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdMCFPDensidadPoliuretano, Descripcion FROM ModuloCeramicoFundidoPernos_DensidadPoliuretano WHERE Estado = 1 AND IdMCFPDensidadPoliuretano = (SELECT MAX(IdMCFPDensidadPoliuretano) FROM ModuloCeramicoFundidoPernos_DensidadPoliuretano)", con);
            da.Fill(dt);
            datalistadoDensidadPoliuretano.DataSource = dt;
            con.Close();

            txtDensidadPoliuretano.Text = datalistadoDensidadPoliuretano.SelectedCells[1].Value.ToString();
        }

        //CARGA DEL VALOR SEMIFIJO DE SUMA DE NÚMEROS CERAMICOS QUE ESTA DENTRO DE LA FÓRMULA
        public void CargarValorNumeroCeramicos()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdValorNumeroCeramicos, Descripcion FROM ModuloCeramicoFundidoPernos_ValorNumeroCeramicos WHERE Estado = 1 AND IdValorNumeroCeramicos = (SELECT MAX(IdValorNumeroCeramicos) FROM ModuloCeramicoFundidoPernos_ValorNumeroCeramicos)", con);
            da.Fill(dt);
            datalistadoValorNumeroCeramico.DataSource = dt;
            con.Close();

            valorNumeroCeramicos = Convert.ToDouble(datalistadoValorNumeroCeramico.SelectedCells[1].Value.ToString());
        }

        //CARGA DEL VALOR SEMIFIJO MERMA
        public void CargarMerma()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdMCFPMerma, Descripion FROM ModuloCeramicoFundidoPernos_Merma WHERE Estado = 1 AND IdMCFPMerma = (SELECT MAX(IdMCFPMerma) FROM ModuloCeramicoFundidoPernos_Merma)", con);
            da.Fill(dt);
            datalistadoMerma.DataSource = dt;
            con.Close();

            txtMerma.Text = datalistadoMerma.SelectedCells[1].Value.ToString();
        }

        //CARGA DEL VALOR SEMIFIJO MERMA
        public void CargarRendimientoPintura()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdMCFPRendimeintoPintura, Descripcion FROM ModuloCeramicoFundidoPernos_RendimientoPintura WHERE Estado = 1 AND IdMCFPRendimeintoPintura = (SELECT MAX(IdMCFPRendimeintoPintura) FROM ModuloCeramicoFundidoPernos_RendimientoPintura)", con);
            da.Fill(dt);
            datalistadoRendimeintoPintura.DataSource = dt;
            con.Close();

            txtRendimeintoPintura.Text = datalistadoRendimeintoPintura.SelectedCells[1].Value.ToString();
        }

        //CARGA DEL VALOR SEMIFIJO DDENSIDAD ACERO
        public void CargarDensidadAcero()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdMCFPDensidadAcero, Descripcion FROM ModuloCeramicoFundidoPernos_DensidadAcero WHERE Estado = 1 AND IdMCFPDensidadAcero = (SELECT MAX(IdMCFPDensidadAcero) FROM ModuloCeramicoFundidoPernos_DensidadAcero)", con);
            da.Fill(dt);
            datalistadoDensidadAcero.DataSource = dt;
            con.Close();

            txtDensidadAcero.Text = datalistadoDensidadAcero.SelectedCells[1].Value.ToString();
        }

        //CARGA DEL VALOR SEMIFIJO MERMA
        public void CargarMerma2()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdMCFPMerma, Descripcion FROM ModuloCeramicoFundidoPernos_Merma2 WHERE Estado = 1 AND IdMCFPMerma = (SELECT MAX(IdMCFPMerma) FROM ModuloCeramicoFundidoPernos_Merma2)", con);
            da.Fill(dt);
            datalistadoMerma2.DataSource = dt;
            con.Close();

            txtMerma2.Text = datalistadoMerma2.SelectedCells[1].Value.ToString();
        }

        //LISTAR EL RANGO DE VALORES DE CONVERSION
        public void CargarRangoConversión()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdMCFPRangoConversion, RangoInicial, RangoFinal, Valor FROM ModuloCeramicoFundidoPernos_RangoConversion WHERE Estado = 1", con);
            da.Fill(dt);
            datalistadoRangoConversion.DataSource = dt;
            con.Close();
        }

        //CARGA DE ESPESOR PLATINA
        public void CargarEspesorPlatina()
        {
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand comando = new SqlCommand("SELECT IdMCFPEspesorPlatina, Descripcion, Valor FROM ModuloCeramicoFundidoPernos_EspesorPlatina WHERE Estado = 1", con);
            SqlDataAdapter data = new SqlDataAdapter(comando);
            DataTable dt = new DataTable();
            data.Fill(dt);
            cboEspesorPlatina.DisplayMember = "Descripcion";
            cboEspesorPlatina.ValueMember = "IdMCFPEspesorPlatina";
            DataRow row = dt.Rows[0];
            txtValorEspesorPlatina.Text = System.Convert.ToString(row["Valor"]);
            cboEspesorPlatina.DataSource = dt;
        }

        //RECARGAR VALOR DE ESPESOR PLATNA AL MOMENTO DE SELECCIONAR OTRO
        private void cboEspesorPlatina_SelectionChangeCommitted(object sender, EventArgs e)
        {
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand comando = new SqlCommand("SELECT IdMCFPEspesorPlatina, Descripcion, Valor FROM ModuloCeramicoFundidoPernos_EspesorPlatina WHERE Estado = 1 AND IdMCFPEspesorPlatina = @id", con);
            comando.Parameters.AddWithValue("@id", System.Convert.ToString(cboEspesorPlatina.SelectedValue));
            SqlDataAdapter data = new SqlDataAdapter(comando);
            DataTable dt = new DataTable();
            data.Fill(dt);

            if (dt.Rows.Count > 0)
            {
                DataRow row = dt.Rows[0];
                txtValorEspesorPlatina.Text = System.Convert.ToString(row["Valor"]);
            }
        }

        //LISTAR EL RANGO DE VALORES DE CONVERSION
        public void CargarRangoPlatina(int idEspesor)
        {
            DataTable dt = new DataTable();
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand cmd = new SqlCommand();
            cmd = new SqlCommand("BuscarPlatinaSegunEspesorPlatina", con);
            cmd.CommandType = CommandType.StoredProcedure;
            cmd.Parameters.AddWithValue("@idEspesorPlatina", idEspesor);
            SqlDataAdapter da = new SqlDataAdapter(cmd);
            da.Fill(dt);
            datalistadoRangoPlatina.DataSource = dt;
            con.Close();
        }

        //LISTAR LOS FACTORES PARA CALCULAR LAS HORAS HOMBRES DE ESTREUCTURAS METALICAS
        public void CargarRecursosEstructurasMetalicas()
        {
            datalistadoRecursosEstructurasMetalicasVisible.Rows.Clear();

            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdTablaCalculoEstructuraMetalica,TiempoCortePlanchaEntera, CapacidadMaxima, CortePlanchaResultado, /**/TiempoCOrteMetro,CortePlatinaResultado, /**/TiempoMaquinadoPaquete, CantidadPaquete, MaquinadoPlatinasResultado, /**/TiempoArmado, AreaReferenciaArmadi, ArmadoResultado, /**/TiempoSoldadura,AreaReferenciaSoldadura,SoldaduraResultado,/**/TiempoEsmerilladoM2,EsmerilladoResultado,/**/TiempoMarcadoM2,MarcadoResultado,/**/TiempoEnderezadoM2,EnderezadoResultado,Total FROM ModuloCeramicoFundidoPernos_TablaCalculosEstrudturaMetalica WHERE Estado = 1", con);
            da.Fill(dt);
            datalistadoRecursosEstructurasMetalicas.DataSource = dt;
            con.Close();

            foreach (DataGridViewRow row in datalistadoRecursosEstructurasMetalicas.Rows)
            {
                //CREACIÓN Y RECOLECCIÓN DE VARIABLES PARA 
                string factor1CortePlatinaEntera = row.Cells[1].Value.ToString();
                string factor2CapacidadMaximo = row.Cells[2].Value.ToString();
                string CortePlanchaResultado = "";

                string factor4TiempoCorteMetro = row.Cells[4].Value.ToString();
                string CortePlatinaResultado = "";

                string factor6TiempoMaquinaPaquete = row.Cells[6].Value.ToString();
                string factor7CantidadPaquete = row.Cells[7].Value.ToString();
                string MaquinaPlatinaResultado = "";

                string factor9TiempoArmado = row.Cells[9].Value.ToString();
                string factor10AreaReferencialAramado = row.Cells[10].Value.ToString();
                string ArmadoResultado = "";

                string factor12TiempoSoldadura = row.Cells[12].Value.ToString();
                string factor13AreaReferenciaSoldadura = row.Cells[13].Value.ToString();
                string SoldaduraResultado = "";

                string factor15TimepoEsmeriladoM2 = row.Cells[15].Value.ToString();
                string esperiladoResultado = "";

                string factor17TiempoMarcadoM2 = row.Cells[17].Value.ToString();
                string MarcadoResultado = "";

                string factor19TiempoEnderezadoM2 = row.Cells[19].Value.ToString();
                string EnderezadoResultado = "";

                string Total = "";

                //CALCULOS Y LLENADO CON LOS RESULTADO
                //PRIMER RESULTARO
                if (txtAreaModulo.Text == "" || txtAreaModulo == null) { txtAreaModulo.Text = "0"; }

                double areaModulo = Convert.ToDouble(txtAreaModulo.Text);
                double cortePlanchaResultadoS = Convert.ToDouble(factor1CortePlatinaEntera) / (Convert.ToDouble(factor2CapacidadMaximo) / areaModulo);
                cortePlanchaResultadoS = Math.Round(cortePlanchaResultadoS, 2);
                string cortePlanchaResultadoSS = Convert.ToString(cortePlanchaResultadoS);

                //SEGUNDO RESULTARO
                if (txtLargoPlatina.Text == "" || txtLargoPlatina == null) { txtLargoPlatina.Text = "0"; }

                double largoPlatina = Convert.ToDouble(txtLargoPlatina.Text);
                double cortePlatinaResultadoS = (largoPlatina / 1000) * Convert.ToDouble(factor4TiempoCorteMetro);
                cortePlatinaResultadoS = Math.Round(cortePlatinaResultadoS, 2);
                string cortePlatinaResultadoSS = Convert.ToString(cortePlatinaResultadoS);

                //TERCER RESULTARO
                string maquinadoPlatinaResultadoSS = "";
                double maquinadoPlatinaResultadoS = 0;
                if (cboLlavePlatinaFija.Text == "SI")
                {
                    maquinadoPlatinaResultadoS = (2 * Convert.ToDouble(factor6TiempoMaquinaPaquete)) / Convert.ToDouble(factor7CantidadPaquete);
                    maquinadoPlatinaResultadoS = Math.Round(maquinadoPlatinaResultadoS, 2);
                    maquinadoPlatinaResultadoSS = Convert.ToString(maquinadoPlatinaResultadoS);
                }
                else
                {
                    maquinadoPlatinaResultadoS = 0;
                    maquinadoPlatinaResultadoSS = "0";
                }

                //CUARTO RESULTARO
                if (txtAreaModulo.Text == "" || txtAreaModulo == null) { txtAreaModulo.Text = "0"; }

                double areaModulo2 = Convert.ToDouble(txtAreaModulo.Text);
                double ArmadoResultadoS = (areaModulo2 * Convert.ToDouble(factor9TiempoArmado)) / Convert.ToDouble(factor10AreaReferencialAramado);
                ArmadoResultadoS = Math.Round(ArmadoResultadoS, 2);
                string ArmadoResultadoSS = Convert.ToString(ArmadoResultadoS);

                //QUINTO RESULTARO
                if (txtAreaModulo.Text == "" || txtAreaModulo == null) { txtAreaModulo.Text = "0"; }

                double areaModulo3 = Convert.ToDouble(txtAreaModulo.Text);
                double SoldaduraResultadoS = (areaModulo3 * Convert.ToDouble(factor12TiempoSoldadura)) / Convert.ToDouble(factor13AreaReferenciaSoldadura);
                SoldaduraResultadoS = Math.Round(SoldaduraResultadoS, 2);
                string SoldaduraResultadoSS = Convert.ToString(SoldaduraResultadoS);

                //SEXTO RESULTARO
                if (txtAreaModulo.Text == "" || txtAreaModulo == null) { txtAreaModulo.Text = "0"; }

                double areaModulo4 = Convert.ToDouble(txtAreaModulo.Text);
                double esperiladoResultadoS = areaModulo4 * Convert.ToDouble(factor15TimepoEsmeriladoM2);
                esperiladoResultadoS = Math.Round(esperiladoResultadoS, 2);
                string esperiladoResultadoSS = Convert.ToString(esperiladoResultadoS);

                //SETIMO RESULTARO
                if (txtAreaModulo.Text == "" || txtAreaModulo == null) { txtAreaModulo.Text = "0"; }

                double areaModulo5 = Convert.ToDouble(txtAreaModulo.Text);
                double marcadoResultadoS = areaModulo5 * Convert.ToDouble(factor17TiempoMarcadoM2);
                marcadoResultadoS = Math.Round(marcadoResultadoS, 2);
                string marcadoResultadoSS = Convert.ToString(marcadoResultadoS);

                //OCTABO RESULTARO
                if (txtAreaModulo.Text == "" || txtAreaModulo == null) { txtAreaModulo.Text = "0"; }

                double areaModulo6 = Convert.ToDouble(txtAreaModulo.Text);
                double enderezadoResultadoS = areaModulo6 * Convert.ToDouble(factor19TiempoEnderezadoM2);
                enderezadoResultadoS = Math.Round(enderezadoResultadoS, 2);
                string enderezadoResultadoSS = Convert.ToString(enderezadoResultadoS);

                //TOTAL RESULTADO
                double totalS = cortePlanchaResultadoS + cortePlatinaResultadoS + maquinadoPlatinaResultadoS + ArmadoResultadoS + SoldaduraResultadoS + esperiladoResultadoS + marcadoResultadoS + enderezadoResultadoS;
                Total = Convert.ToString(totalS);

                //MOSTRAR Y COLOCAR LOS VALORES
                datalistadoRecursosEstructurasMetalicasVisible.Rows.Add(new[] { factor1CortePlatinaEntera, factor2CapacidadMaximo, cortePlanchaResultadoSS, 
                    /**/ factor4TiempoCorteMetro, cortePlatinaResultadoSS, 
                    /**/ factor6TiempoMaquinaPaquete, factor7CantidadPaquete, maquinadoPlatinaResultadoSS, 
                    /**/factor9TiempoArmado, factor10AreaReferencialAramado, ArmadoResultadoSS, 
                    /**/factor12TiempoSoldadura, factor13AreaReferenciaSoldadura, SoldaduraResultadoSS, 
                    /**/factor15TimepoEsmeriladoM2, esperiladoResultadoSS,
                    /**/factor17TiempoMarcadoM2, marcadoResultadoSS,
                    /**/factor19TiempoEnderezadoM2, enderezadoResultadoSS, 
                    /**/Total });
            }
        }

        //LISTAR LOS FACTORES PARA CALCULAR LAS HORAS HOMBRES DE CERAMICOS
        public void CargarRecursosCeramico()
        {
            datalistadoRecursosCeramicoVisible.Rows.Clear();

            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdTableCalculoCeramico,TiempoCorte, NumeroCortesCeramico, CorteCeramicoResultado, /**/Tiempo1M2,GranalladoResultado, /**/TiempoLimpieza, NumeroCeramicos, LimpiezaCeramicoResultado, /**/TiempoPintado, NumeroCeramicos2, PintadoAdhesivosResultado, /**/Tiempo1M22,PintadoPlachaResultado, /**/TiempoFundicionMersa,CapacidadMesa,AreaModulo,NumeroOperarios,FundicionResultado/**/TiempoAcabado,AreaModulo2,AcabadoResultado/**/,Total FROM ModuloCeramicoFundidoPernos_TablaCalculosCeramico WHERE Estado = 1", con);
            da.Fill(dt);
            datalistadoRecursosCeramicos.DataSource = dt;
            con.Close();

            //CREACIÓN Y RECOLECCIÓN DE VARIABLES PARA 
            foreach (DataGridViewRow row in datalistadoRecursosCeramicos.Rows)
            {
                string factor1TiempoCorte = "";
                string factor2NumeroCorteCeramico = "";
                string CorteCeramicoResultado = "";

                string factor4Tiempo1M2 = row.Cells[4].Value.ToString();
                string GranalladoResultado = "";

                string factor6TiempoLimpieza = "";
                string factor7NumeroCeramicos = "";
                string LimpiezaCeramicoResultado = "";

                string factor9TiempoPintado = "";
                string factor10NumeroCeramicoss2 = "";
                string PintadoAdhesivosResultado = "";

                string factor12Tiempo1M22 = row.Cells[12].Value.ToString();
                string PintadoPlanchaResultado = "";

                string factor14TiempoFundicionMesa = row.Cells[14].Value.ToString();
                string factor15CapacidadMesa = row.Cells[15].Value.ToString();
                string factor16AreaModulo = "";
                string factor17NumeroOperarios = row.Cells[17].Value.ToString();
                string FundicionResultado = "";

                string tiempoAcabado = "";
                string factor16AreaModulo2 = "";
                string AcabadoResultado = "";

                string Total = "";

                //CALCULOS Y LLENADO CON LOS RESULTADO
                //PRIMER RESULTARO
                if (txtHHCorteCeramico.Text == "" || txtHHCorteCeramico == null) { txtHHCorteCeramico.Text = "0"; }
                if (txtNumeroCortesCeramico.Text == "" || txtNumeroCortesCeramico == null) { txtNumeroCortesCeramico.Text = "0"; }

                double hhCorteCeramico = Convert.ToDouble(txtHHCorteCeramico.Text);
                double numeroCortesCeramicos = Convert.ToDouble(txtNumeroCortesCeramico.Text);
                double CorteCeramicoResultadoS = hhCorteCeramico * numeroCortesCeramicos;

                CorteCeramicoResultadoS = Math.Round(CorteCeramicoResultadoS, 2);
                CorteCeramicoResultado = Convert.ToString(CorteCeramicoResultadoS);

                factor1TiempoCorte = Convert.ToString(hhCorteCeramico);
                factor2NumeroCorteCeramico = Convert.ToString(numeroCortesCeramicos);

                //SEGUNDO RESULTARO
                if (txtAreaModulo.Text == "" || txtAreaModulo == null) { txtAreaModulo.Text = "0"; }

                double areaModulo = Convert.ToDouble(txtAreaModulo.Text);
                double GranalladoResultadoS = areaModulo * Convert.ToDouble(factor4Tiempo1M2);

                GranalladoResultadoS = Math.Round(GranalladoResultadoS, 2);
                GranalladoResultado = Convert.ToString(GranalladoResultadoS);

                //TERCERO RESULTARO
                if (txtHHLimpiezaCeramico.Text == "" || txtHHLimpiezaCeramico == null) { txtHHLimpiezaCeramico.Text = "0"; }
                if (txtResultadoNumeroCeramicos.Text == "" || txtResultadoNumeroCeramicos == null) { txtResultadoNumeroCeramicos.Text = "0"; }

                double hhLimpiezaCeramico = Convert.ToDouble(txtHHLimpiezaCeramico.Text);
                double numeroCeramicos = Convert.ToDouble(txtResultadoNumeroCeramicos.Text);
                double LimpiezaCeramicoResultadoS = hhLimpiezaCeramico * numeroCeramicos;

                LimpiezaCeramicoResultadoS = Math.Round(LimpiezaCeramicoResultadoS, 2);
                LimpiezaCeramicoResultado = Convert.ToString(LimpiezaCeramicoResultadoS);

                factor6TiempoLimpieza = Convert.ToString(hhLimpiezaCeramico);
                factor7NumeroCeramicos = Convert.ToString(numeroCeramicos);

                //CUARTO RESULTARO
                if (txtHHAdhesivos.Text == "" || txtHHAdhesivos == null) { txtHHAdhesivos.Text = "0"; }
                if (txtResultadoNumeroCeramicos.Text == "" || txtResultadoNumeroCeramicos == null) { txtResultadoNumeroCeramicos.Text = "0"; }

                double hhAdhesivos = Convert.ToDouble(txtHHAdhesivos.Text);
                double numeroCeramicos2 = Convert.ToDouble(txtResultadoNumeroCeramicos.Text);
                double PintadoAdhesivosResultadoS = hhAdhesivos * numeroCeramicos2;

                PintadoAdhesivosResultadoS = Math.Round(PintadoAdhesivosResultadoS, 2);
                PintadoAdhesivosResultado = Convert.ToString(PintadoAdhesivosResultadoS);

                factor9TiempoPintado = Convert.ToString(hhAdhesivos);
                factor10NumeroCeramicoss2 = Convert.ToString(numeroCeramicos2);

                //QUINTO RESULTARO
                if (txtAreaModulo.Text == "" || txtAreaModulo == null) { txtAreaModulo.Text = "0"; }

                double areaModulo2 = Convert.ToDouble(txtAreaModulo.Text);
                double PintadoPlanchaResultadoS = areaModulo2 * Convert.ToDouble(factor12Tiempo1M22);

                PintadoPlanchaResultadoS = Math.Round(PintadoPlanchaResultadoS, 2);
                PintadoPlanchaResultado = Convert.ToString(PintadoPlanchaResultadoS);

                //SEXTO RESULTARO
                if (txtAreaModulo.Text == "" || txtAreaModulo == null) { txtAreaModulo.Text = "0"; }

                double areaModulo3 = Convert.ToDouble(txtAreaModulo.Text);
                double FundicionResultadoS = Convert.ToDouble(factor14TiempoFundicionMesa) / (Convert.ToDouble(factor15CapacidadMesa) / areaModulo3) * Convert.ToDouble(factor17NumeroOperarios);
                FundicionResultadoS = Math.Round(FundicionResultadoS, 2);
                FundicionResultado = Convert.ToString(FundicionResultadoS);

                factor16AreaModulo = Convert.ToString(areaModulo3);

                //SETIMO RESULTARO
                if (txtHHAcabado.Text == "" || txtHHAcabado == null) { txtHHAcabado.Text = "0"; }
                if (txtAreaModulo.Text == "" || txtAreaModulo == null) { txtAreaModulo.Text = "0"; }

                double acabado = Convert.ToDouble(txtHHAcabado.Text);
                double areaModulo4 = Convert.ToDouble(txtAreaModulo.Text);

                double AcabadoResultadoS = acabado * areaModulo4;
                AcabadoResultadoS = Math.Round(AcabadoResultadoS, 2);
                AcabadoResultado = Convert.ToString(AcabadoResultadoS);

                tiempoAcabado = Convert.ToString(acabado);
                factor16AreaModulo2 = Convert.ToString(areaModulo4);

                //TOTAL RESULTADO
                double totalS = Convert.ToDouble(CorteCeramicoResultado) + Convert.ToDouble(GranalladoResultado) + Convert.ToDouble(LimpiezaCeramicoResultado) + Convert.ToDouble(PintadoAdhesivosResultado) + Convert.ToDouble(PintadoPlanchaResultado) + Convert.ToDouble(FundicionResultado) + Convert.ToDouble(AcabadoResultado);
                Total = Convert.ToString(totalS);

                //MOSTRAR Y COLOCAR LOS VALORES
                datalistadoRecursosCeramicoVisible.Rows.Add(new[] { factor1TiempoCorte, factor2NumeroCorteCeramico, CorteCeramicoResultado, 
                    /**/ factor4Tiempo1M2, GranalladoResultado, 
                    /**/factor6TiempoLimpieza, factor7NumeroCeramicos, LimpiezaCeramicoResultado,
                    /**/factor9TiempoPintado, factor10NumeroCeramicoss2, PintadoAdhesivosResultado,
                    /**/factor12Tiempo1M22, PintadoPlanchaResultado,
                    /**/factor14TiempoFundicionMesa, factor15CapacidadMesa, factor16AreaModulo, factor17NumeroOperarios, FundicionResultado,
                    /**/tiempoAcabado, factor16AreaModulo2, AcabadoResultado, factor17NumeroOperarios,
                    /**/Total});
            }
        }

        //LISTAR LOS FACTORES PARA CALCULAR EL COSTO DE MATERIA PRIMA DIRECTA
        public void CargarRecursosCostoMateriPrimaDirecta()
        {
            string FactorCodigo = "";
            string FactorDescripcion = "";
            string FactorMagnitud = "";
            string FactorCantidad = "";
            string FactorPrecio = "";
            string FactorTotal = "";

            double total1 = 0;
            double total2 = 0;
            double total3 = 0;
            double total4 = 0;
            double total5 = 0;
            double total6 = 0;
            double total7 = 0;
            double total8 = 0;
            double total9 = 0;
            double total10 = 0;

            datalistadoRecurosCostosMateriPrimaDirectoVisible1.Rows.Clear();

            //PRIMERA PARTE----------------------------------------------------
            DataTable dt1 = new DataTable();
            SqlDataAdapter da1;
            SqlConnection con1 = new SqlConnection();
            con1.ConnectionString = Conexion.conexion;
            con1.Open();
            da1 = new SqlDataAdapter("SELECT IdTablaCalculosCostoMateriaPrimaDirecta,Codigo,Descripcion,Magnitud,Cantidad,Precio,Total  FROM ModuloCeramicoFundidoPernos_TablaCalculosCostoMateriaPrimaDirecto WHERE Estado = 1 AND Orden = 1", con1);
            da1.Fill(dt1);
            datalistadoRecurosCostosMateriPrimaDirecto1.DataSource = dt1;
            con1.Close();

            //CREACIÓN Y RECOLECCIÓN DE VARIABLES PARA 
            FactorCodigo = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[1].Value.ToString();
            FactorDescripcion = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[2].Value.ToString();
            FactorMagnitud = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[3].Value.ToString();
            FactorCantidad = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[4].Value.ToString();
            FactorPrecio = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[5].Value.ToString();
            FactorTotal = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[6].Value.ToString();

            //OPERACION NUMERO 1
            if (txtResultadoNumeroCeramicos.Text == "" || txtResultadoNumeroCeramicos == null) { txtResultadoNumeroCeramicos.Text = "0"; }
            if (lblPrecioCeramicoSeleccionado.Text == "" || lblPrecioCeramicoSeleccionado == null) { lblPrecioCeramicoSeleccionado.Text = "0"; }

            double cantidad1 = Convert.ToDouble(txtResultadoNumeroCeramicos.Text);
            double precio1 = Convert.ToDouble(lblPrecioCeramicoSeleccionado.Text);
            double resultadoFinal1 = cantidad1 * precio1;

            //FactorCodigo
            FactorDescripcion = cboCeramico.Text;
            //FactorMagnitud
            FactorCantidad = Convert.ToString(cantidad1);
            FactorPrecio = Convert.ToString(precio1);
            FactorTotal = Convert.ToString(resultadoFinal1);
            total1 = resultadoFinal1;

            datalistadoRecurosCostosMateriPrimaDirectoVisible1.Rows.Add(new[] { FactorCodigo, FactorDescripcion, FactorMagnitud, FactorCantidad, FactorPrecio, FactorTotal });

            //SEGUNDA PARTE------------------------------------------------
            DataTable dt2 = new DataTable();
            SqlDataAdapter da2;
            SqlConnection con2 = new SqlConnection();
            con2.ConnectionString = Conexion.conexion;
            con2.Open();
            da2 = new SqlDataAdapter("SELECT IdTablaCalculosCostoMateriaPrimaDirecta,Codigo,Descripcion,Magnitud,Cantidad,Precio,Total  FROM ModuloCeramicoFundidoPernos_TablaCalculosCostoMateriaPrimaDirecto WHERE Estado = 1 AND Orden = 2", con2);
            da2.Fill(dt2);
            datalistadoRecurosCostosMateriPrimaDirecto1.DataSource = dt2;
            con2.Close();

            //CREACIÓN Y RECOLECCIÓN DE VARIABLES PARA 
            FactorCodigo = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[1].Value.ToString();
            FactorDescripcion = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[2].Value.ToString();
            FactorMagnitud = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[3].Value.ToString();
            FactorCantidad = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[4].Value.ToString();
            FactorPrecio = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[5].Value.ToString();
            FactorTotal = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[6].Value.ToString();

            //OPERACION NUMERO 2
            if (txtResultadoDiscoCorte.Text == "" || txtResultadoDiscoCorte == null) { txtResultadoDiscoCorte.Text = "0"; }

            double cantidad2 = Convert.ToDouble(txtResultadoDiscoCorte.Text);
            double resultadoFinal2 = cantidad2 * Convert.ToDouble(FactorPrecio);

            //FactorCodigo
            //FactorDescripcion = cboCeramico.Text;
            //FactorMagnitud
            FactorCantidad = Convert.ToString(cantidad2);
            //FactorPrecio
            FactorTotal = Convert.ToString(resultadoFinal2);
            total2 = resultadoFinal2;

            datalistadoRecurosCostosMateriPrimaDirectoVisible1.Rows.Add(new[] { FactorCodigo, FactorDescripcion, FactorMagnitud, FactorCantidad, FactorPrecio, FactorTotal });

            //TERCERA PARTE------------------------------------------------
            DataTable dt3 = new DataTable();
            SqlDataAdapter da3;
            SqlConnection con3 = new SqlConnection();
            con3.ConnectionString = Conexion.conexion;
            con3.Open();
            da3 = new SqlDataAdapter("SELECT IdTablaCalculosCostoMateriaPrimaDirecta,Codigo,Descripcion,Magnitud,Cantidad,Precio,Total  FROM ModuloCeramicoFundidoPernos_TablaCalculosCostoMateriaPrimaDirecto WHERE Estado = 1 AND Orden = 3", con3);
            da3.Fill(dt3);
            datalistadoRecurosCostosMateriPrimaDirecto1.DataSource = dt3;
            con3.Close();

            //CREACIÓN Y RECOLECCIÓN DE VARIABLES PARA 
            FactorCodigo = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[1].Value.ToString();
            FactorDescripcion = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[2].Value.ToString();
            FactorMagnitud = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[3].Value.ToString();
            FactorCantidad = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[4].Value.ToString();
            FactorPrecio = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[5].Value.ToString();
            FactorTotal = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[6].Value.ToString();

            //OPERACION NUMERO 3
            if (txtResultadoAdhesivos.Text == "" || txtResultadoAdhesivos == null) { txtResultadoAdhesivos.Text = "0"; }

            double cantidad3 = Convert.ToDouble(txtResultadoAdhesivos.Text);
            double resultadoFinal3 = cantidad3 * Convert.ToDouble(FactorPrecio);

            //FactorCodigo
            //FactorDescripcion = cboCeramico.Text;
            //FactorMagnitud
            FactorCantidad = Convert.ToString(cantidad3);
            //FactorPrecio
            FactorTotal = Convert.ToString(resultadoFinal3);
            total3 = resultadoFinal3;

            datalistadoRecurosCostosMateriPrimaDirectoVisible1.Rows.Add(new[] { FactorCodigo, FactorDescripcion, FactorMagnitud, FactorCantidad, FactorPrecio, FactorTotal });

            //CUARTA PARTE------------------------------------------------
            DataTable dt4 = new DataTable();
            SqlDataAdapter da4;
            SqlConnection con4 = new SqlConnection();
            con4.ConnectionString = Conexion.conexion;
            con4.Open();
            da4 = new SqlDataAdapter("SELECT IdTablaCalculosCostoMateriaPrimaDirecta,Codigo,Descripcion,Magnitud,Cantidad,Precio,Total  FROM ModuloCeramicoFundidoPernos_TablaCalculosCostoMateriaPrimaDirecto WHERE Estado = 1 AND Orden = 4", con4);
            da4.Fill(dt4);
            datalistadoRecurosCostosMateriPrimaDirecto1.DataSource = dt4;
            con4.Close();

            //CREACIÓN Y RECOLECCIÓN DE VARIABLES PARA 
            FactorCodigo = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[1].Value.ToString();
            FactorDescripcion = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[2].Value.ToString();
            FactorMagnitud = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[3].Value.ToString();
            FactorCantidad = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[4].Value.ToString();
            FactorPrecio = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[5].Value.ToString();
            FactorTotal = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[6].Value.ToString();

            //OPERACION NUMERO 4
            if (txtResultadoPoliuretano.Text == "" || txtResultadoPoliuretano == null) { txtResultadoPoliuretano.Text = "0"; }

            double cantidad4 = Convert.ToDouble(txtResultadoPoliuretano.Text);
            double resultadoFinal4 = cantidad4 * Convert.ToDouble(FactorPrecio);

            //FactorCodigo
            //FactorDescripcion = cboCeramico.Text;
            //FactorMagnitud
            FactorCantidad = Convert.ToString(cantidad4);
            //FactorPrecio
            FactorTotal = Convert.ToString(resultadoFinal4);
            total4 = resultadoFinal4;

            datalistadoRecurosCostosMateriPrimaDirectoVisible1.Rows.Add(new[] { FactorCodigo, FactorDescripcion, FactorMagnitud, FactorCantidad, FactorPrecio, FactorTotal });

            //QUINTA PARTE------------------------------------------------
            DataTable dt5 = new DataTable();
            SqlDataAdapter da5;
            SqlConnection con5 = new SqlConnection();
            con5.ConnectionString = Conexion.conexion;
            con5.Open();
            da5 = new SqlDataAdapter("SELECT IdTablaCalculosCostoMateriaPrimaDirecta,Codigo,Descripcion,Magnitud,Cantidad,Precio,Total  FROM ModuloCeramicoFundidoPernos_TablaCalculosCostoMateriaPrimaDirecto WHERE Estado = 1 AND Orden = 5", con5);
            da5.Fill(dt5);
            datalistadoRecurosCostosMateriPrimaDirecto1.DataSource = dt5;
            con5.Close();

            //CREACIÓN Y RECOLECCIÓN DE VARIABLES PARA 
            FactorCodigo = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[1].Value.ToString();
            FactorDescripcion = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[2].Value.ToString();
            FactorMagnitud = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[3].Value.ToString();
            FactorCantidad = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[4].Value.ToString();
            FactorPrecio = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[5].Value.ToString();
            FactorTotal = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[6].Value.ToString();

            //OPERACION NUMERO 5
            if (txtResultadoPinturaGloss.Text == "" || txtResultadoPinturaGloss == null) { txtResultadoPinturaGloss.Text = "0"; }

            double cantidad5 = Convert.ToDouble(txtResultadoPinturaGloss.Text);
            double resultadoFinal5 = cantidad5 * Convert.ToDouble(FactorPrecio);

            //FactorCodigo
            //FactorDescripcion = cboCeramico.Text;
            //FactorMagnitud
            FactorCantidad = Convert.ToString(cantidad5);
            //FactorPrecio
            FactorTotal = Convert.ToString(resultadoFinal5);
            total5 = resultadoFinal5;

            datalistadoRecurosCostosMateriPrimaDirectoVisible1.Rows.Add(new[] { FactorCodigo, FactorDescripcion, FactorMagnitud, FactorCantidad, FactorPrecio, FactorTotal });

            //SEXTA PARTE------------------------------------------------
            DataTable dt6 = new DataTable();
            SqlDataAdapter da6;
            SqlConnection con6 = new SqlConnection();
            con6.ConnectionString = Conexion.conexion;
            con6.Open();
            da6 = new SqlDataAdapter("SELECT IdTablaCalculosCostoMateriaPrimaDirecta,Codigo,Descripcion,Magnitud,Cantidad,Precio,Total  FROM ModuloCeramicoFundidoPernos_TablaCalculosCostoMateriaPrimaDirecto WHERE Estado = 1 AND Orden = 6", con6);
            da6.Fill(dt6);
            datalistadoRecurosCostosMateriPrimaDirecto1.DataSource = dt6;
            con6.Close();

            //CREACIÓN Y RECOLECCIÓN DE VARIABLES PARA 
            FactorCodigo = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[1].Value.ToString();
            FactorDescripcion = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[2].Value.ToString();
            FactorMagnitud = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[3].Value.ToString();
            FactorCantidad = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[4].Value.ToString();
            FactorPrecio = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[5].Value.ToString();
            FactorTotal = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[6].Value.ToString();

            //OPERACION NUMERO 6
            if (txtResultadoPlanchaEstructurada.Text == "" || txtResultadoPlanchaEstructurada == null) { txtResultadoPlanchaEstructurada.Text = "0"; }
            if (lblPrecioEspsorPlachaSeleccionada.Text == "" || lblPrecioEspsorPlachaSeleccionada == null) { lblPrecioEspsorPlachaSeleccionada.Text = "0"; }

            double cantidad6 = Convert.ToDouble(txtResultadoPlanchaEstructurada.Text);
            double precio6 = Convert.ToDouble(lblPrecioEspsorPlachaSeleccionada.Text);
            double resultadoFinal6 = cantidad6 * precio6;

            //FactorCodigo
            FactorDescripcion = lblMateiralEspesorPlanchaSeleccioanda.Text;
            //FactorMagnitud
            FactorCantidad = Convert.ToString(cantidad6);
            FactorPrecio = Convert.ToString(precio6);
            FactorTotal = Convert.ToString(resultadoFinal6);
            total6 = resultadoFinal6;

            datalistadoRecurosCostosMateriPrimaDirectoVisible1.Rows.Add(new[] { FactorCodigo, FactorDescripcion, FactorMagnitud, FactorCantidad, FactorPrecio, FactorTotal });

            //SETIMA PARTE------------------------------------------------
            DataTable dt7 = new DataTable();
            SqlDataAdapter da7;
            SqlConnection con7 = new SqlConnection();
            con7.ConnectionString = Conexion.conexion;
            con7.Open();
            da7 = new SqlDataAdapter("SELECT IdTablaCalculosCostoMateriaPrimaDirecta,Codigo,Descripcion,Magnitud,Cantidad,Precio,Total  FROM ModuloCeramicoFundidoPernos_TablaCalculosCostoMateriaPrimaDirecto WHERE Estado = 1 AND Orden = 7", con7);
            da7.Fill(dt7);
            datalistadoRecurosCostosMateriPrimaDirecto1.DataSource = dt7;
            con7.Close();

            //CREACIÓN Y RECOLECCIÓN DE VARIABLES PARA 
            FactorCodigo = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[1].Value.ToString();
            FactorDescripcion = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[2].Value.ToString();
            FactorMagnitud = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[3].Value.ToString();
            FactorCantidad = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[4].Value.ToString();
            FactorPrecio = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[5].Value.ToString();
            FactorTotal = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[6].Value.ToString();

            //OPERACION NUMERO 7
            if (txtResultadoPlatina.Text == "" || txtResultadoPlatina == null) { txtResultadoPlatina.Text = "0"; }
            if (lblPrecioPlatinaIngresadaRango.Text == "" || lblPrecioPlatinaIngresadaRango == null) { lblPrecioPlatinaIngresadaRango.Text = "0"; }

            double cantidad7 = Convert.ToDouble(txtResultadoPlatina.Text);
            double precio7 = Convert.ToDouble(lblPrecioPlatinaIngresadaRango.Text);
            double resultadoFinal7 = cantidad7 * precio7;

            //FactorCodigo
            FactorDescripcion = txtPlatinaDescripcionDato.Text;
            //FactorMagnitud
            FactorCantidad = Convert.ToString(cantidad7);
            FactorPrecio = Convert.ToString(precio7);
            FactorTotal = Convert.ToString(resultadoFinal7);
            total7 = resultadoFinal7;

            datalistadoRecurosCostosMateriPrimaDirectoVisible1.Rows.Add(new[] { FactorCodigo, FactorDescripcion, FactorMagnitud, FactorCantidad, FactorPrecio, FactorTotal });

            //OCTABP PARTE------------------------------------------------
            DataTable dt8 = new DataTable();
            SqlDataAdapter da8;
            SqlConnection con8 = new SqlConnection();
            con8.ConnectionString = Conexion.conexion;
            con8.Open();
            da8 = new SqlDataAdapter("SELECT IdTablaCalculosCostoMateriaPrimaDirecta,Codigo,Descripcion,Magnitud,Cantidad,Precio,Total  FROM ModuloCeramicoFundidoPernos_TablaCalculosCostoMateriaPrimaDirecto WHERE Estado = 1 AND Orden = 8", con8);
            da8.Fill(dt8);
            datalistadoRecurosCostosMateriPrimaDirecto1.DataSource = dt8;
            con8.Close();

            //CREACIÓN Y RECOLECCIÓN DE VARIABLES PARA 
            FactorCodigo = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[1].Value.ToString();
            FactorDescripcion = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[2].Value.ToString();
            FactorMagnitud = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[3].Value.ToString();
            FactorCantidad = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[4].Value.ToString();
            FactorPrecio = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[5].Value.ToString();
            FactorTotal = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[6].Value.ToString();

            //OPERACION NUMERO 8
            if (txtNumeroPernos.Text == "" || txtNumeroPernos == null) { txtNumeroPernos.Text = "0"; }
            if (lblPrecioTipoPernoSelecionado.Text == "" || lblPrecioTipoPernoSelecionado == null) { lblPrecioTipoPernoSelecionado.Text = "0"; }

            double cantidad8 = Convert.ToDouble(txtNumeroPernos.Text);
            double precio8 = Convert.ToDouble(lblPrecioTipoPernoSelecionado.Text);
            double resultadoFinal8 = cantidad8 * precio8;

            //FactorCodigo
            FactorDescripcion = cboDescripcion.Text;
            //FactorMagnitud
            FactorCantidad = Convert.ToString(cantidad8);
            FactorPrecio = Convert.ToString(precio8);
            FactorTotal = Convert.ToString(resultadoFinal8);
            total8 = resultadoFinal8;

            datalistadoRecurosCostosMateriPrimaDirectoVisible1.Rows.Add(new[] { FactorCodigo, FactorDescripcion, FactorMagnitud, FactorCantidad, FactorPrecio, FactorTotal });

            //NOVENA PARTE------------------------------------------------
            DataTable dt9 = new DataTable();
            SqlDataAdapter da9;
            SqlConnection con9 = new SqlConnection();
            con9.ConnectionString = Conexion.conexion;
            con9.Open();
            da9 = new SqlDataAdapter("SELECT IdTablaCalculosCostoMateriaPrimaDirecta,Codigo,Descripcion,Magnitud,Cantidad,Precio,Total  FROM ModuloCeramicoFundidoPernos_TablaCalculosCostoMateriaPrimaDirecto WHERE Estado = 1 AND Orden = 9", con9);
            da9.Fill(dt9);
            datalistadoRecurosCostosMateriPrimaDirecto1.DataSource = dt9;
            con9.Close();

            //CREACIÓN Y RECOLECCIÓN DE VARIABLES PARA 
            FactorCodigo = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[1].Value.ToString();
            FactorDescripcion = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[2].Value.ToString();
            FactorMagnitud = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[3].Value.ToString();
            FactorCantidad = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[4].Value.ToString();
            FactorPrecio = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[5].Value.ToString();
            FactorTotal = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[6].Value.ToString();

            //OPERACION NUMERO 9
            if (txtNumeroPernos.Text == "" || txtNumeroPernos == null) { txtNumeroPernos.Text = "0"; }
            if (lblPrecioTipoTercaSeleccioanda.Text == "" || lblPrecioTipoTercaSeleccioanda == null) { lblPrecioTipoTercaSeleccioanda.Text = "0"; }

            double cantidad9 = Convert.ToDouble(txtNumeroPernos.Text);
            double precio9 = Convert.ToDouble(lblPrecioTipoTercaSeleccioanda.Text);
            double resultadoFinal9 = cantidad9 * precio9;

            //FactorCodigo
            FactorDescripcion = cboTipoTuerca.Text;
            //FactorMagnitud
            FactorCantidad = Convert.ToString(cantidad9);
            FactorPrecio = Convert.ToString(precio9);
            FactorTotal = Convert.ToString(resultadoFinal9);
            total9 = resultadoFinal9;

            datalistadoRecurosCostosMateriPrimaDirectoVisible1.Rows.Add(new[] { FactorCodigo, FactorDescripcion, FactorMagnitud, FactorCantidad, FactorPrecio, FactorTotal });

            //DECIMA PARTE------------------------------------------------
            DataTable dt10 = new DataTable();
            SqlDataAdapter da10;
            SqlConnection con10 = new SqlConnection();
            con10.ConnectionString = Conexion.conexion;
            con10.Open();
            da10 = new SqlDataAdapter("SELECT IdTablaCalculosCostoMateriaPrimaDirecta,Codigo,Descripcion,Magnitud,Cantidad,Precio,Total  FROM ModuloCeramicoFundidoPernos_TablaCalculosCostoMateriaPrimaDirecto WHERE Estado = 1 AND Orden = 10", con10);
            da10.Fill(dt10);
            datalistadoRecurosCostosMateriPrimaDirecto1.DataSource = dt10;
            con10.Close();

            //CREACIÓN Y RECOLECCIÓN DE VARIABLES PARA 
            FactorCodigo = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[1].Value.ToString();
            FactorDescripcion = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[2].Value.ToString();
            FactorMagnitud = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[3].Value.ToString();
            FactorCantidad = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[4].Value.ToString();
            FactorPrecio = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[5].Value.ToString();
            FactorTotal = datalistadoRecurosCostosMateriPrimaDirecto1.SelectedCells[6].Value.ToString();

            //OPERACION NUMERO 10
            if (txtSoldadura.Text == "" || txtSoldadura == null) { txtSoldadura.Text = "0"; }

            double cantidad10 = Convert.ToDouble(txtSoldadura.Text);
            double resultadoFinal10 = cantidad10 * Convert.ToDouble(FactorPrecio);

            //FactorCodigo
            //FactorDescripcion
            //FactorMagnitud
            FactorCantidad = Convert.ToString(cantidad10);
            //FactorPrecio
            FactorTotal = Convert.ToString(resultadoFinal10);
            total10 = resultadoFinal10;

            datalistadoRecurosCostosMateriPrimaDirectoVisible1.Rows.Add(new[] { FactorCodigo, FactorDescripcion, FactorMagnitud, FactorCantidad, FactorPrecio, FactorTotal });
            //--------------------------------------------------
            double TOTALTOTAL = total1 + total2 + total3 + total4 + total5 + total6 + total7 + total8 + total9 + total10;
            TOTALTOTAL = Math.Round(TOTALTOTAL);
            txtCostoMateriaPrimaDirecta.Text = Convert.ToString(TOTALTOTAL);
        }

        public void CargarRecursosCostoManoObraDirecta()
        {
            string FactorCodigo = "";
            string FactorDescripcion = "";
            string FactorMagnitud = "";
            string FactorCantidad = "";
            string FactorPrecio = "";
            string FactorTotal = "";

            double total1 = 0;
            double total2 = 0;

            datalistadoCargarRecursosCostoManoObraDirectaVisible.Rows.Clear();

            //PRIMERA PARTE----------------------------------------------------
            DataTable dt1 = new DataTable();
            SqlDataAdapter da1;
            SqlConnection con1 = new SqlConnection();
            con1.ConnectionString = Conexion.conexion;
            con1.Open();
            da1 = new SqlDataAdapter("SELECT IdTablaCalculoCostoManoObraDirecta,Codigo,Descripcion,Unidad,Cantidad,Precio,Total  FROM ModuloCeramicoFundidoPernos_TablaCalculosManoObraDirecta WHERE Estado = 1 AND Orden = 1", con1);
            da1.Fill(dt1);
            datalistadoCargarRecursosCostoManoObraDirecta.DataSource = dt1;
            con1.Close();

            //CREACIÓN Y RECOLECCIÓN DE VARIABLES PARA 
            FactorCodigo = datalistadoCargarRecursosCostoManoObraDirecta.SelectedCells[1].Value.ToString();
            FactorDescripcion = datalistadoCargarRecursosCostoManoObraDirecta.SelectedCells[2].Value.ToString();
            FactorMagnitud = datalistadoCargarRecursosCostoManoObraDirecta.SelectedCells[3].Value.ToString();
            FactorCantidad = datalistadoCargarRecursosCostoManoObraDirecta.SelectedCells[4].Value.ToString();
            FactorPrecio = datalistadoCargarRecursosCostoManoObraDirecta.SelectedCells[5].Value.ToString();
            FactorTotal = datalistadoCargarRecursosCostoManoObraDirecta.SelectedCells[6].Value.ToString();

            //OPERACION NUMERO 1
            if (txtHHEstructuraMetalica.Text == "" || txtHHEstructuraMetalica == null) { txtHHEstructuraMetalica.Text = "0"; }

            double cantidad1 = Convert.ToDouble(txtHHEstructuraMetalica.Text);
            double resultadoFinal1 = cantidad1 * Convert.ToDouble(FactorPrecio);

            //FactorCodigo
            //FactorDescripcion
            //FactorMagnitud
            FactorCantidad = Convert.ToString(cantidad1);
            //FactorPrecio
            FactorTotal = Convert.ToString(resultadoFinal1);
            total1 = resultadoFinal1;

            datalistadoCargarRecursosCostoManoObraDirectaVisible.Rows.Add(new[] { FactorCodigo, FactorDescripcion, FactorMagnitud, FactorCantidad, FactorPrecio, FactorTotal });

            //SEGUNDA PARTE----------------------------------------------------
            DataTable dt2 = new DataTable();
            SqlDataAdapter da2;
            SqlConnection con2 = new SqlConnection();
            con2.ConnectionString = Conexion.conexion;
            con2.Open();
            da2 = new SqlDataAdapter("SELECT IdTablaCalculoCostoManoObraDirecta,Codigo,Descripcion,Unidad,Cantidad,Precio,Total  FROM ModuloCeramicoFundidoPernos_TablaCalculosManoObraDirecta WHERE Estado = 1 AND Orden = 2", con2);
            da2.Fill(dt2);
            datalistadoCargarRecursosCostoManoObraDirecta.DataSource = dt2;
            con2.Close();

            //CREACIÓN Y RECOLECCIÓN DE VARIABLES PARA 
            FactorCodigo = datalistadoCargarRecursosCostoManoObraDirecta.SelectedCells[1].Value.ToString();
            FactorDescripcion = datalistadoCargarRecursosCostoManoObraDirecta.SelectedCells[2].Value.ToString();
            FactorMagnitud = datalistadoCargarRecursosCostoManoObraDirecta.SelectedCells[3].Value.ToString();
            FactorCantidad = datalistadoCargarRecursosCostoManoObraDirecta.SelectedCells[4].Value.ToString();
            FactorPrecio = datalistadoCargarRecursosCostoManoObraDirecta.SelectedCells[5].Value.ToString();
            FactorTotal = datalistadoCargarRecursosCostoManoObraDirecta.SelectedCells[6].Value.ToString();

            //OPERACION NUMERO 2
            if (txtHHCeramico.Text == "" || txtHHCeramico == null) { txtHHCeramico.Text = "0"; }

            double cantidad2 = Convert.ToDouble(txtHHCeramico.Text);
            double resultadoFinal2 = cantidad2 * Convert.ToDouble(FactorPrecio);

            //FactorCodigo
            //FactorDescripcion
            //FactorMagnitud
            FactorCantidad = Convert.ToString(cantidad2);
            //FactorPrecio
            FactorTotal = Convert.ToString(resultadoFinal2);
            total2 = resultadoFinal2;

            datalistadoCargarRecursosCostoManoObraDirectaVisible.Rows.Add(new[] { FactorCodigo, FactorDescripcion, FactorMagnitud, FactorCantidad, FactorPrecio, FactorTotal });

            //--------------------------------------------------
            double TOTALTOTAL = total1 + total2;
            TOTALTOTAL = Math.Round(TOTALTOTAL, 2);
            txtCostoManoObraDirecta.Text = Convert.ToString(TOTALTOTAL);
        }

        public void CargarRecursosCostoIndirectosFabricacion()
        {
            string FactorCodigo = "";
            string FactorDescripcion = "";
            string FactorMagnitud = "";
            string FactorCantidad = "";
            string FactorPrecio = "";
            string FactorTotal = "";

            double total1 = 0;
            double total2 = 0;

            datalistadoCargarRecrusosCostosIndirectosFabriacionVisible.Rows.Clear();

            //PRIMERA PARTE----------------------------------------------------
            DataTable dt1 = new DataTable();
            SqlDataAdapter da1;
            SqlConnection con1 = new SqlConnection();
            con1.ConnectionString = Conexion.conexion;
            con1.Open();
            da1 = new SqlDataAdapter("SELECT IdTablaCalculoCostoIndirectoFabricacion,Codigo,Descripcion,Unidad,Cantidad,Precio,Total FROM ModuloCeramicoFundidoPernos_TablaCalculosCostoIndirectoFabricacion WHERE Estado = 1 AND Orden = 1", con1);
            da1.Fill(dt1);
            datalistadoCargarRecrusosCostosIndirectosFabriacion.DataSource = dt1;
            con1.Close();

            //CREACIÓN Y RECOLECCIÓN DE VARIABLES PARA 
            FactorCodigo = datalistadoCargarRecrusosCostosIndirectosFabriacion.SelectedCells[1].Value.ToString();
            FactorDescripcion = datalistadoCargarRecrusosCostosIndirectosFabriacion.SelectedCells[2].Value.ToString();
            FactorMagnitud = datalistadoCargarRecrusosCostosIndirectosFabriacion.SelectedCells[3].Value.ToString();
            FactorCantidad = datalistadoCargarRecrusosCostosIndirectosFabriacion.SelectedCells[4].Value.ToString();
            FactorPrecio = datalistadoCargarRecrusosCostosIndirectosFabriacion.SelectedCells[5].Value.ToString();
            FactorTotal = datalistadoCargarRecrusosCostosIndirectosFabriacion.SelectedCells[6].Value.ToString();
            
            //OPERACION NUMERO 1
            if (txtHHEstructuraMetalica.Text == "" || txtHHEstructuraMetalica == null) { txtHHEstructuraMetalica.Text = "0"; }

            double cantidad1 = Convert.ToDouble(txtHHEstructuraMetalica.Text);
            double resultadoFinal1 = cantidad1 * Convert.ToDouble(FactorPrecio);

            //FactorCodigo
            //FactorDescripcion
            //FactorMagnitud
            FactorCantidad = Convert.ToString(cantidad1);
            //FactorPrecio
            FactorTotal = Convert.ToString(resultadoFinal1);
            total1 = resultadoFinal1;

            datalistadoCargarRecrusosCostosIndirectosFabriacionVisible.Rows.Add(new[] { FactorCodigo, FactorDescripcion, FactorMagnitud, FactorCantidad, FactorPrecio, FactorTotal });

            //SEGUNDA PARTE----------------------------------------------------
            DataTable dt2 = new DataTable();
            SqlDataAdapter da2;
            SqlConnection con2 = new SqlConnection();
            con2.ConnectionString = Conexion.conexion;
            con2.Open();
            da2 = new SqlDataAdapter("SELECT IdTablaCalculoCostoIndirectoFabricacion,Codigo,Descripcion,Unidad,Cantidad,Precio,Total FROM ModuloCeramicoFundidoPernos_TablaCalculosCostoIndirectoFabricacion WHERE Estado = 1 AND Orden = 2", con2);
            da2.Fill(dt2);
            datalistadoCargarRecrusosCostosIndirectosFabriacion.DataSource = dt2;
            con2.Close();

            //CREACIÓN Y RECOLECCIÓN DE VARIABLES PARA 
            FactorCodigo = datalistadoCargarRecrusosCostosIndirectosFabriacion.SelectedCells[1].Value.ToString();
            FactorDescripcion = datalistadoCargarRecrusosCostosIndirectosFabriacion.SelectedCells[2].Value.ToString();
            FactorMagnitud = datalistadoCargarRecrusosCostosIndirectosFabriacion.SelectedCells[3].Value.ToString();
            FactorCantidad = datalistadoCargarRecrusosCostosIndirectosFabriacion.SelectedCells[4].Value.ToString();
            FactorPrecio = datalistadoCargarRecrusosCostosIndirectosFabriacion.SelectedCells[5].Value.ToString();
            FactorTotal = datalistadoCargarRecrusosCostosIndirectosFabriacion.SelectedCells[6].Value.ToString();

            //OPERACION NUMERO 2
            if (txtHHCeramico.Text == "" || txtHHCeramico == null) { txtHHCeramico.Text = "0"; }

            double cantidad2 = Convert.ToDouble(txtHHCeramico.Text);
            double resultadoFinal2 = cantidad2 * Convert.ToDouble(FactorPrecio);

            //FactorCodigo
            //FactorDescripcion
            //FactorMagnitud
            FactorCantidad = Convert.ToString(cantidad2);
            //FactorPrecio
            FactorTotal = Convert.ToString(resultadoFinal2);
            total2 = resultadoFinal2;

            datalistadoCargarRecrusosCostosIndirectosFabriacionVisible.Rows.Add(new[] { FactorCodigo, FactorDescripcion, FactorMagnitud, FactorCantidad, FactorPrecio, FactorTotal });

            //--------------------------------------------------
            double TOTALTOTAL = total1 + total2;
            TOTALTOTAL = Math.Round(TOTALTOTAL, 2);
            txtCostoIndirectosFabricacion.Text = Convert.ToString(TOTALTOTAL);
        }
        //---------------------------------------------------------------------------------------------------

        //EJECUCIONES DE SEGUNDO PLANO O CARGAS INSTANTANEAS DE NO CONTROL DE USUARIO.----------------------
        //CARGA DE LA DESCRIPCION DE CERAMICOS A PARTIR DEL ESPESOR SELECCIONADO
        private void cboEspesorCeramico_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (cboEspesorCeramico.SelectedValue != null)
            {
                CargarCeramico(Convert.ToInt32(cboEspesorCeramico.SelectedValue.ToString()));
            }
        }

        //CARGA DE LA DESCRIPCION DE PERNOS A PARTIR DEL TIPO DE PERNO SELECCIONADO
        private void cboTipoPerno_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (cboTipoPerno.SelectedValue != null)
            {
                CargarDescripcionSegunTipoPerno(Convert.ToInt32(cboTipoPerno.SelectedValue.ToString()));
            }
        }

        //RECONOCIMEINTO DEL DATO INGRESADO PARA PODER TRAER EL VALOR SEUN EL RANGO DEL DATO INGRESADO
        private void txtLargoPlatina_TextChanged(object sender, EventArgs e)
        {
            if(txtLargoPlatina.Text == "." || txtLargoPlatina.Text == "")
            {

            }
            else
            {
                double largoPlatina = Convert.ToDouble(txtLargoPlatina.Text);
                txtLargoPlatinaDato.Text = Convert.ToString(largoPlatina);

                if (txtLargoPlatina.Text == "" || txtLargoPlatina == null) { txtLargoPlatina.Text = "0"; }

                foreach (DataGridViewRow row in datalistadoRangoConversion.Rows)
                {
                    double datoLargoPlatina = Convert.ToDouble(txtLargoPlatinaDato.Text);

                    double flinicial = Convert.ToDouble(row.Cells[1].Value.ToString());
                    double flfinal = Convert.ToDouble(row.Cells[2].Value.ToString());
                    double valor = Convert.ToDouble(row.Cells[3].Value.ToString());

                    if (datoLargoPlatina <= flinicial && datoLargoPlatina >= flfinal)
                    {
                        txtConversion.Text = Convert.ToString(valor);
                    }
                }
            }
        }

        private void txtEspesorModulo_TextChanged(object sender, EventArgs e)
        {
            if (txtEspesorModulo.Text == "" || txtEspesorModulo == null) { txtEspesorModulo.Text = "0"; }

            CargarRangoPlatina(Convert.ToInt32(cboEspesorPlatina.SelectedValue.ToString()));

            foreach (DataGridViewRow row in datalistadoRangoPlatina.Rows)
            {
                double espesorModulo = Convert.ToDouble(txtEspesorModulo.Text);

                double flinicial = Convert.ToDouble(row.Cells[1].Value.ToString());
                double flfinal = Convert.ToDouble(row.Cells[2].Value.ToString());
                string codigo = Convert.ToString(row.Cells[3].Value.ToString());
                string descripcion = Convert.ToString(row.Cells[4].Value.ToString());
                string precio = Convert.ToString(row.Cells[5].Value.ToString());

                if (espesorModulo >= flinicial && espesorModulo <= flfinal)
                {
                    txtPlatinaDato.Text = codigo;
                    txtPlatinaDescripcionDato.Text = descripcion;
                    lblPrecioPlatinaIngresadaRango.Text = precio;
                }
            }
        }

        //RECONOCIMIENTO DEL DATO SEÑECCIONADO APRA TRAER EL VALOR SEGÚN EL RANGO DEL DATO SELÑECCIOANDO
        private void cboEspesorPlatina_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (txtEspesorModulo.Text == "" || txtEspesorModulo == null) { txtEspesorModulo.Text = "0"; }
            CargarRangoPlatina(Convert.ToInt32(cboEspesorPlatina.SelectedValue.ToString()));

            foreach (DataGridViewRow row in datalistadoRangoPlatina.Rows)
            {
                double espesorModulo = Convert.ToDouble(txtEspesorModulo.Text);

                double flinicial = Convert.ToDouble(row.Cells[1].Value.ToString());
                double flfinal = Convert.ToDouble(row.Cells[2].Value.ToString());
                string codigo = Convert.ToString(row.Cells[3].Value.ToString());
                string descripcion = Convert.ToString(row.Cells[4].Value.ToString());
                string precio = Convert.ToString(row.Cells[5].Value.ToString());

                if (espesorModulo >= flinicial && espesorModulo <= flfinal)
                {
                    txtPlatinaDato.Text = codigo;
                    lblPrecioPlatinaIngresadaRango.Text = precio;
                }
            }
        }

        //VALIDACION DE LONGITUD Y CANTIDAD DEL DATO INGRESADO
        private void txtLargoModulo_TextChanged(object sender, EventArgs e)
        {
            if (txtLargoModulo.Text == "" || txtLargoModulo == null) { txtLargoModulo.Text = "0"; }

            double dato = Convert.ToDouble(txtLargoModulo.Text);
            if (dato > 1400)
            {
                MessageBox.Show("El valor no puede ser mayor a 1400m", "Validación del sistema", MessageBoxButtons.OK);
                txtLargoModulo.Text = "0";
            }
        }

        //VALIDACION DE LONGITUD Y CANTIDAD DEL DATO INGRESADO
        private void txtAnchoModulo_TextChanged(object sender, EventArgs e)
        {
            if (txtAnchoModulo.Text == "" || txtAnchoModulo == null) { txtAnchoModulo.Text = "0"; }

            double dato = Convert.ToDouble(txtAnchoModulo.Text);
            if (dato > 1400)
            {
                MessageBox.Show("El valor no puede ser mayor a 1400m", "Validación del sistema", MessageBoxButtons.OK);
                txtAnchoModulo.Text = "0";
            }
        }

        //VALIDACION DE LONGITUD Y CANTIDAD DEL DATO INGRESADO
        private void cboLlavePlatinaFija_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (cboDiseñoModulo.Text == "IRREGULAR" && cboLlavePlatinaFija.Text == "SI" || cboDiseñoModulo.Text == "IRREGULAR" && cboLlavePlatinaFija.Text == "NO")
            {
                lblMensajeGenerado.Text = "Ingresar la medida de todo el perímetro del módulo";
            }
            else if (cboDiseñoModulo.Text == "CUADRADO" && cboLlavePlatinaFija.Text == "NO")
            {
                lblMensajeGenerado.Text = "Ingresar la medida de todo el perímetro del módulo";
            }
            else if (cboDiseñoModulo.Text == "OCTOGONAL" && cboLlavePlatinaFija.Text == "NO")
            {
                lblMensajeGenerado.Text = "Ingresar la suma de la medida de 2 lados";
            }
            else if (cboDiseñoModulo.Text == "RECTANGULAR" && cboLlavePlatinaFija.Text == "NO")
            {
                lblMensajeGenerado.Text = "Ingresar la suma de la medida de 2 lados más cortos";
            }
            else if (cboDiseñoModulo.Text == "TRAPEZOIDAL" && cboLlavePlatinaFija.Text == "SI" || cboDiseñoModulo.Text == "TRAPEZOIDAL" && cboLlavePlatinaFija.Text == "NO")
            {
                lblMensajeGenerado.Text = "Ingresar la medida de todo el perímetro del módulo";
            }
            else if (cboDiseñoModulo.Text == "TRIANGULAR" && cboLlavePlatinaFija.Text == "SI" || cboDiseñoModulo.Text == "TRIANGULAR" && cboLlavePlatinaFija.Text == "NO")
            {
                lblMensajeGenerado.Text = "Ingresar la medida de todo el perímetro del módulo";
            }
            else if (cboDiseñoModulo.Text == "CURVO" && cboLlavePlatinaFija.Text == "SI" || cboDiseñoModulo.Text == "CURVO" && cboLlavePlatinaFija.Text == "NO")
            {
                lblMensajeGenerado.Text = "Ingresar la medida de todo el perímetro del módulo";
            }
            else
            {
                lblMensajeGenerado.Text = "******************";
            }
        }

        private void cboDiseñoModulo_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (cboDiseñoModulo.Text == "IRREGULAR" && cboLlavePlatinaFija.Text == "SI" || cboDiseñoModulo.Text == "IRREGULAR" && cboLlavePlatinaFija.Text == "NO")
            {
                lblMensajeGenerado.Text = "Ingresar la medida de todo el perímetro del módulo";
            }
            else if (cboDiseñoModulo.Text == "CUADRADO" && cboLlavePlatinaFija.Text == "NO")
            {
                lblMensajeGenerado.Text = "Ingresar la medida de todo el perímetro del módulo";
            }
            else if (cboDiseñoModulo.Text == "OCTOGONAL" && cboLlavePlatinaFija.Text == "NO")
            {
                lblMensajeGenerado.Text = "Ingresar la suma de la medida de 2 lados";
            }
            else if (cboDiseñoModulo.Text == "RECTANGULAR" && cboLlavePlatinaFija.Text == "NO")
            {
                lblMensajeGenerado.Text = "Ingresar la suma de la medida de 2 lados más cortos";
            }
            else if (cboDiseñoModulo.Text == "TRAPEZOIDAL" && cboLlavePlatinaFija.Text == "SI" || cboDiseñoModulo.Text == "TRAPEZOIDAL" && cboLlavePlatinaFija.Text == "NO")
            {
                lblMensajeGenerado.Text = "Ingresar la medida de todo el perímetro del módulo";
            }
            else if (cboDiseñoModulo.Text == "TRIANGULAR" && cboLlavePlatinaFija.Text == "SI" || cboDiseñoModulo.Text == "TRIANGULAR" && cboLlavePlatinaFija.Text == "NO")
            {
                lblMensajeGenerado.Text = "Ingresar la medida de todo el perímetro del módulo";
            }
            else if (cboDiseñoModulo.Text == "CURVO" && cboLlavePlatinaFija.Text == "SI" || cboDiseñoModulo.Text == "CURVO" && cboLlavePlatinaFija.Text == "NO")
            {
                lblMensajeGenerado.Text = "Ingresar la medida de todo el perímetro del módulo";
            }
            else
            {
                lblMensajeGenerado.Text = "******************";
            }
        }
        //---------------------------------------------------------------------------------------------------

        //CÁCLCULOS PRINCIPALES DEL SISTEMA------------------------------------------------------------------
        //BOTÓN PRINCIPAL DE CÁLCULO
        private void btnCalcular_Click(object sender, EventArgs e)
        {
            if (txtEspesorModulo.Text == "" || txtEspesorModulo == null) { txtEspesorModulo.Text = "0"; }

            double dato = Convert.ToDouble(txtEspesorModulo.Text);
            if (dato < Convert.ToDouble(cboEspesorCeramico.Text))
            {
                MessageBox.Show("El espesor del módulo no puede ser menor al espesor del cerámico", "Validación del sistema", MessageBoxButtons.OK);
            }
            else
            {
                Calcular1_AreaModulo();
                Calcular2_NumeroCeramicos();
                Calcular3_DiscoCorte();
                Calcular4_Adhesivos();
                Calcular5o1_EspesorPoliuretano();
                Calcular5_Poliuretano();

                //EXCEPCIÓN DE TRASLADO DE DATO DE UN LUGAR A OTRO, NO ES NECESARIO CREAR UN MÉTODO CALCULAR PARA HACERLO
                txtAreaModuloDato.Text = txtAreaModulo.Text;

                Calcular6_PinturaGloss();

                //EXCEPCIÓN DE TRASLADO DE DATO DE UN LUGAR A OTRO, NO ES NECESARIO CREAR UN MÉTODO CALCULAR PARA HACERLO
                txtAreaModuloDato2.Text = txtAreaModulo.Text;

                Calcular7o1_EspesorPlancha();
                Calcular7_PlanchaEstructural();
                Calcular8_Platina();

                txtResultadoNumeroPernos.Text = txtNumeroPernos.Text;
                txtResultadoNumeroTuercas.Text = txtNumeroPernos.Text;

                txtEspesorPlatina.Text = cboEspesorPlatina.Text;

                Calcular9_Soldadura();
                Calcular10_EstructuraMetalica();
                Calcular11_Ceramicos();

                CargarRecursosCostoMateriPrimaDirecta();
                CargarRecursosCostoManoObraDirecta();
                CargarRecursosCostoIndirectosFabricacion();

                Calcular12_Total();
                Calcular13_Porcentajes();
                Calcular14_Total2();
            }
        }

        //CALCULAR EL NÚMERO DE CERÁMICOS - PRIMER CÁLCULO
        public void Calcular1_AreaModulo()
        {
            //VALIDO LAS CAJAS DE TEXTO PARA EVITAR ERRORES
            if (txtLargoModulo.Text == "" || txtLargoModulo == null) { txtLargoModulo.Text = "0"; }
            if (txtAnchoModulo.Text == "" || txtAnchoModulo == null) { txtAnchoModulo.Text = "0"; }

            //RECOJO TODOS LOS DATOS NECESARIOS PARA HALLAR MI FÓRMULA
            double LargoModulo = Convert.ToDouble(txtLargoModulo.Text);
            double AnchoModulo = Convert.ToDouble(txtAnchoModulo.Text);

            //OPERAR CON LA FORMULA DADA
            resultadoAreaModulo = (LargoModulo / 1000) * (AnchoModulo / 1000);
            resultadoAreaModulo = Math.Round(resultadoAreaModulo, 3);
            //CONVIERTO A CADENA PARA PODER TRABAJAR CON EL
            string resultadoAreaModuloS = Convert.ToString(resultadoAreaModulo);

            //VALIDO LA LONJITUD DEL RESULTADO
            if (resultadoAreaModuloS.Length > 7)
            {
                txtAreaModulo.Text = string.Format("{0}", resultadoAreaModuloS.Substring(0, 7));
            }
            else
            {
                txtAreaModulo.Text = Convert.ToString(resultadoAreaModuloS);
            }
        }

        //CALCULAR EL NÚMERO DE CERÁMICOS - SEGUNDO CÁLCULO
        public void Calcular2_NumeroCeramicos()
        {
            //VALIDO LAS CAJAS DE TEXTO PARA EVITAR ERRORES
            if (txtLargoModulo.Text == "" || txtLargoModulo == null) { txtLargoModulo.Text = "0"; }
            if (txtAnchoModulo.Text == "" || txtAnchoModulo == null) { txtAnchoModulo.Text = "0"; }
            if (txtLargoCeramico.Text == "" || txtLargoCeramico == null) { txtLargoCeramico.Text = "0"; }
            if (txtAnchoCeramico.Text == "" || txtAnchoCeramico == null) { txtAnchoCeramico.Text = "0"; }

            //RECOJO TODOS LOS DATOS NECESARIOS PARA HALLAR MI FÓRMULA
            double LargoModulo = Convert.ToDouble(txtLargoModulo.Text);
            double AnchoModulo = Convert.ToDouble(txtAnchoModulo.Text);
            double LargoCeramico = Convert.ToDouble(txtLargoCeramico.Text);
            double AnchoCeramico = Convert.ToDouble(txtAnchoCeramico.Text);

            //OPERAR CON LA FORMULA DADA 
            resultadoNumeroCeramico = Math.Round(((LargoModulo / 1000) / LargoCeramico) * ((AnchoModulo / 1000) / AnchoCeramico)) + valorNumeroCeramicos;
            resultadoNumeroCeramico = Math.Round(resultadoNumeroCeramico, 1);
            //CONVIERTO A CADENA PARA PODER TRABAJAR CON EL
            string resultadoNumeroCeramicoS = Convert.ToString(resultadoNumeroCeramico);

            //VALIDO LA LONJITUD DEL RESULTADO
            if (resultadoNumeroCeramicoS.Length > 7)
            {
                txtResultadoNumeroCeramicos.Text = string.Format("{0}", resultadoNumeroCeramicoS.Substring(0, 7));
            }
            else
            {
                txtResultadoNumeroCeramicos.Text = Convert.ToString(resultadoNumeroCeramicoS);
            }
        }

        //CALCULAR LOS DISCOS DE CORTE - TERCERO CÁLCULO
        public void Calcular3_DiscoCorte()
        {
            //VALIDO LAS CAJAS DE TEXTO PARA EVITAR ERRORES
            if (txtNumeroCeramicoDiscos.Text == "" || txtNumeroCeramicoDiscos == null) { txtNumeroCeramicoDiscos.Text = "0"; }
            if (txtNumeroCortesCeramico.Text == "" || txtNumeroCortesCeramico == null) { txtNumeroCortesCeramico.Text = "0"; }

            //RECOJO TODOS LOS DATOS NECESARIOS PARA HALLAR MI FÓRMULA
            double numeroCeramicoDiscos = Convert.ToDouble(txtNumeroCeramicoDiscos.Text);
            double numeroCortesCeramico = Convert.ToDouble(txtNumeroCortesCeramico.Text);

            //OPERAR CON LA FORMULA DADA
            resultadoDiscoCorte = numeroCortesCeramico / numeroCeramicoDiscos;
            //CONVIERTO A CADENA PARA PODER TRABAJAR CON EL
            string resultadoDiscoCorteS = Convert.ToString(resultadoDiscoCorte);

            //VALIDO LA LONJITUD DEL RESULTADO
            if (resultadoDiscoCorteS.Length > 7)
            {
                txtResultadoDiscoCorte.Text = string.Format("{0}", resultadoDiscoCorteS.Substring(0, 7));
            }
            else
            {
                txtResultadoDiscoCorte.Text = Convert.ToString(resultadoDiscoCorteS);
            }
        }

        //CALCULAR ADHESIVOS - CUARTO CÁLCULO
        public void Calcular4_Adhesivos()
        {
            //VALIDO LAS CAJAS DE TEXTO PARA EVITAR ERRORES
            if (txtConbinacion.Text == "" || txtConbinacion == null) { txtConbinacion.Text = "0"; }
            if (txtAreaModulo.Text == "" || txtAreaModulo == null) { txtAreaModulo.Text = "0"; }

            //RECOJO TODOS LOS DATOS NECESARIOS PARA HALLAR MI FÓRMULA
            double conbinacion = Convert.ToDouble(txtConbinacion.Text);
            double areaModulo = Convert.ToDouble(txtAreaModulo.Text);

            //OPERAR CON LA FORMULA DADA
            resultadoAdhesivos = conbinacion * areaModulo;
            resultadoAdhesivos = Math.Round(resultadoAdhesivos, 2);
            //CONVIERTO A CADENA PARA PODER TRABAJAR CON EL
            string resultadoAdhesivosS = Convert.ToString(resultadoAdhesivos);

            //VALIDO LA LONJITUD DEL RESULTADO
            if (resultadoAdhesivosS.Length > 7)
            {
                txtResultadoAdhesivos.Text = string.Format("{0}", resultadoAdhesivosS.Substring(0, 7));
            }
            else
            {
                txtResultadoAdhesivos.Text = Convert.ToString(resultadoAdhesivosS);
            }
        }

        //CALCULAR ESPESOR POLIURETANO - QUINTO CÁLCULO
        public void Calcular5o1_EspesorPoliuretano()
        {
            //VALIDO LAS CAJAS DE TEXTO PARA EVITAR ERRORES
            if (txtEspesorModulo.Text == "" || txtEspesorModulo == null) { txtEspesorModulo.Text = "0"; }
            //if (cboEspesorCeramico.Text == "" || cboEspesorCeramico == null) { cboEspesorCeramico.Text = "0"; }
            //if (cboEspesorPlancha.Text == "" || cboEspesorPlancha == null) { cboEspesorPlancha.Text = "0"; }

            //RECOJO TODOS LOS DATOS NECESARIOS PARA HALLAR MI FÓRMULA
            double espesorModulo = Convert.ToDouble(txtEspesorModulo.Text);
            double espesorCeramico = Convert.ToDouble(cboEspesorCeramico.Text);
            double espesorPlancha = Convert.ToDouble(cboEspesorPlancha.Text);

            //OPERAR CON LA FORMULA DADA
            resultadoEspesorPoliuretano = espesorModulo - espesorCeramico - espesorPlancha + 1;
            //CONVIERTO A CADENA PARA PODER TRABAJAR CON EL
            string resultadoEspesorPoliuretanoS = Convert.ToString(resultadoEspesorPoliuretano);

            //VALIDO LA LONJITUD DEL RESULTADO
            if (resultadoEspesorPoliuretanoS.Length > 7)
            {
                txtEspesorPoliuretano.Text = string.Format("{0}", resultadoEspesorPoliuretanoS.Substring(0, 7));
            }
            else
            {
                txtEspesorPoliuretano.Text = Convert.ToString(resultadoEspesorPoliuretanoS);
            }
        }

        //CALCULAR POLIURETANO - SEXTO CÁLCULO
        public void Calcular5_Poliuretano()
        {
            //VALIDO LAS CAJAS DE TEXTO PARA EVITAR ERRORES
            if (txtAreaModulo.Text == "" || txtAreaModulo == null) { txtAreaModulo.Text = "0"; }
            if (txtEspesorPoliuretano.Text == "" || txtEspesorPoliuretano == null) { txtEspesorPoliuretano.Text = "0"; }
            if (txtDensidadPoliuretano.Text == "" || txtDensidadPoliuretano == null) { txtDensidadPoliuretano.Text = "0"; }
            if (txtMerma.Text == "" || txtMerma == null) { txtMerma.Text = "0"; }

            //RECOJO TODOS LOS DATOS NECESARIOS PARA HALLAR MI FÓRMULA
            double areaModulo = Convert.ToDouble(txtAreaModulo.Text);
            double espesorPoliuretano = Convert.ToDouble(txtEspesorPoliuretano.Text);
            double densidadPoliuretano = Convert.ToDouble(txtDensidadPoliuretano.Text);
            double merma = Convert.ToDouble(txtMerma.Text);

            //OPERAR CON LA FORMULA DADA
            double resultadoPoliuretano1 = (espesorPoliuretano / 1000);
            double resultadoPoliuretano2 = Convert.ToDouble("1." + Convert.ToString(merma));
            resultadoPoliuretano = areaModulo * resultadoPoliuretano1 * densidadPoliuretano * resultadoPoliuretano2;
            resultadoPoliuretano = Math.Round(resultadoPoliuretano, 2);

            //CONVIERTO A CADENA PARA PODER TRABAJAR CON EL
            string resultadoPoliuretanoS = Convert.ToString(resultadoPoliuretano);

            //VALIDO LA LONJITUD DEL RESULTADO
            if (resultadoPoliuretanoS.Length > 7)
            {
                txtResultadoPoliuretano.Text = string.Format("{0}", resultadoPoliuretanoS.Substring(0, 7));
            }
            else
            {
                txtResultadoPoliuretano.Text = Convert.ToString(resultadoPoliuretanoS);
            }
        }

        //CALCULAR PINTURAGLOOSS - SETIMO CÁLCULO
        public void Calcular6_PinturaGloss()
        {
            //VALIDO LAS CAJAS DE TEXTO PARA EVITAR ERRORES
            if (txtAreaModuloDato.Text == "" || txtAreaModuloDato == null) { txtAreaModuloDato.Text = "0"; }
            if (txtRendimeintoPintura.Text == "" || txtRendimeintoPintura == null) { txtRendimeintoPintura.Text = "0"; }

            //RECOJO TODOS LOS DATOS NECESARIOS PARA HALLAR MI FÓRMULA
            double areaModuloDato = Convert.ToDouble(txtAreaModuloDato.Text);
            double rendimientoPintura = Convert.ToDouble(txtRendimeintoPintura.Text);

            //OPERAR CON LA FORMULA DADA
            double resultadoPinturaGloss = (areaModuloDato / rendimientoPintura) * 2;
            resultadoPinturaGloss = Math.Round(resultadoPinturaGloss, 2);

            //CONVIERTO A CADENA PARA PODER TRABAJAR CON EL
            string resultadoPinturaGlossS = Convert.ToString(resultadoPinturaGloss);

            //VALIDO LA LONJITUD DEL RESULTADO
            if (resultadoPinturaGlossS.Length > 7)
            {
                txtResultadoPinturaGloss.Text = string.Format("{0}", resultadoPinturaGlossS.Substring(0, 7));
            }
            else
            {
                txtResultadoPinturaGloss.Text = Convert.ToString(resultadoPinturaGlossS);
            }
        }

        //CALCULAR ESPESRO PLANCHA - OCTABO CÁLCULO
        public void Calcular7o1_EspesorPlancha()
        {
            //VALIDO LAS CAJAS DE TEXTO PARA EVITAR ERRORES
            //if (cboEspesorPlancha.Text == "" || cboEspesorPlancha == null) { cboEspesorPlancha.Text = "0"; }

            //RECOJO TODOS LOS DATOS NECESARIOS PARA HALLAR MI FÓRMULA
            double espesorPlncha = Convert.ToDouble(cboEspesorPlancha.Text);

            //OPERAR CON LA FORMULA DADA
            double resultadoEspesorPlancha = espesorPlncha / 1000;

            //CONVIERTO A CADENA PARA PODER TRABAJAR CON EL
            string resultadoEspesorPlanchaS = Convert.ToString(resultadoEspesorPlancha);

            //VALIDO LA LONJITUD DEL RESULTADO
            if (resultadoEspesorPlanchaS.Length > 7)
            {
                txtEspesorPlancha.Text = string.Format("{0}", resultadoEspesorPlanchaS.Substring(0, 7));
            }
            else
            {
                txtEspesorPlancha.Text = Convert.ToString(resultadoEspesorPlanchaS);
            }
        }

        //CALCULAR PLANCHA ESTRUCTURA - NOVENO CÁLCULO
        public void Calcular7_PlanchaEstructural()
        {
            //VALIDO LAS CAJAS DE TEXTO PARA EVITAR ERRORES
            if (txtAreaModuloDato2.Text == "" || txtAreaModuloDato2 == null) { txtAreaModuloDato2.Text = "0"; }
            if (txtEspesorPlancha.Text == "" || txtEspesorPlancha == null) { txtEspesorPlancha.Text = "0"; }
            if (txtDensidadAcero.Text == "" || txtDensidadAcero == null) { txtDensidadAcero.Text = "0"; }
            if (txtMerma2.Text == "" || txtMerma2 == null) { txtMerma2.Text = "0"; }

            //RECOJO TODOS LOS DATOS NECESARIOS PARA HALLAR MI FÓRMULA
            double areaModulo2 = Convert.ToDouble(txtAreaModuloDato2.Text);
            double espesorPlancha = Convert.ToDouble(txtEspesorPlancha.Text);
            double densidadAcero = Convert.ToDouble(txtDensidadAcero.Text);
            double merma2 = Convert.ToDouble(txtMerma2.Text);

            //OPERAR CON LA FORMULA DADA
            double resultadoMerma2 = Convert.ToDouble("1." + Convert.ToString(merma2));
            resultadoPlanchaEstructural = areaModulo2 * espesorPlancha * densidadAcero * resultadoMerma2;
            resultadoPlanchaEstructural = Math.Round(resultadoPlanchaEstructural, 2);

            //CONVIERTO A CADENA PARA PODER TRABAJAR CON EL
            string resultadoPlanchaEstructuralS = Convert.ToString(resultadoPlanchaEstructural);

            //VALIDO LA LONJITUD DEL RESULTADO
            if (resultadoPlanchaEstructuralS.Length > 7)
            {
                txtResultadoPlanchaEstructurada.Text = string.Format("{0}", resultadoPlanchaEstructuralS.Substring(0, 7));
            }
            else
            {
                txtResultadoPlanchaEstructurada.Text = Convert.ToString(resultadoPlanchaEstructuralS);
            }
        }

        //CALCULAR PLATINA - DECIMO CÁLCULO
        public void Calcular8_Platina()
        {
            //VALIDO LAS CAJAS DE TEXTO PARA EVITAR ERRORES
            if (txtConversion.Text == "" || txtConversion == null) { txtConversion.Text = "0"; }

            //RECOJO TODOS LOS DATOS NECESARIOS PARA HALLAR MI FÓRMULA
            double conversion = Convert.ToDouble(txtConversion.Text);

            //OPERAR CON LA FORMULA DADA
            resultadoPlatina = conversion / 6;
            resultadoPlatina = Math.Round(resultadoPlatina, 2);

            //CONVIERTO A CADENA PARA PODER TRABAJAR CON EL
            string resultadoPlatinaS = Convert.ToString(resultadoPlatina);

            //VALIDO LA LONJITUD DEL RESULTADO
            if (resultadoPlatinaS.Length > 7)
            {
                txtResultadoPlatina.Text = string.Format("{0}", resultadoPlatinaS.Substring(0, 7));
            }
            else
            {
                txtResultadoPlatina.Text = Convert.ToString(resultadoPlatinaS);
            }
        }

        //CALCULAR SOLDADURA - DECIMO PRIMERO CÁLCULO
        public void Calcular9_Soldadura()
        {
            //VALIDO LAS CAJAS DE TEXTO PARA EVITAR ERRORES
            if (txtValorEspesorPlatina.Text == "" || txtValorEspesorPlatina == null) { txtValorEspesorPlatina.Text = "0"; }
            if (txtLargoPlatina.Text == "" || txtLargoPlatina == null) { txtLargoPlatina.Text = "0"; }
            if (txtNumeroPernos.Text == "" || txtNumeroPernos == null) { txtNumeroPernos.Text = "0"; }

            //RECOJO TODOS LOS DATOS NECESARIOS PARA HALLAR MI FÓRMULA
            double valorEspesorPlatina = Convert.ToDouble(txtValorEspesorPlatina.Text);
            double largoPlatina = Convert.ToDouble(txtLargoPlatina.Text);
            double numeroPernos = Convert.ToDouble(txtNumeroPernos.Text);

            //OPERAR CON LA FORMULA DADA
            resultadoSoldadura = valorEspesorPlatina * largoPlatina / 1000 + 0.009 * numeroPernos;
            resultadoSoldadura = Math.Round(resultadoSoldadura, 2);

            //CONVIERTO A CADENA PARA PODER TRABAJAR CON EL
            string resultadoSoldaduraS = Convert.ToString(resultadoSoldadura);

            //VALIDO LA LONJITUD DEL RESULTADO
            if (resultadoSoldaduraS.Length > 7)
            {
                txtSoldadura.Text = string.Format("{0}", resultadoSoldaduraS.Substring(0, 7));
            }
            else
            {
                txtSoldadura.Text = Convert.ToString(resultadoSoldaduraS);
            }
        }

        //CALCULAR ESTRUCTURA METLICA - DECIMO SEGUNDO CÁLCULO
        public void Calcular10_EstructuraMetalica()
        {
            CargarRecursosEstructurasMetalicas();

            txtHHEstructuraMetalica.Text = datalistadoRecursosEstructurasMetalicasVisible.SelectedCells[20].Value.ToString();
        }

        //CALCULAR CERAMICO - DECIMO TERCERO CÁLCULO
        public void Calcular11_Ceramicos()
        {
            CargarRecursosCeramico();

            txtHHCeramico.Text = datalistadoRecursosCeramicoVisible.SelectedCells[21].Value.ToString();
        }

        //CALCULAR TOTAL - DECIMO CUARTO CÁLCULO
        public void Calcular12_Total()
        {
            //VALIDO LAS CAJAS DE TEXTO PARA EVITAR ERRORES
            if (txtCostoMateriaPrimaDirecta.Text == "" || txtCostoMateriaPrimaDirecta == null) { txtCostoMateriaPrimaDirecta.Text = "0"; }
            if (txtCostoManoObraDirecta.Text == "" || txtCostoManoObraDirecta == null) { txtCostoManoObraDirecta.Text = "0"; }
            if (txtCostoIndirectosFabricacion.Text == "" || txtCostoIndirectosFabricacion == null) { txtCostoIndirectosFabricacion.Text = "0"; }

            //RECOJO TODOS LOS DATOS NECESARIOS PARA HALLAR MI FÓRMULA
            double dato1 = Convert.ToDouble(txtCostoMateriaPrimaDirecta.Text);
            double dato2 = Convert.ToDouble(txtCostoManoObraDirecta.Text);
            double dato3 = Convert.ToDouble(txtCostoIndirectosFabricacion.Text);

            double Total = dato1 + dato2 + dato3;
            txtPrecioProductoUnidad.Text = Convert.ToString(Total);
        }

        //CALCULAR PORCENTAJES DEL CIP Y ELTOTAL - DECIMO QUINTO CÁLCULO
        public void Calcular13_Porcentajes()
        {
            //VALIDO LAS CAJAS DE TEXTO PARA EVITAR ERRORES
            if (txtCostoIndirectosFabricacion.Text == "" || txtCostoIndirectosFabricacion == null) { txtCostoIndirectosFabricacion.Text = "0"; }
            if (txtPrecioProductoUnidad.Text == "" || txtPrecioProductoUnidad == null) { txtPrecioProductoUnidad.Text = "0"; }
            
            //RECOJO TODOS LOS DATOS NECESARIOS PARA HALLAR MI FÓRMULA
            double cif = Convert.ToDouble(txtCostoIndirectosFabricacion.Text);
            double preciototal = Convert.ToDouble(txtPrecioProductoUnidad.Text);

            //OPERAR CON LA FORMULA DADA
            resultadoPorcentajeCIF =  (cif * 100) / preciototal;
            resultadoPorcentajeCIF = Math.Round(resultadoPorcentajeCIF, 2);

            resultadoCIFRecalculado = (preciototal * 14) / 100;
            resultadoCIFRecalculado = Math.Round(resultadoCIFRecalculado, 2);

            //CONVIERTO A CADENA PARA PODER TRABAJAR CON EL
            string resultadoPorcentajeCIFS = Convert.ToString(resultadoPorcentajeCIF);
            string resultadoCIFRecalculadoS = Convert.ToString(resultadoCIFRecalculado);

            //VALIDO LA LONJITUD DEL RESULTADO
            if (resultadoPorcentajeCIFS.Length > 7)
            {
                lblPorcentajeCIF.Text = string.Format("{0}", resultadoPorcentajeCIFS.Substring(0, 7));
            }
            else
            {
                lblPorcentajeCIF.Text = Convert.ToString(resultadoPorcentajeCIFS);
            }

            //VALIDO LA LONJITUD DEL RESULTADO
            if (resultadoCIFRecalculadoS.Length > 7)
            {
                txtCostoIndirectosFabricacionRecalculado.Text = string.Format("{0}", resultadoCIFRecalculadoS.Substring(0, 7));
            }
            else
            {
                txtCostoIndirectosFabricacionRecalculado.Text = Convert.ToString(resultadoCIFRecalculadoS);
            }
        }

        //CALCULAR TOTAL - DECIMO SEXTO CÁLCULO
        public void Calcular14_Total2()
        {
            //VALIDO LAS CAJAS DE TEXTO PARA EVITAR ERRORES
            if (txtCostoMateriaPrimaDirecta.Text == "" || txtCostoMateriaPrimaDirecta == null) { txtCostoMateriaPrimaDirecta.Text = "0"; }
            if (txtCostoManoObraDirecta.Text == "" || txtCostoManoObraDirecta == null) { txtCostoManoObraDirecta.Text = "0"; }
            if (txtCostoIndirectosFabricacionRecalculado.Text == "" || txtCostoIndirectosFabricacionRecalculado == null) { txtCostoIndirectosFabricacionRecalculado.Text = "0"; }

            //RECOJO TODOS LOS DATOS NECESARIOS PARA HALLAR MI FÓRMULA
            double dato1 = Convert.ToDouble(txtCostoMateriaPrimaDirecta.Text);
            double dato2 = Convert.ToDouble(txtCostoManoObraDirecta.Text);
            double dato3 = Convert.ToDouble(txtCostoIndirectosFabricacionRecalculado.Text);

            double Total = dato1 + dato2 + dato3;
            txtPrecioProductoUnidadRecalculado.Text = Convert.ToString(Total);
        }
        //-------------------------------------------------------------------------------------------------


        //VALIDACIONES DEL SISTEMA - CAJAS Y OROS COMPONENTES----------------------------------------------
        private void txtLargoModulo_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtAnchoModulo_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtAreaModulo_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtEspesorModulo_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtNumeroCortesCeramico_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar))
            {
                e.Handled = true;
            }
        }

        private void txtNumeroPernos_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar))
            {
                e.Handled = true;
            }
        }

        private void txtLargoPlatina_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtAnchoPlatina_KeyPress(object sender, KeyPressEventArgs e)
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

        //ABERTURAS DE VENTANAS DE DETALLES - VISUALIZACIÓN DE PROCESOS INTERNOS Y EXTERNOS
        private void btnAbrirDetalleCorteCeramico_Click(object sender, EventArgs e)
        {
            string IdentificadorFormulario = lblAnotacionHoraHombreCorteCeramico.Text;
            Modulos.Procesos.ModuloCeramicoFundidoDetalles frmDetallesCalculos = new Modulos.Procesos.ModuloCeramicoFundidoDetalles();
            frmDetallesCalculos.lblTituloIdentificador.Text = IdentificadorFormulario;
            frmDetallesCalculos.panelDesarrolloCorteCeramico.Visible = true;
            frmDetallesCalculos.Show();
        }

        private void btnAbrirDetalleLimpiezaCeramico_Click(object sender, EventArgs e)
        {
            string IdentificadorFormulario = lblAnotacionHoraHombreLimpiezaCeramico.Text;
            Modulos.Procesos.ModuloCeramicoFundidoDetalles frmDetallesCalculos = new Modulos.Procesos.ModuloCeramicoFundidoDetalles();
            frmDetallesCalculos.lblTituloIdentificador.Text = IdentificadorFormulario;
            frmDetallesCalculos.panelDesarrolloLimpiezaCeramico.Visible = true;
            frmDetallesCalculos.Show();
        }

        private void btnAbrirDetalleAcabado_Click(object sender, EventArgs e)
        {
            string IdentificadorFormulario = lblAnotacionHoraHombreAcabado.Text;
            Modulos.Procesos.ModuloCeramicoFundidoDetalles frmDetallesCalculos = new Modulos.Procesos.ModuloCeramicoFundidoDetalles();
            frmDetallesCalculos.lblTituloIdentificador.Text = IdentificadorFormulario;
            frmDetallesCalculos.panelDesarrolloAcabado.Visible = true;
            frmDetallesCalculos.Show();
        }

        private void btnAbrirDetallesEstructurasMetalicas_Click(object sender, EventArgs e)
        {
            string IdentificadorFormulario = lblAnotacionHoraHombreEstructuraMetalica.Text;
            Modulos.Procesos.ModuloCeramicoFundidoDetalles frmDetallesCalculos = new Modulos.Procesos.ModuloCeramicoFundidoDetalles();
            frmDetallesCalculos.lblTituloIdentificador.Text = IdentificadorFormulario;
            frmDetallesCalculos.panelDesarrolloEstructurasMetalicas.Visible = true;

            foreach (DataGridViewRow row in datalistadoRecursosEstructurasMetalicasVisible.Rows)
            {
                frmDetallesCalculos.datalistadoDesarrolloEstructurasMetalicas.Rows.Add(row.Cells[0].Value,
                                             row.Cells[1].Value,
                                             row.Cells[2].Value,
                                             row.Cells[3].Value,
                                             row.Cells[4].Value,
                                             row.Cells[5].Value,
                                             row.Cells[6].Value,
                                             row.Cells[7].Value,
                                             row.Cells[8].Value,
                                             row.Cells[9].Value,
                                             row.Cells[10].Value,
                                             row.Cells[11].Value,
                                             row.Cells[12].Value,
                                             row.Cells[13].Value,
                                             row.Cells[14].Value,
                                             row.Cells[15].Value,
                                             row.Cells[16].Value,
                                             row.Cells[17].Value,
                                             row.Cells[18].Value,
                                             row.Cells[19].Value,
                                             row.Cells[20].Value
                                             );
            }

            frmDetallesCalculos.Show();
        }

        private void btnAbrirDetallesCeramicos_Click(object sender, EventArgs e)
        {
            string IdentificadorFormulario = lblAnotacionHoraHombreCeramico.Text;
            Modulos.Procesos.ModuloCeramicoFundidoDetalles frmDetallesCalculos = new Modulos.Procesos.ModuloCeramicoFundidoDetalles();
            frmDetallesCalculos.lblTituloIdentificador.Text = IdentificadorFormulario;
            frmDetallesCalculos.panelDesarrolloCeramicos.Visible = true;

            foreach (DataGridViewRow row in datalistadoRecursosCeramicoVisible.Rows)
            {
                frmDetallesCalculos.datalistadoDesarrolloCeramicos.Rows.Add(row.Cells[0].Value,
                                             row.Cells[1].Value,
                                             row.Cells[2].Value,
                                             row.Cells[3].Value,
                                             row.Cells[4].Value,
                                             row.Cells[5].Value,
                                             row.Cells[6].Value,
                                             row.Cells[7].Value,
                                             row.Cells[8].Value,
                                             row.Cells[9].Value,
                                             row.Cells[10].Value,
                                             row.Cells[11].Value,
                                             row.Cells[12].Value,
                                             row.Cells[13].Value,
                                             row.Cells[14].Value,
                                             row.Cells[15].Value,
                                             row.Cells[16].Value,
                                             row.Cells[17].Value,
                                             row.Cells[18].Value,
                                             row.Cells[19].Value,
                                             row.Cells[20].Value,
                                             row.Cells[21].Value
                                             );
            }

            frmDetallesCalculos.Show();
        }

        private void btnAbrirDetallesCostoMateriasPrimas_Click(object sender, EventArgs e)
        {
            string IdentificadorFormulario = lblAnotacionCostoMateriaPrimaDirecta.Text;
            Modulos.Procesos.ModuloCeramicoFundidoDetalles frmDetallesCalculos = new Modulos.Procesos.ModuloCeramicoFundidoDetalles();
            frmDetallesCalculos.lblTituloIdentificador.Text = IdentificadorFormulario;
            frmDetallesCalculos.panelDesarrolloCostoMateriaPrimaDirecta.Visible = true;

            foreach (DataGridViewRow row in datalistadoRecurosCostosMateriPrimaDirectoVisible1.Rows)
            {
                frmDetallesCalculos.datalistadoDesarrolloCostosMateriasPrimasDirecto.Rows.Add(row.Cells[0].Value,
                                             row.Cells[1].Value,
                                             row.Cells[2].Value,
                                             row.Cells[3].Value,
                                             row.Cells[4].Value,
                                             row.Cells[5].Value
                                             );
            }

            frmDetallesCalculos.Show();
        }

        private void btnAbrirDetalleCostoManoObraDirecta_Click(object sender, EventArgs e)
        {
            string IdentificadorFormulario = lblAnotacionCostoManoObraDirecto.Text;
            Modulos.Procesos.ModuloCeramicoFundidoDetalles frmDetallesCalculos = new Modulos.Procesos.ModuloCeramicoFundidoDetalles();
            frmDetallesCalculos.lblTituloIdentificador.Text = IdentificadorFormulario;
            frmDetallesCalculos.panelDesarrolloCostoManoObraDirecta.Visible = true;

            foreach (DataGridViewRow row in datalistadoCargarRecursosCostoManoObraDirectaVisible.Rows)
            {
                frmDetallesCalculos.datalistadoCargarRecursosCostoManoObraDirecta.Rows.Add(row.Cells[0].Value,
                                             row.Cells[1].Value,
                                             row.Cells[2].Value,
                                             row.Cells[3].Value,
                                             row.Cells[4].Value,
                                             row.Cells[5].Value
                                             );
            }

            frmDetallesCalculos.Show();
        }

        private void btnAbrirDetalleCostoIndirectosFabricacion_Click(object sender, EventArgs e)
        {
            string IdentificadorFormulario = lblAnotacionCostoIndirectosFabricacion.Text;
            Modulos.Procesos.ModuloCeramicoFundidoDetalles frmDetallesCalculos = new Modulos.Procesos.ModuloCeramicoFundidoDetalles();
            frmDetallesCalculos.lblTituloIdentificador.Text = IdentificadorFormulario;
            frmDetallesCalculos.panelDesarrolloCostoIndirectoFabricacion.Visible = true;

            foreach (DataGridViewRow row in datalistadoCargarRecrusosCostosIndirectosFabriacionVisible.Rows)
            {
                frmDetallesCalculos.datalistadoDesarrolloCostoIndirectosFabricacion.Rows.Add(row.Cells[0].Value,
                                             row.Cells[1].Value,
                                             row.Cells[2].Value,
                                             row.Cells[3].Value,
                                             row.Cells[4].Value,
                                             row.Cells[5].Value
                                             );
            }

            frmDetallesCalculos.Show();
        }

        private void btnAbrirDetallesPrecioProductoUnidad_Click(object sender, EventArgs e)
        {
            string IdentificadorFormulario = lblAnotacionPrecioProductoUnidad.Text;
            Modulos.Procesos.ModuloCeramicoFundidoDetalles frmDetallesCalculos = new Modulos.Procesos.ModuloCeramicoFundidoDetalles();
            frmDetallesCalculos.lblTituloIdentificador.Text = IdentificadorFormulario;
            frmDetallesCalculos.Show();
        }

        //ABRIRI PANEL DE NOTIFICAIONES DE LOS BOTONES DE INFORMACION
        private void btnAbrirNotificacionLargoModulo_Click(object sender, EventArgs e)
        {
            if(panelinformacionLargoModulo.Visible == false)
            {
                panelinformacionLargoModulo.Visible = true;
            }
            else
            {
                panelinformacionLargoModulo.Visible = false;
            }

        }

        private void btnAbrirNotificacionAnchoModulo_Click(object sender, EventArgs e)
        {
            if (panelInformacionAnchoModulo.Visible == false)
            {
                panelInformacionAnchoModulo.Visible = true;
            }
            else
            {
                panelInformacionAnchoModulo.Visible = false;
            }
        }

        private void btnAbrirNotificacionAreaModulo_Click(object sender, EventArgs e)
        {
            if (panelAreaModulo.Visible == false)
            {
                panelAreaModulo.Visible = true;
            }
            else
            {
                panelAreaModulo.Visible = false;
            }
        }

        private void btnAbrirNotificacionEspesorModulo_Click(object sender, EventArgs e)
        {
            if (panelEspesorModulo.Visible == false)
            {
                panelEspesorModulo.Visible = true;
            }
            else
            {
                panelEspesorModulo.Visible = false;
            }
        }
    }
}
