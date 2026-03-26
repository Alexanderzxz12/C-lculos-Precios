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

namespace CalculosPrecios.Modulos.Procesos
{
    public partial class MallasAcero : Form
    {
        double resultadoPesoAcero = 0;
        double resultadoPesoMerma = 0;
        double resultadoHoraXHombre = 0;
        double resultadoNLangeros = 0;
        double resultadoNTransversales = 0;
        double resultadoAreaCortada = 0;
        decimal resultadoNumeroDiscos = 0;
        double resultadoValorXHombre = 0;
        double valorCantidadXMerma = 0;
        double precioPlatinasChapas = 0;
        double resultadoPrecioAcero = 0;
        double resultadoCostoPlatinaChapas = 0;
        double resultadoCostoHoraHombre = 0;
        decimal resultadoCostoDisco = 0;
        decimal resultadoCostoDiscoAcero = 0;
        decimal resultadoProduccion = 0;
        decimal resultadoAdmiistrativo = 0;
        decimal resultadoPorcentajeCifEntreCp = 0;
        decimal resultadoPrecoVenta = 0;
        decimal resultadoNumeroLargeros = 0;
        decimal resultadoNumeroTransversales = 0;
        decimal resultadoTotalLargeros = 0;
        decimal resultadoTotalTransversales = 0;
        decimal resultadoTotalMalla = 0;

        public MallasAcero()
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

        private void panelMovimientoFrm_MouseDown(object sender, MouseEventArgs e)
        {

        }

        private void MallasAcero_Load(object sender, EventArgs e)
        {
            CargarDiaAlambre();
            CargarCkPliegues();
            CargarListadoValorAdicional();
            CargarListadoDensidadAcero();
            CargarRangoPrecios();
            CargarCostoDisco();
            CargarRatioDisco();
            CargarCostoDiscoAceroSuma();
            //CargarCostoAdministrativosSuma();

            cboAplicaPliegues.SelectedIndex = 0;

            if (cboAplicaPliegues.Text == "SI")
            {
                lblValorPliegues.Text = datalistadoMallasAceroPliegues.SelectedCells[1].Value.ToString();
            }
            else
            {
                lblValorPliegues.Text = datalistadoMallasAceroPliegues.SelectedCells[2].Value.ToString();
            }
        }

        //CARGAR COMBOS - PRINCIPALES-----------------------------------------------------------------------------------
        public void CargarDiaAlambre()
        {
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexión.Conexion.conexion;
            con.Open();
            SqlCommand comando = new SqlCommand("SELECT IdDiametrosAlambre, Descripcion, DescripcionEspecifica, ValorHoraHombre1,ValorHoraHombre2, Ratio,Area,Precio  FROM MallasAcero_DiametroAlambre WHERE Estado = 1 ORDER BY (CASE WHEN ISNUMERIC(Descripcion) = 1 THEN CAST(Descripcion AS DECIMAL) END)", con);
            SqlDataAdapter data = new SqlDataAdapter(comando);
            DataTable dt = new DataTable();
            data.Fill(dt);
            cboDiaAlambre.DisplayMember = "Descripcion";
            cboDiaAlambre.ValueMember = "IdDiametrosAlambre";
            DataRow row = dt.Rows[0];
            lblDescripcionEspecificaDiaAlambre.Text = System.Convert.ToString(row["DescripcionEspecifica"]);
            lblRatio.Text = System.Convert.ToString(row["Ratio"]);
            lblArea.Text = System.Convert.ToString(row["Area"]);
            lblPrecioAceroDiametro.Text = System.Convert.ToString(row["Precio"]);
            cboDiaAlambre.DataSource = dt;
        }

        private void cboDiaAlambre_SelectionChangeCommitted(object sender, EventArgs e)
        {
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexión.Conexion.conexion;
            con.Open();
            SqlCommand comando = new SqlCommand("SELECT IdDiametrosAlambre, Descripcion, DescripcionEspecifica, ValorHoraHombre1,ValorHoraHombre2, Ratio,Area,Precio  FROM MallasAcero_DiametroAlambre WHERE Estado = 1 AND IdDiametrosAlambre = @id  ORDER BY ValorOrden", con);
            comando.Parameters.AddWithValue("@id", System.Convert.ToString(cboDiaAlambre.SelectedValue));
            SqlDataAdapter data = new SqlDataAdapter(comando);
            DataTable dt = new DataTable();
            data.Fill(dt);

            if (dt.Rows.Count > 0)
            {
                DataRow row = dt.Rows[0];
                lblDescripcionEspecificaDiaAlambre.Text = System.Convert.ToString(row["DescripcionEspecifica"]);
                lblRatio.Text = System.Convert.ToString(row["Ratio"]);
                lblArea.Text = System.Convert.ToString(row["Area"]);
                lblPrecioAceroDiametro.Text = System.Convert.ToString(row["Precio"]);
            }
        }
        //-------------------------------------------------------------------------------
        //CAGAR LISTADOS-------------------------------------------------------------------
        public void CargarListadoValorAdicional()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexión.Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdMedidaAdicional, Descripcion FROM MallasAcero_Adicional WHERE Estado = 1 AND IdMedidaAdicional = (SELECT MAX(IdMedidaAdicional) FROM MallasAcero_Adicional)", con);
            da.Fill(dt);
            datalistadoMallasAceroAdicional.DataSource = dt;
            con.Close();
        }

        public void CargarListadoDensidadAcero()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexión.Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdDensidadAcero, Descripcion FROM MallasAcero_DencidadAcero WHERE Estado = 1 AND IdDensidadAcero = (SELECT MAX(IdDensidadAcero) FROM MallasAcero_DencidadAcero)", con);
            da.Fill(dt);
            datalistadoDensidadAcero.DataSource = dt;
            con.Close();
        }

        public void CargarListadoCantidadPorcetaje(int cantidad)
        {
            DataTable dt = new DataTable();
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexión.Conexion.conexion;
            con.Open();
            SqlCommand cmd = new SqlCommand();
            cmd = new SqlCommand("MallasAcero_BuscarCantidadMermaPorcentaje", con);
            cmd.CommandType = CommandType.StoredProcedure;
            cmd.Parameters.AddWithValue("@cantidad", cantidad);
            SqlDataAdapter da = new SqlDataAdapter(cmd);
            da.Fill(dt);
            datalistadoCantidadProcentaje.DataSource = dt;
            con.Close();
        }

        public void CargarCkPliegues()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexión.Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdPliegues, SiDescripcion, NoDescripcion FROM MallasAcero_Pliugue WHERE Estado = 1 AND IdPliegues = (SELECT MAX(IdPliegues) FROM MallasAcero_Pliugue)", con);
            da.Fill(dt);
            datalistadoMallasAceroPliegues.DataSource = dt;
            con.Close();
        }

        public void CargarRangoPrecios()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexión.Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdRangoFlPrecio, RangoInicial, RangoFinal, Precio FROM MallasAcero_RangoFlPrecio WHERE Estado = 1", con);
            da.Fill(dt);
            datalistadoRangoPrecio.DataSource = dt;
            con.Close();
        }

        public void CargarRecursosDiaemtro(int iddiametro)
        {
            datalistadoRecursosDiametroVisible.Rows.Clear();

            DataTable dt = new DataTable();
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand cmd = new SqlCommand();
            cmd = new SqlCommand("BusquedaRecursosSegunDiametroAlambre_MallasAcero", con);
            cmd.CommandType = CommandType.StoredProcedure;
            cmd.Parameters.AddWithValue("@iddiametro", iddiametro);
            SqlDataAdapter da = new SqlDataAdapter(cmd);
            da.Fill(dt);
            datalistadoRecursosDiametro.DataSource = dt;
            con.Close();

            foreach (DataGridViewRow row in datalistadoRecursosDiametro.Rows)
            {
                string valor1 = row.Cells[1].Value.ToString();
                if (txtTotalMallas.Text == "" || txtTotalMallas == null) { txtTotalMallas.Text = "0"; }
                string valor2 = txtTotalMallas.Text;
                string valor3 = row.Cells[3].Value.ToString();
                string valor4 = row.Cells[4].Value.ToString();
                string valor5 = row.Cells[5].Value.ToString();
                string valor6 = "";
                string valor7 = "";
                string valor8 = "";
                string valor9 = "";
                string valor10 = "";
                string valor11 = "";
                string ResultadoFinal = "";

                //OPERACIONES 0
                if (txtSpa.Text == "" || txtSpa == null) { txtSpa.Text = "0"; }
                if (txtFl.Text == "" || txtFl == null) { txtFl.Text = "0"; }

                double spa = Convert.ToDouble(txtSpa.Text);
                double fl = Convert.ToDouble(txtFl.Text);

                double valor1O = spa / 1000 * fl / 1000;
                valor1 = Convert.ToString(valor1O);

                //OPERACIONES 1
                CargarDiversosCostosSegunConcepto("SetUpDeformadora");
                if (txtCantidad.Text == "" || txtCantidad == null) { txtCantidad.Text = "0"; }

                double cantidad = Convert.ToDouble(txtCantidad.Text);
                double costo1_1 = Convert.ToDouble(datalistadoBusquedaRecurosCostos.SelectedCells[1].Value.ToString());

                double valor6O = (1.4 / cantidad) * costo1_1;
                valor6 = Convert.ToString(valor6O);

                //OPERACIONES 2
                CargarDiversosCostosSegunConcepto("Deformadora");
                double costo1_2 = Convert.ToDouble(datalistadoBusquedaRecurosCostos.SelectedCells[1].Value.ToString());
                double costo2_2 = Convert.ToDouble(datalistadoBusquedaRecurosCostos.SelectedCells[2].Value.ToString());

                double valor7O = Convert.ToDouble(valor2) * Convert.ToDouble(valor3) * (costo1_2 + costo2_2);

                //OPERACIONES 3
                CargarDiversosCostosSegunConcepto("SetUpTejido");
                double costo1_3 = Convert.ToDouble(datalistadoBusquedaRecurosCostos.SelectedCells[1].Value.ToString());
                double costo2_3 = Convert.ToDouble(datalistadoBusquedaRecurosCostos.SelectedCells[2].Value.ToString());

                double valor8O = (Convert.ToDouble(valor4) / cantidad) * (costo1_3 + costo2_3);

                //OPERACIONES 4
                CargarDiversosCostosSegunConcepto("Tejido");
                double costo1_4 = Convert.ToDouble(datalistadoBusquedaRecurosCostos.SelectedCells[1].Value.ToString());

                double valor9O = (Convert.ToDouble(valor1) / Convert.ToDouble(valor5)) * costo1_4;

                //OPERACIONES 5
                CargarDiversosCostosSegunConcepto("CorteMalla");
                double costo1_5 = Convert.ToDouble(datalistadoBusquedaRecurosCostos.SelectedCells[1].Value.ToString());

                double valor10O = ((0.18 * Convert.ToDouble(valor1)) / 1.8) * costo1_5;

                //OPERACIONES 6
                double valor11O = 0;
                if (cboAplicaPliegues.Text == "SI")
                {
                    CargarDiversosCostosSegunConcepto("Plegado");
                    double costo1_6 = Convert.ToDouble(datalistadoBusquedaRecurosCostos.SelectedCells[1].Value.ToString());
                    double costo2_6 = Convert.ToDouble(datalistadoBusquedaRecurosCostos.SelectedCells[2].Value.ToString());

                     valor11O = 0.33 * (costo1_6 + costo2_6);
                }

                //RESULTADO FINAL
                double ResultadoFinalO = valor6O + valor7O + valor8O + valor9O + valor10O + valor11O;

                //MUESTRA DE DATOS
                valor6 = Convert.ToString(valor6O);
                valor7 = Convert.ToString(valor7O);
                valor8 = Convert.ToString(valor8O);
                valor9 = Convert.ToString(valor9O);
                valor10 = Convert.ToString(valor10O);
                valor11 = Convert.ToString(valor11O);
                ResultadoFinal = Convert.ToString(ResultadoFinalO);

                datalistadoRecursosDiametroVisible.Rows.Add(new[] { valor1, valor2, valor3, valor4, valor5, valor6, valor7, valor8, valor9, valor10, valor11, ResultadoFinal});
            }
        }

        public void CargarDiversosCostosSegunConcepto(string concepto)
        {
            DataTable dt = new DataTable();
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand cmd = new SqlCommand();
            cmd = new SqlCommand("BusquedaRecursosSegunCostoRecursos_MallasAcero", con);
            cmd.CommandType = CommandType.StoredProcedure;
            cmd.Parameters.AddWithValue("@descripcion", concepto);
            SqlDataAdapter da = new SqlDataAdapter(cmd);
            da.Fill(dt);
            datalistadoBusquedaRecurosCostos.DataSource = dt;
            con.Close();
        }

        public void CargarCostoDisco()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexión.Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdCostoDisco, Descripcion FROM MallasAcero_CostoDisco WHERE Estado = 1 AND IdCostoDisco = (SELECT MAX(IdCostoDisco) FROM MallasAcero_CostoDisco)", con);
            da.Fill(dt);
            datalistadoCostoDisco.DataSource = dt;
            con.Close();

            lblCostoDisco.Text = datalistadoCostoDisco.SelectedCells[1].Value.ToString();
        }

        public void CargarRatioDisco()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexión.Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdRatioDisco, Descripcion FROM MallasAcero_RatioDisco WHERE Estado = 1 AND IdRatioDisco = (SELECT MAX(IdRatioDisco) FROM MallasAcero_RatioDisco)", con);
            da.Fill(dt);
            datalistadoRatioDisco.DataSource = dt;
            con.Close();

            lblRatioNumeroDisco.Text = datalistadoRatioDisco.SelectedCells[1].Value.ToString();
        }

        public void CargarCostoDiscoAceroSuma()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexión.Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdCostoDiscoAceroSuma, Descripcion FROM MallasAcero_CostoDiscoAceroSuma WHERE Estado = 1 AND IdCostoDiscoAceroSuma = (SELECT MAX(IdCostoDiscoAceroSuma) FROM MallasAcero_CostoDiscoAceroSuma)", con);
            da.Fill(dt);
            datalistadoCostoDiscoAcero.DataSource = dt;
            con.Close();

            lblPorecntajeCostoIndirectoFabrica.Text = datalistadoCostoDiscoAcero.SelectedCells[1].Value.ToString();
        }

        //public void CargarCostoAdministrativosSuma()
        //{
        //    DataTable dt = new DataTable();
        //    SqlDataAdapter da;
        //    SqlConnection con = new SqlConnection();
        //    con.ConnectionString = Conexión.Conexion.conexion;
        //    con.Open();
        //    da = new SqlDataAdapter("SELECT IdCostoAdministrativoSuma, Descripcion FROM MallasAcero_CostoAdministrativoSuma WHERE Estado = 1 AND IdCostoAdministrativoSuma = (SELECT MAX(IdCostoAdministrativoSuma) FROM MallasAcero_CostoAdministrativoSuma)", con);
        //    da.Fill(dt);
        //    datalistadoCostoAdministrtivo.DataSource = dt;
        //    con.Close();

        //    txtPorentajeAdministrativo.Text = datalistadoCostoAdministrtivo.SelectedCells[1].Value.ToString();
        //}
        //------------------------------------------------------------------------------------

        private void txtCantidad_TextChanged(object sender, EventArgs e)
        {
            if (txtCantidad.Text == "" || txtCantidad == null) { txtCantidad.Text = "0"; }

            int cantidad = Convert.ToInt32(txtCantidad.Text);
            valorCantidadXMerma = 0;
            CargarListadoCantidadPorcetaje(cantidad);

            if (datalistadoCantidadProcentaje.Rows.Count != 0)
            {
                if (cantidad == Convert.ToInt32(datalistadoCantidadProcentaje.SelectedCells[1].Value.ToString()))
                {
                    valorCantidadXMerma = Convert.ToDouble(datalistadoCantidadProcentaje.SelectedCells[2].Value.ToString());
                }
            }
            else
            {
                CargarListadoCantidadPorcetaje(Convert.ToInt32(000));
                valorCantidadXMerma = Convert.ToDouble(datalistadoCantidadProcentaje.SelectedCells[2].Value.ToString());
            }
        }

        private void txtFl_TextChanged(object sender, EventArgs e)
        {
            if (txtFl.Text == "" || txtFl == null) { txtFl.Text = "0"; }

            double datofl = Convert.ToDouble(txtFl.Text);
            if (datofl > 2200)
            {
                MessageBox.Show("El valor no puede ser mayor a 2200mm", "Validación del sistema", MessageBoxButtons.OK);
                txtFl.Text = "0";
            }

            foreach (DataGridViewRow row in datalistadoRangoPrecio.Rows)
            {
                double fl = Convert.ToDouble(txtFl.Text);

                double flinicial = Convert.ToDouble(row.Cells[1].Value.ToString());
                double flfinal = Convert.ToDouble(row.Cells[2].Value.ToString());
                double precio = Convert.ToDouble(row.Cells[3].Value.ToString());

                if (fl >= flinicial && fl <= flfinal)
                {
                    precioPlatinasChapas = precio;
                }
            }
        }

        private void cboAplicaPliegues_SelectedIndexChanged(object sender, EventArgs e)
        {
            double datofl = 0;
            if (cboAplicaPliegues.Text == "SI")
            {
                lblValorPliegues.Text = datalistadoMallasAceroPliegues.SelectedCells[1].Value.ToString();

                if (txtFl.Text == "" || txtFl.Text == null) { txtFl.Text = "0"; }

                if (txtFl.Text != "")
                {
                    datofl = Convert.ToDouble(txtFl.Text);
                }
                else
                {
                    datofl = Convert.ToDouble(0);
                }
                if (datofl > 2200)
                {
                    MessageBox.Show("El valor no puede ser mayor a 2200mm", "Validación del sistema", MessageBoxButtons.OK);
                    txtFl.Text = "0";
                }

                txtPlatinasChapas.Text = "2";
            }
            else
            {
                lblValorPliegues.Text = datalistadoMallasAceroPliegues.SelectedCells[2].Value.ToString();
                txtPlatinasChapas.Text = "0";
            }
        }

        private void btnCalcular_Click(object sender, EventArgs e)
        {
            if (txtCantidad.Text == "")
            {
                MessageBox.Show("Falto ingresar la cantidad", "Validación del sistema", MessageBoxButtons.OK);
            }

            if (txtSpa.Text == "")
            {
                MessageBox.Show("Falto ingresar el campo SPA", "Validación del sistema", MessageBoxButtons.OK);
            }

            if (txtAberturaLargo.Text == "")
            {
                MessageBox.Show("Falto ingresar el largo", "Validación del sistema", MessageBoxButtons.OK);
            }

            if (txtAncho.Text == "")
            {
                MessageBox.Show("Falto ingresar el ancho", "Validación del sistema", MessageBoxButtons.OK);
            }

            CargarRecursosDiaemtro(Convert.ToInt32(cboDiaAlambre.SelectedValue.ToString()));
            Calcular1_PesoAcero();
            Calcular2_PesoMerma();
            Calcular4_Largeros();
            Calcular5_Transversales();
            Calcular6_NumeroDiscos();
            Calcular7_CostoPlatinasChapas();

            Calcular15_NumeroLargeros();
            Calcular16_NumeroTransversales();
            Calcular17_TotalLargeros();
            Calcular18_TotalTransversales();
            Calcular19_TotalMalla();

            CargarRecursosDiaemtro(Convert.ToInt32(cboDiaAlambre.SelectedValue.ToString()));
            Calcular8_CostoHoraHombre();
            Calcular9_CostoAcero();
            Calcular10_CosteDiscos();
            Calcular11_CostosIndirectos();
            Calcular12_CostoAdministrativos();
            Calcular13_PorcentajeCifEntreCp();
            Calcular14_PrecioVenta();
        }

        private void btnPorcentaje_Click(object sender, EventArgs e)
        {
            Calcular11_CostosIndirectos();
            Calcular12_CostoAdministrativos();
            Calcular13_PorcentajeCifEntreCp();
            Calcular14_PrecioVenta();
        }

        //--------------------------------------------------------------------------------

        //CALCULOS--------------------------------------------------------------------
        public void Calcular1_PesoAcero()
        {
            //VALIDO LAS CAJAS DE TEXTO PARA EVITAR ERRORES
            if (txtCantidad.Text == "" || txtCantidad == null) { txtCantidad.Text = "0"; }
            if (txtSpa.Text == "" || txtSpa == null) { txtSpa.Text = "0"; }
            if (txtFl.Text == "" || txtFl == null) { txtFl.Text = "0"; }
            if (txtAberturaLargo.Text == "" || txtAberturaLargo == null) { txtAberturaLargo.Text = "0"; }
            if (txtAncho.Text == "" || txtAncho == null) { txtAncho.Text = "0"; }

            //RECOJO TODOS LOS DATOS NECESARIOS PARA HALLAR MI FORMULA
            double cantidad = Convert.ToDouble(txtCantidad.Text);
            double spa = Convert.ToDouble(txtSpa.Text);
            double fl = Convert.ToDouble(txtFl.Text);
            double diametroalambre = Convert.ToDouble(cboDiaAlambre.Text);
            double largo = Convert.ToDouble(txtAberturaLargo.Text);
            double ancho = Convert.ToDouble(txtAncho.Text);
            double pliegue = Convert.ToDouble(lblValorPliegues.Text);  //DATO DINAMICO 1
            double adicional = Convert.ToDouble(datalistadoMallasAceroAdicional.SelectedCells[1].Value.ToString()); //DATO DINAMICO 2
            double densidadacero = Convert.ToDouble(datalistadoDensidadAcero.SelectedCells[1].Value.ToString()); //DATO DINAMICO 3

            //OPERAO CON LA FORMULA DADA
            resultadoPesoAcero = (spa + pliegue) * (fl + adicional) * (1 - ((largo * ancho) / ((largo + diametroalambre) * (ancho + diametroalambre)))) * diametroalambre * densidadacero;
            resultadoPesoAcero = Math.Round(resultadoPesoAcero, 2);
            //CONVIERTO A CADENA PARA PODER TRABAJAR CON EL
            string resultadoS = Convert.ToString(resultadoPesoAcero);

            //VALIDO LA LONJITUD DEL RESULTADO
            if (resultadoS.Length > 7)
            {
                txtPesoAcero.Text = string.Format("{0}", resultadoS.Substring(0, 7));
            }
            else
            {
                txtPesoAcero.Text = Convert.ToString(resultadoS);
            }
        }

        public void Calcular2_PesoMerma()
        {
            //VALIDO LAS CAJAS DE TEXTO PARA EVITAR ERRORES
            if (txtPesoAcero.Text == "" || txtPesoAcero == null) { txtPesoAcero.Text = "0"; }

            //RECOJO TODOS LOS DATOS NECESARIOS PARA HALLAR MI FORMULA
            double pesoacero = Convert.ToDouble(txtPesoAcero.Text);

            //OPERAO CON LA FORMULA DADA, EL valorCantidadXMerma LO HALLO CON EL EVENTO TEXTCHANGED DE CANTIDAD 
            resultadoPesoMerma = pesoacero * valorCantidadXMerma;
            resultadoPesoMerma = Math.Round(resultadoPesoMerma, 2);
            //CONVIERTO A CADENA PARA PODER TRABAJAR CON EL
            string resultadoPesoMermaS = Convert.ToString(resultadoPesoMerma);

            //VALIDO LA LONJITUD DEL RESULTADO
            if (resultadoPesoMermaS.Length > 7)
            {
                txtPesoMerma.Text = string.Format("{0}", resultadoPesoMermaS.Substring(0, 7));
            }
            else
            {
                txtPesoMerma.Text = Convert.ToString(resultadoPesoMermaS);
            }
        }

        public void Calcular4_Largeros()
        {
            if (txtFl.Text == "" || txtFl == null) { txtFl.Text = "0"; }
            if (txtAncho.Text == "" || txtAncho == null) { txtAncho.Text = "0"; }
            if (cboDiaAlambre.Text == "" || cboDiaAlambre == null) { cboDiaAlambre.Text = "0"; }

            double fl = Convert.ToDouble(txtFl.Text);
            double ancho = Convert.ToDouble(txtAncho.Text);
            double diametroalalmbre = Convert.ToDouble(cboDiaAlambre.Text);

            resultadoNLangeros = fl / (ancho + diametroalalmbre);
            resultadoNLangeros = Math.Round(resultadoNLangeros);

            string resultadoNLangerosS = Convert.ToString(resultadoNLangeros);

            if (resultadoNLangerosS.Length > 7)
            {
                lblNumerosLargos.Text = string.Format("{0}", resultadoNLangerosS.Substring(0, 7));
            }
            else
            {
                lblNumerosLargos.Text = Convert.ToString(resultadoNLangerosS);
            }
        }

        public void Calcular5_Transversales()
        {
            if (txtSpa.Text == "" || txtSpa == null) { txtSpa.Text = "0"; }
            if (txtAberturaLargo.Text == "" || txtAberturaLargo == null) { txtAberturaLargo.Text = "0"; }
            if (cboDiaAlambre.Text == "" || cboDiaAlambre == null) { cboDiaAlambre.Text = "0"; }

            double spa = Convert.ToDouble(txtSpa.Text);
            double aberturalargo = Convert.ToDouble(txtAberturaLargo.Text);
            double diametroalalmbre = Convert.ToDouble(cboDiaAlambre.Text);

            resultadoNTransversales = spa / (aberturalargo + diametroalalmbre);
            resultadoNTransversales = Math.Round(resultadoNTransversales);

            string resultadoNTransversalesS = Convert.ToString(resultadoNTransversales);

            if (resultadoNTransversalesS.Length > 7)
            {
                lblNumeroTransversales.Text = string.Format("{0}", resultadoNTransversalesS.Substring(0, 7));
            }
            else
            {
                lblNumeroTransversales.Text = Convert.ToString(resultadoNTransversalesS);
            }
        }

        public void Calcular6_NumeroDiscos()
        {
            if (lblRatio.Text == "" || lblRatio == null) { lblRatio.Text = "0"; }
            if (lblArea.Text == "" || lblArea == null) { lblArea.Text = "0"; }
            if (lblNumeroTransversales.Text == "" || lblNumeroTransversales == null || lblNumeroTransversales.Text == "***") { lblNumeroTransversales.Text = "0"; }
            if (lblNumerosLargos.Text == "" || lblNumerosLargos == null || lblNumerosLargos.Text == "***") { lblNumerosLargos.Text = "0"; }

            double ratio = Convert.ToDouble(lblRatio.Text);
            double area = Convert.ToDouble(lblArea.Text);
            double transversales = Convert.ToDouble(lblNumerosLargos.Text);
            double largeros = Convert.ToDouble(lblNumeroTransversales.Text);

            resultadoAreaCortada = area * largeros * 2 + area * transversales * 2;

            string resultadoAreaCortadaS = resultadoAreaCortada.ToString("0.###");

            lblAreaCortada.Text = Convert.ToString(resultadoAreaCortadaS);

            if (lblAreaCortada.Text == "" || lblAreaCortada == null) { lblAreaCortada.Text = "0"; }

            decimal areacortada = Convert.ToDecimal(lblAreaCortada.Text);

            resultadoNumeroDiscos = areacortada / Convert.ToDecimal(lblRatioNumeroDisco.Text);
            resultadoNumeroDiscos = Decimal.Round(resultadoNumeroDiscos, 5);

            string resultadoNumeroDiscosS = resultadoNumeroDiscos.ToString("0.###");
            txtNDiscos.Text = resultadoNumeroDiscosS;
        }

        public void Calcular7_CostoPlatinasChapas()
        {
            if (txtPlatinasChapas.Text == "" || txtPlatinasChapas == null) { txtPlatinasChapas.Text = "0"; }

            double platinasChapas = Convert.ToDouble(txtPlatinasChapas.Text);

            resultadoCostoPlatinaChapas = platinasChapas * precioPlatinasChapas;
            string resultadoCostoPlatinaChapasS = Convert.ToString(resultadoCostoPlatinaChapas);

            if (resultadoCostoPlatinaChapasS.Length > 7)
            {
                txtCostoPlatinaChapas.Text = string.Format("{0}", resultadoCostoPlatinaChapasS.Substring(0, 7));
            }
            else
            {
                txtCostoPlatinaChapas.Text = Convert.ToString(resultadoCostoPlatinaChapasS);
            }
        }

        public void Calcular8_CostoHoraHombre()
        {
            double costoHoraHombre = Convert.ToDouble(datalistadoRecursosDiametroVisible.SelectedCells[11].Value.ToString());


            costoHoraHombre = Math.Round(costoHoraHombre, 2);
            string costoHoraHombreS = Convert.ToString(costoHoraHombre);

            txtCostoHh.Text = costoHoraHombreS;
        }

        public void Calcular9_CostoAcero()
        {
            if (txtPesoAcero.Text == "" || txtPesoAcero == null) { txtPesoAcero.Text = "0"; }
            if (txtPesoMerma.Text == "" || txtPesoMerma == null) { txtPesoMerma.Text = "0"; }
            if (lblPrecioAceroDiametro.Text == "" || lblPrecioAceroDiametro == null) { lblPrecioAceroDiametro.Text = "0"; }

            double pesoacero = Convert.ToDouble(txtPesoAcero.Text);
            double pesomerma = Convert.ToDouble(txtPesoMerma.Text);
            double precioacerodiametro = Convert.ToDouble(lblPrecioAceroDiametro.Text);

            resultadoPrecioAcero = precioacerodiametro * (pesoacero + pesomerma);
            resultadoPrecioAcero = Math.Round(resultadoPrecioAcero, 2);
            string resultadoPrecioAceroS = Convert.ToString(resultadoPrecioAcero);

            if (resultadoPrecioAceroS.Length > 7)
            {
                txtCostoAcero.Text = string.Format("{0}", resultadoPrecioAceroS.Substring(0, 7));
            }
            else
            {
                txtCostoAcero.Text = Convert.ToString(resultadoPrecioAceroS);
            }
        }

        public void Calcular10_CosteDiscos()
        {
            if (txtNDiscos.Text == "" || txtNDiscos == null) { txtNDiscos.Text = "0"; }
            if (lblArea.Text == "" || lblArea == null) { lblArea.Text = "0"; }
            if (lblCostoDisco.Text == "" || lblCostoDisco == null) { lblArea.Text = "0"; }

            decimal ndiscos = Convert.ToDecimal(txtNDiscos.Text);
            decimal area = Convert.ToDecimal(lblArea.Text);
            decimal costodisco = Convert.ToDecimal(lblCostoDisco.Text);

            resultadoCostoDisco = ndiscos * costodisco;
            string resultadoCostoDiscoS = Convert.ToString(resultadoCostoDisco);

            if (resultadoCostoDiscoS.Length > 10)
            {
                txtCostoDisco.Text = string.Format("{0}", resultadoCostoDiscoS.Substring(0, 10));
            }
            else
            {
                txtCostoDisco.Text = Convert.ToString(resultadoCostoDiscoS);
            }
        }

        public void Calcular11_CostosIndirectos()
        {
            if (txtCostoAcero.Text == "" || txtCostoAcero == null) { txtCostoAcero.Text = "0"; }
            if (txtCostoPlatinaChapas.Text == "" || txtCostoPlatinaChapas == null) { txtCostoPlatinaChapas.Text = "0"; }
            if (txtCostoHh.Text == "∞" || txtCostoHh == null) { txtCostoHh.Text = "0"; }
            if (txtCostoDisco.Text == "" || txtCostoDisco == null) { txtCostoDisco.Text = "0"; }

            decimal costoacero = Convert.ToDecimal(txtCostoAcero.Text);
            decimal costochapas = Convert.ToDecimal(txtCostoPlatinaChapas.Text);
            decimal costohh = Convert.ToDecimal(txtCostoHh.Text);
            decimal costodiscos = Convert.ToDecimal(txtCostoDisco.Text);
            decimal datomultiplicador = Convert.ToDecimal(datalistadoCostoDiscoAcero.SelectedCells[1].Value.ToString());

            resultadoCostoDiscoAcero = (costoacero + costochapas + costohh + costodiscos) * datomultiplicador;
            resultadoCostoDiscoAcero = Math.Round(resultadoCostoDiscoAcero, 2);
            string resultadoCostoDiscoAceroS = Convert.ToString(resultadoCostoDiscoAcero);

            if (resultadoCostoDiscoAceroS.Length > 7)
            {
                txtCostoIndirectoFabrica.Text = string.Format("{0}", resultadoCostoDiscoAceroS.Substring(0, 7));
            }
            else
            {
                txtCostoIndirectoFabrica.Text = Convert.ToString(resultadoCostoDiscoAceroS);
            }
        }

        public void Calcular12_CostoAdministrativos()
        {
            if (txtCostoAcero.Text == "" || txtCostoAcero == null) { txtCostoAcero.Text = "0"; }
            if (txtCostoPlatinaChapas.Text == "" || txtCostoPlatinaChapas == null) { txtCostoPlatinaChapas.Text = "0"; }
            if (txtCostoHh.Text == "" || txtCostoHh == null) { txtCostoHh.Text = "0"; }
            if (txtCostoDisco.Text == "" || txtCostoDisco == null) { txtCostoDisco.Text = "0"; }
            if (txtCostoIndirectoFabrica.Text == "" || txtCostoIndirectoFabrica == null) { txtCostoIndirectoFabrica.Text = "0"; }
            //if (txtPorentajeAdministrativo.Text == "" || txtPorentajeAdministrativo == null) { txtPorentajeAdministrativo.Text = "0"; }

            decimal costoacero = Convert.ToDecimal(txtCostoAcero.Text);
            decimal costochapas = Convert.ToDecimal(txtCostoPlatinaChapas.Text);
            decimal costohh = Convert.ToDecimal(txtCostoHh.Text);
            decimal costodiscos = Convert.ToDecimal(txtCostoDisco.Text);
            decimal costoindirectofabrica = Convert.ToDecimal(txtCostoIndirectoFabrica.Text);
            //decimal datomultiplicador = Convert.ToDecimal(txtPorentajeAdministrativo.Text);

            resultadoProduccion = costoacero + costochapas + costohh + costodiscos + costoindirectofabrica;
            resultadoProduccion = Math.Round(resultadoProduccion, 2);
            string resultadoProduccionS = Convert.ToString(resultadoProduccion);
            //resultadoAdmiistrativo = (costoacero + costochapas + costohh + costodiscos + costoindirectofabrica) * datomultiplicador;
            //resultadoAdmiistrativo = Math.Round(resultadoAdmiistrativo, 2);
            //string resultadoAdmiistrativoS = Convert.ToString(resultadoAdmiistrativo);

            //if (resultadoAdmiistrativoS.Length > 7)
            //{
            //    txtCostoAdministrativoVenta.Text = string.Format("{0}", resultadoAdmiistrativoS.Substring(0, 7));
            //}
            //else
            //{
            //    txtCostoAdministrativoVenta.Text = Convert.ToString(resultadoAdmiistrativoS);
            //}

            if (resultadoProduccionS.Length > 7)
            {
                txtTotalProduccion.Text = string.Format("{0}", resultadoProduccionS.Substring(0, 7));
            }
            else
            {
                txtTotalProduccion.Text = Convert.ToString(resultadoProduccionS);
            }
        }

        public void Calcular13_PorcentajeCifEntreCp()
        {
            if (txtTotalProduccion.Text == "" || txtTotalProduccion == null) { txtTotalProduccion.Text = "0"; }
            if (txtCostoIndirectoFabrica.Text == "" || txtCostoIndirectoFabrica == null) { txtCostoIndirectoFabrica.Text = "0"; }

            decimal costotoalproduccion = Convert.ToDecimal(txtTotalProduccion.Text);
            decimal costoindirectofabricacion = Convert.ToDecimal(txtCostoIndirectoFabrica.Text);

            resultadoPorcentajeCifEntreCp = costoindirectofabricacion / costotoalproduccion;
            resultadoPorcentajeCifEntreCp = resultadoPorcentajeCifEntreCp * 100;
            string resultadoPorcentajeCifEntreCpS = Convert.ToString(resultadoPorcentajeCifEntreCp);

            if (resultadoPorcentajeCifEntreCpS.Length > 7)
            {
                lblPorcentajeCifEntreCp.Text = string.Format("{0}", resultadoPorcentajeCifEntreCpS.Substring(0, 7));
            }
            else
            {
                lblPorcentajeCifEntreCp.Text = Convert.ToString(resultadoPorcentajeCifEntreCpS);
            }
        }

        public void Calcular14_PrecioVenta()
        {
            //if (txtCostoTotal.Text == "" || txtCostoTotal == null) { txtCostoTotal.Text = "0"; }
            //if (txtUnidad.Text == "" || txtUnidad == null) { txtUnidad.Text = "0"; }

            //decimal costototal = Convert.ToDecimal(txtCostoTotal.Text);
            //decimal unidadpor = Convert.ToDecimal(txtUnidad.Text);

            //resultadoPrecoVenta = costototal / (1 - unidadpor / 100);
            //resultadoPrecoVenta = Math.Round(resultadoPrecoVenta, 2);
            //string resultadoPrecoVentaS = Convert.ToString(resultadoPrecoVenta);

            //if (resultadoPrecoVentaS.Length > 7)
            //{
            //    txtPrecioVenta.Text = string.Format("{0}", resultadoPrecoVentaS.Substring(0, 7));
            //}
            //else
            //{
            //    txtPrecioVenta.Text = Convert.ToString(resultadoPrecoVentaS);
            //}
        }

        public void Calcular15_NumeroLargeros()
        {
            if (txtFl.Text == "" || txtFl == null) { txtFl.Text = "0"; }
            if (cboDiaAlambre.Text == "" || cboDiaAlambre == null) { cboDiaAlambre.Text = "0"; }
            if (txtAncho.Text == "" || txtAncho == null) { txtAncho.Text = "0"; }

            decimal fl = Convert.ToDecimal(txtFl.Text);
            decimal diametro = Convert.ToDecimal(cboDiaAlambre.Text);
            decimal ancho = Convert.ToDecimal(txtAncho.Text);

            resultadoNumeroLargeros = fl / (diametro + ancho);
            resultadoNumeroLargeros = Math.Round(resultadoNumeroLargeros, 0);
            string resultadoNumeroLargerosS = Convert.ToString(resultadoNumeroLargeros);

            if (resultadoNumeroLargerosS.Length > 7)
            {
                txtNLargeros.Text = string.Format("{0}", resultadoNumeroLargerosS.Substring(0, 7));
            }
            else
            {
                txtNLargeros.Text = Convert.ToString(resultadoNumeroLargerosS);
            }
        }

        public void Calcular16_NumeroTransversales()
        {
            if (txtSpa.Text == "" || txtSpa == null) { txtSpa.Text = "0"; }
            if (cboDiaAlambre.Text == "" || cboDiaAlambre == null) { cboDiaAlambre.Text = "0"; }
            if (txtAberturaLargo.Text == "" || txtAberturaLargo == null) { txtAberturaLargo.Text = "0"; }

            decimal spa = Convert.ToDecimal(txtSpa.Text);
            decimal diametro = Convert.ToDecimal(cboDiaAlambre.Text);
            decimal largo = Convert.ToDecimal(txtAberturaLargo.Text);

            resultadoNumeroTransversales = spa / (diametro + largo);
            resultadoNumeroTransversales = Math.Round(resultadoNumeroTransversales, 0);
            string resultadoNumeroTransversalesS = Convert.ToString(resultadoNumeroTransversales);

            if (resultadoNumeroTransversalesS.Length > 7)
            {
                txtNTransversales.Text = string.Format("{0}", resultadoNumeroTransversalesS.Substring(0, 7));
            }
            else
            {
                txtNTransversales.Text = Convert.ToString(resultadoNumeroTransversalesS);
            }
        }

        public void Calcular17_TotalLargeros()
        {
            if (txtNLargeros.Text == "" || txtNLargeros == null) { txtNLargeros.Text = "0"; }
            if (txtSpa.Text == "" || txtSpa == null) { txtSpa.Text = "0"; }
            if (txtCantidad.Text == "" || txtCantidad == null) { txtCantidad.Text = "0"; }
            if (lblValorPliegues.Text == "*" || lblValorPliegues == null) { lblValorPliegues.Text = "0"; }

            decimal numeroLargeros = Convert.ToDecimal(txtNLargeros.Text);
            decimal spa = Convert.ToDecimal(txtSpa.Text);
            decimal cantidad = Convert.ToDecimal(txtCantidad.Text);
            decimal valorPliegue = Convert.ToDecimal(lblValorPliegues.Text);

            if (numeroLargeros == 0 || spa == 0 || cantidad == 0)
            {
                resultadoTotalLargeros = 0;
            }
            else
            {
                resultadoTotalLargeros = numeroLargeros * (spa + valorPliegue + 800 / cantidad) / 1000;
            }

            resultadoTotalLargeros = Math.Round(resultadoTotalLargeros, 0);
            string resultadoTotalLargerosS = Convert.ToString(resultadoTotalLargeros);

            if (resultadoTotalLargerosS.Length > 7)
            {
                txtTLargeros.Text = string.Format("{0}", resultadoTotalLargerosS.Substring(0, 7));
            }
            else
            {
                txtTLargeros.Text = Convert.ToString(resultadoTotalLargerosS);
            }
        }

        public void Calcular18_TotalTransversales()
        {
            if (txtNTransversales.Text == "" || txtNTransversales == null) { txtNTransversales.Text = "0"; }
            if (txtFl.Text == "" || txtFl == null) { txtFl.Text = "0"; }

            decimal numeroTranversales = Convert.ToDecimal(txtNTransversales.Text);
            decimal fl = Convert.ToDecimal(txtFl.Text);

            resultadoTotalTransversales = numeroTranversales * (fl + 200) / 1000;
            resultadoTotalTransversales = Math.Round(resultadoTotalTransversales, 0);
            string resultadoTotalTransversalesS = Convert.ToString(resultadoTotalTransversales);

            if (resultadoTotalTransversalesS.Length > 7)
            {
                txtTTransversales.Text = string.Format("{0}", resultadoTotalTransversalesS.Substring(0, 7));
            }
            else
            {
                txtTTransversales.Text = Convert.ToString(resultadoTotalTransversalesS);
            }
        }

        public void Calcular19_TotalMalla()
        {
            if (txtTLargeros.Text == "" || txtTLargeros == null) { txtTLargeros.Text = "0"; }
            if (txtTTransversales.Text == "" || txtTTransversales == null) { txtTTransversales.Text = "0"; }
            
            decimal totalTranversales = Convert.ToDecimal(txtTTransversales.Text);
            decimal totalLargeros = Convert.ToDecimal(txtTLargeros.Text);

            resultadoTotalMalla = totalTranversales + totalLargeros;
            resultadoTotalMalla = Math.Ceiling(resultadoTotalMalla);
            string resultadoTotalMallaS = Convert.ToString(resultadoTotalMalla);

            if (resultadoTotalMallaS.Length > 7)
            {
                txtTotalMallas.Text = string.Format("{0}", resultadoTotalMallaS.Substring(0, 7));
            }
            else
            {
                txtTotalMallas.Text = Convert.ToString(resultadoTotalMallaS);
            }
        }
        //----------------------------------------------------------------------------------------------

        //VALIDACIÓN PARA SOLO NÚMEROS-----------------------------------------------------------------------------------------
        private void txtPesoAcero_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtAncho_KeyPress(object sender, KeyPressEventArgs e)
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

            if ((int)e.KeyChar == (int)Keys.Enter)
            {
                Calcular1_PesoAcero();
                //Calcular2();
            }
        }

        private void txtCantidad_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar) /*&& (e.KeyChar != '.')*/)
            {
                e.Handled = true;
            }
        }

        private void txtSpa_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtFl_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtAberturaLargo_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtCostoAcero_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtCostoPlatinaChapas_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtCostoHh_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtCostoDisco_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtCostoIndirectoFabrica_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtCostoAdministrativoVenta_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtCostoTotal_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtUnidad_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtPrecioVenta_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtPorentajeAdministrativo_KeyPress(object sender, KeyPressEventArgs e)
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

        private void btnLimpiar_Click(object sender, EventArgs e)
        {
            txtCantidad.Text = "0";
            txtSpa.Text = "0";
            txtFl.Text = "0";
            txtAberturaLargo.Text = "0";
            txtAncho.Text = "0";
            txtPesoAcero.Text = "";
            txtPesoMerma.Text = "";
            txtNDiscos.Text = "";
            lblNumerosLargos.Text = "***";
            lblNumeroTransversales.Text = "***";
            txtCostoAcero.Text = "";
            txtCostoPlatinaChapas.Text = "";
            txtCostoHh.Text = "";
            txtCostoDisco.Text = "";
            txtCostoIndirectoFabrica.Text = "";
            //txtCostoAdministrativoVenta.Text = "";
            txtTotalProduccion.Text = "";
            //txtPorentajeAdministrativo.Text = datalistadoCostoAdministrtivo.SelectedCells[1].Value.ToString();
            //txtCostoTotal.Text = "";
            //txtUnidad.Text = "";
            //txtPrecioVenta.Text = "";
        }
    }
}
