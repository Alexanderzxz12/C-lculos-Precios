using CalculosPrecios.Conexión;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace CálculosPrecios.Modulos.Procesos
{
    public partial class MallasAutoLimpiantesAreaLibre : Form
    {
        //VARIABLES GENERALES
        double resultadoAreacuerdas = 0;

        //VARIABLES DE H-FLEX
        double resultadoAlturaAlambre_Hflex = 0;
        double resultadoAreaMalla_Hflex = 0;
        double resultadoLongitudAlambre_Hflex = 0;
        double resultadoAreaCiega_Hflex = 0;
        double resultadoPorAreaCiega_Hflex = 0;
        double resultadoPorAreaLibre_Hflex = 0;

        //VARIABLES DE S-FLEX
        double resultadoRadioCirculo_Sflex = 0;
        double resultadoAreaMalla_Sflex = 0;
        double resultadoDiametro_Sflex = 0;
        double resultadoNumeroTriangulos_Sflex = 0;
        double resultadoAlturaTriangulos_Sflex = 0;
        double resultadoCantidadTotalTriangulos_Sflex = 0;
        double resultadoLongitudTriangulos_Sflex = 0;
        double resultadoAreaCiega_Sflex = 0;
        double resultadoPorAreaCiega_Sflex = 0;
        double resultadoPorAreaLibre_Sflex = 0;

        //VARIABLES DE HS-FLEX
        double resultadoRadioCirculo_HSflex = 0;
        double resultadoAreaMalla_HSflex = 0;
        double resultadoDiametro_HSflex = 0;
        double resultadoNumeroTriangulos_HSflex = 0;
        double resultadoAlturaPaso_HSflex = 0;
        double resultadoCantidadTriangulos_HSflex = 0;
        double resultadoCantidadTriangulos2_HSflex = 0;
        double resultadoLongitudTriangulo_HSflex = 0;
        double resultadoAreaCiega_HSflex = 0;
        double resultadoPorAreaCiega_HSflex = 0;
        double resultadoPorAreaLibre_HSflex = 0;

        //VARIABLES DE V-FLEX
        double resultadoRadioCirculo_Vflex = 0;
        double resultadoAreaMalla_Vflex = 0;
        double resultadoDiametro_Vflex = 0;
        double resultadoNumeroTriangulos_Vflex = 0;
        double resultadoAlturaTrianguloRectangulo_Vflex = 0;
        double resultadoNumeroTriangulos_Vflex2 = 0;
        double resultadoCantidadTriangulos_Vflex = 0;
        double resultadoLongitudTriangulos_Vflex = 0;
        double resultadoLongitudRectangulo_Vflex = 0;
        double resultadoLongitudTotal_Vflex = 0;
        double resultadoAreaTotal_Vflex = 0;
        double resultadoPorAreaCiega_Vflex = 0;
        double resultadoPorAreaLibre_Vflex = 0;

        public MallasAutoLimpiantesAreaLibre()
        {
            InitializeComponent();
        }

        private void btnSalir_Click(object sender, EventArgs e)
        {
            this.Close();
        }

        private void MallasAutoLimpiantesAreaLibre_Load(object sender, EventArgs e)
        {
            CargarDiaAlambre();
            CargarListadoValorAreaCuerdas();
        }

        //CARGAR COMBOS - PRINCIPALES-----------------------------------------------------------------------------------
        public void CargarDiaAlambre()
        {
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            SqlCommand comando = new SqlCommand("SELECT IdDiametro, Descripcion FROM MallasAutoLimpiantes_DiametroAlambre WHERE Estado = 1", con);
            SqlDataAdapter data = new SqlDataAdapter(comando);
            DataTable dt = new DataTable();
            data.Fill(dt);
            cboDiaAlambre.DisplayMember = "Descripcion";
            cboDiaAlambre.ValueMember = "IdDiametro";
            cboDiaAlambre.DataSource = dt;
        }

        //-------------------------------------------------------------------------------
        //CAGAR LISTADOS-------------------------------------------------------------------
        public void CargarListadoValorAreaCuerdas()
        {
            DataTable dt = new DataTable();
            SqlDataAdapter da;
            SqlConnection con = new SqlConnection();
            con.ConnectionString = Conexion.conexion;
            con.Open();
            da = new SqlDataAdapter("SELECT IdAreaCuerdasDato, Descripcion FROM MallasAutoLimpiantes_DatoAreaCuerdas WHERE Estado = 1 AND IdAreaCuerdasDato = (SELECT MAX(IdAreaCuerdasDato) FROM MallasAutoLimpiantes_DatoAreaCuerdas)", con);
            da.Fill(dt);
            datalistadoMallasAutoLimpiantesDatoAreaCuerdas.DataSource = dt;
            con.Close();
        }

        //------------------------------------------------------------------------------------

        //VALIDACIONES DE DIFERENTES CAMPOS ----------------------------------------------
        private void btnCalcular_Click(object sender, EventArgs e)
        {
            EjecucionGeneral();
        }

        public void EjecucionGeneral()
        {
            //CALCULOS GENERALES
            Calcular1_AreaCuerdas();

            //CALCULOS H-FLEX
            Calcular1Hflex_AlturaAlambre();
            Calcular2Hflex_AreaMalla();
            Calcular3Hflex_LongitudAlambre();
            Calcular4Hflex_AreaCiega();
            Calcular5Hflex_PorAreaCiega();
            Calcular6Hflex_PorAreaLibre();

            //CALCULOS S-FLEX
            Calcular1Sflex_RadioCirculo();
            Calcular2Sflex_AreaMalla();
            Calcular3Sflex_Diametro();
            Calcular4Sflex_NumeroTriangulos();
            Calcular5Sflex_AlturaTriangulos();
            Calcular6Sflex_CantidadTotalTriangulos();
            Calcular7Sflex_LongitudTriangulo();
            Calcular8Sflex_AreaCiega();
            Calcular9Sflex_PorAreaCiega();
            Calcular10Sflex_PorAreaLibre();

            //CALCULOS HS-FLEX
            Calcular1HSflex_RadioCirculo();
            Calcular2HSflex_AreaMalla();
            Calcular3HSflex_Diametro();
            Calcular4HSflex_NumeroTriangulo();
            Calcular5HSflex_AlturaPaso();
            Calcular6HSflex_CantidadTriangulos();
            Calcular7HSflex_CantidadTriangulos2();
            Calcular8HSflex_LongitudTotal();
            Calcular9HSflex_AreaCiega();
            Calcular10HSflex__PorAreaCiega();
            Calcular11HSflex_PorAreaLibre();

            //CALCULOS V-FLEX
            Calcular1Vflex_RadioCirculo();
            Calcular2Vflex_AreaMalla();
            Calcular3Vflex_Diametro();
            Calcular4Vflex_NumeroTriangulos();
            Calcular5Vflex_AlturaTrianguloRectangulo();
            Calcular6Vflex_NumeroTriangulos2();
            Calcular7Vflex_CantidadTriangulo();
            Calcular8Hflex_LongitudTriangulo();
            Calcular9Vflex_LongitudRectangulo();
            Calcular10Vflex_LongitudTotal();
            Calcular11Vflex_AreaTotal();
            Calcular12Vflex_PorAreaCiega();
            Calcular13Vflex_PorAreaLibre();
            //-----

            txtResultadoAbertura.Text = txtAbertura.Text;
            txtResultadoEspesor.Text = cboDiaAlambre.Text;
            txtResultadoNumeroCuerdas.Text = txtNumeroCuerdas.Text;
        }
        //--------------------------------------------------------------------------------

        //CALCULOS--------------------------------------------------------------------
        public void Calcular1_AreaCuerdas()
        {
            //VALIDO LAS CAJAS DE TEXTO PARA EVITAR ERRORES
            if (txtFl.Text == "" || txtFl == null) { txtFl.Text = "0"; }
            if (txtNumeroCuerdas.Text == "" || txtNumeroCuerdas == null) { txtNumeroCuerdas.Text = "0"; }

            //RECOJO TODOS LOS DATOS NECESARIOS PARA HALLAR MI FORMULA
            double fl = Convert.ToDouble(txtFl.Text);
            double numerocuerdas = Convert.ToDouble(txtNumeroCuerdas.Text);
            double datoAreaCuerdas = Convert.ToDouble(datalistadoMallasAutoLimpiantesDatoAreaCuerdas.SelectedCells[1].Value.ToString());

            //OPERAO CON LA FORMULA DADA, EL valorCantidadXMerma LO HALLO CON EL EVENTO TEXTCHANGED DE CANTIDAD 
            resultadoAreacuerdas = fl * datoAreaCuerdas * numerocuerdas;
            resultadoAreacuerdas = Math.Round(resultadoAreacuerdas, 2);
            //CONVIERTO A CADENA PARA PODER TRABAJAR CON EL
            string resultadoAreacuerdasS = Convert.ToString(resultadoAreacuerdas);

            //VALIDO LA LONJITUD DEL RESULTADO
            if (resultadoAreacuerdasS.Length > 9)
            {
                lblAreaCuerdas.Text = string.Format("{0}", resultadoAreacuerdasS.Substring(0, 9));
            }
            else
            {
                lblAreaCuerdas.Text = Convert.ToString(resultadoAreacuerdasS);
            }
        }

        //----------------------MALLA AUTOLIMPIANTE H-FLEX---------------------------------------
        public void Calcular1Hflex_AlturaAlambre()
        {
            if (txtFl.Text == "" || txtFl == null) { txtFl.Text = "0"; }
            if (txtAbertura.Text == "" || txtAbertura == null) { txtAbertura.Text = "0"; }
            if (cboDiaAlambre.Text == "" || cboDiaAlambre == null) { cboDiaAlambre.Text = "0"; }

            double fl = Convert.ToDouble(txtFl.Text);
            double abertura = Convert.ToDouble(txtAbertura.Text);
            double alambre = Convert.ToDouble(cboDiaAlambre.Text);

            resultadoAlturaAlambre_Hflex = fl / (abertura + alambre);
            resultadoAlturaAlambre_Hflex = Math.Round(resultadoAlturaAlambre_Hflex, 6);

            string resultadoAlturaAlambre_HflexS = Convert.ToString(resultadoAlturaAlambre_Hflex);

            if (resultadoAlturaAlambre_HflexS.Length > 9)
            {
                txtAlturaAlambreHflex.Text = string.Format("{0}", resultadoAlturaAlambre_HflexS.Substring(0, 9));
            }
            else
            {
                txtAlturaAlambreHflex.Text = Convert.ToString(resultadoAlturaAlambre_HflexS);
            }
        }

        public void Calcular2Hflex_AreaMalla()
        {
            if (txtFl.Text == "" || txtFl == null) { txtFl.Text = "0"; }
            if (txtSpa.Text == "" || txtSpa == null) { txtSpa.Text = "0"; }

            double fl = Convert.ToDouble(txtFl.Text);
            double spa = Convert.ToDouble(txtSpa.Text);

            resultadoAreaMalla_Hflex = fl * spa;
            resultadoAreaMalla_Hflex = Math.Round(resultadoAreaMalla_Hflex, 5);

            string resultadoAreaMalla_HflexS = Convert.ToString(resultadoAreaMalla_Hflex);

            if (resultadoAreaMalla_HflexS.Length > 9)
            {
                txtAreaMallaHflex.Text = string.Format("{0}", resultadoAreaMalla_HflexS.Substring(0, 9));
            }
            else
            {
                txtAreaMallaHflex.Text = Convert.ToString(resultadoAreaMalla_HflexS);
            }
        }

        public void Calcular3Hflex_LongitudAlambre()
        {
            if (txtAlturaAlambreHflex.Text == "" || txtAlturaAlambreHflex == null) { txtAlturaAlambreHflex.Text = "0"; }
            if (txtSpa.Text == "" || txtSpa == null) { txtSpa.Text = "0"; }

            double alturaalambre = Convert.ToDouble(txtAlturaAlambreHflex.Text);
            double spa = Convert.ToDouble(txtSpa.Text);

            resultadoLongitudAlambre_Hflex = alturaalambre * spa;
            resultadoLongitudAlambre_Hflex = Math.Round(resultadoLongitudAlambre_Hflex, 5);

            string resultadoLongitudAlambre_HflexS = Convert.ToString(resultadoLongitudAlambre_Hflex);

            if (resultadoLongitudAlambre_HflexS.Length > 9)
            {
                txtLongitudAlambreHflex.Text = string.Format("{0}", resultadoLongitudAlambre_HflexS.Substring(0, 9));
            }
            else
            {
                txtLongitudAlambreHflex.Text = Convert.ToString(resultadoLongitudAlambre_HflexS);
            }
        }

        public void Calcular4Hflex_AreaCiega()
        {
            if (txtLongitudAlambreHflex.Text == "" || txtLongitudAlambreHflex == null) { txtLongitudAlambreHflex.Text = "0"; }
            if (cboDiaAlambre.Text == "" || cboDiaAlambre == null) { cboDiaAlambre.Text = "0"; }
            if (lblAreaCuerdas.Text == "***" || lblAreaCuerdas == null) { lblAreaCuerdas.Text = "0"; }

            double longitudalambre = Convert.ToDouble(txtLongitudAlambreHflex.Text);
            double alambre = Convert.ToDouble(cboDiaAlambre.Text);
            double areacuerdas = Convert.ToDouble(lblAreaCuerdas.Text);

            resultadoAreaCiega_Hflex = longitudalambre * alambre + areacuerdas;
            resultadoAreaCiega_Hflex = Math.Round(resultadoAreaCiega_Hflex, 5);

            string resultadoAreaCiega_HflexS = Convert.ToString(resultadoAreaCiega_Hflex);

            if (resultadoAreaCiega_HflexS.Length > 9)
            {
                txtAreaCiegaHflex.Text = string.Format("{0}", resultadoAreaCiega_HflexS.Substring(0, 9));
            }
            else
            {
                txtAreaCiegaHflex.Text = Convert.ToString(resultadoAreaCiega_HflexS);
            }
        }

        public void Calcular5Hflex_PorAreaCiega()
        {
            if (txtAreaCiegaHflex.Text == "" || txtAreaCiegaHflex == null) { txtAreaCiegaHflex.Text = "0"; }
            if (txtAreaMallaHflex.Text == "" || txtAreaMallaHflex == null) { txtAreaMallaHflex.Text = "0"; }

            double areaciega = Convert.ToDouble(txtAreaCiegaHflex.Text);
            double areamalla = Convert.ToDouble(txtAreaMallaHflex.Text);

            resultadoPorAreaCiega_Hflex = areaciega * 100 / areamalla;
            resultadoPorAreaCiega_Hflex = Math.Round(resultadoPorAreaCiega_Hflex, 2);

            string resultadoPorAreaCiega_HflexS = Convert.ToString(resultadoPorAreaCiega_Hflex);

            if (resultadoPorAreaCiega_HflexS.Length > 9)
            {
                txtPorAreaCiegaHflex.Text = string.Format("{0}", resultadoPorAreaCiega_HflexS.Substring(0, 9));
            }
            else
            {
                txtPorAreaCiegaHflex.Text = Convert.ToString(resultadoPorAreaCiega_HflexS);
            }
        }

        public void Calcular6Hflex_PorAreaLibre()
        {
            if (txtPorAreaCiegaHflex.Text == "" || txtPorAreaCiegaHflex == null) { txtPorAreaCiegaHflex.Text = "0"; }

            double arealibre = Convert.ToDouble(txtPorAreaCiegaHflex.Text);

            resultadoPorAreaLibre_Hflex = 100 - arealibre;
            resultadoPorAreaLibre_Hflex = Math.Round(resultadoPorAreaLibre_Hflex, 2);

            string resultadoPorAreaLibre_HflexS = Convert.ToString(resultadoPorAreaLibre_Hflex);

            if (resultadoPorAreaLibre_HflexS.Length > 9)
            {
                txtPorAreaLibreHflex.Text = string.Format("{0}", resultadoPorAreaLibre_HflexS.Substring(0, 9));
                txtResultadoHflex.Text = string.Format("{0}", resultadoPorAreaLibre_HflexS.Substring(0, 9));
            }
            else
            {
                txtPorAreaLibreHflex.Text = Convert.ToString(resultadoPorAreaLibre_HflexS);
                txtResultadoHflex.Text = Convert.ToString(resultadoPorAreaLibre_HflexS);
            }
        }
        //----------------------MALLA AUTOLIMPIANTE S-FLEX---------------------------------------
        public void Calcular1Sflex_RadioCirculo()
        {
            if (txtAbertura.Text == "" || txtAbertura == null) { txtAbertura.Text = "0"; }

            double abertura = Convert.ToDouble(txtAbertura.Text);
            double raizCuadrada = Math.Sqrt(2);

            resultadoRadioCirculo_Sflex = abertura / raizCuadrada;
            resultadoRadioCirculo_Sflex = Math.Round(resultadoRadioCirculo_Sflex, 7);

            string resultadoRadioCirculo_SflexS = Convert.ToString(resultadoRadioCirculo_Sflex);

            if (resultadoRadioCirculo_SflexS.Length > 9)
            {
                txtRadioCirculoSflex.Text = string.Format("{0}", resultadoRadioCirculo_SflexS.Substring(0, 9));
            }
            else
            {
                txtRadioCirculoSflex.Text = Convert.ToString(resultadoRadioCirculo_SflexS);
            }
        }

        public void Calcular2Sflex_AreaMalla()
        {
            if (txtFl.Text == "" || txtFl == null) { txtFl.Text = "0"; }
            if (txtSpa.Text == "" || txtSpa == null) { txtSpa.Text = "0"; }

            double fl = Convert.ToDouble(txtFl.Text);
            double spa = Convert.ToDouble(txtSpa.Text);

            resultadoAreaMalla_Sflex = fl * spa;
            resultadoAreaMalla_Sflex = Math.Round(resultadoAreaMalla_Sflex, 5);

            string resultadoAreaMalla_SflexS = Convert.ToString(resultadoAreaMalla_Sflex);

            if (resultadoAreaMalla_SflexS.Length > 9)
            {
                txtAreaMallaSflex.Text = string.Format("{0}", resultadoAreaMalla_SflexS.Substring(0, 9));
            }
            else
            {
                txtAreaMallaSflex.Text = Convert.ToString(resultadoAreaMalla_SflexS);
            }
        }

        public void Calcular3Sflex_Diametro()
        {
            if (txtRadioCirculoSflex.Text == "" || txtRadioCirculoSflex == null) { txtRadioCirculoSflex.Text = "0"; }
            if (cboDiaAlambre.Text == "" || cboDiaAlambre == null) { cboDiaAlambre.Text = "0"; }

            double radiocirculo = Convert.ToDouble(txtRadioCirculoSflex.Text);
            double diametroalambre = Convert.ToDouble(cboDiaAlambre.Text);

            resultadoDiametro_Sflex = radiocirculo * 2 + diametroalambre;
            resultadoDiametro_Sflex = Math.Round(resultadoDiametro_Sflex, 5);

            string resultadoDiametro_SflexS = Convert.ToString(resultadoDiametro_Sflex);

            if (resultadoDiametro_SflexS.Length > 9)
            {
                txtDiametroSflex.Text = string.Format("{0}", resultadoDiametro_SflexS.Substring(0, 9));
            }
            else
            {
                txtDiametroSflex.Text = Convert.ToString(resultadoDiametro_SflexS);
            }
        }

        public void Calcular4Sflex_NumeroTriangulos()
        {
            if (txtSpa.Text == "" || txtSpa == null) { txtSpa.Text = "0"; }
            if (txtDiametroSflex.Text == "" || txtDiametroSflex == null) { txtDiametroSflex.Text = "0"; }

            double spa = Convert.ToDouble(txtSpa.Text);
            double diametro = Convert.ToDouble(txtDiametroSflex.Text);

            resultadoNumeroTriangulos_Sflex = spa / diametro;
            resultadoNumeroTriangulos_Sflex = Math.Round(resultadoNumeroTriangulos_Sflex, 5);

            string resultadoNumeroTriangulos_SflexS = Convert.ToString(resultadoNumeroTriangulos_Sflex);

            if (resultadoNumeroTriangulos_SflexS.Length > 9)
            {
                txtNTriangulosSflex.Text = string.Format("{0}", resultadoNumeroTriangulos_SflexS.Substring(0, 9));
            }
            else
            {
                txtNTriangulosSflex.Text = Convert.ToString(resultadoNumeroTriangulos_SflexS);
            }
        }

        public void Calcular5Sflex_AlturaTriangulos()
        {
            if (txtFl.Text == "" || txtFl == null) { txtFl.Text = "0"; }
            if (txtRadioCirculoSflex.Text == "" || txtRadioCirculoSflex == null) { txtRadioCirculoSflex.Text = "0"; }
            if (cboDiaAlambre.Text == "" || cboDiaAlambre == null) { cboDiaAlambre.Text = "0"; }

            double fl = Convert.ToDouble(txtFl.Text);
            double radiocirculo = Convert.ToDouble(txtRadioCirculoSflex.Text);
            double diametroalambre = Convert.ToDouble(cboDiaAlambre.Text);

            resultadoAlturaTriangulos_Sflex = fl / (radiocirculo + diametroalambre);
            resultadoAlturaTriangulos_Sflex = Math.Round(resultadoAlturaTriangulos_Sflex, 5);

            string resultadoAlturaTriangulos_SflexS = Convert.ToString(resultadoAlturaTriangulos_Sflex);

            if (resultadoAlturaTriangulos_SflexS.Length > 9)
            {
                txtAlturaTriangulosSflex.Text = string.Format("{0}", resultadoAlturaTriangulos_SflexS.Substring(0, 9));
            }
            else
            {
                txtAlturaTriangulosSflex.Text = Convert.ToString(resultadoAlturaTriangulos_SflexS);
            }
        }

        public void Calcular6Sflex_CantidadTotalTriangulos()
        {
            if (txtNTriangulosSflex.Text == "" || txtNTriangulosSflex == null) { txtNTriangulosSflex.Text = "0"; }
            if (txtAlturaTriangulosSflex.Text == "" || txtAlturaTriangulosSflex == null) { txtAlturaTriangulosSflex.Text = "0"; }

            double numerotriangulos = Convert.ToDouble(txtNTriangulosSflex.Text);
            double alturatriangulos = Convert.ToDouble(txtAlturaTriangulosSflex.Text);

            resultadoCantidadTotalTriangulos_Sflex = numerotriangulos * alturatriangulos;
            resultadoCantidadTotalTriangulos_Sflex = Math.Round(resultadoCantidadTotalTriangulos_Sflex, 5);

            string resultadoCantidadTotalTriangulos_SflexS = Convert.ToString(resultadoCantidadTotalTriangulos_Sflex);

            if (resultadoCantidadTotalTriangulos_SflexS.Length > 9)
            {
                txtCantidadTotalTrianguloSflex.Text = string.Format("{0}", resultadoCantidadTotalTriangulos_SflexS.Substring(0, 9));
            }
            else
            {
                txtCantidadTotalTrianguloSflex.Text = Convert.ToString(resultadoCantidadTotalTriangulos_SflexS);
            }
        }

        public void Calcular7Sflex_LongitudTriangulo()
        {
            if (txtCantidadTotalTrianguloSflex.Text == "" || txtCantidadTotalTrianguloSflex == null) { txtCantidadTotalTrianguloSflex.Text = "0"; }
            if (txtAbertura.Text == "" || txtAbertura == null) { txtAbertura.Text = "0"; }

            double cantidadtotalTriangulos = Convert.ToDouble(txtCantidadTotalTrianguloSflex.Text);
            double abertura = Convert.ToDouble(txtAbertura.Text);

            resultadoLongitudTriangulos_Sflex = cantidadtotalTriangulos * abertura * 2;
            resultadoLongitudTriangulos_Sflex = Math.Round(resultadoLongitudTriangulos_Sflex, 5);

            string resultadoLongitudTriangulos_SflexS = Convert.ToString(resultadoLongitudTriangulos_Sflex);

            if (resultadoLongitudTriangulos_SflexS.Length > 9)
            {
                txtLongitudTriangulosSflex.Text = string.Format("{0}", resultadoLongitudTriangulos_SflexS.Substring(0, 9));
            }
            else
            {
                txtLongitudTriangulosSflex.Text = Convert.ToString(resultadoLongitudTriangulos_SflexS);
            }
        }

        public void Calcular8Sflex_AreaCiega()
        {
            if (txtLongitudTriangulosSflex.Text == "" || txtLongitudTriangulosSflex == null) { txtLongitudTriangulosSflex.Text = "0"; }
            if (cboDiaAlambre.Text == "" || cboDiaAlambre == null) { cboDiaAlambre.Text = "0"; }
            if (lblAreaCuerdas.Text == "***" || lblAreaCuerdas == null) { lblAreaCuerdas.Text = "0"; }

            double longitudTriangulos = Convert.ToDouble(txtLongitudTriangulosSflex.Text);
            double diametroalambre = Convert.ToDouble(cboDiaAlambre.Text);
            double areacuerdas = Convert.ToDouble(lblAreaCuerdas.Text);

            resultadoAreaCiega_Sflex = longitudTriangulos * diametroalambre + areacuerdas;
            resultadoAreaCiega_Sflex = Math.Round(resultadoAreaCiega_Sflex, 5);

            string resultadoAreaCiega_SflexS = Convert.ToString(resultadoAreaCiega_Sflex);

            if (resultadoAreaCiega_SflexS.Length > 9)
            {
                txtAreaCiegaSflex.Text = string.Format("{0}", resultadoAreaCiega_SflexS.Substring(0, 9));
            }
            else
            {
                txtAreaCiegaSflex.Text = Convert.ToString(resultadoAreaCiega_SflexS);
            }
        }

        public void Calcular9Sflex_PorAreaCiega()
        {
            if (txtAreaCiegaSflex.Text == "" || txtAreaCiegaSflex == null) { txtAreaCiegaSflex.Text = "0"; }
            if (txtAreaMallaSflex.Text == "" || txtAreaMallaSflex == null) { txtAreaMallaSflex.Text = "0"; }

            double areaciega = Convert.ToDouble(txtAreaCiegaSflex.Text);
            double areamalla = Convert.ToDouble(txtAreaMallaSflex.Text);

            resultadoPorAreaCiega_Sflex = areaciega * 100 / areamalla;
            resultadoPorAreaCiega_Sflex = Math.Round(resultadoPorAreaCiega_Sflex, 2);

            string resultadoPorAreaCiega_SflexS = Convert.ToString(resultadoPorAreaCiega_Sflex);

            if (resultadoPorAreaCiega_SflexS.Length > 9)
            {
                txtPorAreaCiegaSflex.Text = string.Format("{0}", resultadoPorAreaCiega_SflexS.Substring(0, 9));
            }
            else
            {
                txtPorAreaCiegaSflex.Text = Convert.ToString(resultadoPorAreaCiega_SflexS);
            }
        }

        public void Calcular10Sflex_PorAreaLibre()
        {
            if (txtPorAreaCiegaSflex.Text == "" || txtPorAreaCiegaSflex == null) { txtPorAreaCiegaSflex.Text = "0"; }

            double porareaciega = Convert.ToDouble(txtPorAreaCiegaSflex.Text);

            resultadoPorAreaLibre_Sflex = 100 - porareaciega;
            resultadoPorAreaLibre_Sflex = Math.Round(resultadoPorAreaLibre_Sflex, 2);

            string resultadoPorAreaLibre_SflexS = Convert.ToString(resultadoPorAreaLibre_Sflex);

            if (resultadoPorAreaLibre_SflexS.Length > 9)
            {
                txtPorAreaLibreSflex.Text = string.Format("{0}", resultadoPorAreaLibre_SflexS.Substring(0, 9));
                txtResultadoSflex.Text = string.Format("{0}", resultadoPorAreaLibre_SflexS.Substring(0, 9));
            }
            else
            {
                txtPorAreaLibreSflex.Text = Convert.ToString(resultadoPorAreaLibre_SflexS);
                txtResultadoSflex.Text = Convert.ToString(resultadoPorAreaLibre_SflexS);
            }
        }

        //----------------------MALLA AUTOLIMPIANTE HS-FLEX---------------------------------------
        public void Calcular1HSflex_RadioCirculo()
        {
            if (txtAbertura.Text == "" || txtAbertura == null) { txtAbertura.Text = "0"; }

            double abertura = Convert.ToDouble(txtAbertura.Text);
            double raizCuadrada = Math.Sqrt(2);

            resultadoRadioCirculo_HSflex = abertura / raizCuadrada;
            resultadoRadioCirculo_HSflex = Math.Round(resultadoRadioCirculo_HSflex, 7);

            string resultadoRadioCirculo_HSflexS = Convert.ToString(resultadoRadioCirculo_HSflex);

            if (resultadoRadioCirculo_HSflexS.Length > 9)
            {
                txtRadioCirculoHsflex.Text = string.Format("{0}", resultadoRadioCirculo_HSflexS.Substring(0, 9));
            }
            else
            {
                txtRadioCirculoHsflex.Text = Convert.ToString(resultadoRadioCirculo_HSflexS);
            }
        }

        public void Calcular2HSflex_AreaMalla()
        {
            if (txtFl.Text == "" || txtFl == null) { txtFl.Text = "0"; }
            if (txtSpa.Text == "" || txtSpa == null) { txtSpa.Text = "0"; }

            double fl = Convert.ToDouble(txtFl.Text);
            double spa = Convert.ToDouble(txtSpa.Text);

            resultadoAreaMalla_HSflex = fl * spa;
            resultadoAreaMalla_HSflex = Math.Round(resultadoAreaMalla_HSflex, 5);

            string resultadoAreaMalla_HSflexS = Convert.ToString(resultadoAreaMalla_HSflex);

            if (resultadoAreaMalla_HSflexS.Length > 9)
            {
                txtAreaMallaHsflex.Text = string.Format("{0}", resultadoAreaMalla_HSflexS.Substring(0, 9));
            }
            else
            {
                txtAreaMallaHsflex.Text = Convert.ToString(resultadoAreaMalla_HSflexS);
            }
        }

        public void Calcular3HSflex_Diametro()
        {
            if (txtRadioCirculoHsflex.Text == "" || txtRadioCirculoHsflex == null) { txtRadioCirculoHsflex.Text = "0"; }
            if (cboDiaAlambre.Text == "" || cboDiaAlambre == null) { cboDiaAlambre.Text = "0"; }

            double radiocirculo = Convert.ToDouble(txtRadioCirculoSflex.Text);
            double diametroalambre = Convert.ToDouble(cboDiaAlambre.Text);

            resultadoDiametro_HSflex = radiocirculo * 2 + diametroalambre;
            resultadoDiametro_HSflex = Math.Round(resultadoDiametro_HSflex, 5);

            string resultadoDiametro_HSflexS = Convert.ToString(resultadoDiametro_HSflex);

            if (resultadoDiametro_HSflexS.Length > 9)
            {
                txtDiametroHsflex.Text = string.Format("{0}", resultadoDiametro_HSflexS.Substring(0, 9));
            }
            else
            {
                txtDiametroHsflex.Text = Convert.ToString(resultadoDiametro_HSflexS);
            }
        }

        public void Calcular4HSflex_NumeroTriangulo()
        {
            if (txtSpa.Text == "" || txtSpa == null) { txtSpa.Text = "0"; }
            if (txtDiametroSflex.Text == "" || txtDiametroSflex == null) { txtDiametroSflex.Text = "0"; }

            double spa = Convert.ToDouble(txtSpa.Text);
            double diametro = Convert.ToDouble(txtDiametroSflex.Text);

            resultadoNumeroTriangulos_HSflex = spa / diametro;
            resultadoNumeroTriangulos_HSflex = Math.Round(resultadoNumeroTriangulos_HSflex, 5);

            string resultadoNumeroTriangulos_HSflexS = Convert.ToString(resultadoNumeroTriangulos_HSflex);

            if (resultadoNumeroTriangulos_HSflexS.Length > 9)
            {
                txtNumeroTriangulosHsflex.Text = string.Format("{0}", resultadoNumeroTriangulos_HSflexS.Substring(0, 9));
            }
            else
            {
                txtNumeroTriangulosHsflex.Text = Convert.ToString(resultadoNumeroTriangulos_HSflexS);
            }
        }

        public void Calcular5HSflex_AlturaPaso()
        {
            if (txtAbertura.Text == "" || txtAbertura == null) { txtAbertura.Text = "0"; }
            if (cboDiaAlambre.Text == "" || cboDiaAlambre == null) { cboDiaAlambre.Text = "0"; }

            double abertura = Convert.ToDouble(txtAbertura.Text);
            double diametro = Convert.ToDouble(cboDiaAlambre.Text);

            resultadoAlturaPaso_HSflex = abertura + diametro;
            resultadoAlturaPaso_HSflex = Math.Round(resultadoAlturaPaso_HSflex, 5);

            string resultadoAlturaPaso_HSflexS = Convert.ToString(resultadoAlturaPaso_HSflex);

            if (resultadoAlturaPaso_HSflexS.Length > 9)
            {
                txtAlturaPasoHsflex.Text = string.Format("{0}", resultadoAlturaPaso_HSflexS.Substring(0, 9));
            }
            else
            {
                txtAlturaPasoHsflex.Text = Convert.ToString(resultadoAlturaPaso_HSflexS);
            }
        }

        public void Calcular6HSflex_CantidadTriangulos()
        {
            if (txtFl.Text == "" || txtFl == null) { txtFl.Text = "0"; }
            if (txtAlturaPasoHsflex.Text == "" || txtAlturaPasoHsflex == null) { txtAlturaPasoHsflex.Text = "0"; }

            double fl = Convert.ToDouble(txtFl.Text);
            double alturaPaso = Convert.ToDouble(txtAlturaPasoHsflex.Text);

            resultadoCantidadTriangulos_HSflex = fl / alturaPaso;
            resultadoCantidadTriangulos_HSflex = Math.Round(resultadoCantidadTriangulos_HSflex, 5);

            string resultadoCantidadTriangulos_HSflexS = Convert.ToString(resultadoCantidadTriangulos_HSflex);

            if (resultadoCantidadTriangulos_HSflexS.Length > 9)
            {
                txtCantidadTriangulosHsflex.Text = string.Format("{0}", resultadoCantidadTriangulos_HSflexS.Substring(0, 9));
            }
            else
            {
                txtCantidadTriangulosHsflex.Text = Convert.ToString(resultadoCantidadTriangulos_HSflexS);
            }
        }

        public void Calcular7HSflex_CantidadTriangulos2()
        {
            if (txtCantidadTriangulosHsflex.Text == "" || txtCantidadTriangulosHsflex == null) { txtCantidadTriangulosHsflex.Text = "0"; }
            if (txtNumeroTriangulosHsflex.Text == "" || txtNumeroTriangulosHsflex == null) { txtNumeroTriangulosHsflex.Text = "0"; }

            double cantidadtriangulos = Convert.ToDouble(txtCantidadTriangulosHsflex.Text);
            double numerotriangulos1 = Convert.ToDouble(txtNumeroTriangulosHsflex.Text);

            resultadoCantidadTriangulos2_HSflex = cantidadtriangulos * numerotriangulos1;
            resultadoCantidadTriangulos2_HSflex = Math.Round(resultadoCantidadTriangulos2_HSflex, 5);

            string resultadoCantidadTriangulos2_HSflexS = Convert.ToString(resultadoCantidadTriangulos2_HSflex);

            if (resultadoCantidadTriangulos2_HSflexS.Length > 9)
            {
                txtCantidadTriangulosHsflex2.Text = string.Format("{0}", resultadoCantidadTriangulos2_HSflexS.Substring(0, 9));
            }
            else
            {
                txtCantidadTriangulosHsflex2.Text = Convert.ToString(resultadoCantidadTriangulos2_HSflexS);
            }
        }

        public void Calcular8HSflex_LongitudTotal()
        {
            if (txtCantidadTriangulosHsflex2.Text == "" || txtCantidadTriangulosHsflex2 == null) { txtCantidadTriangulosHsflex2.Text = "0"; }
            if (txtAbertura.Text == "" || txtAbertura == null) { txtAbertura.Text = "0"; }

            double cantidadtriangulos2 = Convert.ToDouble(txtCantidadTriangulosHsflex2.Text);
            double abertura = Convert.ToDouble(txtAbertura.Text);

            resultadoLongitudTriangulo_HSflex = cantidadtriangulos2 * abertura * 2;
            resultadoLongitudTriangulo_HSflex = Math.Round(resultadoLongitudTriangulo_HSflex, 5);

            string resultadoLongitudTriangulo_HSflexS = Convert.ToString(resultadoLongitudTriangulo_HSflex);

            if (resultadoLongitudTriangulo_HSflexS.Length > 9)
            {
                txtLongitudTotalHsflex.Text = string.Format("{0}", resultadoLongitudTriangulo_HSflexS.Substring(0, 9));
            }
            else
            {
                txtLongitudTotalHsflex.Text = Convert.ToString(resultadoLongitudTriangulo_HSflexS);
            }
        }

        public void Calcular9HSflex_AreaCiega()
        {
            if (txtLongitudTotalHsflex.Text == "" || txtLongitudTotalHsflex == null) { txtLongitudTotalHsflex.Text = "0"; }
            if (cboDiaAlambre.Text == "" || cboDiaAlambre == null) { cboDiaAlambre.Text = "0"; }
            if (lblAreaCuerdas.Text == "***" || lblAreaCuerdas == null) { lblAreaCuerdas.Text = "0"; }

            double longitudtotal = Convert.ToDouble(txtLongitudTotalHsflex.Text);
            double alambre = Convert.ToDouble(cboDiaAlambre.Text);
            double areacuerdas = Convert.ToDouble(lblAreaCuerdas.Text);

            resultadoAreaCiega_HSflex = longitudtotal * alambre + areacuerdas;
            resultadoAreaCiega_HSflex = Math.Round(resultadoAreaCiega_HSflex, 5);

            string resultadoAreaCiega_HSflexS = Convert.ToString(resultadoAreaCiega_HSflex);

            if (resultadoAreaCiega_HSflexS.Length > 9)
            {
                txtAreaCiegaHsflex.Text = string.Format("{0}", resultadoAreaCiega_HSflexS.Substring(0, 9));
            }
            else
            {
                txtAreaCiegaHsflex.Text = Convert.ToString(resultadoAreaCiega_HSflexS);
            }
        }

        public void Calcular10HSflex__PorAreaCiega()
        {
            if (txtAreaCiegaHsflex.Text == "" || txtAreaCiegaHsflex == null) { txtAreaCiegaHsflex.Text = "0"; }
            if (txtAreaMallaHsflex.Text == "" || txtAreaMallaHsflex == null) { txtAreaMallaHsflex.Text = "0"; }

            double areaciega = Convert.ToDouble(txtAreaCiegaHsflex.Text);
            double areamalla = Convert.ToDouble(txtAreaMallaHsflex.Text);

            resultadoPorAreaCiega_HSflex = areaciega * 100 / areamalla;
            resultadoPorAreaCiega_HSflex = Math.Round(resultadoPorAreaCiega_HSflex, 2);

            string resultadoPorAreaCiega_HSflexS = Convert.ToString(resultadoPorAreaCiega_HSflex);

            if (resultadoPorAreaCiega_HSflexS.Length > 9)
            {
                txtPorAreaCiegaHsflex.Text = string.Format("{0}", resultadoPorAreaCiega_HSflexS.Substring(0, 9));
            }
            else
            {
                txtPorAreaCiegaHsflex.Text = Convert.ToString(resultadoPorAreaCiega_HSflexS);
            }
        }

        public void Calcular11HSflex_PorAreaLibre()
        {
            if (txtPorAreaCiegaHsflex.Text == "" || txtPorAreaCiegaHsflex == null) { txtPorAreaCiegaHsflex.Text = "0"; }

            double porareaciega = Convert.ToDouble(txtPorAreaCiegaHsflex.Text);

            resultadoPorAreaLibre_HSflex = 100 - porareaciega;
            resultadoPorAreaLibre_HSflex = Math.Round(resultadoPorAreaLibre_HSflex, 2);

            string resultadoPorAreaLibre_HSflexS = Convert.ToString(resultadoPorAreaLibre_HSflex);

            if (resultadoPorAreaLibre_HSflexS.Length > 9)
            {
                txtPorAreaLibreHsflex.Text = string.Format("{0}", resultadoPorAreaLibre_HSflexS.Substring(0, 9));
                txtResultadoHsflex.Text = string.Format("{0}", resultadoPorAreaLibre_HSflexS.Substring(0, 9));
            }
            else
            {
                txtPorAreaLibreHsflex.Text = Convert.ToString(resultadoPorAreaLibre_HSflexS);
                txtResultadoHsflex.Text = Convert.ToString(resultadoPorAreaLibre_HSflexS);
            }
        }

        //----------------------MALLA AUTOLIMPIANTE HS-FLEX---------------------------------------
        public void Calcular1Vflex_RadioCirculo()
        {
            if (txtAbertura.Text == "" || txtAbertura == null) { txtAbertura.Text = "0"; }

            double abertura = Convert.ToDouble(txtAbertura.Text);
            double raizCuadrada = Math.Sqrt(2);

            resultadoRadioCirculo_Vflex = abertura / raizCuadrada;
            resultadoRadioCirculo_Vflex = Math.Round(resultadoRadioCirculo_Vflex, 7);

            string resultadoRadioCirculo_VflexS = Convert.ToString(resultadoRadioCirculo_Vflex);

            if (resultadoRadioCirculo_VflexS.Length > 9)
            {
                txtRadioCirculoVflex.Text = string.Format("{0}", resultadoRadioCirculo_VflexS.Substring(0, 9));
            }
            else
            {
                txtRadioCirculoVflex.Text = Convert.ToString(resultadoRadioCirculo_VflexS);
            }
        }

        public void Calcular2Vflex_AreaMalla()
        {
            if (txtFl.Text == "" || txtFl == null) { txtFl.Text = "0"; }
            if (txtSpa.Text == "" || txtSpa == null) { txtSpa.Text = "0"; }

            double fl = Convert.ToDouble(txtFl.Text);
            double spa = Convert.ToDouble(txtSpa.Text);

            resultadoAreaMalla_Vflex = fl * spa;
            resultadoAreaMalla_Vflex = Math.Round(resultadoAreaMalla_Vflex, 5);

            string resultadoAreaMalla_Vflexs = Convert.ToString(resultadoAreaMalla_Vflex);

            if (resultadoAreaMalla_Vflexs.Length > 9)
            {
                txtAreaMallaVflex.Text = string.Format("{0}", resultadoAreaMalla_Vflexs.Substring(0, 9));
            }
            else
            {
                txtAreaMallaVflex.Text = Convert.ToString(resultadoAreaMalla_Vflexs);
            }
        }

        public void Calcular3Vflex_Diametro()
        {
            if (txtRadioCirculoVflex.Text == "" || txtRadioCirculoVflex == null) { txtRadioCirculoVflex.Text = "0"; }
            if (cboDiaAlambre.Text == "" || cboDiaAlambre == null) { cboDiaAlambre.Text = "0"; }

            double radiocirculo = Convert.ToDouble(txtRadioCirculoVflex.Text);
            double diametroalambre = Convert.ToDouble(cboDiaAlambre.Text);

            resultadoDiametro_Vflex = radiocirculo * 2 + diametroalambre;
            resultadoDiametro_Vflex = Math.Round(resultadoDiametro_Vflex, 5);

            string resultadoDiametro_VflexS = Convert.ToString(resultadoDiametro_Vflex);

            if (resultadoDiametro_VflexS.Length > 9)
            {
                txtDiametroVflex.Text = string.Format("{0}", resultadoDiametro_VflexS.Substring(0, 9));
            }
            else
            {
                txtDiametroVflex.Text = Convert.ToString(resultadoDiametro_VflexS);
            }
        }

        public void Calcular4Vflex_NumeroTriangulos()
        {
            if (txtDiametroVflex.Text == "" || txtDiametroVflex == null) { txtDiametroVflex.Text = "0"; }
            if (txtSpa.Text == "" || txtSpa == null) { txtSpa.Text = "0"; }

            double diametro = Convert.ToDouble(txtDiametroVflex.Text);
            double spa = Convert.ToDouble(txtSpa.Text);

            resultadoNumeroTriangulos_Vflex = spa / diametro;
            resultadoNumeroTriangulos_Vflex = Math.Round(resultadoNumeroTriangulos_Vflex, 5);

            string resultadoNumeroTriangulos_VflexS = Convert.ToString(resultadoNumeroTriangulos_Vflex);

            if (resultadoNumeroTriangulos_VflexS.Length > 9)
            {
                txtNumeroTriangulosVflex.Text = string.Format("{0}", resultadoNumeroTriangulos_VflexS.Substring(0, 9));
            }
            else
            {
                txtNumeroTriangulosVflex.Text = Convert.ToString(resultadoNumeroTriangulos_VflexS);
            }
        }

        public void Calcular5Vflex_AlturaTrianguloRectangulo()
        {
            if (txtRadioCirculoVflex.Text == "" || txtRadioCirculoVflex == null) { txtRadioCirculoVflex.Text = "0"; }
            if (cboDiaAlambre.Text == "" || cboDiaAlambre == null) { cboDiaAlambre.Text = "0"; }

            double radiocirculo = Convert.ToDouble(txtRadioCirculoVflex.Text);
            double diametro = Convert.ToDouble(cboDiaAlambre.Text);

            resultadoAlturaTrianguloRectangulo_Vflex = radiocirculo + diametro + diametro;
            resultadoAlturaTrianguloRectangulo_Vflex = Math.Round(resultadoAlturaTrianguloRectangulo_Vflex, 5);

            string resultadoAlturaTrianguloRectangulo_VflexS = Convert.ToString(resultadoAlturaTrianguloRectangulo_Vflex);

            if (resultadoAlturaTrianguloRectangulo_VflexS.Length > 9)
            {
                txtAlturaTriangulosRectangulosVflex.Text = string.Format("{0}", resultadoAlturaTrianguloRectangulo_VflexS.Substring(0, 9));
            }
            else
            {
                txtAlturaTriangulosRectangulosVflex.Text = Convert.ToString(resultadoAlturaTrianguloRectangulo_VflexS);
            }
        }

        public void Calcular6Vflex_NumeroTriangulos2()
        {
            if (txtFl.Text == "" || txtFl == null) { txtFl.Text = "0"; }
            if (txtAlturaTriangulosRectangulosVflex.Text == "" || txtAlturaTriangulosRectangulosVflex == null) { txtAlturaTriangulosRectangulosVflex.Text = "0"; }

            double fl = Convert.ToDouble(txtFl.Text);
            double alturaTrianguloRectangulo = Convert.ToDouble(txtAlturaTriangulosRectangulosVflex.Text);

            resultadoNumeroTriangulos_Vflex2 = fl / alturaTrianguloRectangulo;
            resultadoNumeroTriangulos_Vflex2 = Math.Round(resultadoNumeroTriangulos_Vflex2, 5);

            string resultadoNumeroTriangulos_Vflex2S = Convert.ToString(resultadoNumeroTriangulos_Vflex2);

            if (resultadoNumeroTriangulos_Vflex2S.Length > 9)
            {
                txtNumetroTriangulosVflex2.Text = string.Format("{0}", resultadoNumeroTriangulos_Vflex2S.Substring(0, 9));
            }
            else
            {
                txtNumetroTriangulosVflex2.Text = Convert.ToString(resultadoNumeroTriangulos_Vflex2S);
            }
        }

        public void Calcular7Vflex_CantidadTriangulo()
        {
            if (txtNumetroTriangulosVflex2.Text == "" || txtNumetroTriangulosVflex2 == null) { txtNumetroTriangulosVflex2.Text = "0"; }
            if (txtNumeroTriangulosVflex.Text == "" || txtNumeroTriangulosVflex == null) { txtNumeroTriangulosVflex.Text = "0"; }

            double numeroTriangulo = Convert.ToDouble(txtNumeroTriangulosVflex.Text);
            double numeroTriangulo2 = Convert.ToDouble(txtNumetroTriangulosVflex2.Text);

            resultadoCantidadTriangulos_Vflex = numeroTriangulo * numeroTriangulo2;
            resultadoCantidadTriangulos_Vflex = Math.Round(resultadoCantidadTriangulos_Vflex, 5);

            string resultadoCantidadTriangulos_VflexS = Convert.ToString(resultadoCantidadTriangulos_Vflex);

            if (resultadoCantidadTriangulos_VflexS.Length > 9)
            {
                txtCantidadTriangulosVflex.Text = string.Format("{0}", resultadoCantidadTriangulos_VflexS.Substring(0, 9));
            }
            else
            {
                txtCantidadTriangulosVflex.Text = Convert.ToString(resultadoCantidadTriangulos_VflexS);
            }
        }

        public void Calcular8Hflex_LongitudTriangulo()
        {
            if (txtCantidadTriangulosVflex.Text == "" || txtCantidadTriangulosVflex == null) { txtCantidadTriangulosVflex.Text = "0"; }
            if (txtAbertura.Text == "" || txtAbertura == null) { txtAbertura.Text = "0"; }

            double cantidadTriangulos = Convert.ToDouble(txtCantidadTriangulosVflex.Text);
            double abertura = Convert.ToDouble(txtAbertura.Text);

            resultadoLongitudTriangulos_Vflex = cantidadTriangulos * abertura * 2;
            resultadoLongitudTriangulos_Vflex = Math.Round(resultadoLongitudTriangulos_Vflex, 5);

            string resultadoLongitudTriangulos_VflexS = Convert.ToString(resultadoLongitudTriangulos_Vflex);

            if (resultadoLongitudTriangulos_VflexS.Length > 9)
            {
                txtLongitudTriangulosVflex.Text = string.Format("{0}", resultadoLongitudTriangulos_VflexS.Substring(0, 9));
            }
            else
            {
                txtLongitudTriangulosVflex.Text = Convert.ToString(resultadoLongitudTriangulos_VflexS);
            }
        }

        public void Calcular9Vflex_LongitudRectangulo()
        {
            if (txtAlturaTriangulosRectangulosVflex.Text == "" || txtAlturaTriangulosRectangulosVflex == null) { txtAlturaTriangulosRectangulosVflex.Text = "0"; }
            if (txtSpa.Text == "" || txtSpa == null) { txtSpa.Text = "0"; }

            double alturaTrianguloRectangulo = Convert.ToDouble(txtAlturaTriangulosRectangulosVflex.Text);
            double spa = Convert.ToDouble(txtSpa.Text);

            resultadoLongitudRectangulo_Vflex = alturaTrianguloRectangulo * spa;
            resultadoLongitudRectangulo_Vflex = Math.Round(resultadoLongitudRectangulo_Vflex, 5);

            string resultadoLongitudRectangulo_VflexS = Convert.ToString(resultadoLongitudRectangulo_Vflex);

            if (resultadoLongitudRectangulo_VflexS.Length > 9)
            {
                txtLongitudRectangulosVflex.Text = string.Format("{0}", resultadoLongitudRectangulo_VflexS.Substring(0, 9));
            }
            else
            {
                txtLongitudRectangulosVflex.Text = Convert.ToString(resultadoLongitudRectangulo_VflexS);
            }
        }

        public void Calcular10Vflex_LongitudTotal()
        {
            if (txtLongitudRectangulosVflex.Text == "" || txtLongitudRectangulosVflex == null) { txtLongitudRectangulosVflex.Text = "0"; }
            if (txtLongitudTriangulosVflex.Text == "" || txtLongitudTriangulosVflex == null) { txtLongitudTriangulosVflex.Text = "0"; }

            double longitudRectabgulo = Convert.ToDouble(txtLongitudRectangulosVflex.Text);
            double longitudTriangulo = Convert.ToDouble(txtLongitudTriangulosVflex.Text);

            resultadoLongitudTotal_Vflex = longitudRectabgulo + longitudTriangulo;
            resultadoLongitudTotal_Vflex = Math.Round(resultadoLongitudTotal_Vflex, 5);

            string resultadoLongitudTotal_VflexS = Convert.ToString(resultadoLongitudTotal_Vflex);

            if (resultadoLongitudTotal_VflexS.Length > 9)
            {
                txtLongitudTotalVflex.Text = string.Format("{0}", resultadoLongitudTotal_VflexS.Substring(0, 9));
            }
            else
            {
                txtLongitudTotalVflex.Text = Convert.ToString(resultadoLongitudTotal_VflexS);
            }
        }

        public void Calcular11Vflex_AreaTotal()
        {
            if (txtLongitudTotalVflex.Text == "" || txtLongitudTotalVflex == null) { txtLongitudTotalVflex.Text = "0"; }
            if (cboDiaAlambre.Text == "" || cboDiaAlambre == null) { cboDiaAlambre.Text = "0"; }
            if (lblAreaCuerdas.Text == "***" || lblAreaCuerdas == null) { lblAreaCuerdas.Text = "0"; }

            double longitudTotal = Convert.ToDouble(txtLongitudTotalVflex.Text);
            double alambre = Convert.ToDouble(cboDiaAlambre.Text);
            double areaCuerdas = Convert.ToDouble(lblAreaCuerdas.Text);

            resultadoAreaTotal_Vflex = longitudTotal * alambre + areaCuerdas;
            resultadoAreaTotal_Vflex = Math.Round(resultadoAreaTotal_Vflex, 5);

            string resultadoAreaTotal_VflexS = Convert.ToString(resultadoAreaTotal_Vflex);

            if (resultadoAreaTotal_VflexS.Length > 9)
            {
                txtAreaTotalVflex.Text = string.Format("{0}", resultadoAreaTotal_VflexS.Substring(0, 9));
            }
            else
            {
                txtAreaTotalVflex.Text = Convert.ToString(resultadoAreaTotal_VflexS);
            }
        }

        public void Calcular12Vflex_PorAreaCiega()
        {
            if (txtAreaTotalVflex.Text == "***" || txtAreaTotalVflex == null) { txtAreaTotalVflex.Text = "0"; }
            if (txtAreaMallaVflex.Text == "***" || txtAreaMallaVflex == null) { txtAreaMallaVflex.Text = "0"; }

            double areaTotal = Convert.ToDouble(txtAreaTotalVflex.Text);
            double areaMalla = Convert.ToDouble(txtAreaMallaVflex.Text);

            resultadoPorAreaCiega_Vflex = 100 * areaTotal / areaMalla;
            resultadoPorAreaCiega_Vflex = Math.Round(resultadoPorAreaCiega_Vflex, 2);

            string resultadoPorAreaCiega_VflexS = Convert.ToString(resultadoPorAreaCiega_Vflex);

            if (resultadoPorAreaCiega_VflexS.Length > 9)
            {
                txtPorAreaCiegaVflex.Text = string.Format("{0}", resultadoPorAreaCiega_VflexS.Substring(0, 9));
            }
            else
            {
                txtPorAreaCiegaVflex.Text = Convert.ToString(resultadoPorAreaCiega_VflexS);
            }
        }

        public void Calcular13Vflex_PorAreaLibre()
        {
            if (txtPorAreaCiegaVflex.Text == "***" || txtPorAreaCiegaVflex == null) { txtPorAreaCiegaVflex.Text = "0"; }

            double porAreaCiega = Convert.ToDouble(txtPorAreaCiegaVflex.Text);

            resultadoPorAreaLibre_Vflex = 100 - porAreaCiega;
            resultadoPorAreaLibre_Vflex = Math.Round(resultadoPorAreaLibre_Vflex, 2);

            string resultadoPorAreaLibre_VflexS = Convert.ToString(resultadoPorAreaLibre_Vflex);

            if (resultadoPorAreaLibre_VflexS.Length > 9)
            {
                txtPorAreaLibreVflex.Text = string.Format("{0}", resultadoPorAreaLibre_VflexS.Substring(0, 9));
                txtResultadoVflex.Text = string.Format("{0}", resultadoPorAreaLibre_VflexS.Substring(0, 9));
            }
            else
            {
                txtPorAreaLibreVflex.Text = Convert.ToString(resultadoPorAreaLibre_VflexS);
                txtResultadoVflex.Text = Convert.ToString(resultadoPorAreaLibre_VflexS);
            }
        }

        //----------------------------------------------------------------------------------------------

        //VALIDACIÓN PARA SOLO NÚMEROS-----------------------------------------------------------------------------------------
        private void txtAbertura_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtNumeroCuerdas_KeyPress(object sender, KeyPressEventArgs e)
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
                EjecucionGeneral();
            }
        }

        private void txtAlturaAlambreHflex_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtAreaMallaHflex_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtLongitudAlambreHflex_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtAreaCiegaHflex_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtPorAreaCiegaHflex_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtPorAreaLibreHflex_KeyPress(object sender, KeyPressEventArgs e)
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
        //----------------------
        private void txtRadioCirculoSflex_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtAreaMallaSflex_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtDiametroSflex_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtNTriangulosSflex_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtAlturaTriangulosSflex_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtCantidadTotalTrianguloSflex_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtLongitudTriangulosSflex_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtAreaCiegaSflex_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtPorAreaCiegaSflex_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtPorAreaLibreSflex_KeyPress(object sender, KeyPressEventArgs e)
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
            txtAbertura.Text = "0";
            txtSpa.Text = "0";
            txtFl.Text = "0";
            txtNumeroCuerdas.Text = "0";
            lblAreaCuerdas.Text = "***";

            txtAlturaAlambreHflex.Text = "0";
            txtAreaMallaHflex.Text = "0";
            txtLongitudAlambreHflex.Text = "0";
            txtAreaCiegaHflex.Text = "0";
            txtPorAreaCiegaHflex.Text = "0";
            txtPorAreaLibreHflex.Text = "0";

            txtRadioCirculoSflex.Text = "0";
            txtAreaMallaSflex.Text = "0";
            txtDiametroSflex.Text = "0";
            txtNTriangulosSflex.Text = "0";
            txtAlturaTriangulosSflex.Text = "0";
            txtCantidadTotalTrianguloSflex.Text = "0";
            txtLongitudTriangulosSflex.Text = "0";
            txtAreaCiegaSflex.Text = "0";
            txtPorAreaCiegaSflex.Text = "0";
            txtPorAreaLibreSflex.Text = "0";

            txtRadioCirculoHsflex.Text = "0";
            txtAreaMallaHsflex.Text = "0";
            txtDiametroHsflex.Text = "0";
            txtNumeroTriangulosHsflex.Text = "0";
            txtAlturaPasoHsflex.Text = "0";
            txtCantidadTriangulosHsflex.Text = "0";
            txtCantidadTriangulosHsflex2.Text = "0";
            txtLongitudTotalHsflex.Text = "0";
            txtAreaCiegaHsflex.Text = "0";
            txtPorAreaCiegaHsflex.Text = "0";
            txtPorAreaLibreHsflex.Text = "0";

            txtRadioCirculoVflex.Text = "0";
            txtAreaMallaVflex.Text = "0";
            txtDiametroVflex.Text = "0";
            txtNumeroTriangulosVflex.Text = "0";
            txtAlturaTriangulosRectangulosVflex.Text = "0";
            txtNumetroTriangulosVflex2.Text = "0";
            txtCantidadTriangulosVflex.Text = "0";
            txtLongitudTriangulosVflex.Text = "0";
            txtLongitudRectangulosVflex.Text = "0";
            txtLongitudTotalVflex.Text = "0";
            txtAreaTotalVflex.Text = "0";
            txtPorAreaCiegaVflex.Text = "0";
            txtPorAreaLibreVflex.Text = "0";
        }
    }
}
