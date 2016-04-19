VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
 Option Explicit


Private mConnect As String

Private Declare Function PutFocus Lib "user32" _
                                  Alias "SetFocus" _
                                  (ByVal hwnd As Long) As Long


Public Property Get Language() As Integer
    Language = iLanguage
End Property

Public Property Let Language(ByVal vNewValue As Integer)
    iLanguage = vNewValue
End Property

Public Property Get Parent() As Object
    Set Parent = oParent
End Property

Public Property Let Parent(ByVal vNewValue As Object)
    Set oParent = vNewValue
End Property

Public Property Let Rutas(ByVal mRutas As Variant)
    vRuta = mRutas
End Property
Public Property Get Rutas()
    Rutas = vRuta
End Property
Public Property Let Cod_Empresa(ByVal mCod_Empresa As String)
    vemp = mCod_Empresa
    bCargaConexion = True
End Property
Public Property Let Cod_Perfil(ByVal mCod_Perfil As String)
    vper = mCod_Perfil
End Property
Public Property Let Cod_Opcion(ByVal mCod_Opcion As String)
'gsCod_Opcion = mCod_Opcion
End Property
Public Property Let Key_Node(ByVal mKey_Node As String)
'gsKey_Node = mKey_Node
End Property
Public Property Let Permisos(ByVal mPermisos As String)
'gsPermisos = mPermisos
End Property
Public Property Let Nom_Empresa(ByVal vNewValue As String)
'gsNomEmpresa = vnewvalue
End Property
Public Property Let Nom_Aplicacion(ByVal vNewValue As String)
'gsNomAplicacion = vnewvalue
End Property
Public Property Let Nom_Opcion(ByVal vNewValue As String)
    vNomFor = vNewValue
End Property
Public Property Let UserName(ByVal vNewValue As String)
    vusu = vNewValue
End Property
Public Property Get UserName() As String
    UserName = vusu
End Property
Public Property Let ConnectEmpresa(ByVal vNewValue As String)
    mConnect = vNewValue
    cCONNECT = mConnect
End Property
Public Property Let ConnectSeguridad(ByVal vNewValue As String)
    cSEGURIDAD = vNewValue
End Property
Public Function GetForm(sFormName) As Object
    sFormName = Trim(UCase(sFormName))
    Select Case sFormName
        Case "FRMREGISTROCOSTOSXAREA"
            Set GetForm = New FrmRegistroCostosxArea
        Case "FRMMANCONCEPTOS"
            Set GetForm = New frmManConceptos
        Case "FRMCALPRODTINTO"
            Set GetForm = New FrmCalProdTinto
        Case "FRMROLLOTIEMPOEXESIVO"
            Set GetForm = New FrmRolloTiempoExesivo
        Case "FRMCIERREMENSUALHILADOTEJEDURIA"
            Set GetForm = New frmCierreMensualHiladoTejeduria
        Case "FRMCALPRODTEJEDURIA"
            Set GetForm = New FrmCalProdTejeduria
        Case "FRMVALORACIONONLINE"
            Set GetForm = New FrmValoracionOnLine
        Case "FRMMUESTRAVALORIZACIONTELACRUDATEJEDURIA"
            Set GetForm = New FrmMuestraValorizacionTelaCrudaTejeduria
        Case "FRMPROCESOSTINTO"
            Set GetForm = New FrmProcesosTinto
        Case "FRM_MERMAS_TEJE"
            Set GetForm = New Frm_Mermas_Teje
        Case "FRM_ROLLOS_PRODUCIDOS"
            Set GetForm = New Frm_Rollos_producidos
        Case "FRMCONSOLIDADOSMENSUALMOV"
            Set GetForm = New FrmConsolidadosMensualMov
        Case "FRMRESUMENVENTASMENSUALES"
            Set GetForm = New FrmResumenVentasMensuales
        Case "FRMCIERREMENSUALALMACENES"
            Set GetForm = New FrmCierreMensualAlmacenes
        Case "FRMCIERREMENSUALALMACENESTEJ"
            Set GetForm = New FrmCierreMensualAlmacenesTej
        Case "FRMHILADOSENPROCESOTEJ"
            Set GetForm = New FrmHiladosenProcesoTej
        Case "FRMVALORIZACIONMATPRIMA"
            Set GetForm = New FrmValorizacionMatPrima
        Case "FRM_CIERRE_MENSUAL_HILANDERIA"
            Set GetForm = New Frm_Cierre_Mensual_Hilanderia
        Case "FRMCONSOLIDADOSMENSUALMOVCONFECCIONES"
            Set GetForm = New FrmConsolidadosMensualMovConfecciones
        Case "FRMMUESTRAVALTELACABCONF"
            Set GetForm = New FrmMuestraValTelAcabConf
        Case "FRM_CONSOLIDADO_HILANDERIA"
            Set GetForm = New Frm_Consolidado_Hilanderia
        Case "FRMINVCONFEC"
            Set GetForm = New frmInvConfec
        Case "FRMCIERRECOSTCONFMEN"
            Set GetForm = New frmCierreCostConfMen
        Case "FRMCOSGERENCIA"
            Set GetForm = New frmCosGerencia
        Case "FRMTELASOPVAL"
            Set GetForm = New frmTelasOpVal
        Case "FRMCOSTOOPDSP"
            Set GetForm = New frmCostoOpDsp
        Case "FRMERRORESCONSTELACBCONF"
            Set GetForm = New FrmErroresConsTelAcbConf
        Case "FRMPRECIOSHILOSFECHAS"
            Set GetForm = New frmPreciosHilosFechas
        Case "FRMOCURRENCIASTEXTILESXTELA"
            Set GetForm = New FrmOcurrenciasTextilesxtela
        Case "FRMCLASIFICACIONSEGUNDAS"
            Set GetForm = New FrmClasificacionSegundas
        Case "FRMMANAÑOSEMANA"
            Set GetForm = New frmManAñoSemana
        Case "FRMMUESTRASALDOSVALQYC_CC"
            Set GetForm = New FrmMuestraSaldosValQyC_CC

        Case "FRMMUESTRASTOCKHILADOS"
            Set GetForm = New FrmMuestraStockHilados

            '==> ECN 03/11/2008 : OBSERVAR AQUI
        Case "FRMMUESTRASTOCKHILADOS_NET"
            Set GetForm = New FrmMuestraStockHilados_NET

        Case "FRMMANTECC_AREA"
            Set GetForm = New FrmManteCC_Area
        Case "FRMMANTECC_MOTIVOS"
            Set GetForm = New FrmManteCC_Motivos
        Case "FRMMUES_KILOSAPROG"
            Set GetForm = New FrmMues_KilosaProg
        Case "FRMMUESPRODPROCESOTINTO"
            Set GetForm = New FrmMuesProdProcesoTinto
        Case "FRM_RESUMEN_TENIDO"
            Set GetForm = New Frm_Resumen_tenido
        Case "FRMMUESTRAORDDESHILADOS"
            Set GetForm = New FrmMuestraOrdDesHilados
        Case "FRMDETPOXOP"
            Set GetForm = New frmDetPOxOP
        Case "FRMCOSTOSRESUMENMENSUALAVIOSOP"
            Set GetForm = New FrmCostosResumenMensualAviosOP
        Case "FRMMUESTRACOSTOSINDIRECTOS"
            Set GetForm = New FrmMuestraCostosIndirectos
        Case "FRMRPT_QYC_CLASIFICACIONABC"
            Set GetForm = New FrmRpt_QyC_ClasificacionABC
        Case "FRM_MOVGUIA"
            Set GetForm = New Frm_movguia
        Case "FRMMUESTRAGUISXFACTURAR"
            Set GetForm = New FrmMuestraGuisxFacturar
        Case "FRM_PLANILLA_COSTOS"
            Set GetForm = New Frm_Planilla_Costos
        Case "FRM_KARDEX_LOTES"
            Set GetForm = New Frm_Kardex_Lotes
        Case "FRMCONSOLIDADOMENSUALMOVAPT"
            Set GetForm = New FrmConsolidadoMensualMovAPT
            'Case "FRMSHOWCOSTOSPORESTILO"
            '    Set GetForm = New frmShowCostosporEstilo

        Case "FRMSEGUIMIENTOCOSTEO"
            Set GetForm = New frmSeguimientoCosteo


        Case "FRMSHOWCOSTOSPORESTILO"
            Set GetForm = New frmShowCostosporEstilo
        Case "FRMFACTURA_VS_COSTO"
            Set GetForm = New FrmFactura_vs_Costo
        Case "FRMHILADOSENPROCESOSERVICIO"
            Set GetForm = New FrmHiladosenProcesoServicio
        Case "FRMCONSISTENCIAS_MO_SERVICIOS"
            Set GetForm = New FrmConsistencias_MO_Servicios
        Case "FRMFACTURASAVIOSITEMSASIGNADAS"
            Set GetForm = New FrmFacturasAviosItemsAsignadas
        Case "FRM_CUADRE_ALMACENES"
            Set GetForm = New Frm_Cuadre_Almacenes
        Case "FRM_CUADRE_ALMACENES5025"
            Set GetForm = New Frm_Cuadre_Almacenes5025
        Case "FRMVALORIZACIONHILOCRUDOTINTOHILOS"
            Set GetForm = New FrmValorizacionHiloCrudoTintoHilos
        Case "FRMCALPRODHILTINTO"
            Set GetForm = New FrmCalProdHilTinto
        Case "FRMMUESTRASERTERHIL"
            Set GetForm = New FrmMuestraSerTerHil
        Case "FRMAPERTURASEMANAS"
            Set GetForm = New frmAperturaSemanas
        Case "FRMREPSALVALHITEN"
            Set GetForm = New FrmRepSalValHiTen
        Case "FRMKARDEXANALITICOTEJEDURIA"
            Set GetForm = New FrmKardexAnaliticoTejeduria
        Case "FRMSALIDASTELAPRODUCCIONSINVALOR"
            Set GetForm = New frmSalidasTelaProduccionSinValor
        Case "FRMPIOPORANOMESCIERRE"
            Set GetForm = New frmPioPorAnoMesCierre
        Case "FRMCOSTOSERVICIOPOSTTEJIDOANOMES"
            Set GetForm = New frmCostoServicioPostTejidoAnoMes
        Case "FRMINGRESOSVALALMAC"
            Set GetForm = New frmIngresosValAlmac
        Case "FRMCOSTOSERVICIOPOSTTENIDOANOMES"
            Set GetForm = New frmCostoServicioPostTenidoAnoMes
        Case "FRMCOSTOSERVICIOPOSTTINTOANOMES"
            Set GetForm = New frmCostoServicioPostTintoAnoMes
        Case "FRMRPTCIERREBORDADOSESTAMPADOS"
            Set GetForm = New frmRptCierreBordadosEstampados
        Case "FRMCIERREBORDADOSESTAMPADOS"
            Set GetForm = New frmCierreBordadosEstampados
        Case "FRMANALITICOMANOOBRACONFECCIONES_CORTE"
            Set GetForm = New frmAnaliticoManoObraConfecciones_Corte

        Case "FRMANALITICOMANOOBRACONFECCIONES_COSTURA"
            Set GetForm = New frmAnaliticoManoObraConfecciones_Costura

        Case "FRMANALITICOMANOOBRACONFECCIONES_ACABADOS"
            Set GetForm = New frmAnaliticoManoObraConfecciones_Acabados

        Case "FRMANALITICOMANOOBRACONFECCIONES_ASEGURAMIENTO"
            Set GetForm = New frmAnaliticoManoObraConfecciones_Aseguramiento

        Case "FRMRESHILTELSERV"
            Set GetForm = New frmResHilTelServ

        Case "FRMSERVICIOPOSTTENIDOVALORIZADO"
            Set GetForm = New frmServicioPostTenidoValorizado

        Case "FRMAPERTURACIERRECONTABLES"
            Set GetForm = New frmAperturaCierreContables
        Case "FRM_PRODUCCIONSINMINUTOSPROGRAMADOS"
            Set GetForm = New frm_ProduccionSinMinutosProgramados
        Case "FRMRESUMENMENPLANILLAHILCC"
            Set GetForm = New frmResumenMenPlanillaHilCC
        Case "FRMCOMPARACIONMENSUALPRECIOVTAVSCT"
            Set GetForm = New frmComparacionMensualPrecioVTAvsCT
        Case "FRMCOMPARACTMVSPC"
            Set GetForm = New frmComparaCTMvsPC
        Case "FRMCOSTOSERVICIOTINTORERIATELASANOMES"
            Set GetForm = New frmCostoServicioTintoreriaTelasAnoMes
        Case "FRM_MANCOSMINCONF"
            Set GetForm = New Frm_ManCosMinConf
        Case "FRMCONSOLIDADOMENSUAL_HILADOPT"
            Set GetForm = New frmConsolidadoMensual_HiladoPT
        Case "FRMMARGENDEUTILIDADPORCLIENTEANUAL"
            Set GetForm = New frmMargenDeUtilidadPorClienteAnual
        Case "FRMHILADOSPRODUCIDOSVSMATERIAPRIMA"
            Set GetForm = New frmHiladosProducidosVSmateriaprima
        Case "FRMFLUJODECAJAEGRESOS"
            Set GetForm = New frmFlujoDeCajaEgresos
        Case "FRMCIERREMENSUALHILADOAPT"
            Set GetForm = New frmCierreMensualHiladoAPT
        Case "FRMMANTSALDOSINIFINCOSTOSGASTOS"
            Set GetForm = New frmMantSaldosIniFinCostosGastos
        Case "FRMMANTREPXCC"
            Set GetForm = New frmMantRepXCC
        Case "FRMMANTSALDOSINIFINCOSTOSGASTOS"
            Set GetForm = New frmMantSaldosIniFinCostosGastos
        Case "FRMCOSTOSMUESTRADESARROLLOTELASANUAL"
            Set GetForm = New frmCostosMuestraDesarrolloTelasAnual
        Case "FRMMANANOMESPROCESOHILADO"
            Set GetForm = New frmManAnoMesProcesoHilado
        Case "FRMVTAHILANDERIAANOMES"
            Set GetForm = New frmVtaHilanderiaAnoMes
        Case "FRMCOSTOMENSUALTELAEXPOR"
            Set GetForm = New frmCostoMensualTelaExpor
        Case "FRMVENTASDESPACHOSTEJEDURIAANOMES"
            Set GetForm = New frmVentasDespachosTejeduriaAnoMes
        Case "FRMVENTASDESPACHOSTEJEDURIAEXPORTACIONANOMES"
            Set GetForm = New frmVentasDespachosTejeduriaExportacionAnoMes
        Case "FRMPRENDASTERMINADAS"
            Set GetForm = New FrmPrendasTerminadas
        Case "FRMTRANFASIENTOSCOSTOS"
            Set GetForm = New frmTranfAsientosCostos
        Case "FRMCOSTOPRODUCCION"
            Set GetForm = New FrmCostoProduccion
        Case "FRMCOSTOSMUESTRALAVANDERIAPRODUCCIONANOMES"
            Set GetForm = New frmCostosMuestraLavanderiaProduccionAnoMes
        Case ""
            Set GetForm = New frmCostosMuestraLavanderiaProduccionAnoMes
        Case "FRMMOVTEXTPORASIGFACTPROV"
            Set GetForm = New frmMovTextPorAsigFactProv
        Case "FRMFACTURASSINGUIAS"
            Set GetForm = New frmFacturasSinGuias
        Case "FRMINGRESOSVALALM"
            Set GetForm = New frmIngresosValAlm
        Case "FRMSTOCKCONFECCIONES"
            Set GetForm = New FrmStockConfecciones
        Case "FRMACTUALIZAVERSIONCOSTO"
            Set GetForm = New FrmActualizaVersionCosto
        Case "FRM_TEJING_VALOHILA"
            Set GetForm = New Frm_TejIng_ValoHila
        Case "FRM_COSTOTELAS"
            Set GetForm = New Frm_CostoTelas
        Case "FRM_COSTOHILADO"
            Set GetForm = New Frm_CostoHilado
        Case "FRMDIFERENCIASSTOCKSCERRADOSCONTRAMOVIMIENTOS"
            Set GetForm = New frmDiferenciasStocksCerradosContraMovimientos
        Case "FRM_SITPEDCAN"
            Set GetForm = New Frm_SitPedCan
        Case "FRMEXPOANOMESDISTINTODESPACHO"
            Set GetForm = New frmExpoAnoMesDistintoDespacho
        Case "FRM_TELASERVTEJE"
            Set GetForm = New Frm_TelaServTeje
        Case "FRM_COSTOHILADOPROTEN"
            Set GetForm = New Frm_CostoHiladoProTen
        Case "FRM_ASIGVALOR"
            Set GetForm = New Frm_AsigValor
        Case "FRMDISTRIBINDIRECTOSPROCESO"
            Set GetForm = New frmDistribIndirectosProceso
        Case "FRMFACTURASSERVCONFXCLIENTETEMP"
            Set GetForm = New FrmFacturasServConfXClienteTemp
        Case "FRMCTACONTABLESTKVSFACTURA"
            Set GetForm = New frmCtaContableStkvsFactura
        Case "FRMROLLOSTEJGASTOSMATPRIMA"
            Set GetForm = New frmRollosTejGastosMatPrima
        Case "FRMDESAROLLOMUESTRAS"
            Set GetForm = New frmDesarolloMuestras
        Case "FRMCOSINDOTROSMANUF"
            Set GetForm = New frmCosIndOtrosManuf
        Case "FRMCONTROLPRENDASSEGUNDAS"
            Set GetForm = New frmControlPrendasSegundas
        Case "FRMEVOLUCIONCOMPONENTE"
            Set GetForm = New FrmEvolucionComponente
        Case "FRMDESPACHOAVIOSXCC"
            Set GetForm = New frmDespachoAviosXcc
        Case "FRMDETALLEMENSUALTELASXAREA"
            Set GetForm = New FrmDetalleMensualTelasXArea
        Case "FRMDETALLEMENSUALAVIOSXAREA"
            Set GetForm = New FrmDetalleMensualAviosXArea
        Case "FRMPRODMANUFCONTAB"
            Set GetForm = New frmProdManufContab
        Case "FRM_INGALMAVIOSHIL"
            Set GetForm = New Frm_IngAlmAviosHil
        Case "FRMREVISIONANUALCENTROCOSTO"
            Set GetForm = New FrmRevisionAnualCentroCosto
        Case "FRMHILSTKPROMENSUAL"
            Set GetForm = New frmHilStkProMensual
        Case "FRMEVOCOSANUALUDPTEXTIL"
            Set GetForm = New frmEvoCosAnualUDPTextil
        Case "FRMRESUMENDETQUIMICOSCOLORANTES"
            Set GetForm = New frmResumenDetQuimicosColorantes
        Case "FRMTRANSFEROPS"
            Set GetForm = New frmTransferOps
        Case "FRMLLAMTELEFONICA"
            Set GetForm = New frmLlamTelefonica
        Case "FRMOPSINVERSIONCOTIZADA"
            Set GetForm = New frmOPSinVersionCotizada
        Case "FRMFIBRASERVHILATURA"
            Set GetForm = New FrmFibraServHilatura
        Case "FRMFIBRAENV_VS_HILRECSERV"
            Set GetForm = New FrmFibraEnv_vs_HilRecServ
        
        Case "FRMANACOSTOTEJANUAL"
            Set GetForm = New frmAnaCostoTejAnual
            
        Case "FRM_PORCENTAJEMERMAPRODUCCION"
            Set GetForm = New Frm_PorcentajeMermaProduccion
            
                   
        Case "FRMMANTREGCOSTOTEL"
            Set GetForm = New frmMantRegCostoTel
                        
        Case "FRMVALORMENSUALHILASUBPRODUCTOS"
            Set GetForm = New FrmValorMensualHilaSubProductos
        
        Case "FRMCONSOLIDADOMENSUAL"
            Set GetForm = New FrmConsolidadoMensual
            
        Case "FRMRESUMENSERVICIOSVARIOS"
            Set GetForm = New FrmResumenServiciosVarios
            
        Case "FRMANALISIANUALMERMASCORTEHAB"
            Set GetForm = New FrmAnalisiAnualMermasCorteHab
                  
        Case "FRMVENTA_AVIOSMOVFAC"
            Set GetForm = New frmVenta_AviosMovFac
            
            
        Case "FRMVALTINHILOSCOSTO"
            Set GetForm = New frmValTinHilosCosto
        
        Case "FRMROLLOSSINMATERIA"
            Set GetForm = New FrmRollosSinMateria
                
         Case "FRMPRECIOLISTAHILADO"
            Set GetForm = New frmPrecioListaHilado
          
        Case "PRENDASENLINEASERVICIODEOPOBSERVADAS"
            Set GetForm = New PrendasEnLineaServicioDeOpObservadas
         
        Case "FRMSTOCKVALORIZADOSTEXTILMENSUAL"
            Set GetForm = New FrmStockValorizadosTextilMensual
            
           Case "FRMSTOCKPROCESOVALORIZADO"
            Set GetForm = New frmStockProcesoValorizado
        
        Case "FRMMANAJUSTEHILFIBR"
        Set GetForm = New frmManAjusteHilFibr
        
        Case "FRMSHOWTIPOSCAMBIO"
        Set GetForm = New frmShowTiposCambio
            
           Case "FRMMANTCENTROS_COSTOS_PORC"
        Set GetForm = New frmMantCentros_Costos_Porc
        
        Case "FRMCOSTOSALMACENQYC"
        Set GetForm = New FrmCostosAlmacenQyC
        
        Case "FRMCOSTOSEXTEMPORANEOSOPMENS"
        Set GetForm = New FrmCostosExtemporaneosOPMens
        
        Case "FRMCOSTOSHILVENTAS"
        Set GetForm = New FrmCostosHilVentas
        
        Case "FRMKARDEXVALOTHIL"
        Set GetForm = New frmKardexValOtHil
        
        Case "FRMEVOANUALFABANUAL"
        Set GetForm = New frmEvoAnualFabAnual
        
        'FrmCostosExtemporaneosOPMens
        
        Case "FRM_CUADRE_DEV_HIL_TEJ_HIL"
        Set GetForm = New Frm_Cuadre_Dev_Hil_Tej_Hil
        Case "FRMKARDEXDETMENAPTMANU"
        Set GetForm = New frmKardexDetMenAPTManu
        
        Case "FRMSHOWPROVISADICIONES"
        Set GetForm = New frmShowProvisAdiciones
        
        Case "FRMDETMOVDESPTENIDAHILA"
        Set GetForm = New FrmDetMovDespTenidaHila
        
        Case "FRMRESUMENPLACONTAB"
        Set GetForm = New FrmResumenPlaContab
        
        Case "FRMCOSTOHILADOVSFIBRA"
        Set GetForm = New FrmCostoHiladoVsFibra
        
        Case "FRMDETENV_RECSERVHIL"
        Set GetForm = New FrmDetEnv_RecServHil
        
        Case "FRMGUIASNOFACTURABLES"
        Set GetForm = New FrmGuiasNoFacturables
        
        Case "FRMCOMP_TRANSF_ALMAC_26_30"
        Set GetForm = New FrmComp_Transf_Almac_26_30
        
        Case "FRMCOSTOVENTASCONFECCIONES"
        Set GetForm = New frmCostoVentasConfecciones
        
        Case "FRMDISTRIBCOSTOVENTASXCLIENTE"
        Set GetForm = New frmDistribCostoVentasxCliente
        
        Case "FRMREVISION_COSTO_INDIRECTO"
        Set GetForm = New frmRevision_Costo_Indirecto
        
        Case "FRMRESUMENANUAL_CONFECC"
        Set GetForm = New FrmResumenAnual_confecc
        
        
        Case "FRMANALISIS_COSTO_VENTAS"
        Set GetForm = New FrmAnalisis_Costo_Ventas
        
        
        Case "FRMANALISIS_COSTOS_PRODUCCION"
        Set GetForm = New FrmAnalisis_Costos_Produccion
        
        Case "FRMANALISIS_COSTOS_PRODUCCION_ESTRUCTURADO"
        Set GetForm = New FrmAnalisis_Costos_Produccion_Estructurado
        
        Case "FRMMUESTRADETCONSUQYCXOP"
        Set GetForm = New frmMuestraDetConsuQyCxOP
        
        Case "FRMTRANSFERENCIANPS"
        Set GetForm = New frmTransferenciaNPS
        
        Case "FRMCOMPARARSEMANALMANUFACPLANILLAVSCOTIZAC"
        Set GetForm = New frmCompararSemanalManufacPlanillaVsCotizac
        
        Case "FRMSETPARAMDISTRIBCM"
        Set GetForm = New frmSetParamDistribCM
        
        Case "FRMINGRESOVALOROPGRUPO"
        Set GetForm = New frmIngresoValorOPGrupo
        
        Case "FRMFLUJODECAJA"
        Set GetForm = New FrmFlujoDeCaja
        
        Case "FRMPIOPORANOMESCIERRECAUSASDESPACHOTARDIO"
        Set GetForm = New frmPioPorAnoMesCierreCausasDespachoTardio
        
        Case "FRM_COSTO_PROMEDIO_MENSUAL"
        Set GetForm = New Frm_Costo_Promedio_Mensual
        Case "FRM_CIERRE_CONSUMOS_TEJEDURIA"
        Set GetForm = New Frm_Cierre_Consumos_Tejeduria
        
        Case "FRM_CIERRE_CONSUMOS_TINTORERIA"
        Set GetForm = New Frm_Cierre_Consumos_Tintoreria
        
        Case "FRM_CONSUMOSERVICIOPLANTA"
        Set GetForm = New Frm_ConsumoServicioPlanta
        
        Case "FRM_ORDENTRABAJO_TINTORERIA"
        Set GetForm = New Frm_OrdenTrabajo_Tintoreria
        Case "FRMREPORTEDIARIO"
        Set GetForm = New FrmReporteDiario
    End Select
End Function


Public Function OpenForm(ByVal strFormName As String, ByVal lngParentHwnd As Long) As Long

    Dim objForm As Form

    On Error GoTo eH

    'We don't want to allow creating multiple instances of the same form
    'so we return the existing form handle if it is in the Forms collection

    'Set objForm = GetFormVB6(strFormName)
    Set objForm = GetForm(strFormName)

    If objForm Is Nothing Then

        'Creates a new instance of the form
        Set objForm = VB.Forms.Add(strFormName)
        OpenForm = objForm.hwnd

    Else

        'If it is already open then return the handle
        OpenForm = objForm.hwnd

    End If

    Exit Function

eH:

    err.Clear
    OpenForm = 0    'Return Error

End Function

Public Function GetWindowBorderStyle(ByVal lngHandle As Long) As Long

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)

    If objForm Is Nothing Then
        GetWindowBorderStyle = -1
    Else
        GetWindowBorderStyle = objForm.BorderStyle
    End If

End Function

Public Sub SetWindowBorderStyle(ByVal lngHandle As Long, ByVal lngBorderStyle As Long)

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)

    If Not objForm Is Nothing Then
        ChangeFormBorder objForm, lngBorderStyle
    End If

End Sub

Public Function GetWindowTitle(ByVal lngHandle As Long) As String

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)

    If objForm Is Nothing Then
        GetWindowTitle = ""
    Else
        GetWindowTitle = objForm.Caption
    End If

End Function

Public Function GetWindowWidth(ByVal lngHandle As Long) As Long

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)

    If objForm Is Nothing Then
        GetWindowWidth = 0
    Else
        GetWindowWidth = objForm.ScaleX(objForm.ScaleWidth, vbTwips, vbPixels)
    End If

End Function

Public Function GetWindowHeight(ByVal lngHandle As Long) As Long

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)

    If objForm Is Nothing Then
        GetWindowHeight = 0
    Else
        GetWindowHeight = objForm.ScaleX(objForm.ScaleHeight, vbTwips, vbPixels)
    End If

End Function

Public Function GetWindowState(ByVal lngHandle As Long) As Long

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)

    If objForm Is Nothing Then
        GetWindowState = 0
    Else
        GetWindowState = objForm.WindowState
    End If

End Function

Public Function GetStartUpPosition(ByVal lngHandle As Long) As Long

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)

    If objForm Is Nothing Then
        GetStartUpPosition = 0
    Else
        GetStartUpPosition = objForm.StartUpPosition
    End If

End Function

Public Function ResizeForm(ByVal lngHandle As Long, ByVal lngAncho As Long, ByVal lngAlto As Long)

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)

    If objForm Is Nothing Then Exit Function

    On Error Resume Next

    objForm.Move 0, 0, objForm.ScaleX(lngAncho, vbPixels, vbTwips), objForm.ScaleY(lngAlto, vbPixels, vbTwips)

End Function

Public Function IsFormOpen(ByVal lngHandle As Long) As Boolean

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)

    If objForm Is Nothing Then
        IsFormOpen = False
    Else
        IsFormOpen = True
    End If

End Function

Public Function OpenFormCount() As Long

    OpenFormCount = VB.Forms.Count

End Function

Public Sub CloseForm(ByVal lngHandle As Long)
    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)
    
    If objForm Is Nothing Then Exit Sub
    
    Dim oform As Form
    Set oform = GetFormVB6("Frm_Toolbar")
    
    If Not oform Is Nothing Then
        Unload oform
    End If
    
    Unload objForm
    
End Sub

Public Function GetMessage(ByVal lngHandle As Long, ByRef strParameters As String) As String

    strParameters = gstrParameters
    GetMessage = gstrMessage

End Function

Public Sub DeleteMessage()

    gstrMessage = ""
    gstrParameters = ""

End Sub


'------------------------------------------------------------------------------
' Métodos privados
'------------------------------------------------------------------------------

Private Function GetFormVB6(ByVal strFormName As String) As Form

    Dim objForm As Form

    For Each objForm In VB.Forms
        If objForm.Name = strFormName Then
            Set GetFormVB6 = objForm
            Exit Function
        End If
    Next

    Set GetFormVB6 = Nothing

End Function

Private Function GetFormByHandle(ByVal lngHandle As Long) As Form

    Dim objForm As Form

    For Each objForm In VB.Forms
        If objForm.hwnd = lngHandle Then
            Set GetFormByHandle = objForm
            Exit Function
        End If
    Next

    Set GetFormByHandle = Nothing

End Function

'Public Function Showform(ByVal sform As String)
'    Main2 GetForm(sform)
'End Function


Public Sub PrintPreview(ByVal strFormName As String)
    Dim frm As Form
    Dim oGrx As GridEx
    Dim oControl As Control

    Set frm = GetFormVB6(strFormName)

    For Each oControl In frm.Controls
        If TypeOf oControl Is GridEX20.GridEx Then
            With oControl.PrinterProperties
                .RepeatHeaders = True
                .TranslateColors = True
                '.FooterString(jgexHFLeft) = Now
                'Right footer is set in the BeforePrintPage to indicate page number
            End With
            Load frmPreview
            frmPreview.Move frm.Left, frm.Top, frm.Width, frm.Height
            oControl.PrintPreview frmPreview.grPrev, False
            frmPreview.Show 1
            Set frmPreview = Nothing
            Exit For
        End If
    Next

End Sub


Public Sub GetControlFocus(ByVal lngHandle As Long)
    On Error GoTo errx
    Dim Success As Long
    Dim SavedWnd As Long
    Dim moveLines As Long

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)


    'save the window handle of the control that currently has focus
    'If Not objForm.ActiveControl Is Nothing Then
    SavedWnd = objForm.ActiveControl.hwnd
    'End If

    'Restore the focus to the original control
    Call PutFocus(lngHandle)
    'If Not objForm.ActiveControl Is Nothing Then
    Call PutFocus(SavedWnd)
    'End If
errx:
    'err.Raise 12555, "Configuración", "Configurando Ventana"
    MsgBox "Configurando Ventana", vbInformation, "Configuración"
    'MsgBox ""
    'msgbox ""
End Sub


Public Property Get AnoPeriodoContableVigente() As String
    AnoPeriodoContableVigente = sAnoPeriodoContableVigente
End Property

Public Property Let AnoPeriodoContableVigente(ByVal vNewValue As String)
    sAnoPeriodoContableVigente = vNewValue
    sAnoContableVigente = Mid(sAnoPeriodoContableVigente, 1, 4)
    sPeriodoContableVigente = Mid(sAnoPeriodoContableVigente, 5, 2)
End Property


