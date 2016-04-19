VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form FrmFlujoDeCaja 
   Caption         =   "Flujo de Caja"
   ClientHeight    =   990
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   3090
   LinkTopic       =   "Form1"
   ScaleHeight     =   990
   ScaleWidth      =   3090
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   300
      TabIndex        =   0
      Top             =   300
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmFlujoDeCaja.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   0
      Top             =   0
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmFlujoDeCaja"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPRIMIR"
            Reporte
        Case "SALIR"
            Unload Me
    End Select
End Sub


Private Sub Reporte()

On Error GoTo fin

Dim oo As Object, vRutaLogo As String
Dim strSql As String
Dim cad As String
Dim Cols_Fijas As Integer

Dim oRs As ADODB.Recordset
Dim oRs2 As ADODB.Recordset
Dim oRs3 As ADODB.Recordset
Dim oRs4 As ADODB.Recordset
Dim oRs5 As ADODB.Recordset
Dim oRs6 As ADODB.Recordset
Dim oRs7 As ADODB.Recordset
Dim oRs8 As ADODB.Recordset
Dim oRs9 As ADODB.Recordset
Dim oRs10 As ADODB.Recordset
Dim oRs11 As ADODB.Recordset
Dim oRs12 As ADODB.Recordset
Dim oRs13 As ADODB.Recordset
Dim oRs14 As ADODB.Recordset
Dim oRs15 As ADODB.Recordset

Dim oRs16 As ADODB.Recordset
Dim oRs17 As ADODB.Recordset
Dim oRs18 As ADODB.Recordset

Dim oRs19 As ADODB.Recordset
Dim oRs20 As ADODB.Recordset

Dim oRs21 As ADODB.Recordset
Dim oRs22 As ADODB.Recordset


Dim oRs23 As ADODB.Recordset
Dim oRs24 As ADODB.Recordset




    
    strSql = "EXEC VENTAS_EXTERIOR_MUESTRA_FLUJO_COBRANZAS_SEMANAL_FLUJO_CAJA"
    Set oRs = GetRecordset(cCONNECT, strSql)
    strSql = "EXEC CN_MUESTRA_EGRESOS_FLUJO_CAJA '1','1'"
    Set oRs2 = GetRecordset(cCONNECT, strSql)
    strSql = "EXEC CN_MUESTRA_EGRESOS_FLUJO_CAJA '2'"
    Set oRs3 = GetRecordset(cCONNECT, strSql)
    strSql = "EXEC TG_MUESTRA_ANOSEM_CABECERA_FLUJO_CAJA"
    Set oRs5 = GetRecordset(cCONNECT, strSql)
    
    
    strSql = "EXEC RH_OBTIENE_IMPORTE_PAGAR_TOTAL_PLANILLA_FLUJO_CAJA2 '001','O','04'"
    Set oRs6 = GetRecordset(cCONNECT, strSql)
    
    strSql = "EXEC RH_OBTIENE_IMPORTE_PAGAR_TOTAL_PLANILLA_FLUJO_CAJA3 '002','O','" & Year(Date) & "'"
    Set oRs7 = GetRecordset(cCONNECT, strSql)
    
    strSql = "EXEC RH_OBTIENE_IMPORTE_PAGAR_TOTAL_PLANILLA_FLUJO_CAJA3 '002','E','" & Year(Date) & "'"
    Set oRs8 = GetRecordset(cCONNECT, strSql)
    
    strSql = "EXEC GERENCIA_MUESTRA_SITUACION_FINANCIAMIENTO_FLUJO_CAJA '','" & Year(Date) & "','" & Format(Month(Date), "00") & "',''"
    Set oRs9 = GetRecordset(cCONNECT, strSql)
    
    strSql = "EXEC cn_encuentra_doc_pend_cobro_por_fecha_FLUJO_CAJA '1','N'"
    Set oRs10 = GetRecordset(cCONNECT, strSql)
    
    strSql = "EXEC cn_encuentra_doc_pend_cobro_por_fecha_FLUJO_CAJA '2'"
    Set oRs11 = GetRecordset(cCONNECT, strSql)
    
    strSql = "EXEC Cn_Ventas_Muestra_Letras_x_Estatus_FLUJO_CAJA 'P'"
    Set oRs12 = GetRecordset(cCONNECT, strSql)
    
    strSql = "EXEC Cn_Ventas_Muestra_Letras_x_Estatus_FLUJO_CAJA 'O'"
    Set oRs13 = GetRecordset(cCONNECT, strSql)
    
    
    strSql = "EXEC TG_Muestra_POS_Por_Financiar_FLUJO_CAJA"
    Set oRs14 = GetRecordset(cCONNECT, strSql)
    
    strSql = "EXEC FI_Muestra_Saldos_Contables_a_Fecha_Especifica_FLUJO_CAJA"
    Set oRs15 = GetRecordset(cCONNECT, strSql)
    
    strSql = "EXEC CN_VENTAS_SM_FACTURAS_ASOCIADAS_DRAWBACK_FLUJO_CAJA"
    Set oRs16 = GetRecordset(cCONNECT, strSql)
    
    strSql = "EXEC CN_MUESTRA_LINEAS_DE_MOVIMIENTOS_FLUJO_CAJA"
    Set oRs17 = GetRecordset(cCONNECT, strSql)
    
    strSql = "EXEC CN_IMPUESTO_POR_PAGAR_FLUJO_CAJA"
    Set oRs18 = GetRecordset(cCONNECT, strSql)
    
    ''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
    strSql = "EXEC CN_MUESTRA_EGRESOS_FLUJO_CAJA '1','2'"
    Set oRs19 = GetRecordset(cCONNECT, strSql)
    
    strSql = "EXEC CN_MUESTRA_EGRESOS_FLUJO_CAJA '1','3'"
    Set oRs20 = GetRecordset(cCONNECT, strSql)
    
    strSql = "EXEC cn_encuentra_doc_pend_cobro_por_fecha_FLUJO_CAJA '1','S'"
    Set oRs21 = GetRecordset(cCONNECT, strSql)
    
    
    
    strSql = "EXEC TG_MUESTRA_ANOSEM_CABECERA_FLUJO_CAJA"
    Set oRs22 = GetDataSet(cCONNECT, strSql)
    
    
    strSql = "EXEC CN_BENEFICIOS_SOCIALES_FLUJO_CAJA"
    Set oRs23 = GetDataSet(cCONNECT, strSql)
    
    
    strSql = "EXEC CN_BENEFICIOS_SOCIALES_FLUJO_CAJA 'N' "
    Set oRs24 = GetDataSet(cCONNECT, strSql)
    
    
    
    
    
    
    
    
    ''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
    '''--> JVS --> 07/10/2014
''''''''''''    Set oRs4 = New ADODB.Recordset
''''''''''''    oRs4.Fields.Append "Recordset", adChar, 5, adFldIsNullable
''''''''''''    oRs4.Fields.Append "Cols_Dinamico", adInteger
''''''''''''    oRs4.Fields.Append "Cols_Fijas", adInteger
''''''''''''    oRs4.Open
''''''''''''
''''''''''''    Cols_Fijas = 4
''''''''''''    oRs4.AddNew
''''''''''''    oRs4.Fields("Recordset") = "oRs"
''''''''''''    oRs4.Fields("Cols_Dinamico") = (oRs.Fields.Count - 1) - Cols_Fijas
''''''''''''    oRs4.Fields("Cols_Fijas") = Cols_Fijas
''''''''''''    oRs4.Update
''''''''''''
''''''''''''    Cols_Fijas = 1
''''''''''''    oRs4.AddNew
''''''''''''    oRs4.Fields("Recordset") = "oRs2"
''''''''''''    oRs4.Fields("Cols_Dinamico") = (oRs2.Fields.Count - 1) - Cols_Fijas
''''''''''''    oRs4.Fields("Cols_Fijas") = Cols_Fijas
''''''''''''    oRs4.Update
''''''''''''
''''''''''''    Cols_Fijas = 1
''''''''''''    oRs4.AddNew
''''''''''''    oRs4.Fields("Recordset") = "oRs3"
''''''''''''    oRs4.Fields("Cols_Dinamico") = (oRs3.Fields.Count - 1) - Cols_Fijas
''''''''''''    oRs4.Fields("Cols_Fijas") = Cols_Fijas
''''''''''''    oRs4.Update
''''''''''''
''''''''''''
''''''''''''
''''''''''''    Cols_Fijas = 1
''''''''''''    oRs4.AddNew
''''''''''''    oRs4.Fields("Recordset") = "oRs6"
''''''''''''    oRs4.Fields("Cols_Dinamico") = (oRs6.Fields.Count - 1) - Cols_Fijas
''''''''''''    oRs4.Fields("Cols_Fijas") = Cols_Fijas
''''''''''''    oRs4.Update
''''''''''''
''''''''''''
''''''''''''    Cols_Fijas = 1
''''''''''''    oRs4.AddNew
''''''''''''    oRs4.Fields("Recordset") = "oRs7"
''''''''''''    oRs4.Fields("Cols_Dinamico") = (oRs7.Fields.Count - 1) - Cols_Fijas
''''''''''''    oRs4.Fields("Cols_Fijas") = Cols_Fijas
''''''''''''    oRs4.Update
''''''''''''
''''''''''''
''''''''''''    Cols_Fijas = 1
''''''''''''    oRs4.AddNew
''''''''''''    oRs4.Fields("Recordset") = "oRs8"
''''''''''''    oRs4.Fields("Cols_Dinamico") = (oRs8.Fields.Count - 1) - Cols_Fijas
''''''''''''    oRs4.Fields("Cols_Fijas") = Cols_Fijas
''''''''''''    oRs4.Update
''''''''''''
''''''''''''    Cols_Fijas = 1
''''''''''''    oRs4.AddNew
''''''''''''    oRs4.Fields("Recordset") = "oRs9"
''''''''''''    oRs4.Fields("Cols_Dinamico") = (oRs9.Fields.Count - 1) - Cols_Fijas
''''''''''''    oRs4.Fields("Cols_Fijas") = Cols_Fijas
''''''''''''    oRs4.Update
''''''''''''
''''''''''''    Cols_Fijas = 1
''''''''''''    oRs4.AddNew
''''''''''''    oRs4.Fields("Recordset") = "oRs10"
''''''''''''    oRs4.Fields("Cols_Dinamico") = (oRs10.Fields.Count - 1) - Cols_Fijas
''''''''''''    oRs4.Fields("Cols_Fijas") = Cols_Fijas
''''''''''''    oRs4.Update
''''''''''''
''''''''''''    Cols_Fijas = 1
''''''''''''    oRs4.AddNew
''''''''''''    oRs4.Fields("Recordset") = "oRs11"
''''''''''''    oRs4.Fields("Cols_Dinamico") = (oRs11.Fields.Count - 1) - Cols_Fijas
''''''''''''    oRs4.Fields("Cols_Fijas") = Cols_Fijas
''''''''''''    oRs4.Update
''''''''''''
''''''''''''    Cols_Fijas = 1
''''''''''''    oRs4.AddNew
''''''''''''    oRs4.Fields("Recordset") = "oRs12"
''''''''''''    oRs4.Fields("Cols_Dinamico") = (oRs12.Fields.Count - 1) - Cols_Fijas
''''''''''''    oRs4.Fields("Cols_Fijas") = Cols_Fijas
''''''''''''    oRs4.Update
''''''''''''
''''''''''''    Cols_Fijas = 1
''''''''''''    oRs4.AddNew
''''''''''''    oRs4.Fields("Recordset") = "oRs13"
''''''''''''    oRs4.Fields("Cols_Dinamico") = (oRs13.Fields.Count - 1) - Cols_Fijas
''''''''''''    oRs4.Fields("Cols_Fijas") = Cols_Fijas
''''''''''''    oRs4.Update
''''''''''''
''''''''''''
''''''''''''    Cols_Fijas = 1
''''''''''''    oRs4.AddNew
''''''''''''    oRs4.Fields("Recordset") = "oRs14"
''''''''''''    oRs4.Fields("Cols_Dinamico") = (oRs14.Fields.Count - 1) - Cols_Fijas
''''''''''''    oRs4.Fields("Cols_Fijas") = Cols_Fijas
''''''''''''    oRs4.Update
''''''''''''
''''''''''''
''''''''''''    Cols_Fijas = 1
''''''''''''    oRs4.AddNew
''''''''''''    oRs4.Fields("Recordset") = "oRs15"
''''''''''''    oRs4.Fields("Cols_Dinamico") = (oRs15.Fields.Count - 1) - Cols_Fijas
''''''''''''    oRs4.Fields("Cols_Fijas") = Cols_Fijas
''''''''''''    oRs4.Update
''''''''''''
''''''''''''    Cols_Fijas = 1
''''''''''''    oRs4.AddNew
''''''''''''    oRs4.Fields("Recordset") = "oRs16"
''''''''''''    oRs4.Fields("Cols_Dinamico") = (oRs16.Fields.Count - 1) - Cols_Fijas
''''''''''''    oRs4.Fields("Cols_Fijas") = Cols_Fijas
''''''''''''    oRs4.Update
''''''''''''
''''''''''''    Cols_Fijas = 1
''''''''''''    oRs4.AddNew
''''''''''''    oRs4.Fields("Recordset") = "oRs17"
''''''''''''    oRs4.Fields("Cols_Dinamico") = (oRs17.Fields.Count - 1) - Cols_Fijas
''''''''''''    oRs4.Fields("Cols_Fijas") = Cols_Fijas
''''''''''''    oRs4.Update
''''''''''''
''''''''''''    Cols_Fijas = 1
''''''''''''    oRs4.AddNew
''''''''''''    oRs4.Fields("Recordset") = "oRs18"
''''''''''''    oRs4.Fields("Cols_Dinamico") = (oRs18.Fields.Count - 1) - Cols_Fijas
''''''''''''    oRs4.Fields("Cols_Fijas") = Cols_Fijas
''''''''''''    oRs4.Update
''''''''''''
''''''''''''    Cols_Fijas = 1
''''''''''''    oRs4.AddNew
''''''''''''    oRs4.Fields("Recordset") = "oRs19"
''''''''''''    oRs4.Fields("Cols_Dinamico") = (oRs19.Fields.Count - 1) - Cols_Fijas
''''''''''''    oRs4.Fields("Cols_Fijas") = Cols_Fijas
''''''''''''    oRs4.Update
''''''''''''
''''''''''''    Cols_Fijas = 1
''''''''''''    oRs4.AddNew
''''''''''''    oRs4.Fields("Recordset") = "oRs20"
''''''''''''    oRs4.Fields("Cols_Dinamico") = (oRs20.Fields.Count - 1) - Cols_Fijas
''''''''''''    oRs4.Fields("Cols_Fijas") = Cols_Fijas
''''''''''''    oRs4.Update
''''''''''''
''''''''''''    Cols_Fijas = 1
''''''''''''    oRs4.AddNew
''''''''''''    oRs4.Fields("Recordset") = "oRs21"
''''''''''''    oRs4.Fields("Cols_Dinamico") = (oRs21.Fields.Count - 1) - Cols_Fijas
''''''''''''    oRs4.Fields("Cols_Fijas") = Cols_Fijas
''''''''''''    oRs4.Update
''''''''''''
''''''''''''    cad = oRs4.Fields("Recordset")
''''''''''''    cad = oRs4.Fields("Cols_Dinamico")
''''''''''''
''''''''''''    oRs4.Sort = "Cols_Dinamico DESC"
''''''''''''
''''''''''''    cad = oRs4.Fields("Recordset")
''''''''''''    ''''''cad = oRs4.Fields("Cols_Dinamico")
''''''''''''    Cols_Fijas = oRs4.Fields("Cols_Fijas")
''''''''''''
''''''''''''    If Trim(cad) = "oRs" Then
''''''''''''        Set oRs5 = oRs
''''''''''''    ElseIf Trim(cad) = "oRs2" Then
''''''''''''        Set oRs5 = oRs2
''''''''''''    ElseIf Trim(cad) = "oRs3" Then
''''''''''''        Set oRs5 = oRs3
''''''''''''    ElseIf Trim(cad) = "oRs6" Then
''''''''''''        Set oRs5 = oRs6
''''''''''''    ElseIf Trim(cad) = "oRs7" Then
''''''''''''        Set oRs5 = oRs7
''''''''''''    ElseIf Trim(cad) = "oRs8" Then
''''''''''''        Set oRs5 = oRs8
''''''''''''    ElseIf Trim(cad) = "oRs9" Then
''''''''''''        Set oRs5 = oRs9
''''''''''''    ElseIf Trim(cad) = "oRs10" Then
''''''''''''        Set oRs5 = oRs10
''''''''''''    ElseIf Trim(cad) = "oRs11" Then
''''''''''''        Set oRs5 = oRs11
''''''''''''    ElseIf Trim(cad) = "oRs12" Then
''''''''''''        Set oRs5 = oRs12
''''''''''''    ElseIf Trim(cad) = "oRs13" Then
''''''''''''        Set oRs5 = oRs13
''''''''''''    ElseIf Trim(cad) = "oRs14" Then
''''''''''''        Set oRs5 = oRs14
''''''''''''    ElseIf Trim(cad) = "oRs15" Then
''''''''''''        Set oRs5 = oRs15
''''''''''''    ElseIf Trim(cad) = "oRs16" Then
''''''''''''        Set oRs5 = oRs16
''''''''''''    ElseIf Trim(cad) = "oRs17" Then
''''''''''''        Set oRs5 = oRs17
''''''''''''    ElseIf Trim(cad) = "oRs18" Then
''''''''''''        Set oRs5 = oRs18
''''''''''''    ElseIf Trim(cad) = "oRs19" Then
''''''''''''        Set oRs5 = oRs19
''''''''''''    ElseIf Trim(cad) = "oRs20" Then
''''''''''''        Set oRs5 = oRs20
''''''''''''    ElseIf Trim(cad) = "oRs21" Then
''''''''''''        Set oRs5 = oRs21
''''''''''''    End If
''''''''''''
''''''''''''    oRs4.Close
    
    Set oRs5 = oRs22
    
    
    
    If oRs22.RecordCount = 0 Then
        MsgBox "No Existen Registros"
        Exit Sub
    End If
    
    strSql = "SELECT Ruta_Logo From SEGURIDAD..SEG_EMPRESAS " & _
             "WHERE Cod_Empresa = '" & vemp & "'"
    vRutaLogo = DevuelveCampo(strSql, cCONNECT)
    
    Screen.MousePointer = 11
    
    Set oo = CreateObject("excel.application")
    
    oo.Workbooks.Open vRuta & "\rptFlujoDeCaja.XLT"
    
    oo.displayalerts = False
    oo.Visible = True
    oo.Run "REPORTE", vRutaLogo, oRs, oRs2, oRs3, oRs5, oRs6, oRs7, oRs8, oRs9, oRs10, oRs11, oRs12, oRs13, oRs14, oRs15, oRs16, oRs17, oRs18, oRs19, oRs20, oRs21, oRs23, oRs24, Cols_Fijas, "", cCONNECT, vRuta
            
    Screen.MousePointer = vbNormal
    Set oo = Nothing
Exit Sub
fin:
    Screen.MousePointer = vbNormal
    MsgBox err.Description
End Sub

