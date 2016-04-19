VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmCierreCostConfMen 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cierre Costos Confecciones Mensuales"
   ClientHeight    =   5295
   ClientLeft      =   4740
   ClientTop       =   2475
   ClientWidth     =   8535
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   5295
   ScaleWidth      =   8535
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Caption         =   "Errores Despacho APT"
      Height          =   1455
      Left            =   2520
      TabIndex        =   20
      Top             =   2880
      Visible         =   0   'False
      Width           =   3615
      Begin VB.CommandButton Command2 
         Caption         =   "&Cancelar"
         Height          =   400
         Left            =   1920
         TabIndex        =   24
         Top             =   960
         Width           =   1185
      End
      Begin VB.CommandButton Command1 
         Caption         =   "&Aceptar"
         Height          =   400
         Left            =   600
         TabIndex        =   23
         Top             =   960
         Width           =   1185
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Ventas Sin Despacho de Almacén"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   22
         Top             =   650
         Width           =   3015
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Despachos Sin Facturación"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   21
         Top             =   320
         Value           =   -1  'True
         Width           =   2895
      End
   End
   Begin VB.Frame fraDatos 
      Height          =   1815
      Left            =   2520
      TabIndex        =   13
      Top             =   1200
      Visible         =   0   'False
      Width           =   3552
      Begin VB.CommandButton cmdSalir 
         Caption         =   "&Salir"
         Height          =   510
         Left            =   1215
         TabIndex        =   16
         Top             =   1200
         Width           =   1185
      End
      Begin VB.TextBox txtprotos 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1710
         TabIndex        =   15
         Top             =   195
         Width           =   1410
      End
      Begin VB.TextBox txtmuestras 
         Enabled         =   0   'False
         Height          =   300
         Left            =   1710
         TabIndex        =   14
         Top             =   675
         Width           =   1350
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Prendas Protos:"
         Height          =   195
         Left            =   120
         TabIndex        =   18
         Top             =   255
         Width           =   1125
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Prendas Muestras:"
         Height          =   195
         Left            =   165
         TabIndex        =   17
         Top             =   750
         Width           =   1320
      End
   End
   Begin VB.Frame Frame1 
      Height          =   3852
      Left            =   2280
      TabIndex        =   8
      Top             =   600
      Width           =   3975
      Begin VB.CheckBox chkCostosDiferidos 
         Alignment       =   1  'Right Justify
         Caption         =   "Costos Diferidos"
         Height          =   255
         Left            =   1800
         TabIndex        =   19
         Top             =   3120
         Visible         =   0   'False
         Width           =   1455
      End
      Begin VB.CheckBox chkcorte 
         Caption         =   "Mano de Obra Corte"
         Height          =   255
         Left            =   240
         TabIndex        =   12
         Top             =   960
         Value           =   1  'Checked
         Width           =   2055
      End
      Begin VB.CheckBox chkcostura 
         Caption         =   "Mano de Obra Costura"
         Height          =   255
         Left            =   240
         TabIndex        =   11
         Top             =   1320
         Value           =   1  'Checked
         Width           =   2055
      End
      Begin VB.CheckBox chkacabados 
         Caption         =   "Mano de Obra Acabados"
         Height          =   255
         Left            =   240
         TabIndex        =   10
         Top             =   1680
         Value           =   1  'Checked
         Width           =   2295
      End
      Begin VB.CheckBox chkaseguramiento 
         Caption         =   "Mano de Obra Aseguramiento"
         Height          =   255
         Left            =   240
         TabIndex        =   9
         Top             =   2040
         Value           =   1  'Checked
         Width           =   2415
      End
      Begin VB.CheckBox ChkDespachos 
         Caption         =   "Despachos"
         Height          =   255
         Left            =   240
         TabIndex        =   5
         Top             =   3120
         Width           =   1695
      End
      Begin VB.CheckBox chkGasGen 
         Caption         =   "Gastos Generales"
         Height          =   255
         Left            =   240
         TabIndex        =   4
         Top             =   2760
         Value           =   1  'Checked
         Width           =   1695
      End
      Begin VB.CheckBox chkServicios 
         Caption         =   "Servicios"
         Height          =   255
         Left            =   240
         TabIndex        =   3
         Top             =   2400
         Value           =   1  'Checked
         Width           =   1095
      End
      Begin VB.CheckBox chkAvios 
         Caption         =   " Avios"
         Height          =   255
         Left            =   240
         TabIndex        =   2
         Top             =   600
         Value           =   1  'Checked
         Width           =   1095
      End
      Begin VB.CheckBox chkTelas 
         Caption         =   "Telas"
         Height          =   255
         Left            =   240
         TabIndex        =   1
         Top             =   240
         Value           =   1  'Checked
         Width           =   1095
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   720
      Left            =   0
      TabIndex        =   6
      Top             =   4560
      Width           =   8475
      _ExtentX        =   14949
      _ExtentY        =   1270
      Custom          =   $"frmCierreCostConfMen.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1200
      ControlHeigth   =   700
      ControlSeparator=   5
   End
   Begin MSComCtl2.DTPicker DTAnoMes 
      Height          =   330
      Left            =   3480
      TabIndex        =   0
      Top             =   120
      Width           =   1170
      _ExtentX        =   2064
      _ExtentY        =   582
      _Version        =   393216
      CustomFormat    =   "MM / yyyy"
      Format          =   32571395
      CurrentDate     =   37987
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   0
      Top             =   1200
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Año/Mes :"
      Height          =   195
      Left            =   2400
      TabIndex        =   7
      Top             =   195
      Width           =   750
   End
End
Attribute VB_Name = "frmCierreCostConfMen"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim des As String
Public flg_cargar As Boolean
Dim sCod_Almacen, sDes_Almacen As String



Private Sub ChkDespachos_Click()

If ChkDespachos.Value = 1 Then
    chkCostosDiferidos.Visible = True
    chkCostosDiferidos.Value = 1
Else
    chkCostosDiferidos.Visible = False
End If
    
End Sub

Private Sub cmdSalir_Click()
fraDatos.Visible = False
Frame2.Visible = False
Frame1.Visible = True
End Sub

Private Sub Command1_Click()
    'If ChkDespachos Then
        flg_cargar = True
        Set FrmErrores_Despachos_APt.oparent = Me
                
                
            FrmErrores_Despachos_APt.sAnio = Year(DTAnoMes.Value)
            FrmErrores_Despachos_APt.sMes = Format(Month(DTAnoMes), "00")
            FrmErrores_Despachos_APt.sOpcion = IIf(Option1(0).Value = True, 1, 2)
            
        Load FrmErrores_Despachos_APt
            FrmErrores_Despachos_APt.CARGAR
             If flg_cargar = True Then FrmErrores_Despachos_APt.Show 1
        Set FrmErrores_Despachos_APt = Nothing
    'End If
    Frame2.Visible = False
    fraDatos.Visible = False
    Frame1.Visible = True
End Sub

Private Sub Command2_Click()
    Frame2.Visible = False
    fraDatos.Visible = False
    Frame1.Visible = True
End Sub

Private Sub Form_Load()
  Me.fraDatos.Visible = False
'Dim ANIO As String
'Dim MES As String
'  ANIO = Trim(DevuelveCampo("SELECT  MAX(ANO_MES_CIERRE_COSTOS) AS ANO_MES_CIERRE_COSTOS FROM TG_CONTROL", cCONNECT))
'  MES = Right(ANIO, 2)
'  ANIO = Left(ANIO, 4)
'
'  If MES = "01" Then
'  MES = "02"
'  Else
'  If MES = "02" Then
'  MES = "03"
'  Else
'  If MES = "03" Then
'  MES = "04"
'  Else
'  If MES = "04" Then
'  MES = "05"
'  Else
'  If MES = "05" Then
'  MES = "06"
' Else
'  If MES = "06" Then
'  MES = "07"
' Else
' If MES = "07" Then
'  MES = "08"
' Else
'   If MES = "08" Then
'  MES = "09"
' Else
'   If MES = "09" Then
'  MES = "10"
' Else
'
'   If MES = "10" Then
'  MES = "11"
' Else
'
'  If MES = "11" Then
'    MES = "12"
' Else
'  If MES = "12" Then
'  MES = MES + 1
'  End If
'  End If
'  End If
'  End If
'  End If
'  End If
'  End If
'  End If
'  End If
'  End If
'  End If
'  End If
'
'If MES = "13" Then
'  MES = "01"
'  ANIO = ANIO + 1
' End If
'  DTAnoMes.Value = "01/" & MES & "/" & ANIO 'Date
    Dim mfecha As String
    mfecha = DevuelveCampo("SELECT DBO.TG_MUESTRA_SIGUIENTE_ANO_MES_COSTOS ()", cCONNECT)
    Me.DTAnoMes = mfecha
End Sub

Private Sub Form_Unload(Cancel As Integer)
  If Not oparent Is Nothing Then oparent.DropWindowList Me.Tag
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim SFECHA As Date, lvSql As String, lvSql1 As String

On Error GoTo hand

Select Case ActionName

Case Is = "CIERRE"

  'sFecha = "01 " & Format(DTAnoMes, "MMM yyy")
  SFECHA = "01 " & Format(DTAnoMes, "MM yyyy")
  SFECHA = DateAdd("m", 1, SFECHA)
  SFECHA = DateAdd("d", -1, SFECHA)
   
  If MsgBox("ESTA SEGURO DE CERRAR LOS COSTOS " & vbCr & "DE CONFECCIONES PARA MES DE " & UCase(Format(DTAnoMes, "mmmm")), vbYesNo, "AVISO") = vbYes Then
    Screen.MousePointer = vbHourglass
    
    If chkTelas Then
      lvSql = "costos_cierre_telas_mesuales_almacenes_telas '" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
      ExecuteCommandSQL cCONNECT, lvSql
    End If
    
    If chkAvios Then
      lvSql = "costos_cierre_avios_mensuales_almacen_avios '" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
      ExecuteCommandSQL cCONNECT, lvSql
    End If
    
    'If chkManObra Then
    '  lvSql = "costos_genera_mano_obra_confecciones '" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
    '  ExecuteCommandSQL cCONNECT, lvSql
    'End If
    
    If chkServicios Then
      lvSql = "costos_cierre_valorizado_almacenes_servicios_confeccion '" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
      ExecuteCommandSQL cCONNECT, lvSql
    End If
    
    If chkGasGen Then
      lvSql = "COSTOS_PRORATEA_GASTOS_POR_OP_ANOMES '" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
      ExecuteCommandSQL cCONNECT, lvSql
    End If
    
    If ChkDespachos Then
        des = IIf(chkCostosDiferidos.Value = 1, "S", "N")
        
        lvSql1 = "COSTOS_GENERA_COSTOS_DESPACHOS_EN_PROCESO_MENSUALES '" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','" & des & "'"
        Call ExecuteCommandSQL(cCONNECT, lvSql1)

        lvSql = "ct_acumula_despachos_exportaciones_del_mes '" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
        Call ExecuteCommandSQL(cCONNECT, lvSql)
    End If
    
    If chkcorte Then
      lvSql = "COSTOS_PLANILLA_CONFECCIONES_PRORATEA_OP_MENSUAL_CORTE '" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
      ExecuteCommandSQL cCONNECT, lvSql
    End If
    
    If chkacabados Then
      lvSql = "COSTOS_PLANILLA_CONFECCIONES_PRORATEA_OP_MENSUAL_ACABADO '" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
      ExecuteCommandSQL cCONNECT, lvSql
    End If
    
    
    If chkcostura Then
      lvSql = "COSTOS_PLANILLA_CONFECCIONES_PRORATEA_OP_MENSUAL_COSTURA '" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
      ExecuteCommandSQL cCONNECT, lvSql
    End If
    
    
    If chkaseguramiento Then
      lvSql = "COSTOS_PLANILLA_CONFECCIONES_PRORATEA_OP_MENSUAL_ASEGURAMIENTO '" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
      ExecuteCommandSQL cCONNECT, lvSql
    End If
    
    Screen.MousePointer = vbDefault
    MsgBox "EL MES SE HA CERRADO SATISFACTORIAMENTE", vbInformation, "AVISO"
    
    '--+------------------------------------------------------------------------------------------------------------------+--
    '--> ECN [14/08/2008]: CIERRE DEFINITIVO ó TEMPORAL
    '--+------------------------------------------------------------------------------------------------------------------+--
    Dim sCadMSG As String

    sCadMSG = "Desea que el cierre sea [TEMPORAL] ó [DEFINITIVO]; si elige [DEFINITIVO] de un click" & vbNewLine & _
              "en el botón [YES], por lo contrario, si desea elegir [TEMPORAL] entonces de un click en" & vbNewLine & _
              "el botón [NO]"
    
    If MsgBox(sCadMSG, vbQuestion + vbYesNo, "[COSTOS] : " & Me.Caption) = vbYes Then
        sCadMSG = "CT_CIERRE_DEFINITIVO_TG_CONTROL '" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
        Call ExecuteSQL(cCONNECT, sCadMSG)
    End If
    '--+------------------------------------------------------------------------------------------------------------------+--
    
  End If
  Unload Me
  
Case Is = "UDP"
    Me.fraDatos.Visible = True
    Call Fill
    Frame1.Visible = False
    Frame2.Visible = False

Case "CONSULTAR"
        Load frmConsultaEjecusion
        frmConsultaEjecusion.Sano = Year(DTAnoMes)
        frmConsultaEjecusion.sMes = Format(Month(DTAnoMes), "00")
        frmConsultaEjecusion.CARGA_GRID
        frmConsultaEjecusion.Show vbModal
        Set frmConsultaEjecusion = Nothing
    
Case Is = "DEFINITIVO"
    If MsgBox("ESTA SEGURO DE CERRAR LOS COSTOS " & vbCr & "DE CONFECCIONES PARA MES DE " & UCase(Format(DTAnoMes, "mmmm")), vbYesNo, "AVISO") = vbNo Then Exit Sub
    Cierre_Definitivo

Case Is = "ERRORES"
    Frame2.Visible = True
    fraDatos.Visible = False
    Frame1.Visible = False
    
Case Is = "ACTPARAMETRO"

    Load FrmActualizarParam_Costo_Saldos
        FrmActualizarParam_Costo_Saldos.Show 1
    Set FrmActualizarParam_Costo_Saldos = Nothing

Case Is = "SALIR"
  Unload Me

End Select

    
Screen.MousePointer = vbDefault

Exit Sub
hand:
    Screen.MousePointer = vbDefault
    VB.Screen.MousePointer = 0
    ErrorHandler err, "BUSCAR"
End Sub


Private Sub Fill()
Dim rstAux As ADODB.Recordset, lvSql As String

    lvSql = "ES_MUESTRA_DISTRIBUCION_PRENDAS_MUESTRAS_PROTOS '" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
             
    Set rstAux = CargarRecordSetDesconectado(lvSql, cCONNECT)
    txtprotos.Text = ""
    txtmuestras.Text = ""
    With rstAux
        If .RecordCount > 0 Then .MoveFirst
        Do Until .EOF
            txtprotos.Text = !Prendas_Protos
            txtmuestras.Text = !Prendas_Muestras
            .MoveNext
        Loop
        .Close
    End With
   
    Set rstAux = Nothing
End Sub


Sub Cierre_Definitivo()
On Error GoTo hand
Dim lvSql  As String
    lvSql = "costos_cierre_telas_mesuales_almacenes_telas '" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
    ExecuteCommandSQL cCONNECT, lvSql

    MsgBox "PERIODO CERRADO DEFINITIVAMENTE", vbInformation, "AVISO"
    Unload Me
Exit Sub
hand:
    Screen.MousePointer = vbDefault
    VB.Screen.MousePointer = 0
    ErrorHandler err, "BUSCAR"
End Sub







