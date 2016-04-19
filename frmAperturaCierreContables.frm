VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.ocx"
Begin VB.Form frmAperturaCierreContables 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cierre de Almacenes Contables"
   ClientHeight    =   2805
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   7665
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2805
   ScaleWidth      =   7665
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   2775
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   7670
      Begin MSDataListLib.DataCombo dcAlmacenes 
         Height          =   330
         Left            =   1710
         TabIndex        =   5
         Top             =   630
         Width           =   5775
         _ExtentX        =   10186
         _ExtentY        =   582
         _Version        =   393216
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.ComboBox cbRubro 
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         ItemData        =   "frmAperturaCierreContables.frx":0000
         Left            =   1710
         List            =   "frmAperturaCierreContables.frx":0013
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   270
         Width           =   5775
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   510
         Left            =   2655
         TabIndex        =   2
         Top             =   2130
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"frmAperturaCierreContables.frx":0064
         Orientacion     =   0
         Style           =   0
         Language        =   1
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label lblAnoMes 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000018&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Año / Mes"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   345
         Left            =   1710
         TabIndex        =   10
         Top             =   1080
         Width           =   1305
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Año / Mes de Control"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Left            =   240
         TabIndex        =   9
         Top             =   1035
         Width           =   1365
         WordWrap        =   -1  'True
      End
      Begin VB.Label lblAperturar 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00EFF1F0&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0000 / 00"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   345
         Left            =   6420
         TabIndex        =   8
         Top             =   1470
         Width           =   1035
      End
      Begin VB.Label lblUltimoCierre 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00EFF1F0&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0000 / 00"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   345
         Left            =   6420
         TabIndex        =   6
         Top             =   1080
         Width           =   1035
      End
      Begin VB.Line Line1 
         BorderWidth     =   2
         X1              =   240
         X2              =   7440
         Y1              =   2010
         Y2              =   2010
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Tipo de Almacén"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   240
         TabIndex        =   4
         Top             =   330
         Width           =   1365
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Almacenes"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   240
         TabIndex        =   3
         Top             =   690
         Width           =   900
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Abrir a"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   5400
         TabIndex        =   11
         Top             =   1530
         Width           =   885
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label6 
         Caption         =   "Ultimo Mes/Año Cerrado"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   3990
         TabIndex        =   7
         Top             =   1140
         Width           =   3120
         WordWrap        =   -1  'True
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   0
      Top             =   0
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmAperturaCierreContables"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private STRSQL As String

Private Sub Form_Load()
   Dim SFECHA As String
   SFECHA = DevuelveCampo("EXEC UP_ACTUALIZA_FECHA_TOPE_CIERRE", cCONNECT)
   lblAnoMes = Right(SFECHA, 2) & " / " & Left(SFECHA, 4)
   cbRubro.ListIndex = 0
End Sub


Private Sub cbRubro_Click()
On Error GoTo SALTO_ERROR
    Dim oRs As Recordset
    
    
    Label3.Visible = True: lblAnoMes.Visible = True
    Label6.Caption = "Ultimo Mes/Año Cerrado"
    lblUltimoCierre.BackColor = &HEFF1F0: lblAperturar.BackColor = &HEFF1F0
    dcAlmacenes.Enabled = True
    Select Case cbRubro.ListIndex
        Case 0 '==> [Textiles]
            STRSQL = "SELECT [CODIGO] = cod_almacen, [ALMACEN] = cod_almacen + space(2) + nom_almacen FROM  TX_ALMACEN ORDER BY CODIGO"
        Case 1 '==> [Fardos]
            STRSQL = "SELECT [CODIGO] = cod_almacen, [ALMACEN] = cod_almacen + space(2) + nom_almacen FROM  HI_ALMACEN ORDER BY CODIGO"
        Case 2 '==> [Avios]
            STRSQL = "SELECT [CODIGO] = cod_almacen, [ALMACEN] = cod_almacen + space(2) + nom_almacen FROM  LG_ALMACEN ORDER BY CODIGO"
        Case 3 '==> [Prendas]
            STRSQL = "SELECT [CODIGO] = cod_almacen, [ALMACEN] = cod_almacen + space(2) + nom_almacen FROM  CF_ALMACEN ORDER BY CODIGO"
        Case 4 '==> [ COSTOS ] : TG CONTROL, ano_mes_cierre_costos
            Label3.Visible = False: lblAnoMes.Visible = False
            Label6.Caption = "Año / Mes de Control Vigente"
            
            dcAlmacenes.Text = Empty: dcAlmacenes.Enabled = False
            lblUltimoCierre.BackColor = &H80000018: lblAperturar.BackColor = &H80000018
            lblUltimoCierre.Caption = lblAnoMes
            lblAperturar.Caption = Empty
            Call Muestra_AnoMesActual
            Exit Sub
    End Select
    Set oRs = CargarRecordSetDesconectado(STRSQL, cCONNECT)
    
    If oRs.RecordCount = 0 Then Exit Sub
    oRs.MoveFirst
    With dcAlmacenes
        .Text = Empty
        Set .RowSource = oRs
        .BoundColumn = "CODIGO"
        .ListField = "ALMACEN"
        .BoundText = oRs.Fields("CODIGO").Value
    End With
    Set oRs = Nothing
    Call Muestra_AnoMesActual
    Exit Sub
SALTO_ERROR:
    MsgBox err.Description, vbCritical
End Sub

Private Sub dcAlmacenes_Click(Area As Integer)
    If Area <> 2 Then Exit Sub
    Call Muestra_AnoMesActual
End Sub


Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACTUALIZAR": Call Actualizar
        Case Else: Unload Me
    End Select
End Sub


'********************************************************************************************************************************************
'==> PROCEDIMIENTOS DE USUARIO
'********************************************************************************************************************************************
Private Sub Actualizar()
    Dim sCadMSG As String
    
    '==> [ COSTOS ] : TG CONTROL, ano_mes_cierre_costos
    If cbRubro.ListIndex = 4 Then
        sCadMSG = "Está seguro que desea actualizar el MES / AÑO de CONTROL. Este campo determina el limite" & vbNewLine & _
                  "para una apertura de un almacén en los diferentes [Tipos de almacén] ya listados..."
    Else
        sCadMSG = "Está seguro que desea aperturar el almacén seleccionado [" & dcAlmacenes.Text & "] a la" & vbNewLine & _
                  "fecha que se indica [" & lblAperturar & "]..."
    End If
    
    If MsgBox(sCadMSG, vbQuestion + vbYesNo) = vbNo Then Exit Sub

    On Error GoTo SALTO_ERROR
    Dim oCn As New Connection
    Dim oCmd As New Command
    
    Dim iIndice As Integer
    Dim sCodAlmacen As String
    
    iIndice = cbRubro.ListIndex
    sCodAlmacen = dcAlmacenes.BoundText
    
    oCn.ConnectionString = cCONNECT
    oCn.Open
    With oCmd
        .ActiveConnection = oCn
        .CommandType = adCmdStoredProc
        .CommandText = "CO_CIERRE_CONTABLE_ALMACEN"
        .Parameters.Append .CreateParameter("@OPCION", adInteger, adParamInput, , cbRubro.ListIndex)
        .Parameters.Append .CreateParameter("@COD_ALMACEN", adChar, adParamInput, 2, dcAlmacenes.BoundText)
        .Parameters.Append .CreateParameter("@ANO", adChar, adParamInput, 4, Right(lblAperturar, 4)) 'Year(dtpFechaAnoMes.Value))
        .Parameters.Append .CreateParameter("@MES", adChar, adParamInput, 2, Left(lblAperturar, 2)) 'Right("00" & CStr(Month(dtpFechaAnoMes.Value)), 2))
        .Execute
    End With
    Set oCmd = Nothing
    Set oCn = Nothing
    
           
    If cbRubro.ListIndex = 4 Then
        MsgBox "Se ha actualizado los datos de año y mes para el [CONTROL] de" & vbNewLine & _
               "manera satisfactoria...", vbInformation
        Dim SFECHA As String
        SFECHA = DevuelveCampo("EXEC UP_ACTUALIZA_FECHA_TOPE_CIERRE", cCONNECT)
        lblAnoMes = Right(SFECHA, 2) & " / " & Left(SFECHA, 4)
    Else
        MsgBox "Se han actualizado los datos de manera satisfactoria. EL Almacen [" & dcAlmacenes.Text & "]" & vbNewLine & _
               "ha sido aperturado al " & Left(lblAperturar, 2) & "/" & Right(lblAperturar, 4) & "...", vbInformation
        Call dcAlmacenes_Click(2)
        dcAlmacenes.BoundText = sCodAlmacen
    End If
    cbRubro.ListIndex = iIndice
    
    Exit Sub
    
SALTO_ERROR:
    Set oCmd = Nothing
    Set oCn = Nothing
    ErrorHandler err, "[COSTOS] Apertura de Almacenes Contables"
End Sub

Private Sub Muestra_AnoMesActual()
    Dim sMes As String * 2, sAno As String * 4
    Dim sMes_C As String * 2, sAno_C As String * 4

    '==> [ COSTOS ] : TG CONTROL, ano_mes_cierre_costos
    If cbRubro.ListIndex = 4 Then
        lblUltimoCierre.Caption = lblAnoMes
        sMes = Left(lblUltimoCierre, 2)
        sAno = Right(lblUltimoCierre, 4)
        GoTo SALTO
    Else
        Select Case cbRubro.ListIndex
            Case 0 '==> [Textiles]
                STRSQL = "SELECT ISNULL(MES_CIERRE,'') + ' / ' + ISNULL(ANO_CIERRE,'') FROM  TX_ALMACEN WHERE COD_ALMACEN = '" & dcAlmacenes.BoundText & "'"
            Case 1 '==> [Fardos]
                STRSQL = "SELECT ISNULL(MES_CIERRE,'') + ' / ' + ISNULL(ANO_CIERRE,'') FROM  HI_ALMACEN WHERE COD_ALMACEN = '" & dcAlmacenes.BoundText & "'"
            Case 2 '==> [Avios]
                STRSQL = "SELECT ISNULL(MES_CIERRE,'') + ' / ' + ISNULL(ANO_CIERRE,'') FROM  LG_ALMACEN WHERE COD_ALMACEN = '" & dcAlmacenes.BoundText & "'"
            Case 3 '==> [Prendas]
                STRSQL = "SELECT ISNULL(MES_CIERRE,'') + ' / ' + ISNULL(ANO_CIERRE,'') FROM  CF_ALMACEN WHERE COD_ALMACEN = '" & dcAlmacenes.BoundText & "'"
        End Select
        lblUltimoCierre = Empty
        lblUltimoCierre = DevuelveCampo(STRSQL, cCONNECT)
        If Trim(lblUltimoCierre) = "/" Then lblUltimoCierre = Empty
    End If
    
    sMes = Left(lblUltimoCierre, 2): sAno = Right(lblUltimoCierre, 4)
    sMes_C = Left(lblAnoMes, 2): sAno_C = Right(lblAnoMes, 4)
    
    If (sAno & sMes) <= (sAno_C & sMes_C) Then
        lblAperturar = lblAnoMes
    Else
SALTO:
        Select Case Val(sMes)
            Case 1
                lblAperturar = "12 / " & Right("0000" & CStr(Val(sAno) - 1), 4)
            Case Else
                lblAperturar = Right("00" & CStr(Val(sMes) - 1), 2)
                lblAperturar = lblAperturar & " / " & sAno
        End Select
    End If
End Sub

