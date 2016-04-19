VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.ocx"
Begin VB.Form frmPioPorAnoMesCierre 
   Caption         =   "PO Por Ano Mes - Cierre"
   ClientHeight    =   6360
   ClientLeft      =   540
   ClientTop       =   2625
   ClientWidth     =   14145
   LinkTopic       =   "Form1"
   ScaleHeight     =   6360
   ScaleWidth      =   14145
   Begin VB.CheckBox chkSeleccionarTodos 
      Caption         =   "Seleccionar Todos"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   12480
      TabIndex        =   10
      Top             =   5880
      Width           =   1575
   End
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      Caption         =   "Argumentos de Busqueda"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   1695
      Left            =   0
      TabIndex        =   5
      Top             =   30
      Width           =   14115
      Begin VB.ListBox lstops 
         Height          =   645
         Left            =   9915
         TabIndex        =   26
         Top             =   615
         Width           =   1815
      End
      Begin VB.CommandButton CmdImportar 
         Caption         =   "Importar Excel con OP"
         Height          =   510
         Left            =   12120
         TabIndex        =   25
         Top             =   840
         Width           =   1215
      End
      Begin MSComDlg.CommonDialog cmdialog 
         Left            =   13920
         Top             =   1080
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
      End
      Begin VB.CommandButton cmdbuscar 
         BackColor       =   &H00C0C0C0&
         Caption         =   "..."
         Height          =   495
         Left            =   13320
         Style           =   1  'Graphical
         TabIndex        =   24
         Top             =   840
         Width           =   375
      End
      Begin VB.Frame FraNP 
         BorderStyle     =   0  'None
         Height          =   735
         Left            =   120
         TabIndex        =   13
         Top             =   840
         Width           =   9615
         Begin VB.CheckBox Check1 
            Caption         =   "Check1"
            Height          =   195
            Left            =   180
            TabIndex        =   20
            Top             =   480
            Width           =   255
         End
         Begin VB.TextBox TxtCod_Fabrica 
            Height          =   285
            Left            =   720
            TabIndex        =   16
            Top             =   0
            Width           =   585
         End
         Begin VB.TextBox TxtNom_Fabrica 
            Enabled         =   0   'False
            Height          =   285
            Left            =   1320
            TabIndex        =   15
            Top             =   0
            Width           =   2040
         End
         Begin VB.TextBox TxtCod_OrdPro 
            Height          =   285
            Left            =   4320
            TabIndex        =   14
            Top             =   0
            Width           =   945
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            Caption         =   ">>"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   9360
            TabIndex        =   23
            Top             =   0
            Width           =   225
         End
         Begin VB.Label Label6 
            Caption         =   "POs con Despacho Completos por Cerrar"
            Height          =   255
            Left            =   480
            TabIndex        =   21
            Top             =   480
            Width           =   3255
         End
         Begin VB.Label lblDes_EstPro 
            BorderStyle     =   1  'Fixed Single
            Height          =   255
            Left            =   5400
            TabIndex        =   19
            Top             =   0
            Width           =   3855
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "Fabrica"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   0
            TabIndex        =   18
            Top             =   105
            Width           =   645
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "NP"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   3600
            TabIndex        =   17
            Top             =   75
            Width           =   270
         End
      End
      Begin VB.CheckBox chkSoloAbiertos 
         Caption         =   "Solo abiertos (Incluye Acumulado Meses Anteriores)"
         Height          =   375
         Left            =   8670
         TabIndex        =   12
         Top             =   240
         Width           =   3255
      End
      Begin VB.TextBox txtDes_ClaPurOrd 
         Height          =   285
         Left            =   4275
         TabIndex        =   3
         Text            =   "Purchase Order"
         Top             =   330
         Width           =   4245
      End
      Begin VB.TextBox txtCod_ClaPurOrd 
         Height          =   285
         Left            =   3660
         TabIndex        =   2
         Text            =   "PO"
         Top             =   330
         Width           =   615
      End
      Begin VB.TextBox Txt_año 
         Height          =   285
         Left            =   540
         MaxLength       =   4
         TabIndex        =   0
         Top             =   360
         Width           =   735
      End
      Begin VB.TextBox txt_Mes 
         Height          =   285
         Left            =   1830
         MaxLength       =   2
         TabIndex        =   1
         Top             =   360
         Width           =   495
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   435
         Left            =   12840
         TabIndex        =   4
         Top             =   240
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   714
         Custom          =   "0~0~BUSCAR~Verdadero~Verdadero~&Buscar~0~0~1~~0~Falso~Falso~&Buscar~"
         Orientacion     =   1
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   400
         ControlSeparator=   110
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         Caption         =   "(Doble Click en Np para sacar de Lista)"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   165
         Left            =   9720
         TabIndex        =   22
         Top             =   1440
         Width           =   2670
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Tipo de PO"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   2730
         TabIndex        =   11
         Top             =   390
         Width           =   885
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Año"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   180
         TabIndex        =   7
         Top             =   405
         Width           =   345
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Mes"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   1470
         TabIndex        =   6
         Top             =   405
         Width           =   360
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   3960
      Left            =   0
      TabIndex        =   9
      Top             =   1800
      Width           =   14115
      _ExtentX        =   24897
      _ExtentY        =   6985
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      ColumnHeaderHeight=   285
      IntProp1        =   0
      ColumnsCount    =   2
      Column(1)       =   "frmPioPorAnoMesCierre.frx":0000
      Column(2)       =   "frmPioPorAnoMesCierre.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmPioPorAnoMesCierre.frx":016C
      FormatStyle(2)  =   "frmPioPorAnoMesCierre.frx":02A4
      FormatStyle(3)  =   "frmPioPorAnoMesCierre.frx":0354
      FormatStyle(4)  =   "frmPioPorAnoMesCierre.frx":0408
      FormatStyle(5)  =   "frmPioPorAnoMesCierre.frx":04E0
      FormatStyle(6)  =   "frmPioPorAnoMesCierre.frx":0598
      ImageCount      =   0
      PrinterProperties=   "frmPioPorAnoMesCierre.frx":0678
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   510
      Left            =   120
      TabIndex        =   8
      Top             =   5760
      Width           =   12120
      _ExtentX        =   21378
      _ExtentY        =   900
      Custom          =   $"frmPioPorAnoMesCierre.frx":0850
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1500
      ControlHeigth   =   490
      ControlSeparator=   10
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   9960
      Top             =   6000
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmPioPorAnoMesCierre"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo As String
Public Descripcion As String
Dim sNPs As String
Public NomArchivoExcel As String

Private Sub Check1_Click()

If Check1.Value = 1 Then
Txt_año.Enabled = False
txt_Mes.Enabled = False
Else
Txt_año.Enabled = True
txt_Mes.Enabled = True
End If


End Sub



Private Sub cmdbuscar_Click()
    cmdialog.DialogTitle = "Seleccione un archivo"
    cmdialog.Filter = "Excel 2003|*.xls|Excel 2010|*.xlsx"
    cmdialog.ShowOpen
    
    NomArchivoExcel = ""
    If cmdialog.FileName <> "" Then
    
       NomArchivoExcel = cmdialog.FileName
    
    Else
       MsgBox "No se seleccionó ningún archivo", vbCritical, "ERROR"
    End If
End Sub

Private Sub CmdImportar_Click()
Dim xlApp As Excel.Application
Dim mySheet As Excel.Worksheet

Dim vlRuta As String
Dim i As Integer
Dim op As String, CantOpValidaLecturar As Integer

On Error GoTo Errores

If NomArchivoExcel = "" Then
    MsgBox "No se seleccionó ningún archivo", vbCritical, "ERROR"
    Exit Sub
End If

CantOpValidaLecturar = 1
Set xlApp = CreateObject("Excel.Application")
'vlRuta = App.Path & "\Prueba.xls"
vlRuta = NomArchivoExcel  'OP.xlsx"
xlApp.Workbooks.Open vlRuta
Set mySheet = xlApp.Worksheets(1) 'Hoja 1
With mySheet
i = i + 1
Do While .Cells(i, 1) <> ""

    If CantOpValidaLecturar > 800 Then ' If CantOpValidaLecturar > 400 Then
'        MsgBox "Cantidad a Lecturar no puede exceder de 400 Op's ", vbCritical, "ERROR"
        MsgBox "Cantidad a Lecturar no puede exceder de 800 Op's ", vbCritical, "ERROR"
        Exit Do
    End If

    If Not ExisteCampo("cod_ordpro", "es_ordpro", (.Cells(i, 1)), cCONNECT) Then
            op = "Np Inválida o Inexistente" & ", Solo se cargo hasta antes de esta op invalida:" & (.Cells(i, 1))
            MsgBox op, vbCritical
            Exit Do
    Else
        lstops.AddItem (.Cells(i, 1))
    End If

    CantOpValidaLecturar = CantOpValidaLecturar + 1

i = i + 1
Loop
End With
lstops.ListIndex = 0

MsgBox "Carga Completa", vbInformation
xlApp.Quit
Set xlApp = Nothing
Errores:
If err.Number <> 0 Then
xlApp.Quit
Set xlApp = Nothing
MsgBox err.Description, vbCritical, CStr(err.Number)
err.Clear
End If

End Sub

Private Sub Form_Load()
Me.Txt_año = Year(Date)
SelectionText Me.Txt_año
Me.txt_Mes = Month(Date)
txt_Mes = Format(txt_Mes, "00")
'MsgBox (get_botones1(Me, vper, vemp, Me.Name) & "/SALIR" & "vper : " & vper & " vemp : " & vemp & "Me.Name : " & Me.Name)

FunctButt2.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name) & "/SALIR"
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
  Case "BUSCAR"
    Call lst_nps
    Call Buscar
End Select
End Sub




Private Sub lstOps_DblClick()
lstops.RemoveItem lstops.ListIndex
End Sub

Private Sub TxtCod_Fabrica_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    BuscaFabrica 1
    TxtCod_OrdPro.SetFocus
End If
End Sub

Private Sub TxtNom_Fabrica_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    BuscaFabrica 2
    TxtCod_OrdPro.SetFocus
End If
End Sub

Public Sub BuscaFabrica(Opcion As Integer)
Dim rstAux As ADODB.Recordset
On Error GoTo fin
Dim iCol As Long
    
    TxtCod_Fabrica = Trim(TxtCod_Fabrica)
    TxtNom_Fabrica = Trim(TxtNom_Fabrica)
    strSQL = "SELECT Cod_Fabrica, Nom_Fabrica FROM TG_FABRICA WHERE "
    
    Select Case Opcion
    Case 1: strSQL = strSQL & "Cod_Fabrica like '%" & TxtCod_Fabrica & "%'"
    Case 2: strSQL = strSQL & "Nom_Fabrica like '%" & TxtNom_Fabrica & "%'"
    End Select
    strSQL = strSQL & " ORDER BY Cod_Fabrica"
    
    TxtCod_Fabrica = ""
    TxtNom_Fabrica = ""
    
    With frmBusqGeneral4
        Set .oParent = Me
        .SQuery = strSQL
        .CARGAR_DATOS
        .Caption = "Seleccionar Version"
        Codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        
        .DGridLista.Columns("Cod_Fabrica").Caption = "Version"
        .DGridLista.Columns("Cod_Fabrica").Width = 700
        .DGridLista.Columns("Nom_Fabrica").Caption = "Nombre"
        .DGridLista.Columns("Nom_Fabrica").Width = 5000
        For iCol = 3 To .DGridLista.Columns.Count
            .DGridLista.Columns(iCol).Visible = False
        Next iCol
        
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            TxtCod_Fabrica = Trim(rstAux!cod_fabrica)
            TxtNom_Fabrica = Trim(rstAux!Nom_Fabrica)
        End If
    End With
    Codigo = "": Descripcion = ""
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
Exit Sub
fin:
On Error Resume Next
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
    MsgBox err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Busca Fabrica (" & Opcion & ")"
End Sub

Sub lst_nps()
Dim i As Integer
    If lstops.ListCount <= 0 Then
        Aviso "Debe seleccionar ingresar algunas OP's", 1
        Exit Sub
    End If
     
    sNPs = ""
    For i = 0 To lstops.ListCount - 1
        lstops.ListIndex = i
        sNPs = sNPs & lstops.Text
        If i <> lstops.ListCount - 1 Then
            sNPs = sNPs & ","
        End If
    Next
End Sub


Private Sub TxtCod_OrdPro_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
        If IsNumeric(TxtCod_OrdPro.Text) And Len(RTrim(TxtCod_OrdPro.Text)) > 0 Then
            TxtCod_OrdPro.Text = LPad(TxtCod_OrdPro, 5, "0")
        End If

        If Not ExisteCampo("cod_ordpro", "es_ordpro", Trim(TxtCod_OrdPro.Text), cCONNECT) Then
            Aviso "Np Inválida o Inexistente ", 2
            SelectionText TxtCod_OrdPro
            Exit Sub
        Else
            lstops.AddItem TxtCod_OrdPro
            TxtCod_OrdPro.Text = ""
            TxtCod_OrdPro.SetFocus
        End If
End If
'Dim rstAux As ADODB.Recordset
'If KeyAscii = vbKeyReturn Then
'    lblDes_EstPro.Tag = ""
'    lblDes_EstPro = ""
'
'    TxtCod_OrdPro = Format(TxtCod_OrdPro, "00000")
'
'    strSQL = "SELECT a.Cod_Fabrica, a.Cod_OrdPro, a.Cod_EstPro, " & _
'             "b.Des_EstPro " & _
'             "FROM   ES_ORDPRO a, ES_ESTPRO b " & _
'             "WHERE  a.Cod_Fabrica = '" & TxtCod_Fabrica & "' " & _
'             "AND    a.Cod_OrdPro = '" & TxtCod_OrdPro & "' " & _
'             "AND    a.Cod_EstPro = b.Cod_EstPro "
'
'    Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
'    With rstAux
'    If .RecordCount > 0 Then
'        lblDes_EstPro.Tag = !Cod_EstPro
'        lblDes_EstPro = !Des_EstPro
'        FunctButt1.SetFocus
'    End If
'    .Close
'    End With
'    Set rstAux = Nothing
'    KeyAscii = 0
'End If
End Sub




Public Sub Buscar()
On Error GoTo Err_Buscar

Dim sCod_OrdPro As String

If Check1.Value = 1 Then

'strSQL = "EXEC Costos_Muestra_Despachos_Exportaciones_Ano_Mes_CARLOSV  null,null,'" & txtCod_ClaPurOrd & "','" & IIf(chkSoloAbiertos.Value = 1, "S", "N") & "','" & Trim(TxtCod_OrdPro) & "'"
strSQL = "EXEC Costos_Muestra_Despachos_Exportaciones_Ano_Mes_CARLOSV  null,null,'" & txtCod_ClaPurOrd & "','" & IIf(chkSoloAbiertos.Value = 1, "S", "N") & "','" & Trim(sNPs) & "'"

Else

'strSQL = "EXEC Costos_Muestra_Despachos_Exportaciones_Ano_Mes_CARLOSV  '" & Me.Txt_año & "','" & Me.txt_Mes & "','" & txtCod_ClaPurOrd & "','" & IIf(chkSoloAbiertos.Value = 1, "S", "N") & "','" & Trim(TxtCod_OrdPro) & "'"
strSQL = "EXEC Costos_Muestra_Despachos_Exportaciones_Ano_Mes_CARLOSV  '" & Me.Txt_año & "','" & Me.txt_Mes & "','" & txtCod_ClaPurOrd & "','" & IIf(chkSoloAbiertos.Value = 1, "S", "N") & "','" & Trim(sNPs) & "'"

End If

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)


GridEX1.FrozenColumns = 4
'GridEX1.Columns("Calidad").Width = 400


GridEX1.ColumnHeaderHeight = 500

GridEX1.Columns("Sel").ColumnType = jgexCheckBox
GridEX1.Columns("Sel").Visible = True
GridEX1.Columns("Sel").EditType = jgexEditCheckBox
GridEX1.Columns("Sel").Width = 400

GridEX1.Columns("Cod_Cliente").Width = 0
GridEX1.Columns("Cod_Cliente").EditType = jgexEditNone

GridEX1.Columns("Nom_Cliente").Caption = "Nombre Cliente"
GridEX1.Columns("Nom_Cliente").Width = 1500
GridEX1.Columns("Nom_Cliente").EditType = jgexEditNone


GridEX1.Columns("Nom_Temcli").Caption = "Temporada Cliente"
GridEX1.Columns("Nom_Temcli").Width = 1000
GridEX1.Columns("Nom_Temcli").EditType = jgexEditNone

GridEX1.Columns("PO").Width = 600
GridEX1.Columns("PO").EditType = jgexEditNone


GridEX1.Columns("Lote").Width = 400
GridEX1.Columns("Lote").EditType = jgexEditNone

GridEX1.Columns("OP").Width = 600
GridEX1.Columns("OP").EditType = jgexEditNone

GridEX1.Columns("Estilo_Cliente").Caption = "Estilo Cliente"
GridEX1.Columns("Estilo_Cliente").Width = 800
GridEX1.Columns("Estilo_Cliente").EditType = jgexEditNone



GridEX1.Columns("Pdas_Requeridas").Caption = "Requeridas"
GridEX1.Columns("Pdas_Requeridas").Width = 1000
GridEX1.Columns("Pdas_Requeridas").EditType = jgexEditNone

GridEX1.Columns("Pdas_Despachadas_Totales").Caption = "Despachos Totales"
GridEX1.Columns("Pdas_Despachadas_Totales").Width = 1000
GridEX1.Columns("Pdas_Despachadas_Totales").EditType = jgexEditNone


GridEX1.Columns("Despachos_Anteriores").Caption = "Despachos Anteriores"
GridEX1.Columns("Despachos_Anteriores").Width = 1000
GridEX1.Columns("Despachos_Anteriores").EditType = jgexEditNone


GridEX1.Columns("Pdas_Despachadas_Mes").Caption = "Despachos Mes"
GridEX1.Columns("Pdas_Despachadas_Mes").Width = 1000
GridEX1.Columns("Pdas_Despachadas_Mes").EditType = jgexEditNone


GridEX1.Columns("Flg_Status").Caption = "Status"
GridEX1.Columns("Flg_Status").Width = 600
GridEX1.Columns("Flg_Status").EditType = jgexEditNone

GridEX1.Columns("Fec_DespachoReal").Caption = "Fec.Des.Real."
GridEX1.Columns("Fec_DespachoReal").Width = 1100
GridEX1.Columns("Fec_DespachoReal").EditType = jgexEditNone

Exit Sub
Err_Buscar:
    MsgBox err.Description, vbCritical + vbOKOnly, "Stock Pre Saldos"
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPRIMIR"
            Reporte
        Case "ABRIRPOESTILO"
                If GridEX1.RowCount = 0 Then Exit Sub
                For i = 1 To GridEX1.ADORecordset.RecordCount
                    GridEX1.Row = i
                    If GridEX1.Value(GridEX1.Columns("Sel").Index) = -1 Then
                        'MsgBox (GridEX1.Value(GridEX1.Columns("Sel").Index))
                        cont = cont + 1
                        SALVAR_DATOS ("1")
                    End If
                Next
                'MsgBox (cont)
                If (cont > 0) Then
                    MsgBox "Abierto(s) con éxito.", vbInformation, "Mensaje"
                Else
                    MsgBox "Debe Seleccionar Registro(s).", vbInformation, "Mensaje"
                End If
                Buscar
        Case "CERRARPOESTILO"
                If GridEX1.RowCount = 0 Then Exit Sub
                For i = 1 To GridEX1.ADORecordset.RecordCount
                    GridEX1.Row = i
                    If GridEX1.Value(GridEX1.Columns("Sel").Index) = -1 Then
                        'MsgBox (GridEX1.Value(GridEX1.Columns("Sel").Index))
                        cont = cont + 1
                        SALVAR_DATOS ("2")
                    End If
                Next
                'MsgBox (cont)
                If (cont > 0) Then
                    MsgBox "Cerrado(s) con éxito.", vbInformation, "Mensaje"
                Else
                    MsgBox "Debe Seleccionar Registro(s).", vbInformation, "Mensaje"
                End If
                Buscar
        Case "OPCANMES"
                Call REPORTE_OPS_CANCELADAS
        Case "IMPOCI"
                Call ReportePOcierre
        Case "SALIR"
          Unload Me
        Case "NODESPACHO"
            If GridEX1.RowCount = 0 Then Exit Sub
                With frmPioPorAnoMesCierreCausasNoDespacho
                .txtCodCliente = GridEX1.Value(GridEX1.Columns("Cod_Cliente").Index)
                .txtCliente = GridEX1.Value(GridEX1.Columns("Nom_Cliente").Index)
                .txtPO = GridEX1.Value(GridEX1.Columns("PO").Index)
                .txtEstilo = GridEX1.Value(GridEX1.Columns("Estilo_Cliente").Index)
                .txtLote = GridEX1.Value(GridEX1.Columns("Lote").Index)
                .CARGA_GRID
                .CARGA_DATOS
                .Show 1
            End With
        
        Case "DESPACHOTARDIO"
            If GridEX1.RowCount = 0 Then Exit Sub
                With frmPioPorAnoMesCierreCausasDespachoTardio
                .txtCodCliente = GridEX1.Value(GridEX1.Columns("Cod_Cliente").Index)
                .txtCliente = GridEX1.Value(GridEX1.Columns("Nom_Cliente").Index)
                .txtPO = GridEX1.Value(GridEX1.Columns("PO").Index)
                .txtEstilo = GridEX1.Value(GridEX1.Columns("Estilo_Cliente").Index)
                .txtLote = GridEX1.Value(GridEX1.Columns("Lote").Index)
                .CARGA_GRID
                .CARGA_DATOS
                .Show 1
            End With
    End Select
End Sub

Private Sub Txt_año_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        SendKeys "{TAB}"
        SelectionText Me.txt_Mes
    End If
End Sub


Private Sub txt_mes_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        txt_Mes = Format(txt_Mes, "00")
        SendKeys "{TAB}"
    End If
End Sub


Sub Reporte()

Dim Rs As New ADODB.Recordset
Dim oo As Object
Dim sEmpresa As String

On Error GoTo ErrorImpresion
    sEmpresa = DevuelveCampo("SELECT DES_EMPRESA FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptPoporAnoMesCierre.XLT"
    
    oo.Visible = True
    oo.Run "REPORTE", GridEX1.ADORecordset, Me.Txt_año, Me.txt_Mes, sEmpresa
    oo.Visible = True
    Set oo = Nothing
    Screen.MousePointer = vbNormal

    
Exit Sub
Resume
ErrorImpresion:
    Set oo = Nothing
    Set Rs = Nothing
    Screen.MousePointer = vbNormal
    MsgBox "Hubo error en la impresion del Reporte " & err.Description, vbCritical, "Impresion"
End Sub

Sub ReportePOcierre()
Dim Rs As New ADODB.Recordset
Dim oo As Object
Dim sEmpresa As String

On Error GoTo ErrorImpresion
    sEmpresa = DevuelveCampo("SELECT DES_EMPRESA FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptPOCierre.XLT"
    
    oo.Visible = True
    oo.Run "REPORTE", GridEX1.ADORecordset, Me.Txt_año, Me.txt_Mes, sEmpresa, cCONNECT
    oo.Visible = True
    Set oo = Nothing
    Screen.MousePointer = vbNormal
    
Exit Sub
Resume
ErrorImpresion:
    Set oo = Nothing
    Set Rs = Nothing
    Screen.MousePointer = vbNormal
    MsgBox "Hubo error en la impresion del Reporte " & err.Description, vbCritical, "Impresion"
End Sub

Private Sub chkSeleccionarTodos_Click()
Dim i As Integer
Dim valor As Integer

If Me.chkSeleccionarTodos.Value = 1 Then
    valor = -1
Else
    valor = 0
End If

            For i = 1 To GridEX1.ADORecordset.RecordCount
                GridEX1.Row = i
                GridEX1.Value(GridEX1.Columns("Sel").Index) = valor
            Next
End Sub

Sub SALVAR_DATOS(Opcion As String)
    Dim Con As New ADODB.Connection
    Dim strSQL As String
    
    On Error GoTo Salvar_DatosErr
    Screen.MousePointer = vbHourglass

    Con.ConnectionString = cCONNECT
    Con.CommandTimeout = 0
    Con.Open
    Con.BeginTrans
          strSQL = "TG_ABRE_CIERRA_LOTEST_SEGUN_DESPACHOS '" & _
                    GridEX1.Value(GridEX1.Columns("Cod_Cliente").Index) & "','" & _
                    GridEX1.Value(GridEX1.Columns("Po").Index) & "','" & _
                    GridEX1.Value(GridEX1.Columns("Lote").Index) & "','" & _
                    GridEX1.Value(GridEX1.Columns("Estilo_Cliente").Index) & "','" & _
                    Opcion & "','" & Trim(vusu) & "'"

        ExecuteCommandSQL cCONNECT, strSQL
    Con.CommitTrans
        Screen.MousePointer = vbDefault
    
    
    Exit Sub
Salvar_DatosErr:
    Con.RollbackTrans
    Set Con = Nothing
    Screen.MousePointer = vbDefault
    ErrorHandler err, "Salvar_Datos"
End Sub

Private Sub txtCod_ClaPurOrd_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
    Call Busca_ClaPurOrd(1)
End If
End Sub

Private Sub txtDes_ClaPurOrd_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
    Call Busca_ClaPurOrd(2)
End If
End Sub


Sub Busca_ClaPurOrd(Tipo As Integer)
Dim oTipo As New frmBusqGeneral
Dim Rs As New ADODB.Recordset

Set oTipo.oParent = Me

If Tipo = 1 Then
    oTipo.SQuery = "select Cod_Clapurord as Codigo, Des_ClaPurOrd as Descripcion from tg_clapurord where cod_clapurord like '%" & Trim(txtCod_ClaPurOrd.Text) & "%'"
Else
    oTipo.SQuery = "select Cod_Clapurord as Codigo, Des_ClaPurOrd as Descripcion from tg_clapurord where cod_clapurord like '%" & Trim(txtDes_ClaPurOrd.Text) & "%'"
End If

oTipo.Caption = "Buscar Clase PO"
oTipo.CARGAR_DATOS

oTipo.DGridLista.Columns("Descripcion").Width = 5180
oTipo.DGridLista.Columns("Codigo").Width = 820

If oTipo.DGridLista.RowCount > 1 Then
    oTipo.Show vbModal
Else
    Codigo = oTipo.DGridLista.Value(oTipo.DGridLista.Columns("codigo").Index)
    Descripcion = oTipo.DGridLista.Value(oTipo.DGridLista.Columns("Descripcion").Index)
End If

If Trim(Codigo) <> "" Then
    txtCod_ClaPurOrd.Text = Codigo
    txtDes_ClaPurOrd.Text = Descripcion
    Codigo = "": Descripcion = ""
    Me.FunctButt1.SetFocus
End If
Unload oTipo
Set oTipo = Nothing
Set Rs = Nothing
End Sub


Private Sub REPORTE_OPS_CANCELADAS()
    On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
    Dim strSQL As String
    
    strSQL = "EXEC Planeamiento_Muestra_Ops_Canceladas_Ano_Mes '" & Txt_año & "', '" & txt_Mes & "'"
    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
        Exit Sub
    End If
    
    Dim oo As Object
    Dim sRutaLogo As String, sTitulo As String
    
    Set oo = CreateObject("excel.application")
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    oo.Workbooks.Open vRuta & "\rptOPcanceladasEnElMes.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", sRutaLogo, oRs, Txt_año, txt_Mes
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

