VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{71ED96E1-5967-46DB-BB10-BD36D6EC1412}#1.0#0"; "mantenimientos.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmManAnoMesProcesoHilado 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Proceso Hilado por Ano-Mes"
   ClientHeight    =   5595
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7800
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5595
   ScaleWidth      =   7800
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdBuscar 
      Caption         =   "&Buscar"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   6690
      TabIndex        =   10
      Top             =   60
      Width           =   1095
   End
   Begin Mantenimientos.MantFunc MantFunc1 
      Height          =   540
      Left            =   4200
      TabIndex        =   0
      Top             =   5010
      Width           =   3570
      _ExtentX        =   6297
      _ExtentY        =   953
      Custom          =   $"frmManAnoMesProcesoHilado.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
   End
   Begin GridEX20.GridEX GridReg 
      Height          =   3525
      Left            =   0
      TabIndex        =   1
      Top             =   420
      Width           =   7785
      _ExtentX        =   13732
      _ExtentY        =   6218
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      RecordNavigator =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      TabKeyBehavior  =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      BackColorBkg    =   -2147483624
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "frmManAnoMesProcesoHilado.frx":01A6
      Column(2)       =   "frmManAnoMesProcesoHilado.frx":026E
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmManAnoMesProcesoHilado.frx":0312
      FormatStyle(2)  =   "frmManAnoMesProcesoHilado.frx":044A
      FormatStyle(3)  =   "frmManAnoMesProcesoHilado.frx":04FA
      FormatStyle(4)  =   "frmManAnoMesProcesoHilado.frx":05AE
      FormatStyle(5)  =   "frmManAnoMesProcesoHilado.frx":0686
      FormatStyle(6)  =   "frmManAnoMesProcesoHilado.frx":073E
      ImageCount      =   0
      PrinterProperties=   "frmManAnoMesProcesoHilado.frx":081E
   End
   Begin VB.Frame famDatos 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   1035
      Left            =   0
      TabIndex        =   2
      Top             =   3930
      Width           =   7785
      Begin VB.TextBox txtDesPH 
         Height          =   315
         Left            =   2100
         MaxLength       =   50
         TabIndex        =   5
         Top             =   240
         Width           =   5535
      End
      Begin VB.TextBox txtCodPH 
         Height          =   315
         Left            =   1380
         MaxLength       =   4
         TabIndex        =   4
         Top             =   240
         Width           =   705
      End
      Begin VB.TextBox txtPOrcentaje 
         Height          =   315
         Left            =   1380
         MaxLength       =   3
         TabIndex        =   3
         Top             =   570
         Width           =   705
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Proceso - Hilado"
         Height          =   195
         Left            =   150
         TabIndex        =   7
         Top             =   300
         Width           =   1170
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Porcentaje [%]"
         Height          =   210
         Left            =   180
         TabIndex        =   6
         Top             =   615
         Width           =   1050
      End
   End
   Begin MSComCtl2.DTPicker dtpAnoMes 
      Height          =   315
      Left            =   1050
      TabIndex        =   9
      Top             =   60
      Width           =   2055
      _ExtentX        =   3625
      _ExtentY        =   556
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      CustomFormat    =   "yyyy - MMMM"
      Format          =   56229891
      CurrentDate     =   39890
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   90
      Top             =   5040
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Ano - Mes"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   60
      TabIndex        =   8
      Top             =   120
      Width           =   960
   End
End
Attribute VB_Name = "frmManAnoMesProcesoHilado"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public CODIGO As String, DESCRIPCION As String
Private strSql As String
Private sTipo As String

Private iPos As Integer

Private Sub Form_Load()
    dtpAnoMes = Date
    cmdBuscar_Click
    HabilitaMant Me.MantFunc1, "ADICIONAR/MODIFICAR/ELIMINAR"
End Sub

Private Sub cmdBuscar_Click()
    On Error Resume Next
    Dim sAno As String
    Dim sMes As String
    
    sAno = CStr(Year(dtpAnoMes.Value))
    sMes = Right("00" & CStr(Month(dtpAnoMes.Value)), 2)
    strSql = "EXEC HI_MUESTRA_ANO_MES_PROCESO_HILADO '" & sAno & "', '" & sMes & "'"
    Set GridReg.ADORecordset = CargarRecordSetDesconectado(strSql, cCONNECT)
    If GridReg.RowCount > 0 Then
        GridReg.Row = 1
        'GridReg.SetFocus
    End If
End Sub

Private Sub GridReg_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
    txtCodPH = GridReg.Value(GridReg.Columns("COD_PH").Index)
    txtDesPH = GridReg.Value(GridReg.Columns("DES_PH").Index)
    txtPOrcentaje = GridReg.Value(GridReg.Columns("POrC").Index)
    HabilitaMant Me.MantFunc1, "ADICIONAR/MODIFICAR/ELIMINAR"
End Sub

Private Sub txtCodPH_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Call BuscaPH(1)
End Sub

Private Sub txtDesMP_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Call BuscaPH(2)
End Sub

Private Sub txtPOrcentaje_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Call MantFunc1.SetFocus
End Sub


Private Sub MantFunc1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ADICIONAR"
            sTipo = "I"
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
            Limpiar
            famDatos.Enabled = True
            txtCodPH.Enabled = True
            txtDesPH.Enabled = True
            txtCodPH.SetFocus
        Case "MODIFICAR"
            If GridReg.RowCount = 0 Then Exit Sub
            sTipo = "U"
            famDatos.Enabled = True
            txtCodPH.Enabled = False
            txtDesPH.Enabled = False
            txtPOrcentaje.SetFocus
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
        Case "ELIMINAR"
            If GridReg.RowCount = 0 Then Exit Sub
            If MsgBox("Desea eliminar el registro indicado......", vbQuestion + vbYesNo) = vbNo Then Exit Sub
            sTipo = "D"
            GrabarDatos
            cmdBuscar_Click
            HabilitaMant Me.MantFunc1, "ADICIONAR/ELIMINAR"
        Case "GRABAR"
                HabilitaMant Me.MantFunc1, "ADICIONAR/ELIMINAR"
                famDatos.Enabled = False
                GrabarDatos
                cmdBuscar_Click
                sTipo = ""
                
                Call GridReg.Find(GridReg.Columns("COD_PH").Index, jgexEqual, txtCodPH)
                If iPos = 1 Then
                   HabilitaMant Me.MantFunc1, "ADICIONAR/MODIFICAR/ELIMINAR"
                   txtCodPH = GridReg.Value(GridReg.Columns("COD_PH").Index)
                   txtDesPH = GridReg.Value(GridReg.Columns("DES_PH").Index)
                   txtPOrcentaje = GridReg.Value(GridReg.Columns("PORC").Index)
                   sTipo = "E"
                   iPos = 0
                End If
                
        Case "DESHACER"
            HabilitaMant Me.MantFunc1, "ADICIONAR/MODIFICAR/ELIMINAR"
            famDatos.Enabled = False
            cmdBuscar_Click
        Case "SALIR"
            Unload Me
    End Select
End Sub


'*************************************************************************************************************************************************
Private Sub BuscaPH(Opcion As Integer)
    Dim sField As String, iRows As Long
    Dim rstAux As ADODB.Recordset

    Select Case Opcion
        Case 1: strSql = "SELECT Cod_Proceso_Hilado, descripcion FROM Hi_Proceso_Hilado where Cod_Proceso_Hilado like '%" & txtCodPH & "%' ORDER BY Cod_Proceso_Hilado"
    End Select
    
    txtCodPH = "": txtDesPH = ""
    With frmBusqGeneral3
        Set .oParent = Me
        .sQuery = strSql
        .Caption = "Seleccionar Materia Prima"
        .Cargar_Datos
        CODIGO = "": DESCRIPCION = ""
        
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .DGridLista.RowCount = 1 Then
            CODIGO = .DGridLista.Value(.DGridLista.Columns("Cod_Proceso_Hilado").Index)
            DESCRIPCION = .DGridLista.Value(.DGridLista.Columns("descripcion").Index)
        End If
        
        If CODIGO <> "" Then
            txtCodPH = RTrim(CODIGO)
            txtDesPH = RTrim(DESCRIPCION)
        End If
    End With
    txtPOrcentaje.SetFocus
    Unload frmBusqGeneral3
    Set frmBusqGeneral3 = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub

Private Sub Limpiar()
    txtCodPH = Empty: txtDesPH = Empty: txtPOrcentaje = Empty
End Sub

Private Sub GrabarDatos()
    On Error GoTo SALTO_ERROR
    
    If Len(Trim(txtCodPH.Text)) = 0 Then
        MsgBox "Debe indicar el proceso.....", vbExclamation
        Exit Sub
    End If
    Dim sAno As String
    Dim sMes As String
    
    sAno = CStr(Year(dtpAnoMes.Value))
    sMes = Right("00" & CStr(Month(dtpAnoMes.Value)), 2)
    
    strSql = "EXEC UP_MAN_ANO_MES_PROCESO_HILADO_MERMA '" & sTipo & "', '" & sAno & "', '" & sMes & "', '" & txtCodPH.Text & "', " & CStr(Val(txtPOrcentaje.Text))
    ExecuteCommandSQL cCONNECT, strSql
    Exit Sub
    
SALTO_ERROR:
    ErrorHandler err, "GrabarDatos"
    HabilitaMant Me.MantFunc1, "ADICIONAR/ELIMINAR"
    Limpiar
End Sub

