VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmAdiccionaDetalleProceso 
   Caption         =   "Concepto Ano Mes Proceso"
   ClientHeight    =   2250
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4170
   LinkTopic       =   "Form1"
   ScaleHeight     =   2250
   ScaleWidth      =   4170
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   1455
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   3975
      Begin VB.TextBox txtSoles 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1800
         TabIndex        =   3
         Text            =   "0"
         Top             =   600
         Width           =   975
      End
      Begin VB.TextBox txtDolares 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1800
         TabIndex        =   4
         Text            =   "0"
         Top             =   960
         Width           =   975
      End
      Begin VB.TextBox txtCod 
         Height          =   285
         Left            =   1200
         MaxLength       =   3
         TabIndex        =   1
         Top             =   240
         Width           =   510
      End
      Begin VB.TextBox txtDes 
         Height          =   285
         Left            =   1680
         TabIndex        =   2
         Top             =   240
         Width           =   1815
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Importe Soles  :"
         Height          =   195
         Left            =   240
         TabIndex        =   8
         Top             =   600
         Width           =   1095
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Importe Dolares :"
         Height          =   195
         Left            =   240
         TabIndex        =   7
         Top             =   960
         Width           =   1200
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Proceso"
         Height          =   195
         Left            =   240
         TabIndex        =   6
         Top             =   240
         Width           =   585
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   840
      TabIndex        =   5
      Top             =   1680
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmAdiccionaDetalleProceso.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmAdiccionaDetalleProceso"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSql As String

Public CodAreaCostos As String
Public Ano As String
Public Mes As String
Public CodConcepto As String
Public Codigo As String
Public Descripcion As String
Public sopcion As String




Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "ACEPTAR"
        Salvar_Datos
        Unload Me
    Case "CANCELAR"
        Unload Me
End Select
End Sub

Private Sub txtCod_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
      If Trim(txtCod.Text) <> "" Then
          BUSCAPROCESO (3)
      Else
          BUSCAPROCESO (1)
      End If
  End If
End Sub

Private Sub txtDes_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
      If Trim(txtCod.Text) <> "" Then
          BUSCAPROCESO (3)
      Else
          BUSCAPROCESO (2)
      End If
  End If
End Sub

Public Sub BUSCAPROCESO(oPCION As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    strSql = " SELECT RTRIM(Cod_Proceso_Tinto) as 'Codigo' , RTRIM(Descripcion) AS 'Descripción' FROM TI_PROCESOS_TINTORERIA WHERE "
    Me.txtCod = Trim(txtCod)
    Me.txtDes = Trim(txtDes)
    'sField = txtCod_Modulo
    Select Case oPCION
    Case 1: strSql = strSql & " Cod_Proceso_Tinto   like '%" & Trim(txtCod.Text) & "%'  "
    Case 2: strSql = strSql & " Descripcion  like '%" & Trim(txtDes.Text) & "%' "
    Case 3:
        strSql = " SELECT RTRIM(Descripcion) AS 'Descripción' FROM TI_PROCESOS_TINTORERIA  where Cod_Proceso_Tinto='" & Trim(Me.txtCod) & "'"
        Me.txtDes = Trim(DevuelveCampo(strSql, cCONNECT))
        If Me.txtDes <> "" Then
            Me.txtSoles.SetFocus
            SelectionText Me.txtSoles
            Exit Sub
        End If
    End Select
    
    
    txtCod = ""
    txtDes = ""
    With frmBusqGeneral
        Set .oparent = Me
        .sQuery = strSql
        .CARGAR_DATOS
        
        Codigo = ""
        Descripcion = ""
        
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .DGridLista.RowCount = 1 Then
            Codigo = .DGridLista.Value(.DGridLista.Columns("CODIGO").Index)
            Descripcion = .DGridLista.Value(.DGridLista.Columns("DESCRIPCIóN").Index)
        End If
        
        If Codigo <> "" Then
            txtCod = RTrim(Codigo)
            txtDes = RTrim(Descripcion)
            txtSoles.SetFocus
            SelectionText Me.txtSoles
        End If
        
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
    
End Sub

Private Sub txtDolares_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        Me.FunctButt1.SetFocus
  Else
    Call SoloNumeros(txtDolares, KeyAscii, True, 2, 11)
  End If
End Sub

Private Sub txtSoles_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        txtDolares.SetFocus
        SelectionText txtDolares
  Else
        Call SoloNumeros(txtSoles, KeyAscii, True, 2, 11)
  End If
End Sub



Sub Salvar_Datos()
    Dim Con As New ADODB.Connection

    On Error GoTo Salvar_DatosErr
    
    Screen.MousePointer = vbHourglass

    Con.ConnectionString = cCONNECT
    Con.CommandTimeout = 10000
    Con.Open

        Con.BeginTrans
''''''''''''''''''''

        strSql = "EXEC COSTOS_UP_MAN_Costos_Conceptos_Areas_Mes_Proceso_Tinto '" & _
        sopcion & "','" & _
        Me.CodAreaCostos & "','" & _
        Me.Ano & "','" & _
        Me.Mes & "','" & _
        Me.CodConcepto & "','" & _
        Me.txtCod & "','" & _
        Me.txtSoles & "','" & _
        Me.txtDolares & "'"

        ExecuteCommandSQL cCONNECT, strSql

        Con.CommitTrans


        Screen.MousePointer = vbDefault
        MsgBox "Los datos fueron procesados con éxito.", vbInformation, "Mensaje"
        
    Exit Sub
Salvar_DatosErr:
    Con.RollbackTrans
    Set Con = Nothing
    Screen.MousePointer = vbDefault
    
    ErrorHandler err, "Salvar_Datos"
End Sub

Public Sub UbicarPrimerText()
    If sopcion = "U" Then
        Me.txtCod.Enabled = False
        Me.txtDes.Enabled = False
        Me.txtCod.BackColor = &H80000013
        Me.txtDes.BackColor = &H80000013
        SelectionText Me.txtSoles
    End If
End Sub

