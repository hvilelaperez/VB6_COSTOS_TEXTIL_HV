VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form Frm_DetCosMinConf 
   Caption         =   "Detalle Mantenimiento Costos Minutos Confección"
   ClientHeight    =   3045
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   7290
   LinkTopic       =   "Form1"
   ScaleHeight     =   3045
   ScaleWidth      =   7290
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   2295
      Left            =   120
      TabIndex        =   7
      Top             =   0
      Width           =   7095
      Begin VB.TextBox txtCod 
         Height          =   285
         Left            =   2520
         MaxLength       =   3
         TabIndex        =   0
         Top             =   360
         Width           =   510
      End
      Begin VB.TextBox txtacabados 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   3120
         TabIndex        =   4
         Text            =   "0"
         Top             =   1440
         Width           =   975
      End
      Begin VB.TextBox txtaseguramiento 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   3120
         TabIndex        =   5
         Text            =   "0"
         Top             =   1800
         Width           =   975
      End
      Begin VB.TextBox txtcorte 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   3120
         TabIndex        =   2
         Text            =   "0"
         Top             =   720
         Width           =   975
      End
      Begin VB.TextBox txtcostura 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   3120
         TabIndex        =   3
         Text            =   "0"
         Top             =   1080
         Width           =   975
      End
      Begin VB.TextBox txtDes 
         Height          =   285
         Left            =   3120
         TabIndex        =   1
         Top             =   360
         Width           =   3735
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Costo Minuto Acabados Dolares :"
         Height          =   195
         Left            =   240
         TabIndex        =   12
         Top             =   1440
         Width           =   2370
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Costo Minuto Aseguramiento Dolares :"
         Height          =   195
         Left            =   240
         TabIndex        =   11
         Top             =   1800
         Width           =   2700
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Costo Minuto Corte Dolares  :"
         Height          =   195
         Left            =   240
         TabIndex        =   10
         Top             =   720
         Width           =   2070
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Costo Minuto Costura Dolares :"
         Height          =   195
         Left            =   240
         TabIndex        =   9
         Top             =   1080
         Width           =   2190
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Dificultad de Muestra :"
         Height          =   195
         Left            =   240
         TabIndex        =   8
         Top             =   360
         Width           =   1590
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2415
      TabIndex        =   6
      Top             =   2400
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"Frm_DetCosMinConf.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "Frm_DetCosMinConf"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public SACCION As String, lvAno As String, lvMes As String, lvNew As Boolean
Public Codigo As String, strSql As String
Public Descripcion As String


Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case Is = "ACEPTAR"

    If txtCod = "" Then
      MsgBox "INGRESE UN CODIGO", vbInformation, "AVISO"
      txtCod.SetFocus
      Exit Sub
    End If
    
    If txtDes = "" Then
      MsgBox "INGRESE UNA DESCRIPCION", vbInformation, "AVISO"
      txtDes.SetFocus
      Exit Sub
    End If
    
    GUARDAR
    Unload Me
    
Case Is = "CANCELAR"
    Unload Me
End Select
End Sub


Private Sub GUARDAR()
On Error GoTo hand
  Dim lvSql As String

    lvSql = "Costos_Minutos_Confeccion '" & SACCION & "','" & Trim(txtCod.Text) & "','" & Trim(txtDes.Text) & "'," & IIf(txtcorte = "", 0, txtcorte) & "," & IIf(txtcostura = "", 0, txtcostura) & "," & IIf(txtacabados = "", 0, txtacabados) & "," & IIf(txtaseguramiento = "", 0, txtaseguramiento)

  ExecuteCommandSQL cCONNECT, lvSql
  Exit Sub
hand:
MsgBox err.Description, vbCritical, "Mensaje del Sistema"
End Sub

Private Sub txtacabados_GotFocus()
SelectionText txtacabados
End Sub

Private Sub txtaseguramiento_GotFocus()
SelectionText txtaseguramiento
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

Public Sub BUSCAPROCESO(Opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    strSql = " SELECT RTRIM(Cod_Tipo_Prendas_Costo) as 'Codigo' , RTRIM(Descripcion) AS 'Descripción' FROM Costos_Tipo_Prendas_Costos_Dificultad "
    Me.txtCod = Trim(txtCod)
    Me.txtDes = Trim(txtDes)
    'sField = txtCod_Modulo
    Select Case Opcion
    Case 1: strSql = strSql & " where Cod_Tipo_Prendas_Costo   like '%" & Trim(txtCod.Text) & "%'  "
    Case 2: strSql = strSql & " where Descripcion  like '%" & Trim(txtDes.Text) & "%' "
    Case 3:
        strSql = " SELECT RTRIM(Descripcion) AS 'Descripción' FROM Costos_Tipo_Prendas_Costos_Dificultad  where Cod_Tipo_Prendas_Costo='" & Trim(Me.txtCod) & "'"
        Me.txtDes = Trim(DevuelveCampo(strSql, cCONNECT))
        If Me.txtDes <> "" Then
            Me.txtcorte.SetFocus
            SelectionText Me.txtcorte
            Exit Sub
        End If
    End Select
    
    
    txtCod = ""
    txtDes = ""
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSql
        .Cargar_Datos
        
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
            txtcorte.SetFocus
            SelectionText Me.txtcorte
        End If
        
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
    
End Sub

Private Sub txtcorte_GotFocus()
SelectionText txtcorte
End Sub

Private Sub txtcorte_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then txtcostura.SetFocus
 ' Call SoloNumeros(txtcorte, KeyAscii, True, 3, 6)

End Sub

Private Sub txtcostura_GotFocus()
SelectionText txtcostura
End Sub

Private Sub txtcostura_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then txtacabados.SetFocus
 ' Call SoloNumeros(txtcostura, KeyAscii, True, 3, 6)

End Sub

Private Sub txtacabados_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then txtaseguramiento.SetFocus
 ' Call SoloNumeros(txtacabados, KeyAscii, True, 3, 6)

End Sub

Private Sub txtaseguramiento_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then FunctButt1.SetFocus
'  Call SoloNumeros(txtaseguramiento, KeyAscii, True, 3, 6)

End Sub

Private Sub txtDes_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then txtcorte.SetFocus

End Sub
