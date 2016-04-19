VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form FrmAdicionarPorcenjateMermaProduccion 
   Caption         =   "Adicionar - Modificar"
   ClientHeight    =   2955
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6285
   LinkTopic       =   "Form1"
   ScaleHeight     =   2955
   ScaleWidth      =   6285
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   2055
      Left            =   240
      TabIndex        =   6
      Top             =   120
      Width           =   5775
      Begin VB.TextBox txtPorInterno 
         Height          =   285
         Left            =   3840
         MaxLength       =   12
         TabIndex        =   4
         Top             =   1320
         Width           =   1005
      End
      Begin VB.TextBox txtPorServicio 
         Height          =   285
         Left            =   3840
         MaxLength       =   12
         TabIndex        =   3
         Top             =   840
         Width           =   1005
      End
      Begin VB.TextBox txtAnio 
         Height          =   300
         Left            =   1440
         MaxLength       =   4
         TabIndex        =   1
         Top             =   840
         Width           =   930
      End
      Begin VB.TextBox txtDesHilado 
         Height          =   285
         Left            =   2400
         MaxLength       =   50
         TabIndex        =   7
         Top             =   360
         Width           =   2520
      End
      Begin VB.TextBox txtCodHilado 
         Height          =   285
         Left            =   1440
         MaxLength       =   1
         TabIndex        =   0
         Top             =   360
         Width           =   720
      End
      Begin VB.TextBox txtMes 
         Height          =   300
         Left            =   1440
         MaxLength       =   2
         TabIndex        =   2
         Top             =   1320
         Width           =   930
      End
      Begin VB.Label Label3 
         Caption         =   "Porcentaje Interno : "
         Height          =   495
         Left            =   2760
         TabIndex        =   12
         Top             =   1320
         Width           =   795
      End
      Begin VB.Label Label2 
         Caption         =   "Porcentaje Servicio : "
         Height          =   615
         Left            =   2760
         TabIndex        =   11
         Top             =   840
         Width           =   915
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Mes :"
         Height          =   195
         Left            =   600
         TabIndex        =   10
         Top             =   1320
         Width           =   390
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Año:"
         Height          =   195
         Left            =   600
         TabIndex        =   9
         Top             =   915
         Width           =   330
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Proceso :"
         Height          =   195
         Left            =   600
         TabIndex        =   8
         Top             =   405
         Width           =   675
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1800
      TabIndex        =   5
      Top             =   2280
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmAdicionarProcenjateMermaProduccion.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "FrmAdicionarPorcenjateMermaProduccion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Codigo As String, Descripcion As String
Public opcion As String
Public anio As String
Public mes As String



Sub cargarMes()
If anio <> "" And mes <> "" Then
    txtAnio.Text = anio
    txtMes.Text = mes
Else
    txtAnio.Text = Format(Date, "yyyy")
    txtMes.Text = Format(Date, "MM")
End If
End Sub





Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "GRABAR"
Dim valor As String
If txtPorServicio.Text = "" Then
MsgBox "Ingrese el Porcentaje Servicio ", vbExclamation, "mensaje"
Exit Sub
End If

If txtPorInterno.Text = "" Then
MsgBox "Ingrese el Porcentaje Interno ", vbExclamation, "mensaje"
Exit Sub
End If

 valor = MsgBox("¿Esta usted seguro de realizar la transaccion?", vbInformation + vbYesNo, "Mensaje")
     If valor = vbYes Then
        grabar
        Unload Me
     End If
     
Case "SALIR"
    Unload Me
End Select
End Sub



Sub grabar()
On Error GoTo lblError
 VB.Screen.MousePointer = vbHourglass
    Dim rs As New ADODB.Recordset
    Dim strSql As String
    Dim valor As String
    Screen.MousePointer = vbHourglass
    
                
    
    If opcion = "adicionar" Then
   
        strSql = "EXEC HI_UP_MAN_PORCENTAJE_MERMA_PRODUCCION_PROCESO 'I','" & txtAnio.Text & "','" & txtMes.Text & "','" & txtCodHilado.Text & "'," & CDbl(txtPorServicio.Text) & "," & CDbl(txtPorInterno.Text) & ",'" & vusu & "'"


    ElseIf opcion = "modificar" Then
    
   
        strSql = "EXEC HI_UP_MAN_PORCENTAJE_MERMA_PRODUCCION_PROCESO 'U','" & txtAnio.Text & "','" & txtMes.Text & "','" & txtCodHilado.Text & "'," & CDbl(txtPorServicio.Text) & "," & CDbl(txtPorInterno.Text) & ",'" & vusu & "'"

   End If
    
    ExecuteSQL cCONNECT, strSql

    
    Screen.MousePointer = vbDefault
        MsgBox "Los datos fueron procesados con éxito.", vbInformation, "Mensaje"
Exit Sub
lblError:
    VB.Screen.MousePointer = 0
    MsgBox err.Description, vbCritical, "Mensaje del Sistema"
End Sub


Private Sub txtAnio_GotFocus()
SelectionText txtAnio
End Sub

Private Sub txtAnio_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
SoloNumeros txtAnio, KeyAscii
txtMes.SetFocus
End If
End Sub

Private Sub txtCodHilado_GotFocus()
SelectionText txtCodHilado
End Sub

Private Sub txtCodHilado_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    buscaProcesoHilado
    txtAnio.SetFocus
End If
End Sub


Private Sub buscaProcesoHilado()
On Error GoTo Fin
Dim rstAux As ADODB.Recordset
Dim strSql As String
    strSql = "SELECT cod_proceso_hilado, descripcion FROM hi_proceso_hilado "
    txtCodHilado = Trim(txtCodHilado)
    txtDesHilado = Trim(txtDesHilado)
  

    With frmBusqGeneral4
        Set .oParent = Me
        .sQuery = strSql
        .Cargar_Datos
        Codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            txtCodHilado = Trim(rstAux!cod_proceso_hilado)
            txtDesHilado = Trim(rstAux!Descripcion)

        End If
        
    End With
    Unload frmBusqGeneral4
    Set frmBusqGeneral4 = Nothing
    rstAux.Close
    Set rstAux = Nothing
Exit Sub
Fin:
On Error Resume Next
    Unload frmBusqGeneral4
    Set frmBusqGeneral4 = Nothing
    rstAux.Close
    Set rstAux = Nothing
    MsgBox err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Búsqueda de Descuento (" & opcion & ")"
End Sub


Private Sub txtDesHilado_GotFocus()
SelectionText txtDesHilado
End Sub

Private Sub txtMes_GotFocus()
SelectionText txtMes
End Sub


Private Sub txtMes_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
txtPorServicio.SetFocus
End If
End Sub


Private Sub txtPorInterno_GotFocus()
SelectionText txtPorInterno
End Sub

Private Sub txtPorInterno_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
SoloNumeros txtPorInterno, KeyAscii, True, 2, 3
FunctButt1.SetFocus
End If
End Sub

Private Sub txtPorServicio_GotFocus()
SelectionText txtPorServicio
End Sub

Private Sub txtPorServicio_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
SoloNumeros txtPorServicio, KeyAscii, True, 2, 3
txtPorInterno.SetFocus
End If
End Sub
