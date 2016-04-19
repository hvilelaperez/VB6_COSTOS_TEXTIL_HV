VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{71ED96E1-5967-46DB-BB10-BD36D6EC1412}#1.0#0"; "mantenimientos.ocx"
Begin VB.Form frmMantCentros_Costos_Porc 
   Caption         =   "Mantenimiento Centro de Costos - Porcentaje"
   ClientHeight    =   7755
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7665
   LinkTopic       =   "Form1"
   ScaleHeight     =   7755
   ScaleWidth      =   7665
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraLista 
      Caption         =   "Lista"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3525
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   7560
      Begin GridEX20.GridEX gexLista 
         Height          =   3135
         Left            =   120
         TabIndex        =   6
         Top             =   240
         Width           =   7335
         _ExtentX        =   12938
         _ExtentY        =   5530
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmMantCentros_Costos_Porc.frx":0000
         FormatStyle(2)  =   "frmMantCentros_Costos_Porc.frx":0138
         FormatStyle(3)  =   "frmMantCentros_Costos_Porc.frx":01E8
         FormatStyle(4)  =   "frmMantCentros_Costos_Porc.frx":029C
         FormatStyle(5)  =   "frmMantCentros_Costos_Porc.frx":0374
         FormatStyle(6)  =   "frmMantCentros_Costos_Porc.frx":042C
         FormatStyle(7)  =   "frmMantCentros_Costos_Porc.frx":050C
         ImageCount      =   0
         PrinterProperties=   "frmMantCentros_Costos_Porc.frx":052C
      End
   End
   Begin VB.Frame fraDatos 
      Caption         =   "Datos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3480
      Left            =   0
      TabIndex        =   0
      Top             =   3600
      Width           =   7545
      Begin VB.Frame Frame2 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000B&
         Caption         =   "Porc.Disribucion A/F/P"
         ForeColor       =   &H80000008&
         Height          =   2175
         Left            =   3120
         TabIndex        =   17
         Top             =   1080
         Width           =   2415
         Begin VB.TextBox txtadministracion 
            Height          =   285
            Left            =   1440
            MaxLength       =   3
            TabIndex        =   20
            Top             =   360
            Width           =   735
         End
         Begin VB.TextBox txtventas 
            Height          =   285
            Left            =   1440
            MaxLength       =   3
            TabIndex        =   19
            Top             =   720
            Width           =   735
         End
         Begin VB.TextBox txtproduccion 
            Height          =   285
            Left            =   1440
            MaxLength       =   3
            TabIndex        =   18
            Top             =   1080
            Width           =   735
         End
         Begin VB.Label Label10 
            Caption         =   "Administracion"
            Height          =   255
            Left            =   240
            TabIndex        =   23
            Top             =   360
            Width           =   1095
         End
         Begin VB.Label Label9 
            Caption         =   "Ventas"
            Height          =   255
            Left            =   240
            TabIndex        =   22
            Top             =   750
            Width           =   855
         End
         Begin VB.Label Label8 
            Caption         =   "Produccion"
            Height          =   255
            Left            =   240
            TabIndex        =   21
            Top             =   1110
            Width           =   855
         End
      End
      Begin VB.Frame Frame1 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000B&
         Caption         =   "Porc.Disribucion Manufactura"
         ForeColor       =   &H80000008&
         Height          =   2175
         Left            =   240
         TabIndex        =   8
         Top             =   1080
         Width           =   2535
         Begin VB.TextBox txtacabado 
            Height          =   285
            Left            =   1200
            MaxLength       =   3
            TabIndex        =   24
            Top             =   1080
            Width           =   735
         End
         Begin VB.TextBox txtservicios 
            Height          =   285
            Left            =   1200
            MaxLength       =   3
            TabIndex        =   15
            Top             =   1800
            Width           =   735
         End
         Begin VB.TextBox txtcalidad 
            Height          =   285
            Left            =   1200
            MaxLength       =   3
            TabIndex        =   13
            Top             =   1440
            Width           =   735
         End
         Begin VB.TextBox txtcostura 
            Height          =   285
            Left            =   1200
            MaxLength       =   3
            TabIndex        =   11
            Top             =   720
            Width           =   735
         End
         Begin VB.TextBox txtcorte 
            Height          =   285
            Left            =   1200
            MaxLength       =   3
            TabIndex        =   9
            Top             =   360
            Width           =   735
         End
         Begin VB.Label Label11 
            Caption         =   "Acabado"
            Height          =   255
            Left            =   240
            TabIndex        =   25
            Top             =   1110
            Width           =   855
         End
         Begin VB.Label Label6 
            Caption         =   "Servicios"
            Height          =   255
            Left            =   240
            TabIndex        =   16
            Top             =   1830
            Width           =   855
         End
         Begin VB.Label Label5 
            Caption         =   "Calidad"
            Height          =   255
            Left            =   240
            TabIndex        =   14
            Top             =   1470
            Width           =   855
         End
         Begin VB.Label Label4 
            Caption         =   "Costura"
            Height          =   255
            Left            =   240
            TabIndex        =   12
            Top             =   750
            Width           =   855
         End
         Begin VB.Label Label3 
            Caption         =   "Corte"
            Height          =   255
            Left            =   240
            TabIndex        =   10
            Top             =   390
            Width           =   855
         End
      End
      Begin VB.TextBox txtCodigo 
         Height          =   285
         Left            =   1800
         TabIndex        =   1
         Top             =   240
         Width           =   945
      End
      Begin VB.TextBox txtDescripcion 
         Height          =   285
         Left            =   1800
         TabIndex        =   2
         Top             =   600
         Width           =   3735
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Descripcion: "
         Height          =   195
         Left            =   195
         TabIndex        =   4
         Top             =   690
         Width           =   930
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Código:"
         Height          =   195
         Left            =   180
         TabIndex        =   3
         Top             =   315
         Width           =   540
      End
   End
   Begin Mantenimientos.MantFunc MantFunc1 
      Height          =   660
      Left            =   2160
      TabIndex        =   7
      Top             =   7200
      Width           =   3570
      _ExtentX        =   6297
      _ExtentY        =   953
      Custom          =   $"frmMantCentros_Costos_Porc.frx":0704
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   120
      Top             =   8040
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmMantCentros_Costos_Porc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String
Dim sTipo As String

Public Codigo As String, Descripcion As String
Public i As Long

Public Sub HABILITA_DATOS()
    ' If sTipo <> "U" Then
      txtCodigo.Enabled = False
      txtDescripcion.Enabled = True
      Me.txtcorte.Enabled = True
      Me.txtcostura.Enabled = True
      Me.txtacabado.Enabled = True
      Me.txtcalidad.Enabled = True
      Me.txtservicios.Enabled = True
      Me.txtadministracion.Enabled = True
      Me.txtventas.Enabled = True
      Me.txtproduccion.Enabled = True
      If sTipo = "I" Then
      txtCodigo.Enabled = True
      End If
      
      
      'End If
 End Sub

Public Sub INHABILITA_DATOS()
      txtCodigo.Enabled = False
      txtDescripcion.Enabled = False
      Me.txtcorte.Enabled = False
      Me.txtcostura.Enabled = False
      Me.txtacabado.Enabled = False
      Me.txtcalidad.Enabled = False
      Me.txtservicios.Enabled = False
      Me.txtadministracion.Enabled = False
      Me.txtventas.Enabled = False
      Me.txtproduccion.Enabled = False
End Sub

Sub CARGA_GRID()
    
    strSQL = "EXEC rh_muestra_centros_costos "
    
    Set gexLista.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
   SetGeneralGridEX gexLista, 0, 1
    
     Call CONFIGURAR_GRID
    
    If gexLista.RowCount > 0 Then
        gexLista.Enabled = True
    Else
        gexLista.Enabled = False
    End If
End Sub

Public Sub CARGA_DATOS()
    If Me.gexLista.RowCount > 0 Then
        Me.txtCodigo.Text = Trim(gexLista.Value(gexLista.Columns("Cod_CenCost").Index))
        Me.txtDescripcion.Text = Trim(gexLista.Value(gexLista.Columns("Descripcion").Index))
        Me.txtcorte.Text = Trim(gexLista.Value(gexLista.Columns("Porcentaje_Dist_Costos_Corte").Index))
        Me.txtcostura.Text = Trim(gexLista.Value(gexLista.Columns("Porcentaje_Dist_Costos_Costura").Index))
        Me.txtacabado.Text = Trim(gexLista.Value(gexLista.Columns("Porcentaje_Dist_Costos_Acabado").Index))
        Me.txtcalidad.Text = Trim(gexLista.Value(gexLista.Columns("Porcentaje_dist_Costos_Calidad").Index))
        Me.txtservicios.Text = Trim(gexLista.Value(gexLista.Columns("Porcentaje_Dist_Costos_Servicios").Index))
        Me.txtadministracion.Text = Trim(gexLista.Value(gexLista.Columns("Porcentaje_Dist_CF_Administracion").Index))
        Me.txtventas.Text = Trim(gexLista.Value(gexLista.Columns("Porcentaje_Dist_CF_Comercial").Index))
        Me.txtproduccion.Text = Trim(gexLista.Value(gexLista.Columns("Porcentaje_Dist_CF_Produccion").Index))
    Else
        Call LIMPIA_DATOS
    End If
End Sub

Public Sub LIMPIA_DATOS()
     txtCodigo.Text = ""
      txtDescripcion.Text = ""
      Me.txtcorte.Text = ""
      Me.txtcostura.Text = ""
      Me.txtacabado.Text = ""
      Me.txtcalidad.Text = ""
      Me.txtservicios.Text = ""
      Me.txtadministracion.Text = ""
      Me.txtventas.Text = ""
      Me.txtproduccion.Text = ""
End Sub

Public Function VALIDA_DATOS() As Boolean
    VALIDA_DATOS = True
    
    'If Me.txtDes_Almacen = "" Then
    'End If
End Function

Sub SALVAR_DATOS()
    Dim Con As New ADODB.Connection
    Dim rs As New ADODB.Recordset
    On Error GoTo Salvar_DatosErr
    Dim strSQL As String
    
    Con.ConnectionString = cCONNECT
    Con.Open
    
        Con.BeginTrans

        strSQL = "EXEC rh_up_man_centros_costos '" & _
        sTipo & "','" & _
        Me.txtCodigo & "','" & _
        Me.txtDescripcion.Text & "','" & txtcorte.Text & "','" & txtcostura.Text & "','" & txtcalidad.Text & "','" & txtacabado.Text & "','" & txtservicios.Text & "','" & txtadministracion.Text & "','" & txtventas.Text & "','" & txtproduccion.Text & "'"
        Con.Execute strSQL
        Con.CommitTrans
        
        
        
    Exit Sub
Salvar_DatosErr:
    Con.RollbackTrans
    Set Con = Nothing
    ErrorHandler err, "Salvar_Datos"
End Sub

Sub ELIMINAR_DATOS()
 Dim Con As New ADODB.Connection
    On Error GoTo Eliminar_DatosErr
   
    Con.ConnectionString = cCONNECT
    Con.Open
    Con.BeginTrans
       
       strSQL = "EXEC rh_up_man_centros_costos '" & _
        sTipo & "','" & _
        Me.txtCodigo & "','" & _
        Me.txtDescripcion.Text & "','" & txtcorte.Text & "','" & txtcostura.Text & "','" & txtcalidad.Text & "','" & txtacabado.Text & "','" & txtservicios.Text & "','" & txtadministracion.Text & "','" & txtventas.Text & "','" & txtproduccion.Text & "'"
        
       Con.Execute strSQL
       Con.CommitTrans
      
Exit Sub
Eliminar_DatosErr:
    Con.RollbackTrans
    Set Con = Nothing
    ErrorHandler err, "Eliminar_Datos"

End Sub

Private Sub Form_Load()
    CARGA_GRID
    Call INHABILITA_DATOS
End Sub

Private Sub gexLista_Click()
i = gexLista.Row
End Sub

Private Sub gexLista_KeyDown(KeyCode As Integer, Shift As Integer)
i = gexLista.Row
End Sub

Private Sub gexLista_KeyUp(KeyCode As Integer, Shift As Integer)
i = gexLista.Row
End Sub

Private Sub gexLista_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
    Call Me.CARGA_DATOS
End Sub

Private Sub MantFunc1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Dim eliminar As Integer
    Dim vRow As Long

    Select Case ActionName
        Case "ADICIONAR"
            sTipo = "I"
            Call LIMPIA_DATOS
            Call HABILITA_DATOS
            Me.txtCodigo.SetFocus
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
        Case "MODIFICAR"
            sTipo = "U"
            Call HABILITA_DATOS
            txtDescripcion.SetFocus
            'Me.txtDescripcion.SetFocus
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
        Case "ELIMINAR"
            eliminar = MsgBox("¿Esta usted seguro de eliminar el registro seleccionado?", vbInformation + vbYesNo, "Mensaje")
            If eliminar = vbYes Then
                sTipo = "D"
                If VALIDA_DATOS Then
                    Call ELIMINAR_DATOS
                    Call CARGA_GRID
                    sTipo = ""
                End If
            End If
        Case "GRABAR"
            If VALIDA_DATOS Then
                Call SALVAR_DATOS
                Call CARGA_GRID
                gexLista.RowSelected(i) = True
                Call INHABILITA_DATOS
                HabilitaMant Me.MantFunc1, "ADICIONAR/MODIFICAR/ELIMINAR"
                sTipo = ""
            End If
        Case "DESHACER"
            Call LIMPIA_DATOS
            Call CARGA_DATOS
            Call INHABILITA_DATOS
            HabilitaMant Me.MantFunc1, "ADICIONAR/MODIFICAR/ELIMINAR"
            sTipo = ""
         Case "SALIR"
            Unload Me
    End Select

End Sub

Public Sub CONFIGURAR_GRID()
    Me.gexLista.Columns("Cod_CenCost").Caption = "Codigo"
    Me.gexLista.Columns("Descripcion").Width = 3000
    'Me.gexLista.Columns("Cod_Mat_Prima").Visible = False
End Sub

Private Sub txtacabado_GotFocus()
SelectionText txtacabado
End Sub

Private Sub txtacabado_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
txtcalidad.SetFocus
Else
SoloNumeros txtacabado, KeyAscii, False
End If
End Sub



Private Sub txtadministracion_GotFocus()
SelectionText txtadministracion
End Sub

Private Sub txtadministracion_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
txtventas.SetFocus
Else
SoloNumeros txtadministracion, KeyAscii, False
End If

End Sub

Private Sub txtcalidad_GotFocus()
SelectionText txtcalidad
End Sub

Private Sub txtcalidad_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
txtservicios.SetFocus
Else

SoloNumeros txtcalidad, KeyAscii, False
End If
End Sub



Private Sub txtCodigo_GotFocus()
SelectionText txtCodigo
End Sub

Private Sub txtCodigo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
txtDescripcion.SetFocus
End If
End Sub

Private Sub txtcorte_GotFocus()
SelectionText txtcorte
End Sub

Private Sub txtcorte_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
txtcostura.SetFocus
Else
SoloNumeros txtcorte, KeyAscii, False
End If

End Sub


Private Sub txtcostura_GotFocus()
SelectionText txtcostura
End Sub

Private Sub txtcostura_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
txtacabado.SetFocus
Else
SoloNumeros txtcostura, KeyAscii, False
End If
End Sub


Private Sub txtDescripcion_GotFocus()
SelectionText txtDescripcion
End Sub

Private Sub txtDescripcion_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
txtcorte.SetFocus
End If
End Sub

Private Sub txtproduccion_GotFocus()
SelectionText txtproduccion
End Sub

Private Sub txtproduccion_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
MantFunc1.SetFocus
Else
SoloNumeros txtproduccion, KeyAscii, False
End If
End Sub

Private Sub txtservicios_GotFocus()
SelectionText txtservicios
End Sub

Private Sub txtservicios_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
txtadministracion.SetFocus
Else
SoloNumeros txtservicios, KeyAscii, False
End If

End Sub

Private Sub txtventas_GotFocus()
SelectionText txtventas
End Sub

Private Sub txtventas_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
txtproduccion.SetFocus
Else
SoloNumeros txtventas, KeyAscii, False
End If
End Sub
