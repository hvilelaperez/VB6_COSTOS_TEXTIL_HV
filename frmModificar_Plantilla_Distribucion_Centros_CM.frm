VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmModificar_Plantilla_Distribucion_Centros_CM 
   Caption         =   "Modificar Plantilla Distribucion Centros Costos Manufactura"
   ClientHeight    =   7515
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5715
   LinkTopic       =   "Form1"
   ScaleHeight     =   7515
   ScaleWidth      =   5715
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Caption         =   "Datos"
      Height          =   6495
      Left            =   240
      TabIndex        =   0
      Top             =   120
      Width           =   5175
      Begin VB.Frame Frame3 
         Caption         =   "Porcentajes de Distribucion Aseguramiento"
         Height          =   2415
         Left            =   360
         TabIndex        =   11
         Top             =   3840
         Width           =   4455
         Begin VB.TextBox txtTotal2 
            Height          =   285
            Left            =   2760
            TabIndex        =   22
            Top             =   1920
            Width           =   1335
         End
         Begin VB.TextBox txtCorte_PDA 
            Height          =   285
            Left            =   2760
            TabIndex        =   14
            Top             =   330
            Width           =   1335
         End
         Begin VB.TextBox txtCostura_PDA 
            Height          =   285
            Left            =   2760
            TabIndex        =   13
            Top             =   810
            Width           =   1335
         End
         Begin VB.TextBox txtAcabado_PDA 
            Height          =   285
            Left            =   2760
            TabIndex        =   12
            Top             =   1290
            Width           =   1335
         End
         Begin VB.Label Label11 
            Caption         =   "-----------------------------------------------------------------------------------------"
            Height          =   255
            Left            =   120
            TabIndex        =   24
            Top             =   1560
            Width           =   3975
         End
         Begin VB.Label Label10 
            Caption         =   "Total :"
            Height          =   255
            Left            =   120
            TabIndex        =   23
            Top             =   1920
            Width           =   1335
         End
         Begin VB.Label Label8 
            Caption         =   "Corte :"
            Height          =   255
            Left            =   120
            TabIndex        =   17
            Top             =   360
            Width           =   855
         End
         Begin VB.Label Label6 
            Caption         =   "Acabado :"
            Height          =   255
            Left            =   120
            TabIndex        =   16
            Top             =   1320
            Width           =   855
         End
         Begin VB.Label Label5 
            Caption         =   "Costura :"
            Height          =   255
            Left            =   120
            TabIndex        =   15
            Top             =   840
            Width           =   855
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Porcentajes de Distribucion"
         Height          =   2895
         Left            =   360
         TabIndex        =   2
         Top             =   840
         Width           =   4455
         Begin VB.TextBox txtTotal1 
            Height          =   285
            Left            =   2760
            TabIndex        =   19
            Top             =   2400
            Width           =   1335
         End
         Begin VB.TextBox txtAseguramiento_PD 
            Height          =   285
            Left            =   2760
            TabIndex        =   10
            Top             =   1770
            Width           =   1335
         End
         Begin VB.TextBox txtAcabado_PD 
            Height          =   285
            Left            =   2760
            TabIndex        =   9
            Top             =   1290
            Width           =   1335
         End
         Begin VB.TextBox txtCostura_PD 
            Height          =   285
            Left            =   2760
            TabIndex        =   8
            Top             =   810
            Width           =   1335
         End
         Begin VB.TextBox txtCorte_PD 
            Height          =   285
            Left            =   2760
            TabIndex        =   7
            Top             =   330
            Width           =   1335
         End
         Begin VB.Label Label9 
            Caption         =   "-----------------------------------------------------------------------------------------"
            Height          =   255
            Left            =   120
            TabIndex        =   21
            Top             =   2040
            Width           =   3975
         End
         Begin VB.Label Label7 
            Caption         =   "Total :"
            Height          =   255
            Left            =   120
            TabIndex        =   20
            Top             =   2400
            Width           =   1335
         End
         Begin VB.Label Label4 
            Caption         =   "Costura :"
            Height          =   255
            Left            =   120
            TabIndex        =   6
            Top             =   840
            Width           =   855
         End
         Begin VB.Label Label3 
            Caption         =   "Acabado :"
            Height          =   255
            Left            =   120
            TabIndex        =   5
            Top             =   1320
            Width           =   855
         End
         Begin VB.Label Label2 
            Caption         =   "Aseguramiento :"
            Height          =   255
            Left            =   120
            TabIndex        =   4
            Top             =   1800
            Width           =   1335
         End
         Begin VB.Label Label1 
            Caption         =   "Corte :"
            Height          =   255
            Left            =   120
            TabIndex        =   3
            Top             =   360
            Width           =   855
         End
      End
      Begin VB.CheckBox chkIndirectoDistribuible 
         Alignment       =   1  'Right Justify
         Caption         =   "Indirecto Distribuible"
         Height          =   495
         Left            =   360
         TabIndex        =   1
         Top             =   240
         Width           =   2175
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1650
      TabIndex        =   18
      Top             =   6840
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmModificar_Plantilla_Distribucion_Centros_CM.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmModificar_Plantilla_Distribucion_Centros_CM"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public strSql As String
Public oParent As Object
Public sIndirecto_Distribuible As String
Public sCod_fabrica As String
Public sCod_Cencost As String
Public sSufijo_Contable As String
Public sTotal1 As Double
Public stotal2 As Double

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
    
        Case "ACEPTAR"
        
            MODIFICAR
        
        Case "CANCELAR"
        
            Unload Me
    
    End Select
End Sub

Private Sub MODIFICAR()
On Error GoTo ERR_MODIFICAR

    If Trim(txtCorte_PD.Text) = "" Then MsgBox ("No puede estar vacío Corte"): txtCorte_PD.SetFocus: Exit Sub
    If Trim(txtCostura_PD.Text) = "" Then MsgBox ("No puede estar vacío Costura"): txtCostura_PD.SetFocus: Exit Sub
    If Trim(txtAcabado_PD.Text) = "" Then MsgBox ("No puede estar vacío Acabado"): txtAcabado_PD.SetFocus: Exit Sub
    If Trim(txtAseguramiento_PD.Text) = "" Then MsgBox ("No puede estar vacío Aseguramiento"): txtAseguramiento_PD.SetFocus: Exit Sub
    If Trim(txtCorte_PDA.Text) = "" Then MsgBox ("No puede estar vacío Corte"): txtCorte_PDA.SetFocus: Exit Sub
    If Trim(txtCostura_PDA.Text) = "" Then MsgBox ("No puede estar vacío Costura"): txtCostura_PDA.SetFocus: Exit Sub
    If Trim(txtAcabado_PDA.Text) = "" Then MsgBox ("No puede estar vacío Acabado"): txtAcabado_PDA.SetFocus: Exit Sub

    strSql = "EXEC costos_actualiza_rh_centros_costos_datos_relacionados '" & sCod_fabrica & "','" & sCod_Cencost & "','" & IIf(chkIndirectoDistribuible.Value = 1, "S", "N") & "','" & txtCorte_PD.Text & "','" & txtCostura_PD.Text & "','" & txtAcabado_PD.Text & "','" & txtAseguramiento_PD.Text & "','" & txtCorte_PDA.Text & "','" & txtCostura_PDA.Text & "','" & txtAcabado_PDA.Text & "','" & sSufijo_Contable & "'"
    
    ExecuteSQL cCONNECT, strSql
            
    MsgBox "Se modificó correctamente"
    
    oParent.Buscar
    
    Unload Me

Exit Sub
ERR_MODIFICAR:
    MsgBox err.Description
End Sub

Private Sub txtCorte_PD_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        
        sTotal1 = Val(txtTotal1.Text)
        
        sTotal1 = Val(txtCorte_PD.Text) + Val(txtCostura_PD.Text) + Val(txtAcabado_PD.Text) + Val(txtAseguramiento_PD.Text)
    
        txtTotal1.Text = sTotal1
        
        txtCostura_PD.SetFocus
    Else
        Call SoloNumeros(txtCorte_PD, KeyAscii, True, 2, 4)
    End If
End Sub

Private Sub txtCostura_PD_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        
        sTotal1 = Val(txtTotal1.Text)
        
        sTotal1 = Val(txtCorte_PD.Text) + Val(txtCostura_PD.Text) + Val(txtAcabado_PD.Text) + Val(txtAseguramiento_PD.Text)
    
        txtTotal1.Text = sTotal1
        
        txtAcabado_PD.SetFocus
    Else
        Call SoloNumeros(txtCostura_PD, KeyAscii, True, 2, 4)
    End If
End Sub

Private Sub txtAcabado_PD_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        
        sTotal1 = Val(txtTotal1.Text)
        
        sTotal1 = Val(txtCorte_PD.Text) + Val(txtCostura_PD.Text) + Val(txtAcabado_PD.Text) + Val(txtAseguramiento_PD.Text)
    
        txtTotal1.Text = sTotal1
        
        txtAseguramiento_PD.SetFocus
    Else
        Call SoloNumeros(txtAcabado_PD, KeyAscii, True, 2, 4)
    End If
End Sub

Private Sub txtAseguramiento_PD_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        
        sTotal1 = Val(txtTotal1.Text)
        
        sTotal1 = Val(txtCorte_PD.Text) + Val(txtCostura_PD.Text) + Val(txtAcabado_PD.Text) + Val(txtAseguramiento_PD.Text)
    
        txtTotal1.Text = sTotal1
        
        txtCorte_PDA.SetFocus
    Else
        Call SoloNumeros(txtAseguramiento_PD, KeyAscii, True, 2, 4)
    End If
End Sub

Private Sub txtCorte_PDA_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        
        stotal2 = Val(txtTotal2.Text)
        
        stotal2 = Val(txtCorte_PDA.Text) + Val(txtCostura_PDA.Text) + Val(txtAcabado_PDA.Text)
    
        txtTotal2.Text = stotal2
        
        txtCostura_PDA.SetFocus
    Else
        Call SoloNumeros(txtCorte_PDA, KeyAscii, True, 2, 4)
    End If
End Sub

Private Sub txtCostura_PDA_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        
        stotal2 = Val(txtTotal2.Text)
        
        stotal2 = Val(txtCorte_PDA.Text) + Val(txtCostura_PDA.Text) + Val(txtAcabado_PDA.Text)
    
        txtTotal2.Text = stotal2
        
        txtAcabado_PDA.SetFocus
    Else
        Call SoloNumeros(txtCostura_PDA, KeyAscii, True, 2, 4)
    End If
End Sub

Private Sub txtAcabado_PDA_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        
        stotal2 = Val(txtTotal2.Text)
        
        stotal2 = Val(txtCorte_PDA.Text) + Val(txtCostura_PDA.Text) + Val(txtAcabado_PDA.Text)
    
        txtTotal2.Text = stotal2
        
        FunctButt1.SetFocus
    Else
        Call SoloNumeros(txtAcabado_PDA, KeyAscii, True, 2, 4)
    End If
End Sub
