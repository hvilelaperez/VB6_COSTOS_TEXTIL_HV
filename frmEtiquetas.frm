VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmEtiquetas 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Impresion  de Etiquetas"
   ClientHeight    =   3600
   ClientLeft      =   6480
   ClientTop       =   2940
   ClientWidth     =   3240
   Icon            =   "frmEtiquetas.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   3600
   ScaleWidth      =   3240
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   2775
      Left            =   120
      TabIndex        =   7
      Top             =   0
      Width           =   2895
      Begin VB.TextBox txtDesHilos 
         BackColor       =   &H80000004&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Small Fonts"
            Size            =   6
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   645
         Left            =   1200
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         TabIndex        =   13
         Top             =   600
         Width           =   1575
      End
      Begin MSComCtl2.DTPicker dtpFecha 
         Height          =   285
         Left            =   1200
         TabIndex        =   6
         Top             =   1275
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   503
         _Version        =   393216
         Format          =   57409537
         CurrentDate     =   38225
      End
      Begin VB.TextBox txtCodHilado 
         Height          =   285
         Left            =   1200
         MaxLength       =   10
         TabIndex        =   0
         Top             =   195
         Width           =   1335
      End
      Begin VB.TextBox txtTurno 
         Height          =   285
         Left            =   1200
         MaxLength       =   14
         TabIndex        =   1
         Top             =   1635
         Width           =   1335
      End
      Begin VB.TextBox txtTorsion 
         Height          =   285
         Left            =   1200
         MaxLength       =   3
         TabIndex        =   2
         Top             =   1995
         Width           =   615
      End
      Begin VB.TextBox txtCantidad 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1200
         MaxLength       =   4
         TabIndex        =   3
         Top             =   2355
         Width           =   855
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Cod Hilado"
         Height          =   195
         Left            =   240
         TabIndex        =   14
         Top             =   645
         Width           =   780
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Cod Hilado"
         Height          =   195
         Left            =   240
         TabIndex        =   12
         Top             =   240
         Width           =   780
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Fecha"
         Height          =   195
         Left            =   240
         TabIndex        =   11
         Top             =   1320
         Width           =   450
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Maq. Tur."
         Height          =   195
         Left            =   240
         TabIndex        =   10
         Top             =   1680
         Width           =   690
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Tipo"
         Height          =   195
         Left            =   240
         TabIndex        =   9
         Top             =   2040
         Width           =   315
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Cantidad"
         Height          =   195
         Left            =   240
         TabIndex        =   8
         Top             =   2400
         Width           =   630
      End
   End
   Begin VB.CommandButton cmdSalir 
      Cancel          =   -1  'True
      Caption         =   "&Salir"
      CausesValidation=   0   'False
      Height          =   375
      Left            =   1800
      TabIndex        =   5
      Top             =   3000
      Width           =   975
   End
   Begin VB.CommandButton cmdEtiqueta 
      Caption         =   "&Imprimir"
      Height          =   375
      Left            =   480
      TabIndex        =   4
      Top             =   3000
      Width           =   975
   End
End
Attribute VB_Name = "frmEtiquetas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo As String, Descripcion As String

Private Sub Command1_Click()
Dim oo As Object, lvRuta As String, lvDesEtiqueta As String, lvLinea3 As String

On Error GoTo DprDepurar

  If Val(txtCantidad) = 0 Then
    MsgBox "Tiene que Ingresar una Cantidad", vbInformation, "Error"
    txtCantidad.SetFocus
    Exit Sub
  End If

  Set oo = CreateObject("excel.application")
  With oo
    lvRuta = App.Path & "\Etiqueta.xlt"
    lvLinea3 = CInt(Left(Mid(txtCodHilado, 2, 4), 3)) & "/" & Right(Mid(txtCodHilado, 2, 4), 1) & txtTorsion & Left(txtCodHilado, 1) & Mid(txtCodHilado, 6, 1)
    lvDesEtiqueta = Space(CInt((lvEspacio - Len(txtCodHilado)) / 2)) & txtCodHilado & Space(lvEspacio - (CInt((lvEspacio - Len(txtCodHilado)) / 2) + Len(txtCodHilado))) & Space(CInt((lvEspacio - Len(dtpFecha)) / 2)) & dtpFecha & Space(lvEspacio - (CInt((lvEspacio - Len(dtpFecha)) / 2) + Len(dtpFecha))) & Space(CInt((lvEspacio - Len(lvLinea3)) / 2)) & lvLinea3 & Space(lvEspacio - (CInt((lvEspacio - Len(lvLinea3)) / 2) + Len(lvLinea3))) & Space(CInt((lvEspacio - Len(txtTurno)) / 2)) & txtTurno & Space(lvEspacio - (CInt((lvEspacio - Len(txtTurno)) / 2) + Len(txtTurno)))
    .Workbooks.Open lvRuta
    .DisplayAlerts = False
    .Visible = False
    oo.Run "Reporte", lvDesEtiqueta, CInt(txtCantidad)
    Screen.MousePointer = vbNormal
  End With
  oo.Workbooks.Close
  Set oo = Nothing
Exit Sub

DprDepurar:
    MsgBox err.Description, vbInformation, "ERROR"
End Sub

Sub Plin(ByVal Text)
If IsNull(Text) Then
       Text = ""
    End If
    Print #1, Text
    iLin = iLin + 1
End Sub
Private Sub cmdEtiqueta_Click()

Dim oPrint As clsPrintFile, lvEspacio As Integer, lvConEtiquetas As Integer
Dim lvLinea As String, lvLinea1 As String, lvLinea2 As String, lvLinea3 As String, lvLinea4 As String

lvLinea1 = ""
lvLinea2 = ""
lvLinea3 = ""
lvLinea4 = ""

txtCodHilado = Trim(txtCodHilado)
txtTurno = Trim(txtTurno)
'lvLinea = CInt(Left(Mid(txtCodHilado, 2, 4), 3)) & "/" & Right(Mid(txtCodHilado, 2, 4), 1) & txtTorsion & Mid(txtCodHilado, 7, 1) & Mid(txtCodHilado, 6, 1)
lvLinea = CInt(Left(Mid(txtCodHilado, 2, 4), 3)) & "/" & Right(Mid(txtCodHilado, 2, 4), 1) & txtTorsion

lvEspacio = CInt(IIf(GetSetting("PRODUCCION", "ESPACIOS", "NRO") = "", 0, GetSetting("PRODUCCION", "ESPACIOS", "NRO")))

If lvEspacio = 0 Then
   lvEspacio = CInt(InputBox("Ingrese Nro de Espacios", "Etiquetas"))
   SaveSetting "PRODUCCION", "ESPACIOS", "NRO", lvEspacio
End If

Open "c:\Etiquetas.txt" For Output As #1
lvConEtiquetas = 0
For i = 1 To CInt(txtCantidad)
  
  lvLinea1 = lvLinea1 + Space(CInt((lvEspacio - Len(txtCodHilado)) / 2)) & txtCodHilado & Space(lvEspacio - (CInt((lvEspacio - Len(txtCodHilado)) / 2) + Len(txtCodHilado)))
  lvLinea2 = lvLinea2 + Space(CInt((lvEspacio - Len(dtpFecha)) / 2)) & dtpFecha & Space(lvEspacio - (CInt((lvEspacio - Len(dtpFecha)) / 2) + Len(dtpFecha)))
  lvLinea3 = lvLinea3 + Space(CInt((lvEspacio - Len(lvLinea)) / 2)) & lvLinea & Space(lvEspacio - (CInt((lvEspacio - Len(lvLinea)) / 2) + Len(lvLinea)))
  lvLinea4 = lvLinea4 + Space(CInt((lvEspacio - Len(txtTurno)) / 2)) & txtTurno & Space(lvEspacio - (CInt((lvEspacio - Len(txtTurno)) / 2) + Len(txtTurno)))

  If (i Mod 6) = 0 And i <> 1 Then
    Plin lvLinea1
    Plin lvLinea2
    Plin lvLinea3
    Plin lvLinea4
    
    lvConEtiquetas = lvConEtiquetas + 1
    
    If (lvConEtiquetas Mod 2) <> 0 Then Plin ""
    
    lvLinea1 = ""
    lvLinea2 = ""
    lvLinea3 = ""
    lvLinea4 = ""

  End If
  
Next i

If lvLinea1 <> "" Then
    Plin lvLinea1
    Plin lvLinea2
    Plin lvLinea3
    Plin lvLinea4
End If

Close #1
Set oPrint = New clsPrintFile
oPrint.SendPrint "c:\Etiquetas.txt"

Set oPrint = Nothing

End Sub

Private Sub cmdSalir_Click()
Unload Me
End Sub

Private Sub dtpFecha_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub Form_Activate()
dtpFecha = Date
End Sub

Private Sub Form_Load()
'cCONNECT = "Provider=sqloledb;Server=hialpesa4;Database=HIALPESA;Integrated Security=SSPI;"
'cSEGURIDAD = "Provider=sqloledb;Server=hialpesa4;Database=SEGURIDAD;Integrated Security=SSPI;"
'
'vusu = "sistemas"
'vper = "0001"
'vemp = "01"
'
'vRuta = App.Path
'iLanguage = CInt(GetSetting("Visuales", "Settings", "Language", "1"))

lvRuta = GetSetting("ALMACEN", "BASEDATOS", "SqlServer")
End Sub

Private Sub txtTurno_GotFocus()
  SendKeys "{Home}+{End}"
End Sub

Private Sub txtTurno_KeyPress(KeyAscii As Integer)
  KeyAscii = Asc(UCase(Chr(KeyAscii)))
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtCantidad_Change()
  If txtCantidad = "" Then txtCantidad = 0
End Sub

Private Sub txtCantidad_GotFocus()
  SendKeys "{Home}+{End}"
End Sub

Private Sub txtCantidad_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{TAB}"

If KeyAscii >= 48 And KeyAscii <= 57 _
    Or KeyAscii = 8 Or KeyAscii = 13 Then Else KeyAscii = 0
End Sub

Private Sub txtCodHilado_GotFocus()
  SendKeys "{Home}+{End}"
End Sub

Private Sub txtCodHilado_KeyPress(KeyAscii As Integer)
  KeyAscii = Asc(UCase(Chr(KeyAscii)))
  If KeyAscii = vbKeyReturn Then BUSCAHILADO
End Sub

Sub BUSCAHILADO()

On Error GoTo Fin

Dim rstAux As ADODB.Recordset
    strSQL = "SELECT Cod_Hilado as Codigo,Descripcion from hi_hilados where cod_hilado like '%" & Trim(txtCodHilado) & "%'"
    txtCodHilado = ""
    txtDesHilos = ""
    
    With frmBusqGeneralOpcionHilos
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        Codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            txtCodHilado = Trim(rstAux!Codigo)
            txtDesHilos = Trim(rstAux!Descripcion)
            SendKeys "{TAB}"
        Else
            SendKeys "{TAB}"
        End If
        
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
Exit Sub
Fin:
On Error Resume Next
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
    MsgBox err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Búsqueda de Descuento (" & Opcion & ")"
End Sub

Private Sub txtTorsion_KeyPress(KeyAscii As Integer)
  KeyAscii = Asc(UCase(Chr(KeyAscii)))
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

