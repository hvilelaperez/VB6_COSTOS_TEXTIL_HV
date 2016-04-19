VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form frmIngresoValorOPGrupo 
   Caption         =   "Ingresos Valorizados por OP - Grupo"
   ClientHeight    =   2745
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   8115
   LinkTopic       =   "Form1"
   ScaleHeight     =   2745
   ScaleWidth      =   8115
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraOP 
      Caption         =   "Por OP"
      Height          =   1335
      Left            =   2520
      TabIndex        =   9
      Top             =   360
      Visible         =   0   'False
      Width           =   4815
      Begin VB.TextBox TxtCod_Fabrica 
         Height          =   285
         Left            =   840
         TabIndex        =   12
         Top             =   360
         Width           =   705
      End
      Begin VB.TextBox TxtNom_Fabrica 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1560
         TabIndex        =   11
         Top             =   360
         Width           =   3000
      End
      Begin VB.TextBox TxtCod_OrdPro 
         Height          =   285
         Left            =   840
         TabIndex        =   10
         Top             =   765
         Width           =   705
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica:"
         Height          =   195
         Left            =   120
         TabIndex        =   15
         Top             =   390
         Width           =   570
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "NP:"
         Height          =   195
         Left            =   120
         TabIndex        =   14
         Top             =   795
         Width           =   270
      End
      Begin VB.Label lblDes_EstPro 
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   1560
         TabIndex        =   13
         Top             =   765
         Width           =   3015
      End
   End
   Begin VB.Frame fraGrupoTextil 
      Caption         =   "Por Grupo Textil"
      Height          =   975
      Left            =   2160
      TabIndex        =   16
      Top             =   600
      Visible         =   0   'False
      Width           =   5655
      Begin VB.TextBox txtDesGrupo 
         Height          =   285
         Left            =   1920
         MaxLength       =   50
         TabIndex        =   18
         Top             =   450
         Width           =   3495
      End
      Begin VB.TextBox txtCodGrupoTex 
         Height          =   285
         Left            =   800
         MaxLength       =   8
         TabIndex        =   17
         Top             =   450
         Width           =   1125
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Grupo:"
         Height          =   195
         Left            =   120
         TabIndex        =   19
         Top             =   480
         Width           =   480
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2760
      TabIndex        =   8
      Top             =   2040
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmIngresoValorOPGrupo.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame fraAnoMes 
      Caption         =   "Por Año - Mes"
      Height          =   975
      Left            =   2520
      TabIndex        =   3
      Top             =   360
      Visible         =   0   'False
      Width           =   4455
      Begin VB.TextBox txtMes 
         Height          =   300
         Left            =   3120
         LinkTimeout     =   2
         TabIndex        =   5
         Top             =   360
         Width           =   750
      End
      Begin VB.TextBox txtAno 
         Height          =   285
         Left            =   975
         TabIndex        =   4
         Top             =   360
         Width           =   690
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Mes:"
         Height          =   195
         Left            =   2310
         TabIndex        =   7
         Top             =   390
         Width           =   345
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Año:"
         Height          =   195
         Left            =   360
         TabIndex        =   6
         Top             =   390
         Width           =   330
      End
   End
   Begin VB.OptionButton optGrupoTextil 
      Caption         =   "Por Grupo Textil:"
      Height          =   375
      Left            =   120
      TabIndex        =   2
      Top             =   1440
      Width           =   1575
   End
   Begin VB.OptionButton optOP 
      Caption         =   "Por OP:"
      Height          =   375
      Left            =   120
      TabIndex        =   1
      Top             =   840
      Width           =   1095
   End
   Begin VB.OptionButton optAnoMes 
      Caption         =   "Por Año - Mes:"
      Height          =   375
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Value           =   -1  'True
      Width           =   1455
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   1560
      Top             =   4200
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmIngresoValorOPGrupo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Codigo As String
Public Descripcion As String
Public strSql As String
Dim rstAux As ADODB.Recordset
Public sOpcion As String

Private Sub Form_Load()
    fraAnoMes.Visible = True
    sOpcion = "1"
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
    
        Case "IMPRIMIR"
        
            Call Reporte
        
        Case "SALIR"
        
            Unload Me
    
    End Select
End Sub

Public Sub Reporte()
On Error GoTo errReporte

Dim oo As Object

    strSql = "costos_muestra_detalle_ingresos_valorizados_op_grupo '" & sOpcion & "','" & Trim(txtAno.Text) & "','" & Trim(txtMes.Text) & "','" & Trim(TxtCod_OrdPro.Text) & "','" & Trim(txtCodGrupoTex.Text) & "'"
    
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\rptIngresosValorizados.XLT"
    oo.Visible = True
    oo.displayalerts = False

    oo.Run "reporte", sOpcion, Trim(txtAno.Text), Trim(txtMes.Text), Trim(TxtCod_OrdPro.Text), Trim(lblDes_EstPro), Trim(txtCodGrupoTex.Text), Trim(txtDesGrupo.Text), strSql, cCONNECT
    Set oo = Nothing

Exit Sub
errReporte:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte " & err.Description, vbCritical, "Impresion"
End Sub

Private Sub optAnoMes_Click()
    fraAnoMes.Visible = True
    fraOP.Visible = False
    fraGrupoTextil.Visible = False
    
    txtAno.Text = ""
    txtMes.Text = ""
    
    TxtCod_Fabrica.Text = ""
    TxtNom_Fabrica.Text = ""
    TxtCod_OrdPro.Text = ""
    lblDes_EstPro = ""
    
    txtCodGrupoTex.Text = ""
    txtDesGrupo.Text = ""
    
    txtAno.SetFocus
    
    sOpcion = "1"
End Sub

Private Sub optGrupoTextil_Click()
    fraAnoMes.Visible = False
    fraOP.Visible = False
    fraGrupoTextil.Visible = True
    
    txtAno.Text = ""
    txtMes.Text = ""
    
    TxtCod_Fabrica.Text = ""
    TxtNom_Fabrica.Text = ""
    TxtCod_OrdPro.Text = ""
    lblDes_EstPro = ""
    
    txtCodGrupoTex.Text = ""
    txtDesGrupo.Text = ""
    
    txtCodGrupoTex.SetFocus
    
    sOpcion = "3"
End Sub

Private Sub optOP_Click()
    fraAnoMes.Visible = False
    fraOP.Visible = True
    fraGrupoTextil.Visible = False
    
    txtAno.Text = ""
    txtMes.Text = ""
    
    TxtCod_Fabrica.Text = ""
    TxtNom_Fabrica.Text = ""
    TxtCod_OrdPro.Text = ""
    lblDes_EstPro = ""
    
    txtCodGrupoTex.Text = ""
    txtDesGrupo.Text = ""
    
    TxtCod_Fabrica.SetFocus
    
    sOpcion = "2"
End Sub

Private Sub txtAno_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        txtMes.SetFocus
    Else
        Call SoloNumeros(txtAno, KeyAscii, False, 0, 4)
    End If
End Sub

Private Sub txtMes_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        FunctButt1.SetFocus
    Else
        Call SoloNumeros(txtMes, KeyAscii, False, 0, 2)
    End If
End Sub

Private Sub TxtCod_Fabrica_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BuscaFabrica 1
        TxtCod_OrdPro.SetFocus
    End If
End Sub

Private Sub TxtNom_Fabrica_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        BuscaFabrica 2
        TxtCod_OrdPro.SetFocus
    End If
End Sub

Private Sub TxtCod_OrdPro_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        lblDes_EstPro.Tag = ""
        lblDes_EstPro = ""
        
        TxtCod_OrdPro = Format(TxtCod_OrdPro, "00000")
        
        strSql = "SELECT a.Cod_Fabrica, a.Cod_OrdPro, a.Cod_EstPro, " & _
                 "b.Des_EstPro " & _
                 "FROM   ES_ORDPRO a, ES_ESTPRO b " & _
                 "WHERE  a.Cod_Fabrica = '" & TxtCod_Fabrica & "' " & _
                 "AND    a.Cod_OrdPro = '" & TxtCod_OrdPro & "' " & _
                 "AND    a.Cod_EstPro = b.Cod_EstPro "
                 
        Set rstAux = CargarRecordSetDesconectado(strSql, cCONNECT)
        With rstAux
        If .RecordCount > 0 Then
            lblDes_EstPro.Tag = !Cod_EstPro
            lblDes_EstPro = !Des_EstPro
            FunctButt1.SetFocus
        End If
        .Close
        End With
        Set rstAux = Nothing
        KeyAscii = 0
    End If
End Sub

Private Sub txtCodGrupoTex_Change()
If optGrupoTextil.Value Then
    If Trim(Codigo) <> "" Then
        Exit Sub
    End If
    
    Load frmBuscaGrupo
    Set frmBuscaGrupo.oParent = Me
    frmBuscaGrupo.varTipo = "1"
    frmBuscaGrupo.txtCod_GrupoTex = Me.txtCodGrupoTex.Text
    frmBuscaGrupo.CARGA_GRID
    frmBuscaGrupo.Show 1
    
    Set frmBuscaGrupo = Nothing
    
    If Trim(Codigo) <> "" Then
        Me.txtCodGrupoTex.Text = Codigo
        Me.txtDesGrupo = Descripcion
        FunctButt1.SetFocus
    End If
    Codigo = ""
    Descripcion = ""
End If
End Sub

Private Sub txtDesGrupo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Len(Trim(txtDesGrupo.Text)) > 4 Then
            strSql = "SELECT Cod_GrupoTex FROM ES_GRUPOTEX WHERE Des_Grupo  LIKE '" & Trim(txtDesGrupo.Text) & "%'"
            txtCodGrupoTex.Text = Trim(DevuelveCampo(strSql, cCONNECT))
            FunctButt1.SetFocus
        Else
            MsgBox "El Texto Ingresado debe contar con un mínimo de 5 caracteres", vbInformation
        End If
    End If
End Sub

Public Sub BuscaFabrica(Opcion As Integer)
On Error GoTo fin

Dim iCol As Long
    
    TxtCod_Fabrica = Trim(TxtCod_Fabrica)
    TxtNom_Fabrica = Trim(TxtNom_Fabrica)
    strSql = "SELECT Cod_Fabrica, Nom_Fabrica FROM TG_FABRICA WHERE "
    
    Select Case Opcion
    Case 1: strSql = strSql & "Cod_Fabrica like '%" & TxtCod_Fabrica & "%'"
    Case 2: strSql = strSql & "Nom_Fabrica like '%" & TxtNom_Fabrica & "%'"
    End Select
    strSql = strSql & " ORDER BY Cod_Fabrica"
    
    TxtCod_Fabrica = ""
    TxtNom_Fabrica = ""
    
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSql
        .Cargar_Datos
        .Caption = "Selccionar Version"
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
