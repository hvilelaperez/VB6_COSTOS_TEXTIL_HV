VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form Frm_Cierre_Mensual_Hilanderia 
   Caption         =   "Cierre Mensual Almacenes Hilanderia"
   ClientHeight    =   2850
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4860
   LinkTopic       =   "Form1"
   ScaleHeight     =   2850
   ScaleWidth      =   4860
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   960
      TabIndex        =   9
      Top             =   2280
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"Frm_Cierre_Mensual_Hilanderia.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   2055
      Left            =   0
      TabIndex        =   0
      Top             =   120
      Width           =   4815
      Begin VB.ComboBox cboTipoCierre 
         Height          =   315
         ItemData        =   "Frm_Cierre_Mensual_Hilanderia.frx":008A
         Left            =   1620
         List            =   "Frm_Cierre_Mensual_Hilanderia.frx":0094
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   1395
         Width           =   2490
      End
      Begin VB.ComboBox cboAlmacen 
         Height          =   315
         Left            =   1620
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   240
         Width           =   2490
      End
      Begin MSComCtl2.DTPicker dtpAnoMes 
         Height          =   285
         Left            =   1620
         TabIndex        =   3
         Top             =   1005
         Width           =   1245
         _ExtentX        =   2196
         _ExtentY        =   503
         _Version        =   393216
         CustomFormat    =   "MMM yyyy"
         Format          =   52953091
         CurrentDate     =   37887
      End
      Begin VB.Label Label4 
         Caption         =   "Tipo de Cierre"
         Height          =   210
         Left            =   360
         TabIndex        =   8
         Top             =   1440
         Width           =   1155
      End
      Begin VB.Label lblFecCierre 
         Height          =   210
         Left            =   1635
         TabIndex        =   7
         Top             =   690
         Width           =   1680
      End
      Begin VB.Label Label3 
         Caption         =   "Ultimo Cierre"
         Height          =   210
         Left            =   360
         TabIndex        =   6
         Top             =   690
         Width           =   1155
      End
      Begin VB.Label Label2 
         Caption         =   "Periodo"
         Height          =   210
         Left            =   360
         TabIndex        =   5
         Top             =   1050
         Width           =   1155
      End
      Begin VB.Label Label1 
         Caption         =   "Almacen"
         Height          =   210
         Left            =   360
         TabIndex        =   4
         Top             =   300
         Width           =   1155
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   0
      Top             =   2760
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_Cierre_Mensual_Hilanderia"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim strSQL As String, rstAux As ADODB.Recordset, bFillingAlm As Boolean


    
Private Sub FillAlmacen()
On Error GoTo Fin
    bFillingAlm = True
    strSQL = "SELECT Cod_Almacen, Nom_Almacen,Ano_Cierre+'-'+Mes_Cierre+'-'+'01' as Fec_UltCierre FROM HI_ALMACEN WHERE Flg_Fardos_Propios='S' "
    Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
    With rstAux
    If .RecordCount > 0 Then .MoveFirst
    cboAlmacen.Clear
    Do Until .EOF
        cboAlmacen.AddItem !Cod_Almacen & " " & !Nom_Almacen
        .MoveNext
    Loop
    End With
    bFillingAlm = False
    If cboAlmacen.ListCount > 0 Then cboAlmacen.ListIndex = 0
Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, "Cargar Almacenes"
End Sub



Private Sub Form_Load()
FillAlmacen
End Sub
Private Sub cboAlmacen_Click()
    If bFillingAlm Then Exit Sub
    strSQL = "Cod_Almacen = '" & Left(cboAlmacen, 2) & "'"
    With rstAux
        If .RecordCount > 0 Then .MoveFirst
        .Find strSQL
        If .EOF Then
            lblFecCierre = ""
        Else
            If Len(!Fec_UltCierre) < 10 Then
                lblFecCierre = ""
            Else
                lblFecCierre = Format(!Fec_UltCierre, "MMM yyyy")
                dtpAnoMes = DateAdd("m", 1, !Fec_UltCierre)
            End If
        End If
    End With
End Sub

Private Sub Form_Unload(Cancel As Integer)
If Not oParent Is Nothing Then oParent.DropWindowList Me.Tag
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "CIERRE"
        CerrarMes
    Case "SALIR"
        Unload Me
End Select
End Sub

Private Sub CerrarMes()
On Error GoTo Fin
Dim sTit As String, iAlm As Long
    sTit = "Cierre Mensual Almacenes Tintoreria"
    
    If lblFecCierre = "" Then
        MsgBox "No se puede determinar el ultimo cierre para este Almacen, " & _
        "no se puede continuar", vbExclamation + vbOKOnly, sTit
        Exit Sub
    End If
    
    If cboTipoCierre = "" Then
        MsgBox "Seleccione El Tipo de Ciere, " & _
        "no se puede continuar", vbExclamation + vbOKOnly, sTit
        Exit Sub
    End If
    
    
    
    Screen.MousePointer = 11
    
    iAlm = cboAlmacen.ListIndex
    
    If Format(dtpAnoMes, "yyyy") < 2008 Then
        strSQL = "EXEC costos_hilanderia_genera_stock_valorizado_acumulado_fardos    '" & Left(cboAlmacen, 2) & "', '" & Format(dtpAnoMes, _
                    "yyyy") & "', '" & Format(dtpAnoMes, "mm") & "','" & Left(cboTipoCierre, 1) & "'"
    Else
        strSQL = "EXEC COSTOS_HI_CIERRA_MES_PRECIOS_PROMEDIOS_LOTES  '" & Left(cboAlmacen, 2) & "', '" & Format(dtpAnoMes, _
                    "yyyy") & "', '" & Format(dtpAnoMes, "mm") & "','" & Left(cboTipoCierre, 1) & "'"
    End If
    ExecuteCommandSQL cCONNECT, strSQL
    
    FillAlmacen
    
    cboAlmacen.ListIndex = iAlm
    
    Screen.MousePointer = 0
    
    MsgBox "Proceso Terminado Satisfactoriamente", vbInformation + vbOKOnly, sTit
Exit Sub
Fin:
    Screen.MousePointer = 0
    MsgBox err.Description, vbCritical + vbOKOnly, sTit
End Sub

