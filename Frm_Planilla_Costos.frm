VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "comctl32.ocx"
Begin VB.Form Frm_Planilla_Costos 
   Caption         =   "Evolucion Mensual Mano De Obra De Hialpesa"
   ClientHeight    =   8055
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   13560
   LinkTopic       =   "Form1"
   ScaleHeight     =   8055
   ScaleWidth      =   13560
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      Height          =   1095
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   13455
      Begin VB.OptionButton Option3 
         Caption         =   "Todos"
         Height          =   195
         Left            =   480
         TabIndex        =   8
         Top             =   840
         Width           =   1335
      End
      Begin VB.OptionButton Option2 
         Caption         =   "Obrero"
         Height          =   195
         Left            =   480
         TabIndex        =   6
         Top             =   600
         Width           =   1095
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Empleado"
         Height          =   255
         Left            =   480
         TabIndex        =   5
         Top             =   360
         Value           =   -1  'True
         Width           =   1095
      End
      Begin MSComCtl2.DTPicker dtpAnoMes 
         Height          =   285
         Left            =   3480
         TabIndex        =   2
         Top             =   480
         Width           =   1245
         _ExtentX        =   2196
         _ExtentY        =   503
         _Version        =   393216
         CustomFormat    =   "MMM yyyy"
         Format          =   23658499
         CurrentDate     =   37887
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Tipo De Planilla"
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
         Height          =   195
         Left            =   120
         TabIndex        =   7
         Top             =   120
         Width           =   1365
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Año-Mes"
         Height          =   195
         Left            =   2640
         TabIndex        =   3
         Top             =   480
         Width           =   630
      End
   End
   Begin ComctlLib.TreeView tvwCatalog 
      Height          =   6855
      Left            =   0
      TabIndex        =   0
      Top             =   1080
      Width           =   3135
      _ExtentX        =   5530
      _ExtentY        =   12091
      _Version        =   327682
      HideSelection   =   0   'False
      Style           =   7
      ImageList       =   "iml16"
      Appearance      =   1
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   6855
      Left            =   3120
      TabIndex        =   4
      Top             =   1080
      Width           =   10335
      _ExtentX        =   18230
      _ExtentY        =   12091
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
      ColumnsCount    =   2
      Column(1)       =   "Frm_Planilla_Costos.frx":0000
      Column(2)       =   "Frm_Planilla_Costos.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "Frm_Planilla_Costos.frx":016C
      FormatStyle(2)  =   "Frm_Planilla_Costos.frx":02A4
      FormatStyle(3)  =   "Frm_Planilla_Costos.frx":0354
      FormatStyle(4)  =   "Frm_Planilla_Costos.frx":0408
      FormatStyle(5)  =   "Frm_Planilla_Costos.frx":04E0
      FormatStyle(6)  =   "Frm_Planilla_Costos.frx":0598
      ImageCount      =   0
      PrinterProperties=   "Frm_Planilla_Costos.frx":0678
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   1680
      Top             =   6840
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
   Begin ComctlLib.ImageList iml16 
      Left            =   720
      Top             =   6720
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   16711935
      _Version        =   327682
      BeginProperty Images {0713E8C2-850A-101B-AFC0-4210102A8DA7} 
         NumListImages   =   18
         BeginProperty ListImage1 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Frm_Planilla_Costos.frx":0850
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Frm_Planilla_Costos.frx":0B6A
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Frm_Planilla_Costos.frx":0E84
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Frm_Planilla_Costos.frx":119E
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Frm_Planilla_Costos.frx":14B8
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Frm_Planilla_Costos.frx":17D2
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Frm_Planilla_Costos.frx":1AEC
            Key             =   "Group"
            Object.Tag             =   "Group"
         EndProperty
         BeginProperty ListImage8 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Frm_Planilla_Costos.frx":1E06
            Key             =   "Sort"
         EndProperty
         BeginProperty ListImage9 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Frm_Planilla_Costos.frx":2120
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Frm_Planilla_Costos.frx":243A
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Frm_Planilla_Costos.frx":2754
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Frm_Planilla_Costos.frx":2A6E
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Frm_Planilla_Costos.frx":2D88
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Frm_Planilla_Costos.frx":30A2
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Frm_Planilla_Costos.frx":33BC
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Frm_Planilla_Costos.frx":36D6
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Frm_Planilla_Costos.frx":39F0
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Frm_Planilla_Costos.frx":3B02
            Key             =   ""
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "Frm_Planilla_Costos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim tmpIndex
Dim Obj_Nodo As Node
Dim strSQL  As String
Public tipo As String
Public Fechahoy As Date
Private Function LoadCatalogSettings() As Boolean
Dim rstCatalogs As Recordset
Dim rstCatalogs1 As Recordset
Dim rstCatalogs2 As Recordset
Dim nod As Node
Dim lngParentIndex As Long
Dim i As Integer
Dim dbName As String
Dim ConnString As String
Dim Key As String
Dim Int_Planta As Integer
Dim Int_PlantaAnt As Integer
Dim Int_Corarea As Integer
Dim Int_Corareant As Integer
Dim Int_Padre As Integer
Dim Int_SubCorarea As Integer
Dim Int_SubCorareant As Integer
Dim Int_Corre As Integer
On Error GoTo EH_LoadCatalog
GridEX1.ClearFields
    
    Set rstCatalogs1 = New Recordset
    Set rstCatalogs1 = GetRecordset(cCONNECT, "exec Rh_Sm_Muestra_Niveles")
    Set rstCatalogs2 = New Recordset
    Set rstCatalogs2 = GetRecordset(cCONNECT, "exec Rh_Sm_Muestra_Segundo_Nivel")
    m_CatalogIndex = -1
    ''
    'Set nod = tvwCatalog.Nodes.Add(, , , "Northwind Traders", 1)
    'nod.Expanded = True
    'nod.Tag = 0
    ''
    Set nod = tvwCatalog.Nodes.Add(, tvwChild, , "HIALPESA", 1)
    tvwCatalog.Nodes.Item(1).Tag = "9"
    'nod.Expanded = True
    'nod.Tag = 0
    lngParentIndex = nod.Index
    i = 0
     Do While Not rstCatalogs1.EOF
        Int_Planta = Val("" & rstCatalogs1.Fields("Nivel").Value)
        Int_Padre = Val("" & rstCatalogs1.Fields("Num_Corre").Value)
        Int_PlantaAnt = Int_Planta
        If Int_Planta = 1 Then
             i = i + 1
              'Set nodo = tvwCatalog.Nodes.Add(, , "P" & CStr(Int_Planta) & CStr(Int_Padre), "" & rstCatalogs1![Descripcion], 2)
              
              'Set nod = tvwCatalog.Nodes.Add(lngParentIndex, tvwChild, Key, rstCatalogs![Name], CInt(rstCatalogs![IconIndex]))
              
              Set nodo = tvwCatalog.Nodes.Add(lngParentIndex, tvwChild, "P" & CStr(Int_Planta) & CStr(Int_Padre), "" & rstCatalogs1![Descripcion], 2)
              
              tvwCatalog.Nodes.Item("P" & CStr(Int_Planta) & CStr(Int_Padre)).Tag = rstCatalogs1.Fields("Cod_CenCost").Value
             
              Set rstCatalogs = New Recordset
              Set rstCatalogs = GetRecordset(cCONNECT, "exec Rh_Sm_Muestra_Primer_Nivel")
         End If
        Do While (Not rstCatalogs.EOF) And (Int_PlantaAnt = Int_Planta)
            Int_Corarea = Val("" & rstCatalogs.Fields("Num_Corre_Padre").Value)
            Int_Corareant = Int_Corarea
            Int_Corre = Val("" & rstCatalogs.Fields("Num_Corre").Value)
          
            If Int_Corarea = Int_Padre Then
                Set nod = tvwCatalog.Nodes.Add("P" & CStr(Int_Planta) & CStr(Int_Padre), tvwChild, "V" & RTrim(CStr(rstCatalogs!Cod_CenCost)), rstCatalogs![Descripcion], 4)
                tvwCatalog.Nodes.Item("V" & RTrim(CStr(rstCatalogs!Cod_CenCost))).Tag = rstCatalogs.Fields("Cod_CenCost").Value
                Set rstCatalogs2 = New Recordset
                Set rstCatalogs2 = GetRecordset(cCONNECT, "exec Rh_Sm_Muestra_Segundo_Nivel")
            End If
        
        Do While (Not rstCatalogs2.EOF) And (Int_PlantaAnt = Int_Planta) And (Int_Corarea = Int_Corareant)
            Int_SubCorarea = Val("" & rstCatalogs2.Fields("Num_Corre_Padre").Value)
            Int_SubCorareant = Int_SubCorarea
            If Int_Corre = Int_SubCorarea Then
               'Set nod = tvwCatalog.Nodes.Add("P" & CStr(Int_Planta) & CStr(Int_Padre), tvwChild, "", rstCatalogs2![Descripcion], 2)
                 
                Set nod = tvwCatalog.Nodes.Add("P" & CStr(Int_Planta) & CStr(Int_Padre) & "", 4, "V" & CStr(Int_Planta) & CStr(Int_Padre) & ".", rstCatalogs2![Descripcion], 2)
                 
                nod.Tag = rstCatalogs2.Fields("Cod_CenCost").Value
                
            End If
        rstCatalogs2.MoveNext
        Loop
        
        rstCatalogs.MoveNext
            
        Loop
        rstCatalogs1.MoveNext
        Loop
    tvwCatalog.Nodes(lngParentIndex).Selected = True
    LoadCatalogSettings = True
    Exit Function
    
    
EH_LoadCatalog:
    Select Case err.Number
        Case &H80004005
            Dim strTemp As String
           
            strTemp = GetFileName(dbName)
            If strTemp = "" Then
                Exit Function
            Else
                dbName = strTemp
             End If
        Case Else
            MsgBox err.Description, vbCritical
    End Select
End Function

Private Function GetFileName(strFileName As String) As String
On Error GoTo EH_GetFileName

    cdlNWind.CancelError = True
    cdlNWind.Flags = cdlOFNExplorer Or cdlOFNFileMustExist Or cdlOFNHideReadOnly Or cdlOFNLongNames
    cdlNWind.FileName = strFileName
    cdlNWind.InitDir = App.Path
    cdlNWind.ShowOpen
    GetFileName = cdlNWind.FileName

    
    Exit Function
    
EH_GetFileName:
    MsgBox "Operation Canceled", vbCritical
    
End Function

Private Sub Form_Load()
dtpAnoMes.Value = Date
tipo = "E"
LoadCatalogSettings


End Sub

Private Sub Option1_Click()
tipo = "E"
tvwCatalog_NodeClick tvwCatalog.SelectedItem
End Sub

Private Sub Option2_Click()
tipo = "O"
tvwCatalog_NodeClick tvwCatalog.SelectedItem
End Sub

Private Sub Option3_Click()
tipo = ""
tvwCatalog_NodeClick tvwCatalog.SelectedItem
End Sub

Private Sub tvwCatalog_Click()
tvwCatalog_NodeClick tvwCatalog.SelectedItem
End Sub

Private Sub tvwCatalog_DblClick()
tvwCatalog_dobleClick tvwCatalog.SelectedItem
End Sub

Private Sub tvwCatalog_NodeClick(ByVal Node As ComctlLib.Node)
    
    Dim sMes As String
    If Node Is Nothing Then Exit Sub
    
    Set Node = tvwCatalog.SelectedItem
    tmpIndex = Node.Tag
        
    strSQL = "exec rh_muestra_importes_centros_ultimos_meses '" & Year(dtpAnoMes) & "','" & Format(Month(dtpAnoMes), "00") & "',1,'" & RTrim(tmpIndex) & "','" & tipo & "'"

    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    
    sMes = Format(Month(dtpAnoMes), "00")
       
    
    
    GridEX1.Columns("cod_cencost").Visible = False
    GridEX1.Columns("tipo").Visible = False
    GridEX1.Columns("descripcion").Caption = "Descripcion"
    GridEX1.Columns("Nombre").Caption = "Nombre"
    GridEX1.Columns("Ano_Mes_1").Caption = DevuelveCampo("select dbo.uf_nombre_mes('" & Format(CInt(Format(Month(DateAdd("m", -4, dtpAnoMes)), "00")), "0#") & "',1)", cCONNECT) & "-" & Year(DateAdd("m", -4, dtpAnoMes))
    GridEX1.Columns("Ano_Mes_2").Caption = DevuelveCampo("select dbo.uf_nombre_mes('" & Format(CInt(Format(Month(DateAdd("m", -3, dtpAnoMes)), "00")), "0#") & "',1)", cCONNECT) & "-" & Year(DateAdd("m", -3, dtpAnoMes))
    GridEX1.Columns("Ano_Mes_3").Caption = DevuelveCampo("select dbo.uf_nombre_mes('" & Format(CInt(Format(Month(DateAdd("m", -2, dtpAnoMes)), "00")), "0#") & "',1)", cCONNECT) & "-" & Year(DateAdd("m", -2, dtpAnoMes))
    GridEX1.Columns("Ano_Mes_4").Caption = DevuelveCampo("select dbo.uf_nombre_mes('" & Format(CInt(Format(Month(DateAdd("m", -1, dtpAnoMes)), "00")), "0#") & "',1)", cCONNECT) & "-" & Year(DateAdd("m", -1, dtpAnoMes))
    GridEX1.Columns("Ano_Mes_5").Caption = DevuelveCampo("select dbo.uf_nombre_mes('" & Format(CInt(Format(Month(DateAdd("m", -0, dtpAnoMes)), "00")), "0#") & "',1)", cCONNECT) & "-" & Year(DateAdd("m", -0, dtpAnoMes))
    
    'DevuelveMes = DevuelveCampo("select dbo.uf_nombre_mes('" & Format(CInt(pMes), "0#") & "',1", cCONNECT)
     
     'MsgBox Format(Month(DateAdd("m", -4, dtpAnoMes)), "00")
     'MsgBox DevuelveCampo("select dbo.uf_nombre_mes('" & Format(CInt(Format(Month(DateAdd("m", -4, dtpAnoMes)), "00")), "0#") & "',1", cCONNECT)
     'Format(Month(dtpAnoMes), "00")
    
    GridEX1.Columns("Ano_Mes_1").Width = 1300
    GridEX1.Columns("Ano_Mes_2").Width = 1300
    GridEX1.Columns("Ano_Mes_3").Width = 1300
    GridEX1.Columns("Ano_Mes_4").Width = 1300
    GridEX1.Columns("Ano_Mes_5").Width = 1300
    
    
    If tmpIndex = m_CatalogIndex Then Exit Sub

    m_CatalogIndex = tmpIndex

   
End Sub

Private Sub tvwCatalog_dobleClick(ByVal Node As ComctlLib.Node)
    
    Dim sMes As String
    If Node Is Nothing Then Exit Sub
    
    Set Node = tvwCatalog.SelectedItem
    tmpIndex = Node.Tag
        
    strSQL = "exec rh_muestra_detalle_trabajador_centro_ultimas_sem '" & Year(dtpAnoMes) & "','" & Format(Month(dtpAnoMes), "00") & "','" & RTrim(tmpIndex) & "','" & tipo & "'"

    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    GridEX1.Columns("Codigo").Caption = "Codigo"
    GridEX1.Columns("Codigo").Width = 800
    
    GridEX1.Columns("Apellido_Paterno").Caption = "Paterno"
    GridEX1.Columns("Apellido_Paterno").Width = 1500
    
    GridEX1.Columns("Nombre_Trabajador").Caption = "Materno"
    GridEX1.Columns("Nombre_Trabajador").Width = 2200
      
    
    GridEX1.Columns("Ano_Mes_1").Width = 1100
    GridEX1.Columns("Ano_Mes_2").Width = 1100
    GridEX1.Columns("Ano_Mes_3").Width = 1100
    GridEX1.Columns("Ano_Mes_4").Width = 1100
    GridEX1.Columns("Ano_Mes_5").Width = 1100
    
    
GridEX1.Columns("Ano_Mes_1").Caption = DevuelveCampo("select dbo.uf_nombre_mes('" & Format(CInt(Format(Month(DateAdd("m", -4, dtpAnoMes)), "00")), "0#") & "',1)", cCONNECT) & "-" & Year(DateAdd("m", -4, dtpAnoMes))
    GridEX1.Columns("Ano_Mes_2").Caption = DevuelveCampo("select dbo.uf_nombre_mes('" & Format(CInt(Format(Month(DateAdd("m", -3, dtpAnoMes)), "00")), "0#") & "',1)", cCONNECT) & "-" & Year(DateAdd("m", -3, dtpAnoMes))
    GridEX1.Columns("Ano_Mes_3").Caption = DevuelveCampo("select dbo.uf_nombre_mes('" & Format(CInt(Format(Month(DateAdd("m", -2, dtpAnoMes)), "00")), "0#") & "',1)", cCONNECT) & "-" & Year(DateAdd("m", -2, dtpAnoMes))
    GridEX1.Columns("Ano_Mes_4").Caption = DevuelveCampo("select dbo.uf_nombre_mes('" & Format(CInt(Format(Month(DateAdd("m", -1, dtpAnoMes)), "00")), "0#") & "',1)", cCONNECT) & "-" & Year(DateAdd("m", -1, dtpAnoMes))
    GridEX1.Columns("Ano_Mes_5").Caption = DevuelveCampo("select dbo.uf_nombre_mes('" & Format(CInt(Format(Month(DateAdd("m", -0, dtpAnoMes)), "00")), "0#") & "',1)", cCONNECT) & "-" & Year(DateAdd("m", -0, dtpAnoMes))
    
    If tmpIndex = m_CatalogIndex Then Exit Sub

    m_CatalogIndex = tmpIndex

   
End Sub




