VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form frmSetParamDistribCM 
   Caption         =   "Seteo Parametros Distribucion Costos Manufactura"
   ClientHeight    =   4365
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   2670
   LinkTopic       =   "Form1"
   ScaleHeight     =   4365
   ScaleWidth      =   2670
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command4 
      Caption         =   "Salir"
      Height          =   735
      Left            =   360
      TabIndex        =   3
      Top             =   3240
      Width           =   1935
   End
   Begin VB.CommandButton Command3 
      Caption         =   "Conceptos Remunerativos"
      Height          =   735
      Left            =   360
      TabIndex        =   2
      Top             =   1320
      Width           =   1935
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Cuentas Asociadas"
      Height          =   735
      Left            =   360
      TabIndex        =   1
      Top             =   2280
      Width           =   1935
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Centros de Costos"
      Height          =   735
      Left            =   360
      TabIndex        =   0
      Top             =   360
      Width           =   1935
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   600
      Top             =   6360
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmSetParamDistribCM"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Private Sub Command1_Click()
'
'
'cCONNECT = "Provider=sqloledb;Server=CATOCHE\SQL2008R2;Database=HIALPESA;Integrated Security=SSPI;"
'
''cCONNECT = "Provider=sqloledb;Server=hialpesa4;Database=INKADESIGNS;Integrated Security=SSPI;"
'
'
''cCONNECT = "Provider=sqloledb;Server=hialpesa4;Database=HIALPESA;Integrated Security=SSPI;"
''cCONNECT = "Provider=sqloledb;Server=hialpesa4;Database=hialpesa;Integrated Security=SSPI;"
'
'cSEGURIDAD = "Provider=sqloledb;Server=hialpesa4;Database=SEGURIDAD;Integrated Security=SSPI;"
'
''cCONNECT = "Provider=sqloledb;Server=SERVIDOR;Database=HIALPESA;Integrated Security=SSPI;"
''cSEGURIDAD = "Provider=sqloledb;Server=SERVIDOR;Database=SEGURIDAD;Integrated Security=SSPI;"
'
''cCONNECT = "Provider=sqloledb;Server=VLUNA;Database=LIVES;Integrated Security=SSPI;"
''cSEGURIDAD = "Provider=sqloledb;Server=VLUNA;Database=SEGURIDAD;Integrated Security=SSPI;"
'
'vusu = "sistemas"
'vper = "0001"
'vemp = "03"
''vRuta = "\\Servidor\Desarrollo\LIVES_01_10_2002\Pedidos"
'vRuta = App.Path
'iLanguage = CInt(GetSetting("Visuales", "Settings", "Language", "1"))
'
'    Load frmCentrosCostos
'    frmCentrosCostos.Buscar
'    frmCentrosCostos.Show vbModal
'
'End Sub

Private Sub Command1_Click()
    Load frmCentrosCostos
    frmCentrosCostos.Buscar
    frmCentrosCostos.Show vbModal
End Sub

Private Sub Command2_Click()
    
    frmCuentasAsociadas.Show vbModal
    
End Sub

Private Sub Command3_Click()
    
    Load frmConceptosRemunerativos
    frmConceptosRemunerativos.Buscar
    frmConceptosRemunerativos.Show vbModal
    
End Sub

Private Sub Command4_Click()
    Unload Me
End Sub

