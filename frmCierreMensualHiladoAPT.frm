VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form frmCierreMensualHiladoAPT 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cierre Mensual Hilados APT"
   ClientHeight    =   3900
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8970
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3900
   ScaleWidth      =   8970
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame frmdinero 
      Height          =   1455
      Left            =   2400
      TabIndex        =   48
      Top             =   2280
      Visible         =   0   'False
      Width           =   4095
      Begin VB.OptionButton optdolares 
         Caption         =   "Dolares"
         Height          =   255
         Left            =   2400
         TabIndex        =   50
         Top             =   360
         Width           =   1455
      End
      Begin VB.OptionButton optsoles 
         Caption         =   "Soles"
         Height          =   255
         Left            =   480
         TabIndex        =   49
         Top             =   360
         Value           =   -1  'True
         Width           =   1455
      End
      Begin FunctionsButtons.FunctButt FunctButt3 
         Height          =   510
         Left            =   960
         TabIndex        =   51
         Top             =   840
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"frmCierreMensualHiladoAPT.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
   End
   Begin VB.Frame famModificarFechaMov 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   1755
      Left            =   1680
      TabIndex        =   27
      Top             =   2160
      Visible         =   0   'False
      Width           =   5895
      Begin VB.TextBox txtMovimiento 
         Height          =   315
         Left            =   1020
         TabIndex        =   36
         Top             =   690
         Width           =   825
      End
      Begin VB.CommandButton cmdCambiarFecha 
         Caption         =   "Cambiar &Fecha"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   3000
         TabIndex        =   29
         Top             =   1230
         Width           =   1605
      End
      Begin VB.CommandButton cmdCancelarCambioFecha 
         Caption         =   "&Cancelar"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   4620
         TabIndex        =   28
         Top             =   1230
         Width           =   1095
      End
      Begin MSComCtl2.DTPicker dtpFecNueva 
         Height          =   315
         Left            =   4440
         TabIndex        =   37
         Top             =   690
         Width           =   1305
         _ExtentX        =   2302
         _ExtentY        =   556
         _Version        =   393216
         Format          =   58261505
         CurrentDate     =   39862
      End
      Begin VB.Label lblFecActual 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000018&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   315
         Left            =   2550
         TabIndex        =   35
         Top             =   690
         Width           =   1215
      End
      Begin VB.Shape Shape3 
         BorderWidth     =   2
         Height          =   1455
         Left            =   30
         Top             =   210
         Width           =   5835
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         Caption         =   "Almacen"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   180
         TabIndex        =   34
         Top             =   330
         Width           =   630
      End
      Begin VB.Label lblAlmaenCambioFec 
         Appearance      =   0  'Flat
         BackColor       =   &H80000018&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   315
         Left            =   1020
         TabIndex        =   33
         Top             =   300
         Width           =   4725
      End
      Begin VB.Label Label10 
         Caption         =   "Movimiento Actual"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Left            =   180
         TabIndex        =   32
         Top             =   660
         Width           =   840
      End
      Begin VB.Label Label7 
         Caption         =   "Fecha Actual"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Left            =   2010
         TabIndex        =   31
         Top             =   660
         Width           =   570
      End
      Begin VB.Label Label5 
         Caption         =   "Nueva Fecha"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Left            =   3930
         TabIndex        =   30
         Top             =   660
         Width           =   585
      End
      Begin VB.Line Line3 
         BorderColor     =   &H00808080&
         X1              =   180
         X2              =   5700
         Y1              =   1140
         Y2              =   1140
      End
   End
   Begin VB.Frame famReportes 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   2475
      Left            =   1440
      TabIndex        =   19
      Top             =   1440
      Visible         =   0   'False
      Width           =   6015
      Begin VB.Frame FraPro 
         Height          =   615
         Left            =   120
         TabIndex        =   53
         Top             =   960
         Width           =   4455
         Begin VB.TextBox txtCodHilado 
            Height          =   285
            Left            =   840
            MaxLength       =   1
            TabIndex        =   56
            Top             =   240
            Width           =   720
         End
         Begin VB.TextBox txtDesHilado 
            Height          =   285
            Left            =   1800
            MaxLength       =   50
            TabIndex        =   55
            Top             =   240
            Width           =   2520
         End
         Begin VB.Label Label16 
            Caption         =   "Proceso"
            Height          =   255
            Left            =   120
            TabIndex        =   54
            Top             =   240
            Width           =   735
         End
      End
      Begin VB.CheckBox ChkPro 
         Caption         =   "Proceso"
         Height          =   255
         Left            =   3480
         TabIndex        =   52
         Top             =   720
         Width           =   1215
      End
      Begin VB.CommandButton cmdImprimirReportes 
         Caption         =   "&Imprimir"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   3480
         TabIndex        =   21
         Top             =   1800
         Width           =   1095
      End
      Begin VB.CommandButton cmdCancelarReportes 
         Caption         =   "&Cancelar"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   4680
         TabIndex        =   20
         Top             =   1800
         Width           =   1095
      End
      Begin MSComCtl2.DTPicker dtpAnoMes 
         Height          =   345
         Left            =   990
         TabIndex        =   25
         Top             =   660
         Width           =   2085
         _ExtentX        =   3678
         _ExtentY        =   609
         _Version        =   393216
         CustomFormat    =   "MMMM, yyyy"
         Format          =   58261507
         CurrentDate     =   37887
      End
      Begin VB.Shape Shape2 
         BorderWidth     =   2
         Height          =   2295
         Left            =   120
         Top             =   120
         Width           =   5895
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         Caption         =   "Almacen"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   180
         TabIndex        =   24
         Top             =   330
         Width           =   735
      End
      Begin VB.Label lblAlmacenReportes 
         Appearance      =   0  'Flat
         BackColor       =   &H80000018&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   315
         Left            =   990
         TabIndex        =   23
         Top             =   300
         Width           =   4725
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         Caption         =   "Año/Mes"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   180
         TabIndex        =   22
         Top             =   720
         Width           =   735
      End
      Begin VB.Line Line2 
         BorderColor     =   &H00808080&
         X1              =   120
         X2              =   5640
         Y1              =   1680
         Y2              =   1680
      End
   End
   Begin VB.Frame famKardexporOT 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   1635
      Left            =   240
      TabIndex        =   8
      Top             =   2160
      Visible         =   0   'False
      Width           =   5895
      Begin VB.CommandButton cmdCancelar03 
         Caption         =   "&Cancelar"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   4620
         TabIndex        =   17
         Top             =   1140
         Width           =   1095
      End
      Begin VB.CommandButton cmdImprimir03 
         Caption         =   "&Imprimir"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   3510
         TabIndex        =   16
         Top             =   1140
         Width           =   1095
      End
      Begin VB.TextBox txtSecuencia 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   5370
         TabIndex        =   15
         Top             =   660
         Width           =   345
      End
      Begin VB.TextBox txtOT 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   3300
         TabIndex        =   14
         Top             =   660
         Width           =   1005
      End
      Begin MSComCtl2.DTPicker dtpAnoMesKDX 
         Height          =   345
         Left            =   990
         TabIndex        =   26
         Top             =   660
         Width           =   1845
         _ExtentX        =   3254
         _ExtentY        =   609
         _Version        =   393216
         CustomFormat    =   "MMMM, yyyy"
         Format          =   58261507
         CurrentDate     =   37887
      End
      Begin VB.Line Line1 
         BorderColor     =   &H00808080&
         X1              =   180
         X2              =   5700
         Y1              =   1080
         Y2              =   1080
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Secuencia"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   4440
         TabIndex        =   13
         Top             =   720
         Width           =   870
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "OT"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   3030
         TabIndex        =   12
         Top             =   720
         Width           =   240
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Año/Mes"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   180
         TabIndex        =   11
         Top             =   720
         Width           =   735
      End
      Begin VB.Label lblAlmacen 
         Appearance      =   0  'Flat
         BackColor       =   &H80000018&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   315
         Left            =   990
         TabIndex        =   10
         Top             =   300
         Width           =   4725
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Almacen"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   180
         TabIndex        =   9
         Top             =   330
         Width           =   735
      End
      Begin VB.Shape Shape1 
         BorderWidth     =   2
         Height          =   1395
         Left            =   30
         Top             =   210
         Width           =   5835
      End
   End
   Begin VB.Frame famComparacionStkConVsStkMov 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   1635
      Left            =   2880
      TabIndex        =   39
      Top             =   2280
      Visible         =   0   'False
      Width           =   5895
      Begin VB.TextBox txtOT_Com 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   990
         TabIndex        =   43
         Top             =   660
         Width           =   1005
      End
      Begin VB.TextBox txtSecuencia_Com 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   3030
         TabIndex        =   42
         Top             =   660
         Width           =   345
      End
      Begin VB.CommandButton cmdImprimir04 
         Caption         =   "&Imprimir"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   3510
         TabIndex        =   41
         Top             =   1140
         Width           =   1095
      End
      Begin VB.CommandButton cmdCancelar04 
         Caption         =   "&Cancelar"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   4620
         TabIndex        =   40
         Top             =   1140
         Width           =   1095
      End
      Begin VB.Shape Shape4 
         BorderWidth     =   2
         Height          =   1395
         Left            =   0
         Top             =   120
         Width           =   5835
      End
      Begin VB.Label Label18 
         AutoSize        =   -1  'True
         Caption         =   "Almacen"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   180
         TabIndex        =   47
         Top             =   330
         Width           =   735
      End
      Begin VB.Label lblAlmacenCom 
         Appearance      =   0  'Flat
         BackColor       =   &H80000018&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   315
         Left            =   990
         TabIndex        =   46
         Top             =   300
         Width           =   4725
      End
      Begin VB.Label Label15 
         AutoSize        =   -1  'True
         Caption         =   "OT"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   180
         TabIndex        =   45
         Top             =   720
         Width           =   240
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         Caption         =   "Secuencia"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   2100
         TabIndex        =   44
         Top             =   720
         Width           =   870
      End
      Begin VB.Line Line4 
         BorderColor     =   &H00808080&
         X1              =   180
         X2              =   5700
         Y1              =   1080
         Y2              =   1080
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   3930
      Left            =   4380
      TabIndex        =   0
      Top             =   0
      Width           =   2550
      _ExtentX        =   4498
      _ExtentY        =   6932
      Custom          =   $"frmCierreMensualHiladoAPT.frx":0090
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   2500
      ControlHeigth   =   550
      ControlSeparator=   10
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   3930
      Left            =   6900
      TabIndex        =   18
      Top             =   0
      Width           =   2040
      _ExtentX        =   3598
      _ExtentY        =   6932
      Custom          =   $"frmCierreMensualHiladoAPT.frx":0421
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   2000
      ControlHeigth   =   550
      ControlSeparator=   10
   End
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   2865
      Left            =   0
      TabIndex        =   1
      Top             =   -60
      Width           =   4395
      Begin VB.CommandButton cmdImprimir 
         Caption         =   "&Imprimir costos mayores a precios cotizados"
         Height          =   435
         Left            =   1500
         TabIndex        =   57
         ToolTipText     =   "Imprimir"
         Top             =   2250
         Width           =   1785
      End
      Begin VB.ComboBox cboTipoCierre 
         Height          =   315
         ItemData        =   "frmCierreMensualHiladoAPT.frx":0738
         Left            =   1500
         List            =   "frmCierreMensualHiladoAPT.frx":0742
         Style           =   2  'Dropdown List
         TabIndex        =   6
         Top             =   1830
         Width           =   2490
      End
      Begin VB.TextBox txtAnoMes 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000018&
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1530
         TabIndex        =   5
         Top             =   600
         Visible         =   0   'False
         Width           =   1335
      End
      Begin MSDataListLib.DataCombo dcAlmacen 
         Height          =   315
         Left            =   1500
         TabIndex        =   7
         Top             =   1020
         Width           =   2490
         _ExtentX        =   4392
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         Style           =   2
         Text            =   "DataCombo1"
      End
      Begin MSComCtl2.DTPicker dtpAnoMesCierre 
         Height          =   345
         Left            =   1500
         TabIndex        =   38
         Top             =   1410
         Width           =   2490
         _ExtentX        =   4392
         _ExtentY        =   609
         _Version        =   393216
         CustomFormat    =   "MMMM, yyyy"
         Format          =   58261507
         CurrentDate     =   37887
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Almacen"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   210
         TabIndex        =   4
         Top             =   1080
         Width           =   735
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Periodo"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   210
         TabIndex        =   3
         Top             =   1470
         Width           =   645
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Tipo de Cierre"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   210
         TabIndex        =   2
         Top             =   1890
         Width           =   1230
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   7860
      Top             =   1770
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmCierreMensualHiladoAPT"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private strSql As String
Private bOPCION As Integer
Private sAno As String, sMes As String, sTipo As String
Public codigo As String, Descripcion As String


Private Sub ChkPro_Click()
If ChkPro.Value = 1 Then
FraPro.Visible = True
Me.txtCodHilado.Text = ""
Me.txtDesHilado.Text = ""
Me.txtCodHilado.SetFocus
End If
If ChkPro.Value = 0 Then
FraPro.Visible = False
Me.txtCodHilado.Text = ""
Me.txtDesHilado.Text = ""
End If

End Sub

Private Sub Reporte()

On Error GoTo ErrorImpresion
    Dim oo As Object
    Dim strSql As String
    Dim codigo As String
    Dim mes As String
    Dim ano As String
    Dim rsTemporal As New ADODB.Recordset
    codigo = dcAlmacen.BoundText
    ano = Format(dtpAnoMesCierre.Value, "YYYY")
    mes = Format(dtpAnoMesCierre.Value, "MM")

    Me.MousePointer = vbHourglass
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\Rpt_muestra_valorizaciones_envios_tejeduria.xlt"
    oo.Visible = True
    Dim urlImagen As String
    urlImagen = DevuelveCampo("select ruta_logo from seguridad..seg_empresas where cod_Empresa='" & vemp & "'", cCONNECT)
    strSql = "exec hi_muestra_valorizaciones_envios_tejeduria '" & codigo & "','" & ano & "','" & mes & "'"
    Set rsTemporal = CargarRecordSetDesconectado(strSql, cCONNECT)

    oo.Run "REPORTE", rsTemporal, urlImagen, dcAlmacen.Text, Format(dtpAnoMesCierre.Value, "MM - YYYY"), cboTipoCierre.Text
    Screen.MousePointer = vbNormal
    oo.Visible = True
    Set oo = Nothing
    Me.MousePointer = vbNormal
    Exit Sub
ErrorImpresion:
    Me.MousePointer = vbNormal
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte" & err.Description, vbCritical, "Impresion"
End Sub


Private Sub cmdImprimir_Click()
Call Reporte
End Sub








Private Sub Form_Load()
    cboTipoCierre.ListIndex = 0
    dtpAnoMesCierre.Value = Date
    CargaAlmacen
    ChkPro.Value = 0
    FraPro.Visible = False
End Sub

Private Sub dcAlmacen_Click(Area As Integer)
    If Area <> 2 Then Exit Sub
    Dim oRs As New Recordset
    
    strSql = "EXEC hi_muestra_siguiente_ano_mes_cierre_costos  '" & dcAlmacen.BoundText & "'"
    Set oRs.DataSource = CargarRecordSetDesconectado(strSql, cCONNECT)
    txtAnoMes = oRs.Fields(0).Value & "/" & oRs.Fields(1).Value
    dtpAnoMesCierre.Value = "01/" & oRs.Fields(1).Value & "/" & oRs.Fields(0).Value
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    On Error Resume Next
    If Len(Trim(dcAlmacen.Text)) = 0 And UCase(Trim(ActionName)) <> "KAACSEHI" Then
        MsgBox "Indique un almacén......", vbExclamation
        Exit Sub
    End If
    If UCase(Trim(ActionName)) <> "ACEPTAR" Then
        lblAlmacenReportes = Space(5) & dcAlmacen.Text & "[ " & dcAlmacen.BoundText & " ]"
        dtpAnoMes.Value = "01/" & Right(txtAnoMes, 2) & "/" & Left(txtAnoMes, 4)
    End If
    
    
    Select Case UCase(Trim(ActionName))
        Case "ACEPTAR"
            Call CerrarAlmacen
        Case "IMPRIMIR"
            bOPCION = 0
            famReportes.Visible = True
        Case "IMPREPGAPRO":
            bOPCION = 1
            famReportes.Visible = True
        Case "OBSERVACIONES":
            bOPCION = 2
            famReportes.Visible = True
        Case "COMSTKCONVSSTKMOV"
            bOPCION = 3
            lblAlmacenCom.Caption = Space(5) & dcAlmacen.Text & "[ " & dcAlmacen.BoundText & " ]"
            txtOT_Com.Text = ""
            txtSecuencia_Com.Text = ""
            txtOT_Com.SetFocus
            famComparacionStkConVsStkMov.Visible = True
        Case "KAACSEHI"
            Reporte3
            
        Case "MATAUXTRANS"
            If dcAlmacen.BoundText = "20" Then
                Reporte_Mat_Aux
            Else
                MsgBox ("El reporte no es valido para este Almacén")
            End If
            
    End Select
End Sub
Private Sub Reporte_Mat_Aux()
   On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
    Dim strSql As String
    
    
    
    strSql = "costos_hilanderia_ver_servicios_hilatura_aux_transporte_mensual '" & Year(dtpAnoMesCierre.Value) & "','" & Month(dtpAnoMesCierre.Value) & "'"


    Set oRs = CargarRecordSetDesconectado(strSql, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
        Exit Sub
    End If
    
    Dim oo As Object
    Dim sRutaLogo As String, sTitulo As String
    
    Set oo = CreateObject("excel.application")
    strSql = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSql, cCONNECT)
    oo.Workbooks.Open vRuta & "\rptMat_Aux_Transpo.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    
    oo.Run "reporte", sRutaLogo, oRs, "AÑO : " & Year(dtpAnoMesCierre.Value) & "   MES : " & UCase(MonthName(Month(dtpAnoMesCierre.Value)))
    
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    On Error Resume Next
    If UCase(Trim(ActionName)) <> "CANCELAR" And UCase(Trim(ActionName)) <> "SALIR" Then
        If Len(Trim(dcAlmacen.Text)) = 0 Then
            MsgBox "Indique un almacén......", vbExclamation
            Exit Sub
        End If
    End If
    
    lblAlmacenReportes = Space(5) & dcAlmacen.Text & "[ " & dcAlmacen.BoundText & " ]"
    dtpAnoMes.Value = "01/" & Right(txtAnoMes, 2) & "/" & Left(txtAnoMes, 4)
    
    lblAlmacen = Space(5) & dcAlmacen.Text & "[ " & dcAlmacen.BoundText & " ]"
    dtpAnoMesKDX.Value = "01/" & Right(txtAnoMes, 2) & "/" & Left(txtAnoMes, 4)
    
    lblAlmaenCambioFec = Space(5) & dcAlmacen.Text & "[ " & dcAlmacen.BoundText & " ]"
    
    Select Case UCase(Trim(ActionName))
        Case "KARDEXOTSEC"
            bOPCION = 3
            Call ImprimirREPORTES
        Case "DESPTEJVAL"
            bOPCION = 4
            famReportes.Visible = True
        Case "ESSINFAC"
            bOPCION = 5
            famReportes.Visible = True
        Case "MODFECMOV"
            famModificarFechaMov.Visible = True
            txtMovimiento.SetFocus
        Case "DETACOS"
            frmdinero.Visible = True
            
        Case "DEVTEJVALORIZAR"
        ImprimirReporte
         
            
        Case "SALIR"
         Unload Me
    End Select
End Sub

Sub Reporte3()
On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
    Dim speriodo As String, sOpcion As String
    Dim sTitulo As String
    
    sAno = CStr(Year(dtpAnoMesCierre.Value))
    sMes = Right("00" & CStr(Month(dtpAnoMesCierre.Value)), 2)
    
        sTitulo = "Fecha: " & sMes & " - " & sAno


    strSql = "EXEC COSTOS_KARDEX_ACUMULADO_SERVICIO_HILATURA_ENVIOS_RETORNOS  '" & sAno & "','" & sMes & "'"
    Set oRs = CargarRecordSetDesconectado(strSql, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos bajo los" & vbNewLine & "criterios indicados......", vbExclamation
        Exit Sub
    End If
    Dim oo As Object
    Dim sRutaLogo As String

    Set oo = CreateObject("excel.application")
    strSql = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSql, cCONNECT)
    oo.Workbooks.Open vRuta & "\RptKardexAcumServHilatura.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", sRutaLogo, oRs, sTitulo
    Set oo = Nothing
    
    Exit Sub
SALTO_ERROR:
        MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
    

End Sub
Sub Reporte2()
On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
    Dim speriodo As String, sOpcion As String
    Dim sTitulo As String
    
    sAno = CStr(Year(dtpAnoMesCierre.Value))
    sMes = Right("00" & CStr(Month(dtpAnoMesCierre.Value)), 2)
    
    If optdolares.Value = True Then
        sTitulo = "Importe en Dolares "
        sOpcion = "D"
    Else
        sTitulo = "Importe en Soles"
        sOpcion = "S"
    End If

    strSql = "EXEC COSTOS_DETALLE_SERVICIO_HILATURA_COMPOSICION_COSTO  '" & dcAlmacen.BoundText & "','" & sAno & "','" & sMes & "','" & sOpcion & "'"
    Set oRs = CargarRecordSetDesconectado(strSql, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos bajo los" & vbNewLine & "criterios indicados......", vbExclamation
        Exit Sub
    End If
    Dim oo As Object
    Dim sRutaLogo As String

    Set oo = CreateObject("excel.application")
    strSql = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSql, cCONNECT)
    oo.Workbooks.Open vRuta & "\RPTDetalleCosteoServicioHilatura.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", sRutaLogo, oRs, sTitulo
    Set oo = Nothing
    
    Exit Sub
SALTO_ERROR:
        MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
    

End Sub


Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
    Call Reporte2
Case "SALIR"
    frmdinero.Visible = False
End Select
End Sub



Private Sub txtCodHilado_GotFocus()
SelectionText txtCodHilado
End Sub

Private Sub txtCodHilado_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    buscaProcesoHilado
    cmdImprimirReportes.SetFocus
End If
End Sub

Private Sub buscaProcesoHilado()
On Error GoTo fin
Dim rstAux As ADODB.Recordset
Dim strSql As String
    strSql = "SELECT cod_proceso_hilado, descripcion FROM hi_proceso_hilado "
    txtCodHilado = Trim(txtCodHilado)
    txtDesHilado = Trim(txtDesHilado)
  

    With frmBusqGeneral4
        Set .oParent = Me
        .sQuery = strSql
        .Cargar_Datos
        codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If codigo <> "" And rstAux.RecordCount > 0 Then
            txtCodHilado = Trim(rstAux!cod_proceso_hilado)
            txtDesHilado = Trim(rstAux!Descripcion)

        End If
        
    End With
    Unload frmBusqGeneral4
    Set frmBusqGeneral4 = Nothing
    rstAux.Close
    Set rstAux = Nothing
Exit Sub
fin:
On Error Resume Next
    Unload frmBusqGeneral4
    Set frmBusqGeneral4 = Nothing
    rstAux.Close
    Set rstAux = Nothing
    MsgBox err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly
End Sub


Private Sub txtDesHilado_GotFocus()
SelectionText txtDesHilado
End Sub

Private Sub txtMovimiento_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        strSql = "SELECT ISNULL(CONVERT(VARCHAR,Fec_MovStk,103),'') FROM hi_movistk WHERE cod_almacen = '" & dcAlmacen.BoundText & "' AND Num_MovStk = '" & txtMovimiento.Text & " '"
        lblFecActual = DevuelveCampo(strSql, cCONNECT)
        dtpFecNueva.SetFocus
    End If
End Sub

Private Sub cmdCambiarFecha_Click()
    If Len(Trim(txtMovimiento)) = 0 Or Len(Trim(lblFecActual.Caption)) = 0 Then
        MsgBox "Faltan datos requeridos.....", vbExclamation
        Exit Sub
    End If
    If MsgBox("Desea reemplazar la fecha del movimiento indicado.....", vbQuestion + vbYesNo) = vbNo Then Exit Sub
    On Error GoTo SALTO_ERROR
    strSql = "EXEC COSTOS_HILANDERIA_CAMBIA_FECHA_MOVIMIENTO_STOCK '" & dcAlmacen.BoundText & "', '" & txtMovimiento & "', '" & dtpFecNueva.Value & "', '" & vusu & "', '" & ComputerName & "'"
    Call ExecuteSQL(cCONNECT, strSql)
    Exit Sub
    
SALTO_ERROR:
    MsgBox err.Description, vbCritical
End Sub

Private Sub cmdCancelarCambioFecha_Click()
    txtMovimiento = Empty
    lblFecActual.Caption = Empty
    dtpFecNueva.Value = Date
    famModificarFechaMov.Visible = False
End Sub

Private Sub cmdImprimirReportes_Click()
    Call ImprimirREPORTES
End Sub

Private Sub cmdCancelarReportes_Click()
    famReportes.Visible = False
End Sub

Private Sub txtOT_Com_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtSecuencia_Com.SetFocus
End Sub

Private Sub txtSecuencia_Com_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then cmdImprimir04.SetFocus
End Sub

Private Sub txtOT_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtSecuencia.SetFocus
End Sub

Private Sub TxtSecuencia_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then cmdImprimir03.SetFocus
End Sub

Private Sub cmdCancelar03_Click()
    famKardexporOT.Visible = False
End Sub

Private Sub ImprimirREPORTES()
    sAno = Year(dtpAnoMes.Value)
    sMes = Right("00" & CStr(Month(dtpAnoMes.Value)), 2)
    Select Case bOPCION
        Case 0: Call IMPRIMIR
        Case 1: Call Imprimir_01
        Case 2: Call Imprimir_02
        Case 3
            famKardexporOT.Visible = True
            txtOT.SetFocus
        Case 4: Call Imprimir_04
        Case 5: Call Imprimir_05
    End Select
End Sub

'**************************************************************************************************************************************************************************************************************************************************
'==> PROCESOS
'**************************************************************************************************************************************************************************************************************************************************
Private Sub CerrarAlmacen()
    On Error GoTo SALTO_ERROR
    Dim Rs As ADODB.Recordset
    
    If Len(Trim(txtAnoMes)) = 0 Then
        MsgBox "Vuelva a seleccionar el almacén por favor......", vbExclamation
        Exit Sub
    End If
      
    sAno = CStr(Year(dtpAnoMesCierre.Value))
    sMes = Right("00" & CStr(Month(dtpAnoMesCierre.Value)), 2)
    sTipo = Left(cboTipoCierre, 1)
    
    strSql = "select Tip_Presentacion,flg_fibra_tenida from HI_ALMACEN where cod_almacen='" & dcAlmacen.BoundText & "'"
    Set Rs = CargarRecordSetDesconectado(strSql, cCONNECT)
    
    If Rs.RecordCount > 0 Then
        If Trim(Rs!Tip_Presentacion) = "T" Then
            If Trim(Rs!flg_fibra_tenida) = "S" Then
                strSql = "EXEC COSTOS_CIERRA_ALMACEN_26_FIBRA_TENIDA_INTERNA '" & dcAlmacen.BoundText & "', '" & sAno & "', '" & sMes & "', '" & sTipo & "'"
            Else 'Almacen 30
                strSql = "EXEC COSTOS_CIERRE_VALORIZADO_MENSUAL_ALMACEN_HILADOS_color_APT '" & dcAlmacen.BoundText & "', '" & sAno & "', '" & sMes & "', '" & sTipo & "'"
            End If
        Else
            strSql = "EXEC COSTOS_CIERRE_VALORIZADO_MENSUAL_ALMACEN_HILADOS_APT '" & dcAlmacen.BoundText & "', '" & sAno & "', '" & sMes & "', '" & sTipo & "'"
        End If
    Else
        MsgBox "Almacen no válido", vbExclamation, "Almacen"
    End If
    
'    If dcAlmacen.BoundText = "30" Then
'        strSql = "EXEC COSTOS_CIERRE_VALORIZADO_MENSUAL_ALMACEN_HILADOS_color_APT '" & dcAlmacen.BoundText & "', '" & sAno & "', '" & sMes & "', '" & sTipo & "'"
'    Else
'        strSql = "EXEC COSTOS_CIERRE_VALORIZADO_MENSUAL_ALMACEN_HILADOS_APT '" & dcAlmacen.BoundText & "', '" & sAno & "', '" & sMes & "', '" & sTipo & "'"
'    End If
    Call ExecuteSQL(cCONNECT, strSql)
    MsgBox "Cierre correctamente ejecutado.......", vbInformation
    Exit Sub
    
SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, "Cargar Almacenes"
End Sub


Private Sub CargaAlmacen()
    On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
        
    strSql = "select Cod_Almacen, Nom_Almacen from hi_almacen where tip_item = 'h'"
    Set oRs = CargarRecordSetDesconectado(strSql, cCONNECT)
    With dcAlmacen
        Set .RowSource = oRs
        .ListField = "Nom_Almacen"
        .BoundColumn = "Cod_Almacen"
    End With
    Exit Sub
    
SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, "Cargar Almacenes"
End Sub

'**************************************************************************************************************************************************************************************************************************************************
'==> IMPRESIONES
'**************************************************************************************************************************************************************************************************************************************************
Private Sub IMPRIMIR()
    On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
 
    strSql = "exec CO_MUESTRA_GASTOS_MO_HILADERIA_PROCESO_SOLES '" & sAno & "', '" & sMes & "'"
    Set oRs = CargarRecordSetDesconectado(strSql, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
        Exit Sub
    End If

    Dim oo As Object
    Dim sRutaLogo As String, sTitulo As String

    Set oo = CreateObject("excel.application")
    strSql = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSql, cCONNECT)
    oo.Workbooks.Open vRuta & "\rptHilanderiaGastosMO.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    sTitulo = "[ Ano/Mes : " & sAno & "/" & sMes & "]"
    oo.Run "reporte", sRutaLogo, oRs, sTitulo
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Private Sub Imprimir_01()
    On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
  
    strSql = "exec costos_hilanderia_emite_reporte_costos_produccion '" & dcAlmacen.BoundText & "', '" & sAno & "', '" & sMes & "','','" & txtCodHilado.Text & "'"
    Set oRs = CargarRecordSetDesconectado(strSql, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
        Exit Sub
    End If

    Dim oo As Object
    Dim sRutaLogo As String, sTitulo As String

    Set oo = CreateObject("excel.application")
    strSql = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSql, cCONNECT)
    oo.Workbooks.Open vRuta & "\rptCostoProduccionHilanderia.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    sTitulo = "[ almacen : " & dcAlmacen.Text & " ] - [ Ano/Mes : " & sAno & "/" & sMes & "]"
    oo.Run "reporte", sRutaLogo, oRs, sTitulo
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Private Sub Imprimir_02()
    On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
  
    strSql = "exec costos_hilanderia_observaciones_cierre_valorizado '" & dcAlmacen.BoundText & "', '" & sAno & "', '" & sMes & "'"
    Set oRs = CargarRecordSetDesconectado(strSql, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
        Exit Sub
    End If

    Dim oo As Object
    Dim sRutaLogo As String, sAlmacen As String

    Set oo = CreateObject("excel.application")
    strSql = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSql, cCONNECT)
    oo.Workbooks.Open vRuta & "\rptCostosHilanderiaCierreValorizado.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    sAlmacen = dcAlmacen.Text & "[ " & dcAlmacen.BoundText & " ]"
    oo.Run "reporte", sRutaLogo, oRs, sAlmacen, sAno & "/" & sMes
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub



Private Sub cmdImprimir03_Click()
    On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset

    sAno = Year(dtpAnoMesKDX.Value)
    sMes = Right("00" & CStr(Month(dtpAnoMesKDX.Value)), 2)
    strSql = "exec costos_hilanderia_muestra_kardex_hilados_apt_mensual '" & dcAlmacen.BoundText & "', '" & sAno & "', '" & sMes & "', '" & txtOT & "'," & txtSecuencia
    Set oRs = CargarRecordSetDesconectado(strSql, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
        Exit Sub
    End If

    Dim oo As Object
    Dim sRutaLogo As String
       
    Set oo = CreateObject("excel.application")
    strSql = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSql, cCONNECT)
    oo.Workbooks.Open vRuta & "\rptKardexporOTSEC.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", sRutaLogo, oRs, lblAlmacen, sAno & "/" & sMes, txtOT, txtSecuencia
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub Imprimir_04()
    On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
  
    strSql = "exec COSTOS_HILanderia_envios_tejeduria_sin_valorizacion '" & dcAlmacen.BoundText & "', '" & sAno & "', '" & sMes & "'"
    Set oRs = CargarRecordSetDesconectado(strSql, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
        Exit Sub
    End If

    Dim oo As Object
    Dim sRutaLogo As String, sAlmacen As String

    Set oo = CreateObject("excel.application")
    strSql = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSql, cCONNECT)
    oo.Workbooks.Open vRuta & "\rptDespachosTejeduriaSinValorizacion.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    sAlmacen = dcAlmacen.Text & "[ " & dcAlmacen.BoundText & " ]"
    oo.Run "reporte", sRutaLogo, oRs, sAlmacen, sAno & "/" & sMes
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub Imprimir_05()
    On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
  
    strSql = "EXEC costos_hilanderia_entradas_servicios_sin_valorizar '" & dcAlmacen.BoundText & "', '" & sAno & "', '" & sMes & "'"
    Set oRs = CargarRecordSetDesconectado(strSql, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
        Exit Sub
    End If

    Dim oo As Object
    Dim sRutaLogo As String, sAlmacen As String

    Set oo = CreateObject("excel.application")
    strSql = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSql, cCONNECT)
    oo.Workbooks.Open vRuta & "\rptEntradasServiciosSinValorizar.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    sAlmacen = dcAlmacen.Text & "[ " & dcAlmacen.BoundText & " ]"
    oo.Run "reporte", sRutaLogo, oRs, sAlmacen, sAno & "/" & sMes
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub cmdImprimir04_Click()
    On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
  
    strSql = "EXEC HI_COMPARA_STOCKS_CIERRES_ON_LINE '" & dcAlmacen.BoundText & "', '" & txtOT_Com.Text & "', " & CStr(Val(txtSecuencia_Com))
    
    Set oRs = CargarRecordSetDesconectado(strSql, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
        Exit Sub
    End If

    Dim oo As Object
    Dim sRutaLogo As String, sAlmacen As String

    Set oo = CreateObject("excel.application")
    strSql = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSql, cCONNECT)
    oo.Workbooks.Open vRuta & "\rptComparacionStkConVsStkMov.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", sRutaLogo, oRs, UCase(lblAlmacenCom.Caption), Trim(txtOT_Com.Text), Trim(txtSecuencia_Com.Text)
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Private Sub cmdCancelar04_Click()
    famComparacionStkConVsStkMov.Visible = False
End Sub


Public Sub ImprimirReporte()
 On Error GoTo ErrorImpresion
 Dim oo As Object
 
Dim Adors1 As New ADODB.Recordset
Dim rutaLogo As String
rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)

sAno = CStr(Year(dtpAnoMesCierre.Value))
sMes = Right("00" & CStr(Month(dtpAnoMesCierre.Value)), 2)

strSql = " EXEC COSTOS_HILADOS_MUESTRA_DEVOLUCIONES_TEJEDURIA_SIN_VALOR '" & sAno & "','" & sMes & "'"

Set Adors1 = CargarRecordSetDesconectado(strSql, cCONNECT)

Set oo = CreateObject("Excel.Application")
    oo.Workbooks.Open vRuta & "\Rpt_Dev_Tejeduria_Sin_Valorizar.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "Reporte", Adors1, rutaLogo, sAno, sMes
Set oo = Nothing
 

Exit Sub
ErrorImpresion:

   Screen.MousePointer = vbNormal
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte" & err.Description, vbCritical, "Impresion"
End Sub
