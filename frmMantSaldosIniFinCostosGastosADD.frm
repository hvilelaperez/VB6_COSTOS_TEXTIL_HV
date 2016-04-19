VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmMantSaldosIniFinCostosGastosADD 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Mantenimiento Saldos Iniciales/Finales Costos y Gastos"
   ClientHeight    =   9960
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8610
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9960
   ScaleWidth      =   8610
   StartUpPosition =   1  'CenterOwner
   Begin FunctionsButtons.FunctButt fnbOpe 
      Height          =   510
      Left            =   3240
      TabIndex        =   41
      Top             =   9420
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmMantSaldosIniFinCostosGastosADD.frx":0000
      Orientacion     =   0
      Style           =   1
      Language        =   1
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame22 
      Caption         =   "Materiales Auxiliares"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000D&
      Height          =   885
      Left            =   120
      TabIndex        =   106
      Top             =   8385
      Width           =   8325
      Begin VB.Frame Frame3 
         Caption         =   "Dolares"
         Height          =   585
         Index           =   7
         Left            =   4170
         TabIndex        =   110
         Top             =   210
         Width           =   4095
         Begin VB.TextBox txtImporte_Dolares_MatAux_Inicial 
            Height          =   285
            Left            =   690
            TabIndex        =   39
            Text            =   "0"
            Top             =   195
            Width           =   1335
         End
         Begin VB.TextBox txtImporte_Dolares_MatAux_Final 
            Height          =   285
            Left            =   2670
            TabIndex        =   40
            Text            =   "0"
            Top             =   195
            Width           =   1335
         End
         Begin VB.Label Label41 
            AutoSize        =   -1  'True
            Caption         =   "Inicial :"
            Height          =   195
            Left            =   150
            TabIndex        =   112
            Top             =   240
            Width           =   495
         End
         Begin VB.Label Label40 
            AutoSize        =   -1  'True
            Caption         =   "Final :"
            Height          =   195
            Left            =   2145
            TabIndex        =   111
            Top             =   240
            Width           =   420
         End
      End
      Begin VB.Frame Frame23 
         Caption         =   "Soles"
         Height          =   585
         Left            =   60
         TabIndex        =   107
         Top             =   210
         Width           =   4095
         Begin VB.TextBox txtImporte_Soles_MatAux_Final 
            Height          =   285
            Left            =   2670
            TabIndex        =   38
            Text            =   "0"
            Top             =   195
            Width           =   1335
         End
         Begin VB.TextBox txtImporte_Soles_MatAux_Inicial 
            Height          =   285
            Left            =   690
            TabIndex        =   37
            Text            =   "0"
            Top             =   195
            Width           =   1335
         End
         Begin VB.Label Label39 
            AutoSize        =   -1  'True
            Caption         =   "Final :"
            Height          =   195
            Left            =   2145
            TabIndex        =   109
            Top             =   240
            Width           =   420
         End
         Begin VB.Label Label38 
            AutoSize        =   -1  'True
            Caption         =   "Inicial :"
            Height          =   195
            Left            =   150
            TabIndex        =   108
            Top             =   240
            Width           =   495
         End
      End
   End
   Begin VB.Frame Frame20 
      Caption         =   "Repuestos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000D&
      Height          =   885
      Left            =   120
      TabIndex        =   99
      Top             =   7500
      Width           =   8325
      Begin VB.Frame Frame3 
         Caption         =   "Dolares"
         Height          =   585
         Index           =   6
         Left            =   4170
         TabIndex        =   103
         Top             =   210
         Width           =   4095
         Begin VB.TextBox txtImporte_Dolares_Repuestos_Inicial 
            Height          =   285
            Left            =   690
            TabIndex        =   35
            Text            =   "0"
            Top             =   195
            Width           =   1335
         End
         Begin VB.TextBox txtImporte_Dolares_Repuestos_Final 
            Height          =   285
            Left            =   2670
            TabIndex        =   36
            Text            =   "0"
            Top             =   195
            Width           =   1335
         End
         Begin VB.Label Label37 
            AutoSize        =   -1  'True
            Caption         =   "Inicial :"
            Height          =   195
            Left            =   150
            TabIndex        =   105
            Top             =   240
            Width           =   495
         End
         Begin VB.Label Label36 
            AutoSize        =   -1  'True
            Caption         =   "Final :"
            Height          =   195
            Left            =   2145
            TabIndex        =   104
            Top             =   240
            Width           =   420
         End
      End
      Begin VB.Frame Frame21 
         Caption         =   "Soles"
         Height          =   585
         Left            =   60
         TabIndex        =   100
         Top             =   210
         Width           =   4095
         Begin VB.TextBox txtImporte_Soles_Repuestos_Final 
            Height          =   285
            Left            =   2670
            TabIndex        =   34
            Text            =   "0"
            Top             =   195
            Width           =   1335
         End
         Begin VB.TextBox txtImporte_Soles_Repuestos_Inicial 
            Height          =   285
            Left            =   690
            TabIndex        =   33
            Text            =   "0"
            Top             =   195
            Width           =   1335
         End
         Begin VB.Label Label35 
            AutoSize        =   -1  'True
            Caption         =   "Final :"
            Height          =   195
            Left            =   2145
            TabIndex        =   102
            Top             =   240
            Width           =   420
         End
         Begin VB.Label Label34 
            AutoSize        =   -1  'True
            Caption         =   "Inicial :"
            Height          =   195
            Left            =   150
            TabIndex        =   101
            Top             =   240
            Width           =   495
         End
      End
   End
   Begin VB.Frame Frame18 
      Caption         =   "Suministros"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000D&
      Height          =   885
      Left            =   120
      TabIndex        =   92
      Top             =   6615
      Width           =   8325
      Begin VB.Frame Frame19 
         Caption         =   "Soles"
         Height          =   585
         Left            =   60
         TabIndex        =   96
         Top             =   210
         Width           =   4095
         Begin VB.TextBox txtImporte_Soles_Suministros_Inicial 
            Height          =   285
            Left            =   690
            TabIndex        =   29
            Text            =   "0"
            Top             =   195
            Width           =   1335
         End
         Begin VB.TextBox txtImporte_Soles_Suministros_Final 
            Height          =   285
            Left            =   2670
            TabIndex        =   30
            Text            =   "0"
            Top             =   195
            Width           =   1335
         End
         Begin VB.Label Label33 
            AutoSize        =   -1  'True
            Caption         =   "Inicial :"
            Height          =   195
            Left            =   150
            TabIndex        =   98
            Top             =   240
            Width           =   495
         End
         Begin VB.Label Label32 
            AutoSize        =   -1  'True
            Caption         =   "Final :"
            Height          =   195
            Left            =   2145
            TabIndex        =   97
            Top             =   240
            Width           =   420
         End
      End
      Begin VB.Frame Frame3 
         Caption         =   "Dolares"
         Height          =   585
         Index           =   5
         Left            =   4170
         TabIndex        =   93
         Top             =   210
         Width           =   4095
         Begin VB.TextBox txtImporte_Dolares_Suministros_Final 
            Height          =   285
            Left            =   2670
            TabIndex        =   32
            Text            =   "0"
            Top             =   195
            Width           =   1335
         End
         Begin VB.TextBox txtImporte_Dolares_Suministros_Inicial 
            Height          =   285
            Left            =   690
            TabIndex        =   31
            Text            =   "0"
            Top             =   195
            Width           =   1335
         End
         Begin VB.Label Label31 
            AutoSize        =   -1  'True
            Caption         =   "Final :"
            Height          =   195
            Left            =   2145
            TabIndex        =   95
            Top             =   240
            Width           =   420
         End
         Begin VB.Label Label30 
            AutoSize        =   -1  'True
            Caption         =   "Inicial :"
            Height          =   195
            Left            =   150
            TabIndex        =   94
            Top             =   240
            Width           =   495
         End
      End
   End
   Begin VB.Frame Frame16 
      Caption         =   "Envases"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000D&
      Height          =   885
      Left            =   120
      TabIndex        =   85
      Top             =   5730
      Width           =   8325
      Begin VB.Frame Frame17 
         Caption         =   "Soles"
         Height          =   585
         Left            =   60
         TabIndex        =   89
         Top             =   210
         Width           =   4095
         Begin VB.TextBox txtImporte_Soles_Envases_Inicial 
            Height          =   285
            Left            =   690
            TabIndex        =   25
            Text            =   "0"
            Top             =   195
            Width           =   1335
         End
         Begin VB.TextBox txtImporte_Soles_Envases_Final 
            Height          =   285
            Left            =   2670
            TabIndex        =   26
            Text            =   "0"
            Top             =   195
            Width           =   1335
         End
         Begin VB.Label Label29 
            AutoSize        =   -1  'True
            Caption         =   "Inicial :"
            Height          =   195
            Left            =   150
            TabIndex        =   91
            Top             =   240
            Width           =   495
         End
         Begin VB.Label Label28 
            AutoSize        =   -1  'True
            Caption         =   "Final :"
            Height          =   195
            Left            =   2145
            TabIndex        =   90
            Top             =   240
            Width           =   420
         End
      End
      Begin VB.Frame Frame3 
         Caption         =   "Dolares"
         Height          =   585
         Index           =   4
         Left            =   4170
         TabIndex        =   86
         Top             =   210
         Width           =   4095
         Begin VB.TextBox txtImporte_Dolares_Envases_Final 
            Height          =   285
            Left            =   2670
            TabIndex        =   28
            Text            =   "0"
            Top             =   195
            Width           =   1335
         End
         Begin VB.TextBox txtImporte_Dolares_Envases_Inicial 
            Height          =   285
            Left            =   690
            TabIndex        =   27
            Text            =   "0"
            Top             =   195
            Width           =   1335
         End
         Begin VB.Label Label27 
            AutoSize        =   -1  'True
            Caption         =   "Final :"
            Height          =   195
            Left            =   2145
            TabIndex        =   88
            Top             =   240
            Width           =   420
         End
         Begin VB.Label Label26 
            AutoSize        =   -1  'True
            Caption         =   "Inicial :"
            Height          =   195
            Left            =   150
            TabIndex        =   87
            Top             =   240
            Width           =   495
         End
      End
   End
   Begin VB.Frame Frame14 
      Caption         =   "Gastos Fabricacion"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000D&
      Height          =   885
      Left            =   120
      TabIndex        =   78
      Top             =   4845
      Width           =   8325
      Begin VB.Frame Frame15 
         Caption         =   "Soles"
         Height          =   585
         Left            =   60
         TabIndex        =   82
         Top             =   210
         Width           =   4095
         Begin VB.TextBox txtImporte_Soles_GF_Inicial 
            Height          =   285
            Left            =   690
            TabIndex        =   21
            Text            =   "0"
            Top             =   195
            Width           =   1335
         End
         Begin VB.TextBox txtImporte_Soles_GF_Final 
            Height          =   285
            Left            =   2670
            TabIndex        =   22
            Text            =   "0"
            Top             =   195
            Width           =   1335
         End
         Begin VB.Label Label25 
            AutoSize        =   -1  'True
            Caption         =   "Inicial :"
            Height          =   195
            Left            =   150
            TabIndex        =   84
            Top             =   240
            Width           =   495
         End
         Begin VB.Label Label24 
            AutoSize        =   -1  'True
            Caption         =   "Final :"
            Height          =   195
            Left            =   2145
            TabIndex        =   83
            Top             =   240
            Width           =   420
         End
      End
      Begin VB.Frame Frame3 
         Caption         =   "Dolares"
         Height          =   585
         Index           =   3
         Left            =   4170
         TabIndex        =   79
         Top             =   210
         Width           =   4095
         Begin VB.TextBox txtImporte_Dolares_GF_Final 
            Height          =   285
            Left            =   2670
            TabIndex        =   24
            Text            =   "0"
            Top             =   195
            Width           =   1335
         End
         Begin VB.TextBox txtImporte_Dolares_GF_Inicial 
            Height          =   285
            Left            =   690
            TabIndex        =   23
            Text            =   "0"
            Top             =   195
            Width           =   1335
         End
         Begin VB.Label Label23 
            AutoSize        =   -1  'True
            Caption         =   "Final :"
            Height          =   195
            Left            =   2145
            TabIndex        =   81
            Top             =   240
            Width           =   420
         End
         Begin VB.Label Label22 
            AutoSize        =   -1  'True
            Caption         =   "Inicial :"
            Height          =   195
            Left            =   150
            TabIndex        =   80
            Top             =   240
            Width           =   495
         End
      End
   End
   Begin VB.Frame Frame12 
      Caption         =   "Otros Indirectos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000D&
      Height          =   885
      Left            =   120
      TabIndex        =   71
      Top             =   3960
      Width           =   8325
      Begin VB.Frame Frame13 
         Caption         =   "Soles"
         Height          =   585
         Left            =   60
         TabIndex        =   75
         Top             =   210
         Width           =   4095
         Begin VB.TextBox txtImporte_Soles_OI_Inicial 
            Height          =   285
            Left            =   690
            TabIndex        =   17
            Text            =   "0"
            Top             =   195
            Width           =   1335
         End
         Begin VB.TextBox txtImporte_Soles_OI_Final 
            Height          =   285
            Left            =   2670
            TabIndex        =   18
            Text            =   "0"
            Top             =   195
            Width           =   1335
         End
         Begin VB.Label Label21 
            AutoSize        =   -1  'True
            Caption         =   "Inicial :"
            Height          =   195
            Left            =   150
            TabIndex        =   77
            Top             =   240
            Width           =   495
         End
         Begin VB.Label Label20 
            AutoSize        =   -1  'True
            Caption         =   "Final :"
            Height          =   195
            Left            =   2145
            TabIndex        =   76
            Top             =   240
            Width           =   420
         End
      End
      Begin VB.Frame Frame3 
         Caption         =   "Dolares"
         Height          =   585
         Index           =   2
         Left            =   4170
         TabIndex        =   72
         Top             =   210
         Width           =   4095
         Begin VB.TextBox txtImporte_Dolares_OI_Final 
            Height          =   285
            Left            =   2670
            TabIndex        =   20
            Text            =   "0"
            Top             =   195
            Width           =   1335
         End
         Begin VB.TextBox txtImporte_Dolares_OI_Inicial 
            Height          =   285
            Left            =   690
            TabIndex        =   19
            Text            =   "0"
            Top             =   195
            Width           =   1335
         End
         Begin VB.Label Label19 
            AutoSize        =   -1  'True
            Caption         =   "Final :"
            Height          =   195
            Left            =   2145
            TabIndex        =   74
            Top             =   240
            Width           =   420
         End
         Begin VB.Label Label18 
            AutoSize        =   -1  'True
            Caption         =   "Inicial :"
            Height          =   195
            Left            =   150
            TabIndex        =   73
            Top             =   240
            Width           =   495
         End
      End
   End
   Begin VB.Frame Frame10 
      Caption         =   "Depreciacion"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000D&
      Height          =   885
      Left            =   120
      TabIndex        =   64
      Top             =   3075
      Width           =   8325
      Begin VB.Frame Frame11 
         Caption         =   "Soles"
         Height          =   585
         Left            =   60
         TabIndex        =   68
         Top             =   210
         Width           =   4095
         Begin VB.TextBox txtImporte_Soles_Depr_Inicial 
            Height          =   285
            Left            =   690
            TabIndex        =   13
            Text            =   "0"
            Top             =   195
            Width           =   1335
         End
         Begin VB.TextBox txtImporte_Soles_Depr_Final 
            Height          =   285
            Left            =   2670
            TabIndex        =   14
            Text            =   "0"
            Top             =   195
            Width           =   1335
         End
         Begin VB.Label Label17 
            AutoSize        =   -1  'True
            Caption         =   "Inicial :"
            Height          =   195
            Left            =   150
            TabIndex        =   70
            Top             =   240
            Width           =   495
         End
         Begin VB.Label Label16 
            AutoSize        =   -1  'True
            Caption         =   "Final :"
            Height          =   195
            Left            =   2145
            TabIndex        =   69
            Top             =   240
            Width           =   420
         End
      End
      Begin VB.Frame Frame3 
         Caption         =   "Dolares"
         Height          =   585
         Index           =   1
         Left            =   4170
         TabIndex        =   65
         Top             =   210
         Width           =   4095
         Begin VB.TextBox txtImporte_Dolares_Depr_Final 
            Height          =   285
            Left            =   2670
            TabIndex        =   16
            Text            =   "0"
            Top             =   195
            Width           =   1335
         End
         Begin VB.TextBox txtImporte_Dolares_Depr_Inicial 
            Height          =   285
            Left            =   690
            TabIndex        =   15
            Text            =   "0"
            Top             =   195
            Width           =   1335
         End
         Begin VB.Label Label15 
            AutoSize        =   -1  'True
            Caption         =   "Final :"
            Height          =   195
            Left            =   2145
            TabIndex        =   67
            Top             =   240
            Width           =   420
         End
         Begin VB.Label Label14 
            AutoSize        =   -1  'True
            Caption         =   "Inicial :"
            Height          =   195
            Left            =   150
            TabIndex        =   66
            Top             =   240
            Width           =   495
         End
      End
   End
   Begin VB.Frame Frame7 
      Caption         =   "Energia"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000D&
      Height          =   885
      Left            =   120
      TabIndex        =   57
      Top             =   2190
      Width           =   8325
      Begin VB.Frame Frame9 
         Caption         =   "Soles"
         Height          =   585
         Left            =   60
         TabIndex        =   61
         Top             =   210
         Width           =   4095
         Begin VB.TextBox txtImporte_Soles_Energia_Inicial 
            Height          =   285
            Left            =   690
            TabIndex        =   9
            Text            =   "0"
            Top             =   195
            Width           =   1335
         End
         Begin VB.TextBox txtImporte_Soles_Energia_Final 
            Height          =   285
            Left            =   2670
            TabIndex        =   10
            Text            =   "0"
            Top             =   195
            Width           =   1335
         End
         Begin VB.Label Label13 
            AutoSize        =   -1  'True
            Caption         =   "Inicial :"
            Height          =   195
            Left            =   150
            TabIndex        =   63
            Top             =   240
            Width           =   495
         End
         Begin VB.Label Label12 
            AutoSize        =   -1  'True
            Caption         =   "Final :"
            Height          =   195
            Left            =   2145
            TabIndex        =   62
            Top             =   240
            Width           =   420
         End
      End
      Begin VB.Frame Frame8 
         Caption         =   "Dolares"
         Height          =   585
         Left            =   4170
         TabIndex        =   58
         Top             =   210
         Width           =   4095
         Begin VB.TextBox txtImporte_Dolares_Energia_Final 
            Height          =   285
            Left            =   2670
            TabIndex        =   12
            Text            =   "0"
            Top             =   195
            Width           =   1335
         End
         Begin VB.TextBox txtImporte_Dolares_Energia_Inicial 
            Height          =   285
            Left            =   690
            TabIndex        =   11
            Text            =   "0"
            Top             =   195
            Width           =   1335
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            Caption         =   "Final :"
            Height          =   195
            Left            =   2145
            TabIndex        =   60
            Top             =   240
            Width           =   420
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            Caption         =   "Inicial :"
            Height          =   195
            Left            =   150
            TabIndex        =   59
            Top             =   240
            Width           =   495
         End
      End
   End
   Begin VB.Frame Frame4 
      Caption         =   "Mano Obra InDirecta"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000D&
      Height          =   885
      Left            =   120
      TabIndex        =   50
      Top             =   1305
      Width           =   8325
      Begin VB.Frame Frame6 
         Caption         =   "Soles"
         Height          =   585
         Left            =   60
         TabIndex        =   54
         Top             =   210
         Width           =   4095
         Begin VB.TextBox txtImporte_Soles_MOI_Inicial 
            Height          =   285
            Left            =   690
            TabIndex        =   5
            Text            =   "0"
            Top             =   195
            Width           =   1335
         End
         Begin VB.TextBox txtImporte_Soles_MOI_Final 
            Height          =   285
            Left            =   2670
            TabIndex        =   6
            Text            =   "0"
            Top             =   195
            Width           =   1335
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Inicial :"
            Height          =   195
            Left            =   150
            TabIndex        =   56
            Top             =   240
            Width           =   495
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            Caption         =   "Final :"
            Height          =   195
            Left            =   2145
            TabIndex        =   55
            Top             =   240
            Width           =   420
         End
      End
      Begin VB.Frame Frame5 
         Caption         =   "Dolares"
         Height          =   585
         Left            =   4170
         TabIndex        =   51
         Top             =   210
         Width           =   4095
         Begin VB.TextBox txtImporte_Dolares_MOI_Final 
            Height          =   285
            Left            =   2670
            TabIndex        =   8
            Text            =   "0"
            Top             =   195
            Width           =   1335
         End
         Begin VB.TextBox txtImporte_Dolares_MOI_Inicial 
            Height          =   285
            Left            =   690
            TabIndex        =   7
            Text            =   "0"
            Top             =   195
            Width           =   1335
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "Final :"
            Height          =   195
            Left            =   2145
            TabIndex        =   53
            Top             =   240
            Width           =   420
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "Inicial :"
            Height          =   195
            Left            =   150
            TabIndex        =   52
            Top             =   240
            Width           =   495
         End
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Mano de Obra Directa"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000D&
      Height          =   885
      Left            =   120
      TabIndex        =   43
      Top             =   420
      Width           =   8325
      Begin VB.Frame Frame3 
         Caption         =   "Dolares"
         Height          =   585
         Index           =   0
         Left            =   4170
         TabIndex        =   47
         Top             =   210
         Width           =   4095
         Begin VB.TextBox txtImporte_Dolares_MO_Inicial 
            Height          =   285
            Left            =   690
            TabIndex        =   3
            Text            =   "0"
            Top             =   195
            Width           =   1335
         End
         Begin VB.TextBox txtImporte_Dolares_MO_Final 
            Height          =   285
            Left            =   2670
            TabIndex        =   4
            Text            =   "0"
            Top             =   195
            Width           =   1335
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Inicial :"
            Height          =   195
            Left            =   150
            TabIndex        =   49
            Top             =   240
            Width           =   495
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "Final :"
            Height          =   195
            Left            =   2145
            TabIndex        =   48
            Top             =   240
            Width           =   420
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Soles"
         Height          =   585
         Left            =   60
         TabIndex        =   44
         Top             =   210
         Width           =   4095
         Begin VB.TextBox txtImporte_Soles_MO_Final 
            Height          =   285
            Left            =   2670
            TabIndex        =   2
            Text            =   "0"
            Top             =   195
            Width           =   1335
         End
         Begin VB.TextBox txtImporte_Soles_MO_Inicial 
            Height          =   285
            Left            =   690
            TabIndex        =   1
            Text            =   "0"
            Top             =   195
            Width           =   1335
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "Final :"
            Height          =   195
            Left            =   2145
            TabIndex        =   46
            Top             =   240
            Width           =   420
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Inicial :"
            Height          =   195
            Left            =   150
            TabIndex        =   45
            Top             =   240
            Width           =   495
         End
      End
   End
   Begin VB.ComboBox cboProceso 
      Height          =   315
      Left            =   4050
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   90
      Width           =   4365
   End
   Begin VB.Label lblMes 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   2100
      TabIndex        =   116
      Top             =   120
      Width           =   795
   End
   Begin VB.Label Label43 
      AutoSize        =   -1  'True
      Caption         =   "Mes :"
      Height          =   195
      Left            =   1620
      TabIndex        =   115
      Top             =   150
      Width           =   390
   End
   Begin VB.Label lblAnio 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   690
      TabIndex        =   114
      Top             =   120
      Width           =   795
   End
   Begin VB.Label Label42 
      AutoSize        =   -1  'True
      Caption         =   "Año :"
      Height          =   195
      Left            =   210
      TabIndex        =   113
      Top             =   150
      Width           =   375
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Proceso"
      Height          =   195
      Left            =   3270
      TabIndex        =   42
      Top             =   150
      Width           =   585
   End
End
Attribute VB_Name = "frmMantSaldosIniFinCostosGastosADD"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public strAccion As String

Sub FillAlmacen()
Dim rstAux As ADODB.Recordset, strSql As String
    strSql = "SELECT Cod_Proceso_Hilado,Descripcion FROM Hi_Proceso_Hilado"
    Set rstAux = CargarRecordSetDesconectado(strSql, cCONNECT)
    cboProceso.Clear
    With rstAux
        If .RecordCount > 0 Then .MoveFirst
        Do Until .EOF
            cboProceso.AddItem !Cod_Proceso_Hilado & " " & !Descripcion
            .MoveNext
        Loop
        .Close
    End With
    If cboProceso.ListCount > 0 Then cboProceso.ListIndex = 0
    Set rstAux = Nothing
End Sub


Private Sub cboProceso_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub fnbOpe_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ACEPTAR"
    Call Guardar
Case "CANCELAR"
    Unload Me
End Select
End Sub

Sub Guardar()
On Error GoTo lblError
    Dim strSql As String
    VB.Screen.MousePointer = vbHourglass
    strSql = "EXEC COSTOS_HILANDERIA_ACTUALIZA_COSTOS_HILANDERIA_PROCESO_MO_GASTOS '" & strAccion & "','" & lblAnio.Caption & "','" & lblMes.Caption & "','" & Mid(Me.cboProceso.Text, 1, 2) & "'," & txtImporte_Soles_MO_Inicial.Text & " ,"
    strSql = strSql & "" & txtImporte_Soles_MO_Final.Text & "," & txtImporte_Dolares_MO_Inicial.Text & "," & txtImporte_Dolares_MO_Final.Text & "," & txtImporte_Soles_MOI_Inicial.Text & "," & txtImporte_Soles_MOI_Final.Text & ","
    strSql = strSql & "" & txtImporte_Dolares_MOI_Inicial.Text & "," & txtImporte_Dolares_MOI_Final.Text & ", " & txtImporte_Soles_Energia_Inicial.Text & ", " & txtImporte_Soles_Energia_Final.Text & "," & txtImporte_Dolares_Energia_Inicial.Text & ", "
    strSql = strSql & "" & txtImporte_Dolares_Energia_Final.Text & "," & txtImporte_Soles_Depr_Inicial.Text & "," & txtImporte_Soles_Depr_Final.Text & ", " & txtImporte_Dolares_Depr_Inicial.Text & "," & txtImporte_Dolares_Depr_Final.Text & "," & txtImporte_Soles_OI_Inicial.Text & ", "
    strSql = strSql & "" & txtImporte_Soles_OI_Final.Text & "," & txtImporte_Dolares_OI_Inicial.Text & ", " & txtImporte_Dolares_OI_Final.Text & ", " & txtImporte_Soles_GF_Inicial.Text & ", " & txtImporte_Soles_GF_Final.Text & ", " & txtImporte_Dolares_GF_Inicial.Text & ", "
    strSql = strSql & "" & txtImporte_Dolares_GF_Final.Text & "," & txtImporte_Soles_Envases_Inicial.Text & "," & txtImporte_Soles_Envases_Final.Text & "," & txtImporte_Dolares_Envases_Inicial.Text & ", " & txtImporte_Dolares_Envases_Final.Text & ", " & txtImporte_Soles_Suministros_Inicial.Text & ", "
    strSql = strSql & "" & txtImporte_Soles_Suministros_Final.Text & "," & txtImporte_Dolares_Suministros_Inicial.Text & ", " & txtImporte_Dolares_Suministros_Final.Text & "," & txtImporte_Soles_Repuestos_Inicial.Text & ", " & txtImporte_Soles_Repuestos_Final.Text & "," & txtImporte_Dolares_Repuestos_Inicial.Text & ","
    strSql = strSql & "" & txtImporte_Dolares_Repuestos_Final.Text & "," & txtImporte_Soles_MatAux_Inicial.Text & "," & txtImporte_Soles_MatAux_Final.Text & ", " & txtImporte_Dolares_MatAux_Inicial.Text & ", " & txtImporte_Dolares_MatAux_Final.Text & " "

    If MsgBox("¿Seguro que desea guardar los datos?", vbYesNo + vbQuestion, "Mensaje del Sistema") = vbNo Then Exit Sub

    ExecuteCommandSQL cCONNECT, strSql
    VB.Screen.MousePointer = 0
    MsgBox "Cambios realizados con éxito", vbInformation
    Unload Me
Exit Sub
lblError:
    VB.Screen.MousePointer = 0
    MsgBox err.Description, vbCritical, "Mensaje del Sistema"
End Sub
Private Sub Form_Load()
    Call FillAlmacen
End Sub

Private Sub txtImporte_Soles_MO_Inicial_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
Call SoloNumeros(txtImporte_Soles_MO_Inicial, KeyAscii, True, 2, 9)
End Sub
Private Sub txtImporte_Soles_MO_Final_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
Call SoloNumeros(txtImporte_Soles_MO_Final, KeyAscii, True, 2, 9)
End Sub
Private Sub txtImporte_Dolares_MO_Inicial_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
Call SoloNumeros(txtImporte_Dolares_MO_Inicial, KeyAscii, True, 2, 9)
End Sub
Private Sub txtImporte_Dolares_MO_Final_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
Call SoloNumeros(txtImporte_Dolares_MO_Final, KeyAscii, True, 2, 9)
End Sub
Private Sub txtImporte_Soles_MOI_Inicial_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
Call SoloNumeros(txtImporte_Soles_MOI_Inicial, KeyAscii, True, 2, 9)
End Sub
Private Sub txtImporte_Soles_MOI_Final_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
Call SoloNumeros(txtImporte_Soles_MOI_Final, KeyAscii, True, 2, 9)
End Sub
Private Sub txtImporte_Dolares_MOI_Inicial_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
Call SoloNumeros(txtImporte_Dolares_MOI_Inicial, KeyAscii, True, 2, 9)
End Sub
Private Sub txtImporte_Dolares_MOI_Final_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
Call SoloNumeros(txtImporte_Dolares_MOI_Final, KeyAscii, True, 2, 9)
End Sub
Private Sub txtImporte_Soles_Energia_Inicial_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
Call SoloNumeros(txtImporte_Soles_Energia_Inicial, KeyAscii, True, 2, 9)
End Sub
Private Sub txtImporte_Soles_Energia_Final_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
Call SoloNumeros(txtImporte_Soles_Energia_Final, KeyAscii, True, 2, 9)
End Sub
Private Sub txtImporte_Dolares_Energia_Inicial_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
Call SoloNumeros(txtImporte_Dolares_Energia_Inicial, KeyAscii, True, 2, 9)
End Sub
Private Sub txtImporte_Dolares_Energia_Final_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
Call SoloNumeros(txtImporte_Dolares_Energia_Final, KeyAscii, True, 2, 9)
End Sub
Private Sub txtImporte_Soles_Depr_Inicial_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
Call SoloNumeros(txtImporte_Soles_Depr_Inicial, KeyAscii, True, 2, 9)
End Sub
Private Sub txtImporte_Soles_Depr_Final_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
Call SoloNumeros(txtImporte_Soles_Depr_Final, KeyAscii, True, 2, 9)
End Sub
Private Sub txtImporte_Dolares_Depr_Inicial_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
Call SoloNumeros(txtImporte_Dolares_Depr_Inicial, KeyAscii, True, 2, 9)
End Sub
Private Sub txtImporte_Dolares_Depr_Final_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
Call SoloNumeros(txtImporte_Dolares_Depr_Final, KeyAscii, True, 2, 9)
End Sub
Private Sub txtImporte_Soles_OI_Inicial_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
Call SoloNumeros(txtImporte_Soles_OI_Inicial, KeyAscii, True, 2, 9)
End Sub
Private Sub txtImporte_Soles_OI_Final_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
Call SoloNumeros(txtImporte_Soles_OI_Final, KeyAscii, True, 2, 9)
End Sub
Private Sub txtImporte_Dolares_OI_Inicial_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
Call SoloNumeros(txtImporte_Dolares_OI_Inicial, KeyAscii, True, 2, 9)
End Sub
Private Sub txtImporte_Dolares_OI_Final_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
Call SoloNumeros(txtImporte_Dolares_OI_Final, KeyAscii, True, 2, 9)
End Sub
Private Sub txtImporte_Soles_GF_Inicial_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
Call SoloNumeros(txtImporte_Soles_GF_Inicial, KeyAscii, True, 2, 9)
End Sub
Private Sub txtImporte_Soles_GF_Final_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
Call SoloNumeros(txtImporte_Soles_GF_Final, KeyAscii, True, 2, 9)
End Sub
Private Sub txtImporte_Dolares_GF_Inicial_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
Call SoloNumeros(txtImporte_Dolares_GF_Inicial, KeyAscii, True, 2, 9)
End Sub
Private Sub txtImporte_Dolares_GF_Final_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
Call SoloNumeros(txtImporte_Dolares_GF_Final, KeyAscii, True, 2, 9)
End Sub
Private Sub txtImporte_Soles_Envases_Inicial_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
Call SoloNumeros(txtImporte_Soles_Envases_Inicial, KeyAscii, True, 2, 9)
End Sub
Private Sub txtImporte_Soles_Envases_Final_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
Call SoloNumeros(txtImporte_Soles_Envases_Final, KeyAscii, True, 2, 9)
End Sub
Private Sub txtImporte_Dolares_Envases_Inicial_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
Call SoloNumeros(txtImporte_Dolares_Envases_Inicial, KeyAscii, True, 2, 9)
End Sub
Private Sub txtImporte_Dolares_Envases_Final_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
Call SoloNumeros(txtImporte_Dolares_Envases_Final, KeyAscii, True, 2, 9)
End Sub
Private Sub txtImporte_Soles_Suministros_Inicial_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
Call SoloNumeros(txtImporte_Soles_Suministros_Inicial, KeyAscii, True, 2, 9)
End Sub
Private Sub txtImporte_Soles_Suministros_Final_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
Call SoloNumeros(txtImporte_Soles_Suministros_Final, KeyAscii, True, 2, 9)
End Sub
Private Sub txtImporte_Dolares_Suministros_Inicial_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
Call SoloNumeros(txtImporte_Dolares_Suministros_Inicial, KeyAscii, True, 2, 9)
End Sub
Private Sub txtImporte_Dolares_Suministros_Final_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
Call SoloNumeros(txtImporte_Dolares_Suministros_Final, KeyAscii, True, 2, 9)
End Sub
Private Sub txtImporte_Soles_Repuestos_Inicial_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
Call SoloNumeros(txtImporte_Soles_Repuestos_Inicial, KeyAscii, True, 2, 9)
End Sub
Private Sub txtImporte_Soles_Repuestos_Final_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
Call SoloNumeros(txtImporte_Soles_Repuestos_Final, KeyAscii, True, 2, 9)
End Sub
Private Sub txtImporte_Dolares_Repuestos_Inicial_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
Call SoloNumeros(txtImporte_Dolares_Repuestos_Inicial, KeyAscii, True, 2, 9)
End Sub
Private Sub txtImporte_Dolares_Repuestos_Final_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
Call SoloNumeros(txtImporte_Dolares_Repuestos_Final, KeyAscii, True, 2, 9)
End Sub
Private Sub txtImporte_Soles_MatAux_Inicial_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
Call SoloNumeros(txtImporte_Soles_MatAux_Inicial, KeyAscii, True, 2, 9)
End Sub
Private Sub txtImporte_Soles_MatAux_Final_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
Call SoloNumeros(txtImporte_Soles_MatAux_Final, KeyAscii, True, 2, 9)
End Sub
Private Sub txtImporte_Dolares_MatAux_Inicial_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
Call SoloNumeros(txtImporte_Dolares_MatAux_Inicial, KeyAscii, True, 2, 9)
End Sub
Private Sub txtImporte_Dolares_MatAux_Final_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
Call SoloNumeros(txtImporte_Dolares_MatAux_Final, KeyAscii, True, 2, 9)
End Sub

