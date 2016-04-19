VERSION 5.00
Begin VB.Form frmMenuPrincipal 
   Caption         =   "Form1"
   ClientHeight    =   10950
   ClientLeft      =   4380
   ClientTop       =   555
   ClientWidth     =   18210
   LinkTopic       =   "Form1"
   ScaleHeight     =   10950
   ScaleWidth      =   18210
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command190 
      Caption         =   "Provisiones Adicionales"
      Height          =   495
      Left            =   16320
      TabIndex        =   191
      Top             =   8040
      Width           =   1455
   End
   Begin VB.CommandButton Command189 
      Caption         =   "Orden de Trabajo Tintoreria"
      Height          =   615
      Left            =   16920
      TabIndex        =   190
      Top             =   1440
      Width           =   1215
   End
   Begin VB.CommandButton Command188 
      Caption         =   "Mantenimiento gastos administrativos"
      Height          =   975
      Left            =   16320
      TabIndex        =   189
      Top             =   9840
      Width           =   975
   End
   Begin VB.CommandButton Command187 
      Caption         =   "Cierre Consumo Tejeduria"
      Height          =   495
      Left            =   12000
      TabIndex        =   188
      Top             =   10440
      Width           =   1815
   End
   Begin VB.CommandButton Command186 
      Caption         =   "Costo Promedio Mensual"
      Height          =   375
      Left            =   10440
      TabIndex        =   187
      Top             =   3360
      Width           =   1695
   End
   Begin VB.CommandButton Command185 
      Caption         =   "Ingresos Valorizados por OP - Grupo"
      Height          =   975
      Left            =   15720
      TabIndex        =   186
      Top             =   1320
      Width           =   1095
   End
   Begin VB.CommandButton Command184 
      Caption         =   "Costos Hilados en Servicio Re-Enconado"
      Height          =   1095
      Left            =   15960
      TabIndex        =   185
      Top             =   8520
      Width           =   1215
   End
   Begin VB.CommandButton Command183 
      Caption         =   "SETEO PARAMETROS DISTRIBUCION COSTOS MANUFACTURA"
      Height          =   1215
      Left            =   15600
      TabIndex        =   184
      Top             =   0
      Width           =   1575
   End
   Begin VB.CommandButton Command182 
      Caption         =   "Comparacion Semanal Manufactura Planilla vs Cotizados"
      Height          =   855
      Left            =   11040
      TabIndex        =   183
      Top             =   9720
      Width           =   1815
   End
   Begin VB.CommandButton Command181 
      Caption         =   "Consumo Quimicos de QyC x OP"
      Height          =   495
      Left            =   9120
      TabIndex        =   182
      Top             =   10200
      Width           =   1815
   End
   Begin VB.CommandButton Command180 
      Caption         =   "hILADO PRODUCIDO VS MATERIA PRIMA"
      Height          =   975
      Left            =   15840
      TabIndex        =   181
      Top             =   2400
      Width           =   1095
   End
   Begin VB.CommandButton Command179 
      Caption         =   "Analisis de Costo Producción"
      Height          =   975
      Left            =   15720
      TabIndex        =   180
      Top             =   3360
      Width           =   1095
   End
   Begin VB.CommandButton Command178 
      Caption         =   "Analisis de Costo Venta "
      Height          =   975
      Left            =   15840
      TabIndex        =   179
      Top             =   4320
      Width           =   1095
   End
   Begin VB.CommandButton Command177 
      Caption         =   "Resumen anual de confecciones"
      Height          =   975
      Left            =   15840
      TabIndex        =   178
      Top             =   7080
      Width           =   1095
   End
   Begin VB.CommandButton Command176 
      Caption         =   "Revision de Costos Indirectos  Mo - Manufactura "
      Height          =   975
      Left            =   15960
      TabIndex        =   177
      Top             =   6360
      Width           =   1095
   End
   Begin VB.CommandButton Command175 
      Caption         =   "Costo Ventas Confecciones"
      Height          =   975
      Left            =   15960
      TabIndex        =   176
      Top             =   5400
      Width           =   1095
   End
   Begin VB.CommandButton Command174 
      Caption         =   "Evolución anual por aspecto Costos Fabricación"
      Height          =   855
      Left            =   14760
      TabIndex        =   175
      Top             =   10080
      Width           =   1455
   End
   Begin VB.CommandButton Command173 
      Caption         =   "Comparacion Transferencia Almacen 26 -30"
      Height          =   735
      Left            =   14760
      TabIndex        =   174
      Top             =   9360
      Width           =   1455
   End
   Begin VB.CommandButton Command172 
      Caption         =   "Provisiones Adicionales"
      Height          =   495
      Left            =   0
      TabIndex        =   173
      Top             =   720
      Width           =   1455
   End
   Begin VB.CommandButton Command171 
      Caption         =   "Guias no Facturables"
      Height          =   495
      Left            =   13920
      TabIndex        =   172
      Top             =   10320
      Width           =   1575
   End
   Begin VB.CommandButton Command170 
      Caption         =   "Provisiones Adicionales"
      Height          =   495
      Left            =   14640
      TabIndex        =   171
      Top             =   8760
      Width           =   1455
   End
   Begin VB.CommandButton Command169 
      Caption         =   "Detalle Envio Recepción"
      Height          =   495
      Left            =   13920
      TabIndex        =   170
      Top             =   9840
      Width           =   1575
   End
   Begin VB.CommandButton Command168 
      Caption         =   "Revisión Costos Hilanderia Hilado VS Fibra "
      Height          =   735
      Left            =   14520
      TabIndex        =   169
      Top             =   6360
      Width           =   1455
   End
   Begin VB.CommandButton Command167 
      Caption         =   "Consolidaddo Mensual APT"
      Height          =   735
      Left            =   14280
      TabIndex        =   168
      Top             =   7080
      Width           =   1455
   End
   Begin VB.CommandButton Command166 
      Caption         =   "Revisión Costos Hilanderia Hilado VS Fibra "
      Height          =   735
      Left            =   14400
      TabIndex        =   167
      Top             =   5520
      Width           =   1455
   End
   Begin VB.CommandButton Command165 
      Caption         =   "Resumen Mensual Planilla - Contabilidad - Costos"
      Height          =   975
      Left            =   14400
      TabIndex        =   166
      Top             =   4440
      Width           =   1455
   End
   Begin VB.CommandButton Command164 
      Caption         =   "Facturas sin Guias"
      Height          =   975
      Left            =   14400
      TabIndex        =   165
      Top             =   3360
      Width           =   1455
   End
   Begin VB.CommandButton Command163 
      Caption         =   "Detalle Mov. Despacho Fibra Teñida a Hilanderia"
      Height          =   975
      Left            =   14400
      TabIndex        =   164
      Top             =   2280
      Width           =   1455
   End
   Begin VB.CommandButton Command162 
      Caption         =   "salir"
      Height          =   255
      Left            =   0
      TabIndex        =   163
      Top             =   10800
      Width           =   1215
   End
   Begin VB.CommandButton Command161 
      Caption         =   "Provis Adicionales"
      Height          =   375
      Left            =   1320
      TabIndex        =   162
      Top             =   10560
      Width           =   1575
   End
   Begin VB.CommandButton Command160 
      Caption         =   "Kardex Detallado Mensual APT - Manufactura"
      Height          =   735
      Left            =   14280
      TabIndex        =   161
      Top             =   1440
      Width           =   1455
   End
   Begin VB.CommandButton Command159 
      Caption         =   "Cuadre Dev. Hilados Tejeduría - Hilandería"
      Height          =   735
      Left            =   14280
      TabIndex        =   160
      Top             =   600
      Width           =   1455
   End
   Begin VB.CommandButton Command158 
      Caption         =   "Evolucion Anual Costos Fabricacion Hilado"
      Height          =   495
      Left            =   13680
      TabIndex        =   159
      Top             =   9360
      Width           =   1815
   End
   Begin VB.CommandButton Command157 
      Caption         =   "Kardex Valorizado OT-Hilanderia"
      Height          =   615
      Left            =   13680
      TabIndex        =   158
      Top             =   8760
      Width           =   1215
   End
   Begin VB.CommandButton Command156 
      Caption         =   "Command156"
      Height          =   495
      Left            =   14280
      TabIndex        =   157
      Top             =   0
      Width           =   1455
   End
   Begin VB.CommandButton Command155 
      Caption         =   "Planeamiento por año/mes cierre"
      Height          =   375
      Left            =   8670
      TabIndex        =   156
      Top             =   3960
      Width           =   3585
   End
   Begin VB.CommandButton Command154 
      Caption         =   "Costos Ext OP Mensual"
      Height          =   495
      Left            =   6000
      TabIndex        =   155
      Top             =   10320
      Width           =   1455
   End
   Begin VB.CommandButton Command153 
      Caption         =   "Salidas QyC por mes"
      Height          =   495
      Left            =   0
      TabIndex        =   154
      Top             =   630
      Width           =   1455
   End
   Begin VB.CommandButton Command152 
      Caption         =   "Salidas QyC por mes"
      Height          =   495
      Left            =   5640
      TabIndex        =   153
      Top             =   9720
      Width           =   1455
   End
   Begin VB.CommandButton Command151 
      Caption         =   "Centro de Costos - Porcentaje"
      Height          =   495
      Left            =   4560
      TabIndex        =   152
      Top             =   10320
      Width           =   1455
   End
   Begin VB.CommandButton Command150 
      Caption         =   "Tipos de Cambio"
      Height          =   495
      Left            =   14880
      TabIndex        =   151
      Top             =   8040
      Width           =   1455
   End
   Begin VB.CommandButton Command149 
      Caption         =   "mant ajuste hilanderia fibra teñida"
      Height          =   495
      Left            =   2880
      TabIndex        =   150
      Top             =   10320
      Width           =   1695
   End
   Begin VB.CommandButton Command148 
      Caption         =   "stock en proceso valorizado textiles"
      Height          =   375
      Left            =   4320
      TabIndex        =   149
      Top             =   9960
      Width           =   1455
   End
   Begin VB.CommandButton Command147 
      Caption         =   "stocks valorizados mensuales"
      Height          =   375
      Left            =   2880
      TabIndex        =   148
      Top             =   9960
      Width           =   1455
   End
   Begin VB.CommandButton Command146 
      Caption         =   "prendas linea servicios de ops observadas"
      Height          =   615
      Left            =   1440
      TabIndex        =   147
      Top             =   9960
      Width           =   1335
   End
   Begin VB.CommandButton Command145 
      Caption         =   "Precios Lista Hilados"
      Height          =   495
      Left            =   7440
      TabIndex        =   146
      Top             =   10200
      Width           =   1455
   End
   Begin VB.CommandButton Command144 
      Caption         =   "rollos sin materia prima"
      Height          =   495
      Left            =   0
      TabIndex        =   145
      Top             =   9960
      Width           =   1455
   End
   Begin VB.CommandButton Command143 
      Caption         =   "Salidas Valorizadas Tinto Hilos por Centro de Costos"
      Height          =   855
      Left            =   9600
      TabIndex        =   144
      Top             =   9360
      Width           =   1575
   End
   Begin VB.CommandButton Command142 
      Caption         =   "Venta Avios - Mensual (Mov. vs Factura)"
      Height          =   735
      Left            =   7080
      TabIndex        =   143
      Top             =   9360
      Width           =   1335
   End
   Begin VB.CommandButton Command141 
      Caption         =   "analisis anual merma"
      Height          =   495
      Left            =   5640
      TabIndex        =   142
      Top             =   9240
      Width           =   1335
   End
   Begin VB.CommandButton Command140 
      Caption         =   "CONCEPTOS FACT INKA"
      Height          =   495
      Left            =   12120
      TabIndex        =   141
      Top             =   9360
      Width           =   1455
   End
   Begin VB.CommandButton Command139 
      Caption         =   "consolidado fardos"
      Height          =   495
      Left            =   15000
      TabIndex        =   140
      Top             =   7320
      Width           =   1215
   End
   Begin VB.CommandButton Command138 
      Caption         =   "valorizacion subproductos"
      Height          =   375
      Left            =   8400
      TabIndex        =   139
      Top             =   9360
      Width           =   1215
   End
   Begin VB.CommandButton Command137 
      Caption         =   "Registro Costos Telefonía"
      Height          =   615
      Left            =   11640
      TabIndex        =   138
      Top             =   8760
      Width           =   1575
   End
   Begin VB.CommandButton Command136 
      Caption         =   "mant porcentaje merma proceso"
      Height          =   615
      Left            =   9960
      TabIndex        =   137
      Top             =   8760
      Width           =   1575
   End
   Begin VB.CommandButton Command135 
      Caption         =   "Análisis Costo Producción Tejeduría Anual"
      Height          =   615
      Left            =   8520
      TabIndex        =   136
      Top             =   8760
      Width           =   1455
   End
   Begin VB.CommandButton Command134 
      Caption         =   "Fibras Enviadas vs Hilados Recibidos Servicios"
      Height          =   615
      Left            =   7080
      TabIndex        =   135
      Top             =   8760
      Width           =   1455
   End
   Begin VB.CommandButton Command133 
      Caption         =   "Fibra en Servicios Hilatura-Resumen Hilanderia"
      Height          =   615
      Left            =   5520
      TabIndex        =   134
      Top             =   8640
      Width           =   1455
   End
   Begin VB.CommandButton Command132 
      Caption         =   "OP'S sin Version Costos Cotizada"
      Height          =   615
      Left            =   4440
      TabIndex        =   133
      Top             =   9360
      Width           =   1215
   End
   Begin VB.CommandButton Command131 
      Caption         =   "Reporte Llamadas telefonicas"
      Height          =   615
      Left            =   3240
      TabIndex        =   132
      Top             =   9360
      Width           =   1215
   End
   Begin VB.CommandButton Command130 
      Caption         =   "Transferencia de Ops"
      Height          =   495
      Left            =   4320
      TabIndex        =   131
      Top             =   8880
      Width           =   1095
   End
   Begin VB.CommandButton Command129 
      Caption         =   "Command129"
      Height          =   495
      Left            =   2160
      TabIndex        =   130
      Top             =   9360
      Width           =   1095
   End
   Begin VB.CommandButton Command128 
      Caption         =   "Evolucion Costos Anual UDP-Desarrollo Textil"
      Height          =   465
      Left            =   2160
      TabIndex        =   129
      Top             =   8880
      Width           =   2085
   End
   Begin VB.CommandButton Command127 
      Caption         =   "Hilanderia Stocks en Proceso Mensual "
      Height          =   465
      Left            =   0
      TabIndex        =   128
      Top             =   9480
      Width           =   2085
   End
   Begin VB.CommandButton Command126 
      Caption         =   "Ingresos Almacen Avios desde Hilanderia (EA6)"
      Height          =   465
      Left            =   0
      TabIndex        =   127
      Top             =   8880
      Width           =   2085
   End
   Begin VB.CommandButton Command125 
      Caption         =   "Command125"
      Height          =   375
      Left            =   4080
      TabIndex        =   126
      Top             =   8520
      Width           =   1215
   End
   Begin VB.CommandButton Command124 
      Caption         =   "Detalle Mensual Telas por Area"
      Height          =   465
      Left            =   12000
      TabIndex        =   125
      Top             =   8280
      Width           =   2085
   End
   Begin VB.CommandButton Command123 
      Caption         =   "Produccion Manufactura segun Contabilidad"
      Height          =   465
      Left            =   9600
      TabIndex        =   124
      Top             =   8160
      Width           =   2085
   End
   Begin VB.CommandButton Command122 
      Caption         =   "Detalle Mensual Avios por Area"
      Height          =   465
      Left            =   7560
      TabIndex        =   123
      Top             =   8160
      Width           =   2085
   End
   Begin VB.CommandButton Command121 
      Caption         =   "Despachos Avios por Centro de Costos"
      Height          =   465
      Left            =   5400
      TabIndex        =   122
      Top             =   8160
      Width           =   2085
   End
   Begin VB.CommandButton Command120 
      Caption         =   "Command120"
      Height          =   255
      Left            =   3960
      TabIndex        =   121
      Top             =   8160
      Width           =   1335
   End
   Begin VB.CommandButton Command119 
      Caption         =   "Control Prendas Segunda/Mutiladas vs Envio Proveedores Manufactura"
      Height          =   675
      Left            =   1800
      TabIndex        =   120
      Top             =   8040
      Width           =   2205
   End
   Begin VB.CommandButton Command118 
      Caption         =   "Revision Costos Indirectos Otros - Manufactura"
      Height          =   675
      Left            =   0
      TabIndex        =   119
      Top             =   8040
      Width           =   1725
   End
   Begin VB.CommandButton Command117 
      Caption         =   "Desarrollo de Muestras"
      Height          =   555
      Left            =   13440
      TabIndex        =   118
      Top             =   7560
      Width           =   1485
   End
   Begin VB.CommandButton Command116 
      Caption         =   "Rollos Tejeduria sin Gatos de Materima Prima Asignada"
      Height          =   585
      Left            =   11280
      TabIndex        =   117
      Top             =   7560
      Width           =   2085
   End
   Begin VB.CommandButton Command115 
      Caption         =   "Revision Cta.Contable Mov.Stock vs Factura Proveedor"
      Height          =   585
      Left            =   9120
      TabIndex        =   116
      Top             =   7560
      Width           =   2085
   End
   Begin VB.CommandButton Command114 
      Caption         =   "Facturas Servivios Conf. x Cliente / Temporada"
      Height          =   465
      Left            =   7080
      TabIndex        =   115
      Top             =   7560
      Width           =   2085
   End
   Begin VB.CommandButton Command113 
      Caption         =   "DISTRIBUCCIÓN DE INDIRECTOS TINTORERIA POR AÑO MES PROCESO"
      Height          =   585
      Left            =   4200
      TabIndex        =   114
      Top             =   7560
      Width           =   2805
   End
   Begin VB.CommandButton Command111 
      Caption         =   "Costos Hilados en Proceso Tenido"
      Height          =   465
      Left            =   0
      TabIndex        =   112
      Top             =   7560
      Width           =   2085
   End
   Begin VB.CommandButton Command112 
      Caption         =   "Asignacion Valorizacion Movs Almacen Avios-Textiles"
      Height          =   465
      Left            =   2040
      TabIndex        =   113
      Top             =   7560
      Width           =   2085
   End
   Begin VB.CommandButton Command110 
      Caption         =   "Telas en Servicio Tejeduria-Post Tejido Mensual"
      Height          =   495
      Left            =   12240
      TabIndex        =   111
      Top             =   7080
      Width           =   2055
   End
   Begin VB.CommandButton Command109 
      Caption         =   "Factura Exportación Distinto Despachos"
      Height          =   495
      Left            =   10200
      TabIndex        =   110
      Top             =   7080
      Width           =   2055
   End
   Begin VB.CommandButton Command108 
      Caption         =   "Situacion Pedidos Cancelados"
      Height          =   495
      Left            =   0
      TabIndex        =   109
      Top             =   7080
      Width           =   2085
   End
   Begin VB.CommandButton Command107 
      Caption         =   "Diferencia entre Stocks Cerrados Vs Movimientos"
      Height          =   495
      Left            =   12240
      TabIndex        =   108
      Top             =   6550
      Width           =   2055
   End
   Begin VB.CommandButton Command106 
      Caption         =   "Kardex Valorizado Mensual"
      Height          =   495
      Left            =   10200
      TabIndex        =   107
      Top             =   6550
      Width           =   2055
   End
   Begin VB.CommandButton Command105 
      Caption         =   "Costos  Hilados en Servicio de Tejeduria"
      Height          =   495
      Left            =   8160
      TabIndex        =   106
      Top             =   6550
      Width           =   2055
   End
   Begin VB.CommandButton Command104 
      Caption         =   "Costos Telas en Servicio de Tinto y Post"
      Height          =   495
      Left            =   6120
      TabIndex        =   105
      Top             =   6550
      Width           =   2055
   End
   Begin VB.CommandButton Command103 
      Caption         =   "Tejeduria Ingresos Valorizados - Hilado"
      Height          =   495
      Left            =   4080
      TabIndex        =   104
      Top             =   6550
      Width           =   2055
   End
   Begin VB.CommandButton Command102 
      Caption         =   "Actualiza Version de Costeo en PO's"
      Height          =   495
      Left            =   2040
      TabIndex        =   103
      Top             =   6550
      Width           =   2085
   End
   Begin VB.CommandButton Command101 
      Caption         =   "Stock de Confecciones"
      Height          =   495
      Left            =   0
      TabIndex        =   102
      Top             =   6550
      Width           =   2085
   End
   Begin VB.CommandButton Command100 
      Caption         =   "Reporte Mensual Salidas Valorizadas Hilo Teñido"
      Height          =   465
      Left            =   12240
      TabIndex        =   101
      Top             =   6075
      Width           =   2055
   End
   Begin VB.CommandButton Command95 
      Caption         =   "Costos Producción"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   8130
      TabIndex        =   100
      Top             =   6075
      Width           =   2085
   End
   Begin VB.CommandButton Command98 
      Caption         =   "Ingresos Val Almacen"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   10170
      TabIndex        =   99
      Top             =   6075
      Width           =   2085
   End
   Begin VB.CommandButton Command99 
      Caption         =   "Facturas sin Guias"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   12180
      TabIndex        =   98
      Top             =   5610
      Width           =   2085
   End
   Begin VB.CommandButton Command97 
      Caption         =   "Movimientos Textiles por Asignar Factura Proveedor"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   12180
      TabIndex        =   97
      Top             =   5145
      Width           =   2085
   End
   Begin VB.CommandButton Command96 
      Caption         =   "Costos Muestra Lavanderia Produccion Año-Mes"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   10170
      TabIndex        =   96
      Top             =   5610
      Width           =   2085
   End
   Begin VB.CommandButton Command94 
      Caption         =   "Transferencia de Asientos de Costos"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   10080
      TabIndex        =   95
      Top             =   4680
      Width           =   2085
   End
   Begin VB.CommandButton Command93 
      Caption         =   "Margen Bruto Prendas Terminadas"
      Height          =   465
      Left            =   2160
      TabIndex        =   94
      Top             =   7080
      Width           =   2085
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Ventas Despachos tejeduria Exportacion Año - Mes"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   10170
      TabIndex        =   93
      Top             =   5160
      Width           =   2085
   End
   Begin VB.CommandButton Command92 
      Caption         =   "Ventas Despachos tejeduria Año - Mes"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   12180
      TabIndex        =   92
      Top             =   4680
      Width           =   2085
   End
   Begin VB.CommandButton Command91 
      Caption         =   "Costos Mensuales Telas Exportacion"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   12180
      TabIndex        =   91
      Top             =   4215
      Width           =   2085
   End
   Begin VB.CommandButton Command90 
      Caption         =   "VTA HILANDERIA AÑO MES"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   12180
      TabIndex        =   90
      Top             =   3750
      Width           =   2085
   End
   Begin VB.CommandButton Command89 
      Caption         =   "Mantenimiento de Proceso Hilado por Ano Mes"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   12180
      TabIndex        =   89
      Top             =   3285
      Width           =   2085
   End
   Begin VB.CommandButton Command88 
      Caption         =   "Costos Muestra Desarrollo Telas Anual"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   12240
      TabIndex        =   88
      Top             =   2760
      Width           =   2085
   End
   Begin VB.CommandButton Command87 
      Caption         =   "Repuestos por Centro Costo Ano-Mes"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   12180
      TabIndex        =   87
      Top             =   2355
      Width           =   2085
   End
   Begin VB.CommandButton Command86 
      Caption         =   "Mantenimiento Saldos Iniciales/Finales Costos y Gastos"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   10170
      TabIndex        =   86
      Top             =   4215
      Width           =   2085
   End
   Begin VB.CommandButton Command85 
      Caption         =   "Cierre Mensual Hilado APT [ECN]"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   12180
      TabIndex        =   85
      Top             =   1890
      Width           =   2085
   End
   Begin VB.CommandButton Command84 
      Caption         =   "Flujo de Caja (Egresos) [ECN]"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   12180
      TabIndex        =   84
      Top             =   1425
      Width           =   2085
   End
   Begin VB.CommandButton Command83 
      Caption         =   "Hilado Producido VS Materia Prima"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   12180
      TabIndex        =   83
      Top             =   960
      Width           =   2085
   End
   Begin VB.CommandButton Command82 
      Caption         =   "Margen de Utilidad por Cliente Anual  [ECN]"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   12180
      TabIndex        =   82
      Top             =   495
      Width           =   2085
   End
   Begin VB.CommandButton Command81 
      Caption         =   "Consolidado Mensual Hilados a PT [ECN]"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   12180
      TabIndex        =   81
      Top             =   30
      Width           =   2085
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Costos por Area"
      Height          =   465
      Left            =   0
      TabIndex        =   80
      Top             =   30
      Width           =   2085
   End
   Begin VB.CommandButton Command3 
      Caption         =   "Mantenimiento Conceptos"
      Height          =   465
      Left            =   0
      TabIndex        =   79
      Top             =   480
      Width           =   2085
   End
   Begin VB.CommandButton Command4 
      Caption         =   "Calculo Costos Prod Tintoreria"
      Height          =   465
      Left            =   0
      TabIndex        =   78
      Top             =   960
      Width           =   2085
   End
   Begin VB.CommandButton Command5 
      Caption         =   "Rollos con Tiempos Excesivos"
      Height          =   465
      Left            =   0
      TabIndex        =   77
      Top             =   1425
      Width           =   2085
   End
   Begin VB.CommandButton Command6 
      Caption         =   "Cierre de Mes"
      Height          =   465
      Left            =   0
      TabIndex        =   76
      Top             =   1890
      Width           =   2085
   End
   Begin VB.CommandButton Command7 
      Caption         =   "Calculo Costos Prod Tejeduria"
      Height          =   465
      Left            =   0
      TabIndex        =   75
      Top             =   2355
      Width           =   2085
   End
   Begin VB.CommandButton Command8 
      Caption         =   "Valoracion On line Hilados Tejeduria"
      Height          =   465
      Left            =   0
      TabIndex        =   74
      Top             =   2820
      Width           =   2085
   End
   Begin VB.CommandButton Command9 
      Caption         =   "Muetra Valorizacion Tela cruda Teje"
      Height          =   465
      Left            =   0
      TabIndex        =   73
      Top             =   3285
      Width           =   2085
   End
   Begin VB.CommandButton Command10 
      Caption         =   "Procesos Tintoreria Año Mes"
      Height          =   465
      Left            =   0
      TabIndex        =   72
      Top             =   3750
      Width           =   2085
   End
   Begin VB.CommandButton Command11 
      Caption         =   "Mermas Tejeduria por OT"
      Height          =   465
      Left            =   0
      TabIndex        =   71
      Top             =   4215
      Width           =   2085
   End
   Begin VB.CommandButton Command12 
      Caption         =   "Consolidados Mensuales Textiles"
      Height          =   465
      Left            =   0
      TabIndex        =   70
      Top             =   4680
      Width           =   2085
   End
   Begin VB.CommandButton Cmd_rolos 
      Caption         =   "Rollos Producidos Tejeduria"
      Height          =   465
      Left            =   0
      TabIndex        =   69
      Top             =   5145
      Width           =   2085
   End
   Begin VB.CommandButton Command13 
      Caption         =   "Ventas Mensuales Tejeduria Cliente"
      Height          =   465
      Left            =   0
      TabIndex        =   68
      Top             =   5610
      Width           =   2085
   End
   Begin VB.CommandButton Command28 
      Caption         =   "Precios Hilados"
      Height          =   465
      Left            =   0
      TabIndex        =   67
      Top             =   6075
      Width           =   2085
   End
   Begin VB.CommandButton Command31 
      Caption         =   "Ocurrencias Textiles por Tela"
      Height          =   465
      Left            =   8160
      TabIndex        =   66
      Top             =   7080
      Width           =   2085
   End
   Begin VB.CommandButton Command80 
      Caption         =   "Mant. Costo Minuto Confec."
      Height          =   465
      Left            =   6120
      TabIndex        =   65
      Top             =   7080
      Width           =   2085
   End
   Begin VB.CommandButton Command79 
      Caption         =   "XXX"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   10170
      TabIndex        =   64
      Top             =   3750
      Width           =   2085
   End
   Begin VB.CommandButton Command78 
      Caption         =   "STOCK DIARIO HILANDERIA [ECN]"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   1590
      TabIndex        =   63
      Top             =   360
      Width           =   2085
   End
   Begin VB.CommandButton Command77 
      Caption         =   "Comparación Costo Por Tejeduría Mensual Vs Precio/Costo [ECN]"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   10170
      TabIndex        =   62
      Top             =   2820
      Width           =   2085
   End
   Begin VB.CommandButton Command76 
      Caption         =   "Comparacion Preco de Venta vs Costo Teñido [ECN]"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   10170
      TabIndex        =   61
      Top             =   2355
      Width           =   2085
   End
   Begin VB.CommandButton Command75 
      Caption         =   "Resumen Mensual Planilla ilanderia C.COSTO / ESTABLECIMIENTO [ecn]"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   10170
      TabIndex        =   60
      Top             =   1890
      Width           =   2085
   End
   Begin VB.CommandButton Command74 
      Caption         =   "Reservar Costos"
      Height          =   465
      Left            =   10170
      TabIndex        =   59
      Top             =   1425
      Width           =   2085
   End
   Begin VB.CommandButton Command73 
      Caption         =   "Produccion sin minutos estandares"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   10170
      TabIndex        =   58
      Top             =   960
      Width           =   2085
   End
   Begin VB.CommandButton Command72 
      Caption         =   "Clasificacion Segundas [ECN]"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   10170
      TabIndex        =   57
      Top             =   495
      Width           =   2085
   End
   Begin VB.CommandButton Command71 
      Caption         =   "Post Teñido Valorizado [ECN]"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   10170
      TabIndex        =   56
      Top             =   30
      Width           =   2085
   End
   Begin VB.CommandButton Command70 
      Caption         =   "Guias con fechas a Revisar [ECN]"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   8130
      TabIndex        =   55
      Top             =   5610
      Width           =   2085
   End
   Begin VB.CommandButton Command69 
      Caption         =   "Apertura y Cierre de Almacenes Contables [ECN]"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   8130
      TabIndex        =   54
      Top             =   5145
      Width           =   2085
   End
   Begin VB.CommandButton Command68 
      Caption         =   "Costos Stocks en Servicios Hilados Teje Resumen "
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   8130
      TabIndex        =   53
      Top             =   4680
      Width           =   2085
   End
   Begin VB.CommandButton Command67 
      Caption         =   "Factura Avios/ Items asignadas por Año Mes [ECN]"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   8130
      TabIndex        =   52
      Top             =   4215
      Width           =   2085
   End
   Begin VB.CommandButton Command66 
      Caption         =   "Analitico Mano de Obra Aseguramiento"
      Height          =   465
      Left            =   8130
      TabIndex        =   51
      Top             =   3750
      Width           =   2085
   End
   Begin VB.CommandButton Command65 
      Caption         =   "Analitico Mano de Obra Acabados"
      Height          =   465
      Left            =   8130
      TabIndex        =   50
      Top             =   3285
      Width           =   2085
   End
   Begin VB.CommandButton Command64 
      Caption         =   "Analitico Mano de Obra Costura"
      Height          =   465
      Left            =   8130
      TabIndex        =   49
      Top             =   2820
      Width           =   2085
   End
   Begin VB.CommandButton Command63 
      Caption         =   "Analitico Mano de Obra Confecciones"
      Height          =   465
      Left            =   8130
      TabIndex        =   48
      Top             =   2355
      Width           =   2085
   End
   Begin VB.CommandButton Command62 
      Caption         =   "Reporte Cierre Bordado Estampado Aplicaciones Internas"
      Height          =   465
      Left            =   8130
      TabIndex        =   47
      Top             =   1890
      Width           =   2085
   End
   Begin VB.CommandButton Command61 
      Caption         =   "Cierre Bordado Estampado Aplicaciones Internas"
      Height          =   465
      Left            =   8130
      TabIndex        =   46
      Top             =   1425
      Width           =   2085
   End
   Begin VB.CommandButton Command60 
      Caption         =   "Costo Servicio Post Tinto Ano Mes"
      Height          =   465
      Left            =   8130
      TabIndex        =   45
      Top             =   960
      Width           =   2085
   End
   Begin VB.CommandButton Command59 
      Caption         =   "Ingresos Valorizables x Almacen Año - Mes"
      Height          =   465
      Left            =   8130
      TabIndex        =   44
      Top             =   495
      Width           =   2085
   End
   Begin VB.CommandButton C 
      Caption         =   "Costo Servicio Post Tejido Ano Mes"
      Height          =   465
      Left            =   8130
      TabIndex        =   43
      Top             =   30
      Width           =   2085
   End
   Begin VB.CommandButton Command58 
      Caption         =   "Consolidad Mensual Movimientos APT Confecciones"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   4200
      TabIndex        =   42
      Top             =   7080
      Width           =   2085
   End
   Begin VB.CommandButton Command57 
      Caption         =   "Po Por Ano Me Ciere"
      Height          =   465
      Left            =   6120
      TabIndex        =   41
      Top             =   6075
      Width           =   2085
   End
   Begin VB.CommandButton Command56 
      Caption         =   "FrmConsistencias_MO_Servicios"
      Height          =   465
      Left            =   6120
      TabIndex        =   40
      Top             =   5610
      Width           =   2085
   End
   Begin VB.CommandButton Command55 
      Caption         =   "Cierre Costos Asignacion Guias"
      Height          =   465
      Left            =   6120
      TabIndex        =   39
      Top             =   5145
      Width           =   2085
   End
   Begin VB.CommandButton Command54 
      Caption         =   "Salidas Tela Produccion Sin Valor"
      Height          =   465
      Left            =   6120
      TabIndex        =   38
      Top             =   4680
      Width           =   2085
   End
   Begin VB.CommandButton Command53 
      Caption         =   "Costos por Estilo /Tempor"
      Height          =   465
      Left            =   6120
      TabIndex        =   37
      Top             =   4215
      Width           =   2085
   End
   Begin VB.CommandButton Command52 
      Caption         =   "Kardex Analitico Tejeduria"
      Height          =   465
      Left            =   6120
      TabIndex        =   36
      Top             =   3750
      Width           =   2085
   End
   Begin VB.CommandButton Command51 
      Caption         =   "Apertura Semanas por Area"
      Height          =   465
      Left            =   6120
      TabIndex        =   35
      Top             =   3285
      Width           =   2085
   End
   Begin VB.CommandButton Command50 
      Caption         =   "Calculo Costos Prod Tinto Hil"
      Height          =   465
      Left            =   6120
      TabIndex        =   34
      Top             =   2820
      Width           =   2085
   End
   Begin VB.CommandButton Command49 
      Caption         =   "servicios terceros hilanderia"
      Height          =   465
      Left            =   6120
      TabIndex        =   33
      Top             =   2355
      Width           =   2085
   End
   Begin VB.CommandButton Command48 
      Caption         =   "Cuadre Mensual 50-25"
      Height          =   465
      Left            =   6120
      TabIndex        =   32
      Top             =   1890
      Width           =   2085
   End
   Begin VB.CommandButton Command47 
      Caption         =   "Cuadre Mensual 38-07"
      Height          =   465
      Left            =   6120
      TabIndex        =   31
      Top             =   1425
      Width           =   2085
   End
   Begin VB.CommandButton Command46 
      Caption         =   "Costos por Estilo /Tempor"
      Height          =   465
      Left            =   6120
      TabIndex        =   30
      Top             =   960
      Width           =   2085
   End
   Begin VB.CommandButton Command45 
      Caption         =   "Kardex Lotes"
      Height          =   465
      Left            =   6120
      TabIndex        =   29
      Top             =   495
      Width           =   2085
   End
   Begin VB.CommandButton Command44 
      Caption         =   "Planilla"
      Height          =   465
      Left            =   6120
      TabIndex        =   28
      Top             =   30
      Width           =   2085
   End
   Begin VB.CommandButton Command43 
      Caption         =   "Guias x Facturar Alm Repuesto"
      Height          =   465
      Left            =   4140
      TabIndex        =   27
      Top             =   6075
      Width           =   2085
   End
   Begin VB.CommandButton Command42 
      Caption         =   "Movi/Guias a Valorizar"
      Height          =   465
      Left            =   4140
      TabIndex        =   26
      Top             =   5610
      Width           =   2085
   End
   Begin VB.CommandButton Command41 
      Caption         =   "Q y C Clasificacion ABC"
      Height          =   465
      Left            =   4140
      TabIndex        =   25
      Top             =   5175
      Width           =   2085
   End
   Begin VB.CommandButton Command40 
      Caption         =   "Costos Indirectos"
      Height          =   465
      Left            =   4140
      TabIndex        =   24
      Top             =   4710
      Width           =   2085
   End
   Begin VB.CommandButton Command39 
      Caption         =   "Detalle NP x PO"
      Height          =   465
      Left            =   4140
      TabIndex        =   23
      Top             =   4245
      Width           =   2085
   End
   Begin VB.CommandButton Command38 
      Caption         =   "Costos Produccion en Proceso - Tintoreria"
      Height          =   465
      Left            =   4140
      TabIndex        =   22
      Top             =   3780
      Width           =   2085
   End
   Begin VB.CommandButton Command37 
      Caption         =   "Resumen Teñido"
      Height          =   465
      Left            =   4140
      TabIndex        =   21
      Top             =   3315
      Width           =   2085
   End
   Begin VB.CommandButton Command36 
      Caption         =   "Nps Kilos a Programas"
      Height          =   465
      Left            =   4140
      TabIndex        =   20
      Top             =   2850
      Width           =   2085
   End
   Begin VB.CommandButton Command35 
      Caption         =   "Stock Hilados"
      Height          =   465
      Left            =   4140
      TabIndex        =   19
      Top             =   2385
      Width           =   2085
   End
   Begin VB.CommandButton Command34 
      Caption         =   "Saldos Valorizados QyC por centro de costo"
      Height          =   465
      Left            =   4140
      TabIndex        =   18
      Top             =   1920
      Width           =   2085
   End
   Begin VB.CommandButton Command33 
      Caption         =   "Ano Semana Hilados"
      Height          =   465
      Left            =   4140
      TabIndex        =   17
      Top             =   1455
      Width           =   2085
   End
   Begin VB.CommandButton Command32 
      Caption         =   "Clasificaciones Segundas"
      Height          =   465
      Left            =   4140
      TabIndex        =   16
      Top             =   990
      Width           =   2085
   End
   Begin VB.CommandButton Command30 
      Caption         =   "Mantenimiento CC Motivos"
      Height          =   465
      Left            =   4140
      TabIndex        =   15
      Top             =   525
      Width           =   2085
   End
   Begin VB.CommandButton Command29 
      Caption         =   "Mantenimiento CC Areas"
      Height          =   465
      Left            =   4080
      TabIndex        =   14
      Top             =   30
      Width           =   2085
   End
   Begin VB.CommandButton Command27 
      Caption         =   "Errores Consistencia Tela Acabada Confecciones"
      Height          =   465
      Left            =   2070
      TabIndex        =   13
      Top             =   6075
      Width           =   2085
   End
   Begin VB.CommandButton Command26 
      Caption         =   "Costos O/Ps Despachadas"
      Height          =   465
      Left            =   2100
      TabIndex        =   12
      Top             =   5610
      Width           =   2085
   End
   Begin VB.CommandButton Command25 
      Caption         =   "Telas Valorizadas por Año-Mes-OP"
      Height          =   465
      Left            =   2070
      TabIndex        =   11
      Top             =   5145
      Width           =   2085
   End
   Begin VB.CommandButton Command24 
      Caption         =   "Costos por OP"
      Height          =   465
      Left            =   2070
      TabIndex        =   10
      Top             =   4680
      Width           =   2085
   End
   Begin VB.CommandButton Command23 
      Caption         =   "Cierre Mensual Hilado Tejeduria"
      Height          =   465
      Left            =   2070
      TabIndex        =   9
      Top             =   4215
      Width           =   2085
   End
   Begin VB.CommandButton Command22 
      Caption         =   "Inventario en Proceso de Confeccion"
      Height          =   465
      Left            =   2070
      TabIndex        =   8
      Top             =   3750
      Width           =   2085
   End
   Begin VB.CommandButton Command21 
      Caption         =   "Valorizacion telas acabadas confecciones"
      Height          =   465
      Left            =   2070
      TabIndex        =   7
      Top             =   3285
      Width           =   2085
   End
   Begin VB.CommandButton Command20 
      Caption         =   "Consolidados  Almacenes Confecciones"
      Height          =   465
      Left            =   2070
      TabIndex        =   6
      Top             =   2820
      Width           =   2085
   End
   Begin VB.CommandButton Command19 
      Caption         =   "Consolidados  Almacenes Fardos"
      Height          =   465
      Left            =   2070
      TabIndex        =   5
      Top             =   2355
      Width           =   2085
   End
   Begin VB.CommandButton Command18 
      Caption         =   "Cierre Mes Hilanderia"
      Height          =   465
      Left            =   2070
      TabIndex        =   4
      Top             =   1890
      Width           =   2085
   End
   Begin VB.CommandButton Command17 
      Caption         =   "Valorizacion Mat. Prima TelCru Conf."
      Height          =   465
      Left            =   2070
      TabIndex        =   3
      Top             =   1425
      Width           =   2085
   End
   Begin VB.CommandButton Command16 
      Caption         =   "Hilados en Proceso de Tejeduria"
      Height          =   465
      Left            =   2070
      TabIndex        =   2
      Top             =   960
      Width           =   2085
   End
   Begin VB.CommandButton Command15 
      Caption         =   "Cierre Mensual Almacenes Tejeduria"
      Height          =   465
      Left            =   2070
      TabIndex        =   1
      Top             =   495
      Width           =   2085
   End
   Begin VB.CommandButton Command14 
      Caption         =   "Cierre Mensual Almacenes Tintoreria"
      Height          =   465
      Left            =   2040
      TabIndex        =   0
      Top             =   30
      Width           =   2085
   End
End
Attribute VB_Name = "frmMenuPrincipal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub C_Click()
frmCostoServicioPostTejidoAnoMes.Show 1
End Sub

Private Sub Cmd_rolos_Click()
Frm_Rollos_producidos.Show vbModal
End Sub

Private Sub Command1_Click()
FrmRegistroCostosxArea.Show 1
End Sub

Private Sub Command10_Click()
FrmProcesosTinto.Show 1
End Sub

Private Sub Command100_Click()
FrmRepSalValHiTen.Show 1
End Sub

Private Sub Command101_Click()
FrmStockConfecciones.Show 1
End Sub

Private Sub Command102_Click()
FrmActualizaVersionCosto.Show 1
End Sub

Private Sub Command103_Click()
Frm_TejIng_ValoHila.Show 1
End Sub

Private Sub Command104_Click()
Frm_CostoTelas.Show 1
End Sub

Private Sub Command105_Click()
Frm_CostoHilado.Show 1
End Sub

Private Sub Command106_Click()
FrmShow_Kardex_ValMens.Show 1
End Sub

Private Sub Command107_Click()
frmDiferenciasStocksCerradosContraMovimientos.Show 1
End Sub

Private Sub Command108_Click()
Frm_SitPedCan.Show 1
End Sub

Private Sub Command109_Click()
frmExpoAnoMesDistintoDespacho.Show 1
End Sub

Private Sub Command11_Click()
Frm_Mermas_Teje.Show vbModal
End Sub

Private Sub Command110_Click()
Frm_TelaServTeje.Show 1
End Sub

Private Sub Command111_Click()
Frm_CostoHiladoProTen.Show 1
End Sub

Private Sub Command112_Click()
Frm_AsigValor.Show 1
End Sub

Private Sub Command113_Click()
frmDistribIndirectosProceso.Show 1
End Sub

Private Sub Command114_Click()
FrmFacturasServConfXClienteTemp.Show 1
End Sub

Private Sub Command115_Click()
frmCtaContableStkvsFactura.Show 1
End Sub

Private Sub Command116_Click()
frmRollosTejGastosMatPrima.Show 1
End Sub

Private Sub Command117_Click()
frmDesarolloMuestras.Show 1
End Sub

Private Sub Command118_Click()
frmCosIndOtrosManuf.Show 1
End Sub

Private Sub Command119_Click()
frmControlPrendasSegundas.Show 1
End Sub

Private Sub Command12_Click()
FrmConsolidadosMensualMov.Show 1
End Sub

Private Sub Command120_Click()
FrmEvolucionComponente.Show 1
End Sub

Private Sub Command121_Click()
frmDespachoAviosXcc.Show 1
End Sub

Private Sub Command122_Click()
FrmDetalleMensualAviosXArea.Show 1
End Sub

Private Sub Command123_Click()
frmProdManufContab.Show 1
End Sub

Private Sub Command124_Click()
FrmDetalleMensualTelasXArea.Show 1
End Sub

Private Sub Command125_Click()
FrmRevisionAnualCentroCosto.Show 1
End Sub

Private Sub Command126_Click()
Frm_IngAlmAviosHil.Show 1
End Sub

Private Sub Command127_Click()
frmHilStkProMensual.Show 1
End Sub

Private Sub Command128_Click()
frmEvoCosAnualUDPTextil.Show 1
End Sub

Private Sub Command129_Click()
frmResumenDetQuimicosColorantes.Show 1
End Sub

Private Sub Command13_Click()
FrmResumenVentasMensuales.Show 1
End Sub

Private Sub Command130_Click()
frmTransferOps.Show 1
End Sub

Private Sub Command131_Click()
frmLlamTelefonica.Show 1
End Sub

Private Sub Command132_Click()
frmOPSinVersionCotizada.Show 1
End Sub

Private Sub Command133_Click()
    FrmFibraServHilatura.Show 1
End Sub

Private Sub Command134_Click()
FrmFibraEnv_vs_HilRecServ.Show 1
End Sub

Private Sub Command135_Click()
frmAnaCostoTejAnual.Show 1
End Sub

Private Sub Command136_Click()
Frm_PorcentajeMermaProduccion.Show 1
End Sub

Private Sub Command137_Click()
frmMantRegCostoTel.Show 1
End Sub

Private Sub Command138_Click()
FrmValorMensualHilaSubProductos.Show 1
End Sub

Private Sub Command139_Click()
FrmConsolidadoMensual.Show 1
End Sub

Private Sub Command14_Click()
FrmCierreMensualAlmacenes.Show 1
End Sub

Private Sub Command140_Click()
FrmResumenServiciosVarios.Show 1
End Sub

Private Sub Command141_Click()
FrmAnalisiAnualMermasCorteHab.Show 1
End Sub

Private Sub Command142_Click()
frmVenta_AviosMovFac.Show 1
End Sub

Private Sub Command143_Click()
frmValTinHilosCosto.Show 1
End Sub

Private Sub Command144_Click()
FrmRollosSinMateria.Show 1
End Sub

Private Sub Command145_Click()
frmPrecioListaHilado.Show 1
End Sub

Private Sub Command146_Click()
PrendasEnLineaServicioDeOpObservadas.Show 1
End Sub

Private Sub Command147_Click()
FrmStockValorizadosTextilMensual.Show 1
End Sub

Private Sub Command148_Click()
frmStockProcesoValorizado.Show 1
End Sub

Private Sub Command149_Click()
frmManAjusteHilFibr.Show 1
End Sub

Private Sub Command15_Click()
FrmCierreMensualAlmacenesTej.Show 1
End Sub

Private Sub Command150_Click()
frmShowTiposCambio.Show 1
End Sub

Private Sub Command151_Click()
frmMantCentros_Costos_Porc.Show 1
End Sub

Private Sub Command152_Click()
FrmCostosAlmacenQyC.Show 1
End Sub

Private Sub Command154_Click()
FrmCostosExtemporaneosOPMens.Show 1
End Sub

Private Sub Command155_Click()
frmPioPorAnoMesCierre.Show 1
End Sub

Private Sub Command156_Click()
FrmCostosHilVentas.Show 1
End Sub

Private Sub Command157_Click()
frmKardexValOtHil.Show 1
End Sub

Private Sub Command158_Click()
frmEvoAnualFabAnual.Show 1
End Sub

Private Sub Command159_Click()
Frm_Cuadre_Dev_Hil_Tej_Hil.Show 1
End Sub

Private Sub Command16_Click()
FrmHiladosenProcesoTej.Show 1
End Sub

Private Sub Command160_Click()
frmKardexDetMenAPTManu.Show 1
End Sub

Private Sub Command161_Click()
    Load frmShowProvisAdiciones
    frmShowProvisAdiciones.Show vbModal
    Set frmShowProvisAdiciones = Nothing
End Sub

Private Sub Command162_Click()
Unload Me
End Sub

Private Sub Command163_Click()
    FrmDetMovDespTenidaHila.Show 1
End Sub

Private Sub Command164_Click()
frmFacturasSinGuias.Show 1
End Sub

Private Sub Command165_Click()
FrmResumenPlaContab.Show 1
End Sub

Private Sub Command166_Click()
FrmCostoHiladoVsFibra.Show 1
End Sub

Private Sub Command167_Click()
frmConsolidadoMensual_HiladoPT.Show 1
End Sub

Private Sub Command168_Click()
'frmHiladosProducidosVSmateriaprima.Show 1
'FrmDetEnv_RecServHil.Show 1
'''FrmFibraServHilatura.Show 1
FrmFlujoDeCaja.Show 1
End Sub

Private Sub Command169_Click()
FrmDetEnv_RecServHil.Show 1
End Sub

Private Sub Command17_Click()
FrmValorizacionMatPrima.Show 1
End Sub

Private Sub Command170_Click()
frmProvisAdicionales.Show 1
End Sub

Private Sub Command171_Click()
    FrmGuiasNoFacturables.Show 1
End Sub

Private Sub Command173_Click()
FrmComp_Transf_Almac_26_30.Show 1
End Sub

Private Sub Command174_Click()
    FrmCostos_Fabricacion.Show 1
End Sub

Private Sub Command175_Click()
    frmCostoVentasConfecciones.Show 1
End Sub

Private Sub Command176_Click()
frmRevision_Costo_Indirecto.Show 1
End Sub

Private Sub Command177_Click()
    FrmResumenAnual_confecc.Show 1
End Sub

Private Sub Command178_Click()
FrmAnalisis_Costo_Ventas.Show 1
End Sub

Private Sub Command179_Click()
    ''''''''''''FrmAnalisis_Costos_Produccion.Show 1
    FrmAnalisis_Costos_Produccion_Estructurado.Show 1
End Sub

Private Sub Command18_Click()
Frm_Cierre_Mensual_Hilanderia.Show 1
End Sub

Private Sub Command180_Click()
frmManMPporCodHilado.Show 1
End Sub

Private Sub Command181_Click()
frmMuestraDetConsuQyCxOP.Show 1
End Sub

Private Sub Command182_Click()
frmCompararSemanalManufacPlanillaVsCotizac.Show 1
End Sub

Private Sub Command183_Click()
frmSetParamDistribCM.Show 1
End Sub

Private Sub Command184_Click()
Frm_CostoHiladoServReEn.Show 1
End Sub

Private Sub Command185_Click()
frmIngresoValorOPGrupo.Show 1
End Sub

Private Sub Command186_Click()
'FrmConsultas_Varias_tintoreria.Show 1
Frm_Costo_Promedio_Mensual.Show 1
End Sub

Private Sub Command187_Click()
Frm_Cierre_Consumos_Tejeduria.Show 1
End Sub

Private Sub Command188_Click()
Frm_Costo_Promedio_Mensual.Show 1
End Sub

Private Sub Command189_Click()
Frm_OrdenTrabajo_Tintoreria.Show 1
End Sub

Private Sub Command19_Click()
Frm_Consolidado_Hilanderia.Show 1
End Sub

Private Sub Command190_Click()
FrmReporteDiario.Show 1
End Sub

Private Sub Command2_Click()
frmVentasDespachosTejeduriaExportacionAnoMes.Show 1
End Sub

Private Sub Command20_Click()
FrmConsolidadosMensualMovConfecciones.Show
End Sub

Private Sub Command21_Click()
FrmMuestraValTelAcabConf.Show 1
End Sub

Private Sub Command22_Click()
frmInvConfec.Show 1
End Sub

Private Sub Command23_Click()
frmCierreCostConfMen.Show 1
End Sub

Private Sub Command24_Click()
frmCosGerencia.Show 1
End Sub

Private Sub Command25_Click()
frmTelasOpVal.Show 1
End Sub

Private Sub Command26_Click()
frmCostoOpDsp.Show 1
End Sub

Private Sub Command27_Click()
FrmErroresConsTelAcbConf.Show 1
End Sub

Private Sub Command28_Click()
  frmPreciosHilosFechas.Show 1
End Sub

Private Sub Command29_Click()
FrmManteCC_Area.Show 1
End Sub

Private Sub Command3_Click()
frmManConceptos.Show 1
End Sub

Private Sub Command30_Click()
FrmManteCC_Motivos.Show 1
End Sub

Private Sub Command31_Click()
FrmOcurrenciasTextilesxtela.Show 1
End Sub

Private Sub Command32_Click()
FrmClasificacionSegundas.Show 1
End Sub

Private Sub Command33_Click()
frmManAñoSemana.Show 1
End Sub

Private Sub Command34_Click()
FrmMuestraSaldosValQyC_CC.Show 1
End Sub

Private Sub Command35_Click()
FrmMuestraStockHilados.Show 1
End Sub

Private Sub Command36_Click()
FrmMues_KilosaProg.Show 1
End Sub

Private Sub Command37_Click()
Frm_Resumen_tenido.Show 1
End Sub

Private Sub Command38_Click()
FrmMuesProdProcesoTinto.Show 1
End Sub

Private Sub Command39_Click()
frmDetPOxOP.Show 1
End Sub

Private Sub Command4_Click()
FrmCalProdTinto.Show 1
End Sub

Private Sub Command40_Click()
FrmMuestraCostosIndirectos.Show 1
End Sub

Private Sub Command41_Click()
FrmRpt_QyC_ClasificacionABC.Show 1
End Sub

Private Sub Command42_Click()
Frm_movguia.Show 1
End Sub

Private Sub Command43_Click()
FrmMuestraGuisxFacturar.Show 1
End Sub

Private Sub Command44_Click()
Frm_Planilla_Costos.Show 1
End Sub

Private Sub Command45_Click()
Frm_Kardex_Lotes.Show 1
End Sub

Private Sub Command46_Click()
    frmShowCostosporEstilo.Show vbModal
    Set frmShowCostosporEstilo = Nothing
End Sub

Private Sub Command47_Click()
Frm_Cuadre_Almacenes.Show 1
End Sub

Private Sub Command48_Click()
Frm_Cuadre_Almacenes5025.Show 1
End Sub

Private Sub Command49_Click()
FrmMuestraSerTerHil.Show
End Sub

Private Sub Command5_Click()
FrmRolloTiempoExesivo.Show 1
End Sub

Private Sub Command50_Click()
  FrmCalProdHilTinto.Show 1
End Sub

Private Sub Command51_Click()
    Load frmAperturaSemanas
    frmAperturaSemanas.Show vbModal
    Set frmAperturaSemanas = Nothing
End Sub

Private Sub Command52_Click()
  FrmKardexAnaliticoTejeduria.Show 1
End Sub

Private Sub Command53_Click()
    Load frmSeguimientoCosteo
    frmSeguimientoCosteo.Show vbModal
    Set frmSeguimientoCosteo = Nothing
End Sub

Private Sub Command54_Click()
frmSalidasTelaProduccionSinValor.Show 1
End Sub

Private Sub Command55_Click()
frmCierreCostosAsignacionGuias.Show 1
End Sub

Private Sub Command56_Click()
FrmConsistencias_MO_Servicios.Show 1
End Sub

Private Sub Command57_Click()
frmPioPorAnoMesCierre.Show 1
End Sub

Private Sub Command58_Click()
FrmConsolidadoMensualMovAPT.Show 1
End Sub

Private Sub Command59_Click()
frmIngresosValAlmac.Show 1
End Sub

Private Sub Command6_Click()
frmCierreMensualHiladoTejeduria.Show 1
End Sub

Private Sub Command60_Click()
frmCostoServicioPostTintoAnoMes.Show 1
End Sub

Private Sub Command61_Click()
frmCierreBordadosEstampados.Show 1
End Sub

Private Sub Command62_Click()
frmRptCierreBordadosEstampados.Show 1
End Sub

Private Sub Command63_Click()
    frmAnaliticoManoObraConfecciones_Corte.Show 1
End Sub

Private Sub Command64_Click()
    frmAnaliticoManoObraConfecciones_Costura.Show 1
End Sub

Private Sub Command65_Click()
    frmAnaliticoManoObraConfecciones_Acabados.Show 1
End Sub

Private Sub Command66_Click()
frmAnaliticoManoObraConfecciones_Aseguramiento.Show 1
End Sub

Private Sub Command67_Click()
    FrmFacturasAviosItemsAsignadas.Show 1
End Sub

Private Sub Command68_Click()
frmResHilTelServ.Show 1
End Sub

Private Sub Command69_Click()
    frmAperturaCierreContables.Show 1
End Sub

Private Sub Command7_Click()
FrmCalProdTejeduria.Show 1
End Sub

Private Sub Command70_Click()
    FrmConsolidadoMensualMovAPT.Show 1
End Sub

Private Sub Command71_Click()
    frmServicioPostTenidoValorizado.Show 1
End Sub

Private Sub Command72_Click()
    FrmClasificacionSegundas.Show 1
End Sub

Private Sub Command73_Click()
    frm_ProduccionSinMinutosProgramados.Show 1
End Sub

Private Sub Command74_Click()
    FrmMuestraStockHilados.Show 1
End Sub

Private Sub Command75_Click()
    frmResumenMenPlanillaHilCC.Show 1
End Sub

Private Sub Command76_Click()
    frmComparacionMensualPrecioVTAvsCT.Show 1
End Sub

Private Sub Command77_Click()
    frmComparaCTMvsPC.Show 1
End Sub

Private Sub Command78_Click()
    FrmMuestraStockHilados_NET.Show 1
End Sub

Private Sub Command79_Click()
    frmCostoServicioTintoreriaTelasAnoMes.Show 1
End Sub

Private Sub Command8_Click()
FrmValoracionOnLine.Show 1
End Sub

Private Sub Command80_Click()
Frm_ManCosMinConf.Show 1
End Sub

Private Sub Command81_Click()
    frmConsolidadoMensual_HiladoPT.Show 1
End Sub

Private Sub Command82_Click()
    frmMargenDeUtilidadPorClienteAnual.Show 1
End Sub

Private Sub Command83_Click()
    frmHiladosProducidosVSmateriaprima.Show 1
End Sub

Private Sub Command84_Click()
    frmFlujoDeCajaEgresos.Show 1
End Sub

Private Sub Command85_Click()
    frmCierreMensualHiladoAPT.Show 1
End Sub

Private Sub Command86_Click()
    frmMantSaldosIniFinCostosGastos.Show 1
End Sub

Private Sub Command87_Click()
frmMantRepXCC.Show 1
End Sub

Private Sub Command88_Click()
    frmCostosMuestraDesarrolloTelasAnual.Show 1
End Sub

Private Sub Command89_Click()
    frmManAnoMesProcesoHilado.Show 1
End Sub

Private Sub Command9_Click()
FrmMuestraValorizacionTelaCrudaTejeduria.Show 1
End Sub

Private Sub Command90_Click()
frmVtaHilanderiaAnoMes.Show 1
End Sub

Private Sub Command91_Click()
    frmCostoMensualTelaExpor.Show 1
End Sub

Private Sub Command92_Click()
    frmVentasDespachosTejeduriaAnoMes.Show 1
End Sub

Private Sub Command93_Click()
FrmPrendasTerminadas.Show 1
End Sub

Private Sub Command94_Click()
frmTranfAsientosCostos.Show 1
End Sub

Private Sub Command95_Click()
FrmCostoProduccion.Show 1
End Sub

Private Sub Command96_Click()
    frmCostosMuestraLavanderiaProduccionAnoMes.Show 1
End Sub

Private Sub Command97_Click()
    frmMovTextPorAsigFactProv.Show 1
End Sub

Private Sub Command98_Click()
frmIngresosValAlm.Show 1
End Sub

Private Sub Command99_Click()
frmFacturasSinGuias.Show 1
End Sub

Private Sub Form_Load()
'cCONNECT = "Provider=sqloledb;Server=hialpesa3;Database=TEMPO;Integrated Security=SSPI;"
'cCONNECT = "Provider=sqloledb;Server=hialpesa4;Database=hialpesa;Integrated Security=SSPI;"

'cCONNECT = "Provider=sqloledb;Server=hialpesa4;Database=HIALPESA;Integrated Security=SSPI;"

''''''''''''''''''cCONNECT = "Provider=sqloledb;Server=hialpesa4;Database=HIALPESA;Integrated Security=SSPI;"

'cCONNECT = "Provider=sqloledb;Server=SERVER_DEV;Database=HIALPESA;Integrated Security=SSPI;"

'cCONNECT = "Provider=sqloledb;Server=hialpesa4;Database=INKADESIGNS;Integrated Security=SSPI;"

    cCONNECT = "Provider=SQLOLEDB.1;Integrated Security=SSPI;Persist Security Info=False;Initial Catalog=PRECOTEX_TEXTIL;Data Source=serverdata" 'svrsqlbackup"
    'cCONNECT = "Provider=SQLOLEDB.1;Integrated Security=SSPI;Persist Security Info=False;Initial Catalog=ONLY_STAR;Data Source=serverdata" 'svrsqlbackup"
    cSEGURIDAD = "Provider=SQLOLEDB.1;Integrated Security=SSPI;Persist Security Info=False;Initial Catalog=SEGURIDAD;Data Source=serverdata" 'svrsqlbackup"

'cCONNECT = "Provider=sqloledb;Server=hialpesa4;Database=HIALPESA;Integrated Security=SSPI;"
'cCONNECT = "Provider=sqloledb;Server=hialpesa4;Database=hialpesa;Integrated Security=SSPI;"

''''''''''''''cSEGURIDAD = "Provider=sqloledb;Server=hialpesa4;Database=SEGURIDAD;Integrated Security=SSPI;"

'cSEGURIDAD = "Provider=sqloledb;Server=hialpesa4;Database=SEGURIDAD;Integrated Security=SSPI;"

'cCONNECT = "Provider=sqloledb;Server=SERVIDOR;Database=HIALPESA;Integrated Security=SSPI;"
'cSEGURIDAD = "Provider=sqloledb;Server=SERVIDOR;Database=SEGURIDAD;Integrated Security=SSPI;"

'cCONNECT = "Provider=sqloledb;Server=VLUNA;Database=LIVES;Integrated Security=SSPI;"
'cSEGURIDAD = "Provider=sqloledb;Server=VLUNA;Database=SEGURIDAD;Integrated Security=SSPI;"

vusu = "sistemas"
vper = "0001"
vemp = "07"
'vRuta = "\\Servidor\Desarrollo\LIVES_01_10_2002\Pedidos"
vRuta = App.Path
iLanguage = CInt(GetSetting("Visuales", "Settings", "Language", "1"))

End Sub
