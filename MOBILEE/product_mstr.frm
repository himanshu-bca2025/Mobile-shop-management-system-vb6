VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form PRODUCT_MSTR 
   BackColor       =   &H00C0FFFF&
   Caption         =   "Mobile Shop Management System"
   ClientHeight    =   11310
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   22665
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   13.5
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   11310
   ScaleWidth      =   22665
   WindowState     =   2  'Maximized
   Begin VB.ComboBox Combo4 
      Height          =   480
      Left            =   20280
      TabIndex        =   37
      Top             =   4560
      Width           =   2175
   End
   Begin VB.Frame Frame6 
      BackColor       =   &H00C0FFFF&
      Caption         =   "Search"
      Height          =   3975
      Left            =   17400
      TabIndex        =   31
      Top             =   1560
      Width           =   5415
      Begin VB.ComboBox Combo25 
         Height          =   480
         Left            =   2880
         TabIndex        =   69
         Top             =   480
         Width           =   2175
      End
      Begin VB.ComboBox Combo3 
         Height          =   480
         Left            =   2880
         TabIndex        =   36
         Top             =   2280
         Width           =   2175
      End
      Begin VB.ComboBox Combo2 
         Height          =   480
         Left            =   2880
         TabIndex        =   33
         Top             =   1680
         Width           =   2175
      End
      Begin VB.ComboBox Combo1 
         Height          =   480
         Left            =   2880
         TabIndex        =   32
         Top             =   1080
         Width           =   2175
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Search By Type"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Index           =   3
         Left            =   240
         TabIndex        =   70
         Top             =   600
         Width           =   1875
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Search By storage"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Index           =   2
         Left            =   240
         TabIndex        =   39
         Top             =   3120
         Width           =   2205
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Search By colour"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Index           =   1
         Left            =   240
         TabIndex        =   38
         Top             =   2400
         Width           =   2025
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Search By Model"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   240
         TabIndex        =   35
         Top             =   1800
         Width           =   2010
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Search By Company"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Index           =   0
         Left            =   240
         TabIndex        =   34
         Top             =   1200
         Width           =   2400
      End
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Connectivity and System"
      Height          =   3855
      Left            =   1080
      TabIndex        =   22
      Top             =   6360
      Width           =   6975
      Begin VB.ComboBox Combo11 
         Height          =   480
         Left            =   3720
         TabIndex        =   51
         Text            =   "Combo11"
         Top             =   3240
         Width           =   2775
      End
      Begin VB.ComboBox Combo10 
         Height          =   480
         Left            =   3720
         TabIndex        =   50
         Top             =   2640
         Width           =   2775
      End
      Begin VB.ComboBox Combo9 
         Height          =   480
         Left            =   3720
         TabIndex        =   49
         Top             =   2040
         Width           =   2775
      End
      Begin VB.ComboBox Combo8 
         Height          =   480
         Left            =   3720
         TabIndex        =   48
         Top             =   1440
         Width           =   2775
      End
      Begin VB.ComboBox Combo7 
         Height          =   480
         Left            =   3720
         TabIndex        =   47
         Top             =   840
         Width           =   2775
      End
      Begin VB.ComboBox Combo6 
         Height          =   480
         Left            =   3720
         TabIndex        =   46
         Top             =   240
         Width           =   2775
      End
      Begin VB.Label Label25 
         BackStyle       =   0  'Transparent
         Caption         =   "USB Connectivity"
         BeginProperty Font 
            Name            =   "Sitka Text"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   240
         TabIndex        =   28
         Top             =   3240
         Width           =   3015
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackColor       =   &H008080FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Operating System (OS)"
         BeginProperty Font 
            Name            =   "Sitka Text"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Left            =   240
         TabIndex        =   27
         Top             =   1440
         Width           =   3225
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         BackColor       =   &H008080FF&
         BackStyle       =   0  'Transparent
         Caption         =   "SIM Type"
         BeginProperty Font 
            Name            =   "Sitka Text"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Left            =   240
         TabIndex        =   26
         Top             =   360
         Width           =   1320
      End
      Begin VB.Label Label22 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Network Type"
         BeginProperty Font 
            Name            =   "Sitka Text"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Left            =   240
         TabIndex        =   25
         Top             =   840
         Width           =   1965
      End
      Begin VB.Label Label23 
         BackStyle       =   0  'Transparent
         Caption         =   "Bluetooth Support"
         BeginProperty Font 
            Name            =   "Sitka Text"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   240
         TabIndex        =   24
         Top             =   1920
         Width           =   2655
      End
      Begin VB.Label Label24 
         BackStyle       =   0  'Transparent
         Caption         =   "Wi-Fi Support"
         BeginProperty Font 
            Name            =   "Sitka Text"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   240
         TabIndex        =   23
         Top             =   2520
         Width           =   2775
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Hardware and Performance"
      Height          =   5175
      Left            =   9120
      TabIndex        =   13
      Top             =   5040
      Width           =   6375
      Begin VB.ComboBox Combo23 
         Height          =   480
         Left            =   3120
         TabIndex        =   65
         Top             =   600
         Width           =   2535
      End
      Begin VB.ComboBox Combo22 
         Height          =   480
         Left            =   3120
         TabIndex        =   61
         Top             =   4320
         Width           =   2535
      End
      Begin VB.ComboBox Combo21 
         Height          =   480
         Left            =   3120
         TabIndex        =   60
         Top             =   3720
         Width           =   2535
      End
      Begin VB.ComboBox Combo20 
         Height          =   480
         Left            =   3120
         TabIndex        =   59
         Top             =   3120
         Width           =   2535
      End
      Begin VB.ComboBox Combo19 
         Height          =   480
         Left            =   3120
         TabIndex        =   58
         Top             =   2520
         Width           =   2535
      End
      Begin VB.ComboBox Combo18 
         Height          =   480
         Left            =   3120
         TabIndex        =   57
         Top             =   1920
         Width           =   2535
      End
      Begin VB.ComboBox Combo17 
         Height          =   480
         Left            =   3120
         TabIndex        =   56
         Top             =   1320
         Width           =   2535
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         BackColor       =   &H008080FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Storage (ROM)"
         BeginProperty Font 
            Name            =   "Sitka Text"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Left            =   240
         TabIndex        =   20
         Top             =   3120
         Width           =   2085
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         BackColor       =   &H008080FF&
         BackStyle       =   0  'Transparent
         Caption         =   "RAM"
         BeginProperty Font 
            Name            =   "Sitka Text"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Left            =   240
         TabIndex        =   19
         Top             =   2520
         Width           =   660
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         BackColor       =   &H008080FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Processor"
         BeginProperty Font 
            Name            =   "Sitka Text"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Left            =   240
         TabIndex        =   18
         Top             =   600
         Width           =   1365
      End
      Begin VB.Label Label17 
         AutoSize        =   -1  'True
         BackColor       =   &H008080FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Processor Core"
         BeginProperty Font 
            Name            =   "Sitka Text"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Left            =   240
         TabIndex        =   17
         Top             =   1320
         Width           =   2070
      End
      Begin VB.Label Label18 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Battery Capacity"
         BeginProperty Font 
            Name            =   "Sitka Text"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Left            =   240
         TabIndex        =   16
         Top             =   3720
         Width           =   2340
      End
      Begin VB.Label Label21 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "GPU"
         BeginProperty Font 
            Name            =   "Sitka Text"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Left            =   240
         TabIndex        =   15
         Top             =   1800
         Width           =   600
      End
      Begin VB.Label Label27 
         BackStyle       =   0  'Transparent
         Caption         =   "Weight"
         BeginProperty Font 
            Name            =   "Sitka Text"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   240
         TabIndex        =   14
         Top             =   4200
         Width           =   2175
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Display and Camera Details"
      Height          =   3135
      Left            =   9120
      TabIndex        =   9
      Top             =   1680
      Width           =   6495
      Begin VB.ComboBox Combo15 
         Height          =   480
         Left            =   3360
         TabIndex        =   55
         Top             =   2520
         Width           =   2415
      End
      Begin VB.ComboBox Combo14 
         Height          =   480
         Left            =   3360
         TabIndex        =   54
         Top             =   1920
         Width           =   2415
      End
      Begin VB.ComboBox Combo13 
         Height          =   480
         Left            =   3360
         TabIndex        =   53
         Top             =   1320
         Width           =   2415
      End
      Begin VB.ComboBox Combo12 
         Height          =   480
         Left            =   3360
         TabIndex        =   52
         Top             =   600
         Width           =   2415
      End
      Begin VB.Label Label20 
         AutoSize        =   -1  'True
         BackColor       =   &H008080FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Back Camera"
         BeginProperty Font 
            Name            =   "Sitka Text"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Left            =   360
         TabIndex        =   21
         Top             =   2520
         Width           =   1800
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         BackColor       =   &H008080FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Display Type"
         BeginProperty Font 
            Name            =   "Sitka Text"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Left            =   360
         TabIndex        =   12
         Top             =   1320
         Width           =   1845
      End
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         BackColor       =   &H008080FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Display Size"
         BeginProperty Font 
            Name            =   "Sitka Text"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Left            =   360
         TabIndex        =   11
         Top             =   615
         Width           =   1725
      End
      Begin VB.Label Label19 
         AutoSize        =   -1  'True
         BackColor       =   &H008080FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Front Camera"
         BeginProperty Font 
            Name            =   "Sitka Text"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Left            =   360
         TabIndex        =   10
         Top             =   1920
         Width           =   1920
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Basic Product Details"
      Height          =   4575
      Left            =   1080
      TabIndex        =   0
      Top             =   1560
      Width           =   6975
      Begin VB.ComboBox Combo24 
         Height          =   480
         Left            =   3600
         Sorted          =   -1  'True
         TabIndex        =   66
         Top             =   2160
         Width           =   2895
      End
      Begin VB.ComboBox Combo16 
         Height          =   480
         Left            =   3600
         TabIndex        =   63
         Top             =   960
         Width           =   2895
      End
      Begin VB.ComboBox Combo5 
         Height          =   480
         Left            =   3600
         TabIndex        =   45
         Top             =   1560
         Width           =   2895
      End
      Begin VB.TextBox Text5 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   3600
         TabIndex        =   30
         Top             =   3960
         Width           =   2895
      End
      Begin VB.TextBox Text4 
         Appearance      =   0  'Flat
         Height          =   495
         Left            =   3600
         TabIndex        =   2
         Top             =   2760
         Width           =   2895
      End
      Begin MSComCtl2.DTPicker DTPicker1 
         Height          =   495
         Left            =   3600
         TabIndex        =   1
         Top             =   3360
         Width           =   2895
         _ExtentX        =   5106
         _ExtentY        =   873
         _Version        =   393216
         CustomFormat    =   "dd MMM yyyy"
         Format          =   253952003
         CurrentDate     =   44438
      End
      Begin VB.Label Label26 
         AutoSize        =   -1  'True
         BackColor       =   &H008080FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Product Type"
         BeginProperty Font 
            Name            =   "Sitka Text"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Left            =   360
         TabIndex        =   64
         Top             =   960
         Width           =   1860
      End
      Begin VB.Label text1 
         Height          =   495
         Left            =   3600
         TabIndex        =   62
         Top             =   360
         Width           =   2895
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         BackColor       =   &H008080FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Colour"
         BeginProperty Font 
            Name            =   "Sitka Text"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Left            =   360
         TabIndex        =   8
         Top             =   2760
         Width           =   930
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackColor       =   &H008080FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Company Name"
         BeginProperty Font 
            Name            =   "Sitka Text"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Left            =   360
         TabIndex        =   7
         Top             =   1560
         Width           =   2190
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackColor       =   &H008080FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Model Name"
         BeginProperty Font 
            Name            =   "Sitka Text"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Left            =   360
         TabIndex        =   6
         Top             =   2160
         Width           =   1755
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Product Price"
         BeginProperty Font 
            Name            =   "Sitka Text"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Left            =   360
         TabIndex        =   5
         Top             =   3960
         Width           =   1875
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H008080FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Product Code"
         BeginProperty Font 
            Name            =   "Sitka Text"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   540
         Left            =   360
         TabIndex        =   4
         Top             =   360
         Width           =   1845
      End
      Begin VB.Label Label15 
         AutoSize        =   -1  'True
         BackColor       =   &H008080FF&
         BackStyle       =   0  'Transparent
         Caption         =   "Manufacturing Date"
         BeginProperty Font 
            Name            =   "Sitka Text"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Left            =   360
         TabIndex        =   3
         Top             =   3360
         Width           =   2820
      End
   End
   Begin VB.Frame Frame5 
      BackColor       =   &H00C0FFFF&
      Caption         =   "Action Button"
      Height          =   2655
      Left            =   17400
      TabIndex        =   29
      Top             =   7560
      Width           =   5415
      Begin VB.Image Image5 
         Height          =   585
         Left            =   3360
         Picture         =   "product_mstr.frx":0000
         Stretch         =   -1  'True
         Top             =   1875
         Width           =   1830
      End
      Begin VB.Image Image4 
         Height          =   540
         Left            =   120
         Picture         =   "product_mstr.frx":0F2F
         Stretch         =   -1  'True
         Top             =   1920
         Width           =   1800
      End
      Begin VB.Image Image3 
         Height          =   660
         Left            =   3450
         Picture         =   "product_mstr.frx":118EC
         Stretch         =   -1  'True
         Top             =   480
         Width           =   1680
      End
      Begin VB.Image Image2 
         Height          =   615
         Left            =   1875
         Picture         =   "product_mstr.frx":27234
         Stretch         =   -1  'True
         Top             =   1200
         Width           =   1590
      End
      Begin VB.Image Image1 
         Height          =   660
         Left            =   50
         Picture         =   "product_mstr.frx":28667
         Stretch         =   -1  'True
         Top             =   600
         Width           =   1635
      End
   End
   Begin VB.Frame Frame7 
      BackColor       =   &H00C0FFFF&
      Height          =   12855
      Left            =   0
      TabIndex        =   40
      Top             =   1200
      Width           =   23055
      Begin MSDataGridLib.DataGrid DataGrid1 
         Bindings        =   "product_mstr.frx":29EA6
         Height          =   3255
         Left            =   120
         TabIndex        =   43
         Top             =   9120
         Width           =   22575
         _ExtentX        =   39820
         _ExtentY        =   5741
         _Version        =   393216
         HeadLines       =   1
         RowHeight       =   19
         FormatLocked    =   -1  'True
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   23
         BeginProperty Column00 
            DataField       =   "PCODE"
            Caption         =   "Product Code"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   16393
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column01 
            DataField       =   "CMP_NM"
            Caption         =   "Company Name"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   16393
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column02 
            DataField       =   "MODEL_NM"
            Caption         =   "Model Name"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   16393
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column03 
            DataField       =   "P_COLOUR"
            Caption         =   "Product Colour"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   16393
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column04 
            DataField       =   "MFG_DATE"
            Caption         =   "MFG_DATE"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   16393
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column05 
            DataField       =   "PRO_AMT"
            Caption         =   "Product Amount"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   16393
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column06 
            DataField       =   "DISP_SZ"
            Caption         =   "Display Size"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   16393
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column07 
            DataField       =   "DISP_TY"
            Caption         =   "Display Type"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   16393
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column08 
            DataField       =   "FRNT_CM"
            Caption         =   "Front Camera"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   16393
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column09 
            DataField       =   "BCK_CM"
            Caption         =   "Back Camera"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   16393
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column10 
            DataField       =   "SM_TY"
            Caption         =   "Sim Type"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   16393
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column11 
            DataField       =   "NTW_TY"
            Caption         =   "Network Type"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   16393
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column12 
            DataField       =   "OS"
            Caption         =   "Operating System"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   16393
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column13 
            DataField       =   "BT_SPRT"
            Caption         =   "Bluetooth"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   16393
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column14 
            DataField       =   "WIFI"
            Caption         =   "WIFI"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   16393
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column15 
            DataField       =   "USB_CNTY"
            Caption         =   "USB Connectivity"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   16393
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column16 
            DataField       =   "PRCSR"
            Caption         =   "Processor"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   16393
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column17 
            DataField       =   "PRCSR_CR"
            Caption         =   "Processor Core"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   16393
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column18 
            DataField       =   "GPU"
            Caption         =   "GPU"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   16393
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column19 
            DataField       =   "RAM"
            Caption         =   "RAM"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   16393
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column20 
            DataField       =   "ROM"
            Caption         =   "ROM"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   16393
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column21 
            DataField       =   "BTRY"
            Caption         =   "Battery"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   16393
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column22 
            DataField       =   "WEIGHT"
            Caption         =   "WEIGHT"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   16393
               SubFormatType   =   0
            EndProperty
         EndProperty
         SplitCount      =   1
         BeginProperty Split0 
            BeginProperty Column00 
               ColumnWidth     =   2775.118
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   2505.26
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   2505.26
            EndProperty
            BeginProperty Column03 
               ColumnWidth     =   1800
            EndProperty
            BeginProperty Column04 
               ColumnWidth     =   1604.976
            EndProperty
            BeginProperty Column05 
               ColumnWidth     =   1695.118
            EndProperty
            BeginProperty Column06 
               ColumnWidth     =   1500.095
            EndProperty
            BeginProperty Column07 
               ColumnWidth     =   1500.095
            EndProperty
            BeginProperty Column08 
               ColumnWidth     =   1500.095
            EndProperty
            BeginProperty Column09 
               ColumnWidth     =   1995.024
            EndProperty
            BeginProperty Column10 
               ColumnWidth     =   1500.095
            EndProperty
            BeginProperty Column11 
               ColumnWidth     =   2294.929
            EndProperty
            BeginProperty Column12 
               ColumnWidth     =   2775.118
            EndProperty
            BeginProperty Column13 
               ColumnWidth     =   2775.118
            EndProperty
            BeginProperty Column14 
               ColumnWidth     =   2775.118
            EndProperty
            BeginProperty Column15 
               ColumnWidth     =   1814.74
            EndProperty
            BeginProperty Column16 
               ColumnWidth     =   2775.118
            EndProperty
            BeginProperty Column17 
               ColumnWidth     =   2775.118
            EndProperty
            BeginProperty Column18 
               ColumnWidth     =   2534.74
            EndProperty
            BeginProperty Column19 
               ColumnWidth     =   1814.74
            EndProperty
            BeginProperty Column20 
               ColumnWidth     =   1814.74
            EndProperty
            BeginProperty Column21 
               ColumnWidth     =   2775.118
            EndProperty
            BeginProperty Column22 
               ColumnWidth     =   2055.118
            EndProperty
         EndProperty
      End
      Begin MSAdodcLib.Adodc Adodc1 
         Height          =   375
         Left            =   4920
         Top             =   9840
         Width           =   2655
         _ExtentX        =   4683
         _ExtentY        =   688
         ConnectMode     =   0
         CursorLocation  =   3
         IsolationLevel  =   -1
         ConnectionTimeout=   15
         CommandTimeout  =   30
         CursorType      =   3
         LockType        =   3
         CommandType     =   8
         CursorOptions   =   0
         CacheSize       =   50
         MaxRecords      =   0
         BOFAction       =   0
         EOFAction       =   0
         ConnectStringType=   1
         Appearance      =   1
         BackColor       =   -2147483643
         ForeColor       =   -2147483640
         Orientation     =   0
         Enabled         =   -1
         Connect         =   "Provider=MSDAORA.1;User ID=prj2531d/PRJ2531D;Persist Security Info=False"
         OLEDBString     =   "Provider=MSDAORA.1;User ID=prj2531d/PRJ2531D;Persist Security Info=False"
         OLEDBFile       =   ""
         DataSourceName  =   ""
         OtherAttributes =   ""
         UserName        =   ""
         Password        =   ""
         RecordSource    =   "SELECT * FROM PRODUCT_SPEC"
         Caption         =   "Adodc1"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _Version        =   393216
      End
      Begin VB.Frame Frame8 
         BackColor       =   &H00C0FFFF&
         Caption         =   "View and Print Options"
         Height          =   1935
         Left            =   17400
         TabIndex        =   41
         Top             =   4440
         Width           =   5415
         Begin VB.CommandButton Command2 
            Caption         =   "Print Collective"
            Height          =   375
            Left            =   960
            TabIndex        =   73
            Top             =   1320
            Width           =   2895
         End
         Begin VB.CommandButton Command1 
            Caption         =   "View Collective"
            Height          =   375
            Left            =   240
            TabIndex        =   44
            Top             =   600
            Width           =   2415
         End
         Begin VB.CommandButton Command8 
            Caption         =   "Print Selective"
            Height          =   375
            Left            =   2880
            TabIndex        =   42
            Top             =   600
            Width           =   2415
         End
      End
   End
   Begin VB.PictureBox Picture1 
      BackColor       =   &H00FFFFFF&
      Height          =   14535
      Left            =   0
      ScaleHeight     =   14475
      ScaleWidth      =   23115
      TabIndex        =   71
      Top             =   -120
      Width           =   23175
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "PRODUCT SPECIFICATION"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   27.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400000&
         Height          =   750
         Left            =   6300
         TabIndex        =   72
         Top             =   360
         Width           =   7545
      End
   End
   Begin VB.Label Label29 
      Caption         =   "Label29"
      Height          =   375
      Left            =   3120
      TabIndex        =   68
      Top             =   1440
      Width           =   2175
   End
   Begin VB.Label Label28 
      Caption         =   "Label28"
      Height          =   375
      Left            =   1080
      TabIndex        =   67
      Top             =   1440
      Width           =   1575
   End
End
Attribute VB_Name = "PRODUCT_MSTR"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

'================ CLEAR FORM =================
Private Sub ClearForm()
    ' Text clear
    Text1.Caption = ""
    Text4.Text = ""
    Text5.Text = ""

    ' Combo clear
    Combo5.Text = ""
    Combo6.Text = ""
    Combo7.Text = ""
    Combo8.Text = ""
    Combo9.Text = ""
    Combo10.Text = ""
    Combo11.Text = ""
    Combo12.Text = ""
    Combo13.Text = ""
    Combo14.Text = ""
    Combo15.Text = ""
    Combo17.Text = ""
    Combo18.Text = ""
    Combo19.Text = ""
    Combo20.Text = ""
    Combo21.Text = ""
    Combo22.Text = ""
    Combo23.Text = ""

    ' Search combos clear
    Combo1.Text = ""
    Combo2.Text = ""
    Combo3.Text = ""
    Combo4.Text = ""
    Combo25.Text = ""
End Sub
Private Sub LoadCombos()
    '================ SEARCH COMBOS =================
    ' Product Type (Search)
    Combo25.Clear
    SQL = "SELECT DISTINCT PTYPE FROM CMP_MOD ORDER BY PTYPE"
    Set R = C.Execute(SQL)
    Do While Not R.EOF
        Combo25.AddItem R.Fields(0)
        R.MoveNext
    Loop

    ' Company (Search)
    Combo1.Clear
    SQL = "SELECT DISTINCT CMP_NM FROM PRODUCT_SPEC ORDER BY CMP_NM"
    Set R = C.Execute(SQL)
    Do While Not R.EOF
        Combo1.AddItem R.Fields(0)
        R.MoveNext
    Loop

    ' Model (Search)
    Combo2.Clear
    SQL = "SELECT DISTINCT MODEL_NM FROM PRODUCT_SPEC ORDER BY MODEL_NM"
    Set R = C.Execute(SQL)
    Do While Not R.EOF
        Combo2.AddItem R.Fields(0)
        R.MoveNext
    Loop

    ' Colour (Search)
    Combo3.Clear
    SQL = "SELECT DISTINCT P_COLOUR FROM PRODUCT_SPEC ORDER BY P_COLOUR"
    Set R = C.Execute(SQL)
    Do While Not R.EOF
        Combo3.AddItem R.Fields(0)
        R.MoveNext
    Loop

    ' Storage (Search)
    Combo4.Clear
    SQL = "SELECT DISTINCT ROM FROM PRODUCT_SPEC ORDER BY ROM"
    Set R = C.Execute(SQL)
    Do While Not R.EOF
        Combo4.AddItem R.Fields(0)
        R.MoveNext
    Loop

    '================ MAIN FORM COMBOS =================
    ' Product Type (Form)
    Combo16.Clear
    SQL = "SELECT DISTINCT PTYPE FROM CMP_MOD ORDER BY PTYPE"
    Set R = C.Execute(SQL)
    Do While Not R.EOF
        Combo16.AddItem R.Fields(0)
        R.MoveNext
    Loop

    ' Company Name (Form)
    Combo5.Clear
    SQL = "SELECT DISTINCT CMP_NM FROM PRODUCT_SPEC ORDER BY CMP_NM"
    Set R = C.Execute(SQL)
    Do While Not R.EOF
        Combo5.AddItem R.Fields(0)
        R.MoveNext
    Loop

    ' Model Name (Form)
    Combo24.Clear
    SQL = "SELECT DISTINCT MODEL_NM FROM PRODUCT_SPEC ORDER BY MODEL_NM"
    Set R = C.Execute(SQL)
    Do While Not R.EOF
        Combo24.AddItem R.Fields(0)
        R.MoveNext
    Loop

    ' Baaki ke specification combos (SIM, Network, OS, etc.)
    
        Combo6.Clear
        Combo6.AddItem "Single SIM"
        Combo6.AddItem "Dual SIM"
        Combo6.AddItem "MICRO SIM"
        Combo6.AddItem "NANO SIM"
        Combo6.AddItem "eSIM"
        Combo6.AddItem "NANO+eSIM"
    
        Combo7.Clear
        Combo7.AddItem "2G"
        Combo7.AddItem "3G"
        Combo7.AddItem "4G"
        Combo7.AddItem "5G"
    
        Combo8.Clear
        Combo8.AddItem "Basic OS"
        Combo8.AddItem "Feature OS"
        Combo8.AddItem "Android 12"
        Combo8.AddItem "Android 13"
        Combo8.AddItem "Android 14"
        Combo8.AddItem "Android 15"
        Combo8.AddItem "Android 16"
        Combo8.AddItem "iOS 13"
        Combo8.AddItem "iOS 14"
        Combo8.AddItem "iOS 15"
        Combo8.AddItem "iOS 16"
        Combo8.AddItem "iOS 17"
        

        Combo9.Clear
        Combo9.AddItem "Yes"
        Combo9.AddItem "No"
        Combo9.AddItem "Bluetooth v5.0"
        Combo9.AddItem "Bluetooth v5.2"
        Combo9.AddItem "Bluetooth v5.6"
        Combo9.AddItem "Bluetooth v6.0"
    
        Combo10.Clear
        Combo10.AddItem "yes"
        Combo10.AddItem "No"
        Combo10.AddItem "Wi-Fi 5"
        Combo10.AddItem "Wi-Fi 6"
    
        Combo11.Clear
        Combo11.AddItem "Micro USB"
        Combo11.AddItem "USB Type-C"
        Combo11.AddItem "Lightning"
        
        Combo12.Clear
        Combo12.AddItem "1.8"""
        Combo12.AddItem "2.0"""
        Combo12.AddItem "2.4"""
        Combo12.AddItem "2.8"""
        Combo12.AddItem "3.0"""
        Combo12.AddItem "6.0"""
        Combo12.AddItem "6.2"""
        Combo12.AddItem "6.5"""
        Combo12.AddItem "6.7"""
        Combo12.AddItem "6.9"""
    
        Combo13.Clear
        Combo13.AddItem "N/A"
        Combo13.AddItem "AMOLED"
        Combo13.AddItem "SUPER AMOLED"
        Combo13.AddItem "OLED"
        Combo13.AddItem "RETINA DISPLAY"
    
        Combo14.Clear
        Combo14.AddItem "N/A"
        Combo14.AddItem "24 MP"
        Combo14.AddItem "32 MP"
        Combo14.AddItem "48 MP"
        Combo14.AddItem "50 MP"
        
        Combo15.Clear
        Combo15.AddItem "N/A"
        Combo15.AddItem "48 MP"
        Combo15.AddItem "108 MP"
        Combo15.AddItem "48+8 MP"
        Combo15.AddItem "50+12+10 MP"
        
        Combo17.Clear
        Combo17.AddItem "DUAL CORE"
        Combo17.AddItem "Quad-Core"
        Combo17.AddItem "HEXA CORE"
        Combo17.AddItem "Octa-Core"
    
        Combo18.Clear
        Combo18.AddItem "N/A"
        Combo18.AddItem "Adreno 610": Combo18.AddItem "Adreno 660": Combo18.AddItem "Mali-G52": Combo18.AddItem "Apple GPU"
    
        Combo19.Clear
        Combo19.AddItem "N/A"
        Combo19.AddItem "4 GB"
        Combo19.AddItem "8 GB"
        Combo19.AddItem "12 GB"
        Combo19.AddItem "16 GB"
    
        Combo20.Clear
        Combo20.AddItem "N/A"
        Combo20.AddItem "64 GB"
        Combo20.AddItem "128 GB"
        Combo20.AddItem "256 GB"
        Combo20.AddItem "512 GB"
        Combo20.AddItem "1 TB"
    
        Combo21.Clear
        Combo21.AddItem "900 mAh"
        Combo21.AddItem "1000 mAh"
        Combo21.AddItem "1100 mAh"
        Combo21.AddItem "1200 mAh"
        Combo21.AddItem "1500 mAh"
        Combo21.AddItem "3500 mAh"
        Combo21.AddItem "4000 mAh"
        Combo21.AddItem "4200 mAh"
        Combo21.AddItem "4500 mAh"
        Combo21.AddItem "5000 mAh"
    
        Combo22.Clear
        Combo22.AddItem "100 g"
        Combo22.AddItem "120 g"
        Combo22.AddItem "140 g"
        Combo22.AddItem "150 g"
        Combo22.AddItem "160 g"
        Combo22.AddItem "170 g"
        Combo22.AddItem "200 g"

End Sub


Private Sub Combo1_Click()
 Combo2.Clear
    SQL = "SELECT DISTINCT MODEL_NM FROM PRODUCT_SPEC WHERE PTYPE='" & Combo25.Text & "' AND CMP_NM='" & Combo1.Text & "' ORDER BY MODEL_NM"
    Set R = C.Execute(SQL)
    Do While Not R.EOF
        Combo2.AddItem R.Fields(0)
        R.MoveNext
    Loop

    ' DataGrid filter by Type + Company
    Adodc1.RecordSource = "SELECT * FROM PRODUCT_SPEC WHERE PTYPE='" & Combo25.Text & "' AND CMP_NM='" & Combo1.Text & "'"
    Adodc1.Refresh
    
    
    End Sub


Private Sub Combo2_Click()
ApplyFilter

 Combo3.Clear
    SQL = "SELECT DISTINCT P_COLOUR FROM PRODUCT_SPEC WHERE PTYPE='" & Combo25.Text & "' AND CMP_NM='" & Combo1.Text & "' AND MODEL_NM='" & Combo2.Text & "' ORDER BY P_COLOUR"
    Set R = C.Execute(SQL)
    Do While Not R.EOF
        Combo3.AddItem R.Fields(0)
        R.MoveNext
    Loop

    ' DataGrid filter by Type + Company + Model
    Adodc1.RecordSource = "SELECT * FROM PRODUCT_SPEC WHERE PTYPE='" & Combo25.Text & "' AND CMP_NM='" & Combo1.Text & "' AND MODEL_NM='" & Combo2.Text & "'"
    Adodc1.Refresh
    
End Sub

Private Sub Combo24_Click()
    ' Database Connection
    CONN
    
    ' 1. Prefix banaye: ProductType + Company + Model
    Dim prefix As String
    prefix = UCase(Left(Combo16.Text, 1)) & "-" & UCase(Left(Combo5.Text, 3)) & "-" & UCase(Combo24.Text) & "-"
    
    ' 2. Global auto number generate kare (poore table ke max number check karke)
    Dim SQL As String
    Dim R As Object
    Dim nextNum As Integer
    
    ' REGEXP_SUBSTR se last number extract karo
    SQL = "SELECT MAX(TO_NUMBER(REGEXP_SUBSTR(PCODE, '[0-9]+$'))) FROM PRODUCT_SPEC"
    Set R = C.Execute(SQL)
    
    If IsNull(R.Fields(0)) Then
        nextNum = 1
    Else
        nextNum = R.Fields(0) + 1
    End If
    
    ' 3. Final PCODE set karo
    Text1.Caption = prefix & Format(nextNum, "000")
End Sub

'================ COMBO EVENTS =================
Private Sub Combo25_Click()
    ApplyFilter
    
    ' Company load based on Type
    Combo1.Clear
    SQL = "SELECT DISTINCT CMP_NM FROM PRODUCT_SPEC WHERE PTYPE='" & Combo25.Text & "' ORDER BY CMP_NM"
    Set R = C.Execute(SQL)
    Do While Not R.EOF
        Combo1.AddItem R.Fields(0)
        R.MoveNext
    Loop

    ' DataGrid filter by Type
    Adodc1.RecordSource = "SELECT * FROM PRODUCT_SPEC WHERE PTYPE='" & Combo25.Text & "'"
    Adodc1.Refresh
    Set DataGrid1.DataSource = Adodc1
End Sub


Private Sub Combo3_Click()
    ApplyFilter
    
    Combo4.Clear
    SQL = "SELECT DISTINCT ROM FROM PRODUCT_SPEC WHERE PTYPE='" & Combo25.Text & "' AND CMP_NM='" & Combo1.Text & "' AND MODEL_NM='" & Combo2.Text & "' AND P_COLOUR='" & Combo3.Text & "' ORDER BY ROM"
    Set R = C.Execute(SQL)
    Do While Not R.EOF
        Combo4.AddItem R.Fields(0)
        R.MoveNext
    Loop

    ' DataGrid filter by Type + Company + Model + Colour
    Adodc1.RecordSource = "SELECT * FROM PRODUCT_SPEC WHERE PTYPE='" & Combo25.Text & "' AND CMP_NM='" & Combo1.Text & "' AND MODEL_NM='" & Combo2.Text & "' AND P_COLOUR='" & Combo3.Text & "'"
    Adodc1.Refresh
End Sub

Private Sub Combo4_Click()
    ApplyFilter
    
    'Private Sub Combo4_Click()
    ' DataGrid filter by Type + Company + Model + Colour + Storage
    Adodc1.RecordSource = "SELECT * FROM PRODUCT_SPEC WHERE PTYPE='" & Combo25.Text & "' AND CMP_NM='" & Combo1.Text & "' AND MODEL_NM='" & Combo2.Text & "' AND P_COLOUR='" & Combo3.Text & "' AND ROM='" & Combo4.Text & "'"
    Adodc1.Refresh
End Sub


Private Sub Combo5_Click()
    Dim comp As String
    Dim pType As String
    Dim SQL As String

    comp = Trim(Combo5.Text)
    pType = UCase(Trim(Combo16.Text))

    Combo24.Clear

    If pType = "" Or comp = "" Then Exit Sub

    ' Load models from CMP_MOD
    SQL = "SELECT DISTINCT MODEL FROM CMP_MOD WHERE PTYPE='" & Replace(pType, "'", "''") & "' AND CMP_NAME='" & Replace(comp, "'", "''") & "' ORDER BY MODEL"
    Set R = C.Execute(SQL)
    Do While Not R.EOF
        Combo24.AddItem R.Fields(0)
        R.MoveNext
    Loop

    ' Sirf SMARTPHONE ke liye company-specific refine karo
    If pType = "SMARTPHONE" Then
        ApplyCompanySpecificOptions comp, pType
    End If
End Sub



Private Sub Command1_Click()
Adodc1.RecordSource = "SELECT * FROM PRODUCT_SPEC"
Adodc1.Refresh

End Sub

Private Sub Command9_Click()

End Sub



Private Sub Command2_Click()
 ' <-- Yahan apne "Print Collective" button ka actual naam likhein
    
    On Error GoTo PrintError

    ' 1. Agar DataEnvironment pehle se open/memory mein hai toh use close karein
    If DataEnvironment1.rsCommand10.State = 1 Then
        DataEnvironment1.rsCommand10.Close
    End If

    ' 2. Collective Print mein hume koi ID ya PCODE pass nahi karna hota
    ' Isliye hum Command9 ko bina kisi bracket/parameter ke direct call karenge
    DataEnvironment1.Command10

    ' 3. DataReport9 ko DataEnvironment se link karein
    Set DataReport9.DataSource = DataEnvironment1
    DataReport9.DataMember = "Command10"
    
    ' 4. Purani report ka data cache se hatane ke liye Refresh karein
    On Error Resume Next
    DataReport9.Refresh
    On Error GoTo PrintError

    ' 5. Final Report screen par show karein
    DataReport9.Show
    
    Exit Sub

PrintError:
    MsgBox "ERROR while printing collective report!" & vbCrLf & vbCrLf & _
           "Error No : " & Err.Number & vbCrLf & _
           "Details  : " & Err.Description, vbCritical, "Print Error"
End Sub


Private Sub Command8_Click() ' <-- Yahan apne 'Print Selective' button ka actual naam likhein
    ' 1. Check karein ki Product Code (text1.Caption) khali toh nahi hai
    If Trim(Text1.Caption) = "" Then
        MsgBox "Please select a product from the grid first to print its specification!", _
               vbExclamation, "No Product Selected"
        Exit Sub
    End If

    On Error GoTo PrintError

    ' 2. Agar DataEnvironment pehle se open hai toh use close karein
    If DataEnvironment1.rsCommand9.State = 1 Then
        DataEnvironment1.rsCommand9.Close
    End If

    ' 3. Jo Product Code screen par hai (text1.Caption), wo Command9 ko pass karein
    DataEnvironment1.Command9 Text1.Caption

    ' 4. DataReport ko DataEnvironment se link karein
    Set DataReport8.DataSource = DataEnvironment1
    DataReport8.DataMember = "Command9"
    
    ' Purani report cache clear karne ke liye refresh
    On Error Resume Next
    DataReport8.Refresh
    On Error GoTo PrintError

    ' 5. Final Report show karein
    DataReport8.Show
    Exit Sub

PrintError:
    MsgBox "ERROR while printing selective report!" & vbCrLf & vbCrLf & _
           "Error No : " & Err.Number & vbCrLf & _
           "Details  : " & Err.Description, vbCritical, "Print Error"
End Sub

Private Sub image2_Click()
    ' 1. Validation - common mandatory fields
    If Trim(Combo16.Text) = "" Or _
       Trim(Combo5.Text) = "" Or _
       Trim(Combo24.Text) = "" Or _
       Trim(Text4.Text) = "" Or _
       Trim(Text5.Text) = "" Or _
       Trim(Combo8.Text) = "" Then

        MsgBox "Please fill all mandatory fields before saving.", vbExclamation, "Missing Information"
        Exit Sub
    End If

    ' Agar SMARTPHONE hai to extra fields check karo
    If Combo16.Text = "SMARTPHONE" Then
        If Trim(Combo23.Text) = "" Or _
           Trim(Combo17.Text) = "" Or _
           Trim(Combo19.Text) = "" Or _
           Trim(Combo20.Text) = "" Or _
           Trim(Combo12.Text) = "" Or _
           Trim(Combo13.Text) = "" Or _
           Trim(Combo14.Text) = "" Or _
           Trim(Combo15.Text) = "" Then
           
           MsgBox "Please fill smartphone specifications before saving.", vbExclamation, "Missing Information"
           Exit Sub
        End If
    End If

    ' 2. Database connection
    CONN

    ' 3. PCODE generate (ProductType + Company + Model + Global Auto Number)
    Dim prefix As String
    prefix = UCase(Left(Combo16.Text, 1)) & "-" & UCase(Left(Combo5.Text, 3)) & "-" & UCase(Combo24.Text) & "-"

    Dim SQL As String
    Dim R As Object
    Dim nextNum As Integer

    SQL = "SELECT MAX(TO_NUMBER(REGEXP_SUBSTR(PCODE, '[0-9]+$'))) FROM PRODUCT_SPEC"
    Set R = C.Execute(SQL)

    If IsNull(R.Fields(0)) Then
        nextNum = 1
    Else
        nextNum = R.Fields(0) + 1
    End If

    Text1.Caption = prefix & Format(nextNum, "000")

    ' 4. Product Type ke hisaab se values set karo
    Dim gpuVal As String, procVal As String, coreVal As String, dispTy As String, frCam As String
    Dim ramVal As String, romVal As String

    If Combo16.Text = "BARPHONE" Then
        gpuVal = "N/A"
        procVal = "N/A"
        coreVal = "N/A"
        dispTy = "N/A"
        frCam = "N/A"
    Else
        gpuVal = Combo18.Text
        procVal = Combo23.Text
        coreVal = Combo17.Text
        dispTy = Combo13.Text
        frCam = Combo14.Text
    End If

    ' RAM aur ROM hamesha mandatory
    If Trim(Combo19.Text) = "" Then
        ramVal = "N/A"
    Else
        ramVal = Combo19.Text
    End If

    If Trim(Combo20.Text) = "" Then
        romVal = "N/A"
    Else
        romVal = Combo20.Text
    End If

    ' 5. Insert query
    SQL = "INSERT INTO PRODUCT_SPEC " & _
          "(PCODE, PTYPE, CMP_NM, MODEL_NM, P_COLOUR, MFG_DATE, PRO_AMT, DISP_SZ, DISP_TY, FRNT_CM, BCK_CM, " & _
          "SM_TY, NTW_TY, OS, BT_SPRT, WIFI, USB_CNTY, PRCSR, PRCSR_CR, GPU, RAM, ROM, BTRY, WEIGHT) " & _
          "VALUES('" & Text1.Caption & "', '" & Combo16.Text & "', '" & Combo5.Text & "', '" & Combo24.Text & "', '" & Text4.Text & "', " & _
          "TO_DATE('" & Format(DTPicker1.Value, "dd-MMM-yyyy") & "','DD-MON-YYYY'), " & Val(Text5.Text) & ", " & _
          "'" & Combo12.Text & "', '" & dispTy & "', '" & frCam & "', '" & Combo15.Text & "', " & _
          "'" & Combo6.Text & "', '" & Combo7.Text & "', '" & Combo8.Text & "', '" & Combo9.Text & "', '" & Combo10.Text & "', '" & Combo11.Text & "', " & _
          "'" & procVal & "', '" & coreVal & "', '" & gpuVal & "', '" & ramVal & "', '" & romVal & "', '" & Combo21.Text & "', '" & Combo22.Text & "')"

    ' 6. Execute query
    Set R = C.Execute(SQL)

    ' 7. Success message
    MsgBox "Record Saved Successfully", vbInformation, "Success"

    ' 8. Clear form aur refresh
    Call ClearForm
    Adodc1.Refresh
    Text1.Caption = ""
    Image2.Enabled = False
End Sub

Private Sub image4_Click()
    If Trim(Text1.Caption) = "" Then
        MsgBox "No record selected to delete.", vbExclamation
        Exit Sub
    End If

    Dim ans As Integer
    ans = MsgBox("Are you sure you want to delete this record?", vbYesNo + vbQuestion, "Confirm Delete")
    If ans = vbNo Then Exit Sub

    Dim SQL As String
    SQL = "DELETE FROM PRODUCT_SPEC WHERE PCODE='" & Text1.Caption & "'"
    C.Execute SQL

    MsgBox "Record Deleted Successfully", vbInformation
    Adodc1.Refresh
    Call ClearForm
    Text1.Caption = ""
    Image3.Enabled = False
    Image4.Enabled = False
    
    End Sub

Private Sub Image1_Click()
    Dim SQL As String
    
    Call ClearForm
    Call LoadCombos

    Image2.Enabled = True   ' Save enable
    Image3.Enabled = False  ' Update disable
    Image4.Enabled = False  ' Delete disable

    ' Product Code generate
    SQL = "SELECT MAX(TO_NUMBER(REGEXP_REPLACE(PCODE, '[^0-9]', ''))) FROM PRODUCT_SPEC"
    Set R = C.Execute(SQL)
    If IsNull(R.Fields(0)) Then
        Text1.Caption = "PHN001"
    Else
        Text1.Caption = "PHN" & Format(R.Fields(0) + 1, "000")
    End If
End Sub


Private Sub image5_Click()
RS = MsgBox("DO YOU WANT TO EXIT", vbInformation + vbYesNo, "FOR CLOSE")
If RS = vbYes Then
Unload Me
End If

End Sub

Private Sub Form_Load()
    CONN
    ' Clear form
        Call ClearForm
        Call LoadCombos
    
    ' Disable buttons initially
    Image2.Enabled = False
    Image3.Enabled = False
    Image4.Enabled = False
    
    DTPicker1.MaxDate = Date
    
    
        ' Product Type
    SQL = "SELECT DISTINCT PTYPE FROM CMP_MOD ORDER BY PTYPE"
    Set R = C.Execute(SQL)
    Do While Not R.EOF
        Combo25.AddItem R.Fields(0)
        R.MoveNext
    Loop

    ' Company
    SQL = "SELECT DISTINCT CMP_NM FROM PRODUCT_SPEC ORDER BY CMP_NM"
    Set R = C.Execute(SQL)
    Do While Not R.EOF
        Combo1.AddItem R.Fields(0)
        R.MoveNext
    Loop

    ' Model
    SQL = "SELECT DISTINCT MODEL_NM FROM PRODUCT_SPEC ORDER BY MODEL_NM"
    Set R = C.Execute(SQL)
    Do While Not R.EOF
        Combo2.AddItem R.Fields(0)
        R.MoveNext
    Loop

    ' Colour
    SQL = "SELECT DISTINCT P_COLOUR FROM PRODUCT_SPEC ORDER BY P_COLOUR"
    Set R = C.Execute(SQL)
    Do While Not R.EOF
        Combo3.AddItem R.Fields(0)
        R.MoveNext
    Loop

    ' Storage
    SQL = "SELECT DISTINCT ROM FROM PRODUCT_SPEC ORDER BY ROM"
    Set R = C.Execute(SQL)
    Do While Not R.EOF
        Combo4.AddItem R.Fields(0)
        R.MoveNext
    Loop

    ' DataGrid bind
   Adodc1.RecordSource = "SELECT * FROM PRODUCT_SPEC ORDER BY TO_NUMBER(REGEXP_SUBSTR(PCODE, '[0-9]+$'))"

    Adodc1.Refresh
    Set DataGrid1.DataSource = Adodc1

   ' Product Type load
    SQL = "SELECT DISTINCT PTYPE FROM CMP_MOD ORDER BY PTYPE"
    Set R = C.Execute(SQL)
    Do While Not R.EOF
       Combo25.AddItem R.Fields(0)
       R.MoveNext
    Loop
End Sub

'================ FILL FORM =================
Private Sub FillFormFromRecord(RS As Object)
    ' Product Type ke hisaab se combobox options reload karo
    If RS!pType = "BARPHONE" Then
        ' Barphone options
        Combo6.Clear
        Combo6.AddItem "Single SIM"
        Combo6.AddItem "Dual SIM"
        
        Combo7.Clear
        Combo7.AddItem "2G"
        Combo7.AddItem "3G"
        
        Combo8.Clear
        Combo8.AddItem "Basic OS"
        Combo8.AddItem "Feature OS"
        
        Combo9.Clear
        Combo9.AddItem "Yes"
        Combo9.AddItem "No"
        
        Combo10.Clear
        Combo10.AddItem "yes"
        Combo10.AddItem "No"
        
        Combo11.Clear
        Combo11.AddItem "Micro USB"
        
        Combo12.Clear
        Combo12.AddItem "1.8"""
        Combo12.AddItem "2.0"""
        Combo12.AddItem "2.4"""
        Combo12.AddItem "2.8"""
        Combo12.AddItem "3.0"""
        
        Combo15.Clear
        Combo15.AddItem "VGA Camera"
        Combo15.AddItem "2 MP"
        
        Combo20.Clear
        Combo20.AddItem "4 MB"
        Combo20.AddItem "12 MB"
        Combo20.AddItem "24 MB"
        Combo20.AddItem "32 MB"
        Combo20.AddItem "64 MB"
        
        Combo21.Clear
        Combo21.AddItem "900 mAh"
        Combo21.AddItem "1000 mAh"
        Combo21.AddItem "1100 mAh"
        Combo21.AddItem "1200 mAh"
        Combo21.AddItem "1500 mAh"
        
        Combo22.Clear
        Combo22.AddItem "100 g"
        Combo22.AddItem "120 g"
        Combo22.AddItem "140 g"
        Combo22.AddItem "150 g"
        Combo22.AddItem "160 g"

        ' Disable smartphone-specific combos
        Combo23.Enabled = False
        Combo17.Enabled = False
        Combo18.Enabled = False
        Combo19.Enabled = False
        Combo13.Enabled = False
        Combo14.Enabled = False
    Else
        ' Smartphone options
        Combo6.Clear
        Combo6.AddItem "MICRO SIM"
        Combo6.AddItem "NANO SIM"
        Combo6.AddItem "eSIM"
        Combo6.AddItem "NANO+eSIM"
        
        Combo7.Clear
        Combo7.AddItem "4G"
        Combo7.AddItem "5G"
        
        Combo8.Clear
        Combo8.AddItem "Android 12"
        Combo8.AddItem "Android 13"
        Combo8.AddItem "Android 14"
        Combo8.AddItem "Android 15"
        Combo8.AddItem "Android 16"
        Combo8.AddItem "iOS 13"
        Combo8.AddItem "iOS 14"
        Combo8.AddItem "iOS 15"
        Combo8.AddItem "iOS 16"
        Combo8.AddItem "iOS 17"
                
        Combo9.Clear
        Combo9.AddItem "Bluetooth v5.0"
        Combo9.AddItem "Bluetooth v5.2"
        Combo9.AddItem "Bluetooth v5.6"
        Combo9.AddItem "Bluetooth v6.0"
        
        Combo10.Clear
        Combo10.AddItem "Wi-Fi 5"
        Combo10.AddItem "Wi-Fi 6"
        
        Combo11.Clear
        Combo11.AddItem "USB Type-C"
        Combo11.AddItem "Lightning"
        
        Combo12.Clear
        Combo12.AddItem "6.0"""
        Combo12.AddItem "6.2"""
        Combo12.AddItem "6.5"""
        Combo12.AddItem "6.7"""
        Combo12.AddItem "6.9"""
        
        Combo13.Clear
        Combo13.AddItem "AMOLED"
        Combo13.AddItem "SUPER AMOLED"
        Combo13.AddItem "OLED"
        Combo13.AddItem "RETINA DISPLAY"
        
        Combo14.Clear
        Combo14.AddItem "24 MP"
        Combo14.AddItem "32 MP"
        Combo14.AddItem "48 MP"
        Combo14.AddItem "50 MP"
        
        Combo15.Clear
        Combo15.AddItem "48 MP"
        Combo15.AddItem "108 MP"
        Combo15.AddItem "48+8 MP"
        Combo15.AddItem "50+12+10 MP"
        
        Combo19.Clear
        Combo19.AddItem "4 GB"
        Combo19.AddItem "8 GB"
        Combo19.AddItem "12 GB"
        Combo19.AddItem "16 GB"
        
        Combo20.Clear
        Combo20.AddItem "64 GB"
        Combo20.AddItem "128 GB"
        Combo20.AddItem "256 GB"
        Combo20.AddItem "512 GB"
        Combo20.AddItem "1 TB"
        
        Combo21.Clear
        Combo21.AddItem "3500 mAh"
        Combo21.AddItem "4000 mAh"
        Combo21.AddItem "4200 mAh"
        Combo21.AddItem "4500 mAh"
        Combo21.AddItem "5000 mAh"
                
        Combo22.Clear
        Combo22.AddItem "170 g"
        Combo22.AddItem "200 g"

        ' Enable smartphone-specific combos
        Combo23.Enabled = True
        Combo17.Enabled = True
        Combo18.Enabled = True
        Combo19.Enabled = True
        Combo13.Enabled = True
        Combo14.Enabled = True
    End If

    ' Ab record ke values set karo
    Text1.Caption = RS!PCODE
    Combo16.Text = RS!pType
    Combo5.Text = RS!CMP_NM
    Combo24.Text = RS!MODEL_NM
    Text4.Text = RS!P_COLOUR
    DTPicker1.Value = RS!MFG_DATE
    Text5.Text = RS!PRO_AMT
    Combo12.Text = RS!DISP_SZ
    Combo13.Text = RS!DISP_TY
    Combo14.Text = RS!FRNT_CM
    Combo15.Text = RS!BCK_CM
    Combo6.Text = RS!SM_TY
    Combo7.Text = RS!NTW_TY
    Combo8.Text = RS!OS
    Combo9.Text = RS!BT_SPRT
    Combo10.Text = RS!WIFI
    Combo11.Text = RS!USB_CNTY
    Combo23.Text = RS!PRCSR
    Combo17.Text = RS!PRCSR_CR
    Combo18.Text = RS!GPU
    Combo19.Text = RS!RAM
    Combo20.Text = RS!ROM
    Combo21.Text = RS!BTRY
    Combo22.Text = RS!Weight
End Sub


Private Sub Combo16_Click()
    ' Clear previous items
    Combo5.Clear
    Combo24.Clear
    
    ' Company load based on Product Type
    SQL = "SELECT DISTINCT CMP_NAME FROM CMP_MOD WHERE PTYPE='" & Trim(Combo16.Text) & "'"
    Set R = C.Execute(SQL)
    Do While Not R.EOF
        Combo5.AddItem R.Fields(0)
        R.MoveNext
    Loop
    
    ' Agar BARPHONE hai
    If UCase(Trim(Combo16.Text)) = "BARPHONE" Then
        Combo23.Enabled = False
        Combo17.Enabled = False
        Combo18.Enabled = False
        Combo19.Enabled = False
        Combo13.Enabled = False
        Combo14.Enabled = False
        
        ' Barphone ke options
        Combo6.Clear: Combo6.AddItem "Single SIM": Combo6.AddItem "Dual SIM"
        Combo7.Clear: Combo7.AddItem "2G": Combo7.AddItem "3G"
        Combo8.Clear: Combo8.AddItem "Basic OS": Combo8.AddItem "Feature OS"
        Combo9.Clear: Combo9.AddItem "Yes": Combo9.AddItem "No"
        Combo10.Clear: Combo10.AddItem "Yes": Combo10.AddItem "No"
        Combo11.Clear: Combo11.AddItem "Micro USB"
        Combo12.Clear: Combo12.AddItem "1.8""": Combo12.AddItem "2.0""": Combo12.AddItem "2.4""": Combo12.AddItem "2.8""": Combo12.AddItem "3.0"""
        Combo15.Clear: Combo15.AddItem "VGA Camera": Combo15.AddItem "2 MP"
        Combo20.Clear: Combo20.AddItem "4 MB": Combo20.AddItem "12 MB": Combo20.AddItem "24 MB": Combo20.AddItem "32 MB": Combo20.AddItem "64 MB"
        Combo21.Clear: Combo21.AddItem "900 mAh": Combo21.AddItem "1000 mAh": Combo21.AddItem "1100 mAh": Combo21.AddItem "1200 mAh": Combo21.AddItem "1500 mAh"
        Combo22.Clear: Combo22.AddItem "100 g": Combo22.AddItem "120 g": Combo22.AddItem "140 g": Combo22.AddItem "150 g": Combo22.AddItem "160 g"
    
    ' Agar SMARTPHONE hai
    ElseIf UCase(Trim(Combo16.Text)) = "SMARTPHONE" Then
        Combo23.Enabled = True
        Combo17.Enabled = True
        Combo18.Enabled = True
        Combo19.Enabled = True
        Combo13.Enabled = True
        Combo14.Enabled = True
        
        ' Smartphone ke options
        Combo6.Clear
        Combo6.AddItem "MICRO SIM": Combo6.AddItem "NANO SIM": Combo6.AddItem "eSIM": Combo6.AddItem "NANO+eSIM"
        Combo7.Clear: Combo7.AddItem "4G": Combo7.AddItem "5G"
        Combo8.Clear
        Combo8.AddItem "Android 12": Combo8.AddItem "Android 13": Combo8.AddItem "Android 14": Combo8.AddItem "Android 15": Combo8.AddItem "Android 16"
        Combo8.AddItem "iOS 13": Combo8.AddItem "iOS 14": Combo8.AddItem "iOS 15": Combo8.AddItem "iOS 16": Combo8.AddItem "iOS 17"
        Combo9.Clear: Combo9.AddItem "Bluetooth v5.0": Combo9.AddItem "Bluetooth v5.2": Combo9.AddItem "Bluetooth v5.6": Combo9.AddItem "Bluetooth v6.0"
        Combo10.Clear: Combo10.AddItem "Wi-Fi 5": Combo10.AddItem "Wi-Fi 6"
        Combo11.Clear: Combo11.AddItem "USB Type-C": Combo11.AddItem "Lightning"
        Combo12.Clear: Combo12.AddItem "6.0""": Combo12.AddItem "6.2""": Combo12.AddItem "6.5""": Combo12.AddItem "6.7""": Combo12.AddItem "6.9"""
        Combo13.Clear: Combo13.AddItem "AMOLED": Combo13.AddItem "SUPER AMOLED": Combo13.AddItem "OLED": Combo13.AddItem "RETINA DISPLAY"
        Combo14.Clear: Combo14.AddItem "24 MP": Combo14.AddItem "32 MP": Combo14.AddItem "48 MP": Combo14.AddItem "50 MP"
        Combo15.Clear: Combo15.AddItem "48 MP": Combo15.AddItem "108 MP": Combo15.AddItem "48+8 MP": Combo15.AddItem "50+12+10 MP"
        Combo19.Clear: Combo19.AddItem "4 GB": Combo19.AddItem "8 GB": Combo19.AddItem "12 GB": Combo19.AddItem "16 GB"
        Combo20.Clear: Combo20.AddItem "64 GB": Combo20.AddItem "128 GB": Combo20.AddItem "256 GB": Combo20.AddItem "512 GB": Combo20.AddItem "1 TB"
        Combo21.Clear: Combo21.AddItem "3500 mAh": Combo21.AddItem "4000 mAh": Combo21.AddItem "4200 mAh": Combo21.AddItem "4500 mAh": Combo21.AddItem "5000 mAh"
        Combo22.Clear: Combo22.AddItem "170 g": Combo22.AddItem "200 g"
    End If
End Sub
Private Sub ApplyCompanySpecificOptions(comp As String, pType As String)
    comp = UCase(Trim(comp))
    pType = UCase(Trim(pType))

    ' Agar BARPHONE hai to yahin exit kar do
    If pType = "BARPHONE" Then Exit Sub

    ' SMARTPHONE ke liye refine karo
    If comp = "APPLE" Then
        Combo8.Clear
        Combo8.AddItem "iOS 13"
        Combo8.AddItem "iOS 14"
        Combo8.AddItem "iOS 15"
        Combo8.AddItem "iOS 16"
        Combo8.AddItem "iOS 17"

        Combo23.Clear
        Combo23.AddItem "Apple A15 Bionic"
        Combo23.AddItem "Apple A16 Bionic"
        Combo23.AddItem "Apple A17 Bionic"

        Combo17.Clear
        Combo17.AddItem "Dual-Core"
        Combo17.AddItem "Hexa-Core"
    Else
        Combo8.Clear
        Combo8.AddItem "Android 12"
        Combo8.AddItem "Android 13"
        Combo8.AddItem "Android 14"
        Combo8.AddItem "Android 15"
        Combo8.AddItem "Android 16"

        Combo23.Clear
        Combo23.AddItem "Snapdragon 8 Gen 1"
        Combo23.AddItem "Snapdragon 8 Gen 2"
        Combo23.AddItem "MediaTek Dimensity 9000"

        Combo17.Clear
        Combo17.AddItem "Quad-Core"
        Combo17.AddItem "Octa-Core"
        Combo17.AddItem "Hexa-Core"
    End If
End Sub


Private Sub Text2_Change()

End Sub

Private Sub Text3_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then Text4.SetFocus
End Sub
Private Sub Text4_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then DTPicker1.SetFocus
End Sub

Private Sub Text5_KeyPress(KeyAscii As Integer)

    If (KeyAscii > 47 And KeyAscii < 58) Or KeyAscii = 13 Or KeyAscii = 8 Then
        ' Allow numbers, Enter, Backspace
    Else
        KeyAscii = 0
        MsgBox "You can enter numbers only"
    End If

End Sub

Private Sub Text23_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then Image2.SetFocus
End Sub

'================ SEARCH FILTER =================
Private Sub ApplyFilter()
    Dim sWhere As String
    sWhere = ""

    If Combo25.Text <> "" Then sWhere = "PTYPE='" & Combo25.Text & "'"
    If Combo1.Text <> "" Then
        If sWhere <> "" Then sWhere = sWhere & " AND "
        sWhere = sWhere & "CMP_NM='" & Combo1.Text & "'"
    End If
    If Combo2.Text <> "" Then
        If sWhere <> "" Then sWhere = sWhere & " AND "
        sWhere = sWhere & "MODEL_NM='" & Combo2.Text & "'"
    End If
    If Combo3.Text <> "" Then
        If sWhere <> "" Then sWhere = sWhere & " AND "
        sWhere = sWhere & "P_COLOUR='" & Combo3.Text & "'"
    End If
    If Combo4.Text <> "" Then
        If sWhere <> "" Then sWhere = sWhere & " AND "
        sWhere = sWhere & "ROM='" & Combo4.Text & "'"
    End If

    If sWhere = "" Then
        Adodc1.RecordSource = "SELECT * FROM PRODUCT_SPEC"
    Else
        Adodc1.RecordSource = "SELECT * FROM PRODUCT_SPEC WHERE " & sWhere
    End If

    Adodc1.Refresh
    Set DataGrid1.DataSource = Adodc1

    ' Agar record mila to Update/Delete enable karo
    If Adodc1.Recordset.RecordCount > 0 Then
        Image3.Enabled = True
        Image4.Enabled = True
    End If
End Sub

'================ DATAGRID ROW SELECT =================
Private Sub DataGrid1_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    If Not Adodc1.Recordset.EOF Then
        FillFormFromRecord Adodc1.Recordset
    End If
End Sub

'================ UPDATE BUTTON =================
Private Sub image3_Click()
 If Trim(Text1.Caption) = "" Then
        MsgBox "No record selected for update.", vbExclamation
        Exit Sub
    End If

    Dim SQL As String
    SQL = "UPDATE PRODUCT_SPEC SET " & _
          "PTYPE='" & Combo16.Text & "', CMP_NM='" & Combo5.Text & "', MODEL_NM='" & Combo24.Text & "', " & _
          "P_COLOUR='" & Text4.Text & "', MFG_DATE=TO_DATE('" & Format(DTPicker1.Value, "dd-MMM-yyyy") & "','DD-MON-YYYY'), " & _
          "PRO_AMT=" & Val(Text5.Text) & " " & _
          "WHERE PCODE='" & text1Caption & "'"

    C.Execute SQL
    MsgBox "Record Updated Successfully", vbInformation
    Adodc1.Refresh
    Call ClearForm
    Image3.Enabled = False
    Image5.Enabled = False
End Sub


'================ ENTER KEY NAVIGATION =================
Private Sub Combo16_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Combo5.SetFocus
End Sub

Private Sub Combo5_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Combo24.SetFocus
End Sub

Private Sub Combo24_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Text4.SetFocus
End Sub

' Text4 aur Text5 ke events pehle se hain, DTPicker ke baad Text5 focus hai
' Text4_KeyPress already exists ? DTPicker1
' Text5_KeyPress already exists ? numbers only

Private Sub Combo6_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Combo7.SetFocus
End Sub

Private Sub Combo7_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Combo8.SetFocus
End Sub

Private Sub Combo8_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Combo9.SetFocus
End Sub

Private Sub Combo9_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Combo10.SetFocus
End Sub

Private Sub Combo10_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Combo11.SetFocus
End Sub

Private Sub Combo11_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Combo12.SetFocus
End Sub

Private Sub Combo12_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Combo13.SetFocus
End Sub

Private Sub Combo13_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Combo14.SetFocus
End Sub

Private Sub Combo14_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Combo15.SetFocus
End Sub

Private Sub Combo15_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Combo23.SetFocus
End Sub

Private Sub Combo23_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Combo17.SetFocus
End Sub

Private Sub Combo17_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Combo18.SetFocus
End Sub

Private Sub Combo18_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Combo19.SetFocus
End Sub

Private Sub Combo19_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Combo20.SetFocus
End Sub

Private Sub Combo20_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Combo21.SetFocus
End Sub

Private Sub Combo21_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Combo22.SetFocus
End Sub


