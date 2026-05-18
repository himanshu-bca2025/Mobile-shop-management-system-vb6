VERSION 5.00
Begin VB.Form PRO_ORDER 
   BackColor       =   &H0080FFFF&
   Caption         =   "Form2"
   ClientHeight    =   12375
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   22365
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   13.5
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form2"
   MDIChild        =   -1  'True
   ScaleHeight     =   12375
   ScaleWidth      =   22365
   Begin VB.Frame Frame5 
      BackColor       =   &H0080FFFF&
      Caption         =   "Commands"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2895
      Left            =   11160
      TabIndex        =   37
      Top             =   0
      Width           =   11175
      Begin VB.CommandButton Command7 
         BackColor       =   &H000080FF&
         Caption         =   "PRINT"
         Height          =   375
         Left            =   240
         TabIndex        =   75
         Top             =   1320
         Width           =   1215
      End
      Begin VB.CommandButton Command6 
         Appearance      =   0  'Flat
         BackColor       =   &H0080C0FF&
         Caption         =   "ADD LIST"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   1800
         Style           =   1  'Graphical
         TabIndex        =   72
         Top             =   840
         Width           =   1695
      End
      Begin VB.CommandButton Command5 
         Appearance      =   0  'Flat
         BackColor       =   &H0080C0FF&
         Caption         =   "CLOSE"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   3480
         Style           =   1  'Graphical
         TabIndex        =   43
         Top             =   840
         Width           =   1695
      End
      Begin VB.CommandButton Command4 
         Appearance      =   0  'Flat
         BackColor       =   &H0080C0FF&
         Caption         =   " CLEAR LIST"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   4080
         Style           =   1  'Graphical
         TabIndex        =   42
         Top             =   360
         Width           =   1935
      End
      Begin VB.CommandButton Command1 
         Appearance      =   0  'Flat
         BackColor       =   &H0080C0FF&
         Caption         =   "Search"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1440
         Style           =   1  'Graphical
         TabIndex        =   41
         Top             =   360
         Width           =   1335
      End
      Begin VB.CommandButton Command2 
         Appearance      =   0  'Flat
         BackColor       =   &H0080C0FF&
         Caption         =   "Delete"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   2760
         Style           =   1  'Graphical
         TabIndex        =   40
         Top             =   360
         Width           =   1335
      End
      Begin VB.CommandButton Command3 
         Appearance      =   0  'Flat
         BackColor       =   &H0080C0FF&
         Caption         =   "New"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   120
         Style           =   1  'Graphical
         TabIndex        =   39
         Top             =   360
         Width           =   1335
      End
      Begin VB.CommandButton save 
         Appearance      =   0  'Flat
         BackColor       =   &H0080C0FF&
         Caption         =   "SAVE"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   120
         Style           =   1  'Graphical
         TabIndex        =   38
         Top             =   840
         Width           =   1695
      End
   End
   Begin VB.Frame Frame7 
      BackColor       =   &H0080FFFF&
      Caption         =   "Payment details"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4935
      Left            =   120
      TabIndex        =   28
      Top             =   6360
      Width           =   22215
      Begin VB.ComboBox Combo3 
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   3480
         TabIndex        =   32
         Text            =   " "
         Top             =   840
         Width           =   2055
      End
      Begin VB.TextBox Text12 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   720
         TabIndex        =   31
         Top             =   840
         Width           =   2175
      End
      Begin VB.TextBox Text10 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   5880
         TabIndex        =   30
         Top             =   840
         Width           =   2175
      End
      Begin VB.TextBox text11 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   8640
         TabIndex        =   29
         Top             =   840
         Width           =   2055
      End
      Begin VB.Label Label20 
         Caption         =   "Label20"
         Height          =   375
         Left            =   13560
         TabIndex        =   76
         Top             =   -360
         Width           =   2655
      End
      Begin VB.Label Label30 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "MOP"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   4080
         TabIndex        =   36
         Top             =   480
         Width           =   705
      End
      Begin VB.Label Label31 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Net Amount"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   885
         TabIndex        =   35
         Top             =   480
         Width           =   1605
      End
      Begin VB.Label Label28 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Dues"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   8985
         TabIndex        =   34
         Top             =   480
         Width           =   645
      End
      Begin VB.Label Label29 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Advance"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   6135
         TabIndex        =   33
         Top             =   480
         Width           =   1425
      End
   End
   Begin VB.Frame Frame6 
      BackColor       =   &H0080FFFF&
      Caption         =   "Product Details"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3495
      Left            =   0
      TabIndex        =   11
      Top             =   2880
      Width           =   22335
      Begin VB.ListBox List11 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFC0&
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1455
         ItemData        =   "PRO_ORDER.frx":0000
         Left            =   17160
         List            =   "PRO_ORDER.frx":0002
         TabIndex        =   71
         Top             =   1800
         Width           =   1695
      End
      Begin VB.ListBox List10 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFC0&
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1455
         ItemData        =   "PRO_ORDER.frx":0004
         Left            =   15600
         List            =   "PRO_ORDER.frx":0006
         TabIndex        =   70
         Top             =   1800
         Width           =   1455
      End
      Begin VB.TextBox Text17 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   15480
         TabIndex        =   58
         Top             =   720
         Width           =   1335
      End
      Begin VB.TextBox Text16 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   14400
         TabIndex        =   57
         Top             =   720
         Width           =   855
      End
      Begin VB.ListBox List9 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFC0&
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1455
         ItemData        =   "PRO_ORDER.frx":0008
         Left            =   14160
         List            =   "PRO_ORDER.frx":000A
         TabIndex        =   52
         Top             =   1800
         Width           =   1455
      End
      Begin VB.ListBox List8 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFC0&
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1455
         ItemData        =   "PRO_ORDER.frx":000C
         Left            =   12720
         List            =   "PRO_ORDER.frx":000E
         TabIndex        =   51
         Top             =   1800
         Width           =   1335
      End
      Begin VB.ListBox List7 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFC0&
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1455
         ItemData        =   "PRO_ORDER.frx":0010
         Left            =   10920
         List            =   "PRO_ORDER.frx":0012
         TabIndex        =   50
         Top             =   1800
         Width           =   1695
      End
      Begin VB.TextBox Text15 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   13440
         TabIndex        =   46
         Top             =   720
         Width           =   855
      End
      Begin VB.TextBox Text14 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   12240
         TabIndex        =   45
         Top             =   720
         Width           =   1095
      End
      Begin VB.TextBox Text13 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   10320
         TabIndex        =   44
         Top             =   720
         Width           =   1815
      End
      Begin VB.ListBox List6 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFC0&
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1455
         ItemData        =   "PRO_ORDER.frx":0014
         Left            =   9120
         List            =   "PRO_ORDER.frx":0016
         TabIndex        =   23
         Top             =   1800
         Width           =   1815
      End
      Begin VB.TextBox text5 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   1680
         TabIndex        =   22
         Top             =   720
         Width           =   1575
      End
      Begin VB.TextBox text9 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   8520
         TabIndex        =   21
         Top             =   720
         Width           =   1695
      End
      Begin VB.ListBox List5 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFC0&
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1455
         ItemData        =   "PRO_ORDER.frx":0018
         Left            =   7200
         List            =   "PRO_ORDER.frx":001A
         TabIndex        =   20
         Top             =   1800
         Width           =   1935
      End
      Begin VB.ComboBox Combo2 
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   0
         TabIndex        =   19
         Text            =   " "
         Top             =   720
         Width           =   1575
      End
      Begin VB.ListBox List1 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFC0&
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1455
         ItemData        =   "PRO_ORDER.frx":001C
         Left            =   0
         List            =   "PRO_ORDER.frx":001E
         TabIndex        =   18
         Top             =   1800
         Width           =   1815
      End
      Begin VB.TextBox text8 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   6720
         TabIndex        =   17
         Top             =   720
         Width           =   1695
      End
      Begin VB.TextBox text7 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   4920
         TabIndex        =   16
         Top             =   720
         Width           =   1695
      End
      Begin VB.TextBox text6 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   3360
         TabIndex        =   15
         Top             =   720
         Width           =   1575
      End
      Begin VB.ListBox List2 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFC0&
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1455
         ItemData        =   "PRO_ORDER.frx":0020
         Left            =   1920
         List            =   "PRO_ORDER.frx":0022
         TabIndex        =   14
         Top             =   1800
         Width           =   1575
      End
      Begin VB.ListBox List3 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFC0&
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1455
         ItemData        =   "PRO_ORDER.frx":0024
         Left            =   3480
         List            =   "PRO_ORDER.frx":0026
         TabIndex        =   13
         Top             =   1800
         Width           =   1935
      End
      Begin VB.ListBox List4 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFC0&
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1455
         ItemData        =   "PRO_ORDER.frx":0028
         Left            =   5400
         List            =   "PRO_ORDER.frx":002A
         TabIndex        =   12
         Top             =   1800
         Width           =   1815
      End
      Begin VB.Label Label26 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "RAM"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   11175
         TabIndex        =   69
         Top             =   1320
         Width           =   615
      End
      Begin VB.Label Label24 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Pro Model"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -360
         TabIndex        =   68
         Top             =   1320
         Width           =   2295
      End
      Begin VB.Label Label23 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "AMOUNT"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   17280
         TabIndex        =   67
         Top             =   1320
         Width           =   1095
      End
      Begin VB.Label Label21 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Pro_Code"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   1950
         TabIndex        =   66
         Top             =   1320
         Width           =   1275
      End
      Begin VB.Label OS 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "OS"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   9255
         TabIndex        =   65
         Top             =   1320
         Width           =   345
      End
      Begin VB.Label Label17 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "PRO_CMP_NM"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   3600
         TabIndex        =   64
         Top             =   1320
         Width           =   1725
      End
      Begin VB.Label Label14 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "PRO_TYPE"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   5580
         TabIndex        =   63
         Top             =   1320
         Width           =   1215
      End
      Begin VB.Label Label13 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "DISP_TYPE"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   7290
         TabIndex        =   62
         Top             =   1320
         Width           =   1275
      End
      Begin VB.Label Label12 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "GST"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   15840
         TabIndex        =   61
         Top             =   1320
         Width           =   495
      End
      Begin VB.Label Label10 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Qty"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   14400
         TabIndex        =   60
         Top             =   1320
         Width           =   405
      End
      Begin VB.Label Label9 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "RATE"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   12675
         TabIndex        =   59
         Top             =   1320
         Width           =   675
      End
      Begin VB.Label Label8 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "RAM"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   11055
         TabIndex        =   56
         Top             =   360
         Width           =   615
      End
      Begin VB.Label Label7 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "RATE"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   12195
         TabIndex        =   55
         Top             =   360
         Width           =   675
      End
      Begin VB.Label Label6 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Qty"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   13680
         TabIndex        =   54
         Top             =   360
         Width           =   405
      End
      Begin VB.Label Label5 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "GST"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   14520
         TabIndex        =   53
         Top             =   360
         Width           =   495
      End
      Begin VB.Label Label4 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "DISP_TYPE"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   7080
         TabIndex        =   49
         Top             =   360
         Width           =   1275
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "PRO_TYPE"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   5580
         TabIndex        =   48
         Top             =   360
         Width           =   1215
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "PRO_CMP_NM"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   3720
         TabIndex        =   47
         Top             =   360
         Width           =   1725
      End
      Begin VB.Label Label27 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "OS"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   9375
         TabIndex        =   27
         Top             =   360
         Width           =   345
      End
      Begin VB.Label Label25 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Pro_Code"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   2070
         TabIndex        =   26
         Top             =   360
         Width           =   1275
      End
      Begin VB.Label Label22 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "AMOUNT"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   15600
         TabIndex        =   25
         Top             =   360
         Width           =   1095
      End
      Begin VB.Label Label19 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Pro Model"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -240
         TabIndex        =   24
         Top             =   360
         Width           =   2295
      End
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H0080FFFF&
      Caption         =   "PRODUCT ORDER"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2895
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11175
      Begin VB.ComboBox Combo1 
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   2640
         TabIndex        =   5
         Top             =   1320
         Width           =   2655
      End
      Begin VB.TextBox text1 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   2640
         TabIndex        =   4
         Top             =   600
         Width           =   2655
      End
      Begin VB.TextBox text2 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   2640
         TabIndex        =   3
         Top             =   2040
         Width           =   2655
      End
      Begin VB.TextBox text3 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   8040
         TabIndex        =   2
         Top             =   600
         Width           =   2655
      End
      Begin VB.TextBox text4 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   8040
         TabIndex        =   1
         Top             =   1320
         Width           =   2655
      End
      Begin VB.Label Label33 
         Caption         =   "Label32"
         Height          =   735
         Left            =   11760
         TabIndex        =   74
         Top             =   1800
         Width           =   1935
      End
      Begin VB.Label Label32 
         Caption         =   "Label32"
         Height          =   735
         Left            =   11400
         TabIndex        =   73
         Top             =   1800
         Width           =   1935
      End
      Begin VB.Label Label18 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Contact no"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   6225
         TabIndex        =   10
         Top             =   1320
         Width           =   1365
      End
      Begin VB.Label Label16 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Order Date"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   6195
         TabIndex        =   9
         Top             =   600
         Width           =   1425
      End
      Begin VB.Label Label15 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   " Supp name"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   660
         TabIndex        =   8
         Top             =   2040
         Width           =   1455
      End
      Begin VB.Label Label11 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Supp Id"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   780
         TabIndex        =   7
         Top             =   1320
         Width           =   975
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "INVOICE NO"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   375
         TabIndex        =   6
         Top             =   600
         Width           =   1785
      End
   End
End
Attribute VB_Name = "PRO_ORDER"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Private Sub Text9_KeyPress(KeyAscii As Integer)
'If (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or KeyAscii = vbKeyBack Or KeyAscii = vbKeyReturn Or KeyAscii = 46 Then
'If KeyAscii = 13 Then
'Text5.Text = Text4.Text * Text6.Text + (Text9.Text / 100 * Text4.Text)
'Text5.SetFocus
'End If
'Else
'KeyAscii = 0
'M'sgBox "enter only number"
'End If
'End Sub

Private Sub Combo1_Click()

SQL = " select supp_name,supp_phno from supplier where supP_id='" + Combo1.Text + "'"
Set R = C.Execute(SQL)
Text2.Text = R.Fields(0)
Text4.Text = R.Fields(1)
Combo2.SetFocus




End Sub

Private Sub combo2_click()
SQL = "select * from PRODUCTSPEC where MODEL_Nm='" + Combo2.Text + "'"
Set R = C.Execute(SQL)
Text5.Text = R.Fields(0)
Text6.Text = R.Fields(1)
Text7.Text = R.Fields(2)
Text8.Text = R.Fields(8)
Text9.Text = R.Fields(13)
Text13.Text = R.Fields(5)
Text14.Text = R.Fields(17)
Text15.SetFocus
End Sub
Private Sub Combo3_Click()
Text10.SetFocus
End Sub

Private Sub Command1_Click()
prosearch.Show
End Sub

Private Sub Command2_Click()
SQL = "delete from mohit where ordno='" + Text22.Text + "'"
Set R = C.Execute(SQL)
SQL = "delete from prodetails where ordno='" + Text22.Text + "'"
Set R = C.Execute(SQL)
MsgBox ("record deleted")

End Sub

Private Sub Command3_Click()
Dim INV As String
SQL = "select max(to_number(SUBSTR(INVOICE_NO,6,LENGTH(INVOICE_NO))))from ORDER_MSTR"
Set R = C.Execute(SQL)
If IsNull(R.Fields(0)) Then
Text1.Text = "INV" & "00" & 1
Else
Text1.Text = "INV" & "00" & R.Fields(0) + 1
Combo1.Text = ""
Text2.Text = ""
Text4.Text = ""
Combo2.Text = ""
Text5.Text = ""
Text6.Text = ""
Text7.Text = ""
Text8.Text = ""
Text9.Text = ""
Text13.Text = ""
Text14.Text = ""
Text15.Text = ""
Text16.Text = ""
Text17.Text = ""
List1.Clear
List2.Clear
List3.Clear
List4.Clear
List5.Clear
List6.Clear
List7.Clear
List8.Clear
List9.Clear
List10.Clear
List11.Clear
Combo1.SetFocus
End If
End Sub

Private Sub Command4_Click()
List1.Clear
List2.Clear
List3.Clear
List4.Clear
List5.Clear
List6.Clear
List7.Clear
List8.Clear
List9.Clear
List10.Clear
List11.Clear
End Sub

Private Sub Command5_Click()
RS = MsgBox("DO YOU WANT TO EXIT", vbInformation + vbYesNo, "FOR CLOSE")
If RS = vbYes Then
Unload Me
End If
End Sub

Private Sub Command6_Click()
Dim i As Integer
List1.AddItem Combo2.Text
List2.AddItem Text5.Text
List3.AddItem Text6.Text
List4.AddItem Text7.Text
List5.AddItem Text8.Text
List6.AddItem Text9.Text
List7.AddItem Text13.Text
List8.AddItem Text14.Text
List9.AddItem Text15.Text
List10.AddItem Text16.Text
List11.AddItem Text17.Text
For i = 0 To List6.ListCount Step 1
tot = tot + Val(List11.List(i))
Text12.Text = tot
Next
Label32.Caption = Text15.Text
Label33.Caption = Text5.Text
Combo2.Text = ""
Text5.Text = ""
Text6.Text = ""
Text7.Text = ""
Text8.Text = ""
Text9.Text = ""
Text13.Text = ""
Text14.Text = ""
Text15.Text = ""
Text16.Text = ""
Text17.Text = ""
Combo3.SetFocus
End Sub


Private Sub Command7_Click()
DataEnvironment1.Command8 Label20.Caption
DataReport8.Show
Set DataEnvironment1 = Nothing
End Sub

Private Sub save_Click()
Dim k As Integer
Set R = New ADODB.Recordset
SQL = "insert into ORDER_MSTR values('" & Text1.Text & "','" & Combo1.Text & "','" & Text2.Text & "','" & Text3.Text & "'," & Text4.Text & "," & Text12.Text & ",'" & Combo3.Text & "'," & Text10.Text & "," & Text11.Text & ")"
Set R = C.Execute(SQL)
For k = 0 To List1.ListCount - 1
SQL = " insert into ORDER_DETAIL VALUES('" + Text1.Text + "','" + List1.List(k) + "','" + List2.List(k) + "','" + List3.List(k) + "','" + List4.List(k) + "','" + List5.List(k) + "','" + List6.List(k) + "','" + List7.List(k) + "'," + List8.List(k) + "," + List9.List(k) + "," + List10.List(k) + "," + List11.List(k) + ")"
Set R = C.Execute(SQL)
Next
MsgBox " Order placed successfully", vbInformation, "message"
SQL = "update pro_stock set qty=QTY + " + Label32.Caption + " where pcode='" + Label33.Caption + "' "
Set R = C.Execute(SQL)
Label20.Caption = Text1.Text
End Sub
Private Sub Form_Load()
Text3.Text = Format(Date, "dd mmm yyyy")
CONN
SQL = "select supP_id from supplier"
Set R = C.Execute(SQL)
Do While Not R.EOF
Combo1.AddItem R.Fields(0)
R.MoveNext
Loop
SQL = "select MODEL_Nm from PRODUCTSPEC"
Set R = C.Execute(SQL)
Do While Not R.EOF
Combo2.AddItem R.Fields(0) & ""
R.MoveNext
Loop

Text3.Text = Format(Date, "DD MMM YYYY")
Combo3.AddItem "CASH"
End Sub



Private Sub t10_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
t11.Text = (T12.Text) - (T10.Text)
save.Enabled = True
save.SetFocus
End If
End Sub

Private Sub t7_Change()
If t8.Text = 0 Then
MsgBox ("not avalible in stock")
Combo1.SetFocus
End If
End Sub

Private Sub Text10_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
Text11.Text = Text12.Text - Text10.Text
save.SetFocus
End If
End Sub

Private Sub TEXT16_KeyPress(KeyAscii As Integer)
Dim tot1 As Single
Dim tot2 As Single
If KeyAscii = 13 Then
tot1 = (Text14.Text * Text15.Text)
tot2 = (tot1 * Text16.Text) / 100
Text17.Text = tot1 + tot2
Command6.SetFocus
End If
End Sub

Private Sub Text15_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then Text16.SetFocus
End Sub
