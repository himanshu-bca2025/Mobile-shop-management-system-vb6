VERSION 5.00
Begin VB.Form PRO_ORDER 
   BackColor       =   &H00E0E0E0&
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
   WindowState     =   2  'Maximized
   Begin VB.Frame Frame5 
      BackColor       =   &H00C0FFFF&
      Caption         =   "Commands"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2895
      Left            =   13080
      TabIndex        =   34
      Top             =   8400
      Width           =   6735
      Begin VB.CommandButton Command6 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         Caption         =   "Add List"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Left            =   4680
         Style           =   1  'Graphical
         TabIndex        =   62
         Top             =   1680
         Width           =   1575
      End
      Begin VB.CommandButton Command4 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         Caption         =   "Clear List"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Left            =   4680
         Style           =   1  'Graphical
         TabIndex        =   35
         Top             =   2280
         Width           =   1575
      End
      Begin VB.Image Image6 
         Height          =   615
         Left            =   2400
         Picture         =   "PRODUCT ORDER.frx":0000
         Stretch         =   -1  'True
         Top             =   2040
         Width           =   1695
      End
      Begin VB.Image Image5 
         Height          =   615
         Left            =   240
         Picture         =   "PRODUCT ORDER.frx":15948
         Stretch         =   -1  'True
         Top             =   2040
         Width           =   1695
      End
      Begin VB.Image Image3 
         Height          =   615
         Left            =   3960
         Picture         =   "PRODUCT ORDER.frx":26305
         Stretch         =   -1  'True
         Top             =   720
         Width           =   1695
      End
      Begin VB.Image Image2 
         Height          =   615
         Left            =   2040
         Picture         =   "PRODUCT ORDER.frx":27234
         Stretch         =   -1  'True
         Top             =   720
         Width           =   1695
      End
      Begin VB.Image Image1 
         Height          =   615
         Left            =   120
         Picture         =   "PRODUCT ORDER.frx":28667
         Stretch         =   -1  'True
         Top             =   720
         Width           =   1695
      End
   End
   Begin VB.Frame Frame7 
      BackColor       =   &H00C0FFFF&
      Caption         =   "Payment Details"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4335
      Left            =   360
      TabIndex        =   25
      Top             =   8520
      Width           =   7335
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
         Left            =   2520
         TabIndex        =   29
         Top             =   1440
         Width           =   2175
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
         Height          =   525
         Left            =   2400
         TabIndex        =   28
         Top             =   720
         Width           =   2295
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
         Height          =   525
         Left            =   4680
         TabIndex        =   27
         Top             =   2520
         Width           =   2415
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
         Height          =   525
         Left            =   4680
         TabIndex        =   26
         Top             =   3240
         Width           =   2415
      End
      Begin VB.Label Label20 
         Caption         =   "Label20"
         Height          =   375
         Left            =   13560
         TabIndex        =   65
         Top             =   -360
         Width           =   2655
      End
      Begin VB.Label Label30 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Mop"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   690
         TabIndex        =   33
         Top             =   1440
         Width           =   525
      End
      Begin VB.Label Label31 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Net Amount"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   525
         TabIndex        =   32
         Top             =   840
         Width           =   1365
      End
      Begin VB.Label Label28 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Dues"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   3240
         TabIndex        =   31
         Top             =   3360
         Width           =   615
      End
      Begin VB.Label Label29 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Advance"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2970
         TabIndex        =   30
         Top             =   2640
         Width           =   1035
      End
   End
   Begin VB.Frame Frame6 
      BackColor       =   &H00C0FFFF&
      Caption         =   "Product Details"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3855
      Left            =   360
      TabIndex        =   10
      Top             =   4200
      Width           =   22335
      Begin VB.ListBox List12 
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
         ItemData        =   "PRODUCT ORDER.frx":29EA6
         Left            =   2280
         List            =   "PRODUCT ORDER.frx":29EA8
         TabIndex        =   78
         Top             =   2040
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
         ItemData        =   "PRODUCT ORDER.frx":29EAA
         Left            =   20280
         List            =   "PRODUCT ORDER.frx":29EAC
         TabIndex        =   71
         Top             =   2040
         Width           =   1935
      End
      Begin VB.ComboBox Combo5 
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
         Left            =   4320
         TabIndex        =   68
         Top             =   1080
         Width           =   1815
      End
      Begin VB.ComboBox Combo4 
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
         Left            =   2280
         TabIndex        =   67
         Top             =   1080
         Width           =   1935
      End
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
         ItemData        =   "PRODUCT ORDER.frx":29EAE
         Left            =   18720
         List            =   "PRODUCT ORDER.frx":29EB0
         TabIndex        =   61
         Top             =   2040
         Width           =   1455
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
         ItemData        =   "PRODUCT ORDER.frx":29EB2
         Left            =   17160
         List            =   "PRODUCT ORDER.frx":29EB4
         TabIndex        =   60
         Top             =   2040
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
         Left            =   20280
         TabIndex        =   49
         Top             =   1080
         Width           =   1935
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
         Left            =   18720
         TabIndex        =   48
         Top             =   1080
         Width           =   1455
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
         ItemData        =   "PRODUCT ORDER.frx":29EB6
         Left            =   15600
         List            =   "PRODUCT ORDER.frx":29EB8
         TabIndex        =   43
         Top             =   2040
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
         ItemData        =   "PRODUCT ORDER.frx":29EBA
         Left            =   14040
         List            =   "PRODUCT ORDER.frx":29EBC
         TabIndex        =   42
         Top             =   2040
         Width           =   1455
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
         ItemData        =   "PRODUCT ORDER.frx":29EBE
         Left            =   12240
         List            =   "PRODUCT ORDER.frx":29EC0
         TabIndex        =   41
         Top             =   2040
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
         Left            =   17160
         TabIndex        =   38
         Top             =   1080
         Width           =   1455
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
         Left            =   15600
         TabIndex        =   37
         Top             =   1080
         Width           =   1455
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
         Left            =   14040
         TabIndex        =   36
         Top             =   1080
         Width           =   1455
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
         ItemData        =   "PRODUCT ORDER.frx":29EC2
         Left            =   10320
         List            =   "PRODUCT ORDER.frx":29EC4
         TabIndex        =   20
         Top             =   2040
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
         Left            =   6240
         TabIndex        =   19
         Top             =   1080
         Width           =   1935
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
         Left            =   12240
         TabIndex        =   18
         Top             =   1080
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
         ItemData        =   "PRODUCT ORDER.frx":29EC6
         Left            =   8280
         List            =   "PRODUCT ORDER.frx":29EC8
         TabIndex        =   17
         Top             =   2040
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
         Left            =   240
         TabIndex        =   16
         Top             =   1080
         Width           =   1935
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
         ItemData        =   "PRODUCT ORDER.frx":29ECA
         Left            =   240
         List            =   "PRODUCT ORDER.frx":29ECC
         TabIndex        =   15
         Top             =   2040
         Width           =   1935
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
         Left            =   10320
         TabIndex        =   14
         Top             =   1080
         Width           =   1815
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
         Left            =   8280
         TabIndex        =   13
         Top             =   1080
         Width           =   1935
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
         ItemData        =   "PRODUCT ORDER.frx":29ECE
         Left            =   4320
         List            =   "PRODUCT ORDER.frx":29ED0
         TabIndex        =   12
         Top             =   2040
         Width           =   1815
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
         ItemData        =   "PRODUCT ORDER.frx":29ED2
         Left            =   6240
         List            =   "PRODUCT ORDER.frx":29ED4
         TabIndex        =   11
         Top             =   2040
         Width           =   1935
      End
      Begin VB.Label Label37 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Company"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2640
         TabIndex        =   79
         Top             =   1680
         Width           =   1125
      End
      Begin VB.Label Label36 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Ram"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   12720
         TabIndex        =   77
         Top             =   1680
         Width           =   555
      End
      Begin VB.Label Label14 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rom"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   14400
         TabIndex        =   70
         Top             =   720
         Width           =   555
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Colour"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   6765
         TabIndex        =   69
         Top             =   720
         Width           =   795
      End
      Begin VB.Label Label26 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rom"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   14445
         TabIndex        =   59
         Top             =   1680
         Width           =   555
      End
      Begin VB.Label Label24 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Product Type"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   360
         TabIndex        =   58
         Top             =   1680
         Width           =   1575
      End
      Begin VB.Label Label23 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Amount"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   20730
         TabIndex        =   57
         Top             =   1680
         Width           =   915
      End
      Begin VB.Label Label21 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Product Model"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   4380
         TabIndex        =   56
         Top             =   1680
         Width           =   1695
      End
      Begin VB.Label OS 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "OS"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   11040
         TabIndex        =   55
         Top             =   1680
         Width           =   375
      End
      Begin VB.Label Label17 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Colour"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   6705
         TabIndex        =   54
         Top             =   1680
         Width           =   795
      End
      Begin VB.Label Label13 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Display"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   8805
         TabIndex        =   53
         Top             =   1680
         Width           =   885
      End
      Begin VB.Label Label12 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "GST"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   19065
         TabIndex        =   52
         Top             =   1680
         Width           =   525
      End
      Begin VB.Label Label10 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Qty"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   17640
         TabIndex        =   51
         Top             =   1680
         Width           =   405
      End
      Begin VB.Label Label9 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rate"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   15975
         TabIndex        =   50
         Top             =   1680
         Width           =   555
      End
      Begin VB.Label Label8 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Ram"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   12765
         TabIndex        =   47
         Top             =   720
         Width           =   555
      End
      Begin VB.Label Label7 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rate"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   15975
         TabIndex        =   46
         Top             =   720
         Width           =   555
      End
      Begin VB.Label Label6 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Qty"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   17760
         TabIndex        =   45
         Top             =   720
         Width           =   405
      End
      Begin VB.Label Label5 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "GST"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   19185
         TabIndex        =   44
         Top             =   720
         Width           =   525
      End
      Begin VB.Label Label4 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Display"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   8835
         TabIndex        =   40
         Top             =   720
         Width           =   885
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Company"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2640
         TabIndex        =   39
         Top             =   720
         Width           =   1125
      End
      Begin VB.Label Label27 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "OS"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   11040
         TabIndex        =   24
         Top             =   720
         Width           =   375
      End
      Begin VB.Label Label25 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Product Model"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   4320
         TabIndex        =   23
         Top             =   720
         Width           =   1695
      End
      Begin VB.Label Label22 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Amount"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   20730
         TabIndex        =   22
         Top             =   720
         Width           =   915
      End
      Begin VB.Label Label19 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Product Type"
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
         Left            =   360
         TabIndex        =   21
         Top             =   720
         Width           =   1695
      End
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00C0FFFF&
      Caption         =   "Order Details"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   2895
      Left            =   360
      TabIndex        =   0
      Top             =   1200
      Width           =   10575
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
         Left            =   2280
         TabIndex        =   4
         Top             =   1320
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
         Height          =   525
         Left            =   2280
         Locked          =   -1  'True
         TabIndex        =   3
         Top             =   2160
         Width           =   8175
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
         Height          =   525
         Left            =   7800
         TabIndex        =   2
         Top             =   360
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
         Height          =   525
         Left            =   7800
         Locked          =   -1  'True
         TabIndex        =   1
         Top             =   1320
         Width           =   2655
      End
      Begin VB.Label text1 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   495
         Left            =   2280
         TabIndex        =   80
         Top             =   480
         Width           =   2655
      End
      Begin VB.Label Label33 
         Caption         =   "Label32"
         Height          =   735
         Left            =   11760
         TabIndex        =   64
         Top             =   1800
         Width           =   1935
      End
      Begin VB.Label Label32 
         Caption         =   "Label32"
         Height          =   735
         Left            =   11400
         TabIndex        =   63
         Top             =   1800
         Width           =   1935
      End
      Begin VB.Label Label18 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Contact No"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   6135
         TabIndex        =   9
         Top             =   1440
         Width           =   1305
      End
      Begin VB.Label Label16 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Order Date"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   6165
         TabIndex        =   8
         Top             =   480
         Width           =   1245
      End
      Begin VB.Label Label15 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   " Company Name"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   195
         TabIndex        =   7
         Top             =   2280
         Width           =   1905
      End
      Begin VB.Label Label11 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Supplier ID"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   390
         TabIndex        =   6
         Top             =   1320
         Width           =   1275
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Order No"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   375
         TabIndex        =   5
         Top             =   600
         Width           =   1065
      End
   End
   Begin VB.PictureBox Picture1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   14055
      Left            =   0
      ScaleHeight     =   14055
      ScaleWidth      =   22935
      TabIndex        =   66
      Top             =   0
      Width           =   22935
      Begin VB.Frame Frame1 
         BackColor       =   &H00C0FFFF&
         Caption         =   "Search And Print"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2775
         Left            =   13080
         TabIndex        =   72
         Top             =   1200
         Width           =   5895
         Begin VB.ComboBox Combo6 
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
            Left            =   1980
            TabIndex        =   76
            Top             =   840
            Width           =   3375
         End
         Begin VB.CommandButton Command1 
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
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
            Height          =   495
            Left            =   3720
            Style           =   1  'Graphical
            TabIndex        =   74
            Top             =   1800
            Width           =   1695
         End
         Begin VB.CommandButton Command7 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Print"
            Height          =   495
            Left            =   300
            TabIndex        =   73
            Top             =   1800
            Width           =   1695
         End
         Begin VB.Label Label35 
            Alignment       =   2  'Center
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Search ID"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   120
            TabIndex        =   75
            Top             =   840
            Width           =   1485
         End
      End
      Begin VB.Label Label34 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "PRODUCT ORDER MANAGMENT SYSTEM"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400000&
         Height          =   555
         Left            =   5040
         TabIndex        =   81
         Top             =   360
         Width           =   8490
      End
   End
End
Attribute VB_Name = "PRO_ORDER"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' ============================================================
' PRODUCT ORDER MANAGEMENT SYSTEM - VB6
' BUGS FIXED + EXCEPTION HANDLING ADDED
' ============================================================

Option Explicit

Dim SQL            As String
Dim R              As Object
Dim tot            As Double
Dim currentPCODE   As String
Dim itemCount      As Integer
Dim arrPCODE()     As String
Dim specRate       As Double
Dim selectedRow    As Integer
Dim isEditingRow   As Boolean
Dim isValidatingRate As Boolean
Dim isLoadingRow   As Boolean   ' ? FIX BUG 1: Guard against infinite recursion


' ============================================================
' FORM LOAD
' ============================================================
Private Sub Form_Load()
    On Error GoTo FormLoadError        ' ? Exception handling added

    CONN
    tot = 0
    itemCount = 0
    ReDim arrPCODE(0)
    currentPCODE = ""
    specRate = 0
    selectedRow = -1
    isEditingRow = False
    isValidatingRate = False
    isLoadingRow = False               ' ? Initialize guard flag

    Text3.Text = Format(Date, "DD MMM YYYY")

    Combo1.Clear
    SQL = "SELECT SUPP_ID FROM SUPPLIER ORDER BY SUPP_ID"
    Set R = C.Execute(SQL)
    Do While Not R.EOF
        Combo1.AddItem R.Fields(0) & ""
        R.MoveNext
    Loop

    Combo2.Clear
    SQL = "SELECT DISTINCT PTYPE FROM PRODUCT_SPEC ORDER BY PTYPE"
    Set R = C.Execute(SQL)
    Do While Not R.EOF
        Combo2.AddItem R.Fields(0) & ""
        R.MoveNext
    Loop

    Combo3.Clear
    Combo3.AddItem "CASH"
    Combo3.AddItem "ONLINE"

    Call RefreshCombo6
    Exit Sub

FormLoadError:
    MsgBox "ERROR loading form!" & vbCrLf & _
           "Error No : " & Err.Number & vbCrLf & _
           "Details  : " & Err.Description, _
           vbCritical, "Form Load Error"
End Sub


' ============================================================
' REFRESH COMBO6
' ============================================================
Private Sub RefreshCombo6()
    On Error GoTo RefreshError         ' ? Exception handling

    Dim savedText As String
    savedText = Combo6.Text

    Combo6.Clear
    SQL = "SELECT ORDER_NO FROM ORDER_MSTR ORDER BY ORDER_NO"
    Set R = C.Execute(SQL)
    Do While Not R.EOF
        Combo6.AddItem R.Fields(0) & ""
        R.MoveNext
    Loop

    Dim i As Integer
    For i = 0 To Combo6.ListCount - 1
        If Combo6.List(i) = savedText Then
            Combo6.ListIndex = i
            Exit For
        End If
    Next i
    Exit Sub

RefreshError:
    MsgBox "ERROR refreshing Order list!" & vbCrLf & _
           "Error: " & Err.Description, vbCritical, "Refresh Error"
End Sub


' ============================================================
' CLEAR_ALL
' ============================================================
Private Sub CLEAR_ALL()
    Text1.Caption = ""

    Text2.Locked = False
    Text4.Locked = False
    Text2.Text = ""
    Text4.Text = ""

    Text3.Text = Format(Date, "DD MMM YYYY")
    Combo1.Text = ""
    Combo3.Text = ""
    Text10.Text = ""
    text11.Text = ""
    Text12.Text = ""

    tot = 0
    itemCount = 0
    ReDim arrPCODE(0)
    currentPCODE = ""
    specRate = 0
    selectedRow = -1
    isEditingRow = False
    isLoadingRow = False               ' ? Reset guard on full clear

    Call CLEAR_PRODUCT_FIELDS
    Call CLEAR_LISTS
End Sub


' ============================================================
' CLEAR_PRODUCT_FIELDS
' ============================================================
Private Sub CLEAR_PRODUCT_FIELDS()
    Text5.Text = ""
    Text6.Text = ""
    Text7.Text = ""
    text9.Text = ""
    Text13.Text = ""
    Text14.Text = ""
    Text15.Text = ""
    Text16.Text = ""
    Text17.Text = ""
    Combo2.Text = ""
    Combo4.Clear
    Combo5.Clear
    currentPCODE = ""
    specRate = 0
    selectedRow = -1
    isEditingRow = False
End Sub


' ============================================================
' CLEAR_LISTS
' ============================================================
Private Sub CLEAR_LISTS()
    List1.Clear
    List12.Clear
    List2.Clear
    List3.Clear
    List5.Clear
    List6.Clear
    List7.Clear
    List8.Clear
    List9.Clear
    List10.Clear
    List11.Clear
    List4.Clear
End Sub


' ============================================================
' IMAGE1 - ADD NEW
' ============================================================
Private Sub Image1_Click()
    On Error GoTo AddNewError          ' ? Exception handling

    CONN
    Call CLEAR_ALL

    SQL = "SELECT MAX(TO_NUMBER(SUBSTR(ORDER_NO, 4))) FROM ORDER_MSTR"
    Set R = C.Execute(SQL)

    Dim nextNum As Long
    If IsNull(R.Fields(0)) Or R.EOF Then
        nextNum = 1
    Else
        nextNum = CLng(R.Fields(0)) + 1
    End If

    Text1.Caption = "ORD" & Format(nextNum, "000")
    Text3.Text = Format(Date, "DD MMM YYYY")
    Combo1.SetFocus
    Exit Sub

AddNewError:
    MsgBox "ERROR generating Order Number!" & vbCrLf & _
           "Error: " & Err.Description, vbCritical, "Add New Error"
End Sub


' ============================================================
' COMBO1 - Supplier selected
' ============================================================
Private Sub Combo1_Click()
    On Error GoTo Combo1Error          ' ? Exception handling

    If Combo1.Text = "" Then Exit Sub

    SQL = "SELECT CMP_NM, CMP_PHNO FROM SUPPLIER WHERE SUPP_ID='" & Combo1.Text & "'"
    Set R = C.Execute(SQL)

    If Not R.EOF Then
        Text2.Locked = False
        Text4.Locked = False
        Text2.Text = IIf(IsNull(R.Fields("CMP_NM")), "", R.Fields("CMP_NM"))
        Text4.Text = IIf(IsNull(R.Fields("CMP_PHNO")), "", R.Fields("CMP_PHNO"))
        Text2.Locked = True
        Text4.Locked = True
    Else
        MsgBox "Supplier details not found for ID: " & Combo1.Text, _
               vbExclamation, "Supplier Not Found"
    End If

    Combo2.SetFocus
    Exit Sub

Combo1Error:
    MsgBox "ERROR loading supplier details!" & vbCrLf & _
           "Error: " & Err.Description, vbCritical, "Supplier Load Error"
End Sub


' ============================================================
' COMBO2 - Product Type selected
' ============================================================
Private Sub Combo2_Click()
    On Error GoTo Combo2Error          ' ? Exception handling

    If Combo2.Text = "" Then Exit Sub

    Combo4.Clear
    Combo5.Clear

    SQL = "SELECT DISTINCT CMP_NM FROM PRODUCT_SPEC " & _
          "WHERE PTYPE='" & Combo2.Text & "' ORDER BY CMP_NM"
    Set R = C.Execute(SQL)
    Do While Not R.EOF
        Combo4.AddItem R.Fields(0) & ""
        R.MoveNext
    Loop

    Combo4.SetFocus
    Exit Sub

Combo2Error:
    MsgBox "ERROR loading companies!" & vbCrLf & _
           "Error: " & Err.Description, vbCritical, "Load Error"
End Sub


' ============================================================
' COMBO4 - Company selected
' ============================================================
Private Sub Combo4_Click()
    On Error GoTo Combo4Error          ' ? Exception handling

    If Combo4.Text = "" Or Combo2.Text = "" Then Exit Sub

    Combo5.Clear

    SQL = "SELECT DISTINCT MODEL_NM FROM PRODUCT_SPEC " & _
          "WHERE PTYPE='" & Combo2.Text & "' " & _
          "AND CMP_NM='" & Combo4.Text & "' ORDER BY MODEL_NM"
    Set R = C.Execute(SQL)
    Do While Not R.EOF
        Combo5.AddItem R.Fields(0) & ""
        R.MoveNext
    Loop

    Combo5.SetFocus
    Exit Sub

Combo4Error:
    MsgBox "ERROR loading models!" & vbCrLf & _
           "Error: " & Err.Description, vbCritical, "Load Error"
End Sub


' ============================================================
' COMBO5 - Model selected ? Auto-fill specs
' ============================================================
Private Sub Combo5_Click()
    On Error GoTo Combo5Error          ' ? Exception handling

    If Combo5.Text = "" Or Combo4.Text = "" Or Combo2.Text = "" Then Exit Sub

    SQL = "SELECT PCODE, P_COLOUR, DISP_SZ, OS, RAM, ROM, PRO_AMT " & _
          "FROM PRODUCT_SPEC " & _
          "WHERE PTYPE='" & Combo2.Text & "' " & _
          "AND CMP_NM='" & Combo4.Text & "' " & _
          "AND MODEL_NM='" & Combo5.Text & "'"
    Set R = C.Execute(SQL)

    If R.EOF Then
        MsgBox "Product specification not found!" & vbCrLf & _
               "Type: " & Combo2.Text & " | Company: " & Combo4.Text & _
               " | Model: " & Combo5.Text, vbExclamation, "Spec Not Found"
        Exit Sub
    End If

    currentPCODE = IIf(IsNull(R.Fields("PCODE")), "", R.Fields("PCODE"))
    specRate = IIf(IsNull(R.Fields("PRO_AMT")), 0, CDbl(R.Fields("PRO_AMT")))

    Text5.Text = IIf(IsNull(R.Fields("P_COLOUR")), "", R.Fields("P_COLOUR"))
    Text6.Text = IIf(IsNull(R.Fields("DISP_SZ")), "", R.Fields("DISP_SZ"))
    Text7.Text = IIf(IsNull(R.Fields("OS")), "", R.Fields("OS"))
    text9.Text = IIf(IsNull(R.Fields("RAM")), "", R.Fields("RAM"))
    Text13.Text = IIf(IsNull(R.Fields("ROM")), "", R.Fields("ROM"))
    Text14.Text = ""
    Text14.SetFocus
    Exit Sub

Combo5Error:
    MsgBox "ERROR loading product specs!" & vbCrLf & _
           "Error: " & Err.Description, vbCritical, "Spec Load Error"
End Sub






' ============================================================
' TEXT14 LOSTFOCUS - Rate validation
' ============================================================
Private Sub Text14_LostFocus()
    If isValidatingRate Then Exit Sub
    If Trim(Text14.Text) = "" Then Exit Sub

    If Not IsNumeric(Text14.Text) Then
        isValidatingRate = True
        MsgBox "Please enter a valid numeric Rate!", vbExclamation, "Rate Error"
        Text14.Text = ""
        Text14.SetFocus
        isValidatingRate = False
        Exit Sub
    End If

    If CDbl(Text14.Text) <= 0 Then
        isValidatingRate = True
        MsgBox "Rate must be greater than zero!", vbExclamation, "Rate Error"
        Text14.Text = ""
        Text14.SetFocus
        isValidatingRate = False
        Exit Sub
    End If

    If specRate > 0 Then
        If CDbl(Text14.Text) > specRate Then
            isValidatingRate = True
            MsgBox "RATE TOO HIGH!" & vbCrLf & vbCrLf & _
                   "Entered Rate  : " & Format(CDbl(Text14.Text), "0.00") & vbCrLf & _
                   "Max Spec Rate : " & Format(specRate, "0.00") & vbCrLf & vbCrLf & _
                   "Please enter Rate <= " & Format(specRate, "0.00"), _
                   vbExclamation, "Rate Too High"
            Text14.Text = ""
            Text14.SetFocus
            isValidatingRate = False
        End If
    End If
End Sub


' ============================================================
' TEXT14 KEYPRESS - Rate: Enter ? Qty
' ============================================================
Private Sub Text14_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Not IsNumeric(Text14.Text) Or Trim(Text14.Text) = "" Then
            MsgBox "Please enter valid Rate!", vbExclamation, "Validation Error"
            Text14.Text = "": Text14.SetFocus: Exit Sub
        End If
        If CDbl(Text14.Text) <= 0 Then
            MsgBox "Rate must be greater than zero!", vbExclamation, "Validation Error"
            Text14.Text = "": Text14.SetFocus: Exit Sub
        End If
        If specRate > 0 And CDbl(Text14.Text) > specRate Then
            MsgBox "Rate exceeds max (" & Format(specRate, "0.00") & ")!", _
                   vbExclamation, "Rate Too High"
            Text14.Text = "": Text14.SetFocus: Exit Sub
        End If
        Text15.SetFocus
    End If
End Sub


' ============================================================
' TEXT15 KEYPRESS - Qty: Enter ? GST%
' ============================================================
Private Sub Text15_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Not IsNumeric(Text15.Text) Or Trim(Text15.Text) = "" Then
            MsgBox "Please enter valid Quantity!", vbExclamation, "Validation Error"
            Text15.Text = "": Text15.SetFocus: Exit Sub
        End If
        If CDbl(Text15.Text) <= 0 Then
            MsgBox "Quantity must be greater than zero!", vbExclamation, "Validation Error"
            Text15.Text = "": Text15.SetFocus: Exit Sub
        End If
        Text16.SetFocus
    End If
End Sub


' ============================================================
' TEXT16 KEYPRESS - GST%: Enter ? calculates Amount
' ============================================================
Private Sub Text16_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0

        If Not IsNumeric(Text14.Text) Or CDbl(Text14.Text) <= 0 Then
            MsgBox "Rate is missing or invalid!", vbExclamation, "Validation Error"
            Text14.SetFocus: Exit Sub
        End If
        If Not IsNumeric(Text15.Text) Or CDbl(Text15.Text) <= 0 Then
            MsgBox "Quantity is missing or invalid!", vbExclamation, "Validation Error"
            Text15.SetFocus: Exit Sub
        End If
        If Not IsNumeric(Text16.Text) Or Trim(Text16.Text) = "" Then
            MsgBox "Please enter valid GST% (0 if no GST)!", vbExclamation, "Validation Error"
            Text16.Text = "": Text16.SetFocus: Exit Sub
        End If
        If CDbl(Text16.Text) < 0 Or CDbl(Text16.Text) > 100 Then
            MsgBox "GST% must be between 0 and 100!", vbExclamation, "Validation Error"
            Text16.Text = "": Text16.SetFocus: Exit Sub
        End If

        Dim baseAmt As Double, gstAmt As Double
        baseAmt = CDbl(Text14.Text) * CDbl(Text15.Text)
        gstAmt = (baseAmt * CDbl(Text16.Text)) / 100
        Text17.Text = Format(baseAmt + gstAmt, "0.00")

        If isEditingRow And selectedRow >= 0 Then
            Call UpdateListRow
        Else
            Command6.SetFocus
        End If
    End If
End Sub


' ============================================================
' COMMAND6 - ADD LIST
' ============================================================
Private Sub Command6_Click()
    If isEditingRow And selectedRow >= 0 Then
        Call UpdateListRow
        Exit Sub
    End If

    If Combo2.Text = "" Then
        MsgBox "Please select Product Type!", vbExclamation, "Validation Error": Exit Sub
    End If
    If Combo4.Text = "" Then
        MsgBox "Please select Company!", vbExclamation, "Validation Error": Exit Sub
    End If
    If Combo5.Text = "" Then
        MsgBox "Please select Model!", vbExclamation, "Validation Error": Exit Sub
    End If
    If currentPCODE = "" Then
        MsgBox "Product Code not found! Please reselect the model.", _
               vbExclamation, "Error": Exit Sub
    End If
    If Not IsNumeric(Text14.Text) Or CDbl(Text14.Text) <= 0 Then
        MsgBox "Please enter valid Rate!", vbExclamation, "Validation Error"
        Text14.SetFocus: Exit Sub
    End If
    If specRate > 0 And CDbl(Text14.Text) > specRate Then
        MsgBox "Rate exceeds Spec Rate (" & Format(specRate, "0.00") & ")!" & vbCrLf & _
               "Please correct the Rate.", vbExclamation, "Rate Validation Error"
        Text14.SetFocus: Exit Sub
    End If
    If Not IsNumeric(Text15.Text) Or CDbl(Text15.Text) <= 0 Then
        MsgBox "Please enter valid Quantity!", vbExclamation, "Validation Error"
        Text15.SetFocus: Exit Sub
    End If
    If Not IsNumeric(Text16.Text) Or CDbl(Text16.Text) < 0 Then
        MsgBox "Please enter valid GST%!", vbExclamation, "Validation Error"
        Text16.SetFocus: Exit Sub
    End If
    If Not IsNumeric(Text17.Text) Or CDbl(Text17.Text) <= 0 Then
        MsgBox "Amount not calculated! Press Enter on GST% field first.", _
               vbExclamation, "Validation Error"
        Text16.SetFocus: Exit Sub
    End If

    List1.AddItem Combo2.Text
    List12.AddItem Combo4.Text
    List2.AddItem Combo5.Text
    List3.AddItem Text5.Text
    List5.AddItem Text6.Text
    List6.AddItem Text7.Text
    List7.AddItem text9.Text
    List8.AddItem Text13.Text
    List9.AddItem Text14.Text
    List10.AddItem Text15.Text
    List11.AddItem Text16.Text
    List4.AddItem Text17.Text

    ReDim Preserve arrPCODE(itemCount)
    arrPCODE(itemCount) = currentPCODE
    itemCount = itemCount + 1

    tot = tot + CDbl(Text17.Text)
    Text12.Text = Format(tot, "0.00")

    Call CLEAR_PRODUCT_FIELDS
    Combo2.SetFocus
End Sub


' ============================================================
' COMMAND4 - CLEAR LIST
' ============================================================
Private Sub Command4_Click()
    Dim confirmClear As Integer
    confirmClear = MsgBox("Clear all items from the list?", _
                          vbYesNo + vbQuestion, "Confirm Clear")
    If confirmClear = vbNo Then Exit Sub

    Call CLEAR_LISTS
    tot = 0
    itemCount = 0
    ReDim arrPCODE(0)
    Text12.Text = ""
    selectedRow = -1
    isEditingRow = False
    isLoadingRow = False               ' ? Reset guard
End Sub


' ============================================================
' COMBO3 - MOP selected
' ============================================================
Private Sub Combo3_Click()
    If Combo3.ListIndex <> -1 Then
        Combo3.Text = Combo3.List(Combo3.ListIndex)
    End If
    Text10.SetFocus
End Sub


' ============================================================
' TEXT10 KEYPRESS - Advance: Enter ? calculates Dues
' ============================================================
Private Sub Text10_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0

        If Not IsNumeric(Text12.Text) Or CDbl(Text12.Text) <= 0 Then
            MsgBox "Net Amount is 0! Please add products first.", vbExclamation, "Error"
            Exit Sub
        End If
        If Not IsNumeric(Text10.Text) Or Trim(Text10.Text) = "" Then
            MsgBox "Please enter a valid Advance amount (0 if no advance)!", _
                   vbExclamation, "Validation Error"
            Text10.Text = "": Text10.SetFocus: Exit Sub
        End If
        If CDbl(Text10.Text) < 0 Then
            MsgBox "Advance cannot be negative!", vbExclamation, "Validation Error"
            Text10.Text = "": Text10.SetFocus: Exit Sub
        End If
        If CDbl(Text10.Text) > CDbl(Text12.Text) Then
            MsgBox "Advance (" & Text10.Text & ") cannot exceed Net Amount (" & _
                   Text12.Text & ")!", vbExclamation, "Validation Error"
            Text10.Text = "": Text10.SetFocus: Exit Sub
        End If

        text11.Text = Format(CDbl(Text12.Text) - CDbl(Text10.Text), "0.00")
    End If
End Sub


' ============================================================
' IMAGE2 - SAVE
' ? FIX BUG 4: Transaction added to prevent partial saves
' ============================================================
Private Sub image2_Click()
    If Trim(Text1.Caption) = "" Then
        MsgBox "Please click Add New to generate Order Number first!", _
               vbExclamation, "Order No Missing": Exit Sub
    End If
    If Combo1.Text = "" Then
        MsgBox "Please select Supplier ID!", vbExclamation, "Validation Error"
        Combo1.SetFocus: Exit Sub
    End If
    If List1.ListCount = 0 Then
        MsgBox "No products added! Please add at least one product.", _
               vbExclamation, "No Products": Exit Sub
    End If
    If Combo3.Text = "" Then
        MsgBox "Please select Mode of Payment!", vbExclamation, "Validation Error"
        Combo3.SetFocus: Exit Sub
    End If
    If Not IsNumeric(Text10.Text) Then
        MsgBox "Please enter Advance amount (0 if no advance)!", _
               vbExclamation, "Validation Error"
        Text10.SetFocus: Exit Sub
    End If
    If Not IsNumeric(text11.Text) Then
        MsgBox "Dues not calculated! Press Enter on Advance field.", _
               vbExclamation, "Validation Error"
        Text10.SetFocus: Exit Sub
    End If

    SQL = "SELECT COUNT(*) FROM ORDER_MSTR WHERE ORDER_NO='" & Text1.Caption & "'"
    Set R = C.Execute(SQL)
    If CDbl(R.Fields(0)) > 0 Then
        MsgBox "Order Number '" & Text1.Caption & "' already exists! Click Add New.", _
               vbExclamation, "Duplicate Error": Exit Sub
    End If

    On Error GoTo SaveError

    ' ? FIX BUG 4: Begin Transaction
    C.BeginTrans

    Dim oracleDate As String
    oracleDate = "TO_DATE('" & Format(Date, "YYYY-MM-DD") & "','YYYY-MM-DD')"

    SQL = "INSERT INTO ORDER_MSTR " & _
          "(ORDER_NO, SUPPID, ORDER_DATE, PHNO, NET_AMT, ADVANCE, DUES, MOP, CMP_NM) " & _
          "VALUES(" & _
          "'" & Text1.Caption & "', " & _
          "'" & Combo1.Text & "', " & _
          oracleDate & ", " & _
          "'" & Text4.Text & "', " & _
          CDbl(Text12.Text) & ", " & _
          CDbl(Text10.Text) & ", " & _
          CDbl(text11.Text) & ", " & _
          "'" & Combo3.Text & "', " & _
          "'" & Text2.Text & "')"
    C.Execute SQL

    Dim k As Integer
    For k = 0 To List1.ListCount - 1
        SQL = "INSERT INTO ORDER_DETAIL " & _
              "(ORDER_NO, PCODE, MODEL_NAME, PRO_COMP_NAME, P_COLOUR, " & _
              "DISP_TYPE, OS_SMART_PHNO, PRO_AMT, RATE, QTY, GST, AMOUNT, " & _
              "PTYPE, RAM, ROM, CMP_NM) " & _
              "VALUES(" & _
              "'" & Text1.Caption & "', " & _
              "'" & arrPCODE(k) & "', " & _
              "'" & List2.List(k) & "', " & _
              "'" & List12.List(k) & "', " & _
              "'" & List3.List(k) & "', " & _
              "'" & List5.List(k) & "', " & _
              "'" & List6.List(k) & "', " & _
              CDbl(List9.List(k)) & ", " & _
              CDbl(List9.List(k)) & ", " & _
              CDbl(List10.List(k)) & ", " & _
              CDbl(List11.List(k)) & ", " & _
              CDbl(List4.List(k)) & ", " & _
              "'" & List1.List(k) & "', " & _
              "'" & List7.List(k) & "', " & _
              "'" & List8.List(k) & "', " & _
              "'" & List12.List(k) & "')"
        C.Execute SQL
        
    ' =========================================================
        ' STOCK MANAGEMENT CODE START (SAVE KELIYE)
        ' =========================================================
        Dim chkRS As Object
        ' Check karo ki kya ye PCODE pehle se stock mein hai?
        SQL = "SELECT QTY FROM PRO_STOCK WHERE PCODE='" & arrPCODE(k) & "'"
        Set chkRS = C.Execute(SQL)

        If chkRS.EOF Then
            ' Agar stock mein nahi hai, toh NAYA Record Insert karo
            SQL = "INSERT INTO PRO_STOCK (PCODE, COMP_NAME, PRO_TYPE, MODEL_NAME, QTY, STOCK_DATE) " & _
                  "VALUES('" & arrPCODE(k) & "', '" & List12.List(k) & "', '" & List1.List(k) & "', " & _
                  "'" & List2.List(k) & "', " & CDbl(List10.List(k)) & ", " & oracleDate & ")"
            C.Execute SQL
        Else
            ' Agar pehle se hai, toh sirf QTY PLUS (+) kardo aur Date update kardo
            SQL = "UPDATE PRO_STOCK SET QTY = QTY + " & CDbl(List10.List(k)) & ", " & _
                  "STOCK_DATE = " & oracleDate & " WHERE PCODE='" & arrPCODE(k) & "'"
            C.Execute SQL
        End If
        ' =========================================================
        ' STOCK MANAGEMENT CODE END
        ' =========================================================
        
    Next k

    ' ? FIX BUG 4: Commit only when everything succeeds
    C.CommitTrans

    MsgBox "Order Saved Successfully!" & vbCrLf & _
           "Order No: " & Text1.Caption, vbInformation, "Save Successful"

    Call RefreshCombo6
    Call CLEAR_ALL
    Combo6.SetFocus
    Exit Sub

SaveError:
    ' ? FIX BUG 4: Rollback on any failure
    On Error Resume Next
    C.RollbackTrans
    On Error GoTo 0
    MsgBox "ERROR while saving order!" & vbCrLf & vbCrLf & _
           "Error No : " & Err.Number & vbCrLf & _
           "Details  : " & Err.Description & vbCrLf & vbCrLf & _
           "All changes have been rolled back.", vbCritical, "Save Error"
End Sub


' ============================================================
' COMMAND1 - SEARCH
' ============================================================
Private Sub Command1_Click()
    If Combo6.Text = "" Then
        MsgBox "Please select an Order Number from Search dropdown!", _
               vbExclamation, "Search Error"
        Combo6.SetFocus: Exit Sub
    End If

    On Error GoTo SearchError

    SQL = "SELECT * FROM ORDER_MSTR WHERE ORDER_NO='" & Combo6.Text & "'"
    Set R = C.Execute(SQL)

    If R.EOF Then
        MsgBox "Order '" & Combo6.Text & "' not found!", vbExclamation, "Not Found"
        Exit Sub
    End If

    Text1.Caption = IIf(IsNull(R.Fields("ORDER_NO")), "", R.Fields("ORDER_NO"))
    Combo1.Text = IIf(IsNull(R.Fields("SUPPID")), "", R.Fields("SUPPID"))
    Combo3.Text = IIf(IsNull(R.Fields("MOP")), "", R.Fields("MOP"))

    Text2.Locked = False: Text4.Locked = False
    Text2.Text = IIf(IsNull(R.Fields("CMP_NM")), "", R.Fields("CMP_NM"))
    Text4.Text = IIf(IsNull(R.Fields("PHNO")), "", R.Fields("PHNO"))
    Text2.Locked = True:  Text4.Locked = True

    If Not IsNull(R.Fields("ORDER_DATE")) Then
        Text3.Text = Format(CDate(R.Fields("ORDER_DATE")), "DD MMM YYYY")
    End If
    If Not IsNull(R.Fields("NET_AMT")) Then
        Text12.Text = Format(CDbl(R.Fields("NET_AMT")), "0.00")
    End If
    If Not IsNull(R.Fields("ADVANCE")) Then
        Text10.Text = Format(CDbl(R.Fields("ADVANCE")), "0.00")
    End If
    If Not IsNull(R.Fields("DUES")) Then
        text11.Text = Format(CDbl(R.Fields("DUES")), "0.00")
    End If

    Call CLEAR_LISTS
    itemCount = 0
    ReDim arrPCODE(0)
    tot = 0
    selectedRow = -1
    isEditingRow = False
    isLoadingRow = False               ' ? Reset guard on search

    SQL = "SELECT * FROM ORDER_DETAIL WHERE ORDER_NO='" & Combo6.Text & "'"
    Set R = C.Execute(SQL)

    Do While Not R.EOF
        List1.AddItem IIf(IsNull(R.Fields("PTYPE")), "", R.Fields("PTYPE"))
        List12.AddItem IIf(IsNull(R.Fields("PRO_COMP_NAME")), "", R.Fields("PRO_COMP_NAME"))
        List2.AddItem IIf(IsNull(R.Fields("MODEL_NAME")), "", R.Fields("MODEL_NAME"))
        List3.AddItem IIf(IsNull(R.Fields("P_COLOUR")), "", R.Fields("P_COLOUR"))
        List5.AddItem IIf(IsNull(R.Fields("DISP_TYPE")), "", R.Fields("DISP_TYPE"))
        List6.AddItem IIf(IsNull(R.Fields("OS_SMART_PHNO")), "", R.Fields("OS_SMART_PHNO"))
        List7.AddItem IIf(IsNull(R.Fields("RAM")), "", R.Fields("RAM"))
        List8.AddItem IIf(IsNull(R.Fields("ROM")), "", R.Fields("ROM"))
        List9.AddItem IIf(IsNull(R.Fields("PRO_AMT")), "0", R.Fields("PRO_AMT"))
        List10.AddItem IIf(IsNull(R.Fields("QTY")), "0", R.Fields("QTY"))
        List11.AddItem IIf(IsNull(R.Fields("GST")), "0", R.Fields("GST"))
        List4.AddItem IIf(IsNull(R.Fields("AMOUNT")), "0", R.Fields("AMOUNT"))

        ReDim Preserve arrPCODE(itemCount)
        arrPCODE(itemCount) = IIf(IsNull(R.Fields("PCODE")), "", R.Fields("PCODE"))
        itemCount = itemCount + 1

        If Not IsNull(R.Fields("AMOUNT")) Then
            tot = tot + CDbl(R.Fields("AMOUNT"))
        End If
        R.MoveNext
    Loop

    Exit Sub

SearchError:
    MsgBox "ERROR while searching order!" & vbCrLf & vbCrLf & _
           "Error No : " & Err.Number & vbCrLf & _
           "Details  : " & Err.Description, vbCritical, "Search Error"
End Sub


' ============================================================
' LIST BOX CLICK EVENTS - All 12 lists
' ============================================================
Private Sub List1_Click()
    Call LoadSelectedRow(List1.ListIndex)
End Sub
Private Sub List2_Click()
    Call LoadSelectedRow(List2.ListIndex)
End Sub
Private Sub List3_Click()
    Call LoadSelectedRow(List3.ListIndex)
End Sub
Private Sub List4_Click()
    Call LoadSelectedRow(List4.ListIndex)
End Sub
Private Sub List5_Click()
    Call LoadSelectedRow(List5.ListIndex)
End Sub
Private Sub List6_Click()
    Call LoadSelectedRow(List6.ListIndex)
End Sub
Private Sub List7_Click()
    Call LoadSelectedRow(List7.ListIndex)
End Sub
Private Sub List8_Click()
    Call LoadSelectedRow(List8.ListIndex)
End Sub
Private Sub List9_Click()
    Call LoadSelectedRow(List9.ListIndex)
End Sub
Private Sub List10_Click()
    Call LoadSelectedRow(List10.ListIndex)
End Sub
Private Sub List11_Click()
    Call LoadSelectedRow(List11.ListIndex)
End Sub
Private Sub List12_Click()
    Call LoadSelectedRow(List12.ListIndex)
End Sub


' ============================================================
' LOAD SELECTED ROW
' ? FIX BUG 1: isLoadingRow guard prevents infinite recursion
' ============================================================
Private Sub LoadSelectedRow(rowIndex As Integer)
    ' ? FIX BUG 1: If already loading, do nothing
    If isLoadingRow Then Exit Sub

    If rowIndex < 0 Then Exit Sub
    If itemCount = 0 Then Exit Sub
    If rowIndex >= itemCount Then Exit Sub

    ' ? FIX BUG 1: Set guard BEFORE syncing ListIndex
    isLoadingRow = True

    selectedRow = rowIndex
    isEditingRow = True

    ' Sync all 12 lists — will NOT re-trigger LoadSelectedRow
    List1.ListIndex = rowIndex
    List12.ListIndex = rowIndex
    List2.ListIndex = rowIndex
    List3.ListIndex = rowIndex
    List5.ListIndex = rowIndex
    List6.ListIndex = rowIndex
    List7.ListIndex = rowIndex
    List8.ListIndex = rowIndex
    List9.ListIndex = rowIndex
    List10.ListIndex = rowIndex
    List11.ListIndex = rowIndex
    List4.ListIndex = rowIndex

    ' ? FIX BUG 1: Release guard after sync done
    isLoadingRow = False

    Combo2.Text = List1.List(rowIndex)
    Combo4.Text = List12.List(rowIndex)
    Combo5.Text = List2.List(rowIndex)
    Text5.Text = List3.List(rowIndex)
    Text6.Text = List5.List(rowIndex)
    Text7.Text = List6.List(rowIndex)
    text9.Text = List7.List(rowIndex)
    Text13.Text = List8.List(rowIndex)
    Text14.Text = List9.List(rowIndex)
    Text15.Text = List10.List(rowIndex)
    Text16.Text = List11.List(rowIndex)
    Text17.Text = List4.List(rowIndex)

    currentPCODE = arrPCODE(rowIndex)
    specRate = 0

    On Error Resume Next
    If Trim(currentPCODE) <> "" Then
        SQL = "SELECT PRO_AMT FROM PRODUCT_SPEC WHERE PCODE='" & currentPCODE & "'"
        Set R = C.Execute(SQL)
        If Not R.EOF Then
            If Not IsNull(R.Fields("PRO_AMT")) Then
                specRate = CDbl(R.Fields("PRO_AMT"))
            End If
        End If
    End If
    On Error GoTo 0

    Text14.SetFocus
End Sub


' ============================================================
' UPDATE LIST ROW
' ? FIX BUG 2: Save display values BEFORE CLEAR_PRODUCT_FIELDS
' ============================================================
Private Sub UpdateListRow()
    If selectedRow < 0 Then
        MsgBox "No list row selected for update!", vbExclamation, "Error"
        Exit Sub
    End If

    Dim idx As Integer
    idx = selectedRow

    If Not IsNumeric(Text14.Text) Or Trim(Text14.Text) = "" Then
        MsgBox "Please enter valid Rate!", vbExclamation, "Validation Error"
        Text14.SetFocus: Exit Sub
    End If
    If CDbl(Text14.Text) <= 0 Then
        MsgBox "Rate must be greater than zero!", vbExclamation, "Validation Error"
        Text14.Text = "": Text14.SetFocus: Exit Sub
    End If
    If specRate > 0 And CDbl(Text14.Text) > specRate Then
        MsgBox "RATE TOO HIGH!" & vbCrLf & vbCrLf & _
               "Entered Rate  : " & Format(CDbl(Text14.Text), "0.00") & vbCrLf & _
               "Max Spec Rate : " & Format(specRate, "0.00") & vbCrLf & vbCrLf & _
               "Please enter Rate <= " & Format(specRate, "0.00"), _
               vbExclamation, "Rate Validation"
        Text14.Text = "": Text14.SetFocus: Exit Sub
    End If
    If Not IsNumeric(Text15.Text) Or CDbl(Text15.Text) <= 0 Then
        MsgBox "Please enter valid Quantity!", vbExclamation, "Validation Error"
        Text15.Text = "": Text15.SetFocus: Exit Sub
    End If
    If Not IsNumeric(Text16.Text) Or CDbl(Text16.Text) < 0 Or CDbl(Text16.Text) > 100 Then
        MsgBox "Please enter valid GST% (0 to 100)!", vbExclamation, "Validation Error"
        Text16.Text = "": Text16.SetFocus: Exit Sub
    End If

    Dim baseAmt  As Double
    Dim gstAmt   As Double
    Dim totalAmt As Double
    baseAmt = CDbl(Text14.Text) * CDbl(Text15.Text)
    gstAmt = (baseAmt * CDbl(Text16.Text)) / 100
    totalAmt = baseAmt + gstAmt
    Text17.Text = Format(totalAmt, "0.00")

    ' ? FIX BUG 2: Capture values for MsgBox BEFORE clearing fields
    Dim msgRate As String, msgQty As String
    Dim msgGST  As String, msgAmt As String
    msgRate = Text14.Text
    msgQty = Text15.Text
    msgGST = Text16.Text
    msgAmt = Text17.Text

    List9.RemoveItem idx:  List9.AddItem Text14.Text, idx
    List10.RemoveItem idx: List10.AddItem Text15.Text, idx
    List11.RemoveItem idx: List11.AddItem Text16.Text, idx
    List4.RemoveItem idx:  List4.AddItem Text17.Text, idx

    Dim i As Integer
    tot = 0
    For i = 0 To List4.ListCount - 1
        If IsNumeric(List4.List(i)) Then
            tot = tot + CDbl(List4.List(i))
        End If
    Next i
    Text12.Text = Format(tot, "0.00")

    If IsNumeric(Text10.Text) And CDbl(Text10.Text) >= 0 Then
        Dim newDues As Double
        newDues = tot - CDbl(Text10.Text)
        If newDues < 0 Then
            MsgBox "Advance (" & Text10.Text & ") is now greater than updated Net Amount (" & _
                   Format(tot, "0.00") & ")!" & vbCrLf & _
                   "Please correct the Advance amount.", _
                   vbExclamation, "Advance Too High"
            text11.Text = "0.00"
        Else
            text11.Text = Format(newDues, "0.00")
        End If
    End If

    isLoadingRow = True
    List1.ListIndex = idx: List12.ListIndex = idx: List2.ListIndex = idx
    List3.ListIndex = idx: List5.ListIndex = idx: List6.ListIndex = idx
    List7.ListIndex = idx: List8.ListIndex = idx: List9.ListIndex = idx
    List10.ListIndex = idx: List11.ListIndex = idx: List4.ListIndex = idx
    isLoadingRow = False

    isEditingRow = False
    selectedRow = -1

    Call CLEAR_PRODUCT_FIELDS

    ' ? FIX BUG 2: Use saved variables, not cleared text boxes
    MsgBox "Row " & (idx + 1) & " updated successfully!" & vbCrLf & vbCrLf & _
           "Rate   : " & msgRate & vbCrLf & _
           "Qty    : " & msgQty & vbCrLf & _
           "GST    : " & msgGST & "%" & vbCrLf & _
           "Amount : " & msgAmt, vbInformation, "Row Updated"
End Sub


' ============================================================
' IMAGE6 - UPDATE DB
' ? FIX BUG 3: Now also updates ORDER_DETAIL rows in DB
' ============================================================
Private Sub image6_Click()
    If Trim(Text1.Caption) = "" Then
        MsgBox "Please search an order first!", vbExclamation, "No Order Selected": Exit Sub
    End If
    If Combo3.Text = "" Then
        MsgBox "Please select Mode of Payment!", vbExclamation, "Validation Error"
        Combo3.SetFocus: Exit Sub
    End If
    If Not IsNumeric(Text10.Text) Then
        MsgBox "Please enter valid Advance amount!", vbExclamation, "Validation Error"
        Text10.SetFocus: Exit Sub
    End If
    If Not IsNumeric(text11.Text) Then
        MsgBox "Dues not calculated! Press Enter on Advance field.", _
               vbExclamation, "Validation Error"
        Text10.SetFocus: Exit Sub
    End If

    Dim confirmUpd As Integer
    confirmUpd = MsgBox("Update Order '" & Text1.Caption & "'?" & vbCrLf & vbCrLf & _
                        "Net Amount : " & Text12.Text & vbCrLf & _
                        "MOP        : " & Combo3.Text & vbCrLf & _
                        "Advance    : " & Text10.Text & vbCrLf & _
                        "Dues       : " & text11.Text, _
                        vbYesNo + vbQuestion, "Confirm Update")
    If confirmUpd = vbNo Then Exit Sub

    On Error GoTo UpdateError

    ' ? FIX BUG 3: Transaction for atomic update
    C.BeginTrans
    ' =========================================================
    ' STOCK MANAGEMENT CODE - PART A (UPDATE MENG PURANA STOCK MINUS)
    ' =========================================================
    Dim stkRS As Object
    SQL = "SELECT PCODE, QTY FROM ORDER_DETAIL WHERE ORDER_NO='" & Text1.Caption & "'"
    Set stkRS = C.Execute(SQL)

    Dim oDate As String
    oDate = "TO_DATE('" & Format(Date, "YYYY-MM-DD") & "','YYYY-MM-DD')"

    Do While Not stkRS.EOF
        SQL = "UPDATE PRO_STOCK SET QTY = QTY - " & CDbl(stkRS.Fields("QTY")) & ", " & _
              "STOCK_DATE = " & oDate & " WHERE PCODE='" & stkRS.Fields("PCODE") & "'"
        C.Execute SQL
        stkRS.MoveNext
    Loop
    ' =========================================================

    ' Update ORDER_MSTR
    SQL = "UPDATE ORDER_MSTR SET " & _
          "NET_AMT=" & CDbl(Text12.Text) & ", " & _
          "ADVANCE=" & CDbl(Text10.Text) & ", " & _
          "DUES=" & CDbl(text11.Text) & ", " & _
          "MOP='" & Combo3.Text & "' " & _
          "WHERE ORDER_NO='" & Text1.Caption & "'"
    C.Execute SQL

    ' ? FIX BUG 3: Delete old ORDER_DETAIL rows and re-insert from list
    SQL = "DELETE FROM ORDER_DETAIL WHERE ORDER_NO='" & Text1.Caption & "'"
    C.Execute SQL

    Dim k As Integer
    For k = 0 To List1.ListCount - 1
        SQL = "INSERT INTO ORDER_DETAIL " & _
              "(ORDER_NO, PCODE, MODEL_NAME, PRO_COMP_NAME, P_COLOUR, " & _
              "DISP_TYPE, OS_SMART_PHNO, PRO_AMT, RATE, QTY, GST, AMOUNT, " & _
              "PTYPE, RAM, ROM, CMP_NM) " & _
              "VALUES(" & _
              "'" & Text1.Caption & "', " & _
              "'" & arrPCODE(k) & "', " & _
              "'" & List2.List(k) & "', " & _
              "'" & List12.List(k) & "', " & _
              "'" & List3.List(k) & "', " & _
              "'" & List5.List(k) & "', " & _
              "'" & List6.List(k) & "', " & _
              CDbl(List9.List(k)) & ", " & _
              CDbl(List9.List(k)) & ", " & _
              CDbl(List10.List(k)) & ", " & _
              CDbl(List11.List(k)) & ", " & _
              CDbl(List4.List(k)) & ", " & _
              "'" & List1.List(k) & "', " & _
              "'" & List7.List(k) & "', " & _
              "'" & List8.List(k) & "', " & _
              "'" & List12.List(k) & "')"
        C.Execute SQL
        
        ' =========================================================
        ' STOCK MANAGEMENT CODE - PART B (NAYA STOCK PLUS)
        ' =========================================================
        Dim chkUpdRS As Object
        SQL = "SELECT QTY FROM PRO_STOCK WHERE PCODE='" & arrPCODE(k) & "'"
        Set chkUpdRS = C.Execute(SQL)

        If chkUpdRS.EOF Then
            SQL = "INSERT INTO PRO_STOCK (PCODE, COMP_NAME, PRO_TYPE, MODEL_NAME, QTY, STOCK_DATE) " & _
                  "VALUES('" & arrPCODE(k) & "', '" & List12.List(k) & "', '" & List1.List(k) & "', " & _
                  "'" & List2.List(k) & "', " & CDbl(List10.List(k)) & ", " & oDate & ")"
            C.Execute SQL
        Else
            SQL = "UPDATE PRO_STOCK SET QTY = QTY + " & CDbl(List10.List(k)) & ", " & _
                  "STOCK_DATE = " & oDate & " WHERE PCODE='" & arrPCODE(k) & "'"
            C.Execute SQL
        End If
        ' =========================================================
        
    Next k

    C.CommitTrans

    MsgBox "Order '" & Text1.Caption & "' Updated Successfully!", _
           vbInformation, "Update Successful"

    Call RefreshCombo6
    Call CLEAR_ALL
    Combo6.SetFocus
    Exit Sub

UpdateError:
    On Error Resume Next
    C.RollbackTrans
    On Error GoTo 0
    MsgBox "ERROR while updating order!" & vbCrLf & vbCrLf & _
           "Error No : " & Err.Number & vbCrLf & _
           "Details  : " & Err.Description & vbCrLf & vbCrLf & _
           "All changes have been rolled back.", vbCritical, "Update Error"
End Sub


' ============================================================
' IMAGE5 - DELETE
' ============================================================
Private Sub image5_Click()
    If Trim(Text1.Caption) = "" Then
        MsgBox "Please search an order first!", vbExclamation, "No Order Selected": Exit Sub
    End If

    Dim confirmDel As Integer
    confirmDel = MsgBox("DELETE Order '" & Text1.Caption & "'?" & vbCrLf & vbCrLf & _
                        "This will permanently delete the order" & vbCrLf & _
                        "and ALL its product detail records!" & vbCrLf & _
                        "This action CANNOT be undone!", _
                        vbYesNo + vbCritical, "Confirm Delete")
    If confirmDel = vbNo Then Exit Sub

    On Error GoTo DeleteError

    C.BeginTrans                       ' ? Transaction for atomic delete
    
    ' =========================================================
    ' STOCK MANAGEMENT CODE START (DELETE KELIYE - STOCK MINUS KAREGA)
    ' =========================================================
    Dim stkRS As Object
    ' Delete karne se pehle purani details nikal lo taaki stock minus kar sakein
    SQL = "SELECT PCODE, QTY FROM ORDER_DETAIL WHERE ORDER_NO='" & Text1.Caption & "'"
    Set stkRS = C.Execute(SQL)

    Dim oDate As String
    oDate = "TO_DATE('" & Format(Date, "YYYY-MM-DD") & "','YYYY-MM-DD')"

    Do While Not stkRS.EOF
        SQL = "UPDATE PRO_STOCK SET QTY = QTY - " & CDbl(stkRS.Fields("QTY")) & ", " & _
              "STOCK_DATE = " & oDate & " WHERE PCODE='" & stkRS.Fields("PCODE") & "'"
        C.Execute SQL
        stkRS.MoveNext
    Loop
    ' =========================================================
    ' STOCK MANAGEMENT CODE END
    ' =========================================================
      
      
    SQL = "DELETE FROM ORDER_DETAIL WHERE ORDER_NO='" & Text1.Caption & "'"
    C.Execute SQL

    SQL = "DELETE FROM ORDER_MSTR WHERE ORDER_NO='" & Text1.Caption & "'"
    C.Execute SQL

    C.CommitTrans

    MsgBox "Order Deleted Successfully!", vbInformation, "Delete Successful"

    Call RefreshCombo6
    Call CLEAR_ALL
    Combo6.SetFocus
    Exit Sub

DeleteError:
    On Error Resume Next
    C.RollbackTrans
    On Error GoTo 0
    MsgBox "ERROR while deleting order!" & vbCrLf & vbCrLf & _
           "Error No : " & Err.Number & vbCrLf & _
           "Details  : " & Err.Description & vbCrLf & vbCrLf & _
           "All changes have been rolled back.", vbCritical, "Delete Error"
End Sub


' ============================================================
' COMMAND7 - PRINT
' ============================================================
Private Sub Command7_Click()
    ' 1. Check if Order No is present
    If Trim(Text1.Caption) = "" Then
        MsgBox "Please search an order first to print!", _
               vbExclamation, "No Order Selected"
        Exit Sub
    End If

    On Error GoTo PrintError

    ' 2. Agar DataEnvironment pehle se open hai toh use close karein
    If DataEnvironment1.rsCommand6.State = 1 Then
        DataEnvironment1.rsCommand6.Close
    End If

    ' 3. Naya Order No (Text1.Caption) DataEnvironment ko pass karein
    DataEnvironment1.Command6 Text1.Caption

    ' 4. DataReport ko refresh karein taaki purana cache clear ho jaye
    Set DataReport6.DataSource = DataEnvironment1
    DataReport6.DataMember = "Command6"
    
    ' Error handling for refresh glitch in VB6
    On Error Resume Next
    DataReport6.Refresh
    On Error GoTo PrintError

    ' 5. Report show karein
    DataReport6.Show
    Exit Sub

PrintError:
    MsgBox "ERROR while printing!" & vbCrLf & vbCrLf & _
           "Error No : " & Err.Number & vbCrLf & _
           "Details  : " & Err.Description, vbCritical, "Print Error"
End Sub


' ============================================================
' IMAGE3 - EXIT
' ============================================================
Private Sub image3_Click()
    Dim RS As Integer
    RS = MsgBox("Are you sure you want to exit?", _
                vbInformation + vbYesNo, "Confirm Exit")
    If RS = vbYes Then Unload Me
End Sub


' ============================================================
' ENTER KEY NAVIGATION - All controls
' ============================================================
Private Sub Combo1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Combo2.SetFocus
End Sub

Private Sub Combo2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Combo4.SetFocus
End Sub

Private Sub Combo4_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Combo5.SetFocus
End Sub

Private Sub Combo5_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Text14.SetFocus
End Sub

Private Sub Combo3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Text10.SetFocus
End Sub

Private Sub Combo6_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Command1_Click
End Sub

' ============================================================
' END OF COMPLETE FIXED CODE
' ============================================================

