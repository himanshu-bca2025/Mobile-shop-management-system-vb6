VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form SUPDETAIL 
   BackColor       =   &H00FFFFFF&
   Caption         =   "SUPPLIER MANAGEMENT SYSTEM"
   ClientHeight    =   11835
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   19920
   Icon            =   "SUPDETAIL.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   11835
   ScaleWidth      =   19920
   WindowState     =   2  'Maximized
   Begin VB.TextBox Text7 
      Appearance      =   0  'Flat
      BackColor       =   &H00E0E0E0&
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   8880
      TabIndex        =   8
      Top             =   4440
      Width           =   3375
   End
   Begin VB.TextBox Text4 
      Appearance      =   0  'Flat
      BackColor       =   &H00E0E0E0&
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   15
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   8880
      TabIndex        =   7
      Top             =   3840
      Width           =   3375
   End
   Begin VB.PictureBox Picture1 
      BackColor       =   &H00FFFFFF&
      Height          =   14535
      Left            =   -240
      ScaleHeight     =   14475
      ScaleWidth      =   23475
      TabIndex        =   0
      Top             =   0
      Width           =   23535
      Begin VB.Frame Frame1 
         BackColor       =   &H00C0FFFF&
         Caption         =   "Search"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   15
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3135
         Left            =   13800
         TabIndex        =   15
         Top             =   1800
         Width           =   4815
         Begin VB.ComboBox Combo2 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   13.5
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   480
            Left            =   2520
            TabIndex        =   29
            Top             =   1080
            Width           =   2175
         End
         Begin VB.CommandButton Command8 
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
            Caption         =   "Print Selective"
            BeginProperty Font 
               Name            =   "Sitka Text"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   615
            Left            =   2520
            Style           =   1  'Graphical
            TabIndex        =   28
            Top             =   2400
            Width           =   1695
         End
         Begin VB.CommandButton Command7 
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
            Caption         =   "Print Collective"
            BeginProperty Font 
               Name            =   "Sitka Text"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   615
            Left            =   840
            Style           =   1  'Graphical
            TabIndex        =   27
            Top             =   2400
            Width           =   1695
         End
         Begin VB.CommandButton Command4 
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
            Caption         =   "View   Collective"
            BeginProperty Font 
               Name            =   "Sitka Text"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   615
            Left            =   1440
            Style           =   1  'Graphical
            TabIndex        =   26
            Top             =   1680
            Width           =   2055
         End
         Begin VB.ComboBox Combo1 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   13.5
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   480
            Left            =   360
            TabIndex        =   16
            Top             =   1080
            Width           =   1815
         End
         Begin VB.Label Label5 
            Alignment       =   2  'Center
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Search By Name "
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
            Left            =   2505
            TabIndex        =   30
            Top             =   600
            Width           =   2130
         End
         Begin VB.Label Label24 
            Alignment       =   2  'Center
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Search By Id"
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
            TabIndex        =   17
            Top             =   600
            Width           =   1590
         End
      End
      Begin VB.Frame Frame5 
         BackColor       =   &H00C0FFFF&
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2415
         Left            =   13800
         TabIndex        =   14
         Top             =   4680
         Width           =   4815
         Begin VB.Image Image5 
            Height          =   495
            Left            =   3240
            Picture         =   "SUPDETAIL.frx":0442
            Stretch         =   -1  'True
            Top             =   1800
            Width           =   1335
         End
         Begin VB.Image Image4 
            Height          =   495
            Left            =   1680
            Picture         =   "SUPDETAIL.frx":1371
            Stretch         =   -1  'True
            Top             =   1200
            Width           =   1455
         End
         Begin VB.Image Image3 
            Height          =   540
            Left            =   120
            Picture         =   "SUPDETAIL.frx":27A4
            Stretch         =   -1  'True
            Top             =   1800
            Width           =   1560
         End
         Begin VB.Image Image2 
            Height          =   465
            Left            =   3120
            Picture         =   "SUPDETAIL.frx":13161
            Stretch         =   -1  'True
            Top             =   600
            Width           =   1545
         End
         Begin VB.Image Image1 
            Height          =   495
            Left            =   120
            Picture         =   "SUPDETAIL.frx":1438E
            Stretch         =   -1  'True
            Top             =   720
            Width           =   1455
         End
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00C0FFFF&
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   12135
         Left            =   120
         TabIndex        =   13
         Top             =   1800
         Width           =   23055
         Begin MSDataGridLib.DataGrid DataGrid1 
            Bindings        =   "SUPDETAIL.frx":15BCD
            Height          =   3975
            Left            =   240
            TabIndex        =   38
            Top             =   6600
            Width           =   22455
            _ExtentX        =   39608
            _ExtentY        =   7011
            _Version        =   393216
            HeadLines       =   1
            RowHeight       =   22
            FormatLocked    =   -1  'True
            BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial Black"
               Size            =   9.75
               Charset         =   0
               Weight          =   900
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial Black"
               Size            =   9.75
               Charset         =   0
               Weight          =   900
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ColumnCount     =   13
            BeginProperty Column00 
               DataField       =   "SUPP_ID"
               Caption         =   "Supplier ID"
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
               DataField       =   "SUP_NM"
               Caption         =   "Supplier Name"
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
               DataField       =   "OWN_NM"
               Caption         =   "Owner Name"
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
               DataField       =   "SUP_PHNO"
               Caption         =   "Phone No."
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
               DataField       =   "SUP_EMAL"
               Caption         =   "Email"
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
               DataField       =   "CMP_NM"
               Caption         =   "Copany Name"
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
               DataField       =   "GSTNO"
               Caption         =   "GSTNO"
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
               DataField       =   "CMP_ADR"
               Caption         =   "Address"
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
               DataField       =   "CITY"
               Caption         =   "CITY"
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
               DataField       =   "STATE"
               Caption         =   "STATE"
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
               DataField       =   "P_CODE"
               Caption         =   "Pin Code"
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
               DataField       =   "CMP_PHNO"
               Caption         =   "Company Phone"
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
               DataField       =   "CMP_EMAL"
               Caption         =   "Company Email"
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
                  ColumnWidth     =   1244.976
               EndProperty
               BeginProperty Column01 
                  ColumnWidth     =   2429.858
               EndProperty
               BeginProperty Column02 
                  ColumnWidth     =   2429.858
               EndProperty
               BeginProperty Column03 
                  ColumnWidth     =   1800
               EndProperty
               BeginProperty Column04 
                  ColumnWidth     =   2429.858
               EndProperty
               BeginProperty Column05 
                  ColumnWidth     =   2429.858
               EndProperty
               BeginProperty Column06 
                  ColumnWidth     =   2115.213
               EndProperty
               BeginProperty Column07 
                  ColumnWidth     =   2429.858
               EndProperty
               BeginProperty Column08 
                  ColumnWidth     =   1500.095
               EndProperty
               BeginProperty Column09 
                  ColumnWidth     =   1500.095
               EndProperty
               BeginProperty Column10 
                  ColumnWidth     =   1379.906
               EndProperty
               BeginProperty Column11 
                  ColumnWidth     =   1500.095
               EndProperty
               BeginProperty Column12 
                  ColumnWidth     =   2429.858
               EndProperty
            EndProperty
         End
         Begin MSAdodcLib.Adodc Adodc1 
            Height          =   615
            Left            =   4320
            Top             =   7200
            Width           =   2175
            _ExtentX        =   3836
            _ExtentY        =   1085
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
            Connect         =   "Provider=MSDAORA.1;User ID=PRJ2531D/PRJ2531D;Persist Security Info=False"
            OLEDBString     =   "Provider=MSDAORA.1;User ID=PRJ2531D/PRJ2531D;Persist Security Info=False"
            OLEDBFile       =   ""
            DataSourceName  =   ""
            OtherAttributes =   ""
            UserName        =   ""
            Password        =   ""
            RecordSource    =   "select *  from supplier"
            Caption         =   "Adodc1"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            _Version        =   393216
         End
         Begin VB.TextBox Text6 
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
            Height          =   495
            Left            =   2640
            TabIndex        =   4
            Top             =   4320
            Width           =   3255
         End
         Begin VB.TextBox Text5 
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
            Height          =   495
            Left            =   2640
            TabIndex        =   3
            Top             =   3480
            Width           =   3255
         End
         Begin VB.TextBox Text2 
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
            Height          =   465
            Left            =   2640
            TabIndex        =   1
            Top             =   1800
            Width           =   3255
         End
         Begin VB.TextBox Text3 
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
            Height          =   465
            Left            =   2640
            TabIndex        =   2
            Top             =   2640
            Width           =   3255
         End
         Begin VB.Frame Frame3 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Supplier Details"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   4935
            Left            =   240
            TabIndex        =   31
            Top             =   360
            Width           =   6495
            Begin VB.Label TEXT1 
               BackColor       =   &H00FFFFFF&
               BorderStyle     =   1  'Fixed Single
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
               Left            =   2400
               TabIndex        =   37
               Top             =   600
               Width           =   2055
            End
            Begin VB.Label Label14 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Email Id"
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
               TabIndex        =   36
               Top             =   3960
               Width           =   1215
            End
            Begin VB.Label Label11 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Phone No"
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
               TabIndex        =   35
               Top             =   3120
               Width           =   1320
            End
            Begin VB.Label Label3 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Owner Name"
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
               TabIndex        =   34
               Top             =   2280
               Width           =   1800
            End
            Begin VB.Label Label2 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Name"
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
               TabIndex        =   33
               Top             =   1440
               Width           =   810
            End
            Begin VB.Label Label1 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Id"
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
               TabIndex        =   32
               Top             =   600
               Width           =   300
            End
         End
         Begin VB.Frame Frame2 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Company Details"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   5895
            Left            =   6960
            TabIndex        =   18
            Top             =   360
            Width           =   6495
            Begin VB.TextBox Text13 
               Appearance      =   0  'Flat
               BackColor       =   &H00E0E0E0&
               BeginProperty Font 
                  Name            =   "Times New Roman"
                  Size            =   15
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   495
               Left            =   2040
               TabIndex        =   12
               Top             =   5160
               Width           =   3375
            End
            Begin VB.TextBox Text12 
               Appearance      =   0  'Flat
               BackColor       =   &H00E0E0E0&
               BeginProperty Font 
                  Name            =   "Times New Roman"
                  Size            =   15
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   495
               Left            =   2040
               TabIndex        =   11
               Top             =   4560
               Width           =   3375
            End
            Begin VB.TextBox Text11 
               Appearance      =   0  'Flat
               BackColor       =   &H00E0E0E0&
               BeginProperty Font 
                  Name            =   "Times New Roman"
                  Size            =   15
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   495
               Left            =   2040
               TabIndex        =   10
               Top             =   3960
               Width           =   3375
            End
            Begin VB.TextBox Text10 
               Appearance      =   0  'Flat
               BackColor       =   &H00E0E0E0&
               BeginProperty Font 
                  Name            =   "Times New Roman"
                  Size            =   15
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   975
               Left            =   2040
               MultiLine       =   -1  'True
               TabIndex        =   9
               Top             =   2880
               Width           =   3375
            End
            Begin VB.TextBox Text9 
               Appearance      =   0  'Flat
               BackColor       =   &H00E0E0E0&
               BeginProperty Font 
                  Name            =   "Times New Roman"
                  Size            =   15
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   495
               Left            =   2040
               TabIndex        =   6
               Top             =   1080
               Width           =   3375
            End
            Begin VB.TextBox Text8 
               Appearance      =   0  'Flat
               BackColor       =   &H00E0E0E0&
               BeginProperty Font 
                  Name            =   "Times New Roman"
                  Size            =   15
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   495
               Left            =   2040
               TabIndex        =   5
               Top             =   480
               Width           =   3375
            End
            Begin VB.Label Label17 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Email Id"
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
               TabIndex        =   41
               Top             =   2280
               Width           =   1215
            End
            Begin VB.Label Label16 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Phone No"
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
               TabIndex        =   40
               Top             =   1680
               Width           =   1320
            End
            Begin VB.Label Label13 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Pin Code"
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
               Top             =   5280
               Width           =   1215
            End
            Begin VB.Label Label10 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "State"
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
               TabIndex        =   23
               Top             =   4680
               Width           =   720
            End
            Begin VB.Label Label9 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "City"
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
               TabIndex        =   22
               Top             =   4080
               Width           =   570
            End
            Begin VB.Label Label8 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Address"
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
               Left            =   240
               TabIndex        =   21
               Top             =   3120
               Width           =   1140
            End
            Begin VB.Label Label7 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "GST No"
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
               Top             =   1080
               Width           =   1035
            End
            Begin VB.Label Label6 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Name"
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
               Top             =   480
               Width           =   810
            End
         End
      End
      Begin VB.Image Image6 
         Height          =   1860
         Left            =   840
         Picture         =   "SUPDETAIL.frx":15BE2
         Top             =   0
         Width           =   15615
      End
   End
   Begin VB.Label Label4 
      Caption         =   "Label4"
      Height          =   495
      Left            =   9360
      TabIndex        =   39
      Top             =   5640
      Width           =   1215
   End
   Begin VB.Label Label12 
      Caption         =   "Label12"
      Height          =   495
      Left            =   10560
      TabIndex        =   24
      Top             =   5040
      Width           =   1215
   End
End
Attribute VB_Name = "SUPDETAIL"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub Combo1_Click()
    Dim sqlStr As String
    Adodc1.Refresh
    If Trim(Combo1.Text) = "" Then Exit Sub
    
    sqlStr = "SELECT * FROM SUPPLIER WHERE SUPP_ID='" & Replace(Trim(Combo1.Text), "'", "''") & "'"
    Set R = C.Execute(sqlStr)
    
    If R.EOF Then
        MsgBox "Record not found.", vbExclamation
        Exit Sub
    End If
    
    ' Fill form fields
    Call FillForm(R)
    
    ' Enable Update/Delete
    Image2.Enabled = True
    Image3.Enabled = True
    
    ' Show only searched record in DataGrid
    Adodc1.RecordSource = sqlStr
    Adodc1.Refresh

    ' Combo1 value ?????, Combo2 clear ????
    Combo2.Text = ""
End Sub

Private Sub Combo2_Click()
    Dim sqlStr As String
    If Trim(Combo2.Text) = "" Then Exit Sub
    
    sqlStr = "SELECT * FROM SUPPLIER WHERE SUP_NM='" & Replace(Trim(Combo2.Text), "'", "''") & "'"
    Set R = C.Execute(sqlStr)
    
    If R.EOF Then
        MsgBox "Record not found.", vbExclamation
        Exit Sub
    End If
    
    ' Fill form fields
    Call FillForm(R)
    
    ' Enable Update/Delete
    Image2.Enabled = True
    Image3.Enabled = True
    
    ' Show only searched record in DataGrid
    Adodc1.RecordSource = sqlStr
    Adodc1.Refresh
    
    ' Combo2 value ?????, Combo1 clear ????
    Combo1.Text = ""
End Sub


Private Sub Command4_Click()
    ' Clear form
    Call CLEAR_ALL
    Text1.Caption = ""
    
    ' Show all records in DataGrid
    Adodc1.RecordSource = "SELECT * FROM SUPPLIER ORDER BY SUPP_ID"
    Adodc1.Refresh
    
    ' Disable Update/Delete
    Image2.Enabled = False
    Image3.Enabled = False
    
    ' Clear search combos
    Combo1.Text = ""
    Combo2.Text = ""
End Sub

Private Sub Command7_Click()
    ' ??? recordset ???? ?? open ?? ?? close ???
    If DataEnvironment1.rsCommand1.State = 1 Then
        DataEnvironment1.rsCommand1.Close
    End If
    
    ' Command2 ?? call ??? (Collective query ???? parameter)
    DataEnvironment1.Command2
    
    ' Report show ???
    DataReport2.Show
End Sub


Private Sub Command8_Click()
    Dim sqlStr As String
    
    ' ??? ??? record form ??? loaded ???? ??
    If Trim(Text1.Caption) = "" Then
        MsgBox "No record selected to print.", vbExclamation
        Exit Sub
    End If
    
    ' Current form ?? SUPP_ID ?? record ??????
    sqlStr = "SELECT * FROM SUPPLIER WHERE SUPP_ID='" & Replace(Text1.Caption, "'", "''") & "'"
    
    ' ??? recordset ???? ?? open ?? ?? close ???
    If DataEnvironment1.rsCommand1.State = 1 Then
        DataEnvironment1.rsCommand1.Close
    End If
    
    ' Command1 ?? parameter ?? (Supplier Id)
    DataEnvironment1.Command1 Text1.Caption
    
    ' Report show ???
    DataReport1.Show
End Sub



Private Sub image2_Click()
    Dim sqlUpdate As String
    
    If Trim(Text1.Caption) = "" Then
        MsgBox "No record selected to update.", vbExclamation
        Exit Sub
    End If
    
    sqlUpdate = "UPDATE SUPPLIER SET " & _
                "SUP_NM='" & Replace(Text2.Text, "'", "''") & "', " & _
                "OWN_NM='" & Replace(Text3.Text, "'", "''") & "', " & _
                "SUP_PHNO='" & Replace(Text5.Text, "'", "''") & "', " & _
                "SUP_EMAL='" & Replace(text6.Text, "'", "''") & "', " & _
                "CMP_NM='" & Replace(text8.Text, "'", "''") & "', " & _
                "GSTNO='" & Replace(text9.Text, "'", "''") & "', " & _
                "CMP_ADR='" & Replace(Text10.Text, "'", "''") & "', " & _
                "CITY='" & Replace(text11.Text, "'", "''") & "', " & _
                "STATE='" & Replace(Text12.Text, "'", "''") & "', " & _
                "P_CODE='" & Replace(Text13.Text, "'", "''") & "', " & _
                "CMP_PHNO='" & Replace(Text4.Text, "'", "''") & "', " & _
                "CMP_EMAL='" & Replace(Text7.Text, "'", "''") & "' " & _
                "WHERE SUPP_ID='" & Replace(Text1.Caption, "'", "''") & "'"
    
    C.Execute sqlUpdate
    MsgBox "Record Updated Successfully", vbInformation
    
    ' Refresh DataGrid
    Adodc1.RecordSource = "SELECT * FROM SUPPLIER ORDER BY SUPP_ID"
    Adodc1.Refresh
End Sub

Private Sub image3_Click()
    Dim sqlDelete As String
    
    If Trim(Text1.Caption) = "" Then
        MsgBox "No record selected to delete.", vbExclamation
        Exit Sub
    End If
    
    If MsgBox("Are you sure you want to delete this record?", vbQuestion + vbYesNo) = vbNo Then Exit Sub
    
    sqlDelete = "DELETE FROM SUPPLIER WHERE SUPP_ID='" & Replace(Text1.Caption, "'", "''") & "'"
    C.Execute sqlDelete
    MsgBox "Record Deleted Successfully", vbInformation
    
    ' Clear form
    Call CLEAR_ALL
    Text1.Caption = ""
    
    ' Refresh DataGrid
    Adodc1.RecordSource = "SELECT * FROM SUPPLIER ORDER BY SUPP_ID"
    Adodc1.Refresh
    
    ' Disable Update/Delete again
    Image2.Enabled = False
    Image3.Enabled = False
End Sub
Private Sub DataGrid1_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    If Not Adodc1.Recordset.EOF Then
        With Adodc1.Recordset
            Call FillForm(Adodc1.Recordset)
        End With
        Image2.Enabled = True
        Image3.Enabled = True
    End If
End Sub
Private Sub FillForm(R As Object)
    If Not IsNull(R.Fields("SUPP_ID")) Then Text1.Caption = R.Fields("SUPP_ID")
    If Not IsNull(R.Fields("SUP_NM")) Then Text2.Text = R.Fields("SUP_NM")
    If Not IsNull(R.Fields("OWN_NM")) Then Text3.Text = R.Fields("OWN_NM")
    If Not IsNull(R.Fields("SUP_PHNO")) Then Text5.Text = R.Fields("SUP_PHNO")
    If Not IsNull(R.Fields("SUP_EMAL")) Then text6.Text = R.Fields("SUP_EMAL")
    If Not IsNull(R.Fields("CMP_NM")) Then text8.Text = R.Fields("CMP_NM")
    If Not IsNull(R.Fields("GSTNO")) Then text9.Text = R.Fields("GSTNO")
    If Not IsNull(R.Fields("CMP_PHNO")) Then Text4.Text = R.Fields("CMP_PHNO")
    If Not IsNull(R.Fields("CMP_EMAL")) Then Text7.Text = R.Fields("CMP_EMAL")
    If Not IsNull(R.Fields("CMP_ADR")) Then Text10.Text = R.Fields("CMP_ADR")
    If Not IsNull(R.Fields("CITY")) Then text11.Text = R.Fields("CITY")
    If Not IsNull(R.Fields("STATE")) Then Text12.Text = R.Fields("STATE")
    If Not IsNull(R.Fields("P_CODE")) Then Text13.Text = R.Fields("P_CODE")
End Sub
Private Sub image5_Click()
    ' Confirmation message
    If MsgBox("Are you sure you want to close this form?", vbQuestion + vbYesNo, "Close") = vbNo Then Exit Sub
    
    ' Clear form before closing
    Call CLEAR_ALL
    Text1.Caption = ""
    
    ' Close database connection if open
    If Not C Is Nothing Then
        If C.State = adStateOpen Then C.Close
        Set C = Nothing
    End If
    
    ' Unload the form
    Unload Me
End Sub
Private Sub CLEAR_ALL()
    Text2.Text = ""   ' Supplier Name
    Text3.Text = ""   ' Owner Name
    Text5.Text = ""   ' Supplier Phone
    text6.Text = ""   ' Supplier Email
    text8.Text = ""   ' Company Name
    text9.Text = ""   ' GST No
    Text4.Text = ""   ' Company Phone
    Text7.Text = ""   ' Company Email
    Text10.Text = ""  ' Company Address
    text11.Text = ""  ' City
    Text12.Text = ""  ' State
    Text13.Text = ""  ' Pin Code
    
    Combo1.Text = ""
    Combo2.Text = ""
End Sub



Private Sub Text10_KeyDown(KeyCode As Integer, Shift As Integer)
    ' Enter key ? move to City textbox
    If KeyCode = vbKeyReturn And Shift = 0 Then
        text11.SetFocus
        KeyCode = 0
    End If
    
    ' Shift + Enter ? allow newline
    If KeyCode = vbKeyReturn And Shift = 1 Then
        ' Do nothing ? newline allowed
    End If
End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)
    ' Enter ? next field
    If KeyAscii = 13 Then Text3.SetFocus: KeyAscii = 0: Exit Sub
    
    ' Allow Backspace, Space, Arrow keys
    If KeyAscii = 8 Or KeyAscii = 32 Or KeyAscii = vbKeyLeft Or KeyAscii = vbKeyRight Then Exit Sub
    
    ' Allow A-Z
    If KeyAscii >= 65 And KeyAscii <= 90 Then Exit Sub
    
    ' Allow a-z ? convert to uppercase
    If KeyAscii >= 97 And KeyAscii <= 122 Then KeyAscii = KeyAscii - 32: Exit Sub
    
    ' Block everything else
    KeyAscii = 0
    MsgBox "Only letters and spaces allowed in Supplier Name.", vbExclamation
    Text2.SetFocus
End Sub

Private Sub Text2_KeyDown(KeyCode As Integer, Shift As Integer)
    ' Tab key ? move to Owner Name
    If KeyCode = vbKeyTab Then
        Text3.SetFocus
        KeyCode = 0
    End If
End Sub


Private Sub Text3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Or KeyAscii = vbKeyTab Then Text5.SetFocus: KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Or KeyAscii = 32 Or KeyAscii = vbKeyLeft Or KeyAscii = vbKeyRight Then Exit Sub
    If KeyAscii >= 65 And KeyAscii <= 90 Then Exit Sub
    If KeyAscii >= 97 And KeyAscii <= 122 Then KeyAscii = KeyAscii - 32: Exit Sub
    KeyAscii = 0
    MsgBox "Only letters and spaces allowed in Owner Name.", vbExclamation
    Text3.SetFocus
End Sub

Private Sub Text5_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Or KeyAscii = vbKeyTab Then text6.SetFocus: KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Or KeyAscii = vbKeyLeft Or KeyAscii = vbKeyRight Then Exit Sub
    If KeyAscii >= 48 And KeyAscii <= 57 Then
        If Len(Text5.Text) >= 10 Then
            KeyAscii = 0
            MsgBox "Supplier Phone cannot exceed 10 digits.", vbExclamation
            Text5.SetFocus
        End If
        Exit Sub
    End If
    KeyAscii = 0
    MsgBox "Only digits allowed in Supplier Phone.", vbExclamation
    Text5.SetFocus
End Sub

Private Sub Text5_LostFocus()
    If Trim(Text5.Text) = "" Then
        MsgBox "Supplier Phone cannot be empty.", vbExclamation
        Text5.SetFocus
        Exit Sub
    End If
    
    If Not IsDigitsOnly(Text5.Text) Or Len(Text5.Text) <> 10 Then
        MsgBox "Supplier Phone must be exactly 10 digits.", vbExclamation
        Text5.SetFocus
    End If
End Sub

Private Sub Text6_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        text8.SetFocus
        KeyAscii = 0
    End If
End Sub

Private Sub Text7_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Text10.SetFocus
        KeyAscii = 0
    End If
End Sub


' Company Name (Text8) – allow all characters
Private Sub Text8_KeyPress(KeyAscii As Integer)
    ' Allow Enter/Tab ? move to GST textbox
    If KeyAscii = 13 Or KeyAscii = vbKeyTab Then text9.SetFocus: KeyAscii = 0: Exit Sub
    ' Allow everything (special chars, spaces, letters, digits)
End Sub

Private Sub Text8_LostFocus()
    ' Optional: check if empty
    If Trim(text8.Text) = "" Then
        MsgBox "Company Name cannot be empty.", vbExclamation
        text8.SetFocus
    End If
End Sub

Private Sub Text9_KeyPress(KeyAscii As Integer)
    ' Enter/Tab ? move to Company Phone textbox
    If KeyAscii = 13 Or KeyAscii = vbKeyTab Then
        If Len(text9.Text) <> 15 Then
            MsgBox "GST must be exactly 15 characters.", vbExclamation
            text9.SetFocus
            KeyAscii = 0
            Exit Sub
        End If
        Text4.SetFocus
        KeyAscii = 0
        Exit Sub
    End If
    
    ' Allow Backspace, Arrow keys
    If KeyAscii = 8 Or KeyAscii = vbKeyLeft Or KeyAscii = vbKeyRight Then Exit Sub
    
    ' Block input if already 15 characters
    If Len(text9.Text) >= 15 Then
        KeyAscii = 0
        Exit Sub
    End If
    
    ' Allow uppercase letters and digits only
    If KeyAscii >= 97 And KeyAscii <= 122 Then
        KeyAscii = KeyAscii - 32 ' convert to uppercase
        Exit Sub
    End If
    If (KeyAscii >= 65 And KeyAscii <= 90) Or (KeyAscii >= 48 And KeyAscii <= 57) Then Exit Sub
    
    ' Block everything else
    KeyAscii = 0
    MsgBox "GST must be alphanumeric (A-Z,0-9).", vbExclamation
    text9.SetFocus
End Sub

Private Sub Text9_LostFocus()
    If Trim(text9.Text) = "" Then Exit Sub
    If Len(text9.Text) <> 15 Then
        MsgBox "GST must be exactly 15 characters.", vbExclamation
        text9.SetFocus
    End If
End Sub

Private Sub Text4_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Or KeyAscii = vbKeyTab Then Text7.SetFocus: KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Or KeyAscii = vbKeyLeft Or KeyAscii = vbKeyRight Then Exit Sub
    If KeyAscii >= 48 And KeyAscii <= 57 Then
        If Len(Text4.Text) >= 10 Then
            KeyAscii = 0
            MsgBox "Company Phone cannot exceed 10 digits.", vbExclamation
            Text4.SetFocus
        End If
        Exit Sub
    End If
    KeyAscii = 0
    MsgBox "Only digits allowed in Company Phone.", vbExclamation
    Text4.SetFocus
End Sub

Private Sub Text4_LostFocus()
    If Trim(Text4.Text) = "" Then
        MsgBox "Company Phone cannot be empty.", vbExclamation
        Text4.SetFocus
        Exit Sub
    End If
    
    If Not IsDigitsOnly(Text4.Text) Or Len(Text4.Text) <> 10 Then
        MsgBox "Company Phone must be exactly 10 digits.", vbExclamation
        Text4.SetFocus
    End If
End Sub

Private Sub Text11_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Or KeyAscii = vbKeyTab Then Text12.SetFocus: KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Or KeyAscii = 32 Or KeyAscii = vbKeyLeft Or KeyAscii = vbKeyRight Then Exit Sub
    If KeyAscii >= 65 And KeyAscii <= 90 Then Exit Sub
    If KeyAscii >= 97 And KeyAscii <= 122 Then KeyAscii = KeyAscii - 32: Exit Sub
    KeyAscii = 0
    MsgBox "Only letters and spaces allowed in City.", vbExclamation
    text11.SetFocus
End Sub

Private Sub Text12_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Or KeyAscii = vbKeyTab Then Text13.SetFocus: KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Or KeyAscii = 32 Or KeyAscii = vbKeyLeft Or KeyAscii = vbKeyRight Then Exit Sub
    If KeyAscii >= 65 And KeyAscii <= 90 Then Exit Sub
    If KeyAscii >= 97 And KeyAscii <= 122 Then KeyAscii = KeyAscii - 32: Exit Sub
    KeyAscii = 0
    MsgBox "Only letters and spaces allowed in State.", vbExclamation
    Text12.SetFocus
End Sub

Private Sub Text13_KeyPress(KeyAscii As Integer)
    'If KeyAscii = 13 Or KeyAscii = vbKeyTab Then Image4.SetFocus: KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Or KeyAscii = vbKeyLeft Or KeyAscii = vbKeyRight Then Exit Sub
    If KeyAscii >= 48 And KeyAscii <= 57 Then
        If Len(Text13.Text) >= 6 Then
            KeyAscii = 0
            MsgBox "Pin Code cannot exceed 6 digits.", vbExclamation
            Text13.SetFocus
        End If
        Exit Sub
    End If
    KeyAscii = 0
    MsgBox "Only digits allowed in Pin Code.", vbExclamation
    Text13.SetFocus
End Sub

Private Sub Text13_LostFocus()
    If Trim(Text13.Text) = "" Then Exit Sub
    If Not IsDigitsOnly(Text13.Text) Or Len(Text13.Text) <> 6 Then
        MsgBox "Pin Code must be exactly 6 digits.", vbExclamation
        Text13.SetFocus
    End If
End Sub

' ===== Helper validation functions =====
Private Function IsAlphaSpace(s As String) As Boolean
    Dim i As Integer, ch As String
    s = Trim$(s)
    If s = "" Then IsAlphaSpace = False: Exit Function
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If Not (ch Like "[A-Za-z]" Or ch = " ") Then IsAlphaSpace = False: Exit Function
    Next
    IsAlphaSpace = True
End Function

Private Function IsDigitsOnly(s As String) As Boolean
    Dim i As Integer, ch As String
    s = Trim$(s)
    If s = "" Then IsDigitsOnly = False: Exit Function
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If Not (ch >= "0" And ch <= "9") Then IsDigitsOnly = False: Exit Function
    Next
    IsDigitsOnly = True
End Function

Private Function IsAlphaNumericUpper(s As String) As Boolean
    Dim i As Integer, ch As String
    s = Trim$(s)
    If s = "" Then IsAlphaNumericUpper = False: Exit Function
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If Not (ch Like "[A-Z]" Or ch Like "[0-9]") Then IsAlphaNumericUpper = False: Exit Function
    Next
    IsAlphaNumericUpper = True
End Function

Private Function IsValidEmail(s As String) As Boolean
    Dim atPos As Integer, dotPos As Integer
    s = Trim$(s)
    If s = "" Then IsValidEmail = False: Exit Function
    atPos = InStr(1, s, "@")
    dotPos = InStrRev(s, ".")
    If atPos > 1 And dotPos > atPos + 1 And dotPos < Len(s) Then
        IsValidEmail = True
    Else
        IsValidEmail = False
    End If
End Function

Private Sub Form_Load()
    ' Database connection
    CONN
    
    ' Clear all controls
    Call CLEAR_ALL
    Text1.Caption = ""
    
    ' Disable buttons
    Image2.Enabled = False   ' Update
    Image3.Enabled = False   ' Delete
    Image4.Enabled = False   ' Save
    
    ' Populate search combos
    Combo1.Clear
    SQL = "SELECT DISTINCT SUPP_ID FROM SUPPLIER ORDER BY SUPP_ID"
    Set R = C.Execute(SQL)
    Do While Not R.EOF
        Combo1.AddItem R.Fields(0)
        R.MoveNext
    Loop
    
    Combo2.Clear
    SQL = "SELECT DISTINCT SUP_NM FROM SUPPLIER ORDER BY SUP_NM"
    Set R = C.Execute(SQL)
    Do While Not R.EOF
        Combo2.AddItem R.Fields(0)
        R.MoveNext
    Loop
    
    ' DataGrid ?? blank ???
    Adodc1.RecordSource = "SELECT * FROM SUPPLIER WHERE 1=0"
    Adodc1.Refresh
    Set DataGrid1.DataSource = Adodc1
End Sub

' ===== Add New (generate SUPP_ID) =====
Private Sub Image1_Click()
    Dim newID As String, num As Long
    
    Call CLEAR_ALL
    ' Clear search combos
    Combo1.Text = ""
    Combo2.Text = ""
    
    Image4.Enabled = True
    Image2.Enabled = False
    Image3.Enabled = False

    SQL = "SELECT MAX(TO_NUMBER(REGEXP_SUBSTR(SUPP_ID, '[0-9]+$'))) FROM SUPPLIER"
    Set R = C.Execute(SQL)
    If R.EOF Or IsNull(R.Fields(0)) Then num = 1 Else num = R.Fields(0) + 1
    newID = "SUP" & Format(num, "000")
    Text1.Caption = newID
    'Combo1.Text = newID
    Text2.SetFocus
End Sub
Private Sub image4_Click()
    Dim sqlCheck As String
    Dim Rcheck As Object

    ' ===== Mandatory validations =====
    If Trim(Text1.Caption) = "" Then MsgBox "Supplier ID missing.", vbExclamation: Exit Sub
    If Trim(Text2.Text) = "" Or Not IsAlphaSpace(Text2.Text) Then MsgBox "Invalid Supplier Name.", vbExclamation: Text2.SetFocus: Exit Sub
    If Trim(Text3.Text) = "" Or Not IsAlphaSpace(Text3.Text) Then MsgBox "Invalid Owner Name.", vbExclamation: Text3.SetFocus: Exit Sub
    If Not IsDigitsOnly(Text5.Text) Or Len(Text5.Text) <> 10 Then MsgBox "Supplier Phone must be 10 digits.", vbExclamation: Text5.SetFocus: Exit Sub
    If Trim(text6.Text) <> "" And Not IsValidEmail(text6.Text) Then MsgBox "Invalid Supplier Email.", vbExclamation: text6.SetFocus: Exit Sub
    
    ' Company Name ? allow all characters, only check empty
    If Trim(text8.Text) = "" Then
        MsgBox "Company Name cannot be empty.", vbExclamation
        text8.SetFocus: Exit Sub
    End If
    
    ' GST check
    If Trim(text9.Text) <> "" Then
        If Len(text9.Text) <> 15 Or Not IsAlphaNumericUpper(text9.Text) Then
            MsgBox "GST must be exactly 15 uppercase alphanumeric characters.", vbExclamation
            text9.SetFocus: Exit Sub
        End If
    End If
    
    ' Company Address optional, minimum length check
    If Trim(Text10.Text) <> "" And Len(Text10.Text) < 10 Then
        MsgBox "Company Address must be at least 10 characters.", vbExclamation
        Text10.SetFocus: Exit Sub
    End If
    
    ' City / State check
    If Trim(text11.Text) <> "" And Not IsAlphaSpace(text11.Text) Then MsgBox "Invalid City.", vbExclamation: text11.SetFocus: Exit Sub
    If Trim(Text12.Text) <> "" And Not IsAlphaSpace(Text12.Text) Then MsgBox "Invalid State.", vbExclamation: Text12.SetFocus: Exit Sub
    
    ' Pin Code check
    If Not IsDigitsOnly(Text13.Text) Or Len(Text13.Text) <> 6 Then MsgBox "Pin Code must be 6 digits.", vbExclamation: Text13.SetFocus: Exit Sub
    
    ' Company Phone check
    If Trim(Text4.Text) <> "" Then
        If Not IsDigitsOnly(Text4.Text) Or Len(Text4.Text) <> 10 Then
            MsgBox "Company Phone must be 10 digits.", vbExclamation
            Text4.SetFocus: Exit Sub
        End If
    End If
    
    ' Company Email check
    If Trim(Text7.Text) <> "" And Not IsValidEmail(Text7.Text) Then MsgBox "Invalid Company Email.", vbExclamation: Text7.SetFocus: Exit Sub

    ' ===== Duplicate SUPP_ID check =====
    sqlCheck = "SELECT 1 FROM SUPPLIER WHERE SUPP_ID='" & Replace(Text1.Caption, "'", "''") & "'"
    Set Rcheck = C.Execute(sqlCheck)
    If Not Rcheck.EOF Then MsgBox "This Supplier ID already exists!", vbExclamation: Exit Sub

    ' ===== Insert statement =====
    SQL = "INSERT INTO SUPPLIER (SUPP_ID, SUP_NM, OWN_NM, SUP_PHNO, SUP_EMAL, CMP_NM, GSTNO, CMP_ADR, CITY, STATE, P_CODE, CMP_PHNO, CMP_EMAL) VALUES (" & _
          "'" & Replace(Text1.Caption, "'", "''") & "', " & _
          "'" & Replace(Text2.Text, "'", "''") & "', " & _
          "'" & Replace(Text3.Text, "'", "''") & "', " & _
          "'" & Replace(Text5.Text, "'", "''") & "', " & _
          "'" & Replace(text6.Text, "'", "''") & "', " & _
          "'" & Replace(text8.Text, "'", "''") & "', " & _
          "'" & Replace(text9.Text, "'", "''") & "', " & _
          "'" & Replace(Text10.Text, "'", "''") & "', " & _
          "'" & Replace(text11.Text, "'", "''") & "', " & _
          "'" & Replace(Text12.Text, "'", "''") & "', " & _
          "'" & Replace(Text13.Text, "'", "''") & "', " & _
          "'" & Replace(Text4.Text, "'", "''") & "', " & _
          "'" & Replace(Text7.Text, "'", "''") & "')"

    C.Execute SQL
    MsgBox "Record Saved Successfully", vbInformation

    Call CLEAR_ALL
    Text1.Caption = ""
    Adodc1.RecordSource = "SELECT * FROM SUPPLIER ORDER BY SUPP_ID"
    Adodc1.Refresh
    Image4.Enabled = False
End Sub


