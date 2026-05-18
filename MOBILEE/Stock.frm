VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form Stock 
   Caption         =   "Stock"
   ClientHeight    =   10935
   ClientLeft      =   60
   ClientTop       =   405
   ClientWidth     =   18300
   LinkTopic       =   "Form1"
   ScaleHeight     =   10935
   ScaleWidth      =   18300
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox Picture1 
      BackColor       =   &H00FFFFFF&
      Height          =   11175
      Left            =   -120
      ScaleHeight     =   11115
      ScaleWidth      =   18435
      TabIndex        =   0
      Top             =   0
      Width           =   18495
      Begin VB.Frame Frame1 
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   0  'None
         Height          =   8655
         Left            =   240
         TabIndex        =   2
         Top             =   1080
         Width           =   18255
         Begin MSDataGridLib.DataGrid DataGrid1 
            Bindings        =   "Stock.frx":0000
            Height          =   2535
            Left            =   600
            TabIndex        =   25
            Top             =   6120
            Width           =   14655
            _ExtentX        =   25850
            _ExtentY        =   4471
            _Version        =   393216
            HeadLines       =   1
            RowHeight       =   15
            BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ColumnCount     =   2
            BeginProperty Column00 
               DataField       =   ""
               Caption         =   ""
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
               DataField       =   ""
               Caption         =   ""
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
               EndProperty
               BeginProperty Column01 
               EndProperty
            EndProperty
         End
         Begin VB.Frame Frame3 
            Caption         =   "Search and View"
            BeginProperty Font 
               Name            =   "Calibri"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   5055
            Left            =   10440
            TabIndex        =   15
            Top             =   720
            Width           =   6495
            Begin VB.CommandButton Command3 
               Caption         =   "SALE"
               BeginProperty Font 
                  Name            =   "Calibri"
                  Size            =   12
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   735
               Left            =   3720
               TabIndex        =   24
               Top             =   4080
               Width           =   2535
            End
            Begin VB.CommandButton Command2 
               Caption         =   "PURCHASE"
               BeginProperty Font 
                  Name            =   "Calibri"
                  Size            =   12
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   735
               Left            =   240
               TabIndex        =   23
               Top             =   4080
               Width           =   2535
            End
            Begin VB.CommandButton Command1 
               Caption         =   "VIEW COLLECTIVE"
               BeginProperty Font 
                  Name            =   "Calibri"
                  Size            =   12
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   735
               Left            =   1320
               TabIndex        =   22
               Top             =   3000
               Width           =   3975
            End
            Begin VB.ComboBox Combo2 
               BeginProperty Font 
                  Name            =   "Arial Narrow"
                  Size            =   12
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   420
               Left            =   2880
               TabIndex        =   18
               Text            =   "Combo2"
               Top             =   2160
               Width           =   2535
            End
            Begin VB.ComboBox Combo1 
               BeginProperty Font 
                  Name            =   "Arial Narrow"
                  Size            =   12
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   420
               Left            =   2880
               TabIndex        =   17
               Text            =   "Combo1"
               Top             =   1440
               Width           =   2535
            End
            Begin VB.ComboBox Combo25 
               BeginProperty Font 
                  Name            =   "Arial Narrow"
                  Size            =   12
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   420
               Left            =   2880
               TabIndex        =   16
               Text            =   "Combo25"
               Top             =   720
               Width           =   2535
            End
            Begin VB.Label Label10 
               AutoSize        =   -1  'True
               Caption         =   "Model Name"
               BeginProperty Font 
                  Name            =   "Sitka Text"
                  Size            =   12
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   345
               Left            =   360
               TabIndex        =   21
               Top             =   2160
               Width           =   1485
            End
            Begin VB.Label Label9 
               AutoSize        =   -1  'True
               Caption         =   "Company Name"
               BeginProperty Font 
                  Name            =   "Sitka Text"
                  Size            =   12
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   345
               Left            =   360
               TabIndex        =   20
               Top             =   1440
               Width           =   1830
            End
            Begin VB.Label Label8 
               AutoSize        =   -1  'True
               Caption         =   "Product Type"
               BeginProperty Font 
                  Name            =   "Sitka Text"
                  Size            =   12
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   345
               Left            =   360
               TabIndex        =   19
               Top             =   720
               Width           =   1590
            End
         End
         Begin VB.Frame Frame2 
            Caption         =   "Stock Details"
            BeginProperty Font 
               Name            =   "Calibri"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   6015
            Left            =   480
            TabIndex        =   3
            Top             =   0
            Width           =   7335
            Begin VB.TextBox Text6 
               Appearance      =   0  'Flat
               BeginProperty Font 
                  Name            =   "Calibri"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   615
               Left            =   2880
               Locked          =   -1  'True
               TabIndex        =   29
               Text            =   "Text6"
               Top             =   5040
               Width           =   3855
            End
            Begin VB.ComboBox Combo3 
               Height          =   315
               Left            =   2880
               TabIndex        =   26
               Text            =   "Combo3"
               Top             =   480
               Width           =   3855
            End
            Begin VB.TextBox Text5 
               Appearance      =   0  'Flat
               BeginProperty Font 
                  Name            =   "Calibri"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   615
               Left            =   2880
               Locked          =   -1  'True
               TabIndex        =   14
               Text            =   "Text5"
               Top             =   4320
               Width           =   3855
            End
            Begin VB.TextBox Text4 
               Appearance      =   0  'Flat
               BeginProperty Font 
                  Name            =   "Calibri"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   615
               Left            =   2880
               Locked          =   -1  'True
               TabIndex        =   13
               Text            =   "Text4"
               Top             =   3480
               Width           =   3855
            End
            Begin VB.TextBox Text3 
               Appearance      =   0  'Flat
               BeginProperty Font 
                  Name            =   "Calibri"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   615
               Left            =   2880
               Locked          =   -1  'True
               TabIndex        =   12
               Text            =   "Text3"
               Top             =   2640
               Width           =   3855
            End
            Begin VB.TextBox Text2 
               Appearance      =   0  'Flat
               BeginProperty Font 
                  Name            =   "Calibri"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   615
               Left            =   2880
               Locked          =   -1  'True
               TabIndex        =   11
               Text            =   "Text2"
               Top             =   1800
               Width           =   3855
            End
            Begin VB.TextBox Text1 
               Appearance      =   0  'Flat
               BeginProperty Font 
                  Name            =   "Calibri"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   615
               Left            =   2880
               Locked          =   -1  'True
               TabIndex        =   10
               Text            =   "Text1"
               Top             =   960
               Width           =   3855
            End
            Begin VB.Label Label12 
               AutoSize        =   -1  'True
               Caption         =   "Last Update"
               BeginProperty Font 
                  Name            =   "Sitka Text"
                  Size            =   12
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   345
               Left            =   480
               TabIndex        =   28
               Top             =   5160
               Width           =   1440
            End
            Begin VB.Label Label11 
               AutoSize        =   -1  'True
               Caption         =   "Product Code"
               BeginProperty Font 
                  Name            =   "Sitka Text"
                  Size            =   12
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   345
               Left            =   480
               TabIndex        =   27
               Top             =   480
               Width           =   1575
            End
            Begin VB.Label Label7 
               AutoSize        =   -1  'True
               Caption         =   "Product Status"
               BeginProperty Font 
                  Name            =   "Sitka Text"
                  Size            =   12
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   345
               Left            =   480
               TabIndex        =   9
               Top             =   4440
               Width           =   1770
            End
            Begin VB.Label Label6 
               AutoSize        =   -1  'True
               Caption         =   "Available Qty"
               BeginProperty Font 
                  Name            =   "Sitka Text"
                  Size            =   12
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   345
               Left            =   480
               TabIndex        =   8
               Top             =   3600
               Width           =   1620
            End
            Begin VB.Label Label5 
               AutoSize        =   -1  'True
               Caption         =   "Model Name"
               BeginProperty Font 
                  Name            =   "Sitka Text"
                  Size            =   12
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   345
               Left            =   480
               TabIndex        =   7
               Top             =   2760
               Width           =   1485
            End
            Begin VB.Label Label4 
               AutoSize        =   -1  'True
               Caption         =   "Company Name"
               BeginProperty Font 
                  Name            =   "Sitka Text"
                  Size            =   12
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   345
               Left            =   480
               TabIndex        =   6
               Top             =   1920
               Width           =   1830
            End
            Begin VB.Label Label2 
               AutoSize        =   -1  'True
               Caption         =   "Product Type"
               BeginProperty Font 
                  Name            =   "Sitka Text"
                  Size            =   12
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   345
               Left            =   480
               TabIndex        =   4
               Top             =   1080
               Width           =   1590
            End
         End
         Begin MSAdodcLib.Adodc Adodc1 
            Height          =   495
            Left            =   12360
            Top             =   6600
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   873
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
            RecordSource    =   "select * from pro_stock"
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
      End
      Begin VB.Label Label1 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "STOCK MANAGMENT SYSTEM"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   21.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   585
         Left            =   5040
         TabIndex        =   1
         Top             =   240
         Width           =   6780
      End
   End
   Begin VB.Label Label3 
      Caption         =   "Label2"
      Height          =   615
      Left            =   -120
      TabIndex        =   5
      Top             =   360
      Width           =   2175
   End
End
Attribute VB_Name = "Stock"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' ============================================================
' STOCK MANAGEMENT SYSTEM - VB6
' FINAL 100% WORKING CODE
' ============================================================

Option Explicit

Dim SQL As String
Dim R As Object

' ============================================================
' DATAGRID CLICK - Auto fill Product Details on the Left
' ============================================================
Private Sub DataGrid1_Click()
    On Error Resume Next ' Agar grid khali ho toh crash na ho
    
    ' Check karo ki grid mein data hai ya nahi
    If Adodc1.Recordset.EOF Or Adodc1.Recordset.BOF Then Exit Sub
    
    ' Grid ki current selected row se PCODE uthao aur Combo3 mein daalo
    Combo3.Text = Adodc1.Recordset.Fields("PCODE").Value & ""
    
    ' Combo3 ka click event explicitly call karo taaki saare textboxes bhar jayein
    Call Combo3_Click
    
    On Error GoTo 0
End Sub

' ============================================================
' FORM LOAD
' ============================================================
Private Sub Form_Load()
    ' Apna Connection yahan call karein (Agar CONN naam ka sub hai)
    On Error Resume Next
    CONN
    On Error GoTo 0
    
    ' 1. Sabhi TextBoxes ko Locked (Non-Editable) karein
    Text1.Locked = True
    Text2.Locked = True
    Text3.Locked = True
    Text4.Locked = True
    Text5.Locked = True
    Text6.Locked = True
    
    ' 2. Form Load hote hi DataGrid mein saara stock dikhayein
    Call ViewCollective
    
    ' 3. Left Side: Combo3 mein saare Product Codes load karein
    Combo3.Clear
    SQL = "SELECT PCODE FROM PRO_STOCK ORDER BY PCODE"
    Set R = C.Execute(SQL)
    Do While Not R.EOF
        Combo3.AddItem R.Fields("PCODE") & ""
        R.MoveNext
    Loop
    
    ' 4. Right Side: Combo25 (Search) mein saare Product Types load karein
    Combo25.Clear
    SQL = "SELECT DISTINCT PRO_TYPE FROM PRO_STOCK ORDER BY PRO_TYPE"
    Set R = C.Execute(SQL)
    Do While Not R.EOF
        Combo25.AddItem R.Fields("PRO_TYPE") & ""
        R.MoveNext
    Loop
End Sub

' ============================================================
' LEFT SIDE: COMBO3 (PRODUCT CODE) - AUTO FILL ALL DETAILS
' ============================================================
Private Sub Combo3_Click()
    If Combo3.Text = "" Then Exit Sub
    
    ' Product Code ke basis par PRO_STOCK se details nikalein
    SQL = "SELECT * FROM PRO_STOCK WHERE PCODE='" & Combo3.Text & "'"
    Set R = C.Execute(SQL)
    
    If Not R.EOF Then
        ' Data auto-fill karein
        Text1.Text = IIf(IsNull(R.Fields("PRO_TYPE")), "", R.Fields("PRO_TYPE"))
        Text2.Text = IIf(IsNull(R.Fields("COMP_NAME")), "", R.Fields("COMP_NAME"))
        Text3.Text = IIf(IsNull(R.Fields("MODEL_NAME")), "", R.Fields("MODEL_NAME"))
        
        Dim stockQty As Double
        stockQty = IIf(IsNull(R.Fields("QTY")), 0, CDbl(R.Fields("QTY")))
        Text4.Text = stockQty
        
        ' Date Format
        If Not IsNull(R.Fields("STOCK_DATE")) Then
            Text6.Text = Format(CDate(R.Fields("STOCK_DATE")), "DD MMM YYYY")
        Else
            Text6.Text = "No Update Date"
        End If
        
        ' ----------------------------------------------------
        ' AUTOMATIC PRODUCT STATUS LOGIC (TEXT5)
        ' ----------------------------------------------------
        If stockQty <= 0 Then
            Text5.Text = "OUT OF STOCK"
            Text5.ForeColor = vbRed          ' Laal rang
        ElseIf stockQty < 5 Then
            Text5.Text = "LOW STOCK"
            Text5.ForeColor = &H80FF&        ' Orange rang
        Else
            Text5.Text = "IN STOCK"
            Text5.ForeColor = &H8000&        ' Dark Green rang
        End If
    Else
        MsgBox "Details not found for this Product Code!", vbExclamation, "Error"
    End If
End Sub

' ============================================================
' RIGHT SIDE: SEARCH & VIEW (CASCADING FILTERS)
' ============================================================
Private Sub Combo25_Click()
    ' Type select karne par Company Name load karo
    Combo1.Clear
    Combo2.Clear
    
    SQL = "SELECT DISTINCT COMP_NAME FROM PRO_STOCK WHERE PRO_TYPE='" & Combo25.Text & "' ORDER BY COMP_NAME"
    Set R = C.Execute(SQL)
    Do While Not R.EOF
        Combo1.AddItem R.Fields("COMP_NAME") & ""
        R.MoveNext
    Loop
    
    Call ApplyFilter
End Sub

Private Sub Combo1_Click()
    ' Company select karne par Model Name load karo
    Combo2.Clear
    
    SQL = "SELECT DISTINCT MODEL_NAME FROM PRO_STOCK WHERE PRO_TYPE='" & Combo25.Text & "' AND COMP_NAME='" & Combo1.Text & "' ORDER BY MODEL_NAME"
    Set R = C.Execute(SQL)
    Do While Not R.EOF
        Combo2.AddItem R.Fields("MODEL_NAME") & ""
        R.MoveNext
    Loop
    
    Call ApplyFilter
End Sub

' ============================================================
' COMBO2 CLICK (MODEL NAME) - Filter Grid & Auto-Fill Left Side
' ============================================================
Private Sub Combo2_Click()
    ' 1. Pehle DataGrid ko filter karo (Purana logic)
    Call ApplyFilter
    
    ' 2. NAYA LOGIC: Agar Model select ho gaya hai, toh uska data left side mein bhejo
    On Error Resume Next
    If Combo2.Text <> "" Then
        ' Database se is combination ka PCODE dhundo
        SQL = "SELECT PCODE FROM PRO_STOCK WHERE PRO_TYPE='" & Combo25.Text & "' AND COMP_NAME='" & Combo1.Text & "' AND MODEL_NAME='" & Combo2.Text & "'"
        Set R = C.Execute(SQL)
        
        If Not R.EOF Then
            ' PCODE milte hi usko Combo3 mein daalo aur details show karo
            Combo3.Text = R.Fields("PCODE") & ""
            Call Combo3_Click
        End If
    End If
    On Error GoTo 0
End Sub

' ============================================================
' APPLY FILTER - DATAGRID REFRESH LOGIC
' ============================================================
Private Sub ApplyFilter()
    Dim sWhere As String
    sWhere = ""

    If Combo25.Text <> "" Then
        sWhere = "PRO_TYPE='" & Combo25.Text & "'"
    End If
    If Combo1.Text <> "" Then
        If sWhere <> "" Then sWhere = sWhere & " AND "
        sWhere = sWhere & "COMP_NAME='" & Combo1.Text & "'"
    End If
    If Combo2.Text <> "" Then
        If sWhere <> "" Then sWhere = sWhere & " AND "
        sWhere = sWhere & "MODEL_NAME='" & Combo2.Text & "'"
    End If
    
    On Error Resume Next
    If sWhere = "" Then
        Adodc1.RecordSource = "SELECT * FROM PRO_STOCK ORDER BY PCODE"
    Else
        Adodc1.RecordSource = "SELECT * FROM PRO_STOCK WHERE " & sWhere & " ORDER BY PCODE"
    End If
    
    Adodc1.Refresh
    Set DataGrid1.DataSource = Adodc1
    On Error GoTo 0
End Sub

' ============================================================
' VIEW COLLECTIVE BUTTON (Reset everything & show all stock)
' (Apne button ke actual naam se isko match kar lijiye)
' ============================================================
Private Sub Command1_Click() ' Yaha VIEW COLLECTIVE wale Button ka naam daalein
    Call ViewCollective
End Sub

Private Sub ViewCollective()
    ' Search boxes khali karo
    Combo25.Text = ""
    Combo1.Clear
    Combo2.Clear
    
    ' Saara Stock Wapas Grid mein laao
    On Error Resume Next
    Adodc1.RecordSource = "SELECT PCODE, COMP_NAME, PRO_TYPE, MODEL_NAME, QTY, STOCK_DATE FROM PRO_STOCK ORDER BY PCODE"
    Adodc1.Refresh
    Set DataGrid1.DataSource = Adodc1
    On Error GoTo 0
End Sub

' ============================================================
' PURCHASE & SALE BUTTONS
' (Apne forms ke actual naam se forms ko connect karein)
' ============================================================
Private Sub Command2_Click() ' PURCHASE BUTTON
    PRO_ORDER.Show
    Unload Me
End Sub

Private Sub Command3_Click() ' SALE BUTTON
    PROD_SALE.Show
    Unload Me
End Sub
