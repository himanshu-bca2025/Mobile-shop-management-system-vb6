VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form NEW_USER 
   Caption         =   "CREATE NEW USER"
   ClientHeight    =   7005
   ClientLeft      =   60
   ClientTop       =   405
   ClientWidth     =   10200
   LinkTopic       =   "Form1"
   ScaleHeight     =   7005
   ScaleWidth      =   10200
   StartUpPosition =   3  'Windows Default
   Begin VB.CheckBox Option1 
      Caption         =   "Check1"
      Height          =   255
      Left            =   2910
      TabIndex        =   3
      Top             =   3480
      Width           =   240
   End
   Begin VB.TextBox Text3 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   350
      Left            =   4000
      TabIndex        =   2
      Top             =   2975
      Width           =   3135
   End
   Begin VB.TextBox Text1 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   350
      Left            =   4000
      TabIndex        =   0
      Top             =   1950
      Width           =   3135
   End
   Begin MSComCtl2.DTPicker DTPicker1 
      Height          =   390
      Left            =   4095
      TabIndex        =   4
      Top             =   3885
      Width           =   3000
      _ExtentX        =   5292
      _ExtentY        =   688
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   131137537
      CurrentDate     =   46117
   End
   Begin VB.TextBox Text2 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   350
      Left            =   4000
      TabIndex        =   1
      Top             =   2450
      Width           =   3135
   End
   Begin VB.Image Image3 
      Height          =   495
      Left            =   5160
      Top             =   4440
      Width           =   1335
   End
   Begin VB.Image Image2 
      Height          =   495
      Left            =   3600
      Top             =   4440
      Width           =   1455
   End
   Begin VB.Image Image1 
      Height          =   7095
      Left            =   -240
      Picture         =   "NEW_USER.frx":0000
      Stretch         =   -1  'True
      Top             =   -120
      Width           =   10455
   End
End
Attribute VB_Name = "NEW_USER"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()

    ' DB connect
    CONN

    ' Clear all fields
    Text1.Text = ""
    Text2.Text = ""
    Text3.Text = ""
    
    ' Password hide
    Text3.PasswordChar = "*"
    
    ' Set DOB max = Today (future block)
    DTPicker1.MaxDate = Date

End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)

    If KeyAscii = 13 Then
        Text2.SetFocus
    End If

End Sub
Private Sub Text2_KeyPress(KeyAscii As Integer)

    If KeyAscii = 13 Then
        Text3.SetFocus
    End If

End Sub
Private Sub Text3_KeyPress(KeyAscii As Integer)

    If KeyAscii = 13 Then
        DTPicker1.SetFocus
    End If

End Sub
Private Sub DTPicker1_KeyPress(KeyAscii As Integer)

    If KeyAscii = 13 Then
        Call image2_Click   ' Register button click
    End If

End Sub
' =========================
' SHOW PASSWORD
' =========================
Private Sub Option1_Click()

    If Option1.Value = 1 Then
        Text3.PasswordChar = ""
    Else
        Text3.PasswordChar = "*"
    End If

End Sub


' =========================
' REGISTER BUTTON
' =========================
Private Sub image2_Click()

    ' Validation
    If Text1.Text = "" Or Text2.Text = "" Or Text3.Text = "" Then
        MsgBox "Please fill all fields", vbExclamation
        Exit Sub
    End If

    ' Future DOB check (extra safety)
    If DTPicker1.Value > Date Then
        MsgBox "Future Date of Birth not allowed", vbCritical
        Exit Sub
    End If

    ' Username check
    SQL = "SELECT * FROM NEWUSER WHERE USERNAME='" & Text2.Text & "'"
    R.Open SQL, C, adOpenKeyset, adLockOptimistic

    If Not R.EOF Then
        MsgBox "Username already exists!", vbCritical
        R.Close
        Exit Sub
    End If
    R.Close

    ' Insert data
    SQL = "INSERT INTO NEWUSER (FULLNAME, USERNAME, PASSWORD, DOB) VALUES ('" & _
          Text1.Text & "','" & Text2.Text & "','" & Text3.Text & "'," & _
          "TO_DATE('" & Format(DTPicker1.Value, "dd-mm-yyyy") & "','DD-MM-YYYY'))"

    C.Execute SQL

    MsgBox "User Registered Successfully!", vbInformation

    ' Clear after save
    Text1.Text = ""
    Text2.Text = ""
    Text3.Text = ""
    Unload Me
LOGIN_USER.Show

End Sub


' =========================
' CANCEL BUTTON
' =========================
Private Sub image3_Click()

    Unload Me

End Sub

